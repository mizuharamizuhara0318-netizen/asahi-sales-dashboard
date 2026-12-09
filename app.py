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
st.set_page_config(page_title="売上管理＆営業分析表", layout="wide", initial_sidebar_state="expanded")

st.markdown("""
<style>
    .main-header { background-color: #2a75d3; color: white; padding: 8px 15px; font-size: 19px; font-weight: bold; border-radius: 4px; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }
    .total-card { background-color: #f0f4f8; padding: 10px 14px; border-radius: 6px; border-left: 5px solid #2a75d3; margin-bottom: 8px; }
    .side-panel-header { background: linear-gradient(135deg, #1e3a8a, #2563eb); color: white; padding: 8px 14px; border-radius: 6px; font-size: 15px; font-weight: bold; margin-bottom: 8px; }
    .est-card { border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff; margin-bottom: 16px; overflow: hidden; }
    .est-header { background-color: #f8fafc; padding: 10px 14px; border-bottom: 1px solid #cbd5e1; display: flex; justify-content: space-between; align-items: center; }
    .badge-green { background-color: #16a34a; color: white; padding: 2px 6px; border-radius: 3px; font-size: 11px; font-weight: bold; }
    /* Phase 2: 同期鮮度アラートバー */
    .health-bar { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; margin-bottom: 8px; padding: 6px 10px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px; font-size: 12px; }
    .h-pill { display: inline-flex; align-items: center; gap: 4px; padding: 3px 9px; border-radius: 999px; font-weight: 600; white-space: nowrap; }
    .h-ok { background: #ecfdf5; color: #065f46; border: 1px solid #a7f3d0; }
    .h-info { background: #eff6ff; color: #1e40af; border: 1px solid #bfdbfe; }
    .h-warn { background: #fffbeb; color: #92400e; border: 1px solid #fde68a; }
    .h-err { background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; font-weight: 700; }
    /* Phase 2: サイドバーのカテゴリメニュー調整 */
    .sb-cat-title { font-size: 12px; font-weight: 800; color: #475569; margin: 10px 0 4px 2px; padding-bottom: 2px; border-bottom: 1px solid #e2e8f0; letter-spacing: 0.3px; }
    section[data-testid="stSidebar"] div.stButton > button { justify-content: flex-start; text-align: left; padding: 5px 10px; font-size: 13px; min-height: 32px; margin-bottom: 2px; }
    .active-mode-banner { background: #eff6ff; border: 1px solid #bfdbfe; border-left: 5px solid #2563eb; border-radius: 6px; padding: 7px 12px; font-size: 14px; font-weight: 700; color: #1e3a8a; }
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
    .mtg-kpi-card { background: #ffffff; border: 1px solid #cbd5e1; border-top: 4px solid #2563eb; border-radius: 7px; padding: 8px 11px; box-shadow: 0 1px 2px rgba(15,23,42,0.05); }
    .mtg-kpi-lbl { font-size: 11px; font-weight: 700; color: #475569; margin-bottom: 2px; }
    .mtg-kpi-val { font-size: 19px; font-weight: 800; color: #0f172a; font-variant-numeric: tabular-nums; line-height: 1.25; }
    .mtg-kpi-sub { font-size: 11px; color: #64748b; margin-top: 3px; font-variant-numeric: tabular-nums; }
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
    _extract_top5_and_other,
    _build_meeting_inventory_alert_summary,
)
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

def _fetch_latest_json_from_gdrive(drive_filename, expected_type=None):
    """マージ保存直前にGoogleドライブ上の最新JSONを直接取得する（同時編集の上書き防止）"""
    if os.path.exists(BASE_SHARE):
        # 社内PC（Gドライブ直結環境）ではローカルファイルが最新のため通信を省略
        return None
    try:
        service, folder_id = get_gdrive_service_and_folder()
        if not service or not folder_id:
            return None
        from googleapiclient.http import MediaIoBaseDownload
        esc_fn = drive_filename.replace("'", "\\'")
        q = f"'{folder_id}' in parents and name = '{esc_fn}' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, modifiedTime)",
            orderBy="modifiedTime desc",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True
        ).execute().get("files", [])
        if not res:
            return None
        req = service.files().get_media(fileId=res[0]["id"], supportsAllDrives=True)
        fh = io.BytesIO()
        dl = MediaIoBaseDownload(fh, req)
        done = False
        while not done:
            _, done = dl.next_chunk()
        data = json.loads(fh.getvalue().decode("utf-8", errors="replace"))
        if expected_type is None or isinstance(data, expected_type):
            return data
    except Exception:
        pass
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

def build_sync_health_bar_html(max_yayoi_dt, ao_mtime, ng_mtime, active_staff=""):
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
        elif diff_min < 180:
            cls = "h-warn" if (is_biz_hours and diff_min >= 60) else "h-ok"
            icon = "⚠️" if cls == "h-warn" else "⚡"
            lbl = f"{diff_min}分前" if diff_min < 60 else f"{diff_min // 60}時間{diff_min % 60}分前"
            pills.append(f'<span class="h-pill {cls}">{icon} B2B同期: {lbl}</span>')
        elif diff_min < 1440:
            hrs = diff_min // 60
            cls = "h-warn" if is_biz_hours else "h-info"
            icon = "⚠️" if cls == "h-warn" else "⚡"
            pills.append(f'<span class="h-pill {cls}">{icon} B2B同期: {hrs}時間前 ({b2b_dt.strftime("%H:%M")})</span>')
        else:
            days = diff_min // 1440
            pills.append(f'<span class="h-pill h-err">🚨 B2B同期停止注意: {days}日前 ({b2b_dt.strftime("%m/%d %H:%M")})</span>')

    # 2. B2Bトークン残日数
    rem_days, tok_src = _read_b2b_token_remaining_days()
    if tok_src == "file" and rem_days is not None:
        if rem_days > 14:
            pills.append(f'<span class="h-pill h-ok">🔑 トークン残: {rem_days}日</span>')
        elif rem_days >= 1:
            pills.append(f'<span class="h-pill h-warn">⚠️ トークン残: {rem_days}日 (更新間近)</span>')
        else:
            pills.append('<span class="h-pill h-err">🚨 トークン期限切れ (要再認可)</span>')
    elif tok_src == "secret":
        pills.append('<span class="h-pill h-info">🔑 トークン: Secrets設定済</span>')
    else:
        pills.append('<span class="h-pill h-warn">🔑 トークン: 未設定</span>')

    # 3. ロジザード在庫更新日
    inv_mt = max(float(ao_mtime or 0), float(ng_mtime or 0))
    if inv_mt > 0:
        inv_dt = datetime.utcfromtimestamp(inv_mt) + timedelta(hours=9)
        inv_days = (now_jst.date() - inv_dt.date()).days
        if inv_days <= 0:
            pills.append(f'<span class="h-pill h-ok">📦 ロジザード在庫: 今日 {inv_dt.strftime("%H:%M")}更新</span>')
        elif inv_days <= 3:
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
    search_dirs = [GDRIVE_SYNC_DIR, BASE_DIR, OTHER_DATA_DIR, BASE_SHARE]
    best_file, best_mtime = None, 0
    for d in search_dirs:
        if os.path.exists(d):
            fl = glob.glob(os.path.join(d, filename_pattern))
            if exclude_substr and fl:
                fl = [f for f in fl if exclude_substr not in os.path.basename(f)]
            for f in fl:
                mt = os.path.getmtime(f)
                if mt > best_mtime:
                    best_file, best_mtime = f, mt
    return best_file, best_mtime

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
        for _fn_name in ("_parse_b2b_orders_json_cached", "_calc_b2b_unship_raw_all_global", "_calc_b2b_unship_raw_all_cached", "_build_b2b_tables_cached"):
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
        return None, None

def _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=False, is_gsheet=False):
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

    # 10MB未満の小ファイルのみ BASE_DIR へ複製（大型Excelは GDRIVE_SYNC_DIR から直接読むため二重保持しない）
    if copy_to_base:
        try:
            if os.path.getsize(target_path) < 10 * 1024 * 1024:
                dst_b = os.path.join(BASE_DIR, os.path.basename(target_path))
                tmp_b = f"{dst_b}.{os.getpid()}.tmp"
                shutil.copy2(target_path, tmp_b)
                os.replace(tmp_b, dst_b)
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
            authed_http = google_auth_httplib2.AuthorizedHttp(creds, http=httplib2.Http(timeout=25))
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

            if "order_r" in fname.lower() or "マスター" in fname:
                master_detected_name = fname

            target_path = os.path.join(GDRIVE_SYNC_DIR, fname)
            is_inventory_or_master = ("ロジザード" in fname or "在庫" in fname or "ランク" in fname or fname.lower().endswith((".xlsx", ".xls", ".json", ".png", ".jpg", ".jpeg", ".pdf")))

            if fname.lower().endswith(".csv") and not is_inventory_or_master:
                drive_csv_names.append(fname)
                if force or not os.path.exists(target_path) or local_meta.get(fid) != mtime:
                    _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=False, is_gsheet=False)
                    local_meta[fid] = mtime
                    downloaded_files.append(fname)
            else:
                if force or not os.path.exists(target_path) or local_meta.get(fid) != mtime:
                    _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=True, is_gsheet=is_gsheet)
                    local_meta[fid] = mtime
                    downloaded_files.append(fname)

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

def _sync_price_revision_master_from_gdrive(force=False):
    """34MB超の『AAAa自動見積書原紙』Excelは価格改定シミュレーターを開いた時だけオンデマンド同期"""
    if os.path.exists(BASE_SHARE):
        return False
    if IS_STAFF_ROLE and (not force):
        if glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*自動見積書原紙*.xls*")) or glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*AAAa*.xls*")):
            return False
    now_ts = time.time()
    last_ts = float(st.session_state.get("_rev_master_sync_ts", 0.0))
    if (not force) and (now_ts - last_ts < 600):
        return False
    service, folder_id = get_gdrive_service_and_folder(timeout_sec=35)
    if not service or not folder_id:
        return False
    try:
        meta_path = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}
        q = f"'{folder_id}' in parents and trashed = false"
        items = service.files().list(
            q=q, fields="files(id, name, mimeType, modifiedTime, shortcutDetails)", pageSize=300,
            supportsAllDrives=True, includeItemsFromAllDrives=True
        ).execute().get("files", [])
        downloaded = False
        for it in items:
            fn = it.get("name", "")
            if not _is_heavy_price_revision_file(fn) or not fn.lower().endswith((".xlsx", ".xls")):
                continue
            fid = it["id"]
            mtime = it.get("modifiedTime", "")
            dst_p = os.path.join(GDRIVE_SYNC_DIR, fn)
            if force or (not os.path.exists(dst_p)) or local_meta.get(fid) != mtime:
                _download_gdrive_file_atomic(service, fid, dst_p, copy_to_base=False, is_gsheet=False)
                local_meta[fid] = mtime
                downloaded = True
        if downloaded:
            _atomic_write_json(meta_path, local_meta, keep_backups=0)
            st.cache_data.clear()
        st.session_state["_rev_master_sync_ts"] = now_ts
        return downloaded
    except Exception:
        st.session_state["_rev_master_sync_ts"] = now_ts - 480
        return False

def _clear_sellersprite_caches_only():
    for _fn_n in ("load_sellersprite_competitor_files", "_get_amz_research_base_cached"):
        _fn_o = globals().get(_fn_n)
        if _fn_o is not None and hasattr(_fn_o, "clear"):
            try:
                _fn_o.clear()
            except Exception:
                pass
    gc.collect()

def _sync_sellersprite_from_gdrive(force=False):
    """『セラースプライト』フォルダ同期：Drive上の軽量Parquetキャッシュが最新なら巨大ExcelをDLせず0.2秒で起動"""
    if os.path.exists(BASE_SHARE):
        return False
    ss_res_dir = os.path.join(GDRIVE_SYNC_DIR, "amazon_research")
    pq_local_p = os.path.join(GDRIVE_SYNC_DIR, "_amz_research_cache.parquet")
    pq_meta_p = os.path.join(GDRIVE_SYNC_DIR, "_amz_research_meta.json")

    if IS_STAFF_ROLE and (not force):
        if os.path.exists(pq_local_p) or glob.glob(os.path.join(ss_res_dir, "*.xls*")):
            return False

    now_ts = time.time()
    last_ts = float(st.session_state.get("_ss_sync_ts", 0.0))
    if (not force) and (now_ts - last_ts < 600):
        return False

    service, folder_id = get_gdrive_service_and_folder(timeout_sec=30)
    if not service or not folder_id:
        return False
    try:
        os.makedirs(ss_res_dir, exist_ok=True)
        meta_path = os.path.join(ss_res_dir, "_ss_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}

        ss_fids = _find_direct_subfolder_ids_global(service, folder_id, "セラースプライト")
        if not ss_fids:
            st.session_state["_ss_sync_ts"] = now_ts
            return False

        excel_items = []
        drive_pq_item = None
        drive_meta_item = None
        for ss_fid in ss_fids:
            for s_it in _list_drive_children_all_global(service, ss_fid):
                smtype = s_it.get("mimeType", "")
                if smtype == "application/vnd.google-apps.folder":
                    continue
                sfname = s_it.get("name", "")
                if sfname == "_amz_research_cache.parquet":
                    drive_pq_item = s_it
                    continue
                if sfname == "_amz_research_meta.json":
                    drive_meta_item = s_it
                    continue
                sis_gsheet = (smtype == "application/vnd.google-apps.spreadsheet")
                if sis_gsheet and not sfname.lower().endswith(".xlsx"):
                    sfname = sfname + ".xlsx"
                if not sfname.lower().endswith((".xlsx", ".xls")):
                    continue
                excel_items.append((s_it["id"], sfname, s_it.get("modifiedTime", ""), sis_gsheet))

        excel_items.sort(key=lambda x: x[1])
        drive_excel_sig = "|".join(f"{fn}_{mt}" for _, fn, mt, _ in excel_items)
        st.session_state["_ss_drive_excel_sig"] = drive_excel_sig

        # ★高速パス：Driveに最新のParquetキャッシュがあれば、巨大Excelを1本もDLせずParquetだけ取得！
        if drive_pq_item and drive_meta_item and excel_items:
            try:
                # すでに手元のParquetがDrive上のExcel一覧と完全一致していれば通信ゼロで終了
                if (not force) and os.path.exists(pq_local_p) and os.path.exists(pq_meta_p):
                    with open(pq_meta_p, "r", encoding="utf-8") as fm_l:
                        lm_j = json.load(fm_l)
                    if lm_j.get("drive_excel_sig") == drive_excel_sig:
                        st.session_state["_ss_sync_ts"] = now_ts
                        return False
                # Drive上のメタJSONだけ先に確認
                tmp_meta_dl = pq_meta_p + ".chk.tmp"
                _download_gdrive_file_atomic(service, drive_meta_item["id"], tmp_meta_dl, copy_to_base=False, is_gsheet=False)
                with open(tmp_meta_dl, "r", encoding="utf-8") as fm_d:
                    dm_j = json.load(fm_d)
                if dm_j.get("drive_excel_sig") == drive_excel_sig:
                    _download_gdrive_file_atomic(service, drive_pq_item["id"], pq_local_p, copy_to_base=False, is_gsheet=False)
                    os.replace(tmp_meta_dl, pq_meta_p)
                    st.session_state["_ss_sync_ts"] = now_ts
                    _clear_sellersprite_caches_only()
                    return True
                try:
                    os.remove(tmp_meta_dl)
                except Exception:
                    pass
            except Exception:
                pass

        # 通常パス：新規／更新されたExcelのみ差分DL
        downloaded = False
        current_names = set()
        for sfid, sfname, smtime, sis_gsheet in excel_items:
            current_names.add(sfname)
            starget_p = os.path.join(ss_res_dir, sfname)
            if force or not os.path.exists(starget_p) or local_meta.get(sfid) != smtime:
                _download_gdrive_file_atomic(service, sfid, starget_p, copy_to_base=False, is_gsheet=sis_gsheet)
                local_meta[sfid] = smtime
                downloaded = True

        for old_sf in glob.glob(os.path.join(ss_res_dir, "*.xls*")):
            if os.path.isfile(old_sf) and os.path.basename(old_sf) not in current_names:
                try:
                    os.remove(old_sf)
                    downloaded = True
                except Exception:
                    pass
        if downloaded or (not os.path.exists(meta_path)):
            _atomic_write_json(meta_path, local_meta, keep_backups=0)
        st.session_state["_ss_sync_ts"] = now_ts
        if downloaded:
            _clear_sellersprite_caches_only()
        return downloaded
    except Exception:
        st.session_state["_ss_sync_ts"] = now_ts - 480
        return False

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
    if LOCAL_MEETING_MODE:
        return False
    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id or not os.path.exists(local_path):
       return False
    try:
        from googleapiclient.http import MediaFileUpload
        target_parent_id = _ensure_gdrive_subfolder_path(service, folder_id, subfolder_parts) if subfolder_parts else folder_id
        fname = drive_filename or os.path.basename(local_path)
        esc_fn = fname.replace("'", "\'")
        q = f"'{target_parent_id}' in parents and name = '{esc_fn}' and trashed = false"
        res = service.files().list(
            q=q, fields="files(id, name)",
            supportsAllDrives=True, includeItemsFromAllDrives=True
        ).execute()
        existing = res.get("files", [])
        media = MediaFileUpload(local_path, resumable=True)
        if existing:
            up_res = service.files().update(
                fileId=existing[0]["id"], media_body=media, fields="id, modifiedTime", supportsAllDrives=True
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
    except Exception:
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
    return (p_ao, m_ao), (p_ng, m_ng), (p_kk, m_kk), (p_hc, m_hc)

@st.cache_resource(show_spinner=False, max_entries=1)
def load_inventory_and_order_data(ao_info, ng_info, kk_info, hc_info):
    logi_map = {}
    for p, _ in [ao_info, ng_info]:
        if p and os.path.exists(p):
            for enc in ["cp932", "shift_jis", "utf-8-sig", "utf-8"]:
                try:
                    ldf = pd.read_csv(p, encoding=enc, low_memory=False)
                    for _, r in ldf.iterrows():
                        sku = str(r.get("商品ID", "")).strip()
                        if not sku or sku in ["nan", "None"]: continue
                        wh = str(r.get("倉庫名", "")).strip()
                        wh_short = "青山" if ("三重" in wh or "青山" in wh) else ("名古屋" if "名古屋" in wh else wh)
                        q_id = int(clean_num(r.get("品質区分ID", 0)))
                        qty = int(clean_num(r.get("在庫数(引当数を含む)", 0)))
                        avail = int(clean_num(r.get("出荷可能数", 0)))
                        inc = int(clean_num(r.get("入荷予定数", 0)))
                        if sku not in logi_map:
                            logi_map[sku] = {
                                "name": str(r.get("商品名", "")).strip(),
                                "wh_set": set(),
                                "good_qty": 0, "avail_qty": 0, "uninspected_qty": 0,
                                "reserved_logi": 0, "defective_qty": 0, "incoming_qty": 0,
                                "aoyama_good": 0, "nagoya_good": 0
                            }
                        if wh_short: logi_map[sku]["wh_set"].add(wh_short)
                        logi_map[sku]["incoming_qty"] += inc
                        if q_id == 1:
                            logi_map[sku]["good_qty"] += qty
                            logi_map[sku]["avail_qty"] += avail
                            if wh_short == "青山": logi_map[sku]["aoyama_good"] += qty
                            elif wh_short == "名古屋": logi_map[sku]["nagoya_good"] += qty
                        elif q_id == 2:
                            logi_map[sku]["uninspected_qty"] += qty
                        elif q_id == 13:
                            logi_map[sku]["reserved_logi"] += qty
                        elif q_id in [3, 4, 7]:
                            logi_map[sku]["defective_qty"] += qty
                    break
                except Exception: continue

    kakuho_sum_map = {}
    kakuho_details_list = []
    p_kk, _ = kk_info
    if p_kk and os.path.exists(p_kk):
        try:
            raw_k = pd.read_excel(p_kk, header=None)
            h_idx = 3
            for i in range(min(15, len(raw_k))):
                row_vals = [str(x).strip() for x in raw_k.iloc[i].values if pd.notna(x)]
                if "商品コード" in row_vals and ("受注残数" in row_vals or "得意先名" in row_vals):
                    h_idx = i
                    break
            kdf = pd.read_excel(p_kk, header=h_idx)
            for _, r in kdf.iterrows():
                sku = str(r.get("商品コード", "")).strip()
                if not sku or sku in ["nan", "None", ""]: continue
                rem_qty = int(clean_num(r.get("受注残数", r.get("数量", 0))))
                if rem_qty == 0 and int(clean_num(r.get("数量", 0))) == 0: continue
                kakuho_sum_map[sku] = kakuho_sum_map.get(sku, 0) + rem_qty
                dt_v = r.get("受注日")
                dt_str = pd.to_datetime(dt_v).strftime("%Y/%m/%d") if pd.notna(dt_v) else ""
                due_v = r.get("納入期日")
                due_str = pd.to_datetime(due_v).strftime("%Y/%m/%d") if pd.notna(due_v) else ""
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
                    "備考": str(r.get("備考", "")).strip() if pd.notna(r.get("備考")) else ""
                })
        except Exception: pass

    hacchu_map = {}
    p_hc, _ = hc_info
    if p_hc and os.path.exists(p_hc):
        try:
            hdf = pd.read_excel(p_hc)
            c_o = next((c for c in hdf.columns if "発注点" in str(c) and "5ヶ月" in str(c)), None)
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

            for _, r in hdf.iterrows():
                sku = str(r.get("品番", "")).strip()
                if not sku or sku in ["nan", "None"]: continue
                hacchu_map[sku] = {
                    "center": str(r.get("商品センター", "")).strip() if pd.notna(r.get("商品センター")) else "",
                    "category": str(r.get("商品区分", "")).strip() if pd.notna(r.get("商品区分")) else "",
                    "color": str(r.get("カラー", "")).strip() if pd.notna(r.get("カラー")) else "",
                    "discontinued": str(r.get("処分品", "")).strip() if pd.notna(r.get("処分品")) else "",
                    "order_point": round(clean_num(r.get(c_o, 0)), 1) if c_o else 0.0,
                    "sheet_logi_stock": int(clean_num(r.get(c_r, 0))) if c_r else 0,
                    "sheet_incoming": int(clean_num(r.get(c_s, 0))) if c_s else 0,
                    "incoming_date": str(r.get(c_u, "")).strip() if (c_u and pd.notna(r.get(c_u))) else "",
                    "sheet_logi_res": int(clean_num(r.get(c_v, 0))) if c_v else 0,
                    "sheet_yayoi_res": int(clean_num(r.get(c_w, 0))) if c_w else 0,
                    "marufuji_res": int(clean_num(r.get(c_y, 0))) if c_y else 0,
                    "ringbell_res": int(clean_num(r.get(c_ac, 0))) if c_ac else 0,
                    "prev_note": str(r.get(c_ad, "")).strip() if (c_ad and pd.notna(r.get(c_ad))) else "",
                    "decision": str(r.get(c_ae, "")).strip() if (c_ae and pd.notna(r.get(c_ae))) else "",
                    "term77_qty": int(clean_num(r.get(c_l, 0))) if c_l else 0
                }
        except Exception: pass

    return logi_map, kakuho_sum_map, pd.DataFrame(kakuho_details_list), hacchu_map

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
def get_order_r_master_info():
    for pat in ["*order_r*マスター*.xls*", "*order_r*.xls*", "*マスター*.xls*"]:
        p, m = find_file_multidir(pat)
        if p:
            return p, m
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

def _fast_read_xlsx_sheet_rows(wb, sheet_name):
    """openpyxl read_only モードで1シートの全行をリストで高速取得（ヘッダ＋データ行）"""
    ws = wb[sheet_name]
    it = ws.iter_rows(values_only=True)
    header = next(it, None)
    if header is None:
        return [], []
    cols = [("" if c is None else str(c).strip()) for c in header]
    rows = list(it)
    return cols, rows

def _build_order_r_parsed_dict(master_path):
    res = {
        "cost_dict": {}, "cust_sku_map": {}, "cust_sku_counts": {}, "default_min_map": {},
        "sku_meta": {}, "grp_map": {}, "rank_df": pd.DataFrame(), "rank_price_map": {},
        "jan_dict": {}, "full_title_dict": {}, "raw_title_dict": {}, "std_price_dict": {},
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

    use_openpyxl_ro = str(master_path).lower().endswith((".xlsx", ".xlsm"))
    if use_openpyxl_ro:
        wb = openpyxl.load_workbook(master_path, read_only=True, data_only=True)
        try:
            s_names = wb.sheetnames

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
                    if not sk or sk in res["sku_meta"]:
                        continue
                    v_spec = _cell(r, i_spec)
                    v_pid = _cell(r, i_pid)
                    res["sku_meta"][sk] = {
                        "商品規格ID": int(clean_num(v_spec)) if (v_spec is not None and str(v_spec).strip() != "") else "",
                        "商品ID": int(clean_num(v_pid)) if (v_pid is not None and str(v_pid).strip() != "") else "",
                        "商品管理番号": clean_code_str(_cell(r, i_mgmt)) or sk,
                        "商品番号": sk,
                    }

            if "加盟店グループ管理" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "加盟店グループ管理")
                i_cn = _col_idx(cols, ["加盟店名"], 0)
                i_gn = _col_idx(cols, ["グループ番号"], 1)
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
                    sk = clean_code_str(_cell(r, 1)) or clean_code_str(_cell(r, 4))
                    if not sk:
                        continue
                    raw_nm = _clean_s(_cell(r, 5))
                    cat_id = _cell(r, 14)
                    jan_str = _extract_jan_13digits(cat_id, raw_nm)
                    if jan_str:
                        res["jan_dict"][sk] = jan_str
                    if raw_nm:
                        res["raw_title_dict"][sk] = raw_nm
                        nm_clean = raw_nm.split("】", 1)[-1] if "】" in raw_nm else raw_nm
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                        res["full_title_dict"][sk] = nm_clean
                    std_p = int(clean_num(_cell(r, 9)))
                    if std_p > 0:
                        res["std_price_dict"][sk] = std_p
                    sell_p = int(clean_num(_cell(r, 8)))
                    if sk not in res["default_min_map"] and 50 <= sell_p < 90000:
                        res["default_min_map"][sk] = sell_p
                    c_val = clean_num(_cell(r, 16))
                    if c_val > 0:
                        res["cost_dict"][sk] = c_val

            if "select" in s_names:
                _, rows = _fast_read_xlsx_sheet_rows(wb, "select")
                for r in rows:
                    sk = clean_code_str(_cell(r, 0)) or clean_code_str(_cell(r, 7))
                    if not sk:
                        continue
                    raw_nm = _clean_s(_cell(r, 8))
                    cat_id = _cell(r, 16)
                    opt_d = _clean_s(_cell(r, 3))
                    jan_str = _extract_jan_13digits(cat_id, opt_d, raw_nm)
                    if jan_str:
                        res["jan_dict"][sk] = jan_str
                    if raw_nm:
                        res["raw_title_dict"][sk] = raw_nm
                        nm_clean = raw_nm.split("】", 1)[-1].strip() if "】" in raw_nm else raw_nm.strip()
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                        res["full_title_dict"][sk] = nm_clean
                    std_p = int(clean_num(_cell(r, 10)))
                    if std_p > 0:
                        res["std_price_dict"][sk] = std_p
                    sell_p = int(clean_num(_cell(r, 11)))
                    if sk not in res["default_min_map"] and 50 <= sell_p < 90000:
                        res["default_min_map"][sk] = sell_p
                    c_val = clean_num(_cell(r, 9))
                    if c_val > 0:
                        res["cost_dict"][sk] = c_val

            if "注文者会社名" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "注文者会社名")
                if cols:
                    res["customer_df"] = pd.DataFrame(rows, columns=cols)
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
                    sk = clean_code_str(_cell(r, 1)) or clean_code_str(_cell(r, 4))
                    if not sk: continue
                    raw_nm = _clean_s(_cell(r, 5))
                    jan_str = _extract_jan_13digits(_cell(r, 14), raw_nm)
                    if jan_str: res["jan_dict"][sk] = jan_str
                    if raw_nm:
                        res["raw_title_dict"][sk] = raw_nm
                        nm_clean = raw_nm.split("】", 1)[-1] if "】" in raw_nm else raw_nm
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                        res["full_title_dict"][sk] = nm_clean
                    std_p = int(clean_num(_cell(r, 9)))
                    if std_p > 0: res["std_price_dict"][sk] = std_p
                    sell_p = int(clean_num(_cell(r, 8)))
                    if sk not in res["default_min_map"] and 50 <= sell_p < 90000: res["default_min_map"][sk] = sell_p
                    c_val = clean_num(_cell(r, 16))
                    if c_val > 0: res["cost_dict"][sk] = c_val
            if "select" in s_names:
                sdf = pd.read_excel(xls, sheet_name="select")
                for r in sdf.itertuples(index=False, name=None):
                    sk = clean_code_str(_cell(r, 0)) or clean_code_str(_cell(r, 7))
                    if not sk: continue
                    raw_nm = _clean_s(_cell(r, 8))
                    jan_str = _extract_jan_13digits(_cell(r, 16), _clean_s(_cell(r, 3)), raw_nm)
                    if jan_str: res["jan_dict"][sk] = jan_str
                    if raw_nm:
                        res["raw_title_dict"][sk] = raw_nm
                        nm_clean = raw_nm.split("】", 1)[-1].strip() if "】" in raw_nm else raw_nm.strip()
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                        res["full_title_dict"][sk] = nm_clean
                    std_p = int(clean_num(_cell(r, 10)))
                    if std_p > 0: res["std_price_dict"][sk] = std_p
                    sell_p = int(clean_num(_cell(r, 11)))
                    if sk not in res["default_min_map"] and 50 <= sell_p < 90000: res["default_min_map"][sk] = sell_p
                    c_val = clean_num(_cell(r, 9))
                    if c_val > 0: res["cost_dict"][sk] = c_val
            if "注文者会社名" in s_names:
                res["customer_df"] = pd.read_excel(xls, sheet_name="注文者会社名")

    # 注文者会社名シートから高速O(1)検索用の会社辞書・加盟店ランク辞書を事前構築
    cdf_cust = res.get("customer_df")
    if isinstance(cdf_cust, pd.DataFrame) and not cdf_cust.empty:
        c_name_col = "加盟店名" if "加盟店名" in cdf_cust.columns else cdf_cust.columns[0]
        rank_col_c = next((c for c in cdf_cust.columns if "加盟店ランク" in str(c)), None)
        if rank_col_c is None:
            rank_col_c = next((c for c in cdf_cust.columns if "ランク" in str(c)), None)
        extra_rks = {rk for (_, rk) in res["rank_price_map"].keys()}
        seen_opts = set()
        for r_dict in cdf_cust.to_dict("records"):
            cn = _clean_s(r_dict.get(c_name_col, ""))
            if not cn:
                continue
            if cn not in seen_opts:
                seen_opts.add(cn)
                res["cust_options"].append(cn)
            res["cust_lookup"][cn] = r_dict
            norm_cn = _norm_comp_key_strict(cn)
            if norm_cn and norm_cn not in res["cust_lookup_norm"]:
                res["cust_lookup_norm"][norm_cn] = r_dict
            if rank_col_c is not None:
                rk_norm = _normalize_cust_rank_label(r_dict.get(rank_col_c), extra_valid_ranks=extra_rks)
                if rk_norm:
                    res["cust_rank_map"][cn] = rk_norm
                    if norm_cn:
                        res["cust_rank_map"][norm_cn] = rk_norm
    return res

@st.cache_resource(show_spinner=False, max_entries=1)
def _load_order_r_all_sheets(master_path, master_mtime):
    if not master_path or not os.path.exists(master_path):
        return None
    import pickle
    try:
        sig = (os.path.basename(master_path), int(master_mtime or 0), os.path.getsize(master_path), "v2")
    except Exception:
        sig = None
    pkl_path = os.path.join(GDRIVE_SYNC_DIR, "_order_r_master_cache_v2.pkl")
    if sig is not None and os.path.exists(pkl_path):
        try:
            with open(pkl_path, "rb") as fp_r:
                cached = pickle.load(fp_r)
            if isinstance(cached, dict) and cached.get("_sig") == sig and isinstance(cached.get("data"), dict):
                return cached["data"]
        except Exception:
            pass
    try:
        res = _build_order_r_parsed_dict(master_path)
        if sig is not None:
            try:
                tmp_pkl = f"{pkl_path}.{os.getpid()}.tmp"
                with open(tmp_pkl, "wb") as fp_w:
                    pickle.dump({"_sig": sig, "data": res}, fp_w, protocol=pickle.HIGHEST_PROTOCOL)
                os.replace(tmp_pkl, pkl_path)
            except Exception:
                pass
        gc.collect()
        return res
    except Exception:
        return None

def get_cost_master_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    return find_file_multidir("*原価*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_cost_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and m_data["cost_dict"]:
            return m_data["cost_dict"]
    cost_dict = {}
    if file_path and os.path.exists(file_path):
        try:
            cdf = pd.read_excel(file_path)
            c_sku = [c for c in cdf.columns if any(k in str(c) for k in ['商品管理', 'SKU', 'コード', '品番', '商品番号'])]
            c_cost = [c for c in cdf.columns if '原価' in str(c)]
            sku_col = c_sku[0] if c_sku else cdf.columns[0]
            cost_col = c_cost[0] if c_cost else (cdf.columns[1] if len(cdf.columns) > 1 else None)
            if cost_col:
                for _, r in cdf.iterrows():
                    sk = clean_code_str(r[sku_col])
                    co = clean_num(r[cost_col])
                    if sk: cost_dict[sk] = co
        except Exception: pass
    return cost_dict

def get_member_price_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    p, m = find_file_multidir("*加盟店価格*.xls*", exclude_substr="加盟店価格データ")
    if p: return p, m
    return find_file_multidir("*加盟店価格*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_member_price_master_v2(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and (m_data["cust_sku_map"] or m_data["default_min_map"]):
            return m_data["cust_sku_map"], m_data["default_min_map"]
    cust_sku_map, default_min_map = {}, {}
    if file_path and os.path.exists(file_path):
        try:
            mdf = pd.read_excel(file_path)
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
        except Exception: pass
    return cust_sku_map, default_min_map

def get_lotmember_template_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    return find_file_multidir("*加盟店価格データ*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_lotmember_sku_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and m_data["sku_meta"]:
            return m_data["sku_meta"]
    sku_meta = {}
    if file_path and os.path.exists(file_path):
        try:
            ldf = pd.read_excel(file_path)
            for _, r in ldf.drop_duplicates(subset=['商品番号']).iterrows():
                sk = clean_code_str(r.get('商品番号', ''))
                if not sk: continue
                sku_meta[sk] = {
                    '商品規格ID': int(clean_num(r.get('商品規格ID', 0))) if pd.notna(r.get('商品規格ID')) else "",
                    '商品ID': int(clean_num(r.get('商品ID', 0))) if pd.notna(r.get('商品ID')) else "",
                    '商品管理番号': clean_code_str(r.get('商品管理番号', sk)) or sk,
                    '商品番号': sk
                }
        except Exception: pass
    return sku_meta

def get_member_group_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    return find_file_multidir("*加盟店グループ管理*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_member_group_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and m_data["grp_map"]:
            return m_data["grp_map"]
    grp_map = {}
    if file_path and os.path.exists(file_path):
        try:
            gdf = pd.read_excel(file_path)
            for _, r in gdf.iterrows():
                c_name = str(r.get('加盟店名', '')).strip()
                if not c_name or c_name == 'nan': continue
                g_no = clean_code_str(r.get('グループ番号', ''))
                m_cd = clean_code_str(r.get('加盟店コード', ''))
                grp_map[c_name] = {'group_no': g_no, 'member_code': m_cd}
                norm_c = re.sub(r'[\s\u3000\xa0]+', '', c_name)
                if norm_c not in grp_map:
                    grp_map[norm_c] = {'group_no': g_no, 'member_code': m_cd}
        except Exception: pass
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
    for item in items_list:
        sk = str(item.get("商品コード", "")).strip()
        if not sk: continue
        if default_ctrl in ["n", "u"]:
            ctrl = default_ctrl
        else:
            reg_str = str(item.get("登録区分", "更新 (u)"))
            ctrl = "n" if ("n" in reg_str.lower() or "新規" in reg_str) else "u"
        raw_p = item.get("登録単価", item.get("見積単価", 0))
        u_price = int(clean_num(raw_p))
        meta = (sku_meta_dict or {}).get(sk, {'商品規格ID': '', '商品ID': '', '商品管理番号': sk, '商品番号': sk})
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
    return find_file_multidir("*注文者会社名*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_customer_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and not m_data["customer_df"].empty:
            return m_data["customer_df"]
    if file_path and os.path.exists(file_path):
        try: return pd.read_excel(file_path)
        except Exception: pass
    return pd.DataFrame()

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

def load_saved_quotes(prefer_drive=False):
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive("saved_estimates.json", list)
        if remote is not None:
            return remote
    data = _load_newest_json_from_paths(
        [SAVED_QUOTES_FILE, LOCAL_QUOTES_FILE, os.path.join(GDRIVE_SYNC_DIR, "saved_estimates.json")],
        expected_type=list
    )
    return data if data is not None else []

def save_quotes_list(q_list):
    target_f = SAVED_QUOTES_FILE if os.path.exists(os.path.dirname(SAVED_QUOTES_FILE)) else LOCAL_QUOTES_FILE
    try:
        _atomic_write_json(target_f, q_list, keep_backups=3)
        _mirror_json_to_sync_cache(q_list, "saved_estimates.json")
        upload_file_to_gdrive(target_f, "saved_estimates.json")
    except Exception:
        try:
            _atomic_write_json(LOCAL_QUOTES_FILE, q_list, keep_backups=3)
            _mirror_json_to_sync_cache(q_list, "saved_estimates.json")
            upload_file_to_gdrive(LOCAL_QUOTES_FILE, "saved_estimates.json")
        except Exception:
            pass

def upsert_saved_quote(est_obj):
    """保存直前に最新JSONを読み直し、対象見積1件だけをマージ追加・更新する"""
    latest = load_saved_quotes(prefer_drive=True)
    new_item = dict(est_obj)
    if not new_item.get("uid"):
        new_item["uid"] = f"est_{_now_jst_safe().strftime('%Y%m%d%H%M%S%f')}"
    t_uid = _estimate_uid(new_item)
    merged = [x for x in latest if _estimate_uid(x) != t_uid]
    merged.insert(0, new_item)
    save_quotes_list(merged)
    return merged

def delete_saved_quote(est_obj):
    """保存直前に最新JSONを読み直し、対象見積1件だけを安全に削除する"""
    latest = load_saved_quotes(prefer_drive=True)
    t_uid = _estimate_uid(est_obj)
    merged = [x for x in latest if _estimate_uid(x) != t_uid]
    save_quotes_list(merged)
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
    latest = load_saved_meeting_sheet_data(prefer_drive=True)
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

    cust_k_sei = str(est_data.get("cust_kana_sei", "") or "").strip() or _m_val(["責任者姓カナ", "注文者お名前(フリガナ・姓)"], "ゴタントウシャ")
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

    # 職種コード・クーポン名（ランク名）を6〜7行目と同じルールで取得
    job_code = clean_code_str(est_data.get("cust_job_id", "") or _m_val(["職種", "職種ID", "注文者職種", "加盟店コード"], ""))
    if not job_code and "member_group_master_dict" in globals():
        g_info = lookup_group_info_by_comp(comp_raw, member_group_master_dict)
        job_code = clean_code_str(g_info.get("member_code", ""))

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

    loaded_pqs = []
    for cf in cache_candidates:
        if os.path.exists(cf):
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
        "キャンペーン名", "原価根拠", "整理方針", "ROAS帯", "ターゲティング", "NEWS区分", "商品概要", "備考", "受注番号", "SKU", "タイトル", "社内商品名", "フルフィルメントセンター", "配送業者", "追跡番号", "都道府県", "商品管理番号", "親ジャンル", "ジャンル", "売れない原因・診断詳細", "推奨改善アクション"
    }
    narrow_cols = {"番号", "順位", "優先"}

    header_cells = []
    for c in df_data.columns:
        align = 'center' if c in center_cols else ('left' if c in left_cols else 'right')
        w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
        header_cells.append(f"<th style='border:1px solid #cbd5e1; padding:8px 10px; background:#f1f5f9; text-align:{align}; {w_style} white-space:nowrap;'>{c}</th>")
    header_html = "".join(header_cells)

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
            cells.append(f"<td style='border:1px solid #e2e8f0; padding:6px 10px; text-align:{align}; {w_style} font-variant-numeric:tabular-nums; {style_extra} {_tot_fw} white-space:nowrap;'>{val_str}</td>")
        body_rows.append(f"<tr style='background:{bg};'>{''.join(cells)}</tr>")

    table_html = f"""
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

            if c == "得意先名":
                safe_c = val_str.replace('"', '&quot;')
                cells.append(f"<td style='text-align:left; width:{w_px}; min-width:{w_px}; max-width:{w_px};' title=\"{safe_c}\"><span class='cust-link' data-cust=\"{safe_c}\">🔍 {val_str}</span></td>")
            else:
                cells.append(f"<td style='text-align:{align}; width:{w_px}; min-width:{w_px}; max-width:{w_px}; {style_extra}'>{val_str}</td>")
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
            st_nm = str(od.get("order_status_name", "")).strip()
            if "キャンセル" in st_nm or "取消" in st_nm:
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
        if m_data and (m_data.get("sku_meta") or m_data.get("grp_map")):
            lotmember_sku_meta_dict = m_data["sku_meta"]
            member_group_master_dict = m_data["grp_map"]
        else:
            _lp, _lm = get_lotmember_template_file_info()
            lotmember_sku_meta_dict = load_lotmember_sku_master(_lp, _lm)
            _gp, _gm = get_member_group_file_info()
            member_group_master_dict = load_member_group_master(_gp, _gm)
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
                c_name_col = "加盟店名" if "加盟店名" in customer_master_df.columns else customer_master_df.columns[0]
                rank_col_c = next((c for c in customer_master_df.columns if "加盟店ランク" in str(c) or "ランク" in str(c)), None)
                opts, lk, lkn, rkm = ["（手動入力）"], {}, {}, {}
                seen_o = set()
                for r_d in customer_master_df.to_dict("records"):
                    cn = str(r_d.get(c_name_col, "") or "").strip()
                    if not cn or cn.lower() == "nan": continue
                    if cn not in seen_o:
                        seen_o.add(cn)
                        opts.append(cn)
                    lk[cn] = r_d
                    ncn = _norm_comp_key_strict(cn)
                    if ncn and ncn not in lkn: lkn[ncn] = r_d
                    if rank_col_c is not None:
                        rn = _normalize_cust_rank_label(r_d.get(rank_col_c))
                        if rn:
                            rkm[cn] = rn
                            if ncn: rkm[ncn] = rn
                est_cust_options, est_cust_lookup, est_cust_lookup_norm, est_cust_rank_map = opts, lk, lkn, rkm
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

def ensure_inventory_masters():
    global logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map
    if "inventory" not in _loaded_master_flags:
        logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map = load_inventory_and_order_data(ao_info, ng_info, kk_info, hc_info)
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

_cur_bm_staff_preview = "" if st.session_state.get("_bookmark_staff_sel", "（指定なし）") == "（指定なし）" else st.session_state.get("_bookmark_staff_sel", "")
is_mobile_view = bool(st.session_state.get("mobile_opt_toggle", False))
if not _is_mtg_proj_clean:
    st.markdown(
        build_sync_health_bar_html(_max_yayoi_dt, ao_info[1], ng_info[1], active_staff=_cur_bm_staff_preview),
        unsafe_allow_html=True
    )

    col_status, col_mob_toggle, col_upload = st.columns([2.4, 1.0, 1.8])
    with col_status:
        _diag_msg = st.session_state.get("_gdrive_diag", "同期ステータス未実行")
        st.caption(f"📊 **反映済データ最新日: {_max_dt_str}** （全 {len(df):,} 行）\n\n🔍 {_diag_msg}")
    with col_mob_toggle:
        is_mobile_view = st.toggle("📱 スマホ最適化表示", value=False, key="mobile_opt_toggle")
    with col_upload:
        if LOCAL_MEETING_MODE:
            if st.button("🔄 ローカル最新データに再読込", type="primary", use_container_width=True, key="top_local_reload_btn"):
                clear_all_app_caches()
                st.rerun()
            st.caption("⚡ ローカル会議モード（自動同期OFF）")
        elif IS_STAFF_ROLE:
            if st.button("🔄 最新データに更新（手動差分同期）", type="primary", use_container_width=True, key="staff_manual_diff_sync_btn"):
                with st.spinner("最新ファイルを差分確認しています..."):
                    sync_all_from_gdrive(force=False, ignore_interval=True)
                    st.session_state["_just_gdrive_sync_msg"] = st.session_state.get("_gdrive_diag", "")
                st.rerun()
            st.caption("※スタッフは自動同期OFFで高速動作中（最新化したい時だけ押してください）")
        if IS_ADMIN_ROLE:
            with st.expander("🔑 管理人メニュー：同期・データ追加・バックアップ", expanded=False):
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

                up_tab1, up_tab2, up_tab3 = st.tabs([
                    "📄 売上CSV追加",
                    "📦 在庫・確保更新",
                    "💾 バックアップ"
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
                    st.caption("ロジザード在庫csv（青山・名古屋）、在庫確保.xlsx、発注検討表.xlsx、order_r（マスター）.xlsxを最新に上書きします。")
                    inv_up_files = st.file_uploader("在庫・確保・マスターファイルを選択", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="inv_uploader_widget")
                    if inv_up_files and st.button("📁 データを最新に更新", type="primary", use_container_width=True):
                        for iuf in inv_up_files:
                            fn = iuf.name
                            save_name = fn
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
                        st.success("✅ データを更新しました！")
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
        '🛒 アマゾン日別注文数＆利益計算出力',
        '📦 Amazon注文・FBA出荷実績（SP-API）',
        '📢 Amazon広告ROAS・損益分岐分析',
        '🔍 Amazon売れ筋リサーチ',
        '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)',
    ],
    "🧮 見積・価格改定": [
        '🧮 簡易見積＆利益シミュレーター',
        '🚀 次回値上げ・価格改定シミュレーター',
        '🏷️ ランク価格マスタ一覧',
    ],
    "💡 企画・個別会議シート": [
        '💡 商品提案・進捗管理',
        '📊 営業会議用：上位社 売上比較シート',
        '📑 営業会議用：上位客先別売上実績',
    ],
}
VIEW_MODES = [m for modes in VIEW_CATEGORIES.values() for m in modes]

_qp_view_raw = st.query_params.get("view", "")
_qp_view = _qp_view_raw[0] if isinstance(_qp_view_raw, list) else str(_qp_view_raw)
if _qp_view == '🚚 Amazon FBA出荷実績（SP-API）':
    _qp_view = '📦 Amazon注文・FBA出荷実績（SP-API）'
if st.session_state.get("active_view_mode") == '🚚 Amazon FBA出荷実績（SP-API）':
    st.session_state["active_view_mode"] = '📦 Amazon注文・FBA出荷実績（SP-API）'
if "active_view_mode" not in st.session_state or st.session_state["active_view_mode"] not in VIEW_MODES:
    _default_home_view = '🏛️ 営業会議ダッシュボード（統合版）' if LOCAL_MEETING_MODE else '🏢 得意先別ランキング'
    st.session_state["active_view_mode"] = _qp_view if _qp_view in VIEW_MODES else _default_home_view

# ★ Phase 2: サイドバー（マイ担当者URLブックマーク ＋ 4カテゴリメニュー）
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
    st.markdown("### 🧭 ナビゲーション")
    _bm_opts = ["（指定なし）"] + _valid_staff_names
    if st.session_state.get("_bookmark_staff_sel") not in _bm_opts:
        st.session_state["_bookmark_staff_sel"] = "（指定なし）"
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

    st.markdown("---")
    _cur_active_view = st.session_state["active_view_mode"]
    for _cat_idx, (_cat_name, _cat_modes) in enumerate(VIEW_CATEGORIES.items()):
        st.markdown(f"<div class='sb-cat-title'>{_cat_name}</div>", unsafe_allow_html=True)
        for _m_idx, _m_name in enumerate(_cat_modes):
            _is_cur = (_m_name == _cur_active_view)
            if st.button(
                _m_name,
                key=f"sb_nav_btn_{_cat_idx}_{_m_idx}",
                type="primary" if _is_cur else "secondary",
                use_container_width=True
            ):
                if not _is_cur:
                    st.session_state["active_view_mode"] = _m_name
                    st.session_state["main_view_mode_sel"] = _m_name
                    try:
                        st.query_params["view"] = _m_name
                    except Exception:
                        pass
                    st.rerun()

    st.markdown("---")
    _sb_auto_close_on = st.toggle(
        "⏱️ 10秒でサイドバーを自動収納",
        value=True,
        key="sb_auto_close_10s_toggle",
        help="サイドバー上で操作がない状態が10秒続くと自然に閉じます（左上の「≫」からいつでも再表示できます）。"
    )

# サイドバー10秒自動収納コントローラ（操作中・ホバー移動中はカウントリセット、10秒無操作で自然に閉じる）
components.html(f"""<script>
(function() {{
  try {{
    var pWin = window.parent;
    var pDoc = pWin.document;
    var ENABLED = {"true" if _sb_auto_close_on else "false"};
    var DELAY_MS = 10000;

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

    function bindEvents(sb) {{
      if (!sb || state.boundSidebar === sb) return;
      state.boundSidebar = sb;
      var touchFn = function() {{ state.lastActive = Date.now(); }};
      ['mousemove', 'mousedown', 'click', 'keydown', 'wheel', 'touchstart'].forEach(function(ev) {{
        sb.addEventListener(ev, touchFn, {{ passive: true }});
      }});
    }}

    if (state.timerId) {{
      pWin.clearInterval(state.timerId);
    }}
    state.timerId = pWin.setInterval(function() {{
      var sb = findSidebar();
      if (!sb) return;
      bindEvents(sb);
      var expNow = isExpanded(sb);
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
elif view_type == '🚀 次回値上げ・価格改定シミュレーター':
    ensure_cost_master()
    ensure_member_price_master()
    ensure_lotmember_and_group_masters()
    ensure_jan_master()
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

try:
    if _qp_view != view_type:
        st.query_params["view"] = view_type
except Exception:
    pass

if view_type == '🏛️ 営業会議ダッシュボード（統合版）':
    quick_choice = '当月'
else:
    col_top1, col_top2 = st.columns([1.6, 2])
    with col_top1:
        if is_mobile_view:
            _mob_idx = VIEW_MODES.index(view_type) if view_type in VIEW_MODES else 0
            _mob_view = st.selectbox("📂 表示モード切替", VIEW_MODES, index=_mob_idx, key="mobile_view_mode_sel")
            if _mob_view != view_type:
                st.session_state["active_view_mode"] = _mob_view
                try:
                    st.query_params["view"] = _mob_view
                except Exception:
                    pass
                st.rerun()
        else:
            st.markdown(
                f"<div class='active-mode-banner'>{_active_cat_name} &nbsp;›&nbsp; {view_type}</div>",
                unsafe_allow_html=True
            )

    with col_top2:
        if view_type == '🧮 簡易見積＆利益シミュレーター':
            st.write("")
            jan_status = f"JAN: **{len(jan_master_dict):,} 件**" if jan_master_dict else "⚠️ JAN未検出"
            hanko_status = "角印: **読込完了**" if hanko_bytes else "⚠️ 印鑑未検出"
            grp_status = f"グループ管理: **{len(member_group_master_dict):,} 件**" if member_group_master_dict else "⚠️ グループ未検出"
            st.info(f"📁 原価: **{len(cost_master_dict):,} 件** | {grp_status} | {jan_status} | {hanko_status}")
            quick_choice = '当月'
        elif view_type == '🏭 在庫・確保数＆発注検討アラート':
            st.write("")
            st.info(f"📦 ロジザード登録: **{len(logi_inv_map):,} 品番** | 🔒 弥生確保: **{len(yayoi_kakuho_map):,} 品番** | 📋 発注検討表: **{len(hacchu_master_map):,} 品番**")
            quick_choice = '当月'
        elif view_type in ['⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)', '🚀 次回値上げ・価格改定シミュレーター', '📢 Amazon広告ROAS・損益分岐分析', '🔍 Amazon売れ筋リサーチ', '📦 Amazon注文・FBA出荷実績（SP-API）', '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)']:
            st.write("")
            quick_choice = '当月'
        else:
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

def parse_month_day_from_csv_name(fname, default_month=None):
    bname = os.path.basename(fname)
    # Amazonセラーセントラル標準の BusinessReport-DD-MM-YY.csv はダウンロード日（日-月-年）であり
    # MM-DD として誤認しないよう除外（アップロード時に明示的な対象日を指定して {M}-{D}.csv 保存する）
    if re.match(r'^BusinessReport[-_]\d{2}[-_]\d{2}[-_]\d{2,4}\.csv$', bname, re.IGNORECASE):
        return None, None
    m_ymd = re.search(r'20\d{2}[年/\-_](\d{1,2})[月/\-_](\d{1,2})', bname)
    if m_ymd: return int(m_ymd.group(1)), int(m_ymd.group(2))
    m_md = re.search(r'(?<!\d)(\d{1,2})[月/\-_](\d{1,2})(?!\d)', bname)
    if m_md: return int(m_md.group(1)), int(m_md.group(2))
    m_d = re.search(r'^(\d{1,2})日?\.csv$', bname, re.IGNORECASE)
    if m_d and default_month: return int(default_month), int(m_d.group(1))
    return None, None

def parse_ymd_from_daily_csv_path(fpath, default_year=None, default_month=None):
    """
    日別CSVのフルパス（例: アマゾン売上/日別/2026年/12月/12-3.csv や 2025年/5月/5.csv）から
    (year, month, day) を正確に抽出する。
    """
    norm_p = str(fpath).replace("\\", "/")
    bname = norm_p.rsplit("/", 1)[-1]
    dir_p = norm_p.rsplit("/", 1)[0] if "/" in norm_p else ""
    if re.match(r'^BusinessReport[-_]\d{2}[-_]\d{2}[-_]\d{2,4}\.csv$', bname, re.IGNORECASE):
        return None, None, None

    # フォルダパスから年・月を抽出（例: .../2025年/11月/... または .../2025/11/...）
    y_path, m_path = None, None
    m_yp = re.search(r'(?:^|/)(20\d{2})年?(?:/|$)', dir_p)
    if m_yp:
        y_path = int(m_yp.group(1))
    m_mp = re.search(r'(?:^|/)(1[0-2]|0?[1-9])月(?:/|$)', dir_p)
    if m_mp:
        m_path = int(m_mp.group(1))

    # ファイル名から年月日を抽出
    m_ymd = re.search(r'(20\d{2})[年/\-_](\d{1,2})[月/\-_](\d{1,2})', bname)
    if m_ymd:
        y_i, m_i, d_i = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        if 1 <= m_i <= 12 and 1 <= d_i <= 31:
            return y_i, m_i, d_i

    m_md = re.search(r'(?<!\d)(\d{1,2})[月/\-_](\d{1,2})日?(?!\d)', bname)
    if m_md:
        m_i, d_i = int(m_md.group(1)), int(m_md.group(2))
        if 1 <= m_i <= 12 and 1 <= d_i <= 31:
            y_res = y_path if y_path is not None else default_year
            if y_res is None and os.path.exists(fpath):
                try:
                    mt_d = (datetime.utcfromtimestamp(os.path.getmtime(fpath)) + timedelta(hours=9)).date()
                    y_res = mt_d.year
                    if m_i == 12 and mt_d.month == 1:
                        y_res -= 1
                    elif m_i == 1 and mt_d.month == 12:
                        y_res += 1
                except Exception:
                    y_res = _infer_fiscal_year_for_month(m_i)
            elif y_res is None:
                y_res = _infer_fiscal_year_for_month(m_i)
            return y_res, m_i, d_i

    m_d = re.search(r'^(\d{1,2})日?\.csv$', bname, re.IGNORECASE)
    if m_d:
        d_i = int(m_d.group(1))
        m_res = m_path if m_path is not None else default_month
        y_res = y_path if y_path is not None else default_year
        if m_res and 1 <= m_res <= 12 and 1 <= d_i <= 31:
            if y_res is None:
                y_res = _infer_fiscal_year_for_month(m_res)
            return y_res, m_res, d_i

    return None, None, None

def read_seller_daily_business_report(f_obj):
    for enc in ["utf-8-sig", "utf-8", "cp932", "shift_jis"]:
        try:
            if hasattr(f_obj, "seek"): f_obj.seek(0)
            d = pd.read_csv(f_obj, encoding=enc, low_memory=False)
            if d.empty: continue
            c_child = next((c for c in d.columns if "子" in str(c) and "ASIN" in str(c)), None)
            if not c_child: c_child = next((c for c in d.columns if "ASIN" in str(c)), d.columns[1] if len(d.columns) > 1 else d.columns[0])
            c_sku = next((c for c in d.columns if str(c).strip().upper() == "SKU"), None)
            c_qty = next((c for c in d.columns if ("注文された商品点数" in str(c) or "注文点数" in str(c)) and "B2B" not in str(c)), None)
            if not c_qty: c_qty = next((c for c in d.columns if "注文された商品点数" in str(c) or "注文点数" in str(c)), None)
            c_sales = next((c for c in d.columns if "注文商品の売上額" in str(c) and "B2B" not in str(c)), None)
            c_sess = next((c for c in d.columns if "セッション数" in str(c) and "B2B" not in str(c)), None)
            c_pv = next((c for c in d.columns if "ページビュー" in str(c) and "B2B" not in str(c)), None)
            c_buybox = next((c for c in d.columns if "おすすめ出品" in str(c) and "B2B" not in str(c)), None)
            c_title = next((c for c in d.columns if "タイトル" in str(c) or "商品名" in str(c)), None)

            rows = []
            for _, r in d.iterrows():
                asin = str(r.get(c_child, "")).strip()
                sku_raw = str(r.get(c_sku, "")).strip() if c_sku else ""
                if sku_raw in ["nan", "None"]: sku_raw = ""
                if (not asin or asin in ["nan", "None"]) and not sku_raw: continue
                qty = int(clean_num(r.get(c_qty, 0))) if c_qty else 0
                sales = int(clean_num(r.get(c_sales, 0))) if c_sales else 0
                sess = int(clean_num(r.get(c_sess, 0))) if c_sess else 0
                pv = int(clean_num(r.get(c_pv, 0))) if c_pv else 0
                bb_raw = str(r.get(c_buybox, "0")).strip() if c_buybox else "0"
                bb_val = clean_num(bb_raw) / 100.0 if "%" in bb_raw or clean_num(bb_raw) > 1.0 else clean_num(bb_raw)
                rows.append({
                    "asin": asin, "sku": sku_raw, "raw_title": str(r.get(c_title, "")).strip() if c_title else "",
                    "qty": qty, "sales": sales, "sess": sess, "pv": pv, "buybox": bb_val, "raw_row": r.to_dict()
                })
            return pd.DataFrame(rows), d
        except Exception: continue
    return pd.DataFrame(), pd.DataFrame()

def _load_amazon_sp_api_config():
    """SP-API認証情報を st.secrets または amazon_sp_config.json（Gドライブ/ローカル）から取得する"""
    try:
        cid = str(st.secrets.get("sp_api_client_id", "") or "").strip()
        csec = str(st.secrets.get("sp_api_client_secret", "") or "").strip()
        rtok = str(st.secrets.get("sp_api_refresh_token", "") or "").strip()
        if not (cid and csec and rtok) and "amazon_sp_api" in st.secrets:
            sec_d = dict(st.secrets["amazon_sp_api"])
            cid = str(sec_d.get("client_id", "") or "").strip()
            csec = str(sec_d.get("client_secret", "") or "").strip()
            rtok = str(sec_d.get("refresh_token", "") or "").strip()
        if cid and csec and rtok:
            return {"client_id": cid, "client_secret": csec, "refresh_token": rtok}, "st.secrets"
    except Exception:
        pass

    cands = [
        p for p in [
            os.path.join(BASE_SHARE, "amazon_sp_config.json"),
            os.path.join(GDRIVE_SYNC_DIR, "amazon_sp_config.json"),
            os.path.join(BASE_DIR, "amazon_sp_config.json"),
        ]
        if os.path.exists(p)
    ]
    cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    for cp in cands:
        try:
            with open(cp, "r", encoding="utf-8") as fp:
                cfg = json.load(fp)
            cid = str(cfg.get("client_id", "") or "").strip()
            csec = str(cfg.get("client_secret", "") or "").strip()
            rtok = str(cfg.get("refresh_token", "") or "").strip()
            if cid and csec and rtok:
                return {"client_id": cid, "client_secret": csec, "refresh_token": rtok}, os.path.basename(cp)
        except Exception:
            continue
    return None, ""


def _calc_sp_tax_inc_amount(item_price, item_tax):
    p = float(item_price or 0.0)
    t = float(item_tax or 0.0)
    if p <= 0 or t <= 0:
        return p + max(0.0, t) if p <= 0 else p
    diff_ext_10 = abs(t - p * 0.10)
    diff_inc_10 = abs(t - p * (10.0 / 110.0))
    diff_ext_8 = abs(t - p * 0.08)
    diff_inc_8 = abs(t - p * (8.0 / 108.0))
    if min(diff_ext_10, diff_ext_8) < min(diff_inc_10, diff_inc_8):
        return p + t
    return p


def _parse_sp_all_orders_tsv_app(raw_bytes):
    import csv as _csv_mod
    from datetime import timezone as _tz_mod
    if not raw_bytes:
        return []
    text = None
    for enc in ("utf-8-sig", "cp932", "shift_jis", "utf-8"):
        try:
            text = raw_bytes.decode(enc)
            break
        except Exception:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    jst_tz = _tz_mod(timedelta(hours=9))
    reader = _csv_mod.DictReader(io.StringIO(text), delimiter="\t")
    rows = []
    for r in reader:
        rl = {str(k or "").strip().lower(): str(v or "").strip() for k, v in r.items()}
        oid = rl.get("amazon-order-id", "")
        sku = rl.get("sku", "")
        if not oid and not sku:
            continue
        ord_st = rl.get("order-status", "").lower()
        itm_st = rl.get("item-status", "").lower()
        if "cancel" in ord_st or "cancel" in itm_st:
            continue
        sales_ch = rl.get("sales-channel", "")
        if sales_ch and "non-amazon" in sales_ch.lower():
            continue
        qty = int(round(clean_num(rl.get("quantity", "0"))))
        if qty <= 0:
            continue

        item_price = clean_num(rl.get("item-price", "0"))
        item_tax = clean_num(rl.get("item-tax", "0"))
        ship_price = clean_num(rl.get("shipping-price", "0"))
        tax_inc_amt = _calc_sp_tax_inc_amount(item_price, item_tax)

        p_raw = rl.get("purchase-date", "")
        p_dt_jst, p_ymd = p_raw, p_raw[:10]
        if p_raw:
            try:
                dt_o = datetime.fromisoformat(p_raw.replace("Z", "+00:00"))
                if dt_o.tzinfo is None:
                    dt_o = dt_o.replace(tzinfo=_tz_mod.utc)
                dt_j = dt_o.astimezone(jst_tz)
                p_dt_jst = dt_j.strftime("%Y/%m/%d %H:%M:%S")
                p_ymd = dt_j.strftime("%Y-%m-%d")
            except Exception:
                pass

        rows.append({
            "order_id": oid,
            "purchase_dt_jst": p_dt_jst,
            "purchase_ymd": p_ymd,
            "order_status": rl.get("order-status", ""),
            "item_status": rl.get("item-status", ""),
            "sku": sku or rl.get("asin", ""),
            "asin": rl.get("asin", ""),
            "title": rl.get("product-name", "") or sku,
            "qty": qty,
            "currency": rl.get("currency", "JPY") or "JPY",
            "amount": tax_inc_amt,
            "item_tax": item_tax,
            "shipping_price": ship_price,
            "is_b2b": rl.get("is-business-order", "").lower() in ("true", "1", "yes"),
            "fulfillment_channel": rl.get("fulfillment-channel", ""),
            "ship_service_level": rl.get("ship-service-level", ""),
            "ship_state": rl.get("ship-state", ""),
            "sales_channel": sales_ch or "Amazon.co.jp",
        })
    return rows


def _fetch_sp_api_realtime_orders_for_month(y_int, m_int, fallback_price_map=None, progress_cb=None):
    """Amazon SP-APIから対象月のリアルタイム全注文を取得し、注文明細CSV＆SKU集計CSVを即時保存する"""
    import calendar as _cal_mod
    import gzip as _gzip_mod
    import urllib.request as _ureq
    import urllib.parse as _uparse
    import urllib.error as _uerr

    cfg, cfg_src = _load_amazon_sp_api_config()
    if not cfg:
        return False, "SP-API認証設定（`amazon_sp_config.json` または `st.secrets` の `sp_api_*`）が見つかりません。"

    def _sp_http(url, method="GET", headers=None, data_bytes=None, timeout=45):
        for attempt in range(4):
            req = _ureq.Request(url, data=data_bytes, headers=dict(headers or {}), method=method)
            try:
                with _ureq.urlopen(req, timeout=timeout) as resp:
                    return resp.status, resp.read()
            except _uerr.HTTPError as e:
                eb = b""
                try:
                    eb = e.read()
                except Exception:
                    pass
                if e.code in (429, 500, 502, 503, 504) and attempt < 3:
                    time.sleep(min(30, (attempt + 1) * 6))
                    continue
                return e.code, eb
            except Exception:
                if attempt < 3:
                    time.sleep(4)
                    continue
                raise
        return 500, b""

    try:
        if progress_cb:
            progress_cb(f"🔑 SP-API認証トークン取得中（{cfg_src}）...")
        tok_payload = _uparse.urlencode({
            "grant_type": "refresh_token",
            "refresh_token": cfg["refresh_token"],
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
        }).encode("utf-8")
        st_tok, b_tok = _sp_http(
            "https://api.amazon.com/auth/o2/token",
            method="POST",
            headers={"Content-Type": "application/x-www-form-urlencoded;charset=UTF-8"},
            data_bytes=tok_payload,
        )
        if st_tok != 200:
            return False, f"LWAトークン取得失敗 (HTTP {st_tok}): {b_tok.decode('utf-8', errors='replace')[:180]}"
        access_token = json.loads(b_tok.decode("utf-8"))["access_token"]

        sp_base = "https://sellingpartnerapi-fe.amazon.com"
        jp_mkt = "A1VC38T7YXB528"
        now_j = _now_jst_safe()
        last_day = _cal_mod.monthrange(y_int, m_int)[1]
        start_d = datetime(y_int, m_int, 1).date()
        end_d = datetime(y_int, m_int, last_day).date()
        if end_d > now_j.date():
            end_d = now_j.date()
        if start_d > end_d:
            return False, f"{y_int}年{m_int}月は未来の月のため取得できません。"

        chunks = []
        cur_c = start_d
        while cur_c <= end_d:
            nxt_c = min(cur_c + timedelta(days=14), end_d)
            chunks.append((cur_c, nxt_c))
            cur_c = nxt_c + timedelta(days=1)

        target_ym_prefix = f"{y_int:04d}-{m_int:02d}-"
        all_orders = []
        seen_keys = set()

        for ci, (c_s, c_e) in enumerate(chunks, 1):
            start_iso = f"{c_s.isoformat()}T00:00:00+09:00"
            end_iso = now_j.strftime("%Y-%m-%dT%H:%M:%S+09:00") if c_e == now_j.date() else f"{c_e.isoformat()}T23:59:59+09:00"
            if progress_cb:
                progress_cb(f"📡 リアルタイム全注文レポート要求中 ({ci}/{len(chunks)}：{c_s.strftime('%m/%d')}〜{c_e.strftime('%m/%d')})...")
            rep_body = json.dumps({
                "reportType": "GET_FLAT_FILE_ALL_ORDERS_DATA_BY_ORDER_DATE_GENERAL",
                "marketplaceIds": [jp_mkt],
                "dataStartTime": start_iso,
                "dataEndTime": end_iso,
            }).encode("utf-8")
            st_c, b_c = _sp_http(
                f"{sp_base}/reports/2021-06-30/reports",
                method="POST",
                headers={"x-amz-access-token": access_token, "Content-Type": "application/json", "Accept": "application/json"},
                data_bytes=rep_body,
            )
            if st_c not in (200, 202):
                return False, f"レポート作成失敗 (HTTP {st_c}): {b_c.decode('utf-8', errors='replace')[:180]}"
            rep_id = json.loads(b_c.decode("utf-8")).get("reportId")

            raw_bytes = None
            deadline = time.time() + 180
            poll_n = 0
            while time.time() < deadline:
                poll_n += 1
                st_p, b_p = _sp_http(
                    f"{sp_base}/reports/2021-06-30/reports/{rep_id}",
                    method="GET",
                    headers={"x-amz-access-token": access_token, "Accept": "application/json"},
                )
                if st_p != 200:
                    return False, f"レポート確認失敗 (HTTP {st_p})"
                p_info = json.loads(b_p.decode("utf-8"))
                p_st = str(p_info.get("processingStatus", "")).upper()
                if p_st == "DONE":
                    doc_id = p_info.get("reportDocumentId")
                    if doc_id:
                        st_d, b_d = _sp_http(
                            f"{sp_base}/reports/2021-06-30/documents/{doc_id}",
                            method="GET",
                            headers={"x-amz-access-token": access_token, "Accept": "application/json"},
                        )
                        if st_d == 200:
                            doc_info = json.loads(b_d.decode("utf-8"))
                            dl_url = doc_info.get("url")
                            comp = str(doc_info.get("compressionAlgorithm", "")).upper()
                            if dl_url:
                                st_dl, b_dl = _sp_http(dl_url, method="GET", headers={}, timeout=90)
                                if st_dl == 200:
                                    raw_bytes = _gzip_mod.decompress(b_dl) if (comp == "GZIP" or b_dl[:2] == b"\x1f\x8b") else b_dl
                    break
                elif p_st == "DONE_NO_DATA":
                    raw_bytes = None
                    break
                elif p_st in ("CANCELLED", "FATAL"):
                    return False, f"Amazonレポート生成エラー ({p_st})"
                if progress_cb:
                    progress_cb(f"⏳ Amazon側で最新注文を集計中... ({ci}/{len(chunks)} / {poll_n * 5}秒経過)")
                time.sleep(5)
            else:
                return False, "SP-APIレポート生成がタイムアウトしました（少し時間を置いて再試行してください）。"

            for r in _parse_sp_all_orders_tsv_app(raw_bytes):
                if r["purchase_ymd"] and not r["purchase_ymd"].startswith(target_ym_prefix):
                    continue
                b_key = f"{r['order_id']}|{r['sku']}|{r['qty']}|{int(round(r['amount']))}|{r['purchase_dt_jst']}"
                if b_key in seen_keys:
                    continue
                seen_keys.add(b_key)
                all_orders.append(r)

        # Pending（金額未確定0円）注文の単価補完
        sku_amt_s, sku_qty_s = {}, {}
        for r in all_orders:
            if r["amount"] > 0 and r["qty"] > 0:
                sk = r["sku"]
                sku_amt_s[sk] = sku_amt_s.get(sk, 0.0) + float(r["amount"])
                sku_qty_s[sk] = sku_qty_s.get(sk, 0) + int(r["qty"])
        avg_up = {sk: (sku_amt_s[sk] / sku_qty_s[sk]) for sk in sku_amt_s if sku_qty_s.get(sk, 0) > 0}
        if fallback_price_map:
            for sk_fb, p_fb in fallback_price_map.items():
                if sk_fb not in avg_up and p_fb > 0:
                    avg_up[sk_fb] = float(p_fb)

        det_rows = []
        agg_sku = {}
        for r in all_orders:
            sk = r["sku"]
            qty = int(r["qty"])
            amt_raw = float(r["amount"])
            if amt_raw <= 0 and sk in avg_up:
                amt_inc = avg_up[sk] * qty
                amt_kind = "保留単価補完"
            else:
                amt_inc = amt_raw
                amt_kind = "確定" if amt_inc > 0 else "未確定"
            amt_inc_i = int(round(amt_inc))
            amt_ex_i = int(round(amt_inc / 1.10))
            tax_i = int(round(float(r.get("item_tax", 0.0) or 0.0)))
            ship_i = int(round(float(r.get("shipping_price", 0.0) or 0.0)))
            fc_r = str(r.get("fulfillment_channel", "") or "").strip()
            fc_l = "FBA" if fc_r.lower() == "amazon" else ("自社出荷" if fc_r.lower() == "merchant" else fc_r)
            det_rows.append({
                "注文日時(JST)": r["purchase_dt_jst"],
                "注文日": r["purchase_ymd"],
                "Amazon注文番号": r["order_id"],
                "注文ステータス": r["order_status"],
                "明細ステータス": r["item_status"],
                "SKU": sk,
                "ASIN": r["asin"],
                "商品名": r["title"],
                "注文数量": qty,
                "通貨": r["currency"],
                "商品金額(税込)": amt_inc_i,
                "商品金額(税抜)": amt_ex_i,
                "商品税額": tax_i,
                "配送料": ship_i,
                "金額種別": amt_kind,
                "B2B注文": "B2B" if r["is_b2b"] else "一般",
                "配送経路": fc_l,
                "配送レベル": r["ship_service_level"],
                "都道府県": r["ship_state"],
                "販売チャネル": r["sales_channel"],
            })
            if sk not in agg_sku:
                agg_sku[sk] = {"SKU": sk, "ASIN": r["asin"], "商品名": r["title"], "注文明細件数": 0, "注文数量合計": 0, "商品金額合計(税込)": 0, "商品金額合計(税抜)": 0, "商品税額合計": 0, "配送料合計": 0, "B2B数量合計": 0}
            a = agg_sku[sk]
            a["注文明細件数"] += 1
            a["注文数量合計"] += qty
            a["商品金額合計(税込)"] += amt_inc_i
            a["商品金額合計(税抜)"] += amt_ex_i
            a["商品税額合計"] += tax_i
            a["配送料合計"] += ship_i
            if r["is_b2b"]:
                a["B2B数量合計"] += qty

        det_df_out = pd.DataFrame(det_rows, columns=[
            "注文日時(JST)", "注文日", "Amazon注文番号", "注文ステータス", "明細ステータス",
            "SKU", "ASIN", "商品名", "注文数量", "通貨", "商品金額(税込)", "商品金額(税抜)",
            "商品税額", "配送料", "金額種別", "B2B注文", "配送経路", "配送レベル", "都道府県", "販売チャネル"
        ])
        sum_df_out = pd.DataFrame(sorted(agg_sku.values(), key=lambda x: (-x["注文数量合計"], -x["商品金額合計(税込)"])), columns=[
            "SKU", "ASIN", "商品名", "注文明細件数", "注文数量合計",
            "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"
        ])

        det_fn = f"{y_int:04d}年{m_int:02d}月_Amazon注文明細.csv"
        sum_fn = f"{y_int:04d}年{m_int:02d}月_Amazon注文集計_SKU別.csv"
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        det_cache_p = os.path.join(AMZ_SHIP_CACHE_DIR, det_fn)
        sum_cache_p = os.path.join(AMZ_SHIP_CACHE_DIR, sum_fn)
        det_df_out.to_csv(det_cache_p, index=False, encoding="utf-8-sig")
        sum_df_out.to_csv(sum_cache_p, index=False, encoding="utf-8-sig")

        local_ship_d = os.path.join(BASE_SHARE, "アマゾン出荷")
        if os.path.exists(BASE_SHARE):
            try:
                os.makedirs(local_ship_d, exist_ok=True)
                det_df_out.to_csv(os.path.join(local_ship_d, det_fn), index=False, encoding="utf-8-sig")
                sum_df_out.to_csv(os.path.join(local_ship_d, sum_fn), index=False, encoding="utf-8-sig")
            except Exception:
                pass
        elif not LOCAL_MEETING_MODE:
            try:
                upload_file_to_gdrive(det_cache_p, det_fn, subfolder_parts=["アマゾン出荷"])
                upload_file_to_gdrive(sum_cache_p, sum_fn, subfolder_parts=["アマゾン出荷"])
            except Exception:
                pass

        for _fn_c in ("_load_amazon_daily_month_cached", "load_amz_order_detail_df", "load_amz_order_summary_df"):
            _fo_c = globals().get(_fn_c)
            if _fo_c is not None and hasattr(_fo_c, "clear"):
                try:
                    _fo_c.clear()
                except Exception:
                    pass

        tot_q_f = int(det_df_out["注文数量"].sum()) if not det_df_out.empty else 0
        tot_s_f = int(det_df_out["商品金額(税込)"].sum()) if not det_df_out.empty else 0
        return True, f"✅ SP-APIリアルタイム取得完了（{_now_jst_safe().strftime('%H:%M:%S')} JST）：{y_int}年{m_int}月 合計 **{tot_q_f:,}個 / 税込 ¥{tot_s_f:,}**（{len(det_df_out):,}明細）"
    except Exception as e:
        return False, f"❌ SP-APIリアルタイム取得エラー: {e}"


def _sync_amz_order_detail_month_from_gdrive(y_int, m_int, force=False):
    """Googleドライブ『アマゾン出荷』から対象月の Amazon注文明細.csv だけを1ファイル高速取得する"""
    if os.path.exists(BASE_SHARE):
        return False
    target_fn = f"{y_int:04d}年{m_int:02d}月_Amazon注文明細.csv"
    dst_p = os.path.join(AMZ_SHIP_CACHE_DIR, target_fn)
    if IS_STAFF_ROLE and (not force) and os.path.exists(dst_p):
        return False
    ts_k = f"_amz_od_sync_ts_{y_int:04d}_{m_int:02d}"
    now_t = time.time()
    if (not force) and (now_t - float(st.session_state.get(ts_k, 0.0)) < 300):
        return False
    service, folder_id = get_gdrive_service_and_folder(timeout_sec=20)
    if not service or not folder_id:
        return False
    try:
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        meta_p = os.path.join(AMZ_SHIP_CACHE_DIR, "_od_month_meta.json")
        l_meta = {}
        if os.path.exists(meta_p):
            try:
                with open(meta_p, "r", encoding="utf-8") as fm:
                    l_meta = json.load(fm)
            except Exception:
                l_meta = {}
        downloaded = False
        for sh_fid in _find_direct_subfolder_ids_global(service, folder_id, "アマゾン出荷"):
            for it in _list_drive_children_all_global(service, sh_fid):
                if it.get("name") == target_fn:
                    fid = it["id"]
                    mt = it.get("modifiedTime", "")
                    if force or (not os.path.exists(dst_p)) or l_meta.get(fid) != mt:
                        _download_gdrive_file_atomic(service, fid, dst_p, copy_to_base=False, is_gsheet=False)
                        l_meta[fid] = mt
                        downloaded = True
                    break
        if downloaded:
            _atomic_write_json(meta_p, l_meta, keep_backups=0)
            _load_amazon_daily_month_cached.clear()
        st.session_state[ts_k] = now_t
        return downloaded
    except Exception:
        st.session_state[ts_k] = now_t - 240
        return False


@st.cache_data(show_spinner=False, max_entries=6, ttl=300)
def _load_amazon_daily_month_cached(tgt_y_int, tgt_m_int, cand_tuples_sig, best_od_p, best_od_mt, prefer_realtime=True):
    """選択した1ヶ月分の日別CSV＋SP-APIリアルタイム注文明細を統合して高速読込する"""
    daily_csv_map, raw_daily_df_map, daily_csv_meta = {}, {}, {}
    for prio, mt_c, c_path in cand_tuples_sig:
        y_num, m_num, d_num = parse_ymd_from_daily_csv_path(c_path)
        if y_num == tgt_y_int and m_num == tgt_m_int and d_num and 1 <= d_num <= 31:
            parsed_d, raw_d = read_seller_daily_business_report(c_path)
            if not parsed_d.empty:
                daily_csv_map[d_num] = parsed_d
                raw_daily_df_map[d_num] = raw_d
                src_lbl = f"日別/{y_num}年/{m_num}月/{os.path.basename(c_path)}" if prio == 1 else f"直下/{os.path.basename(c_path)}"
                daily_csv_meta[d_num] = {
                    "src": src_lbl,
                    "mtime": mt_c,
                    "qty": int(parsed_d["qty"].sum()),
                    "sales": int(parsed_d["sales"].sum()),
                }

    if best_od_p and os.path.exists(best_od_p):
        try:
            _od_df = pd.read_csv(best_od_p, encoding="utf-8-sig", low_memory=False)
            if not _od_df.empty and "注文日" in _od_df.columns and "SKU" in _od_df.columns:
                _od_dt_s = pd.to_datetime(_od_df["注文日"], errors="coerce")
                _od_df = _od_df[(_od_dt_s.dt.year == tgt_y_int) & (_od_dt_s.dt.month == tgt_m_int)].copy()
                _od_df["_day_num"] = _od_dt_s.loc[_od_df.index].dt.day
                for _d_val, _grp in _od_df.dropna(subset=["_day_num"]).groupby("_day_num"):
                    _d_int = int(_d_val)
                    if not (1 <= _d_int <= 31):
                        continue
                    _cur_meta = daily_csv_meta.get(_d_int)
                    _od_qty_day = int(_grp["注文数量"].apply(clean_num).sum()) if "注文数量" in _grp.columns else 0
                    _od_sales_day = int(_grp["商品金額(税込)"].apply(clean_num).sum()) if "商品金額(税込)" in _grp.columns else 0
                    use_od_day = (
                        (_cur_meta is None)
                        or prefer_realtime
                        or (best_od_mt > _cur_meta["mtime"] + 5 and _od_qty_day >= _cur_meta["qty"])
                    )
                    if use_od_day:
                        # 既存ビジネスレポートCSVがあればセッション・PV・おすすめ率を引き継ぐ
                        br_traffic_by_sku, br_traffic_by_asin = {}, {}
                        if _d_int in daily_csv_map and not daily_csv_map[_d_int].empty:
                            for _, br_r in daily_csv_map[_d_int].iterrows():
                                tr_t = (int(br_r.get("sess", 0)), int(br_r.get("pv", 0)), float(br_r.get("buybox", 0.0)))
                                b_sk = str(br_r.get("sku", "") or "").strip()
                                b_as = str(br_r.get("asin", "") or "").strip()
                                if b_sk:
                                    br_traffic_by_sku[b_sk] = tr_t
                                if b_as:
                                    br_traffic_by_asin[b_as] = tr_t

                        _agg_day = _grp.groupby("SKU", as_index=False).agg(
                            asin=("ASIN", lambda s: next((str(x).strip() for x in s if str(x).strip() and str(x).strip() != "nan"), "")),
                            raw_title=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip() and str(x).strip() != "nan"), "")),
                            qty=("注文数量", lambda s: int(s.apply(clean_num).sum())),
                            sales=("商品金額(税込)", lambda s: int(s.apply(clean_num).sum())),
                        )
                        _agg_day["sku"] = _agg_day["SKU"].astype(str).str.strip()
                        sess_l, pv_l, bb_l = [], [], []
                        for _, ar in _agg_day.iterrows():
                            tr_hit = br_traffic_by_sku.get(ar["sku"]) or br_traffic_by_asin.get(ar["asin"]) or (0, 0, 0.0)
                            sess_l.append(tr_hit[0])
                            pv_l.append(tr_hit[1])
                            bb_l.append(tr_hit[2])
                        _agg_day["sess"] = sess_l
                        _agg_day["pv"] = pv_l
                        _agg_day["buybox"] = bb_l
                        _agg_day["raw_row"] = [{} for _ in range(len(_agg_day))]
                        daily_csv_map[_d_int] = _agg_day[["asin", "sku", "raw_title", "qty", "sales", "sess", "pv", "buybox", "raw_row"]]
                        raw_daily_df_map[_d_int] = _agg_day.rename(columns={"asin": "（子）ASIN", "sku": "SKU", "raw_title": "タイトル", "qty": "注文された商品点数", "sales": "注文商品の売上額"})[["（子）ASIN", "SKU", "タイトル", "注文された商品点数", "注文商品の売上額"]]
                        has_br = bool(br_traffic_by_sku or br_traffic_by_asin)
                        daily_csv_meta[_d_int] = {
                            "src": "⚡SP-APIリアルタイム+BR" if has_br else "⚡SP-APIリアルタイム",
                            "mtime": best_od_mt,
                            "qty": _od_qty_day,
                            "sales": _od_sales_day,
                        }
        except Exception:
            pass
    return daily_csv_map, raw_daily_df_map, daily_csv_meta

if view_type == '🛒 アマゾン日別注文数＆利益計算出力':
    asin_map, sku_name_map, seller_prof_map, vendor_prof_map = load_amazon_sku_and_profit_masters()
    code_to_name_local = _get_code_to_name_fast(len(df), _data_sig, len(jan_title_dict or {}))

    local_daily_root = os.path.join(BASE_SHARE, "アマゾン売上", "日別")
    daily_avail_yms = set(desc_valid_ym)
    daily_avail_yms.add(_now_jst_safe().strftime("%Y年%m月"))
    if IS_ADMIN_ROLE and (not os.path.exists(BASE_SHARE)):
        for _ym_d in _list_amazon_daily_ym_folders_from_gdrive():
            daily_avail_yms.add(_ym_d)
    for s_root in [AMZ_DAILY_STORE_DIR, AMZ_DAILY_SYNC_DIR, local_daily_root]:
        if os.path.exists(s_root):
            for _y_dn in os.listdir(s_root):
                _ym_m = re.match(r'^(20\d{2})年?$', _y_dn)
                if not _ym_m:
                    continue
                _y_full = os.path.join(s_root, _y_dn)
                if not os.path.isdir(_y_full):
                    continue
                for _m_dn in os.listdir(_y_full):
                    _mm_m = re.match(r'^(1[0-2]|0?[1-9])月$', _m_dn)
                    if _mm_m:
                        daily_avail_yms.add(f"{int(_ym_m.group(1)):04d}年{int(_mm_m.group(1)):02d}月")
    for _od_sc_d in [os.path.join(BASE_SHARE, "アマゾン出荷"), AMZ_SHIP_CACHE_DIR]:
        if os.path.exists(_od_sc_d):
            for _fn_od in os.listdir(_od_sc_d):
                _m_od = re.match(r'^(20\d{2})年(\d{2})月_Amazon注文明細\.csv$', _fn_od)
                if _m_od:
                    daily_avail_yms.add(f"{_m_od.group(1)}年{_m_od.group(2)}月")
    amz_ym_options = sorted(daily_avail_yms, reverse=True)

    st.markdown("#### 🛒 アマゾン日別注文数 ＆『アマゾン利益計算』シート自動作成")
    st.caption("※セラーの日別注文数・合計売上は **Amazon SP-API リアルタイム注文データ** と自動連動します（セッション・PVはビジネスレポート日別CSVから自動補完）。")

    _sp_cfg_ready, _sp_cfg_src = _load_amazon_sp_api_config()

    col_ym_sel, col_rt_ctrl, col_up_daily = st.columns([1.85, 1.45, 1.8])
    with col_ym_sel:
        _amz_d_cur = st.session_state.get("amz_daily_ym_sel", amz_ym_options[0])
        if _amz_d_cur not in amz_ym_options:
            _amz_d_cur = amz_ym_options[0]
        amz_target_ym = render_month_calendar_picker(
            "📅 集計対象の年月を選択", amz_ym_options, _amz_d_cur, mode="single", key="amz_daily_ym_sel"
        )
        st.session_state["amz_daily_ym_sel"] = amz_target_ym
        tgt_y_int, tgt_m_int = int(amz_target_ym[:4]), int(amz_target_ym[5:7])
        _sync_amazon_daily_month_from_gdrive(tgt_y_int, tgt_m_int, force=False)
        _sync_amz_order_detail_month_from_gdrive(tgt_y_int, tgt_m_int, force=False)
        prefer_rt_orders = st.toggle(
            "⚡ SP-APIリアルタイム優先",
            value=True,
            key="amz_daily_prefer_rt_toggle",
            help="ONにするとSP-API注文明細の最新売れ数・売上を各日へ優先反映します（OFFにするとビジネスレポートCSVを優先）。",
        )

    with col_rt_ctrl:
        st.write("")
        if st.button(
            f"⚡ {tgt_m_int}月の最新売れ数をSP-APIから今すぐ取得",
            type="primary",
            use_container_width=True,
            key="amz_daily_sp_rt_fetch_btn",
            disabled=(_sp_cfg_ready is None),
            help="Amazon SP-APIへ直接接続し、本日分を含む最新の注文数・売上をリアルタイム取得して即反映します。",
        ):
            _sp_msg_box = st.empty()
            _fb_p_map = {k: float(v.get("asahi_price", 0) or 0) * 1.1 for k, v in (seller_prof_map or {}).items() if v.get("asahi_price", 0)}
            _ok_sp, _msg_sp = _fetch_sp_api_realtime_orders_for_month(
                tgt_y_int, tgt_m_int, fallback_price_map=_fb_p_map,
                progress_cb=lambda m: _sp_msg_box.info(m),
            )
            _sp_msg_box.empty()
            st.session_state["_amz_daily_sp_last_msg"] = (_ok_sp, _msg_sp)
            if _ok_sp:
                st.rerun()

        if st.button(f"🔄 {tgt_y_int}年{tgt_m_int}月の日別＆注文CSVを再取得", use_container_width=True, key="sync_amz_daily_month_btn"):
            _sync_amazon_daily_month_from_gdrive(tgt_y_int, tgt_m_int, force=True)
            _sync_amz_order_detail_month_from_gdrive(tgt_y_int, tgt_m_int, force=True)
            _load_amazon_daily_month_cached.clear()
            st.rerun()

        if _sp_cfg_ready is None:
            st.caption("⚠️ SP-API直結未設定（`amazon_sp_config.json` をGドライブ直下に配置するとボタン有効化）")

    if st.session_state.get("_amz_daily_sp_last_msg"):
        _ok_prev, _msg_prev = st.session_state.pop("_amz_daily_sp_last_msg")
        if _ok_prev:
            st.success(_msg_prev)
        else:
            st.error(_msg_prev)

    with col_up_daily:
        with st.expander(f"📥 セラー日次CSV（BusinessReport等）を手動追加（任意）", expanded=False):
            up_c1, up_c2 = st.columns([2.0, 1.0])
            with up_c1:
                up_daily_csvs = st.file_uploader(
                    f"日次CSV（`{tgt_m_int}-3.csv` や `BusinessReport-*.csv`）をドロップ",
                    type=["csv"], accept_multiple_files=True, key="amz_daily_csv_uploader"
                )
            with up_c2:
                _yest_d = (_now_jst_safe() - timedelta(days=1)).date()
                br_target_date = st.date_input(
                    "📅 BusinessReport対象日",
                    value=_yest_d,
                    key="amz_daily_br_date_input",
                    help="ファイル名に対象日を含まない場合、この日付として保存します。"
                )
            if up_daily_csvs:
                saved_names_up = []
                for u_f in up_daily_csvs:
                    m_u, d_u = parse_month_day_from_csv_name(u_f.name, default_month=tgt_m_int)
                    if m_u and d_u and 1 <= m_u <= 12 and 1 <= d_u <= 31:
                        save_y, save_m, save_d = tgt_y_int, m_u, d_u
                    else:
                        save_y, save_m, save_d = br_target_date.year, br_target_date.month, br_target_date.day
                    save_fn = f"{save_m}-{save_d}.csv"
                    y_folder, m_folder = f"{save_y}年", f"{save_m}月"
                    raw_buf = u_f.getbuffer()

                    save_d_p = os.path.join(AMZ_DAILY_STORE_DIR, y_folder, m_folder, save_fn)
                    os.makedirs(os.path.dirname(save_d_p), exist_ok=True)
                    with open(save_d_p, "wb") as f_out:
                        f_out.write(raw_buf)
                    for _base_d in [AMZ_DAILY_SYNC_DIR, local_daily_root]:
                        if _base_d == AMZ_DAILY_SYNC_DIR or os.path.exists(BASE_SHARE):
                            try:
                                dst_p2 = os.path.join(_base_d, y_folder, m_folder, save_fn)
                                os.makedirs(os.path.dirname(dst_p2), exist_ok=True)
                                with open(dst_p2, "wb") as f_out2:
                                    f_out2.write(raw_buf)
                            except Exception:
                                pass
                    try:
                        upload_file_to_gdrive(save_d_p, save_fn, subfolder_parts=["アマゾン売上", "日別", y_folder, m_folder])
                    except Exception:
                        pass
                    saved_names_up.append(f"{u_f.name} → 日別/{y_folder}/{m_folder}/{save_fn}")
                _load_amazon_daily_month_cached.clear()
                st.success(f"✅ {len(saved_names_up)} 件の日次CSVを保存・反映しました: {', '.join(saved_names_up)}")
        st.caption(f"📁 `SKU.xlsx`: **{len(sku_name_map):,} 品番** ｜ 参照: `アマゾン出荷/{tgt_y_int:04d}年{tgt_m_int:02d}月_Amazon注文明細.csv` ＋ `日別/{tgt_y_int}年/{tgt_m_int}月`")

    # 選択中の1ヶ月フォルダのみを直接スキャン（他23ヶ月分を毎回走査しない）
    cand_tuples = []
    seen_norm_p = set()
    for leg_dir in [GDRIVE_SYNC_DIR, BASE_DIR, BASE_SHARE]:
        if os.path.exists(leg_dir):
            for cp in glob.glob(os.path.join(leg_dir, "*.csv")):
                if not re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', os.path.basename(cp)):
                    continue
                np = os.path.normpath(cp)
                if np not in seen_norm_p:
                    seen_norm_p.add(np)
                    cand_tuples.append((0, os.path.getmtime(cp) if os.path.exists(cp) else 0.0, cp))

    y_sub, m_sub = f"{tgt_y_int}年", f"{tgt_m_int}月"
    for s_root in [AMZ_DAILY_STORE_DIR, AMZ_DAILY_SYNC_DIR, local_daily_root]:
        for target_m_dir in [os.path.join(s_root, y_sub, m_sub), os.path.join(s_root, str(tgt_y_int), m_sub), os.path.join(s_root, y_sub, f"{tgt_m_int:02d}月")]:
            if os.path.exists(target_m_dir):
                for cp in glob.glob(os.path.join(target_m_dir, "*.csv")):
                    np = os.path.normpath(cp)
                    if np not in seen_norm_p:
                        seen_norm_p.add(np)
                        cand_tuples.append((1, os.path.getmtime(cp) if os.path.exists(cp) else 0.0, cp))
    cand_tuples.sort(key=lambda x: (x[0], x[1]))

    _ord_detail_cands = []
    for _od_dir in [os.path.join(BASE_SHARE, "アマゾン出荷"), AMZ_SHIP_CACHE_DIR]:
        _od_p = os.path.join(_od_dir, f"{tgt_y_int:04d}年{tgt_m_int:02d}月_Amazon注文明細.csv")
        if os.path.exists(_od_p):
            _ord_detail_cands.append(_od_p)
    _best_od_p = ""
    _best_od_mt = 0.0
    if _ord_detail_cands:
        _ord_detail_cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        _best_od_p = _ord_detail_cands[0]
        _best_od_mt = os.path.getmtime(_best_od_p)

    daily_csv_map, raw_daily_df_map, daily_csv_meta = _load_amazon_daily_month_cached(
        tgt_y_int, tgt_m_int, tuple(cand_tuples), _best_od_p, _best_od_mt, prefer_realtime=prefer_rt_orders
    )
    seller_sku_days, seller_metrics = {}, {}
    for d_num, p_df in daily_csv_map.items():
        for _, r in p_df.iterrows():
            asin = str(r.get("asin", "") or "").strip()
            sk = str(r.get("sku", "") or "").strip()
            mapped_sk, clean_nm = asin_map.get(asin, ("", "")) if asin else ("", "")
            if not sk:
                sk = mapped_sk
            if not sk:
                m_sk = re.search(r'([A-Z]{2,4}-\d{2,5}[A-Z0-9]*)', str(r.get("raw_title", "")))
                sk = m_sk.group(1) if m_sk else asin
            if not clean_nm: clean_nm = sku_name_map.get(sk, code_to_name_local.get(sk, str(r.get("raw_title", ""))[:25]))
            if sk not in seller_sku_days:
                seller_sku_days[sk] = {"asin": asin, "name": clean_nm, "days": {d: 0 for d in range(1, 32)}}
                seller_metrics[sk] = {"sales": 0, "sess": 0, "pv": 0, "bb_sum": 0.0, "bb_cnt": 0}
            seller_sku_days[sk]["days"][d_num] += int(r["qty"])
            seller_metrics[sk]["sales"] += int(r["sales"])
            seller_metrics[sk]["sess"] += int(r["sess"])
            seller_metrics[sk]["pv"] += int(r["pv"])
            if r["buybox"] > 0:
                seller_metrics[sk]["bb_sum"] += float(r["buybox"])
                seller_metrics[sk]["bb_cnt"] += 1

    seller_rows = []
    for sk, info in seller_sku_days.items():
        tot_q = sum(info["days"].values())
        m_info, p_info = seller_metrics[sk], seller_prof_map.get(sk, {})
        u_prof, m_rate, asahi_p = p_info.get("unit_profit", 0.0), p_info.get("margin_rate", 0.0), p_info.get("asahi_price", 0.0)
        avg_bb = round(m_info["bb_sum"] / m_info["bb_cnt"], 4) if m_info["bb_cnt"] > 0 else 0.0
        row_dict = {"（子）ASIN": info["asin"], "タイトル": sk, "商品名": info["name"]}
        for d in range(1, 32): row_dict[f"{d}日"] = info["days"][d] if d in daily_csv_map else None
        row_dict.update({"合計": tot_q, "売上額": m_info["sales"], "粗利": round(u_prof, 1), "粗利率": f"{m_rate*100:.1f}%" if m_rate else "-", "粗利合計": int(round(u_prof * tot_q)), "セッション": m_info["sess"], "ページビュー": m_info["pv"], "おすすめ率": f"{avg_bb*100:.1f}%" if avg_bb else "-", "旭電機売上計": int(round(asahi_p * tot_q))})
        seller_rows.append(row_dict)

    seller_summary_df = pd.DataFrame(seller_rows)
    if not seller_summary_df.empty: seller_summary_df = seller_summary_df.sort_values(by=["合計", "売上額"], ascending=[False, False]).reset_index(drop=True)

    v_df_month = df[(df["年月"] == amz_target_ym) & (df["得意先名"].str.contains("アマゾンベンダー", na=False))].copy()
    v_active_days, v_sku_days = set(), {sk: {d: 0 for d in range(1, 32)} for sk in (list(vendor_prof_map.keys()) if vendor_prof_map else list(sku_name_map.keys()))}
    if not v_df_month.empty:
        for _, r in v_df_month.iterrows():
            sk, dt_val = str(r["商品コード"]).strip(), r["日付_dt"]
            if pd.isna(dt_val) or not sk: continue
            d_num = int(dt_val.day)
            v_active_days.add(d_num)
            if sk not in v_sku_days: v_sku_days[sk] = {d: 0 for d in range(1, 32)}
            v_sku_days[sk][d_num] += int(r["数量"])

    max_v_day = max(v_active_days) if v_active_days else 0
    vendor_rows = []
    for sk, d_map in v_sku_days.items():
        tot_q = sum(d_map.values())
        if tot_q == 0 and sk not in vendor_prof_map and sk not in sku_name_map: continue
        vp = vendor_prof_map.get(sk, {})
        clean_nm = sku_name_map.get(sk, vp.get("name", code_to_name_local.get(sk, sk)))
        sell_p = int(vp.get("sell_price", 0))
        if sell_p == 0 and not v_df_month[v_df_month["商品コード"] == sk].empty: sell_p = int(v_df_month[v_df_month["商品コード"] == sk]["単価"].iloc[-1])
        cost_p = int(vp.get("cost", cost_master_dict.get(sk, 0)))
        u_prof = sell_p - cost_p if sell_p > 0 else 0
        r_dict = {"SKU": sk, "商品名": clean_nm}
        for d in range(1, 32): r_dict[f"{d}日"] = d_map[d] if (d <= max_v_day or d in v_active_days) else None
        r_dict.update({"合計": tot_q, "売値": sell_p, "原価": cost_p, "利益率": f"{(u_prof/sell_p)*100:.1f}%" if sell_p > 0 else "-", "粗利": u_prof, "売上合計": tot_q * sell_p, "粗利合計": tot_q * u_prof})
        vendor_rows.append(r_dict)

    vendor_summary_df = pd.DataFrame(vendor_rows)
    if not vendor_summary_df.empty: vendor_summary_df = vendor_summary_df.sort_values(by=["合計", "売上合計"], ascending=[False, False]).reset_index(drop=True)

    # ★ 合計売上・合計注文数・粗利合計の集計サマリーKPI帯を表示
    s_tot_qty = int(seller_summary_df["合計"].sum()) if not seller_summary_df.empty else 0
    s_tot_sales = int(seller_summary_df["売上額"].sum()) if not seller_summary_df.empty else 0
    s_tot_sales_ex = int(round(s_tot_sales / 1.10))
    s_tot_profit = int(seller_summary_df["粗利合計"].sum()) if not seller_summary_df.empty else 0
    s_tot_asahi = int(seller_summary_df["旭電機売上計"].sum()) if not seller_summary_df.empty else 0
    s_tot_skus = int((seller_summary_df["合計"] > 0).sum()) if not seller_summary_df.empty else 0

    v_tot_qty = int(vendor_summary_df["合計"].sum()) if not vendor_summary_df.empty else 0
    v_tot_sales = int(vendor_summary_df["売上合計"].sum()) if not vendor_summary_df.empty else 0
    v_tot_profit = int(vendor_summary_df["粗利合計"].sum()) if not vendor_summary_df.empty else 0
    v_tot_skus = int((vendor_summary_df["合計"] > 0).sum()) if not vendor_summary_df.empty else 0

    amz_all_sales = s_tot_sales + v_tot_sales
    amz_all_qty = s_tot_qty + v_tot_qty
    amz_all_profit = s_tot_profit + v_tot_profit

    latest_s_day = max(daily_csv_meta.keys()) if daily_csv_meta else None
    if latest_s_day is not None:
        _l_meta = daily_csv_meta[latest_s_day]
        _l_upd_s = (datetime.utcfromtimestamp(_l_meta["mtime"]) + timedelta(hours=9)).strftime("%m/%d %H:%M") if _l_meta.get("mtime", 0) > 0 else "-"
        _latest_day_note = f"最新 {tgt_m_int}/{latest_s_day}: <b>{_l_meta.get('qty', 0):,}個</b> / <b>¥{int(_l_meta.get('sales', 0)):,}</b>（{_l_upd_s}）"
    else:
        _latest_day_note = "データ未取得（上のSP-APIボタンで即取得可）"

    st.markdown(f"""
    <div style="display:grid; grid-template-columns: repeat(4, 1fr); gap:10px; margin:6px 0 10px 0;">
        <div style="border:1px solid #cbd5e1; border-top:4px solid #2563eb; border-radius:7px; padding:9px 12px; background:#ffffff;">
            <div style="font-size:11.5px; font-weight:700; color:#475569;">🛒 セラー 合計売上（税込 / {amz_target_ym}）</div>
            <div style="font-size:21px; font-weight:800; color:#1d4ed8; font-variant-numeric:tabular-nums; margin-top:2px;">¥{s_tot_sales:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:3px;">税抜目安 ¥{s_tot_sales_ex:,} ｜ 注文数 <b>{s_tot_qty:,}個</b>（{s_tot_skus}SKU）</div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #16a34a; border-radius:7px; padding:9px 12px; background:#ffffff;">
            <div style="font-size:11.5px; font-weight:700; color:#475569;">📈 セラー 推定粗利計 ＆ 最新日速報</div>
            <div style="font-size:21px; font-weight:800; color:#15803d; font-variant-numeric:tabular-nums; margin-top:2px;">¥{s_tot_profit:,} <span style="font-size:12px; color:#475569;">(旭電機計 ¥{s_tot_asahi:,})</span></div>
            <div style="font-size:11px; color:#334155; margin-top:3px;">{_latest_day_note}</div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:7px; padding:9px 12px; background:#ffffff;">
            <div style="font-size:11.5px; font-weight:700; color:#475569;">🏢 ベンダー 合計売上（弥生連動）</div>
            <div style="font-size:21px; font-weight:800; color:#0369a1; font-variant-numeric:tabular-nums; margin-top:2px;">¥{v_tot_sales:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:3px;">注文数 <b>{v_tot_qty:,}個</b>（{v_tot_skus}SKU） ｜ 粗利計 <b>¥{v_tot_profit:,}</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #dc2626; border-radius:7px; padding:9px 12px; background:#fff5f5;">
            <div style="font-size:11.5px; font-weight:700; color:#991b1b;">💰 Amazon全体 合計売上（セラー＋ベンダー）</div>
            <div style="font-size:21px; font-weight:800; color:#dc2626; font-variant-numeric:tabular-nums; margin-top:2px;">¥{amz_all_sales:,}</div>
            <div style="font-size:11px; color:#7f1d1d; margin-top:3px;">注文数合計 <b>{amz_all_qty:,}個</b> ｜ 推定粗利合計 <b>¥{amz_all_profit:,}</b></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    def _build_seller_total_row(s_df):
        if s_df is None or s_df.empty:
            return pd.DataFrame()
        t_row = {"（子）ASIN": "", "タイトル": "合計", "商品名": f"全 {len(s_df):,} SKU 合計"}
        for d in range(1, 32):
            c_d = f"{d}日"
            t_row[c_d] = int(s_df[c_d].fillna(0).sum()) if (c_d in s_df.columns and d in daily_csv_map) else None
        t_row["合計"] = int(s_df["合計"].sum())
        t_row["売上額"] = int(s_df["売上額"].sum())
        t_row["粗利"] = ""
        t_row["粗利率"] = f"{(s_df['粗利合計'].sum() / s_df['売上額'].sum() * 100):.1f}%" if s_df["売上額"].sum() > 0 else "-"
        t_row["粗利合計"] = int(s_df["粗利合計"].sum())
        t_row["セッション"] = int(s_df["セッション"].sum())
        t_row["ページビュー"] = int(s_df["ページビュー"].sum())
        t_row["おすすめ率"] = "-"
        t_row["旭電機売上計"] = int(s_df["旭電機売上計"].sum())
        return pd.DataFrame([t_row])

    def _build_vendor_total_row(v_df):
        if v_df is None or v_df.empty:
            return pd.DataFrame()
        t_row = {"SKU": "合計", "商品名": f"全 {len(v_df):,} SKU 合計"}
        for d in range(1, 32):
            c_d = f"{d}日"
            t_row[c_d] = int(v_df[c_d].fillna(0).sum()) if (c_d in v_df.columns and (d <= max_v_day or d in v_active_days)) else None
        t_row["合計"] = int(v_df["合計"].sum())
        t_row["売値"] = ""
        t_row["原価"] = ""
        t_row["利益率"] = f"{(v_df['粗利合計'].sum() / v_df['売上合計'].sum() * 100):.1f}%" if v_df["売上合計"].sum() > 0 else "-"
        t_row["粗利"] = ""
        t_row["売上合計"] = int(v_df["売上合計"].sum())
        t_row["粗利合計"] = int(v_df["粗利合計"].sum())
        return pd.DataFrame([t_row])

    def generate_amazon_profit_sheets_excel(s_df, v_df):
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            if not s_df.empty:
                s_xl = pd.concat([s_df, _build_seller_total_row(s_df)], ignore_index=True)
                s_xl.drop(columns=["（子）ASIN"], errors="ignore").rename(columns={"商品名": ""}).to_excel(writer, index=False, sheet_name="注文数")
            else:
                pd.DataFrame(columns=["タイトル", ""] + [f"{d}日" for d in range(1, 32)] + ["合計", "売上額", "粗利", "粗利率", "粗利合計", "セッション", "ページビュー", "おすすめ率", "旭電機売上計"]).to_excel(writer, index=False, sheet_name="注文数")
            if not v_df.empty:
                v_xl = pd.concat([v_df, _build_vendor_total_row(v_df)], ignore_index=True)
                v_xl.to_excel(writer, index=False, sheet_name="ベンダー注文数")
            else:
                pd.DataFrame(columns=["SKU", "商品名"] + [f"{d}日" for d in range(1, 32)] + ["合計", "売値", "原価", "利益率", "粗利", "売上合計", "粗利合計"]).to_excel(writer, index=False, sheet_name="ベンダー注文数")
        return out.getvalue()

    def generate_monthly_31_sheets_excel(mode_type, s_df, v_df, raw_s_map, v_month_df):
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            for d in range(1, 32):
                if mode_type == "seller":
                    (raw_s_map[d] if d in raw_s_map else pd.DataFrame()).to_excel(writer, index=False, sheet_name=str(d))
                else:
                    sub_v = v_month_df[v_month_df["日付_dt"].dt.day == d] if not v_month_df.empty else pd.DataFrame()
                    piv_v = sub_v.groupby("商品コード", as_index=False)["数量"].sum().rename(columns={"商品コード": "行ラベル", "数量": "合計 / ご購入明細数量"}) if not sub_v.empty else pd.DataFrame()
                    piv_v.to_excel(writer, index=False, sheet_name=str(d))
            if mode_type == "seller":
                cols_g = ["（子）ASIN", "タイトル", "商品名"] + [f"{d}日" for d in range(1, 32)] + ["合計", "売上額"]
                if not s_df.empty:
                    s_g = pd.concat([s_df, _build_seller_total_row(s_df)], ignore_index=True)
                    s_g[[c for c in cols_g if c in s_g.columns]].rename(columns={"商品名": ""}).to_excel(writer, index=False, sheet_name="合計")
                else:
                    pd.DataFrame(columns=cols_g).to_excel(writer, index=False, sheet_name="合計")
            else:
                cols_vg = ["SKU", "商品名"] + [f"{d}日" for d in range(1, 32)] + ["合計", "売上合計"]
                if not v_df.empty:
                    v_g = pd.concat([v_df, _build_vendor_total_row(v_df)], ignore_index=True)
                    v_g[[c for c in cols_vg if c in v_g.columns]].to_excel(writer, index=False, sheet_name="合計")
                else:
                    pd.DataFrame(columns=cols_vg).to_excel(writer, index=False, sheet_name="合計")
        return out.getvalue()

    # ★高速化：66シート分のExcelを毎リラン自動生成せず、ボタンを押した時だけオンデマンド作成！
    _daily_xls_sig = f"{amz_target_ym}|{len(daily_csv_map)}|{s_tot_qty}|{s_tot_sales}|{v_tot_qty}|{v_tot_sales}"
    if st.session_state.get("_amz_daily_xls_sig") != _daily_xls_sig:
        st.session_state["_amz_daily_xls_sig"] = _daily_xls_sig
        st.session_state.pop("_amz_daily_xls_1", None)
        st.session_state.pop("_amz_daily_xls_2", None)
        st.session_state.pop("_amz_daily_xls_3", None)

    dl_c1, dl_c2, dl_c3 = st.columns(3)
    with dl_c1:
        if st.session_state.get("_amz_daily_xls_1"):
            st.download_button("💾 ① 利益計算用Excelを保存", data=st.session_state["_amz_daily_xls_1"], file_name=f"アマゾン利益計算_注文数シート_{amz_target_ym}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True, key="dl_amz_daily_1_go")
        else:
            if st.button("📥 ① アマゾン利益計算用Excelを作成", type="primary", use_container_width=True, key="prep_amz_daily_1"):
                with st.spinner("利益計算用Excelを作成中..."):
                    st.session_state["_amz_daily_xls_1"] = generate_amazon_profit_sheets_excel(seller_summary_df, vendor_summary_df)
                st.rerun()
    with dl_c2:
        if st.session_state.get("_amz_daily_xls_2"):
            st.download_button(f"💾 ② セラー日別（{tgt_m_int}月.xlsx）を保存", data=st.session_state["_amz_daily_xls_2"], file_name=f"{tgt_m_int}月.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True, key="dl_amz_daily_2_go")
        else:
            if st.button(f"📥 ② セラー日別（{tgt_m_int}月.xlsx）を作成", use_container_width=True, key="prep_amz_daily_2"):
                with st.spinner("セラー日別31日シートExcelを作成中..."):
                    st.session_state["_amz_daily_xls_2"] = generate_monthly_31_sheets_excel("seller", seller_summary_df, vendor_summary_df, raw_daily_df_map, v_df_month)
                st.rerun()
    with dl_c3:
        if st.session_state.get("_amz_daily_xls_3"):
            st.download_button(f"💾 ③ ベンダー日別（{tgt_m_int}月ベンダー.xlsx）を保存", data=st.session_state["_amz_daily_xls_3"], file_name=f"{tgt_m_int}月ベンダー.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True, key="dl_amz_daily_3_go")
        else:
            if st.button(f"📥 ③ ベンダー日別（{tgt_m_int}月ベンダー.xlsx）を作成", use_container_width=True, key="prep_amz_daily_3"):
                with st.spinner("ベンダー日別31日シートExcelを作成中..."):
                    st.session_state["_amz_daily_xls_3"] = generate_monthly_31_sheets_excel("vendor", seller_summary_df, vendor_summary_df, raw_daily_df_map, v_df_month)
                st.rerun()

    _daily_sub_opt = st.radio(
        "表示シート",
        [
            f"🛒 セラー『注文数』シート（{len(daily_csv_map)}日分 / {s_tot_qty:,}個 / 売上 ¥{s_tot_sales:,}）",
            f"🏢 ベンダー『ベンダー注文数』シート（弥生連動 / {v_tot_qty:,}個 / 売上 ¥{v_tot_sales:,}）",
        ],
        horizontal=True,
        label_visibility="collapsed",
        key="amz_daily_sub_view_radio",
    )
    if _daily_sub_opt.startswith("🛒"):
        if daily_csv_meta:
            day_rows_sum = []
            for _dk in sorted(daily_csv_meta.keys()):
                _mi = daily_csv_meta[_dk]
                _p_day = daily_csv_map.get(_dk, pd.DataFrame())
                _mt_s = (datetime.utcfromtimestamp(_mi["mtime"]) + timedelta(hours=9)).strftime("%m/%d %H:%M") if _mi.get("mtime", 0) > 0 else "-"
                _d_sales = int(_mi.get("sales", 0))
                day_rows_sum.append({
                    "日付": f"{tgt_m_int}月{_dk}日",
                    "データ元": _mi.get("src", "-"),
                    "注文数": int(_mi.get("qty", 0)),
                    "売上額(税込)": _d_sales,
                    "税抜目安": int(round(_d_sales / 1.10)),
                    "稼働SKU数": int((_p_day["qty"] > 0).sum()) if not _p_day.empty else 0,
                    "セッション": int(_p_day["sess"].sum()) if not _p_day.empty else 0,
                    "ページビュー": int(_p_day["pv"].sum()) if not _p_day.empty else 0,
                    "更新日時": _mt_s,
                })
            with st.expander(f"📅 日別 注文数・売上合計一覧（{len(day_rows_sum)}日分 ／ 合計 {s_tot_qty:,}個 ・ 税込 ¥{s_tot_sales:,}）", expanded=False):
                _day_tot_df = pd.DataFrame([{
                    "日付": "合計",
                    "データ元": f"{len(day_rows_sum)}日合計",
                    "注文数": s_tot_qty,
                    "売上額(税込)": s_tot_sales,
                    "税抜目安": s_tot_sales_ex,
                    "稼働SKU数": s_tot_skus,
                    "セッション": sum(r["セッション"] for r in day_rows_sum),
                    "ページビュー": sum(r["ページビュー"] for r in day_rows_sum),
                    "更新日時": "-",
                }])
                render_universal_table(pd.concat([_day_tot_df, pd.DataFrame(day_rows_sum[::-1])], ignore_index=True), max_h=340)

        if not seller_summary_df.empty:
            _s_disp = pd.concat([_build_seller_total_row(seller_summary_df), seller_summary_df], ignore_index=True)
            render_universal_table(_s_disp, max_h=560)
        else:
            st.info(f"まだ {amz_target_ym} のセラー注文データがありません。上の **「⚡ {tgt_m_int}月の最新売れ数をSP-APIから今すぐ取得」** を押すか、日次CSVをアップロードしてください。")
    else:
        if not vendor_summary_df.empty:
            _v_only_pos = st.checkbox("注文数1個以上の商品のみ画面表示（Excelには全件出力されます）", value=True, key="amz_daily_vendor_pos_only")
            _v_base = vendor_summary_df[vendor_summary_df["合計"] > 0] if _v_only_pos else vendor_summary_df
            _v_disp = pd.concat([_build_vendor_total_row(_v_base), _v_base], ignore_index=True) if not _v_base.empty else _v_base
            render_universal_table(_v_disp, max_h=560)
        else:
            st.info(f"{amz_target_ym} のアマゾンベンダー売上データがまだありません。")
    st.stop()

# ========================================================
# ★ 🏭 在庫・確保数＆発注検討アラート
# ========================================================
if view_type == '🏭 在庫・確保数＆発注検討アラート':
    code_to_name_map = df.dropna(subset=["商品コード", "商品名"]).drop_duplicates(subset=["商品コード"]).set_index("商品コード")["商品名"].to_dict()
    for k_t, v_t in jan_title_dict.items():
        if v_t and str(v_t).strip() not in ["", "nan"]:
            code_to_name_map[str(k_t).strip()] = str(v_t).strip()

    dt_30_ago = pd.Timestamp(max_date) - pd.Timedelta(days=30)
    dt_90_ago = pd.Timestamp(max_date) - pd.Timedelta(days=90)
    sales_30_map = df[df["日付_dt"] >= dt_30_ago].groupby("商品コード")["数量"].sum().to_dict() if not df.empty else {}
    sales_90_map = df[df["日付_dt"] >= dt_90_ago].groupby("商品コード")["数量"].sum().to_dict() if not df.empty else {}

    all_inv_skus = sorted(list(set(list(logi_inv_map.keys()) + list(yayoi_kakuho_map.keys()) + list(hacchu_master_map.keys()))))
    inv_rows = []
    for sku in all_inv_skus:
        if not sku or sku in ["nan", "None"]: continue
        l_info = logi_inv_map.get(sku, {})
        h_info = hacchu_master_map.get(sku, {})
        y_res = yayoi_kakuho_map.get(sku, h_info.get("sheet_yayoi_res", 0))

        if sku in logi_inv_map:
            good_q = l_info.get("good_qty", 0)
            uninsp_q = l_info.get("uninspected_qty", 0)
            total_logi_q = good_q + uninsp_q
            logi_res_q = l_info.get("reserved_logi", 0)
            inc_q = max(l_info.get("incoming_qty", 0), h_info.get("sheet_incoming", 0))
            wh_str = "/".join(sorted(list(l_info.get("wh_set", set())))) or h_info.get("center", "-")
        else:
            good_q = h_info.get("sheet_logi_stock", 0)
            uninsp_q = 0
            total_logi_q = good_q
            logi_res_q = h_info.get("sheet_logi_res", 0)
            inc_q = h_info.get("sheet_incoming", 0)
            wh_str = h_info.get("center", "-")

        p_name = code_to_name_map.get(sku, h_info.get("category", clean_product_name(l_info.get("name", sku))))
        ord_pt = int(round(h_info.get("order_point", 0)))
        free_after_inc = (total_logi_q + inc_q) - y_res
        immediate_free = good_q - y_res
        order_diff = free_after_inc - ord_pt
        res_gap = logi_res_q - y_res

        q_30 = int(sales_30_map.get(sku, 0))
        q_90 = int(sales_90_map.get(sku, 0))
        daily_avg = q_90 / 90.0 if q_90 > 0 else (h_info.get("term77_qty", 0) / 365.0)
        days_left_str = f"{int(round(max(0, free_after_inc) / daily_avg))}日分" if daily_avg > 0 else "-"

        if h_info.get("discontinued") == "処分品":
            status_lbl = "⏹️ 処分品"
        elif free_after_inc < 0:
            status_lbl = "🚨 確保割れ(不足)"
        elif ord_pt > 0 and order_diff < 0:
            status_lbl = "🚨 要発注検討"
        elif immediate_free < 0 and inc_q > 0:
            status_lbl = "⏳ 入荷・検品待ち"
        else:
            status_lbl = "✅ 適正"

        inv_rows.append({
            "判定": status_lbl,
            "倉庫": wh_str,
            "商品コード": sku,
            "商品名": p_name,
            "良品在庫": good_q,
            "未検品": uninsp_q,
            "入荷予定": inc_q,
            "弥生確保数": y_res,
            "ロジ確保分": logi_res_q,
            "確保ズレ": res_gap,
            "有効フリー在庫": free_after_inc,
            "発注点(5ヶ月)": ord_pt,
            "発注検討差": order_diff,
            "直近30日出荷": q_30,
            "在庫日数目安": days_left_str,
            "入荷予定日": h_info.get("incoming_date", ""),
            "決定事項": h_info.get("decision") or h_info.get("prev_note", "")
        })

    inv_df = pd.DataFrame(inv_rows)

    f_col1, f_col2, f_col3, f_col4 = st.columns([1.6, 1.2, 1.8, 1.0])
    with f_col1:
        inv_filter_mode = st.selectbox("🎯 ステータス絞り込み", ["（すべて表示）", "🚨 要発注・確保割れのみ", "🔒 弥生確保ありのみ", "⚖️ 確保数にズレがある商品", "✅ 適正のみ"])
    with f_col2:
        wh_opts = ["（すべて）"] + sorted([x for x in inv_df["倉庫"].unique() if x and x != "-"])
        sel_wh = st.selectbox("🏭 倉庫・センター", wh_opts)
    with f_col3:
        kw_inv = st.text_input("🔍 品番・商品名で検索", placeholder="例: ABO-08PK, AHL-1400, ABA-105...")
    with f_col4:
        inv_limit = st.selectbox("表示件数", [50, 100, 200, 500, "全件"], index=1, key="inv_limit_sel")

    work_inv = inv_df.copy()
    if inv_filter_mode == "🚨 要発注・確保割れのみ":
        work_inv = work_inv[work_inv["判定"].str.contains("🚨")]
    elif inv_filter_mode == "🔒 弥生確保ありのみ":
        work_inv = work_inv[work_inv["弥生確保数"] > 0]
    elif inv_filter_mode == "⚖️ 確保数にズレがある商品":
        work_inv = work_inv[work_inv["確保ズレ"] != 0]
    elif inv_filter_mode == "✅ 適正のみ":
        work_inv = work_inv[work_inv["判定"] == "✅ 適正"]

    if sel_wh != "（すべて）":
        work_inv = work_inv[work_inv["倉庫"].str.contains(sel_wh, na=False)]
    if kw_inv.strip():
        kw_i = kw_inv.strip()
        work_inv = work_inv[work_inv["商品コード"].str.contains(kw_i, case=False, na=False) | work_inv["商品名"].str.contains(kw_i, case=False, na=False)]

    work_inv = work_inv.sort_values(by=["発注検討差", "有効フリー在庫"], ascending=[True, True]).reset_index(drop=True)
    work_inv.insert(0, "番号", range(1, len(work_inv) + 1))

    alert_cnt = len(inv_df[inv_df["判定"].str.contains("🚨")])
    short_cnt = len(inv_df[inv_df["有効フリー在庫"] < 0])
    sum_c1, sum_c2 = st.columns([4.0, 1.2])
    with sum_c1:
        st.markdown(f"""
        <div class="total-card" style="margin-bottom:0;">
            <b>表示対象:</b> <span style="color:#1a73e8; font-weight:bold;">{len(work_inv):,} 品番</span> &nbsp;|&nbsp;
            <b>🚨 要発注検討(発注点割れ):</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">{alert_cnt:,} 品番</span> &nbsp;|&nbsp;
            <b>⚠️ 確保割れ(フリー在庫マイナス):</b> <span style="color:#d93025; font-weight:bold;">{short_cnt:,} 品番</span>
        </div>
        """, unsafe_allow_html=True)
    with sum_c2:
        st.download_button("📥 在庫・発注検討表をExcel保存", data=generate_excel_bytes(work_inv, "在庫_発注検討一覧"), file_name=f"在庫_発注検討一覧_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    st.write("")
    insp_col1, insp_col2 = st.columns([1.5, 2.5])
    sku_choices = work_inv["商品コード"].tolist() if not work_inv.empty else all_inv_skus
    with insp_col1:
        sel_insp_sku = st.selectbox("🔍 商品を選択して「得意先別の確保内訳・倉庫別在庫」を詳しく見る", sku_choices if sku_choices else ["（なし）"])
    if sel_insp_sku and sel_insp_sku != "（なし）":
        row_s = inv_df[inv_df["商品コード"] == sel_insp_sku].iloc[0] if not inv_df[inv_df["商品コード"] == sel_insp_sku].empty else {}
        l_det = logi_inv_map.get(sel_insp_sku, {})
        with insp_col2:
            st.markdown(f"""
            <div class="total-card" style="margin-top:2px; padding:8px 14px; background:#eff6ff; border-left:5px solid #1d4ed8;">
                <b>【{sel_insp_sku}】 {row_s.get('商品名', '')}</b> &nbsp;➔&nbsp;
                良品: <b>{int(row_s.get('良品在庫', 0)):,}</b> (青山:{l_det.get('aoyama_good', 0):,} / 名古屋:{l_det.get('nagoya_good', 0):,}) ｜
                未検品: <b>{int(row_s.get('未検品', 0)):,}</b> ｜
                弥生確保: <b style="color:#d93025;">{int(row_s.get('弥生確保数', 0)):,}</b> ｜
                有効フリー在庫: <b style="color:#16a34a; font-size:15px;">{int(row_s.get('有効フリー在庫', 0)):,} 個</b>
            </div>
            """, unsafe_allow_html=True)

        if not yayoi_kakuho_df.empty:
            sub_k_df = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"] == sel_insp_sku].sort_values(by=["受注日", "受注番号"], ascending=[False, False]).reset_index(drop=True)
            if not sub_k_df.empty:
                with st.expander(f"🔒 【{sel_insp_sku}】弥生・在庫確保の得意先別明細（{len(sub_k_df)}件 / 合計 {int(sub_k_df['確保残数'].sum()):,} 個）", expanded=True):
                    render_universal_table(sub_k_df[["受注日", "受注番号", "得意先名", "担当者", "倉庫", "確保残数", "納入期日", "備考"]], max_h=240)

    disp_inv_df = work_inv.head(int(inv_limit)) if inv_limit != "全件" else work_inv
    if is_mobile_view:
        mob_inv_cols = ["番号", "判定", "商品コード", "商品名", "良品在庫", "弥生確保数", "有効フリー在庫", "発注検討差"]
        disp_inv_df = disp_inv_df[[c for c in mob_inv_cols if c in disp_inv_df.columns]]
    render_universal_table(disp_inv_df, max_h=560)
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
  setFrameHeight(args.height || 610);
});
init();
</script>
</body>
</html>"""
_ensure_component_html_once(_CLICKABLE_PROD_HTML, _PROD_COMP_CONTENT)
_clickable_prod_table_func = components.declare_component("clickable_prod_table_v2", path=_CLICKABLE_PROD_DIR)

def render_clickable_product_table(df_data, comp_key="prod_rank_clickable_tbl_v1", max_h=620, clickable_cust_count=False):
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

    header_cells = []
    for c in df_data.columns:
        align = 'center' if (c in center_cols or (clickable_cust_count and c == "導入社数")) else ('left' if c in left_cols else 'right')
        w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
        header_cells.append(f"<th style='text-align:{align}; {w_style}'>{c}</th>")

    body_rows = []
    for _, row in df_data.iterrows():
        row_sku_val = str(row.get("商品コード", "") or "").strip() if "商品コード" in df_data.columns else ""
        cells = []
        for c in df_data.columns:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
            _is_fin_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            if _is_fin_num and c not in center_cols:
                val_str = f"{int(round(val)):+,}" if c in ["増減", "増減額", "目標差額", "粗利増減", "広告純利益"] else f"{int(round(val)):,}"
            is_neg = (_is_fin_num and val < 0) or (isinstance(val_str, str) and (val_str.startswith("-") or val_str.startswith("▲-") or "🚨" in val_str or "🔻" in val_str or "🔥" in val_str or "📉" in val_str))
            style_extra = "color: #dc2626; font-weight: bold;" if is_neg else ("color: #16a34a; font-weight: bold;" if any(k in val_str for k in ("✅", "🌟", "🔺", "🚀", "✨")) else "")

            if c in ("商品コード", "SKU"):
                safe_s = val_str.replace('"', '&quot;')
                _tip = "クリックして1個あたりの手数料・粗利を表示" if c == "SKU" else "クリックして在庫・確保情報を表示"
                cells.append(f"<td style='text-align:left;' title='{_tip}'><span class='sku-link' data-sku=\"{safe_s}\">🔍 {val_str}</span></td>")
            elif clickable_cust_count and c == "導入社数" and row_sku_val and _is_fin_num and int(round(val)) > 0:
                safe_row_sku = row_sku_val.replace('"', '&quot;')
                cells.append(f"<td style='text-align:center;' title='クリックして導入会社の内訳を表示'><span class='cust-cnt-link' data-sku=\"{safe_row_sku}\">🏢 {int(round(val)):,}社</span></td>")
            else:
                cells.append(f"<td style='text-align:{align}; {w_style} {style_extra}'>{val_str}</td>")
        body_rows.append(f"<tr>{''.join(cells)}</tr>")

    full_html = f"<div class='tbl-wrap' style='max-height:{max_h}px;'><table><thead><tr>{''.join(header_cells)}</tr></thead><tbody>{''.join(body_rows)}</tbody></table></div>"
    calc_h = min(max_h + 20, 80 + len(df_data) * 36)
    return _clickable_prod_table_func(table_html=full_html, height=calc_h, key=comp_key)

@st.dialog("📦 商品別 在庫・確保数・発注検討ステータス詳細", width="large")
def show_product_inventory_dialog(sku_code, prod_name):
    ensure_inventory_masters()
    l_info = logi_inv_map.get(sku_code, {})
    h_info = hacchu_master_map.get(sku_code, {})
    y_res = yayoi_kakuho_map.get(sku_code, h_info.get("sheet_yayoi_res", 0))

    if sku_code in logi_inv_map:
        good_q = l_info.get("good_qty", 0)
        ao_good = l_info.get("aoyama_good", 0)
        ng_good = l_info.get("nagoya_good", 0)
        uninsp_q = l_info.get("uninspected_qty", 0)
        total_logi_q = good_q + uninsp_q
        logi_res_q = l_info.get("reserved_logi", 0)
        inc_q = max(l_info.get("incoming_qty", 0), h_info.get("sheet_incoming", 0))
        wh_str = "/".join(sorted(list(l_info.get("wh_set", set())))) or h_info.get("center", "-")
    else:
        good_q = h_info.get("sheet_logi_stock", 0)
        ao_good, ng_good, uninsp_q = 0, 0, 0
        total_logi_q = good_q
        logi_res_q = h_info.get("sheet_logi_res", 0)
        inc_q = h_info.get("sheet_incoming", 0)
        wh_str = h_info.get("center", "-")

    ord_pt = int(round(h_info.get("order_point", 0)))
    free_after_inc = (total_logi_q + inc_q) - y_res
    order_diff = free_after_inc - ord_pt
    res_gap = logi_res_q - y_res
    inc_date_str = h_info.get("incoming_date", "-") or "-"
    note_str = h_info.get("decision") or h_info.get("prev_note") or "-"

    dt_30_ago = pd.Timestamp(max_date) - pd.Timedelta(days=30)
    dt_90_ago = pd.Timestamp(max_date) - pd.Timedelta(days=90)
    sub_s = df[df["商品コード"] == sku_code] if not df.empty else pd.DataFrame()
    q_30 = int(sub_s[sub_s["日付_dt"] >= dt_30_ago]["数量"].sum()) if not sub_s.empty else 0
    q_90 = int(sub_s[sub_s["日付_dt"] >= dt_90_ago]["数量"].sum()) if not sub_s.empty else 0
    daily_avg = q_90 / 90.0 if q_90 > 0 else (h_info.get("term77_qty", 0) / 365.0)
    days_left_str = f"約 {int(round(max(0, free_after_inc) / daily_avg))} 日分" if daily_avg > 0 else "-"

    if h_info.get("discontinued") == "処分品":
        badge_html = "<span style='background:#64748b; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>⏹️ 処分品</span>"
    elif free_after_inc < 0:
        badge_html = "<span style='background:#dc2626; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>🚨 確保割れ（在庫不足）</span>"
    elif ord_pt > 0 and order_diff < 0:
        badge_html = "<span style='background:#ea580c; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>🚨 要発注検討（発注点割れ）</span>"
    else:
        badge_html = "<span style='background:#16a34a; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>✅ 在庫適正</span>"

    st.markdown(f"#### 🎯 【{sku_code}】 {prod_name} &nbsp; {badge_html}", unsafe_allow_html=True)

    st.markdown(f"""
    <div style="display:grid; grid-template-columns: repeat(4, 1fr); gap:10px; margin-top:10px; margin-bottom:12px;">
        <div style="border:1px solid #cbd5e1; border-top:4px solid #2563eb; border-radius:6px; padding:10px; background:#f8fafc;">
            <div style="font-size:12px; color:#475569;">📦 ロジザード良品在庫</div>
            <div style="font-size:20px; font-weight:bold; color:#0f172a; margin-top:2px;">{good_q:,} 個</div>
            <div style="font-size:11px; color:#64748b; margin-top:2px;">青山: <b>{ao_good:,}</b> / 名古屋: <b>{ng_good:,}</b> (倉庫:{wh_str})</div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:6px; padding:10px; background:#f8fafc;">
            <div style="font-size:12px; color:#475569;">🚢 未検品 ・ 入荷予定</div>
            <div style="font-size:20px; font-weight:bold; color:#0f172a; margin-top:2px;">未検: {uninsp_q:,} / 入荷: {inc_q:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:2px;">入荷予定日: <b>{inc_date_str}</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #dc2626; border-radius:6px; padding:10px; background:#fef2f2;">
            <div style="font-size:12px; color:#991b1b;">🔒 弥生 確保数（引当残）</div>
            <div style="font-size:20px; font-weight:bold; color:#dc2626; margin-top:2px;">{y_res:,} 個</div>
            <div style="font-size:11px; color:#7f1d1d; margin-top:2px;">ロジ確保分: <b>{logi_res_q:,}</b> (ズレ: {res_gap:+,})</div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #16a34a; border-radius:6px; padding:10px; background:#f0fdf4;">
            <div style="font-size:12px; color:#166534;">✅ 有効フリー在庫（販売可能）</div>
            <div style="font-size:20px; font-weight:bold; color:{'#dc2626' if free_after_inc < 0 else '#15803d'}; margin-top:2px;">{free_after_inc:,} 個</div>
            <div style="font-size:11px; color:#14532d; margin-top:2px;">直近30日出荷: <b>{q_30:,}個</b> (在庫目安: {days_left_str})</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown(f"""
    <div class="total-card" style="margin-bottom:12px; font-size:13px;">
        <b>📊 発注検討表データ</b> &nbsp;|&nbsp;
        <b>発注点(5ヶ月):</b> {ord_pt:,} 個 &nbsp;|&nbsp;
        <b>発注検討差(フリー在庫 − 発注点):</b> <span style="color:{'#dc2626' if order_diff < 0 else '#15803d'}; font-weight:bold; font-size:15px;">{order_diff:+,} 個</span> &nbsp;|&nbsp;
        <b>丸藤確保:</b> {h_info.get('marufuji_res', 0):,} 個 &nbsp;|&nbsp;
        <b>リンベル確保:</b> {h_info.get('ringbell_res', 0):,} 個 &nbsp;|&nbsp;
        <b>決定事項・備考:</b> <span style="color:#1e40af; font-weight:bold;">{note_str}</span>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("##### 🔒 弥生・在庫確保の得意先別内訳（受注日が新しい順）")
    if not yayoi_kakuho_df.empty:
        sub_k = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"] == sku_code].sort_values(by=["受注日", "受注番号"], ascending=[False, False]).reset_index(drop=True)
        if not sub_k.empty:
            render_universal_table(sub_k[["受注日", "受注番号", "得意先名", "担当者", "倉庫", "確保残数", "納入期日", "備考"]], max_h=260)
        else:
            st.info("現在、弥生で確保（受注残）されている明細はありません。")
    else:
        st.info("現在、弥生で確保（受注残）されている明細はありません。")


@st.dialog("🏢 商品別 導入会社一覧（販売数・売上合計金額）", width="large")
def show_product_customers_dialog(sku_code, prod_name, sub_df, period_str):
    st.markdown(f"#### 📦 【{sku_code}】 {prod_name}")
    st.caption(f"指定期間: {period_str}")
    show_c_df = build_product_customers_df(sub_df)
    if show_c_df.empty:
        st.info("該当期間の導入会社データはありません。")
        return

    tot_cnt = len(show_c_df)
    tot_q = int(show_c_df["販売数"].sum())
    tot_s = int(show_c_df["売上合計金額"].sum())

    c_d1, c_d2 = st.columns([3.2, 1.5])
    with c_d1:
        st.markdown(
            f"<div class='total-card' style='margin-bottom:0;'>"
            f"<b>導入社数:</b> <span style='color:#0f766e; font-weight:bold;'>{tot_cnt:,} 社</span> &nbsp;|&nbsp; "
            f"<b>販売数合計:</b> <span style='color:#1a73e8; font-weight:bold;'>{tot_q:,} 個</span> &nbsp;|&nbsp; "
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
      sendValue({staff: st_name, ts: Date.now()});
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


def render_clickable_staff_backlog_table(df_data, comp_key="staff_backlog_tbl_v1", max_h=540):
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
# ★ 🧮 簡易見積＆利益シミュレーター（＋ 🏷️ 加盟店価格登録CSV作成）
# ========================================================
@st.cache_resource(show_spinner=False, max_entries=1)
def _build_simulator_master_cache(df_len, master_mtime, _jan_title_dict, _cost_master_dict, _jan_master_dict, _member_default_min_map, _lotmember_sku_meta_dict):
    code_to_name_map = (
        df.dropna(subset=["商品コード", "商品名"])
        .drop_duplicates(subset=["商品コード"])
        .set_index("商品コード")["商品名"]
        .to_dict()
        if not df.empty else {}
    )
    for k_t, v_t in (_jan_title_dict or {}).items():
        sk_trim = str(k_t).strip()
        if v_t and str(v_t).strip() not in ("", "nan"):
            code_to_name_map[sk_trim] = str(v_t).strip()

    all_code_set = set()
    for d_src in (code_to_name_map, _cost_master_dict, _jan_master_dict, _jan_title_dict, _member_default_min_map, _lotmember_sku_meta_dict):
        if d_src:
            for c in d_src.keys():
                s = str(c).strip()
                if s:
                    all_code_set.add(s)
    all_code_set.discard("ABA-40")
    all_code_set.discard("")
    raw_calc_codes = sorted(all_code_set)

    valid_real_skus = (
        set((_jan_master_dict or {}).keys())
        | set((_cost_master_dict or {}).keys())
        | set((_member_default_min_map or {}).keys())
        | set((_lotmember_sku_meta_dict or {}).keys())
    )
    # ソート済みリスト上の隣接比較（O(N)）で親品番候補を高速除外
    all_calc_codes = []
    n_rc = len(raw_calc_codes)
    for idx_c, c in enumerate(raw_calc_codes):
        if c not in valid_real_skus and idx_c + 1 < n_rc and raw_calc_codes[idx_c + 1].startswith(c):
            continue
        all_calc_codes.append(c)
    return code_to_name_map, all_calc_codes

@st.cache_data(show_spinner=False, max_entries=1)
def _encode_hanko_b64_cached(h_bytes):
    return base64.b64encode(h_bytes).decode("utf-8") if h_bytes else ""

if view_type == '🧮 簡易見積＆利益シミュレーター':
    code_to_name_map, all_calc_codes = _build_simulator_master_cache(
        len(df), member_p_mtime, jan_title_dict, cost_master_dict, jan_master_dict, member_default_min_map, lotmember_sku_meta_dict
    )

    EST_UNREGISTERED_LABEL = "登録無し"
    EST_UNREGISTERED_PRICE = 99999
    EST_MANUAL_LABEL = "手動入力"
    EST_AUTO_BULK_LABEL = "🔄 自動判定（ロット＞ランク）"
    STANDARD_RANKS = [
        "ロット単価", EST_UNREGISTERED_LABEL, EST_MANUAL_LABEL,
        "1.05倍", "1.07倍", "1.1倍", "1.15倍", "1.2倍", "1.25倍",
        "1.3倍", "1.35倍", "1.4倍", "1.45倍", "1.5倍", "0.9倍"
    ]
    BULK_RANK_OPTIONS = [EST_AUTO_BULK_LABEL] + [r for r in STANDARD_RANKS if r != EST_MANUAL_LABEL]
    RANK_MULTIPLIERS = dict(EST_RANK_MULTIPLIERS)

    def get_customer_rank_for_comp(cust_comp_name):
        c_raw = str(cust_comp_name or "").strip()
        if not c_raw:
            return ""
        if c_raw in est_cust_rank_map:
            return est_cust_rank_map[c_raw]
        c_norm = _norm_comp_key_strict(c_raw)
        if c_norm and c_norm in est_cust_rank_map:
            return est_cust_rank_map[c_norm]
        return ""

    def get_lot_price_for_comp_sku(cust_comp_name, sku):
        c_raw = str(cust_comp_name or "").strip()
        if not c_raw or not sku:
            return 0
        p = member_cust_sku_map.get((c_raw, sku), 0)
        if p > 0:
            return int(p)
        c_nosp = re.sub(r'[\s\u3000\xa0]+', '', c_raw)
        if c_nosp:
            p = member_cust_sku_map.get((c_nosp, sku), 0)
            if p > 0:
                return int(p)
        c_nfkc = _norm_comp_key_strict(c_raw)
        if c_nfkc:
            p = member_cust_sku_map.get((c_nfkc, sku), 0)
            if p > 0:
                return int(p)
        return 0

    def get_rank_price_for_sku(sku, rank_label, min_p):
        rk = _normalize_cust_rank_label(rank_label)
        if not rk:
            return 0
        # 1) order_r（マスター）.xlsx の「ランク価格」シートに正確な登録単価があれば最優先
        reg_p = int(rank_price_master_map.get((sku, rk), 0) or 0)
        if reg_p > 0:
            return reg_p
        # 2) シート未登録の新商品等は 最低下代 × ランク倍率 で算出
        mult = RANK_MULTIPLIERS.get(rk)
        if mult and min_p > 0:
            return int(round(min_p * mult))
        return 0

    def get_sku_details(sku_code, rank_selection="AUTO", cust_comp_name=""):
        """
        価格優先ルール：
          1) order_r（マスター）.xlsx『加盟店価格』のロット単価（最優先）
          2) 『注文者会社名』の加盟店ランクに基づくランク価格
          3) どちらも登録がない場合は 適用ランク='登録無し'・見積単価=99,999
        """
        s_trim = str(sku_code).strip()
        matched_key = s_trim
        if s_trim not in jan_title_dict and s_trim not in cost_master_dict and s_trim not in member_default_min_map:
            for k in jan_title_dict.keys():
                ks = str(k).strip()
                if ks.startswith(s_trim) or s_trim in ks:
                    matched_key = ks
                    break
        p_name = jan_title_dict.get(matched_key, "")
        if not p_name or p_name in ("nan", matched_key):
            p_name = code_to_name_map.get(matched_key, s_trim)
        p_jan = jan_master_dict.get(matched_key, "")
        p_cost = int(cost_master_dict.get(matched_key, 0.0))
        min_p = int(member_default_min_map.get(matched_key, 0) or 0)
        comp_lot_p = get_lot_price_for_comp_sku(cust_comp_name, matched_key)
        cust_rank = get_customer_rank_for_comp(cust_comp_name)

        clean_r = str(rank_selection).strip() if rank_selection is not None else ""
        if clean_r in ("", "None", "AUTO", EST_AUTO_BULK_LABEL):
            # 自動判定（最優先: 加盟店価格ロット単価 ＞ 得意先加盟店ランク ＞ 登録無し）
            if comp_lot_p > 0:
                return p_name, p_jan, comp_lot_p, p_cost, min_p, "ロット単価"
            if cust_rank:
                rk_p = get_rank_price_for_sku(matched_key, cust_rank, min_p)
                if rk_p > 0:
                    return p_name, p_jan, rk_p, p_cost, min_p, cust_rank
            return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

        if clean_r == "ロット単価":
            if comp_lot_p > 0:
                return p_name, p_jan, comp_lot_p, p_cost, min_p, "ロット単価"
            return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

        if clean_r == EST_UNREGISTERED_LABEL:
            return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

        if clean_r == EST_MANUAL_LABEL:
            return p_name, p_jan, 0, p_cost, min_p, EST_MANUAL_LABEL

        if clean_r in RANK_MULTIPLIERS:
            rk_p = get_rank_price_for_sku(matched_key, clean_r, min_p)
            if rk_p > 0:
                return p_name, p_jan, rk_p, p_cost, min_p, clean_r
            return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

        return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

    if "saved_estimates" not in st.session_state:
        st.session_state.saved_estimates = load_saved_quotes()

    est_staff_list = list(STAFF_MAP.values()) + ["（すべて表示）"]
    col_menu_left, col_menu_right = st.columns([2.3, 1.3])
    with col_menu_right:
        _est_def_staff = active_bookmark_staff if active_bookmark_staff in est_staff_list else ("水原" if "水原" in est_staff_list else est_staff_list[0])
        if st.session_state.get("est_staff_selector_box_v3") not in est_staff_list:
            st.session_state["est_staff_selector_box_v3"] = _est_def_staff
        est_staff = st.selectbox("👤 担当者（バッティング防止）", est_staff_list, key="est_staff_selector_box_v3")

    s_key = est_staff
    k_items, k_ver = f"quotation_items_{s_key}", f"editor_version_{s_key}"
    k_comp, k_person, k_post, k_addr = f"in_cust_comp_{s_key}", f"in_cust_person_{s_key}", f"in_cust_post_{s_key}", f"in_cust_addr_{s_key}"
    k_s_comp, k_s_person, k_s_post, k_s_addr, k_s_tel = f"in_ship_comp_{s_key}", f"in_ship_person_{s_key}", f"in_ship_post_{s_key}", f"in_ship_addr_{s_key}", f"in_ship_tel_{s_key}"
    k_sel_c = f"sel_cust_choice_{s_key}"

    if k_items not in st.session_state: st.session_state[k_items] = []
    if k_ver not in st.session_state: st.session_state[k_ver] = 0
    for k_f in [k_comp, k_person, k_post, k_addr, k_s_comp, k_s_person, k_s_post, k_s_addr, k_s_tel]:
        if k_f not in st.session_state: st.session_state[k_f] = ""

    if "load_target_estimate" in st.session_state and st.session_state["load_target_estimate"]:
        loaded_est = st.session_state.pop("load_target_estimate")
        st.session_state[k_comp] = loaded_est.get("cust_comp", "")
        st.session_state[k_person] = loaded_est.get("cust_person", "")
        st.session_state[k_post] = loaded_est.get("cust_post", "")
        st.session_state[k_addr] = loaded_est.get("cust_addr", "")
        st.session_state[k_s_comp] = loaded_est.get("ship_comp", "")
        st.session_state[k_s_person] = loaded_est.get("ship_person", "")
        st.session_state[k_s_post] = loaded_est.get("ship_post", "")
        st.session_state[k_s_addr] = loaded_est.get("ship_addr", "")
        st.session_state[k_s_tel] = loaded_est.get("ship_tel", "")
        st.session_state[k_sel_c] = loaded_est.get("cust_comp", "（手動入力）") if loaded_est.get("cust_comp") else "（手動入力）"
        st.session_state[f"q_no_{s_key}"] = loaded_est.get("q_no", f"{datetime.now().strftime('%Y%m%d')}-01")
        st.session_state[f"q_memo_{s_key}"] = loaded_est.get("memo", "")
        st.session_state[f"q_smemo_{s_key}"] = loaded_est.get("hitokoto", f"営業担当：{est_staff}")
        st.session_state[f"q_ship_{s_key}"] = int(clean_num(loaded_est.get("shipping_fee", 0)))
        st.session_state[k_items] = loaded_est.get("items", [])
        st.session_state[k_ver] += 1
        st.session_state["est_active_tab_v3"] = "📝 新規見積作成・シミュレーター"

    staff_Filter_list = [e for e in st.session_state.saved_estimates if est_staff == "（すべて表示）" or e.get("staff", "") == est_staff or (est_staff in str(e.get("hitokoto", "")))]
    tab_opt_new = "📝 新規見積作成・シミュレーター"
    tab_opt_lot = "🏷️ 加盟店価格登録CSV作成（item_class_lotmember）"
    tab_opt_list = f"📋 保存済み見積一覧・スマレジ注文CSV出力（{len(staff_Filter_list)}件）"
    if "est_active_tab_v3" in st.session_state and st.session_state["est_active_tab_v3"] not in [tab_opt_new, tab_opt_lot, tab_opt_list]:
        if str(st.session_state["est_active_tab_v3"]).startswith("📋"):
            st.session_state["est_active_tab_v3"] = tab_opt_list
        elif str(st.session_state["est_active_tab_v3"]).startswith("🏷️"):
            st.session_state["est_active_tab_v3"] = tab_opt_lot
        else:
            st.session_state["est_active_tab_v3"] = tab_opt_new

    with col_menu_left:
        tab_choice = st.radio("機能メニュー", [tab_opt_new, tab_opt_lot, tab_opt_list], horizontal=True, key="est_active_tab_v3")

    if tab_choice == tab_opt_lot:
        st.markdown(f"##### 🏷️ 加盟店価格登録用CSV作成（`item_class_lotmember.csv`） &nbsp;<span style='font-size:13px; color:#2563eb;'>［作業担当: {est_staff}］</span>", unsafe_allow_html=True)
        lot_items_key = f"lotmember_items_{s_key}"
        lot_ver_key = f"lotmember_ver_{s_key}"
        if lot_items_key not in st.session_state: st.session_state[lot_items_key] = []
        if lot_ver_key not in st.session_state: st.session_state[lot_ver_key] = 0

        grp_comp_list = [k for k in member_group_master_dict.keys() if not re.search(r'^\s*$', str(k))]
        default_nascom_idx = grp_comp_list.index("株式会社ナスコム") if "株式会社ナスコム" in grp_comp_list else 0
        c_lot1, c_lot2, c_lot3 = st.columns([2.2, 1.0, 1.0])
        with c_lot1:
            sel_lot_comp = st.selectbox("🏢 登録対象の会社名（加盟店グループ管理マスタ）", grp_comp_list if grp_comp_list else ["株式会社ナスコム"], index=default_nascom_idx, key=f"lot_comp_sel_{s_key}")
        grp_info = lookup_group_info_by_comp(sel_lot_comp, member_group_master_dict)
        with c_lot2:
            in_grp_no = st.text_input("F列：グループ連番（自動反映）", value=grp_info.get("group_no", ""), key=f"lot_grp_no_{sel_lot_comp}_{s_key}")
        with c_lot3:
            in_mem_cd = st.text_input("G列：加盟店コード（自動反映）", value=grp_info.get("member_code", ""), key=f"lot_mem_cd_{sel_lot_comp}_{s_key}")

        REG_TYPE_OPTIONS = ["新規 (n)", "更新 (u)"]

        def apply_rank_to_lot_items(target_rank, current_cust=""):
            if st.session_state[lot_items_key]:
                for item in st.session_state[lot_items_key]:
                    _, _, new_p, _, _, applied_lbl = get_sku_details(item["商品コード"], target_rank, current_cust)
                    item["適用ランク"] = applied_lbl
                    item["登録単価"] = int(new_p)
                    item["粗利額"] = int(new_p) - int(item["単価原価"])
                    item["粗利率"] = f"{(item['粗利額'] / int(new_p) * 100):.1f}%" if int(new_p) > 0 else "-"
                st.session_state[lot_ver_key] += 1

        def apply_regtype_to_lot_items(target_reg):
            if st.session_state[lot_items_key]:
                for item in st.session_state[lot_items_key]:
                    item["登録区分"] = target_reg
                st.session_state[lot_ver_key] += 1

        lc_del, lc_clr, lc_reg_all, lc_rk_all = st.columns([1.4, 1.0, 1.6, 1.8])
        trigger_lot_del = False
        with lc_del:
            if st.button("🗑️ 選択した行を削除", key=f"lot_btn_del_{s_key}"): trigger_lot_del = True
        with lc_clr:
            if st.button("全クリア", key=f"lot_btn_clr_{s_key}"):
                st.session_state[lot_items_key] = []
                st.session_state[lot_ver_key] += 1
                st.rerun()
        with lc_reg_all:
            reg_all_k = f"lot_reg_all_{s_key}"
            st.selectbox("🔄 登録区分一括変更", REG_TYPE_OPTIONS, index=1, key=reg_all_k, on_change=lambda: apply_regtype_to_lot_items(st.session_state[reg_all_k]))
        with lc_rk_all:
            rk_all_k = f"lot_rk_all_{s_key}"
            st.selectbox("🏷️ 価格ランク一括指定", BULK_RANK_OPTIONS, key=rk_all_k, on_change=lambda: apply_rank_to_lot_items(st.session_state[rk_all_k], sel_lot_comp))

        lot_cols_order = ["選択", "登録区分", "商品コード", "商品名", "最低下代", "適用ランク", "登録単価", "単価原価", "粗利額", "粗利率"]
        if st.session_state[lot_items_key]:
            raw_lot_df = pd.DataFrame(st.session_state[lot_items_key])
            for c in lot_cols_order:
                if c not in raw_lot_df.columns:
                    raw_lot_df[c] = False if c == "選択" else ("更新 (u)" if c == "登録区分" else ("ロット単価" if c == "適用ランク" else ("-" if c == "粗利率" else 0)))
            raw_lot_df["最低下代"] = raw_lot_df["最低下代"].apply(lambda x: int(clean_num(x)))
            raw_lot_df["登録単価"] = raw_lot_df["登録単価"].apply(lambda x: int(clean_num(x)))
            raw_lot_df["単価原価"] = raw_lot_df["単価原価"].apply(lambda x: int(clean_num(x)))
            raw_lot_df["粗利額"] = raw_lot_df["登録単価"] - raw_lot_df["単価原価"]
            raw_lot_df["粗利率"] = raw_lot_df.apply(lambda r: f"{(r['粗利額'] / r['登録単価'] * 100):.1f}%" if r['登録単価'] > 0 else "-", axis=1)
            raw_lot_df = raw_lot_df[lot_cols_order]
        else:
            raw_lot_df = pd.DataFrame([{"選択": False, "登録区分": "更新 (u)", "商品コード": "", "商品名": "", "最低下代": 0, "適用ランク": "ロット単価", "登録単価": 0, "単価原価": 0, "粗利額": 0, "粗利率": "-"}], columns=lot_cols_order)

        edited_lot_df = st.data_editor(
            raw_lot_df,
            column_config={
                "選択": st.column_config.CheckboxColumn("選択", default=False, width="small"),
                "登録区分": st.column_config.SelectboxColumn("A列：登録区分 (▼)", options=REG_TYPE_OPTIONS, required=True, width="small"),
                "商品コード": st.column_config.SelectboxColumn("商品コード（検索・選択）", options=all_calc_codes, required=True, width="medium"),
                "商品名": st.column_config.TextColumn("商品名", width="large"),
                "最低下代": st.column_config.NumberColumn("最低下代", disabled=True, format="¥%d"),
                "適用ランク": st.column_config.SelectboxColumn("適用ランク (▼)", options=STANDARD_RANKS, width="medium"),
                "登録単価": st.column_config.NumberColumn("J列：登録単価（円）", min_value=0, step=1, format="¥%d"),
                "単価原価": st.column_config.NumberColumn("単価原価", format="¥%d"),
                "粗利額": st.column_config.NumberColumn("1個あたり粗利額", disabled=True, format="¥%d"),
                "粗利率": st.column_config.TextColumn("粗利率", disabled=True)
            },
            num_rows="dynamic", use_container_width=True, hide_index=True, key=f"lot_editor_{s_key}_{st.session_state[lot_ver_key]}"
        )

        updated_lot_records, lot_needs_rerun = [], False
        for idx_l, row_l in edited_lot_df.iterrows():
            is_sel = bool(row_l.get("選択", False))
            if trigger_lot_del and is_sel:
                lot_needs_rerun = True
                continue
            c_code = str(row_l.get("商品コード", "")).strip() if pd.notna(row_l.get("商品コード")) else ""
            if not c_code or c_code in ["None", "ABA-40"]: continue

            prev_rec = st.session_state[lot_items_key][idx_l] if idx_l < len(st.session_state[lot_items_key]) else {}
            prev_code = str(prev_rec.get("商品コード", "")).strip()
            prev_rank = str(prev_rec.get("適用ランク", "ロット単価")).strip()
            prev_price = int(clean_num(prev_rec.get("登録単価", 0)))
            prev_reg = str(prev_rec.get("登録区分", "更新 (u)")).strip()

            cur_reg = str(row_l.get("登録区分", "更新 (u)")).strip() if pd.notna(row_l.get("登録区分")) else "更新 (u)"
            if cur_reg not in REG_TYPE_OPTIONS: cur_reg = "更新 (u)"
            cur_rank = str(row_l.get("適用ランク", "ロット単価")).strip() if pd.notna(row_l.get("適用ランク")) else "ロット単価"
            cur_price = int(clean_num(row_l.get("登録単価", 0)))
            cur_cost = int(clean_num(row_l.get("単価原価", 0)))
            cur_name = str(row_l.get("商品名", "")).strip() if pd.notna(row_l.get("商品名")) else ""
            cur_min = int(clean_num(row_l.get("最低下代", 0)))

            if c_code != prev_code or cur_price == 0:
                auto_name_chk, _, auto_price_chk, auto_cost_chk, auto_min_chk, applied_lbl_chk = get_sku_details(c_code, "AUTO", sel_lot_comp)
                cur_name, cur_price, cur_cost, cur_min, cur_rank = auto_name_chk, int(auto_price_chk), int(auto_cost_chk), int(auto_min_chk), applied_lbl_chk
                lot_needs_rerun = True
            else:
                if cur_rank != prev_rank:
                    if cur_rank != EST_MANUAL_LABEL:
                        _, _, auto_price_chk, _, _, applied_lbl_chk = get_sku_details(c_code, cur_rank, sel_lot_comp)
                        cur_price, cur_rank = int(auto_price_chk), applied_lbl_chk
                    lot_needs_rerun = True
                elif cur_price != prev_price:
                    if cur_rank == EST_UNREGISTERED_LABEL and cur_price != EST_UNREGISTERED_PRICE and cur_price > 0:
                        cur_rank = EST_MANUAL_LABEL
                    lot_needs_rerun = True
                elif cur_reg != prev_reg:
                    lot_needs_rerun = True

            unit_profit = cur_price - cur_cost
            updated_lot_records.append({
                "選択": False if trigger_lot_del else is_sel,
                "登録区分": cur_reg,
                "商品コード": c_code,
                "商品名": cur_name,
                "最低下代": cur_min,
                "適用ランク": cur_rank,
                "登録単価": cur_price,
                "単価原価": cur_cost,
                "粗利額": unit_profit,
                "粗利率": f"{(unit_profit / cur_price * 100):.1f}%" if cur_price > 0 else "-"
            })

        if trigger_lot_del or lot_needs_rerun or len(updated_lot_records) != len(st.session_state[lot_items_key]):
            st.session_state[lot_items_key] = updated_lot_records
            st.session_state[lot_ver_key] += 1
            st.rerun()
        else:
            st.session_state[lot_items_key] = updated_lot_records

        if updated_lot_records:
            l_df = pd.DataFrame(updated_lot_records)
            avg_margin = (l_df["粗利額"].sum() / l_df["登録単価"].sum() * 100) if l_df["登録単価"].sum() > 0 else 0.0
            st.markdown(f"""
            <div class="total-card" style="margin-top:10px;">
                <b>対象会社:</b> <span style="color:#1a73e8; font-weight:bold;">{sel_lot_comp}</span> (F列: <b>{in_grp_no}</b> / G列: <b>{in_mem_cd}</b>) &nbsp;|&nbsp;
                <b>登録商品数:</b> <span style="font-size:16px; font-weight:bold; color:#d93025;">{len(l_df):,} 品目</span> (CSV出力: {len(l_df)*2:,} 行) &nbsp;|&nbsp;
                <b>平均粗利率:</b> <span style="color:#188038; font-size:16px; font-weight:bold;">{avg_margin:.1f}%</span>
            </div>
            """, unsafe_allow_html=True)

            csv_bytes_lot = create_lotmember_csv_bytes(updated_lot_records, in_grp_no, in_mem_cd, lotmember_sku_meta_dict)
            st.download_button(
                label="📥 item_class_lotmember.csv をダウンロード",
                data=csv_bytes_lot,
                file_name="item_class_lotmember.csv",
                mime="text/csv",
                type="primary",
                use_container_width=True,
                key=f"dl_lotmember_csv_{s_key}"
            )

    elif tab_choice.startswith("📝"):
        st.markdown(f"##### 🏢 提出先（得意先）の選択 &nbsp;<span style='font-size:13px; color:#2563eb;'>［作業担当: {est_staff}］</span>", unsafe_allow_html=True)
        cust_options = est_cust_options
        cust_lookup = est_cust_lookup

        def _recalc_items_for_customer(target_comp_name):
            if st.session_state[k_items]:
                for itm in st.session_state[k_items]:
                    sk_i = str(itm.get("商品コード", "")).strip()
                    if not sk_i:
                        continue
                    _, _, new_p, new_cost, new_min, applied_lbl = get_sku_details(sk_i, "AUTO", target_comp_name)
                    q_i = max(1, int(clean_num(itm.get("数量", 1))))
                    c_i = int(new_cost) if int(new_cost) > 0 else int(clean_num(itm.get("単価原価", 0)))
                    tot_i = q_i * int(new_p)
                    prof_i = tot_i - (q_i * c_i)
                    itm["適用ランク"] = applied_lbl
                    itm["見積単価"] = int(new_p)
                    itm["最低下代"] = int(new_min)
                    itm["単価原価"] = c_i
                    itm["合計金額"] = tot_i
                    itm["粗利額"] = prof_i
                    itm["粗利率"] = f"{(prof_i / tot_i * 100):.1f}%" if tot_i > 0 else "-"
                st.session_state[k_ver] += 1

        def on_customer_change():
            selected = st.session_state.get(k_sel_c, "（手動入力）")
            if selected == "（手動入力）" or selected not in cust_lookup:
                for k_f in [k_comp, k_person, k_post, k_addr, k_s_comp, k_s_person, k_s_post, k_s_addr, k_s_tel]: st.session_state[k_f] = ""
                _recalc_items_for_customer("")
            else:
                row_c = cust_lookup[selected]
                def _gv(col_nm):
                    v = row_c.get(col_nm, "")
                    if v is None or (isinstance(v, float) and math.isnan(v)): return ""
                    s = str(v).strip()
                    return "" if s.lower() == "nan" else s
                sei, mei = _gv("責任者姓"), _gv("責任者名")
                p_name = f"{sei} {mei}".strip()
                if p_name and "様" not in p_name: p_name += " 様"
                p_code = _gv("郵便番号").replace(".0", "")
                pref, a1, a2 = _gv("都道府県"), _gv("住所１"), _gv("住所２")
                full_addr = f"{pref}{a1} {a2}".strip()
                tel = _gv("電話番号")
                st.session_state[k_comp] = st.session_state[k_s_comp] = selected
                st.session_state[k_person] = st.session_state[k_s_person] = p_name
                st.session_state[k_post] = st.session_state[k_s_post] = p_code
                st.session_state[k_addr] = st.session_state[k_s_addr] = full_addr
                st.session_state[k_s_tel] = tel
                _recalc_items_for_customer(selected)

        if st.session_state.get(k_sel_c) not in cust_options:
            st.session_state[k_sel_c] = "（手動入力）"
        st.selectbox("🔍 加盟店・取引先を選択（検索可能）", cust_options, key=k_sel_c, on_change=on_customer_change)
        _sel_comp_preview = st.session_state.get(k_comp, "") or ("" if st.session_state.get(k_sel_c) == "（手動入力）" else st.session_state.get(k_sel_c, ""))
        if _sel_comp_preview:
            _c_rk_disp = get_customer_rank_for_comp(_sel_comp_preview)
            _c_lot_cnt = int(member_cust_sku_counts.get(_norm_comp_key_strict(_sel_comp_preview), 0))
            if _c_rk_disp:
                st.caption(f"🏷️ **適用ルール（優先順）**：① 加盟店価格ロット単価（登録済 **{_c_lot_cnt:,}品番**） ＞ ② 得意先ランク **`{_c_rk_disp}`** ＞ 未登録は **`登録無し (¥99,999)`**")
            else:
                st.caption(f"🏷️ **適用ルール（優先順）**：① 加盟店価格ロット単価（登録済 **{_c_lot_cnt:,}品番**） ＞ ② 得意先ランク：**未設定**（ロット単価が無い商品は **`登録無し (¥99,999)`** を表示）")

        col_addr1, col_addr2 = st.columns(2)
        with col_addr1:
            st.markdown("###### 📄 宛先情報（見積書 表面）")
            q_cust_comp = st.text_input("宛先 会社名", key=k_comp)
            q_cust_person = st.text_input("宛先 担当者名", key=k_person)
            q_cust_post = st.text_input("宛先 郵便番号", key=k_post)
            q_cust_addr = st.text_input("宛先 住所", key=k_addr)
        with col_addr2:
            st.markdown("###### 🚚 お届け先情報（送り先）")
            ship_cust_comp = st.text_input("お届け先 会社名", key=k_s_comp)
            ship_cust_person = st.text_input("お届け先 担当者名", key=k_s_person)
            ship_cust_post = st.text_input("お届け先 郵便番号", key=k_s_post)
            ship_cust_addr = st.text_input("お届け先 住所", key=k_s_addr)
            ship_cust_tel = st.text_input("お届け先 TEL", key=k_s_tel)

        hq1, hq2, hq3, hq4 = st.columns(4)
        with hq1: q_no = st.text_input("見積番号", value=f"{datetime.now().strftime('%Y%m%d')}-01", key=f"q_no_{s_key}")
        with hq2: q_date = st.date_input("お見積日", value=datetime.now().date(), key=f"q_date_{s_key}")
        with hq3: q_exp_date = st.date_input("見積有効期限", value=(datetime.now() + timedelta(days=30)).date(), key=f"q_exp_{s_key}")
        with hq4: q_payment = st.selectbox("お支払い方法", ["銀行振込", "代金引換", "現行通り", "掛け払い（月末締め翌月末払い）"], index=0, key=f"q_pay_{s_key}")

        hq5, hq6, hq7 = st.columns([2, 2, 1])
        with hq5: q_memo = st.text_input("伝達事項 / 発注NO等（CSV要望欄に連動）", placeholder="例: 発注NO.2352640", key=f"q_memo_{s_key}")
        with hq6: q_staff_memo = st.text_input("営業担当・社内備考", value=f"営業担当：{est_staff}", key=f"q_smemo_{s_key}")
        with hq7: q_shipping_fee = st.number_input("送料(税抜)", min_value=0, value=0, step=100, key=f"q_ship_{s_key}")

        st.markdown("---")
        st.markdown("##### 📑 複数品目のまとめ見積リスト（見積書作成）")

        def apply_rank_to_all_items(target_rank, current_cust=""):
            if st.session_state[k_items]:
                for item in st.session_state[k_items]:
                    _, _, new_p, _, _, applied_lbl = get_sku_details(item["商品コード"], target_rank, current_cust)
                    item["適用ランク"], item["見積単価"] = applied_lbl, int(new_p)
                    item["合計金額"] = int(item["数量"]) * int(new_p)
                    item["粗利額"] = item["合計金額"] - (int(item["数量"]) * int(item["単価原価"]))
                    item["粗利率"] = f"{(item['粗利額'] / item['合計金額'] * 100):.1f}%" if item["合計金額"] > 0 else "-"
                st.session_state[k_ver] += 1

        c_btn_del, c_btn_clear, c_rank_box, c_btn_recalc = st.columns([1.4, 1.0, 2.1, 1.5])
        trigger_delete_selected = False
        with c_btn_del:
            if st.button("🗑️ 選択した行を削除", key=f"btn_del_{s_key}"): trigger_delete_selected = True
        with c_btn_clear:
            if st.button("全クリア", key=f"btn_clr_{s_key}"):
                st.session_state[k_items] = []
                st.session_state[k_ver] += 1
                st.rerun()
        with c_rank_box:
            rk_key = f"in_cust_rank_{s_key}"
            if st.session_state.get(rk_key) not in BULK_RANK_OPTIONS:
                st.session_state[rk_key] = EST_AUTO_BULK_LABEL
            st.selectbox("🏷️ 価格ランク一括指定", BULK_RANK_OPTIONS, key=rk_key, on_change=lambda: apply_rank_to_all_items(st.session_state[rk_key], q_cust_comp), label_visibility="collapsed")
        with c_btn_recalc:
            if st.button("🔄 優先順で再判定", key=f"btn_recalc_auto_{s_key}", use_container_width=True, help="全行を『加盟店価格ロット単価 ＞ 得意先ランク ＞ 登録無し(¥99,999)』で再計算します"):
                _recalc_items_for_customer(q_cust_comp)
                st.rerun()

        cols_order = ["選択", "商品コード", "商品名", "JANコード", "最低下代", "適用ランク", "数量", "見積単価", "合計金額", "単価原価", "粗利額", "粗利率"]
        if st.session_state[k_items]:
            raw_items_df = pd.DataFrame(st.session_state[k_items])
            for c in cols_order:
                if c not in raw_items_df.columns:
                    raw_items_df[c] = False if c == "選択" else ("ロット単価" if c == "適用ランク" else ("-" if c == "粗利率" else 0))
            raw_items_df["数量"] = raw_items_df["数量"].apply(lambda x: max(1, int(clean_num(x))))
            raw_items_df["最低下代"] = raw_items_df["最低下代"].apply(lambda x: int(clean_num(x)))
            raw_items_df["見積単価"] = raw_items_df["見積単価"].apply(lambda x: int(clean_num(x)))
            raw_items_df["単価原価"] = raw_items_df["単価原価"].apply(lambda x: int(clean_num(x)))
            raw_items_df["合計金額"] = raw_items_df["数量"] * raw_items_df["見積単価"]
            raw_items_df["粗利額"] = raw_items_df["合計金額"] - (raw_items_df["数量"] * raw_items_df["単価原価"])
            raw_items_df["粗利率"] = raw_items_df.apply(lambda r: f"{(r['粗利額'] / r['合計金額'] * 100):.1f}%" if r['合計金額'] > 0 else "-", axis=1)
            raw_items_df = raw_items_df[cols_order]
        else:
            raw_items_df = pd.DataFrame([{"選択": False, "商品コード": "", "商品名": "", "JANコード": "", "最低下代": 0, "適用ランク": "ロット単価", "数量": 1, "見積単価": 0, "合計金額": 0, "単価原価": 0, "粗利額": 0, "粗利率": "-"}], columns=cols_order)

        edited_df = st.data_editor(
            raw_items_df,
            column_config={
                "選択": st.column_config.CheckboxColumn("選択", default=False, width="small"),
                "商品コード": st.column_config.SelectboxColumn("商品コード（検索・選択）", options=all_calc_codes, required=True, width="medium"),
                "商品名": st.column_config.TextColumn("商品名", width="large"),
                "JANコード": st.column_config.TextColumn("JANコード"),
                "最低下代": st.column_config.NumberColumn("最低下代", disabled=True, format="¥%d"),
                "適用ランク": st.column_config.SelectboxColumn("適用ランク (▼)", options=STANDARD_RANKS, width="medium"),
                "数量": st.column_config.NumberColumn("数量", min_value=1, step=1),
                "見積単価": st.column_config.NumberColumn("見積単価（円）", min_value=0, step=10, format="¥%d"),
                "合計金額": st.column_config.NumberColumn("合計金額", disabled=True, format="¥%d"),
                "単価原価": st.column_config.NumberColumn("単価原価", format="¥%d"),
                "粗利額": st.column_config.NumberColumn("粗利額", disabled=True, format="¥%d"),
                "粗利率": st.column_config.TextColumn("粗利率", disabled=True)
            },
            num_rows="dynamic", use_container_width=True, hide_index=True, key=f"quote_editor_{s_key}_{st.session_state[k_ver]}"
        )

        updated_records, needs_rerun = [], False
        for idx_e, row_e in edited_df.iterrows():
            is_selected = bool(row_e.get("選択", False))
            if trigger_delete_selected and is_selected:
                needs_rerun = True
                continue
            c_code = str(row_e["商品コード"]).strip() if pd.notna(row_e["商品コード"]) else ""
            if not c_code or c_code in ["None", "ABA-40"]: continue

            prev_rec = st.session_state[k_items][idx_e] if idx_e < len(st.session_state[k_items]) else {}
            prev_code = str(prev_rec.get("商品コード", "")).strip()
            prev_rank = str(prev_rec.get("適用ランク", "ロット単価")).strip()
            prev_qty = int(clean_num(prev_rec.get("数量", 1)))
            prev_price = int(clean_num(prev_rec.get("見積単価", 0)))

            cur_qty = max(1, int(clean_num(row_e.get("数量", 1))))
            cur_rank = str(row_e.get("適用ランク", "ロット単価")).strip() if pd.notna(row_e.get("適用ランク")) else "ロット単価"
            cur_price = int(clean_num(row_e.get("見積単価", 0)))
            cur_cost = int(clean_num(row_e.get("単価原価", 0)))
            cur_name = str(row_e.get("商品名", "")).strip() if pd.notna(row_e.get("商品名")) else ""
            cur_jan = str(row_e.get("JANコード", "")).strip() if pd.notna(row_e.get("JANコード")) else ""
            cur_min = int(clean_num(row_e.get("最低下代", 0)))

            if c_code != prev_code or cur_price == 0:
                auto_name, auto_jan, auto_price, auto_cost, auto_min, applied_lbl = get_sku_details(c_code, "AUTO", q_cust_comp)
                cur_name, cur_jan, cur_price, cur_cost, cur_min, cur_rank = auto_name, str(auto_jan), int(auto_price), int(auto_cost), int(auto_min), applied_lbl
                needs_rerun = True
            else:
                if cur_rank != prev_rank:
                    if cur_rank != EST_MANUAL_LABEL:
                        _, _, auto_price, _, _, applied_lbl = get_sku_details(c_code, cur_rank, q_cust_comp)
                        cur_price, cur_rank = int(auto_price), applied_lbl
                    needs_rerun = True
                elif cur_price != prev_price:
                    if cur_rank == EST_UNREGISTERED_LABEL and cur_price != EST_UNREGISTERED_PRICE and cur_price > 0:
                        cur_rank = EST_MANUAL_LABEL
                    needs_rerun = True
                elif cur_qty != prev_qty:
                    needs_rerun = True
                if (not cur_name or cur_name in ("None", "nan", c_code)) or (not cur_jan or cur_jan in ("None", "nan")) or (cur_min == 0):
                    auto_name, auto_jan, _, auto_cost, auto_min, _ = get_sku_details(c_code, "AUTO", q_cust_comp)
                    if (not cur_name or cur_name in ("None", "nan", c_code)) and auto_name and auto_name != cur_name:
                        cur_name = auto_name
                        needs_rerun = True
                    if (not cur_jan or cur_jan in ("None", "nan")) and auto_jan and str(auto_jan) != cur_jan:
                        cur_jan = str(auto_jan)
                        needs_rerun = True
                    if int(auto_cost) > 0 and cur_cost == 0:
                        cur_cost = int(auto_cost)
                        needs_rerun = True
                    if cur_min == 0 and int(auto_min) > 0:
                        cur_min = int(auto_min)
                        needs_rerun = True

            new_total = cur_qty * cur_price
            new_profit = new_total - (cur_qty * cur_cost)
            updated_records.append({
                "選択": False if trigger_delete_selected else is_selected, "商品コード": c_code, "商品名": cur_name,
                "JANコード": cur_jan, "最低下代": cur_min, "適用ランク": cur_rank, "数量": cur_qty,
                "見積単価": cur_price, "合計金額": new_total, "単価原価": cur_cost, "粗利額": new_profit,
                "粗利率": f"{(new_profit / new_total * 100):.1f}%" if new_total > 0 else "-"
            })

        if trigger_delete_selected or needs_rerun or len(updated_records) != len(st.session_state[k_items]):
            st.session_state[k_items] = updated_records
            st.session_state[k_ver] += 1
            st.rerun()
        else:
            st.session_state[k_items] = updated_records

        if updated_records:
            calc_df = pd.DataFrame(updated_records)
            q_tot_qty, q_tot_unit_price, q_tot_sales, q_tot_profit = int(calc_df["数量"].sum()), int(calc_df["見積単価"].sum()), int(calc_df["合計金額"].sum()), int(calc_df["粗利額"].sum())
            q_tot_margin = (q_tot_profit / q_tot_sales * 100) if q_tot_sales > 0 else 0.0
            q_tax = int(round((q_tot_sales + q_shipping_fee) * 0.10))
            q_grand_total = q_tot_sales + q_shipping_fee + q_tax

            _unreg_skus = [
                str(r["商品コード"]) for r in updated_records
                if r.get("適用ランク") == EST_UNREGISTERED_LABEL or int(clean_num(r.get("見積単価", 0))) == EST_UNREGISTERED_PRICE
            ]
            if _unreg_skus:
                st.warning(
                    f"⚠️ **価格未登録（`登録無し` / `¥99,999`）の商品が {len(_unreg_skus)} 品目あります：** `{', '.join(_unreg_skus)}`  \n"
                    f"表の **「適用ランク」** を選ぶか、**「見積単価」** を直接入力してください（入力すると自動で手動入力へ切り替わります）。"
                )

            st.markdown(f"""
            <div class="total-card" style="margin-top:10px;">
                <b>数量合計:</b> <span style="font-size:16px; font-weight:bold; color:#1a73e8;">{q_tot_qty:,} 個</span> &nbsp;|&nbsp;
                <b>税抜商品計:</b> <span style="font-size:16px; font-weight:bold;">¥{q_tot_sales:,}</span> &nbsp;|&nbsp;
                <b>送料(税抜):</b> ¥{q_shipping_fee:,} &nbsp;|&nbsp;
                <b>消費税:</b> ¥{q_tax:,} &nbsp;|&nbsp;
                <b>税込合計額:</b> <span style="color:#d93025; font-size:18px; font-weight:bold;">¥{q_grand_total:,}</span> &nbsp;|&nbsp;
                <b>粗利額:</b> <span style="color:#188038; font-size:16px; font-weight:bold;">¥{q_tot_profit:,}</span> (粗利率: <b>{q_tot_margin:.1f}%</b>)
            </div>
            """, unsafe_allow_html=True)

            row_cust_master = cust_lookup.get(q_cust_comp) or est_cust_lookup_norm.get(_norm_comp_key_strict(q_cust_comp)) or {}
            def _cm_str(k_col, default_v=""):
                v = row_cust_master.get(k_col, None) if isinstance(row_cust_master, (dict, pd.Series)) else None
                if v is None or (isinstance(v, float) and math.isnan(v)):
                    return default_v
                s = str(v).strip()
                return default_v if (not s or s.lower() == "nan") else s
            _raw_cid = _cm_str("加盟店ID", _cm_str("顧客ID", ""))
            cust_id_val = _raw_cid.replace(".0", "") if _raw_cid else -1
            cust_sei_val = _cm_str("責任者姓", "ご担当者")
            cust_mei_val = _cm_str("責任者名", "様")
            cust_k_sei = _cm_str("責任者姓カナ", "")
            cust_k_mei = _cm_str("責任者名カナ", "")
            cust_email_val = _cm_str("メールアドレス", "")
            cust_fax_val = _cm_str("FAX番号", "")
            cust_pref_val = _cm_str("都道府県", "")
            cust_addr1_val = _cm_str("住所１", q_cust_addr)
            cust_addr2_val = _cm_str("住所２", "")
            cust_rank_label = _cm_str("加盟店ランク", "登録無し")

            current_estimate_obj = {
                "id": len(st.session_state.saved_estimates) + 840, "q_no": q_no, "staff": est_staff,
                "created_at": datetime.now().strftime("%Y/%m/%d %H:%M"), "q_date": q_date.strftime("%Y/%m/%d"),
                "q_exp_date": q_exp_date.strftime("%Y/%m/%d"), "payment": q_payment, "cust_id": cust_id_val,
                "cust_comp": q_cust_comp, "cust_person": q_cust_person, "cust_sei": cust_sei_val, "cust_mei": cust_mei_val,
                "cust_kana_sei": cust_k_sei, "cust_kana_mei": cust_k_mei, "cust_post": q_cust_post, "cust_pref": cust_pref_val,
                "cust_addr": q_cust_addr, "cust_addr1": cust_addr1_val, "cust_addr2": cust_addr2_val, "cust_tel": ship_cust_tel,
                "cust_fax": cust_fax_val, "cust_email": cust_email_val, "rank_name": cust_rank_label, "ship_comp": ship_cust_comp,
                "ship_person": ship_cust_person, "ship_sei": cust_sei_val, "ship_mei": cust_mei_val, "ship_post": ship_cust_post,
                "ship_pref": cust_pref_val, "ship_addr": ship_cust_addr, "ship_addr1": ship_cust_addr, "ship_addr2": "",
                "ship_tel": ship_cust_tel, "shipping_fee": q_shipping_fee, "cod_fee": 0, "sub_total": q_tot_sales,
                "tax": q_tax, "grand_total": q_grand_total, "memo": q_memo, "hitokoto": q_staff_memo, "items": updated_records
            }

            def generate_quote_excel_exact_style(df_calc):
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "見積書"
                font_title, font_section, font_main, font_bold = Font(name="Yu Gothic", size=18, bold=True), Font(name="Yu Gothic", size=11, bold=True), Font(name="Yu Gothic", size=9), Font(name="Yu Gothic", size=9, bold=True)
                thin, thick = Side(style='thin', color='A0A0A0'), Side(style='medium', color='000000')
                border_cell, border_header = Border(left=thin, right=thin, top=thin, bottom=thin), Border(left=thin, right=thin, top=thick, bottom=thick)
                fill_gray = PatternFill(start_color="E9ECEF", end_color="E9ECEF", fill_type="solid")

                ws.merge_cells("A2:F2")
                ws["A2"] = "見 積 書"; ws["A2"].font = font_title; ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
                for col_i in range(1, 7): ws.cell(row=3, column=col_i).border = Border(bottom=thick)

                ws["A5"] = f"〒 {q_cust_post}" if q_cust_post else ""; ws["A6"] = q_cust_addr; ws["A7"] = q_cust_comp; ws["A8"] = q_cust_person
                ws["A5"].font = ws["A6"].font = font_main; ws["A7"].font = ws["A8"].font = font_section
                ws["D7"] = "スマイルキッズ株式会社"; ws["D7"].font = font_bold
                ws["D8"] = "スマイルキッズ法人卸サイト"; ws["D9"] = "住所: 〒537-0003 大阪市東成区神路4丁目3番18号"
                ws["D10"] = "TEL: 06-6976-1371  FAX: 06-6976-8940"; ws["D11"] = "Mail: smilekids-company@smile-asahi.co.jp"; ws["D12"] = "登録番号: T8120001247513"
                for r_i in range(8, 13): ws[f"D{r_i}"].font = font_main

                if hanko_bytes:
                    try:
                        img = OpenpyxlImage(io.BytesIO(hanko_bytes))
                        img.width = img.height = 65
                        ws.add_image(img, "F7")
                    except Exception: pass

                ws.merge_cells("A14:F14")
                ws["A14"] = " 見積内容"; ws["A14"].font = font_section; ws["A14"].fill = fill_gray; ws["A14"].border = border_cell
                ws["A15"] = "■見積金額"; ws["B15"] = f":  {q_grand_total:,} 円 (税込)"; ws["A15"].font = ws["B15"].font = font_bold
                ws["A16"] = "■お支払い方法"; ws["B16"] = f":  {q_payment}"; ws["A16"].font = font_bold; ws["B16"].font = font_main

                ws.merge_cells("A18:F18")
                ws["A18"] = " お見積り明細"; ws["A18"].font = font_section; ws["A18"].fill = fill_gray; ws["A18"].border = border_cell
                ws["A19"] = "■お届け先:"; ws["B19"] = f"〒 {ship_cust_post}" if ship_cust_post else ""
                ws["B20"] = ship_cust_addr; ws["B21"] = ship_cust_comp; ws["B22"] = ship_cust_person; ws["B23"] = f"TEL: {ship_cust_tel}" if ship_cust_tel else ""
                ws["A19"].font = font_bold
                for r_i in range(19, 24): ws.cell(row=r_i, column=2).font = font_main

                ws["D19"] = "■お見積日"; ws["E19"] = f": {q_date.strftime('%Y/%m/%d')}"
                ws["D20"] = "■見積番号"; ws["E20"] = f": {q_no}"
                ws["D21"] = "■見積有効期限"; ws["E21"] = f": {q_exp_date.strftime('%Y/%m/%d')}"
                for r_i in range(19, 22):
                    ws.cell(row=r_i, column=4).font = font_bold
                    ws.cell(row=r_i, column=5).font = font_main

                start_row = 25
                for c_idx, h in enumerate(["No.", "品名・規格", "JANコード", "数量", "単価", "金額"], 1):
                    cell = ws.cell(row=start_row, column=c_idx, value=h)
                    cell.font = font_bold; cell.fill = fill_gray; cell.border = border_header; cell.alignment = Alignment(horizontal="center", vertical="center")

                cur_r = start_row + 1
                for idx_c, r in df_calc.iterrows():
                    ws.cell(row=cur_r, column=1, value=idx_c + 1).alignment = Alignment(horizontal="center")
                    ws.cell(row=cur_r, column=2, value=f"{r['商品名']} ({r['商品コード']})").alignment = Alignment(horizontal="left")
                    ws.cell(row=cur_r, column=3, value=str(r['JANコード'])).alignment = Alignment(horizontal="center")
                    ws.cell(row=cur_r, column=4, value=r['数量']).number_format = '#,##0'
                    ws.cell(row=cur_r, column=5, value=r['見積単価']).number_format = '#,##0'
                    ws.cell(row=cur_r, column=6, value=r['合計金額']).number_format = '#,##0'
                    for c_i in range(1, 7):
                        c = ws.cell(row=cur_r, column=c_i); c.font = font_main; c.border = border_cell
                    cur_r += 1

                ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=3)
                tot_sub_lbl = ws.cell(row=cur_r, column=1, value="小計 / 合計")
                tot_sub_lbl.alignment = Alignment(horizontal="center", vertical="center"); tot_sub_lbl.font = font_bold; tot_sub_lbl.fill = fill_gray
                for col_i, v_num in [(4, q_tot_qty), (5, q_tot_unit_price), (6, q_tot_sales)]:
                    c_t = ws.cell(row=cur_r, column=col_i, value=v_num)
                    c_t.number_format = '#,##0'; c_t.font = font_bold; c_t.fill = fill_gray
                for c_i in range(1, 7): ws.cell(row=cur_r, column=c_i).border = border_cell
                cur_r += 1

                for s_lbl, s_val in [("税抜金額合計", q_tot_sales), ("送料 (税抜)", q_shipping_fee), ("消費税 (10%)", q_tax), ("税込合計金額", q_grand_total)]:
                    ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=5)
                    lbl_c = ws.cell(row=cur_r, column=4, value=s_lbl)
                    lbl_c.alignment = Alignment(horizontal="center", vertical="center"); lbl_c.font = font_bold; lbl_c.fill = fill_gray; lbl_c.border = border_cell
                    ws.cell(row=cur_r, column=5).border = border_cell
                    val_c = ws.cell(row=cur_r, column=6, value=s_val)
                    val_c.number_format = '#,##0'; val_c.font = font_bold; val_c.border = border_cell
                    cur_r += 1

                for col_l, w_v in [('A', 6), ('B', 38), ('C', 16), ('D', 12), ('E', 13), ('F', 15)]:
                    ws.column_dimensions[col_l].width = w_v
                out = io.BytesIO()
                wb.save(out)
                return out.getvalue()

            hanko_base64 = _encode_hanko_b64_cached(hanko_bytes)
            pdf_rows_html = "".join([
                f"<tr><td style='text-align:center;'>{idx + 1}</td><td style='text-align:left;'>{r['商品名']} ({r['商品コード']})</td>"
                f"<td style='text-align:center;'>{r['JANコード']}</td><td style='text-align:right;'>{r['数量']:,}</td>"
                f"<td style='text-align:right;'>¥{r['見積単価']:,}</td><td style='text-align:right;'>¥{r['合計金額']:,}</td></tr>"
                for idx, r in calc_df.iterrows()
            ])
            hanko_img_tag = f'<img src="data:image/png;base64,{hanko_base64}" style="position:absolute; right:15px; top:5px; width:75px; height:75px; opacity:0.92;" />' if hanko_bytes else ''

            pdf_template_html = f"""
            <!DOCTYPE html><html><head><meta charset="utf-8"><title>御見積書_{q_cust_comp}</title>
            <style>
                @media print {{ @page {{ size: A4 portrait; margin: 12mm; }} body {{ -webkit-print-color-adjust: exact; }} .no-print {{ display: none !important; }} }}
                body {{ font-family: "Yu Gothic", "Meiryo", sans-serif; color: #111827; padding: 10px; max-width: 800px; margin: 0 auto; }}
                .title {{ text-align: center; font-size: 26px; font-weight: bold; letter-spacing: 12px; padding-bottom: 6px; border-bottom: 2px solid #111; margin-bottom: 20px; }}
                .header-flex {{ display: flex; justify-content: space-between; margin-bottom: 15px; }}
                .cust-area {{ font-size: 14px; line-height: 1.6; width: 55%; }}
                .cust-comp, .cust-person {{ font-size: 17px; font-weight: bold; margin-top: 2px; }}
                .company-area {{ position: relative; font-size: 12px; line-height: 1.5; width: 45%; padding-left: 20px; }}
                .company-name {{ font-size: 15px; font-weight: bold; }}
                .section-header {{ background: #e5e7eb; border: 1px solid #9ca3af; padding: 4px 10px; font-weight: bold; font-size: 14px; margin-top: 15px; margin-bottom: 10px; }}
                .content-box {{ font-size: 14px; line-height: 1.8; margin-left: 10px; }}
                .quote-table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 13px; }}
                .quote-table th {{ background: #f3f4f6; border: 1px solid #9ca3af; padding: 7px 6px; }}
                .quote-table td {{ border: 1px solid #d1d5db; padding: 7px 8px; font-variant-numeric: tabular-nums; }}
                .summary-table {{ width: 340px; margin-left: auto; margin-top: 10px; border-collapse: collapse; font-size: 13px; }}
                .summary-table td {{ border: 1px solid #9ca3af; padding: 6px 10px; }}
                .btn-print {{ background: #2563eb; color: #fff; padding: 10px 22px; border: none; border-radius: 6px; font-size: 15px; font-weight: bold; cursor: pointer; }}
            </style></head><body>
                <div class="no-print" style="text-align:right; margin-bottom:12px;"><button class="btn-print" onclick="window.print();">🖨️ PDFとして保存 / 印刷する</button></div>
                <div class="title">見積書</div>
                <div class="header-flex">
                    <div class="cust-area"><div>{'〒 ' + q_cust_post if q_cust_post else ''}</div><div>{q_cust_addr}</div><div class="cust-comp">{q_cust_comp}</div><div class="cust-person">{q_cust_person}</div></div>
                    <div class="company-area">{hanko_img_tag}<div class="company-name">スマイルキッズ株式会社</div><div>住所: 〒537-0003 大阪市東成区神路4丁目3番18号</div><div>TEL : 06-6976-1371 &nbsp; FAX : 06-6976-8940</div></div>
                </div>
                <div class="section-header">見積内容</div>
                <div class="content-box"><div>■見積金額 : <b>{q_grand_total:,} 円</b> (税込)</div><div>■お支払い方法 : {q_payment}</div></div>
                <table class="quote-table"><thead><tr><th style="width:35px;">No.</th><th>品名・規格</th><th style="width:140px;">JANコード</th><th style="width:75px;">数量</th><th style="width:90px;">単価</th><th style="width:105px;">金額</th></tr></thead>
                <tbody>{pdf_rows_html}<tr style="background:#f9fafb; font-weight:bold; border-top:2px solid #9ca3af;"><td colspan="3" style="text-align:center;">小計 / 合計</td><td style="text-align:right;">{q_tot_qty:,}</td><td style="text-align:right;">¥{q_tot_unit_price:,}</td><td style="text-align:right;">¥{q_tot_sales:,}</td></tr></tbody></table>
                <table class="summary-table">
                    <tr><td style="background:#f3f4f6; text-align:center; font-weight:bold;">税抜金額合計</td><td style="text-align:right; font-weight:bold;">¥{q_tot_sales:,}</td></tr>
                    <tr><td style="background:#f3f4f6; text-align:center; font-weight:bold;">送料 (税抜)</td><td style="text-align:right; font-weight:bold;">¥{q_shipping_fee:,}</td></tr>
                    <tr><td style="background:#f3f4f6; text-align:center; font-weight:bold;">消費税 (10%)</td><td style="text-align:right; font-weight:bold;">¥{q_tax:,}</td></tr>
                    <tr style="background:#f9fafb;"><td style="background:#e5e7eb; text-align:center; font-weight:bold; font-size:14px;">税込合計金額</td><td style="text-align:right; font-weight:bold; font-size:15px; color:#d93025;">¥{q_grand_total:,}</td></tr>
                </table>
            </body></html>
            """

            next_smaregi_id = get_next_smaregi_order_id()
            csv_bytes_ready = create_smaregi_order_csv_bytes(
                current_estimate_obj, raw_prod_title_map, jan_std_price_dict, override_ec_order_id=next_smaregi_id
            )

            st.caption(f"🔢 **スマレジ注文番号（AR列）自動採番中**：今回の出力番号 **`{next_smaregi_id}`**（ルール：`西暦下1桁`＋`月日`＋`800番台連番`／CSV出力のたびに 800 ➔ 801 ➔ 802… と自動で＋1カウントアップし、翌日は 800 からリセットされます）")

            file_prefix = q_cust_comp.replace(' ', '_') if q_cust_comp else "御見積書"
            btn_c1, btn_c2, btn_c3 = st.columns([1.4, 1.4, 1.8])
            with btn_c1:
                if st.button("💾 この見積を保存して一覧へ登録", use_container_width=True, key=f"save_btn_{s_key}"):
                    st.session_state.saved_estimates = upsert_saved_quote(current_estimate_obj)
                    st.success("✅ 保存済み見積一覧に登録しました！（同時編集マージ保存＆バックアップ済）")
            with btn_c2:
                st.download_button(
                    label="📥 御見積書（Excel・角印付き）",
                    data=generate_quote_excel_exact_style(calc_df),
                    file_name=f"御見積書_{file_prefix}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True, key=f"dl_excel_{s_key}"
                )
            with btn_c3:
                st.download_button(
                    label=f"🛒 注文確定：スマレジCSV出力 (注文番号:{next_smaregi_id})",
                    data=csv_bytes_ready,
                    file_name=f"order_{next_smaregi_id}_{_now_jst_safe().strftime('%Y%m%d_%H%M')}.csv",
                    mime="text/csv", type="primary", use_container_width=True,
                    key=f"dl_csv_{s_key}_{next_smaregi_id}",
                    on_click=_consume_smaregi_order_id,
                    args=(next_smaregi_id,)
                )
            st.write("")
            with st.expander("👁️ PDFプレビュー表示＆ワンクリックPDF保存（クリックして開く）", expanded=False):
                components.html(pdf_template_html, height=720, scrolling=True)

    elif tab_choice.startswith("📋"):
        st.markdown(f"##### 📋 保存済み見積一覧（担当: {est_staff}）")
        if not staff_Filter_list:
            st.info(f"担当「{est_staff}」の保存された見積もりはありません。")
        else:
            saved_next_smaregi_id = get_next_smaregi_order_id()
            st.caption(f"🔢 **つぎのスマレジCSV注文番号（AR列）：** **`{saved_next_smaregi_id}`**（出力するたびに 800 ➔ 801 ➔ 802… と自動で＋1カウントアップします）")
            search_est_kw = st.text_input("🔍 見積番号・会社名・商品名で絞り込み", placeholder="例: アーネスト, ナスコム, ABA-105...")
            for idx_q, est in enumerate(st.session_state.saved_estimates):
                if est_staff != "（すべて表示）" and est.get("staff", "") != est_staff and (est_staff not in str(est.get("hitokoto", ""))):
                    continue
                if search_est_kw.strip() and search_est_kw.strip() not in json.dumps(est, ensure_ascii=False):
                    continue

                est_comp_name = est.get("cust_comp", "") or est.get("ship_comp", "")
                matched_grp = lookup_group_info_by_comp(est_comp_name, member_group_master_dict)
                g_no_est = matched_grp.get("group_no", "")
                m_cd_est = matched_grp.get("member_code", "")
                grp_badge_str = f" &nbsp;|&nbsp; <span style='color:#1d4ed8; font-size:12px;'>[グループ連番: <b>{g_no_est or '未検出'}</b> / 加盟店コード: <b>{m_cd_est or '未検出'}</b>]</span>"

                st.markdown(f"""
                <div class="est-card"><div class="est-header">
                    <div><span class="badge-green">店</span> &nbsp;<b>見積番号: {est.get('q_no', '')}</b> &nbsp;|&nbsp; <b>担当:</b> {est.get('staff', est_staff)} &nbsp;|&nbsp; <b>見積日時:</b> {est.get('created_at', '')}{grp_badge_str}</div>
                    <div><b>税込見積総額:</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">¥{int(est.get('grand_total', 0)):,}</span></div>
                </div></div>
                """, unsafe_allow_html=True)

                c_info1, c_info2, c_items = st.columns([1.5, 1.5, 2.5])
                with c_info1:
                    st.markdown("**【宛先情報】**")
                    st.write(f"🏢 **{est.get('cust_comp', '')}** / 👤 {est.get('cust_person', '')}")
                    st.write(f"〒{est.get('cust_post', '')} {est.get('cust_addr', '')}")
                with c_info2:
                    st.markdown("**【お届け先・備考】**")
                    st.write(f"🏢 {est.get('ship_comp', '')}")
                    if est.get('memo'): st.info(f"伝達事項: {est.get('memo')}")
                with c_items:
                    items_df = pd.DataFrame(est.get("items", []))
                    if not items_df.empty:
                        st.dataframe(items_df[[c for c in ["商品コード", "商品名", "数量", "見積単価", "合計金額", "粗利額", "粗利率"] if c in items_df.columns]], use_container_width=True, hide_index=True)

                b_col1, b_col_lot_mode, b_col_lot_dl, b_col2, b_col3 = st.columns([1.8, 0.9, 1.9, 1.3, 0.8])
                with b_col1:
                    st.download_button(
                        label=f"🛒 注文確定：スマレジCSV出力 ({saved_next_smaregi_id})",
                        data=create_smaregi_order_csv_bytes(
                            est, raw_prod_title_map, jan_std_price_dict, override_ec_order_id=saved_next_smaregi_id
                        ),
                        file_name=f"order_{saved_next_smaregi_id}_{_now_jst_safe().strftime('%Y%m%d_%H%M')}.csv",
                        mime="text/csv", use_container_width=True,
                        key=f"dl_saved_csv_{idx_q}_{est.get('q_no')}_{saved_next_smaregi_id}",
                        on_click=_consume_smaregi_order_id,
                        args=(saved_next_smaregi_id,)
                    )
                with b_col_lot_mode:
                    sel_est_ctrl = st.selectbox(
                        "A列区分",
                        ["更新 (u)", "新規 (n)"],
                        index=0,
                        key=f"est_lot_ctrl_{idx_q}_{est.get('q_no')}",
                        label_visibility="collapsed"
                    )
                with b_col_lot_dl:
                    ctrl_code = "n" if "n" in sel_est_ctrl else "u"
                    st.download_button(
                        label="🏷️ 価格登録CSV出力 (lotmember)",
                        data=create_lotmember_csv_bytes(est.get("items", []), g_no_est, m_cd_est, lotmember_sku_meta_dict, default_ctrl=ctrl_code),
                        file_name="item_class_lotmember.csv",
                        mime="text/csv",
                        type="primary",
                        use_container_width=True,
                        key=f"dl_saved_lotcsv_{idx_q}_{est.get('q_no')}"
                    )
                with b_col2:
                    if st.button("✏️ 編集画面に読込", use_container_width=True, key=f"load_est_{idx_q}"):
                        st.session_state["load_target_estimate"] = est
                        st.rerun()
                _est_del_key = f"_confirm_del_est_{idx_q}_{est.get('q_no', '')}"
                with b_col3:
                    if st.button("🗑️ 削除", use_container_width=True, key=f"del_est_{idx_q}"):
                        st.session_state[_est_del_key] = True
                        st.rerun()
                if st.session_state.get(_est_del_key):
                    dc_warn, dc_yes, dc_no = st.columns([3.4, 1.3, 1.0])
                    with dc_warn:
                        st.warning(f"⚠️ 見積番号 **{est.get('q_no', '')}**（{est.get('cust_comp', '')}）を本当に削除しますか？")
                    with dc_yes:
                        st.write("")
                        if st.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key=f"del_est_yes_{idx_q}"):
                            st.session_state.pop(_est_del_key, None)
                            st.session_state.saved_estimates = delete_saved_quote(est)
                            st.rerun()
                    with dc_no:
                        st.write("")
                        if st.button("キャンセル", use_container_width=True, key=f"del_est_no_{idx_q}"):
                            st.session_state.pop(_est_del_key, None)
                            st.rerun()
                st.markdown("<hr style='margin:12px 0; border:0; border-top:1px dashed #cbd5e1;'>", unsafe_allow_html=True)

    st.stop()

# ========================================================
# ★ 🏷️ ランク価格マスタ一覧（指定12ランク限定・ロット数列削除）
# ========================================================
if view_type == '🏷️ ランク価格マスタ一覧':
    raw_rank_path, raw_rank_mtime = get_rank_price_file_info()
    raw_rank_df = load_rank_price_master(raw_rank_path, raw_rank_mtime)
    if raw_rank_df.empty and member_p_path and os.path.exists(member_p_path):
        raw_rank_df = load_rank_price_master(member_p_path, member_p_mtime)
    if raw_rank_df.empty:
        st.error("ランク価格データが見つかりませんでした。")
        st.stop()

    code_to_name_map = df.dropna(subset=["商品コード", "商品名"]).drop_duplicates(subset=["商品コード"]).set_index("商品コード")["商品名"].to_dict()
    for k_t, v_t in jan_title_dict.items():
        if v_t and str(v_t).strip() not in ["", "nan"]:
            code_to_name_map[str(k_t).strip()] = str(v_t).strip()

    rank_col = next((c for c in raw_rank_df.columns if "ランク名" in str(c)), None)
    if rank_col is None:
        rank_col = next((c for c in raw_rank_df.columns if any(k in str(c) for k in ["ランク", "会社名", "取引先", "グループ"])), None)
    sku_col = next((c for c in raw_rank_df.columns if any(k in str(c) for k in ["商品番号", "商品コード", "商品管理番号", "SKU", "品番"])), raw_rank_df.columns[0])
    price_col = next((c for c in raw_rank_df.columns if any(k in str(c) for k in ["ロット単価", "単価", "下代", "価格"])), None)
    cost_col = next((c for c in raw_rank_df.columns if "原価" in str(c)), None)

    work_rk = pd.DataFrame()
    work_rk["商品番号"] = raw_rank_df[sku_col].astype(str).str.strip()
    work_rk = work_rk[~work_rk["商品番号"].isin(["", "nan", "None"])].copy()
    work_rk["商品名"] = raw_rank_df["商品名"].astype(str).str.strip() if "商品名" in raw_rank_df.columns else work_rk["商品番号"].map(lambda c: code_to_name_map.get(c, jan_title_dict.get(c, "")))
    work_rk["ランク名"] = raw_rank_df[rank_col].astype(str).str.strip() if rank_col is not None else "1.1倍"
    work_rk = work_rk[work_rk["ランク名"].isin(ALLOWED_EXACT_RANKS)].copy()
    work_rk["ロット単価"] = raw_rank_df[price_col].apply(clean_num).astype(int) if price_col is not None else 0
    work_rk["原価"] = raw_rank_df[cost_col].apply(clean_num).astype(int) if cost_col is not None else work_rk["商品番号"].map(lambda c: int(cost_master_dict.get(c, 0)))
    work_rk = work_rk[(work_rk["ロット単価"] > 0) & (work_rk["ロット単価"] < 90000)].copy()

    r_col1, r_col2, r_col3 = st.columns([1.5, 1.5, 1.0])
    with r_col1:
        avail_ranks = [rk for rk in ALLOWED_EXACT_RANKS if rk in work_rk["ランク名"].values]
        sel_rank = st.selectbox("🎯 ランクで絞り込み", ["（すべて）"] + avail_ranks)
    with r_col2:
        search_rank_prod = st.text_input("🔍 商品番号・商品名で検索", placeholder="例：ABO-03...")
    with r_col3:
        rank_limit_val = st.selectbox("表示件数", [50, 100, 200, 500, "全件"], index=0)

    filt_rank_df = work_rk.copy()
    if sel_rank != "（すべて）": filt_rank_df = filt_rank_df[filt_rank_df["ランク名"] == sel_rank]
    if search_rank_prod.strip():
        kw_rp = search_rank_prod.strip()
        filt_rank_df = filt_rank_df[filt_rank_df["商品番号"].str.contains(kw_rp, case=False, na=False) | filt_rank_df["商品名"].str.contains(kw_rp, case=False, na=False)]

    filt_rank_df["ロット粗利額"] = filt_rank_df["ロット単価"] - filt_rank_df["原価"]
    filt_rank_df["粗利率"] = filt_rank_df.apply(lambda r: f"{(r['ロット粗利額'] / r['ロット単価'] * 100):.1f}%" if r['ロット単価'] > 0 else "-", axis=1)

    disp_rank_cols = ["商品番号", "商品名", "ランク名", "ロット単価", "原価", "ロット粗利額", "粗利率"]
    out_rank_df = filt_rank_df[disp_rank_cols].reset_index(drop=True)
    out_rank_df.insert(0, "番号", range(1, len(out_rank_df) + 1))

    r_top_c1, r_top_c2 = st.columns([4, 1.5])
    with r_top_c1:
        st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>対象ランク:</b> <span style='color:#1a73e8; font-weight:bold;'>{sel_rank}</span> &nbsp;|&nbsp; <b>該当件数:</b> <span style='font-size:16px; font-weight:bold; color:#d93025;'>{len(out_rank_df):,} 件</span></div>", unsafe_allow_html=True)
    with r_top_c2:
        st.download_button(label="📥 ランク価格一覧をExcel保存", data=generate_excel_bytes(out_rank_df, "ランク価格一覧"), file_name=f"ランク価格_{sel_rank}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    st.write("")
    if rank_limit_val != "全件": out_rank_df = out_rank_df.head(int(rank_limit_val))
    render_universal_table(out_rank_df)
    st.stop()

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


def build_sales_analysis_notebook_markdown(
    view_label,
    period_label,
    cur_df,
    ly_df,
    cond_dict,
    max_yayoi_str="",
    max_rows_each=100,
):
    """現在の絞り込み結果から、1円・1個単位で正確な Gemini Notebook / AI資料作成用 Markdown を生成する"""
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_cost = int(cur_df["原価合計"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    margin_pct = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    n_custs = int(cur_df["得意先名"].nunique()) if not cur_df.empty else 0
    n_skus = int(cur_df["商品コード"].nunique()) if not cur_df.empty else 0

    ly_amt = int(ly_df["金額"].sum()) if (ly_df is not None and not ly_df.empty) else 0
    ly_qty = int(ly_df["数量"].sum()) if (ly_df is not None and not ly_df.empty) else 0
    yoy_amt_pct = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else "-"
    yoy_qty_pct = f"{(tot_qty / ly_qty * 100):.1f}%" if ly_qty > 0 else "-"
    diff_amt = tot_amt - ly_amt
    diff_qty = tot_qty - ly_qty

    cond_lines = [
        f"- **抽出画面**: {view_label}",
        f"- **抽出期間**: {period_label}",
        f"- **担当者**: {cond_dict.get('staff', '（すべて）')}",
        f"- **得意先指定 / 検索**: {cond_dict.get('cust', '（すべて）')}",
        f"- **商品選択 / 検索**: {cond_dict.get('prod', '（すべて）')}",
        f"- **自社拠点（スマイルキッズ）除外**: {'ON（除外済）' if cond_dict.get('exclude_sk') else 'OFF（含む）'}",
        f"- **弥生データ最新日**: {max_yayoi_str or '-'} ／ **出力日時**: {now_s} JST",
    ]

    md_parts = [
        f"# 売上分析 確定データレポート（{period_label}）",
        "",
        "## 1. 抽出条件（検算前提）",
        "\n".join(cond_lines),
        "",
        "## 2. 全体サマリー（確定集計値）",
        "| 指標 | 当年実績 | 前年同期 | 前年比 | 前年差 |",
        "| --- | --- | --- | --- | --- |",
        f"| 売上金額（税抜） | ¥{tot_amt:,} | ¥{ly_amt:,} | {yoy_amt_pct} | {diff_amt:+,} 円 |",
        f"| 販売数量 | {tot_qty:,} 個 | {ly_qty:,} 個 | {yoy_qty_pct} | {diff_qty:+,} 個 |",
        f"| 原価合計 | ¥{tot_cost:,} | - | - | - |",
        f"| 粗利額（粗利率） | ¥{tot_prof:,}（{margin_pct}） | - | - | - |",
        f"| 該当得意先数 / 商品コード数 | {n_custs:,} 社 / {n_skus:,} 品番 | - | - | - |",
        "",
    ]

    if cur_df.empty:
        md_parts.append("※指定条件に該当する売上データはありませんでした。")
        return "\n".join(md_parts)

    # 3. 月別推移
    if "年月" in cur_df.columns:
        m_agg = cur_df.groupby("年月", as_index=False).agg(
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
            取引社数=("得意先名", "nunique"),
            稼働品番数=("商品コード", "nunique"),
        ).sort_values("年月", ascending=True)
        m_agg["粗利率"] = m_agg.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        md_parts += [
            "## 3. 月別推移（時系列）",
            _df_to_md_table(m_agg[["年月", "数量", "販売金額", "粗利額", "粗利率", "取引社数", "稼働品番数"]], max_rows=60),
            "",
        ]

    # 4. 商品別集計（SKU別・全取引先合算）
    p_cur = cur_df.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"),
        数量=("数量", "sum"),
        販売金額=("金額", "sum"),
        粗利額=("粗利額", "sum"),
        導入社数=("得意先名", "nunique"),
        平均単価=("単価", "mean"),
    )
    if ly_df is not None and not ly_df.empty:
        p_ly = ly_df.groupby("商品コード", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"))
        p_cur = pd.merge(p_cur, p_ly, on="商品コード", how="left").fillna({"前年数量": 0, "前年売上": 0})
        p_cur["前年数量"] = p_cur["前年数量"].astype(int)
        p_cur["前年売上"] = p_cur["前年売上"].astype(int)
        p_cur["前年比"] = p_cur.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.1f}%" if r["前年売上"] > 0 else "新規", axis=1)
    else:
        p_cur["前年数量"], p_cur["前年売上"], p_cur["前年比"] = 0, 0, "-"
    p_cur["平均単価"] = p_cur["平均単価"].round().astype(int)
    p_cur["粗利率"] = p_cur.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    p_cur = p_cur.sort_values(["販売金額", "数量"], ascending=[False, False]).reset_index(drop=True)
    p_cur.insert(0, "順位", range(1, len(p_cur) + 1))
    md_parts += [
        f"## 4. 商品別（品番別）売れ数・売上集計（全 {len(p_cur):,} 品番）",
        _df_to_md_table(p_cur[["順位", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率", "導入社数", "前年数量", "前年売上", "前年比"]], max_rows=max_rows_each),
        "",
    ]

    # 5. 得意先別集計
    c_cur = cur_df.groupby("得意先名", as_index=False).agg(
        担当者=("担当者", "last"),
        数量=("数量", "sum"),
        販売金額=("金額", "sum"),
        粗利額=("粗利額", "sum"),
        取扱品目数=("商品コード", "nunique"),
    )
    if ly_df is not None and not ly_df.empty:
        c_ly = ly_df.groupby("得意先名", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"))
        c_cur = pd.merge(c_cur, c_ly, on="得意先名", how="left").fillna({"前年数量": 0, "前年売上": 0})
        c_cur["前年数量"] = c_cur["前年数量"].astype(int)
        c_cur["前年売上"] = c_cur["前年売上"].astype(int)
        c_cur["前年比"] = c_cur.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.1f}%" if r["前年売上"] > 0 else "新規", axis=1)
    else:
        c_cur["前年数量"], c_cur["前年売上"], c_cur["前年比"] = 0, 0, "-"
    c_cur["粗利率"] = c_cur.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    c_cur["構成比"] = c_cur["販売金額"].map(lambda x: f"{(x/tot_amt*100):.1f}%" if tot_amt > 0 else "0.0%")
    c_cur = c_cur.sort_values(["販売金額", "数量"], ascending=[False, False]).reset_index(drop=True)
    c_cur.insert(0, "順位", range(1, len(c_cur) + 1))
    md_parts += [
        f"## 5. 取引先（得意先）別 売れ数・売上集計（全 {len(c_cur):,} 社）",
        _df_to_md_table(c_cur[["順位", "得意先名", "担当者", "数量", "販売金額", "粗利額", "粗利率", "構成比", "取扱品目数", "前年数量", "前年売上", "前年比"]], max_rows=max_rows_each),
        "",
    ]

    # 6. 得意先 × 商品 クロス内訳（上位150件）
    cx = cur_df.groupby(["得意先名", "商品コード"], as_index=False).agg(
        担当者=("担当者", "last"),
        商品名=("商品名", "last"),
        数量=("数量", "sum"),
        平均単価=("単価", "mean"),
        販売金額=("金額", "sum"),
        粗利額=("粗利額", "sum"),
    )
    cx["平均単価"] = cx["平均単価"].round().astype(int)
    cx["粗利率"] = cx.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    cx = cx.sort_values(["販売金額", "数量"], ascending=[False, False]).reset_index(drop=True)
    cx.insert(0, "番号", range(1, len(cx) + 1))
    md_parts += [
        f"## 6. 取引先 × 商品別 クロス内訳（全 {len(cx):,} 組）",
        _df_to_md_table(cx[["番号", "得意先名", "担当者", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率"]], max_rows=min(150, max_rows_each + 50)),
        "",
        "## 7. AI・Gemini Notebook 活用プロンプト例",
        "- 「このデータをもとに、主力品番と主要取引先の傾向・前年比のポイントを営業会議用に3スライド構成でまとめて」",
        "- 「上位取引先のうち未導入品番がある会社への拡販提案トークを作って」",
        "- 「月別推移から需要のピーク月を特定し、来期の仕入れ・発注タイミングの提案書を作成して」",
    ]
    return "\n".join(md_parts)


def build_meeting_notebook_markdown(
    period_label,
    tgt_ym_label,
    staff_label,
    kpi_dict,
    staff_df,
    top_cust_df,
    up_cust_df,
    down_cust_df,
    new_prod_df,
    inv_alert_df,
    shortage_cnt,
    reorder_cnt,
    cards_data,
    max_yayoi_str="",
):
    """営業会議ダッシュボード（統合版）の全確定データ＋各社の営業活動・今後の予定メモを Gemini Notebook 用 Markdown へ出力"""
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    k_sales = int(kpi_dict.get("sales", 0))
    k_tgt = int(kpi_dict.get("target", 0))
    k_bl = int(kpi_dict.get("backlog", 0))
    k_fc = int(kpi_dict.get("forecast", k_sales + k_bl))
    k_yoy_diff = int(kpi_dict.get("yoy_diff", 0))
    k_prof = int(kpi_dict.get("profit", 0))
    k_custs = int(kpi_dict.get("cust_cnt", 0))

    md_parts = [
        f"# 営業会議アーカイブ（{tgt_ym_label} ／ 対象：{staff_label}）",
        "",
        "## 1. 会議データ前提",
        f"- **集計期間**: {period_label}",
        f"- **比較シート基準月**: {tgt_ym_label}",
        f"- **対象担当**: {staff_label}",
        f"- **弥生データ最新日**: {max_yayoi_str or '-'} ／ **出力日時**: {now_s} JST",
        f"- **見込計上基準**: {kpi_dict.get('backlog_note', '-')}",
        "",
        "## 2. エグゼクティブKPIサマリー（確定値）",
        "| 指標 | 実績・数値 | 補足 |",
        "| --- | --- | --- |",
        f"| 確定売上合計 | ¥{k_sales:,} | 目標 ¥{k_tgt:,}（差額 {k_sales - k_tgt:+,}円） |",
        f"| 目標達成率 | {kpi_dict.get('ach_str', '-')} | 通期進捗率: {kpi_dict.get('ytd_ach_str', '-')} |",
        f"| 着地見込（未出荷残含） | ¥{k_fc:,} | 未出荷残 +¥{k_bl:,} ／ 見込達成率 {kpi_dict.get('fc_ach_str', '-')} |",
        f"| 前年同期比 | {kpi_dict.get('yoy_str', '-')} | 前年差 {k_yoy_diff:+,}円 |",
        f"| 粗利額（粗利率） | ¥{k_prof:,}（{kpi_dict.get('margin_str', '-')}） | 稼働得意先数 {k_custs:,}社 |",
        f"| 在庫アラート | 確保割れ {int(shortage_cnt):,}品番 ／ 要発注 {int(reorder_cnt):,}品番 | 処分品除く |",
        "",
    ]

    if staff_df is not None and not staff_df.empty:
        s_cols = [c for c in ["順位", "担当者", "販売金額", "未出荷注文残", "着地見込額(残含)", "期間目標額", "目標達成率", "見込達成率(残含)", "通期進捗率", "前年比", "増減額", "粗利額", "粗利率"] if c in staff_df.columns]
        md_parts += [
            "## 3. 担当者別 売上・目標達成実績",
            _df_to_md_table(staff_df[s_cols], max_rows=30),
            "",
        ]

    if top_cust_df is not None and not top_cust_df.empty:
        tc_cols = [c for c in ["順位", "客先名", "売上実績", "前年実績", "前年比", "増減", "今期累計実績", "前期累計実績", "累計前年比"] if c in top_cust_df.columns]
        md_parts += [
            f"## 4. 上位客先別 売上実績（{tgt_ym_label}）",
            _df_to_md_table(top_cust_df[tc_cols], max_rows=35),
            "",
        ]

    if (up_cust_df is not None and not up_cust_df.empty) or (down_cust_df is not None and not down_cust_df.empty):
        md_parts.append("## 5. 得意先別 前年比 変動トピック")
        if up_cust_df is not None and not up_cust_df.empty:
            uc_cols = [c for c in ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"] if c in up_cust_df.columns]
            md_parts += ["### 大幅アップ 得意先 TOP10", _df_to_md_table(up_cust_df[uc_cols], max_rows=10), ""]
        if down_cust_df is not None and not down_cust_df.empty:
            dc_cols = [c for c in ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"] if c in down_cust_df.columns]
            md_parts += ["### 要注意ダウン 得意先 TOP10", _df_to_md_table(down_cust_df[dc_cols], max_rows=10), ""]

    if new_prod_df is not None and not new_prod_df.empty:
        np_cols = [c for c in ["順位", "商品コード", "商品名", "初回売上日", "導入社数", "数量", "販売金額", "粗利額", "粗利率"] if c in new_prod_df.columns]
        md_parts += [
            "## 6. 直近1年 新商品売上 TOP15",
            _df_to_md_table(new_prod_df[np_cols], max_rows=15),
            "",
        ]

    if inv_alert_df is not None and not inv_alert_df.empty:
        ia_cols = [c for c in ["判定", "倉庫", "商品コード", "商品名", "良品在庫", "入荷予定", "弥生確保数", "有効フリー在庫", "発注点", "発注検討差", "入荷予定日"] if c in inv_alert_df.columns]
        md_parts += [
            f"## 7. 在庫不足・要発注アラート（確保割れ {int(shortage_cnt)}件 ／ 要発注 {int(reorder_cnt)}件）",
            _df_to_md_table(inv_alert_df[ia_cols], max_rows=25),
            "",
        ]

    if cards_data:
        md_parts.append(f"## 8. 上位社 売上比較シート ＆ 営業活動・今後の予定メモ（{tgt_ym_label}）")
        for ci, card in enumerate(cards_data, 1):
            cur_top_s = " / ".join(
                f"{r['sku']}({int(r['qty']):,}個・¥{int(r['amt']):,})"
                for r in (card.get("cur_rows") or []) if str(r.get("sku", "")).strip()
            ) or "なし"
            ly_top_s = " / ".join(
                f"{r['sku']}({int(r['qty']):,}個・¥{int(r['amt']):,})"
                for r in (card.get("ly_rows") or []) if str(r.get("sku", "")).strip()
            ) or "なし"
            act_t = str(card.get("activity_text", "") or "").strip() or "（未記入）"
            pln_t = str(card.get("plan_text", "") or "").strip() or "（未記入）"
            md_parts += [
                f"### {ci}. {card.get('cust_name', '')}（ID: {card.get('cust_id', '-') or '-'}）",
                f"- **{card.get('cur_label', '当月')}**: ¥{int(card.get('cur_total', 0)):,}（前年 ¥{int(card.get('ly_total', 0)):,} ／ 昨対比 **{card.get('yoy_rate', '-')}**）",
                f"- **{card.get('next_label', '次月進捗')}**: {card.get('as_of_label', '')} ¥{int(card.get('next_total', 0)):,}（前年同月 ¥{int(card.get('prev_fy_total', 0)):,} ／ 昨対進捗 **{card.get('next_yoy_rate', '-')}**）",
                f"- **当月主力TOP5**: {cur_top_s}",
                f"- **前年主力TOP5**: {ly_top_s}",
                f"- **この1ヶ月の主な営業活動**: {act_t}",
                f"- **今後の予定**: {pln_t}",
                "",
            ]

    md_parts += [
        "## 9. Gemini Notebook 活用プロンプト例",
        "- 「先月の『今後の予定』に書かれていた施策のうち、今月の『主な営業活動』に結果が出ていない案件を一覧にして」",
        "- 「過去3ヶ月分のアーカイブを横断して、売上が継続して落ちている取引先と共通要因をまとめて」",
        "- 「今回の会議サマリーから、経営陣向けの3分報告スライド構成（5枚）を作って」",
    ]
    return "\n".join(md_parts)


def build_proposals_notebook_markdown(proposals_list, drive_cache_updated_at=""):
    """商品提案・進捗管理の全件履歴台帳（提案ID・日時・提案者・ステータス・メモ・社内コメント全文）を Gemini Notebook 用 Markdown へ出力"""
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    p_list = list(proposals_list or [])
    stat_counts = {s: sum(1 for p in p_list if p.get("status") == s) for s in PROPOSAL_STATUS_LIST}

    md_parts = [
        "# 商品提案・進捗管理 全履歴台帳（最新統合版）",
        "",
        "## 1. 台帳メタ情報（最新1本に差し替え運用推奨）",
        f"- **出力日時**: {now_s} JST",
        f"- **登録提案総数**: {len(p_list):,} 件",
        f"- **Googleドライブ抽出キャッシュ更新**: {drive_cache_updated_at or '未同期'}",
        "- **ステータス内訳**: " + " ／ ".join(f"{k}: {v}件" for k, v in stat_counts.items() if v > 0),
        "",
    ]

    if not p_list:
        md_parts.append("※現在登録されている商品提案はありません。")
        return "\n".join(md_parts)

    # 2. 担当者別 提出件数・ポイント集計
    pt_rows = []
    for p in p_list:
        st_nm = str(p.get("status", "起案中") or "起案中")
        pt_v = PROPOSAL_POINT_MAP.get(st_nm, 1)
        pt_rows.append({
            "提案者": str(p.get("staff", "未設定") or "未設定").strip(),
            "年月": _get_proposal_ym(p),
            "ステータス": st_nm,
            "ポイント": pt_v,
        })
    pt_df = pd.DataFrame(pt_rows)
    st_agg = pt_df.groupby("提案者", as_index=False).agg(
        提出件数=("ステータス", "count"),
        継続検討=("ポイント", lambda s: int((s == 10).sum())),
        商品化=("ポイント", lambda s: int((s == 25).sum())),
        ヒット=("ポイント", lambda s: int((s == 50).sum())),
        獲得ポイント=("ポイント", "sum"),
    ).sort_values(["獲得ポイント", "提出件数"], ascending=[False, False]).reset_index(drop=True)
    st_agg.insert(0, "順位", range(1, len(st_agg) + 1))

    md_parts += [
        "## 2. 担当者別 提案実績・報奨ポイント集計",
        _df_to_md_table(st_agg, max_rows=30),
        "",
    ]

    # 3. 全提案インデックス表（新しい順）
    def _prop_sort_key(p):
        ym_k = str(_get_proposal_ym(p) or "")
        up_k = str(p.get("updated_at", "") or "")
        pid_k = str(p.get("prop_id", "") or "")
        return (ym_k, up_k, pid_k)

    sorted_props = sorted(p_list, key=_prop_sort_key, reverse=True)
    idx_rows = []
    for p in sorted_props:
        cm_l = p.get("comments", []) or []
        files_s = ", ".join([x for x in [p.get("file_name"), p.get("pdf_file"), p.get("excel_file"), p.get("img_file")] if str(x or "").strip()]) or "-"
        idx_rows.append({
            "提案ID": str(p.get("prop_id", "")),
            "提案年月": _get_proposal_ym(p),
            "提案者": str(p.get("staff", "未設定") or "未設定"),
            "ステータス": str(p.get("status", "起案中") or "起案中"),
            "提案商品名": str(p.get("prod_name", "") or "").replace("\n", " "),
            "目標時期": str(p.get("target_date", "") or "-"),
            "コメント数": len(cm_l),
            "いいね数": len(p.get("likes", []) or []),
            "更新日": str(p.get("updated_at", "") or "-"),
            "関連資料": files_s[:50],
        })
    md_parts += [
        f"## 3. 商品提案 一覧インデックス（全 {len(sorted_props):,} 件・新しい順）",
        _df_to_md_table(pd.DataFrame(idx_rows), max_rows=500),
        "",
        "## 4. 個別提案 詳細履歴（提案メモ・社内コメント全文）",
    ]

    for p in sorted_props:
        pid = str(p.get("prop_id", "") or "")
        pname = str(p.get("prod_name", "") or "")
        staff_s = str(p.get("staff", "未設定") or "未設定")
        st_s = str(p.get("status", "起案中") or "起案中")
        ym_s = _get_proposal_ym(p)
        tgt_s = str(p.get("target_date", "") or "-")
        upd_s = str(p.get("updated_at", "") or "-")
        memo_s = str(p.get("memo", "") or "").strip() or "（メモなし）"
        sh_s = str(p.get("sheet_name", "") or "").strip()
        rel_s = str(p.get("drive_rel_path", "") or "").strip()
        fn_s = str(p.get("file_name", "") or "").strip()
        likes_l = [str(x) for x in (p.get("likes", []) or []) if str(x).strip()]
        cm_l = p.get("comments", []) or []

        md_parts.append(f"### [{pid}] {pname}")
        md_parts.append(f"- **提案年月**: {ym_s} ／ **提案者**: {staff_s} ／ **ステータス**: {st_s} ／ **目標時期**: {tgt_s} ／ **最終更新**: {upd_s}")
        if sh_s or fn_s or rel_s:
            md_parts.append(f"- **元資料**: ファイル=`{fn_s or '-'}` ／ シート=`{sh_s or '-'}` ／ パス=`{rel_s or '-'}`")
        if likes_l:
            md_parts.append(f"- **いいね ({len(likes_l)}名)**: {', '.join(likes_l)}")
        md_parts.append(f"- **概要・メモ**: {memo_s}")
        if cm_l:
            md_parts.append("- **社内コメント履歴**:")
            for cm in cm_l:
                if isinstance(cm, dict):
                    c_at = str(cm.get("at", cm.get("time", "")) or "")
                    c_au = str(cm.get("author", "") or "")
                    c_tx = str(cm.get("text", "") or "").replace("\n", " ")
                    md_parts.append(f"  - [{c_at}] **{c_au}**: {c_tx}")
        md_parts.append("")

    md_parts += [
        "## 5. Gemini Notebook 検索・企画活用プロンプト例",
        "- 「『防災』『防犯』『介護』に関連する過去の提案を、提案日・提案者・ステータス・コメント付きで一覧にして」",
        "- 「過去に見送りになった提案の主な理由を分類して、次の企画で避けるべきポイントをまとめて」",
        "- 「〇〇さんが過去に出した提案の傾向と、まだ商品化されていない有望案をピックアップして」",
    ]
    return "\n".join(md_parts)


def build_amazon_research_notebook_markdown(w_df, cond_info, max_table_rows=100, max_detail_rows=50):
    """Amazon売れ筋リサーチ（セラースプライト）の絞り込み結果を Gemini Notebook / AI企画立案用 Markdown へ出力"""
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    tot_hit = len(w_df) if w_df is not None else 0
    tot_mo_qty = int(w_df["月間販売数"].sum()) if tot_hit > 0 else 0
    tot_mo_sales = int(w_df["月間販売額"].sum()) if tot_hit > 0 else 0
    avg_p = int(w_df["価格"].mean()) if tot_hit > 0 else 0
    med_p = int(w_df["価格"].median()) if tot_hit > 0 else 0
    avg_rt = float(w_df.loc[w_df["評価値"] > 0, "評価値"].mean()) if (tot_hit > 0 and (w_df["評価値"] > 0).any()) else 0.0
    low_rt_cnt = int(((w_df["評価値"] > 0) & (w_df["評価値"] <= 3.9)).sum()) if tot_hit > 0 else 0

    md_parts = [
        f"# Amazon売れ筋リサーチ 市場・競合分析レポート",
        "",
        "## 1. 抽出条件（セラースプライト）",
        f"- **対象データ**: {cond_info.get('file', 'すべて')}",
        f"- **発掘プリセット**: {cond_info.get('preset', '-')}",
        f"- **カテゴリー**: {cond_info.get('pcat', 'すべて')} ＞ {cond_info.get('subcat', 'すべて')}",
        f"- **キーワード**: {cond_info.get('kw', '') or '（指定なし）'}",
        f"- **ブランド / 所在地**: {cond_info.get('brand', 'すべて')} ／ {cond_info.get('loc', 'すべて')}",
        f"- **並び順**: {cond_info.get('sort', '-')} ／ **出力日時**: {now_s} JST",
        "",
        "## 2. 市場規模・価格帯サマリー（該当全件）",
        "| 指標 | 集計値 |",
        "| --- | --- |",
        f"| 該当商品数 | {tot_hit:,} 件 |",
        f"| 月間販売数 合計 | {tot_mo_qty:,} 個 |",
        f"| 月間販売額 合計 | ¥{tot_mo_sales:,} |",
        f"| 平均価格 / 中央値価格 | ¥{avg_p:,} / ¥{med_p:,} |",
        f"| 平均評価値 / 評価3.9以下（改良余地あり） | ★{avg_rt:.2f} / {low_rt_cnt:,} 件 |",
        "",
    ]

    if tot_hit == 0:
        md_parts.append("※該当商品はありませんでした。")
        return "\n".join(md_parts)

    # 3. 子カテゴリー別集計
    if "子カテゴリー" in w_df.columns:
        sub_agg = w_df.groupby("子カテゴリー", as_index=False).agg(
            商品数=("ASIN", "count"),
            月間販売数計=("月間販売数", "sum"),
            月間販売額計=("月間販売額", "sum"),
            平均価格=("価格", "mean"),
            平均評価=("評価値", "mean"),
        ).sort_values("月間販売額計", ascending=False).reset_index(drop=True)
        sub_agg["平均価格"] = sub_agg["平均価格"].round().astype(int)
        sub_agg["平均評価"] = sub_agg["平均評価"].map(lambda x: f"{x:.2f}" if pd.notna(x) and x > 0 else "-")
        md_parts += [
            "## 3. 子カテゴリー別 売れ筋集計（上位20カテゴリー）",
            _df_to_md_table(sub_agg, max_rows=20),
            "",
        ]

    # 4. 上位商品 比較テーブル
    top_tbl = w_df.head(max_table_rows).copy().reset_index(drop=True)
    top_tbl.insert(0, "順位", range(1, len(top_tbl) + 1))
    top_tbl["評価"] = top_tbl["評価値"].map(lambda x: f"★{x:.1f}" if pd.notna(x) and x > 0 else "-")
    top_tbl["前月比"] = top_tbl["前月比成長率"].map(lambda x: f"{x:+.0f}%" if pd.notna(x) else "-")
    top_tbl["商品名(抜粋)"] = top_tbl["タイトル"].astype(str).str.slice(0, 42)
    t_cols = ["順位", "ASIN", "ブランド", "商品名(抜粋)", "価格", "月間販売数", "月間販売額", "評価", "評価数", "月間レビュー増", "前月比", "出品日付", "セラー所在地"]
    md_parts += [
        f"## 4. 売れ筋商品 比較一覧（上位 {len(top_tbl):,} 件）",
        _df_to_md_table(top_tbl[[c for c in t_cols if c in top_tbl.columns]], max_rows=max_table_rows),
        "",
        f"## 5. 上位 {min(tot_hit, max_detail_rows):,} 商品の特徴・強み・製品概要（企画・差別化分析用）",
    ]

    for idx_r, (_, r) in enumerate(w_df.head(max_detail_rows).iterrows(), 1):
        asin_v = str(r.get("ASIN", "") or "")
        ttl_v = str(r.get("タイトル", "") or "").replace("\n", " ")
        br_v = str(r.get("ブランド", "") or "-")
        p_v = int(clean_num(r.get("価格", 0)))
        q_v = int(clean_num(r.get("月間販売数", 0)))
        s_v = int(clean_num(r.get("月間販売額", 0)))
        rt_v = float(r.get("評価値", 0) or 0)
        rc_v = int(clean_num(r.get("評価数", 0)))
        loc_v = str(r.get("セラー所在地", "") or "-")
        sz_v = str(r.get("商品サイズ区分", "") or "-")
        dt_v = str(r.get("出品日付", "") or "-")
        url_v = str(r.get("URL", "") or f"https://www.amazon.co.jp/dp/{asin_v}")
        str_v = str(r.get("強み", "") or "").replace("\n", " ").strip()
        ov_v = str(r.get("製品概要", "") or "").replace("\n", " ").strip()

        md_parts.append(f"### {idx_r}. [{asin_v}] {ttl_v}")
        md_parts.append(f"- **ブランド**: {br_v} ／ **価格**: ¥{p_v:,} ／ **月間販売**: {q_v:,}個（¥{s_v:,}） ／ **評価**: ★{rt_v:.1f}（{rc_v:,}件）")
        md_parts.append(f"- **出品日**: {dt_v} ／ **セラー**: {loc_v} ／ **サイズ区分**: {sz_v} ／ **URL**: {url_v}")
        if str_v:
            md_parts.append(f"- **特徴・強み**: {str_v[:350]}")
        if ov_v:
            md_parts.append(f"- **製品概要**: {ov_v[:350]}")
        md_parts.append("")

    md_parts += [
        "## 6. Gemini Notebook 企画立案プロンプト例",
        "- 「評価3.9以下で月間販売数が多い商品の共通点と、自社（旭電機化成・スマイルキッズ）で改良して勝てる新商品コンセプトを3案作って」",
        "- 「過去の『商品提案・全履歴台帳』と照合して、すでに社内で過去に似た案が出ていないか確認して」",
        "- 「売れ筋価格帯とサイズ区分から、FBA手数料を抑えて粗利35%以上を狙える仕様と販売価格を提案して」",
    ]
    return "\n".join(md_parts)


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
    p_list = ["（すべて）"] + sorted((p_codes[valid_p] + " : " + p_names[valid_p]).tolist())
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

_is_sales_analysis_view = view_type not in ['🏛️ 営業会議ダッシュボード（統合版）', '📑 営業会議用：上位客先別売上実績', '📊 営業会議用：上位社 売上比較シート', '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)', '🚀 次回値上げ・価格改定シミュレーター', '💡 商品提案・進捗管理', '📢 Amazon広告ROAS・損益分岐分析', '🔍 Amazon売れ筋リサーチ', '📦 Amazon注文・FBA出荷実績（SP-API）', '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)']
exclude_smilekids_ana = False
if _is_sales_analysis_view:
    prod_first_seen_dt, code_to_name, prod_list, all_unique_custs, _cust_norm_pairs, _sku_norm_pairs, _pname_norm_pairs = _build_sales_lookup_cache(
        len(df), str(max_date), len(jan_title_dict or {})
    )
    # 検索条件クリア予約があればウィジェット描画前に安全リセット
    if st.session_state.pop("_ana_reset_filters_req", False):
        st.session_state["ana_sel_cust_box"] = "（すべて）"
        st.session_state["ana_search_cust_box"] = ""
        st.session_state["ana_sel_prod_box"] = "（すべて）"
        st.session_state["ana_search_prod_box"] = ""
        st.session_state["analysis_staff_sel_v2"] = "（すべて）"

    col_mode, col_ym_area, col_staff = st.columns([1.0, 2.5, 1.5])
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

    with col_staff:
        staff_options = ["（すべて）"] + list(cached_staff_list)
        _ana_def_st = active_bookmark_staff if active_bookmark_staff in staff_options else "（すべて）"
        if st.session_state.get("analysis_staff_sel_v2") not in staff_options:
            st.session_state["analysis_staff_sel_v2"] = _ana_def_st
        sel_staff = st.selectbox("担当者指定", staff_options, key="analysis_staff_sel_v2")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        _cust_opts_ana = ["（すべて）"] + all_unique_custs
        if st.session_state.get("ana_sel_cust_box") not in _cust_opts_ana:
            st.session_state["ana_sel_cust_box"] = "（すべて）"
        sel_cust = st.selectbox("得意先名", _cust_opts_ana, key="ana_sel_cust_box")
    with c2:
        search_cust = st.text_input("🔍 得意先検索（AND・大文字小文字無視）", placeholder="例: 丸藤 / アマゾン セラー...", key="ana_search_cust_box")
    with c3:
        if st.session_state.get("ana_sel_prod_box") not in prod_list:
            st.session_state["ana_sel_prod_box"] = "（すべて）"
        sel_prod = st.selectbox("商品選択", prod_list, key="ana_sel_prod_box")
    with c4:
        search_prod = st.text_input("🔍 商品検索（AND・品番/品名横断）", placeholder="例: 防災 トイレ / abo-08...", key="ana_search_prod_box")

    matched_custs = []
    chosen_sub_branch = "（すべて合算）"
    if search_cust.strip():
        _kws_c = _split_search_keywords(search_cust)
        matched_custs = [orig for orig, norm in _cust_norm_pairs if all(k in norm for k in _kws_c)]
    if len(matched_custs) > 1:
        st.info(f"💡 「{search_cust.strip()}」で **{len(matched_custs)} 件** の得意先が見つかりました：")
        chosen_sub_branch = st.selectbox("🎯 対象の取引先を選択", [f"（該当する全{len(matched_custs)}件を合算表示）"] + matched_custs, key="ana_chosen_sub_branch_box")

    limit_col, sk_col, clr_col, _ = st.columns([1.0, 1.8, 1.0, 1.2])
    with limit_col:
        limit_val = st.selectbox("表示件数", [50, 100, 200, 500, "全件"], index=0, key="ana_limit_val_box")
    with sk_col:
        st.write("")
        exclude_smilekids_ana = st.checkbox(
            "🏢 自社拠点（スマイルキッズ）を除外",
            value=False,
            key="ana_exclude_smilekids_chk",
            help="ONにすると営業会議ダッシュボードと同じくスマイルキッズ株式会社（自社拠点）の売上を除外して集計します。",
        )
    with clr_col:
        st.write("")
        if st.button("🔄 検索条件クリア", use_container_width=True, key="ana_reset_filters_btn"):
            st.session_state["_ana_reset_filters_req"] = True
            st.rerun()
else:
    prod_first_seen_dt, code_to_name, prod_list, all_unique_custs = {}, {}, ["（すべて）"], []
    _cust_norm_pairs, _sku_norm_pairs, _pname_norm_pairs = [], [], []
    date_mode = "年月で指定"
    ym_start = st.session_state.get("analysis_ym_start_v3", latest_ym)
    ym_end = st.session_state.get("analysis_ym_end_v3", latest_ym)
    sel_staff, sel_cust, search_cust, sel_prod, search_prod, limit_val, matched_custs, chosen_sub_branch = "（すべて）", "（すべて）", "", "（すべて）", "", 50, [], ""
one_year_ago_date = pd.Timestamp(max_date) - pd.DateOffset(years=1)
active_months_list = []

if view_type in ['🏛️ 営業会議ダッシュボード（統合版）', '📑 営業会議用：上位客先別売上実績', '📊 営業会議用：上位社 売上比較シート', '💡 商品提案・進捗管理', '📢 Amazon広告ROAS・損益分岐分析', '🔍 Amazon売れ筋リサーチ', '📦 Amazon注文・FBA出荷実績（SP-API）', '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)']:
    filtered, ly_filtered, period_text = pd.DataFrame(), pd.DataFrame(), ""
elif view_type == '✨ 新商品売上分析（直近1年）':
    true_new_skus = {sku for sku, f_dt in prod_first_seen_dt.items() if pd.notna(f_dt) and f_dt >= one_year_ago_date}
    filtered = df[(df["日付_dt"] >= one_year_ago_date) & (df["商品コード"].isin(true_new_skus))].copy()
    period_text = f"{one_year_ago_date.strftime('%Y/%m/%d')} 〜 {max_date.strftime('%Y/%m/%d')}（直近1年間に初登場した新商品）"
    ly_filtered = pd.DataFrame()
else:
    if date_mode == "年月で指定":
        s_ym_calc, e_ym_calc = (ym_end, ym_start) if ym_start > ym_end else (ym_start, ym_end)
        filtered = df[(df["年月"] >= s_ym_calc) & (df["年月"] <= e_ym_calc)]
        period_text = f"{s_ym_calc} 〜 {e_ym_calc}" if s_ym_calc != e_ym_calc else f"{s_ym_calc}（単月）"
        s_y, s_m = int(s_ym_calc[:4]), int(s_ym_calc[5:7])
        e_y, e_m = int(e_ym_calc[:4]), int(e_ym_calc[5:7])
        ly_filtered = df[(df["年月"] >= f"{s_y - 1}年{s_m:02d}月") & (df["年月"] <= f"{e_y - 1}年{e_m:02d}月")]
        active_months_list = [int(ym[5:7]) for ym in valid_ym if s_ym_calc <= ym <= e_ym_calc]
    else:
        dt_s, dt_e = pd.to_datetime(d_start), pd.to_datetime(d_end)
        if dt_s > dt_e: dt_s, dt_e = dt_e, dt_s
        filtered = df[(df["日付_dt"] >= dt_s) & (df["日付_dt"] <= dt_e)]
        period_text = f"{dt_s.strftime('%Y/%m/%d')} 〜 {dt_e.strftime('%Y/%m/%d')}"
        ly_filtered = df[(df["日付_dt"] >= (dt_s - pd.DateOffset(years=1))) & (df["日付_dt"] <= (dt_e - pd.DateOffset(years=1)))]
        active_months_list = [int(ym[5:7]) for ym in sorted(filtered["年月"].dropna().unique()) if len(ym) >= 7]

if view_type not in ['🏛️ 営業会議ダッシュボード（統合版）', '📑 営業会議用：上位客先別売上実績', '📊 営業会議用：上位社 売上比較シート', '🛒 アマゾン日別注文数＆利益計算出力', '📢 Amazon広告ROAS・損益分岐分析', '📦 Amazon注文・FBA出荷実績（SP-API）', '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)']:
    if exclude_smilekids_ana:
        filtered = _exclude_smilekids_cust(filtered)
        if not ly_filtered.empty:
            ly_filtered = _exclude_smilekids_cust(ly_filtered)
    if sel_cust != "（すべて）":
        filtered = filtered[filtered["得意先名"] == sel_cust]
        if not ly_filtered.empty: ly_filtered = ly_filtered[ly_filtered["得意先名"] == sel_cust]
    if search_cust.strip():
        if len(matched_custs) > 1 and not chosen_sub_branch.startswith("（該当する全"):
            filtered = filtered[filtered["得意先名"] == chosen_sub_branch]
            if not ly_filtered.empty: ly_filtered = ly_filtered[ly_filtered["得意先名"] == chosen_sub_branch]
        else:
            filtered, _ = _filter_df_by_cust_keywords_fast(filtered, _cust_norm_pairs, search_cust)
            if not ly_filtered.empty:
                ly_filtered, _ = _filter_df_by_cust_keywords_fast(ly_filtered, _cust_norm_pairs, search_cust)
    if sel_staff != "（すべて）":
        filtered = filtered[filtered["担当者"] == sel_staff]
        if not ly_filtered.empty: ly_filtered = ly_filtered[ly_filtered["担当者"] == sel_staff]
    if sel_prod != "（すべて）":
        code = sel_prod.split(" : ")[0]
        filtered = filtered[filtered["商品コード"] == code]
        if not ly_filtered.empty: ly_filtered = ly_filtered[ly_filtered["商品コード"] == code]
    if search_prod.strip():
        filtered = _filter_df_by_prod_keywords_fast(filtered, _sku_norm_pairs, _pname_norm_pairs, search_prod)
        if not ly_filtered.empty:
            ly_filtered = _filter_df_by_prod_keywords_fast(ly_filtered, _sku_norm_pairs, _pname_norm_pairs, search_prod)

    total_sales = int(filtered["金額"].sum()) if not filtered.empty else 0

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

        _nb_c1, _nb_c2 = st.columns([3.7, 1.5])
        with _nb_c1:
            _tag_parts = [f"📅 <b>{period_text}</b>"]
            if sel_staff != "（すべて）":
                _tag_parts.append(f"👤 担当: <b>{sel_staff}</b>")
            if _cond_cust_lbl != "（すべて）":
                _tag_parts.append(f"🏢 得意先: <b>{_cond_cust_lbl}</b>")
            if _cond_prod_lbl != "（すべて）":
                _tag_parts.append(f"📦 商品: <b>{_cond_prod_lbl}</b>")
            if exclude_smilekids_ana:
                _tag_parts.append("🚫 自社拠点除外")
            st.markdown(
                f"<div style='background:#f8fafc; border:1px solid #cbd5e1; border-left:4px solid #2563eb; border-radius:6px; padding:6px 11px; font-size:12.5px; line-height:1.55;'>"
                f"🎯 {' ｜ '.join(_tag_parts)}<br>"
                f"📊 <b>確定合計:</b> <span style='color:#d93025; font-weight:800;'>¥{total_sales:,}</span>"
                f"（数量 <b>{_ana_tot_qty:,}個</b> ／ 粗利 <b>¥{_ana_tot_prof:,}</b> [{_ana_tot_mgn}] ／ 前年比 <b>{_ana_yoy_str}</b> ／ {_ana_cust_cnt:,}社・{_ana_sku_cnt:,}品番）"
                f"</div>",
                unsafe_allow_html=True,
            )
        with _nb_c2:
            if not filtered.empty:
                _safe_fn_tag = re.sub(r'[\\/:*?"<>|\s]+', '_', f"{search_prod.strip() or (sel_prod.split(' : ')[0] if sel_prod != '（すべて）' else '')}_{search_cust.strip() or (sel_cust if sel_cust != '（すべて）' else '')}".strip("_"))[:28]
                _md_fname = f"売上分析AI資料用_{_safe_fn_tag + '_' if _safe_fn_tag else ''}{_now_jst_safe().strftime('%Y%m%d')}.md"
                if st.session_state.get("_ana_nb_md_text"):
                    st.download_button(
                        "💾 AI資料用(.md)をダウンロード",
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
                            view_type, period_text, filtered, ly_filtered, _ana_cond_dict, max_yayoi_str=_max_dt_str
                        )
                        st.rerun()

        if st.session_state.get("_ana_nb_md_text"):
            with st.expander("📋 AI・Gemini Notebook用 確定データプレビュー（コピーしてそのまま貼り付けも可）", expanded=False):
                st.caption("💡 上の「💾 AI資料用(.md)をダウンロード」で保存して Gemini Notebook のソースへ追加するか、下のコードブロック右上のコピーボタンからそのままAIへ渡せます。")
                st.code(st.session_state["_ana_nb_md_text"][:18000], language="markdown")

# ========================================================
# ★ 🏛️ 営業会議ダッシュボード（統合版：A担当者切替・B常時KPI・C変動トピック・Dパワポ出力・F投影モード）
# ========================================================
@st.cache_resource(show_spinner=False, max_entries=1)
def _get_meeting_clean_df_cached(df_len, data_sig):
    """営業会議用：スマイルキッズ（自社拠点）除外済みDataFrameを初回1回だけ作成・共有"""
    return _exclude_smilekids_cust(df)


@st.cache_data(show_spinner=False, max_entries=16, ttl=900)
def _compute_meeting_core_cached(df_len, data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, fiscal_year, latest_ym):
    """営業会議KPI・担当者別基本集計をキャッシュし、タブ切替やPOP開閉のたびに27万行を再計算しない"""
    m_df_clean = _get_meeting_clean_df_cached(df_len, data_sig)
    m_cur_all = m_df_clean[(m_df_clean["年月"] >= m_s_ym) & (m_df_clean["年月"] <= m_e_ym)]
    m_ly_all = m_df_clean[(m_df_clean["年月"] >= m_ly_s_ym) & (m_df_clean["年月"] <= m_ly_e_ym)]
    m_cur_df = m_cur_all if cur_m_staff == "（すべて）" else m_cur_all[m_cur_all["担当者"] == cur_m_staff]
    m_ly_df = m_ly_all if cur_m_staff == "（すべて）" else m_ly_all[m_ly_all["担当者"] == cur_m_staff]

    if not m_cur_df.empty:
        m_st_base = m_cur_df.groupby("担当者").agg(
            販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"),
            粗利額=("粗利額", "sum"), 担当得意先数=("得意先名", "nunique"), 取扱品目数=("商品コード", "nunique"),
        ).reset_index()
        m_st_base = m_st_base[m_st_base["担当者"].astype(str).str.strip() != ""]
        if not m_ly_df.empty:
            _ly_st_m = m_ly_df.groupby("担当者").agg(前年売上額=("金額", "sum")).reset_index()
            m_st_base = pd.merge(m_st_base, _ly_st_m, on="担当者", how="left").fillna(0)
        else:
            m_st_base["前年売上額"] = 0
        m_st_base["前年売上額"] = m_st_base["前年売上額"].astype(int)
    else:
        m_st_base = pd.DataFrame()

    kpi_sales = int(m_cur_df["金額"].sum()) if not m_cur_df.empty else 0
    kpi_prof = int(m_cur_df["粗利額"].sum()) if not m_cur_df.empty else 0
    kpi_cust_cnt = int(m_cur_df["得意先名"].nunique()) if not m_cur_df.empty else 0
    if cur_m_staff == "（すべて）":
        kpi_ly = int(m_ly_all["金額"].sum()) if not m_ly_all.empty else 0
    else:
        _cur_st_custs = set(m_cur_df["得意先名"].dropna().unique()) if not m_cur_df.empty else set()
        if _cur_st_custs and not m_ly_all.empty:
            kpi_ly = int(m_ly_all[m_ly_all["得意先名"].isin(_cur_st_custs)]["金額"].sum())
        else:
            kpi_ly = int(m_ly_df["金額"].sum()) if not m_ly_df.empty else 0

    _ytd_start_ym = f"{fiscal_year}年07月"
    _ytd_scope = m_df_clean[(m_df_clean["年月"] >= _ytd_start_ym) & (m_df_clean["年月"] <= latest_ym)]
    if cur_m_staff != "（すべて）":
        _ytd_scope = _ytd_scope[_ytd_scope["担当者"] == cur_m_staff]
    _ytd_sales = int(_ytd_scope["金額"].sum()) if not _ytd_scope.empty else 0

    return m_st_base, kpi_sales, kpi_prof, kpi_cust_cnt, kpi_ly, _ytd_sales


@st.cache_data(show_spinner=False, max_entries=16, ttl=900)
def _compute_meeting_topics_cached(df_len, data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, one_year_ago_iso, max_date_str, jan_len):
    """Tab⑤ 変動・注目トピック（大幅ダウン/大幅アップ得意先・新商品TOP10）をキャッシュ計算"""
    m_df_clean = _get_meeting_clean_df_cached(df_len, data_sig)
    m_cur_all = m_df_clean[(m_df_clean["年月"] >= m_s_ym) & (m_df_clean["年月"] <= m_e_ym)]
    m_ly_all = m_df_clean[(m_df_clean["年月"] >= m_ly_s_ym) & (m_df_clean["年月"] <= m_ly_e_ym)]
    m_cur_df = m_cur_all if cur_m_staff == "（すべて）" else m_cur_all[m_cur_all["担当者"] == cur_m_staff]
    m_ly_df = m_ly_all if cur_m_staff == "（すべて）" else m_ly_all[m_ly_all["担当者"] == cur_m_staff]

    _c_cur_t = m_cur_df.groupby("得意先名").agg(担当者=("担当者", "last"), 当年売上=("金額", "sum")).reset_index() if not m_cur_df.empty else pd.DataFrame(columns=["得意先名", "担当者", "当年売上"])
    if cur_m_staff == "（すべて）":
        _c_ly_t = m_ly_all.groupby("得意先名").agg(前年売上=("金額", "sum")).reset_index() if not m_ly_all.empty else pd.DataFrame(columns=["得意先名", "前年売上"])
    else:
        _topic_cust_pool = set(_c_cur_t["得意先名"].dropna().unique()) | (set(m_ly_df["得意先名"].dropna().unique()) if not m_ly_df.empty else set())
        _ly_pool_df = m_ly_all[m_ly_all["得意先名"].isin(_topic_cust_pool)] if (_topic_cust_pool and not m_ly_all.empty) else pd.DataFrame()
        _c_ly_t = _ly_pool_df.groupby("得意先名").agg(前年売上=("金額", "sum")).reset_index() if not _ly_pool_df.empty else pd.DataFrame(columns=["得意先名", "前年売上"])

    _c_diff_t = pd.merge(_c_cur_t, _c_ly_t, on="得意先名", how="outer").fillna(0)
    if not _c_diff_t.empty:
        _c_diff_t["担当者"] = _c_diff_t.apply(lambda r: str(r["担当者"]).strip() if str(r["担当者"]).strip() not in ("", "0", "0.0") else cached_cust_to_staff_map.get(str(r["得意先名"]), ""), axis=1)
        _c_diff_t["当年売上"] = _c_diff_t["当年売上"].astype(int)
        _c_diff_t["前年売上"] = _c_diff_t["前年売上"].astype(int)
        _c_diff_t["増減額"] = _c_diff_t["当年売上"] - _c_diff_t["前年売上"]
        _c_diff_t["前年比"] = _c_diff_t.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        m_up_cust_df = _c_diff_t[_c_diff_t["増減額"] > 0].sort_values("増減額", ascending=False).head(10).reset_index(drop=True)
        m_down_cust_df = _c_diff_t[_c_diff_t["増減額"] < 0].sort_values("増減額", ascending=True).head(10).reset_index(drop=True)
    else:
        m_up_cust_df, m_down_cust_df = pd.DataFrame(), pd.DataFrame()

    m_first_seen, *_ = _build_sales_lookup_cache(df_len, max_date_str, jan_len)
    one_yr_ts = pd.Timestamp(one_year_ago_iso)
    _true_new_skus_m = {sk for sk, fdt in m_first_seen.items() if pd.notna(fdt) and fdt >= one_yr_ts}
    _np_sub_m = m_cur_df[m_cur_df["商品コード"].isin(_true_new_skus_m)] if not m_cur_df.empty else pd.DataFrame()
    if not _np_sub_m.empty:
        m_new_prod_df = _np_sub_m.groupby(["商品コード", "商品名"]).agg(
            販売金額=("金額", "sum"), 数量=("数量", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique")
        ).reset_index().sort_values("販売金額", ascending=False).head(10).reset_index(drop=True)
        m_new_prod_df["初回売上日"] = m_new_prod_df["商品コード"].map(lambda c: m_first_seen.get(c).strftime("%Y/%m/%d") if pd.notna(m_first_seen.get(c)) else "-")
        m_new_prod_df["粗利率"] = m_new_prod_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        m_new_prod_df.insert(0, "順位", range(1, len(m_new_prod_df) + 1))
        m_new_prod_df = m_new_prod_df[["順位", "商品コード", "商品名", "初回売上日", "導入社数", "数量", "販売金額", "粗利額", "粗利率"]]
    else:
        m_new_prod_df = pd.DataFrame()

    return m_up_cust_df, m_down_cust_df, m_new_prod_df


@st.cache_data(show_spinner=False, max_entries=2, ttl=900)
def _build_meeting_inventory_alert_cached(inv_sig, name_len, df_len, max_date_str, jan_len):
    """在庫不足・要発注アラート集計表をキャッシュ（毎回3,000SKUループしない）"""
    _, m_code_to_name_c, *_ = _build_sales_lookup_cache(df_len, max_date_str, jan_len)
    return _build_meeting_inventory_alert_summary(
        logi_inv_map, yayoi_kakuho_map, hacchu_master_map, m_code_to_name_c
    )


@st.cache_data(show_spinner=False, max_entries=16, ttl=900)
def _build_mtg_top_cust_cached(df_len, data_sig, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=20):
    """Tab② 上位客先別売上実績をキャッシュ"""
    m_df_clean = _get_meeting_clean_df_cached(df_len, data_sig)
    m_single_cur = m_df_clean[m_df_clean["年月"] == m_tgt_ym]
    if cur_m_staff != "（すべて）":
        m_single_cur = m_single_cur[m_single_cur["担当者"] == cur_m_staff]
    m_single_ly_all = m_df_clean[m_df_clean["年月"] == mt_ly_ym]
    m_ytd_cur_all = m_df_clean[(m_df_clean["年月"] >= mt_term_s) & (m_df_clean["年月"] <= m_tgt_ym)]
    m_ytd_ly_all = m_df_clean[(m_df_clean["年月"] >= mt_ly_term_s) & (m_df_clean["年月"] <= mt_ly_term_e)]

    c_s = m_single_cur.groupby("得意先名")["金額"].sum() if not m_single_cur.empty else pd.Series()
    l_s = m_single_ly_all.groupby("得意先名")["金額"].sum() if not m_single_ly_all.empty else pd.Series()
    yc_s = m_ytd_cur_all.groupby("得意先名")["金額"].sum() if not m_ytd_cur_all.empty else pd.Series()
    yl_s = m_ytd_ly_all.groupby("得意先名")["金額"].sum() if not m_ytd_ly_all.empty else pd.Series()
    t_list = c_s.nlargest(top_n).index.tolist() if not c_s.empty else []
    rows_tc = []
    t1 = t2 = t3 = t4 = 0
    for rk_i, cn in enumerate(t_list, 1):
        v1, v2, v3, v4 = int(c_s.get(cn, 0)), int(l_s.get(cn, 0)), int(yc_s.get(cn, 0)), int(yl_s.get(cn, 0))
        t1 += v1; t2 += v2; t3 += v3; t4 += v4
        rows_tc.append({
            "順位": str(rk_i), "客先名": cn, "売上実績": v1, "前年実績": v2,
            "前年比": f"{(v1/v2*100):.0f}%" if v2 != 0 else "-", "増減": v1 - v2,
            "今期累計実績": v3, "前期累計実績": v4,
            "累計前年比": f"{(v3/v4*100):.0f}%" if v4 != 0 else "-",
        })
    if not rows_tc:
        return pd.DataFrame()
    tot_tc = pd.DataFrame([{
        "順位": "", "客先名": "合計", "売上実績": t1, "前年実績": t2,
        "前年比": f"{(t1/t2*100):.0f}%" if t2 != 0 else "-", "増減": t1 - t2,
        "今期累計実績": t3, "前期累計実績": t4,
        "累計前年比": f"{(t3/t4*100):.0f}%" if t4 != 0 else "-",
    }])
    return pd.concat([pd.DataFrame(rows_tc), tot_tc], ignore_index=True)


if view_type == '🏛️ 営業会議ダッシュボード（統合版）':
    if "mtg_sel_staff" not in st.session_state:
        st.session_state["mtg_sel_staff"] = "（すべて）"
    if "mtg_sub_tab" not in st.session_state:
        st.session_state["mtg_sub_tab"] = "staff"
    if "mtg_clean_proj_mode" not in st.session_state:
        st.session_state["mtg_clean_proj_mode"] = False
    if "mtg_freeze_sync" not in st.session_state:
        st.session_state["mtg_freeze_sync"] = True
    if "m_hub_ed_ver" not in st.session_state:
        st.session_state["m_hub_ed_ver"] = 0

    # --- 最上部：タイトル ＋ 会議中ロック ＋ 投影スッキリ表示 ＋ PowerPoint一括出力 ---
    hdr_c1, hdr_c2, hdr_c3, hdr_c4 = st.columns([2.35, 1.15, 1.15, 1.35])
    with hdr_c1:
        st.markdown(
            "<div class='mtg-proj-hdr'>"
            "<span style='font-size:17px; font-weight:800;'>🏛️ 営業会議ダッシュボード（統合版）</span>"
            "<span style='font-size:11.5px; color:#bfdbfe;'>全4帳票＋変動トピック＋PowerPoint出力</span>"
            "</div>",
            unsafe_allow_html=True,
        )
    with hdr_c2:
        if LOCAL_MEETING_MODE:
            if st.button("🔄 ローカル最新再読込", use_container_width=True, key="mtg_local_reload_btn", help="PC内（Gドライブ）の最新CSV・在庫ファイルを手動で再読込します"):
                clear_all_app_caches()
                st.rerun()
        else:
            st.toggle(
                "🔒 会議中ロック",
                value=bool(st.session_state.get("mtg_freeze_sync", True)),
                key="mtg_freeze_sync",
                help="ONの間はGoogleドライブ自動同期を一時停止し、長時間の会議でも途中で重くなったりキャッシュが消えるのを防ぎます。",
            )
    with hdr_c3:
        _prev_proj = bool(st.session_state.get("mtg_clean_proj_mode", False))
        _new_proj = st.toggle("🖥️ 投影スッキリ", value=_prev_proj, key="mtg_clean_proj_toggle_ui")
        if _new_proj != _prev_proj:
            st.session_state["mtg_clean_proj_mode"] = _new_proj
            st.rerun()
    with hdr_c4:
        pptx_btn_slot = st.empty()

    # --- 共通期間コントロールバー ---
    p_c1, p_c2, p_c3 = st.columns([2.1, 1.85, 1.05])
    with p_c1:
        mtg_period_mode = st.radio(
            "📅 対象期間（全ボタン共通）",
            ["当月", "前月", "当期累計", "前期累計", "月度指定"],
            horizontal=True,
            key="mtg_period_mode_radio",
        )
    prev_ym_val = valid_ym[max(0, idx - 1)] if valid_ym else latest_ym
    with p_c2:
        if mtg_period_mode == "月度指定":
            _mtg_m_cur = st.session_state.get("mtg_manual_ym_sel", desc_valid_ym[0])
            if _mtg_m_cur not in desc_valid_ym:
                _mtg_m_cur = desc_valid_ym[0]
            sel_manual_ym = render_month_calendar_picker(
                "📅 基準月度を選択", desc_valid_ym, _mtg_m_cur, mode="single", key="mtg_manual_ym_sel"
            )
            st.session_state["mtg_manual_ym_sel"] = sel_manual_ym
        else:
            sel_manual_ym = latest_ym if mtg_period_mode in ("当月", "当期累計") else (prev_ym_val if mtg_period_mode == "前月" else f"{fiscal_year}年06月")
            if sel_manual_ym not in desc_valid_ym and desc_valid_ym:
                sel_manual_ym = desc_valid_ym[0]
            st.caption(f"📌 比較シート基準月：**{sel_manual_ym}**")
    with p_c3:
        mtg_inc_kakuho = st.checkbox("🔒 弥生在庫確保残も着地見込に含める", value=False, key="mtg_inc_kakuho_chk")

    if mtg_period_mode == "当月":
        m_s_ym, m_e_ym = latest_ym, latest_ym
        m_period_text = f"{latest_ym}（単月）"
    elif mtg_period_mode == "前月":
        m_s_ym, m_e_ym = prev_ym_val, prev_ym_val
        m_period_text = f"{prev_ym_val}（単月）"
    elif mtg_period_mode == "当期累計":
        m_s_ym, m_e_ym = f"{fiscal_year}年07月", latest_ym
        m_period_text = f"{m_s_ym} 〜 {m_e_ym}（当期累計）"
    elif mtg_period_mode == "前期累計":
        m_s_ym, m_e_ym = f"{fiscal_year - 1}年07月", f"{fiscal_year}年06月"
        m_period_text = f"{m_s_ym} 〜 {m_e_ym}（前期累計）"
    else:
        m_s_ym, m_e_ym = sel_manual_ym, sel_manual_ym
        m_period_text = f"{sel_manual_ym}（単月）"

    m_s_y, m_s_m = int(m_s_ym[:4]), int(m_s_ym[5:7])
    m_e_y, m_e_m = int(m_e_ym[:4]), int(m_e_ym[5:7])
    m_ly_s_ym = f"{m_s_y - 1}年{m_s_m:02d}月"
    m_ly_e_ym = f"{m_e_y - 1}年{m_e_m:02d}月"
    m_ly_period_text = f"{m_ly_s_ym}" if m_ly_s_ym == m_ly_e_ym else f"{m_ly_s_ym} 〜 {m_ly_e_ym}"
    m_active_months = [int(ym[5:7]) for ym in valid_ym if m_s_ym <= ym <= m_e_ym]
    if not m_active_months:
        m_active_months = [m_e_m]

    m_bl_start_str = f"{m_s_y:04d}-{m_s_m:02d}-01"
    m_bl_end_str = (pd.Timestamp(year=m_e_y, month=m_e_m, day=1) + pd.offsets.MonthEnd(1)).strftime("%Y-%m-%d")

    # --- A. 担当者ワンクリック切替バー ---
    _base_staff_order = ["小泉", "水原", "西山", "松平", "鈴木", "穴山", "川村", "田中", "原"]
    _extra_st = [s for s in cached_staff_list if s not in _base_staff_order and s not in ("", "安部", "萩原", "河端")]
    _staff_bar_items = [("（すべて）", "🏢 全社")] + [(s, s) for s in (_base_staff_order + _extra_st)]

    st_cols = st.columns(len(_staff_bar_items))
    cur_m_staff = st.session_state.get("mtg_sel_staff", "（すべて）")
    for s_i, (s_val, s_lbl) in enumerate(_staff_bar_items):
        with st_cols[s_i]:
            if st.button(
                s_lbl,
                key=f"mtg_staff_pill_{s_i}_{s_val}",
                type="primary" if cur_m_staff == s_val else "secondary",
                use_container_width=True,
            ):
                if cur_m_staff != s_val:
                    st.session_state["mtg_sel_staff"] = s_val
                    st.rerun()

    cur_m_staff = st.session_state.get("mtg_sel_staff", "（すべて）")
    cur_staff_disp = "全社" if cur_m_staff == "（すべて）" else f"{cur_m_staff} 担当"

    # ★高速キャッシュ：KPI＆担当者別ベース集計を即座に取得（27万行フルスキャンなし）
    m_st_base, kpi_sales, kpi_prof, kpi_cust_cnt, kpi_ly, _ytd_sales = _compute_meeting_core_cached(
        len(df), _data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, fiscal_year, latest_ym
    )

    # B2B未出荷残（対象期間内のみ厳密抽出）＋ 任意で弥生在庫確保残
    m_b2b_by_staff, m_b2b_ord_df, m_b2b_det_df, m_b2b_ex_df, m_is_past_closed, m_bl_note = _get_b2b_unship_for_period(
        m_bl_start_str, m_bl_end_str, len(df), cached_cust_to_staff_map
    )

    m_yayoi_kk_by_staff = {}
    m_yayoi_kk_rows = []
    if mtg_inc_kakuho and not m_is_past_closed:
        ensure_inventory_masters()
        ensure_member_price_master()
        if not yayoi_kakuho_df.empty:
            _sku_avg_p = df[df["数量"] > 0].groupby("商品コード")["単価"].last().to_dict() if not df.empty else {}
            for _, kr in yayoi_kakuho_df.iterrows():
                _due = _norm_ymd10_global(kr.get("納入期日", ""))
                _rec = _norm_ymd10_global(kr.get("受注日", ""))
                _kk_b = _due or _rec
                if _kk_b and not (m_bl_start_str <= _kk_b <= m_bl_end_str):
                    continue
                _stk = normalize_target_staff_name(str(kr.get("担当者", "")).strip())
                _skk = str(kr.get("商品コード", "")).strip()
                _qk = int(clean_num(kr.get("確保残数", 0)))
                _up = int(_sku_avg_p.get(_skk, member_default_min_map.get(_skk, 0)))
                if _stk and _qk > 0 and _up > 0:
                    _eamt = _qk * _up
                    m_yayoi_kk_by_staff[_stk] = m_yayoi_kk_by_staff.get(_stk, 0) + _eamt
                    m_yayoi_kk_rows.append({
                        "担当者": _stk,
                        "受注日": str(kr.get("受注日", "") or ""),
                        "受注番号": str(kr.get("受注番号", "") or ""),
                        "得意先名": str(kr.get("得意先名", "") or ""),
                        "倉庫": str(kr.get("倉庫", "") or ""),
                        "商品コード": _skk,
                        "商品名": str(kr.get("商品名", "") or ""),
                        "確保残数": _qk,
                        "単価": _up,
                        "見込金額": _eamt,
                        "納入期日": str(kr.get("納入期日", "") or ""),
                        "備考": str(kr.get("備考", "") or ""),
                    })
    m_yayoi_kk_df = pd.DataFrame(m_yayoi_kk_rows)

    def _m_calc_period_tgt(st_nm):
        t_i = staff_target_master.get(normalize_target_staff_name(st_nm), {})
        if not t_i:
            return 0
        m_map = t_i.get("monthly", {})
        return int(sum(m_map.get(mm, 0) for mm in m_active_months))

    def _m_calc_ann_tgt(st_nm):
        return int(staff_target_master.get(normalize_target_staff_name(st_nm), {}).get("annual", 0))

    def _m_staff_bl(st_nm):
        ns = normalize_target_staff_name(st_nm)
        v = int(m_b2b_by_staff.get(ns, 0))
        if mtg_inc_kakuho:
            v += int(m_yayoi_kk_by_staff.get(ns, 0))
        return v

    # --- ① 担当者別 集計表（軽量10行のみの演算） ---
    if not m_st_base.empty:
        m_st_agg = m_st_base.copy()
        m_st_agg["未出荷注文残"] = m_st_agg["担当者"].map(_m_staff_bl)
        m_st_agg["着地見込額(残含)"] = m_st_agg["販売金額"] + m_st_agg["未出荷注文残"]
        m_st_agg["期間目標額"] = m_st_agg["担当者"].map(_m_calc_period_tgt)
        m_st_agg["目標差額"] = m_st_agg["販売金額"] - m_st_agg["期間目標額"]
        m_st_agg["目標達成率"] = m_st_agg.apply(lambda r: f"{(r['販売金額']/r['期間目標額']*100):.1f}%" if r["期間目標額"] > 0 else "-", axis=1)
        m_st_agg["見込達成率(残含)"] = m_st_agg.apply(lambda r: f"✅ {(r['着地見込額(残含)']/r['期間目標額']*100):.1f}%" if r["期間目標額"] > 0 and r["着地見込額(残含)"] >= r["期間目標額"] else (f"{(r['着地見込額(残含)']/r['期間目標額']*100):.1f}%" if r["期間目標額"] > 0 else "-"), axis=1)
        m_st_agg["見込目標差額"] = m_st_agg["着地見込額(残含)"] - m_st_agg["期間目標額"]
        m_st_agg["通期目標額"] = m_st_agg["担当者"].map(_m_calc_ann_tgt)
        m_st_agg["通期進捗率"] = m_st_agg.apply(lambda r: f"{(r['販売金額']/r['通期目標額']*100):.1f}%" if r["通期目標額"] > 0 else "-", axis=1)
        m_st_agg["増減額"] = m_st_agg["販売金額"] - m_st_agg["前年売上額"]
        m_st_agg["前年比"] = m_st_agg.apply(lambda r: f"{(r['販売金額']/r['前年売上額']*100):.1f}%" if r["前年売上額"] > 0 else "-", axis=1)
        m_st_agg["粗利率"] = m_st_agg.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        _m_tot_s_ref = int(m_st_agg["販売金額"].sum())
        m_st_agg["構成比"] = (m_st_agg["販売金額"] / _m_tot_s_ref * 100).round(1).map(lambda x: f"{x:.1f}%") if _m_tot_s_ref > 0 else "0.0%"
        m_st_agg = m_st_agg.sort_values("販売金額", ascending=False).reset_index(drop=True)
        m_st_agg.insert(0, "順位", range(1, len(m_st_agg) + 1))
    else:
        m_st_agg = pd.DataFrame()

    # --- B. 上部サマリーKPI帯（常時固定表示） ---
    if cur_m_staff == "（すべて）":
        kpi_tgt = int(sum(_m_calc_period_tgt(s) for s in staff_target_master.keys()))
        kpi_ann_tgt = int(sum(_m_calc_ann_tgt(s) for s in staff_target_master.keys()))
        kpi_bl = int(m_st_agg["未出荷注文残"].sum()) if not m_st_agg.empty else int(sum(m_b2b_by_staff.values()))
    else:
        kpi_tgt = _m_calc_period_tgt(cur_m_staff)
        kpi_ann_tgt = _m_calc_ann_tgt(cur_m_staff)
        kpi_bl = _m_staff_bl(cur_m_staff)

    kpi_fc = kpi_sales + kpi_bl
    kpi_ach_s = f"{(kpi_sales / kpi_tgt * 100):.1f}%" if kpi_tgt > 0 else "-"
    kpi_fc_ach_s = f"{(kpi_fc / kpi_tgt * 100):.1f}%" if kpi_tgt > 0 else "-"
    kpi_ytd_ach_s = f"{(_ytd_sales / kpi_ann_tgt * 100):.1f}%" if kpi_ann_tgt > 0 else "-"
    kpi_yoy_s = f"{(kpi_sales / kpi_ly * 100):.1f}%" if kpi_ly > 0 else "-"
    kpi_yoy_diff = kpi_sales - kpi_ly
    kpi_margin_s = f"{(kpi_prof / kpi_sales * 100):.1f}%" if kpi_sales > 0 else "-"

    _c_ach = "#15803d" if (kpi_tgt > 0 and kpi_sales >= kpi_tgt) else "#2563eb"
    _c_yoy = "#15803d" if kpi_yoy_diff >= 0 else "#dc2626"
    st.markdown(f"""
    <div class="mtg-kpi-grid">
        <div class="mtg-kpi-card" style="border-top-color:#1e3a8a;">
            <div class="mtg-kpi-lbl">💰 確定売上（{cur_staff_disp}）</div>
            <div class="mtg-kpi-val" style="color:#1e3a8a;">¥{kpi_sales:,}</div>
            <div class="mtg-kpi-sub">目標 ¥{kpi_tgt:,}（差 {kpi_sales - kpi_tgt:+,}）</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:{_c_ach};">
            <div class="mtg-kpi-lbl">🎯 期間目標達成率</div>
            <div class="mtg-kpi-val" style="color:{_c_ach};">{kpi_ach_s}</div>
            <div class="mtg-kpi-sub">今期通期進捗：{kpi_ytd_ach_s}（¥{_ytd_sales:,}）</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#ea580c;">
            <div class="mtg-kpi-lbl">🚀 着地見込（未出荷残含）</div>
            <div class="mtg-kpi-val" style="color:#c2410c;">¥{kpi_fc:,}</div>
            <div class="mtg-kpi-sub">未出荷残 +¥{kpi_bl:,} ／ 見込達成率 <b>{kpi_fc_ach_s}</b></div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:{_c_yoy};">
            <div class="mtg-kpi-lbl">📈 前年同期比</div>
            <div class="mtg-kpi-val" style="color:{_c_yoy};">{kpi_yoy_s}</div>
            <div class="mtg-kpi-sub">前年差 <b>{kpi_yoy_diff:+,}円</b>（前年 ¥{kpi_ly:,}）</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#16a34a;">
            <div class="mtg-kpi-lbl">📊 粗利額 ＆ 粗利率</div>
            <div class="mtg-kpi-val" style="color:#15803d;">¥{kpi_prof:,}</div>
            <div class="mtg-kpi-sub">粗利率 <b>{kpi_margin_s}</b> ｜ 取引社数 <b>{kpi_cust_cnt:,}社</b></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # --- 5つのデータ切替ボタン（会議進行順） ---
    _mtg_tabs_def = [
        ("staff", "👤 ① 担当者別 売上＆目標"),
        ("topcust", "📑 ② 上位客先別 売上実績"),
        ("compare", "📊 ③ 上位社 売上比較シート"),
        ("custrank", "🏢 ④ 得意先別ランキング"),
        ("topics", "🚨 ⑤ 変動・注目トピック"),
    ]
    nav_cols = st.columns(5)
    active_mtg_tab = st.session_state.get("mtg_sub_tab", "staff")
    for ti, (t_id, t_lbl) in enumerate(_mtg_tabs_def):
        with nav_cols[ti]:
            if st.button(
                t_lbl,
                key=f"mtg_sub_tab_btn_{t_id}",
                type="primary" if active_mtg_tab == t_id else "secondary",
                use_container_width=True,
            ):
                if active_mtg_tab != t_id:
                    st.session_state["mtg_sub_tab"] = t_id
                    st.rerun()
    active_mtg_tab = st.session_state.get("mtg_sub_tab", "staff")

    # 基準月パラメータ（軽量文字列計算のみ）
    m_tgt_ym = sel_manual_ym
    mt_y, mt_m = int(m_tgt_ym[:4]), int(m_tgt_ym[5:7])
    mt_ly_ym = f"{mt_y - 1}年{mt_m:02d}月"
    mt_next_y = mt_y + 1 if mt_m == 12 else mt_y
    mt_next_m = 1 if mt_m == 12 else mt_m + 1
    mt_next_ym = f"{mt_next_y}年{mt_next_m:02d}月"
    mt_fy = mt_y if mt_m >= 7 else mt_y - 1
    mt_term_s = f"{mt_fy}年07月"
    mt_ly_term_s = f"{mt_fy - 1}年07月"
    mt_ly_term_e = f"{mt_y - 1}年{mt_m:02d}月"
    mt_prev_fy_next_ym = f"{mt_next_y - 1}年{mt_next_m:02d}月"

    def _build_mtg_cards(n_cards=4):
        ensure_customer_master()
        m_df_clean_l = _get_meeting_clean_df_cached(len(df), _data_sig)
        m_s_cur = m_df_clean_l[m_df_clean_l["年月"] == m_tgt_ym]
        if cur_m_staff != "（すべて）":
            m_s_cur = m_s_cur[m_s_cur["担当者"] == cur_m_staff]
        m_s_ly = m_df_clean_l[m_df_clean_l["年月"] == mt_ly_ym]
        m_s_nx = m_df_clean_l[m_df_clean_l["年月"] == mt_next_ym]
        m_s_pfx = m_df_clean_l[m_df_clean_l["年月"] == mt_prev_fy_next_ym]

        cid_map = {}
        if not customer_master_df.empty:
            cn_c = "加盟店名" if "加盟店名" in customer_master_df.columns else customer_master_df.columns[0]
            ci_c = "加盟店ID" if "加盟店ID" in customer_master_df.columns else ("顧客ID" if "顧客ID" in customer_master_df.columns else None)
            if ci_c:
                for _, r_c in customer_master_df.iterrows():
                    cn_v = clean_cust_name(str(r_c[cn_c]))
                    ci_v = str(r_c[ci_c]).replace(".0", "").strip()
                    if cn_v and ci_v != "nan":
                        cid_map[cn_v] = ci_v
        c_s_cur = m_s_cur.groupby("得意先名")["金額"].sum() if not m_s_cur.empty else pd.Series()
        top_c_l = c_s_cur.nlargest(n_cards).index.tolist() if not c_s_cur.empty else []
        saved_all_m = load_saved_meeting_sheet_data()
        saved_m_d = saved_all_m.get(m_tgt_ym, {})
        return [
            build_meeting_comparison_card_data(
                cust, cid_map.get(cust, ""), m_s_cur, m_s_ly, m_s_nx, m_s_pfx,
                mt_y, mt_m, mt_next_y, mt_next_m, mt_fy, saved_m_d
            )
            for cust in top_c_l
        ]

    _cur_pptx_sig = f"{m_period_text}|{m_tgt_ym}|{cur_m_staff}|{mtg_inc_kakuho}"
    if st.session_state.get("_mtg_pptx_sig") != _cur_pptx_sig:
        st.session_state.pop("_mtg_pptx_bytes", None)
        st.session_state.pop("_mtg_nb_md_text", None)
        st.session_state["_mtg_pptx_sig"] = _cur_pptx_sig

    def _collect_mtg_export_bundle(n_cards_exp=4, top_n_cust=15):
        ensure_jan_master()
        ensure_inventory_masters()
        _p_up, _p_dn, _p_np = _compute_meeting_topics_cached(
            len(df), _data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym,
            cur_m_staff, one_year_ago_date.strftime("%Y-%m-%d"), str(max_date), len(jan_title_dict or {})
        )
        _inv_sig_p = f"{ao_info[1]}|{ng_info[1]}|{kk_info[1]}|{hc_info[1]}"
        _p_inv_df, _p_sh_cnt, _p_re_cnt = _build_meeting_inventory_alert_cached(
            _inv_sig_p, len(jan_title_dict or {}), len(df), str(max_date), len(jan_title_dict or {})
        )
        _p_tc_df = _build_mtg_top_cust_cached(
            len(df), _data_sig, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=top_n_cust
        )
        _ppt_kpi = {
            "sales": kpi_sales, "target": kpi_tgt, "ach_str": kpi_ach_s,
            "backlog": kpi_bl, "forecast": kpi_fc, "fc_ach_str": kpi_fc_ach_s,
            "ytd_ach_str": kpi_ytd_ach_s, "yoy_str": kpi_yoy_s, "yoy_diff": kpi_yoy_diff,
            "profit": kpi_prof, "margin_str": kpi_margin_s, "cust_cnt": kpi_cust_cnt,
            "backlog_note": m_bl_note,
        }
        return _ppt_kpi, _p_tc_df, _p_up, _p_dn, _p_np, _p_inv_df, _p_sh_cnt, _p_re_cnt, _build_mtg_cards(n_cards=n_cards_exp)

    # --- D. 右上の PowerPoint (.pptx) ＆ Gemini Notebook用 (.md) 出力ボタン ---
    with pptx_btn_slot:
        _pptx_ready = False
        try:
            import pptx as _pptx_chk  # noqa: F401
            _pptx_ready = True
        except ImportError:
            _pptx_ready = False

        _exp_b1, _exp_b2 = st.columns(2)
        with _exp_b1:
            if _pptx_ready:
                if st.button("📊 PPTX", type="primary", use_container_width=True, key="mtg_build_pptx_btn", help="営業会議用PowerPoint資料 (.pptx) を生成"):
                    with st.spinner("営業会議PowerPoint資料を作成しています..."):
                        _ppt_kpi, _p_tc_df, _p_up, _p_dn, _p_np, _p_inv_df, _p_sh_cnt, _p_re_cnt, _p_cards = _collect_mtg_export_bundle(n_cards_exp=4, top_n_cust=15)
                        _ppt_bytes = generate_sales_meeting_pptx(
                            period_label=m_period_text,
                            tgt_ym_label=m_tgt_ym,
                            staff_label=cur_staff_disp,
                            kpi_dict=_ppt_kpi,
                            staff_df=m_st_agg,
                            top_cust_df=_p_tc_df,
                            up_cust_df=_p_up,
                            down_cust_df=_p_dn,
                            new_prod_df=_p_np,
                            inv_alert_df=_p_inv_df,
                            shortage_cnt=_p_sh_cnt,
                            reorder_cnt=_p_re_cnt,
                            cards_data=_p_cards,
                        )
                        st.session_state["_mtg_pptx_bytes"] = _ppt_bytes
                        st.session_state["_mtg_pptx_fname"] = f"営業会議資料_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}_{_now_jst_safe().strftime('%Y%m%d')}.pptx"
            else:
                st.warning("⚠️ `python-pptx` 未導入")
        with _exp_b2:
            if st.button("📘 AI用.md", use_container_width=True, key="mtg_build_nb_md_btn", help="Gemini Notebookアーカイブ用の確定数値＋営業活動・予定メモ(.md)を生成"):
                with st.spinner("Gemini Notebook用アーカイブ(.md)を作成しています..."):
                    _ppt_kpi, _p_tc_df, _p_up, _p_dn, _p_np, _p_inv_df, _p_sh_cnt, _p_re_cnt, _p_cards = _collect_mtg_export_bundle(n_cards_exp=12, top_n_cust=30)
                    _md_txt = build_meeting_notebook_markdown(
                        period_label=m_period_text,
                        tgt_ym_label=m_tgt_ym,
                        staff_label=cur_staff_disp,
                        kpi_dict=_ppt_kpi,
                        staff_df=m_st_agg,
                        top_cust_df=_p_tc_df,
                        up_cust_df=_p_up,
                        down_cust_df=_p_dn,
                        new_prod_df=_p_np,
                        inv_alert_df=_p_inv_df,
                        shortage_cnt=_p_sh_cnt,
                        reorder_cnt=_p_re_cnt,
                        cards_data=_p_cards,
                        max_yayoi_str=_max_dt_str,
                    )
                    st.session_state["_mtg_nb_md_text"] = _md_txt
                    st.session_state["_mtg_nb_md_fname"] = f"{m_tgt_ym}_営業会議アーカイブ_{cur_staff_disp.replace(' ', '')}_{_now_jst_safe().strftime('%Y%m%d')}.md"

    if st.session_state.get("_mtg_pptx_bytes"):
        dl_p1, dl_p2 = st.columns([3.5, 1.5])
        with dl_p1:
            st.success(f"✅ PowerPoint資料の準備ができました（`{st.session_state.get('_mtg_pptx_fname', '')}`）")
        with dl_p2:
            st.download_button(
                "📥 PowerPointをダウンロード (.pptx)",
                data=st.session_state["_mtg_pptx_bytes"],
                file_name=st.session_state.get("_mtg_pptx_fname", "営業会議資料.pptx"),
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
                key="mtg_dl_pptx_ready_btn",
            )

    if st.session_state.get("_mtg_nb_md_text"):
        dl_m1, dl_m2 = st.columns([3.5, 1.5])
        with dl_m1:
            st.success(f"📘 Gemini Notebook用アーカイブの準備ができました（`{st.session_state.get('_mtg_nb_md_fname', '')}`）")
        with dl_m2:
            st.download_button(
                "💾 Notebook用(.md)をダウンロード",
                data=st.session_state["_mtg_nb_md_text"].encode("utf-8"),
                file_name=st.session_state.get("_mtg_nb_md_fname", "営業会議アーカイブ.md"),
                mime="text/markdown",
                type="primary",
                use_container_width=True,
                key="mtg_dl_nb_md_ready_btn",
            )
        with st.expander("📋 営業会議アーカイブ(.md) プレビュー（コピー可）", expanded=False):
            st.code(st.session_state["_mtg_nb_md_text"][:18000], language="markdown")

    st.markdown("<hr style='margin:6px 0 10px 0; border:0; border-top:1px solid #cbd5e1;'>", unsafe_allow_html=True)

    # ==================== TAB ①: 担当者別 売上＆目標 ====================
    if active_mtg_tab == "staff":
        st.caption(f"🗓️ {m_bl_note}")
        if not m_st_agg.empty:
            cols_st_m = [
                "順位", "担当者", "販売金額", "未出荷注文残", "着地見込額(残含)",
                "期間目標額", "目標達成率", "見込達成率(残含)", "目標差額", "見込目標差額",
                "通期目標額", "通期進捗率", "前年売上額", "前年比", "増減額",
                "粗利額", "粗利率", "数量", "担当得意先数", "取扱品目数", "構成比",
            ]
            show_st_m = m_st_agg[[c for c in cols_st_m if c in m_st_agg.columns]].copy()
            st.caption("💡 表内の **「🔍 未出荷注文残」** をクリックすると、その担当者の対象期間内・未出荷注文一覧POPが開きます。")
            clk_st = render_clickable_staff_backlog_table(show_st_m, comp_key="mtg_hub_staff_bl_tbl", max_h=450)
            if clk_st and isinstance(clk_st, dict) and clk_st.get("staff"):
                if clk_st.get("ts", 0) != st.session_state.get("_mtg_last_st_bl_ts", 0):
                    st.session_state["_mtg_last_st_bl_ts"] = clk_st.get("ts", 0)
                    show_staff_backlog_dialog(
                        clk_st["staff"], m_b2b_ord_df, m_b2b_det_df,
                        kakuho_items_df=m_yayoi_kk_df, inc_kakuho=mtg_inc_kakuho, period_note=m_bl_note,
                    )

            _sub_bl_o = m_b2b_ord_df if cur_m_staff == "（すべて）" else (m_b2b_ord_df[m_b2b_ord_df["担当者"] == normalize_target_staff_name(cur_m_staff)] if not m_b2b_ord_df.empty else pd.DataFrame())
            if not _sub_bl_o.empty:
                with st.expander(f"⏳ 対象期間の未出荷注文内訳（{cur_staff_disp}：{len(_sub_bl_o)}件 / ¥{int(_sub_bl_o['未出荷金額'].sum()):,}）", expanded=(cur_m_staff != "（すべて）")):
                    _o_s = _sub_bl_o.sort_values(["未出荷金額", "受注日時"], ascending=[False, False]).reset_index(drop=True)
                    _o_s.insert(0, "番号", range(1, len(_o_s) + 1))
                    render_universal_table(_o_s[[c for c in ["番号", "担当者", "受注ID", "EC注文番号", "受注日時", "出荷予定日", "ステータス", "得意先名", "数量計", "未出荷金額", "商品概要"] if c in _o_s.columns]], max_h=340)
        else:
            st.info(f"{m_period_text}（{cur_staff_disp}）の売上データはありません。")

    # ==================== TAB ②: 上位客先別 売上実績 ====================
    elif active_mtg_tab == "topcust":
        tc_c1, tc_c2, tc_c3 = st.columns([2.5, 1.0, 1.3])
        with tc_c1:
            st.markdown(f"#### 📑 {mt_m}月度 上位客先別売上実績（{m_tgt_ym} ／ {cur_staff_disp}）")
        with tc_c2:
            mtg_tc_n = st.selectbox("表示上位数", [10, 20, 30, 50, 100], index=1, key="mtg_hub_tc_n", label_visibility="collapsed")
        m_tc_df = _build_mtg_top_cust_cached(
            len(df), _data_sig, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=mtg_tc_n
        )
        with tc_c3:
            if not m_tc_df.empty:
                st.download_button(
                    "📥 Excel保存",
                    data=generate_meeting_top_cust_excel(m_tc_df, f"{mt_m}月度上位{mtg_tc_n}社"),
                    file_name=f"営業会議_上位客先別売上実績_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="mtg_hub_tc_dl",
                )
        render_universal_table(m_tc_df, max_h=560)

    # ==================== TAB ③: 上位社 売上比較シート ====================
    elif active_mtg_tab == "compare":
        cp_c1, cp_c2, cp_c3 = st.columns([2.5, 1.0, 1.3])
        with cp_c1:
            st.markdown(f"#### 📊 {mt_y}年{mt_m}月度 上位社 売上比較シート（{cur_staff_disp}）")
        with cp_c2:
            mtg_cmp_n = st.selectbox("比較社数", [4, 6, 8, 10, 20], index=0, key="mtg_hub_cmp_n", label_visibility="collapsed")
        m_cards = _build_mtg_cards(n_cards=mtg_cmp_n)
        with cp_c3:
            if m_cards:
                st.download_button(
                    "📥 比較シートExcel",
                    data=generate_meeting_comparison_excel(m_cards, m_tgt_ym),
                    file_name=f"営業会議_上位社比較シート_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="mtg_hub_cmp_dl",
                )

        if m_cards:
            mh_ver = st.session_state["m_hub_ed_ver"]
            with st.expander("📝 各社の「主な営業活動」「今後の予定」をここで編集・保存（PowerPoint＆Excelに即反映）", expanded=False):
                for c_item in m_cards:
                    cn = c_item["cust_name"]
                    st.markdown(f"**🏢 {cn}**")
                    ea1, ea2 = st.columns(2)
                    with ea1:
                        st.text_area("この1ヶ月の主な営業活動", value=c_item.get("activity_text", ""), key=f"mhub_act_{m_tgt_ym}_{cn}_{mh_ver}", height=68)
                    with ea2:
                        st.text_area("【今後の予定】", value=c_item.get("plan_text", ""), key=f"mhub_pln_{m_tgt_ym}_{cn}_{mh_ver}", height=68)
                if st.button("💾 営業活動・予定を保存する", type="primary", use_container_width=True, key="mhub_save_notes_btn"):
                    saved_all_now = load_saved_meeting_sheet_data(prefer_drive=True)
                    cur_month_saved = dict(saved_all_now.get(m_tgt_ym, {}) or {})
                    updates_d = {}
                    for c_item in m_cards:
                        cn = c_item["cust_name"]
                        prev_c = dict(cur_month_saved.get(cn, {}) or {})
                        prev_c["activity"] = st.session_state.get(f"mhub_act_{m_tgt_ym}_{cn}_{mh_ver}", "")
                        prev_c["plan"] = st.session_state.get(f"mhub_pln_{m_tgt_ym}_{cn}_{mh_ver}", "")
                        updates_d[cn] = prev_c
                    merge_and_save_meeting_sheet(m_tgt_ym, cust_updates=updates_d)
                    st.session_state["m_hub_ed_ver"] += 1
                    st.success("✅ 保存しました！カード表示・Excel・PowerPointに反映されます。")
                    time.sleep(0.3)
                    st.rerun()

            for idx_c in range(0, len(m_cards), 2):
                cols_card = st.columns(2)
                for sub_i in range(2):
                    if idx_c + sub_i < len(m_cards):
                        with cols_card[sub_i]:
                            st.markdown(render_meeting_card_html(m_cards[idx_c + sub_i]), unsafe_allow_html=True)
        else:
            st.info(f"{m_tgt_ym}（{cur_staff_disp}）の売上データがありません。")

    # ==================== TAB ④: 得意先別ランキング（右パネル商品内訳付） ====================
    elif active_mtg_tab == "custrank":
        m_df_clean_cr = _get_meeting_clean_df_cached(len(df), _data_sig)
        m_cur_df_cr = m_df_clean_cr[(m_df_clean_cr["年月"] >= m_s_ym) & (m_df_clean_cr["年月"] <= m_e_ym)]
        if cur_m_staff != "（すべて）":
            m_cur_df_cr = m_cur_df_cr[m_cur_df_cr["担当者"] == cur_m_staff]
        if not m_cur_df_cr.empty:
            cr_f1, cr_f2, cr_f3 = st.columns([2.2, 1.0, 1.2])
            with cr_f1:
                cr_kw = st.text_input("🔍 得意先名で絞り込み", placeholder="会社名の一部を入力...", key="mtg_cr_kw", label_visibility="collapsed")
            with cr_f2:
                cr_lim = st.selectbox("表示件数", [50, 100, 200, "全件"], index=0, key="mtg_cr_lim", label_visibility="collapsed")

            m_cr_scope = m_cur_df_cr
            if cr_kw.strip():
                _kwc = re.sub(r'[\s\u3000\xa0]+', '', cr_kw.strip())
                m_cr_scope = m_cr_scope[m_cr_scope["得意先名"].map(lambda x: _kwc in re.sub(r'[\s\u3000\xa0]+', '', str(x)))]

            m_cr_tot = int(m_cr_scope["金額"].sum()) if not m_cr_scope.empty else 0
            cr_agg = m_cr_scope.groupby(["得意先名", "担当者"]).agg(
                販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"),
                粗利額=("粗利額", "sum"), 取扱品目数=("商品コード", "nunique"),
            ).reset_index() if not m_cr_scope.empty else pd.DataFrame()

            if not cr_agg.empty:
                cr_agg["粗利率"] = cr_agg.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
                cr_agg["構成比"] = (cr_agg["販売金額"] / m_cr_tot * 100).round(2).map(lambda x: f"{x:.2f}%") if m_cr_tot > 0 else "0.00%"
                cr_agg = cr_agg.sort_values("販売金額", ascending=False).reset_index(drop=True)
                cr_agg.insert(0, "順位", range(1, len(cr_agg) + 1))
                if cr_lim != "全件":
                    cr_agg = cr_agg.head(int(cr_lim))
                cr_show = cr_agg[["順位", "得意先名", "担当者", "販売金額", "粗利額", "粗利率", "原価合計", "数量", "取扱品目数", "構成比"]].copy()

                with cr_f3:
                    st.download_button(
                        "📥 ランキングExcel",
                        data=generate_excel_bytes(cr_show, "得意先別ランキング"),
                        file_name=f"営業会議_得意先別ランキング_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="mtg_cr_dl",
                    )

                def_c_m = cr_show.iloc[0]["得意先名"]
                if "mtg_selected_side_cust" not in st.session_state or st.session_state["mtg_selected_side_cust"] not in cr_show["得意先名"].values:
                    st.session_state["mtg_selected_side_cust"] = def_c_m

                col_ml, col_mr = st.columns([1.15, 1.0], gap="medium")
                with col_ml:
                    st.caption("💡 **「🔍 得意先名」** をクリックすると右側に購入商品内訳を表示します。")
                    clk_c = render_clickable_customer_table(cr_show, selected_cust=st.session_state["mtg_selected_side_cust"], comp_key="mtg_hub_cust_rank_tbl")
                    if clk_c and isinstance(clk_c, dict) and clk_c.get("cust"):
                        if clk_c.get("ts", 0) != st.session_state.get("_mtg_last_cust_clk_ts", 0):
                            st.session_state["_mtg_last_cust_clk_ts"] = clk_c.get("ts", 0)
                            st.session_state["mtg_selected_side_cust"] = clk_c["cust"]
                            st.rerun()
                with col_mr:
                    t_cust_m = st.session_state["mtg_selected_side_cust"]
                    sp_df = build_customer_all_products_df(m_cr_scope[m_cr_scope["得意先名"] == t_cust_m])
                    st.markdown(f"<div class='side-panel-header'>🎯 {t_cust_m} の購入商品内訳（全件）</div>", unsafe_allow_html=True)
                    if not sp_df.empty:
                        clk_sp = render_clickable_product_table(sp_df, comp_key=f"mtg_hub_sp_tbl_{t_cust_m}", max_h=520)
                        if clk_sp and isinstance(clk_sp, dict) and clk_sp.get("sku"):
                            if clk_sp.get("ts", 0) != st.session_state.get("_mtg_last_sp_clk_ts", 0):
                                st.session_state["_mtg_last_sp_clk_ts"] = clk_sp.get("ts", 0)
                                _, _c2n_cr, *_ = _build_sales_lookup_cache(len(df), str(max_date), len(jan_title_dict or {}))
                                show_product_inventory_dialog(clk_sp["sku"], _c2n_cr.get(clk_sp["sku"], clk_sp["sku"]))
                    else:
                        st.info("該当データがありません。")
            else:
                st.info("検索条件に一致する得意先はありません。")
        else:
            st.info(f"{m_period_text}（{cur_staff_disp}）の売上データはありません。")

    # ==================== TAB ⑤: 変動・注目トピック（オンデマンドキャッシュ＋クリック内訳POP） ====================
    else:
        ensure_jan_master()
        ensure_inventory_masters()
        _, m_code_to_name, *_ = _build_sales_lookup_cache(len(df), str(max_date), len(jan_title_dict or {}))
        m_up_cust_df, m_down_cust_df, m_new_prod_df = _compute_meeting_topics_cached(
            len(df), _data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym,
            cur_m_staff, one_year_ago_date.strftime("%Y-%m-%d"), str(max_date), len(jan_title_dict or {})
        )
        _inv_sig_t = f"{ao_info[1]}|{ng_info[1]}|{kk_info[1]}|{hc_info[1]}"
        m_inv_alert_df, m_shortage_cnt, m_reorder_cnt = _build_meeting_inventory_alert_cached(
            _inv_sig_t, len(jan_title_dict or {}), len(df), str(max_date), len(jan_title_dict or {})
        )

        st.caption("💡 **「🔍 得意先名」** をクリックすると、その得意先の **商品別 前年比増減内訳（どの商品が減少／消滅／伸長したか）** がポップアップ表示されます。")
        _open_yoy_cust, _open_yoy_mode = None, "down"

        tp_r1_l, tp_r1_r = st.columns(2, gap="medium")
        with tp_r1_l:
            st.markdown("<div class='mtg-topic-hdr-bad'>📉 前年比 大幅ダウン得意先 TOP10（要注意）</div>", unsafe_allow_html=True)
            if not m_down_cust_df.empty:
                d_cols = ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"]
                d_tbl = m_down_cust_df[[c for c in d_cols if c in m_down_cust_df.columns]].copy()
                d_tbl.insert(0, "順位", range(1, len(d_tbl) + 1))
                clk_dn = render_clickable_customer_table(d_tbl, selected_cust="", comp_key="mtg_hub_topics_down_tbl", max_h=360)
                if clk_dn and isinstance(clk_dn, dict) and clk_dn.get("cust"):
                    if clk_dn.get("ts", 0) != st.session_state.get("_mtg_last_dn_clk_ts", 0):
                        st.session_state["_mtg_last_dn_clk_ts"] = clk_dn.get("ts", 0)
                        _open_yoy_cust, _open_yoy_mode = clk_dn["cust"], "down"
            else:
                st.success("前年より大幅ダウンしている得意先はありません。")

        with tp_r1_r:
            st.markdown("<div class='mtg-topic-hdr-good'>📈 前年比 大幅アップ得意先 TOP10（好調）</div>", unsafe_allow_html=True)
            if not m_up_cust_df.empty:
                u_cols = ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"]
                u_tbl = m_up_cust_df[[c for c in u_cols if c in m_up_cust_df.columns]].copy()
                u_tbl.insert(0, "順位", range(1, len(u_tbl) + 1))
                clk_up = render_clickable_customer_table(u_tbl, selected_cust="", comp_key="mtg_hub_topics_up_tbl", max_h=360)
                if clk_up and isinstance(clk_up, dict) and clk_up.get("cust"):
                    if clk_up.get("ts", 0) != st.session_state.get("_mtg_last_up_clk_ts", 0):
                        st.session_state["_mtg_last_up_clk_ts"] = clk_up.get("ts", 0)
                        _open_yoy_cust, _open_yoy_mode = clk_up["cust"], "up"
            else:
                st.info("該当データがありません。")

        if _open_yoy_cust:
            m_df_clean_pop = _get_meeting_clean_df_cached(len(df), _data_sig)
            _cur_pop_all = m_df_clean_pop[(m_df_clean_pop["年月"] >= m_s_ym) & (m_df_clean_pop["年月"] <= m_e_ym)]
            if cur_m_staff != "（すべて）":
                _cur_pop_all = _cur_pop_all[_cur_pop_all["担当者"] == cur_m_staff]
            _ly_pop_all = m_df_clean_pop[(m_df_clean_pop["年月"] >= m_ly_s_ym) & (m_df_clean_pop["年月"] <= m_ly_e_ym)]
            show_customer_yoy_product_diff_dialog(
                _open_yoy_cust,
                _cur_pop_all[_cur_pop_all["得意先名"] == _open_yoy_cust],
                _ly_pop_all[_ly_pop_all["得意先名"] == _open_yoy_cust],
                m_period_text,
                m_ly_period_text,
                mode=_open_yoy_mode,
            )

        st.write("")
        tp_r2_l, tp_r2_r = st.columns(2, gap="medium")
        with tp_r2_l:
            st.markdown("<div class='mtg-topic-hdr-info'>✨ 新商品（直近1年以内初登場）売上 TOP10</div>", unsafe_allow_html=True)
            if not m_new_prod_df.empty:
                clk_np = render_clickable_product_table(m_new_prod_df, comp_key="mtg_hub_topics_np_tbl", max_h=380)
                if clk_np and isinstance(clk_np, dict) and clk_np.get("sku"):
                    if clk_np.get("ts", 0) != st.session_state.get("_mtg_last_np_clk_ts", 0):
                        st.session_state["_mtg_last_np_clk_ts"] = clk_np.get("ts", 0)
                        show_product_inventory_dialog(clk_np["sku"], m_code_to_name.get(clk_np["sku"], clk_np["sku"]))
            else:
                st.info("該当期間の新商品売上データはありません。")

        with tp_r2_r:
            st.markdown(
                f"<div class='mtg-topic-hdr-warn'>🏭 在庫不足・要発注アラート（確保割れ <b>{m_shortage_cnt}</b>件 ／ 要発注 <b>{m_reorder_cnt}</b>件）</div>",
                unsafe_allow_html=True,
            )
            if not m_inv_alert_df.empty:
                ia_disp = m_inv_alert_df.head(15).copy()
                ia_disp.insert(0, "番号", range(1, len(ia_disp) + 1))
                clk_ia = render_clickable_product_table(
                    ia_disp[["番号", "判定", "商品コード", "商品名", "良品在庫", "弥生確保数", "有効フリー在庫", "発注検討差", "入荷予定日"]],
                    comp_key="mtg_hub_topics_inv_tbl",
                    max_h=380,
                )
                if clk_ia and isinstance(clk_ia, dict) and clk_ia.get("sku"):
                    if clk_ia.get("ts", 0) != st.session_state.get("_mtg_last_ia_clk_ts", 0):
                        st.session_state["_mtg_last_ia_clk_ts"] = clk_ia.get("ts", 0)
                        show_product_inventory_dialog(clk_ia["sku"], m_code_to_name.get(clk_ia["sku"], clk_ia["sku"]))
            else:
                st.success("現在、確保割れ・発注点割れの商品はありません。")

    st.stop()


# ========================================================
# ★ 🏢 得意先別ランキング
# ========================================================
if view_type == '🏢 得意先別ランキング':
    _cust_sort_col = st.radio("🔃 並び替え", ["販売金額", "数量", "粗利額"], horizontal=True, key="cust_rank_sort_radio")
    group_cols = [c for c in ["得意先名", "担当者"] if c in filtered.columns]
    agg = filtered.groupby(group_cols).agg(販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"), 粗利額=("粗利額", "sum"), 取扱品目数=("商品コード", "nunique")).reset_index() if not filtered.empty else pd.DataFrame()
    if not agg.empty:
        agg["粗利率"] = agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
        agg["構成比"] = (agg["販売金額"] / total_sales * 100).round(2).map(lambda x: f"{x:.2f}%") if total_sales > 0 else "0.00%"
        agg = agg.sort_values(by=[_cust_sort_col, "販売金額"], ascending=[False, False])
        agg.insert(0, "順位", range(1, len(agg) + 1))
        if limit_val != "全件": agg = agg.head(int(limit_val))
        full_cust_df = agg[["順位", "得意先名", "担当者", "販売金額", "粗利額", "粗利率", "原価合計", "数量", "取扱品目数", "構成比"]].copy()
        show_df = agg[["順位", "得意先名", "販売金額", "粗利額", "粗利率"]].copy() if is_mobile_view else full_cust_df
    else:
        full_cust_df, show_df = pd.DataFrame(), pd.DataFrame()

    c_sum1, c_sum2 = st.columns([4, 1.2])
    with c_sum1:
        st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>抽出期間:</b> <span style='color:#1a73e8; font-weight:bold;'>{period_text}</span> &nbsp;|&nbsp; <b>売上合計:</b> <span style='color:#d93025; font-size:16px; font-weight:bold;'>{int(total_sales):,} 円</span></div>", unsafe_allow_html=True)
    with c_sum2:
        if not full_cust_df.empty:
            st.download_button(label="📥 ランキングをExcel保存", data=generate_excel_bytes(full_cust_df, "得意先別ランキング"), file_name=f"得意先別ランキング_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    st.write("")
    if not show_df.empty:
        default_cust = show_df.iloc[0]["得意先名"]
        if "selected_side_cust" not in st.session_state or st.session_state["selected_side_cust"] not in show_df["得意先名"].values:
            st.session_state["selected_side_cust"] = default_cust

        if is_mobile_view:
            st.caption("💡 表内の **「🔍 得意先名」** をタップすると、その得意先の購入商品一覧がポップアップ表示されます。")
            clicked_res = render_clickable_customer_table(show_df, selected_cust="")
            if clicked_res and isinstance(clicked_res, dict) and clicked_res.get("cust"):
                last_ts = st.session_state.get("_last_cust_click_ts", 0)
                cur_ts = clicked_res.get("ts", 0)
                if cur_ts != last_ts:
                    st.session_state["_last_cust_click_ts"] = cur_ts
                    clicked_cust = clicked_res["cust"]
                    show_customer_top10_dialog(clicked_cust, filtered[filtered["得意先名"] == clicked_cust], period_text)
        else:
            col_left_rank, col_right_detail = st.columns([1.15, 1.0], gap="medium")
            with col_left_rank:
                st.caption("💡 表内の **「🔍 得意先名」** をクリックすると、右側のパネルにその得意先の全購入商品が表示されます。")
                clicked_res = render_clickable_customer_table(show_df, selected_cust=st.session_state["selected_side_cust"])
                if clicked_res and isinstance(clicked_res, dict) and clicked_res.get("cust"):
                    last_ts = st.session_state.get("_last_cust_click_ts", 0)
                    cur_ts = clicked_res.get("ts", 0)
                    if cur_ts != last_ts:
                        st.session_state["_last_cust_click_ts"] = cur_ts
                        clicked_cust = clicked_res["cust"]
                        st.session_state["selected_side_cust"] = clicked_cust
                        if clicked_res.get("is_mobile"):
                            show_customer_top10_dialog(clicked_cust, filtered[filtered["得意先名"] == clicked_cust], period_text)
                        else:
                            st.rerun()

            with col_right_detail:
                target_side_cust = st.session_state["selected_side_cust"]
                side_prod_df = build_customer_all_products_df(filtered[filtered["得意先名"] == target_side_cust])
                st.markdown(f"<div class='side-panel-header'>🎯 {target_side_cust} の購入商品内訳（全件）</div>", unsafe_allow_html=True)
                if not side_prod_df.empty:
                    s_cnt, s_qty, s_amt = len(side_prod_df), int(side_prod_df["数量"].sum()), int(side_prod_df["販売金額"].sum())
                    sc1, sc2 = st.columns([2.6, 1.4])
                    with sc1:
                        st.markdown(f"<div class='total-card' style='margin-bottom:6px; padding:7px 12px; font-size:13px;'><b>該当品目数:</b> <span style='color:#1a73e8; font-weight:bold;'>{s_cnt:,} 品目</span> &nbsp;|&nbsp; <b>数量合計:</b> {s_qty:,} 個 &nbsp;|&nbsp; <b>売上合計:</b> <span style='color:#d93025; font-weight:bold;'>¥{s_amt:,}</span></div>", unsafe_allow_html=True)
                    with sc2:
                        st.download_button(label="📥 この得意先の内訳をExcel保存", data=generate_excel_bytes(side_prod_df, f"{target_side_cust}_商品内訳"), file_name=f"得意先別商品内訳_{target_side_cust}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"dl_side_cust_{target_side_cust}")
                    clicked_side_prod = render_clickable_product_table(side_prod_df, comp_key=f"side_prod_tbl_{target_side_cust}", max_h=525)
                    if clicked_side_prod and isinstance(clicked_side_prod, dict) and clicked_side_prod.get("sku"):
                        last_sp_ts = st.session_state.get("_last_side_prod_click_ts", 0)
                        cur_sp_ts = clicked_side_prod.get("ts", 0)
                        if cur_sp_ts != last_sp_ts:
                            st.session_state["_last_side_prod_click_ts"] = cur_sp_ts
                            c_sku = clicked_side_prod["sku"]
                            show_product_inventory_dialog(c_sku, code_to_name.get(c_sku, c_sku))
                else:
                    st.info("該当期間の商品売上データはありません。")
    else:
        st.info("該当期間のデータがありません。")
    st.stop()

# ========================================================
# ★ 📦 商品別売上ランキング
# ========================================================
elif view_type == '📦 商品別売上ランキング':
    pr_c1, pr_c2 = st.columns([2.7, 1.5])
    with pr_c1:
        prod_agg_mode = st.radio(
            "📊 集計単位",
            [
                "📦 商品コード別（全取引先合算）",
                "🏢 得意先 × 商品別（取引先ごとの売れ数）",
                "📅 月別推移（いつ売れたか）",
            ],
            horizontal=True,
            key="prod_rank_agg_mode_radio",
        )
    with pr_c2:
        prod_sort_col = st.radio("🔃 並び替え", ["販売金額", "数量", "粗利額"], horizontal=True, key="prod_rank_sort_radio")

    if prod_agg_mode.startswith("📅"):
        if not filtered.empty and "年月" in filtered.columns:
            m_agg = filtered.groupby("年月", as_index=False).agg(
                数量=("数量", "sum"),
                販売金額=("金額", "sum"),
                原価合計=("原価合計", "sum"),
                粗利額=("粗利額", "sum"),
                取引社数=("得意先名", "nunique"),
                稼働品番数=("商品コード", "nunique"),
            ).sort_values("年月", ascending=True).reset_index(drop=True)
            m_agg["粗利率"] = m_agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
            m_agg["構成比"] = (m_agg["販売金額"] / total_sales * 100).round(2).map(lambda x: f"{x:.2f}%") if total_sales > 0 else "0.00%"

            c_sum1, c_sum2 = st.columns([4, 1.2])
            with c_sum1:
                st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>月別推移:</b> {len(m_agg):,} ヶ月 &nbsp;|&nbsp; <b>数量合計:</b> <span style='color:#1a73e8; font-weight:bold;'>{int(m_agg['数量'].sum()):,} 個</span> &nbsp;|&nbsp; <b>販売金額合計:</b> <span style='color:#d93025; font-size:16px; font-weight:bold;'>¥{int(total_sales):,}</span></div>", unsafe_allow_html=True)
            with c_sum2:
                st.download_button(label="📥 月別推移をExcel保存", data=generate_excel_bytes(m_agg, "商品月別推移"), file_name=f"商品月別推移_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_prod_monthly_xlsx")

            st.bar_chart(m_agg.set_index("年月")[["販売金額"]], height=240, use_container_width=True)
            m_tot_row = pd.DataFrame([{
                "年月": "合計",
                "数量": int(m_agg["数量"].sum()),
                "販売金額": int(m_agg["販売金額"].sum()),
                "原価合計": int(m_agg["原価合計"].sum()),
                "粗利額": int(m_agg["粗利額"].sum()),
                "粗利率": f"{(m_agg['粗利額'].sum() / m_agg['販売金額'].sum() * 100):.1f}%" if m_agg["販売金額"].sum() > 0 else "-",
                "構成比": "100.00%",
                "取引社数": int(filtered["得意先名"].nunique()),
                "稼働品番数": int(filtered["商品コード"].nunique()),
            }])
            render_universal_table(pd.concat([m_tot_row, m_agg.iloc[::-1].reset_index(drop=True)], ignore_index=True), max_h=480)
        else:
            st.info("該当期間のデータがありません。")
        st.stop()

    is_sku_total_mode = prod_agg_mode.startswith("📦")
    if not filtered.empty:
        valid_date_df = filtered[filtered["日付"].str.strip() != ""]
        if is_sku_total_mode:
            date_agg = valid_date_df.groupby("商品コード", as_index=False).agg(開始日=("日付", "min"), 終了日=("日付", "max"))
            agg = filtered.groupby("商品コード", as_index=False).agg(
                商品名=("商品名", "last"),
                導入社数=("得意先名", "nunique"),
                数量=("数量", "sum"),
                単価原価=("単価原価", "first"),
                販売金額=("金額", "sum"),
                原価合計=("原価合計", "sum"),
                粗利額=("粗利額", "sum"),
                単価_min=("単価", "min"),
                単価_max=("単価", "max"),
            )
            agg = pd.merge(agg, date_agg, on="商品コード", how="left")
            agg["平均単価"] = (agg["販売金額"] / agg["数量"].replace(0, 1)).round().astype(int)
            agg["粗利率"] = agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
            agg["販売価格帯"] = agg.apply(lambda r: f"{int(round(r['単価_min'])):,} 〜 {int(round(r['単価_max'])):,}" if (pd.notna(r['単価_min']) and pd.notna(r['単価_max'])) else "-", axis=1)
            agg["販売期間"] = agg.apply(lambda r: f"{r['開始日']} 〜 {r['終了日']}" if pd.notna(r['開始日']) else "-", axis=1)
            agg["構成比"] = (agg["販売金額"] / total_sales * 100).round(2).map(lambda x: f"{x:.2f}%") if total_sales > 0 else "0.00%"
            agg = agg.sort_values(by=[prod_sort_col, "販売金額"], ascending=[False, False]).reset_index(drop=True)
            agg.insert(0, "順位", range(1, len(agg) + 1))
            tot_sku_cnt = len(agg)
            if limit_val != "全件": agg = agg.head(int(limit_val))
            full_cols = ["順位", "商品コード", "商品名", "導入社数", "数量", "平均単価", "販売価格帯", "単価原価", "販売金額", "原価合計", "粗利額", "粗利率", "構成比", "販売期間"]
            full_prod_df = agg[[c for c in full_cols if c in agg.columns]].copy()
            mob_cols = ["順位", "商品コード", "商品名", "導入社数", "数量", "販売金額", "粗利率"]
            show_df = agg[[c for c in mob_cols if c in agg.columns]].copy() if is_mobile_view else full_prod_df
        else:
            group_cols = [c for c in ["得意先名", "担当者", "商品コード", "商品名"] if c in filtered.columns]
            date_agg = valid_date_df.groupby(group_cols).agg(開始日=("日付", "min"), 終了日=("日付", "max")).reset_index()
            agg = filtered.groupby(group_cols).agg(販売金額=("金額", "sum"), 数量=("数量", "sum"), 単価原価=("単価原価", "first"), 原価合計=("原価合計", "sum"), 粗利額=("粗利額", "sum"), 単価_min=("単価", "min"), 単価_max=("単価", "max")).reset_index()
            agg = pd.merge(agg, date_agg, on=group_cols, how="left")
            agg["粗利率"] = agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
            agg["販売価格帯"] = agg.apply(lambda r: f"{int(round(r['単価_min'])):,} 〜 {int(round(r['単価_max'])):,}" if (pd.notna(r['単価_min']) and pd.notna(r['単価_max'])) else "-", axis=1)
            agg["販売期間"] = agg.apply(lambda r: f"{r['開始日']} 〜 {r['終了日']}" if pd.notna(r['開始日']) else "-", axis=1)
            agg["構成比"] = (agg["販売金額"] / total_sales * 100).round(2).map(lambda x: f"{x:.2f}%") if total_sales > 0 else "0.00%"
            agg = agg.sort_values(by=[prod_sort_col, "販売金額"], ascending=[False, False]).reset_index(drop=True)
            agg.insert(0, "番号", range(1, len(agg) + 1))
            tot_sku_cnt = len(agg)
            if limit_val != "全件": agg = agg.head(int(limit_val))
            full_cols = ["番号", "得意先名", "担当者", "商品コード", "商品名", "数量", "販売価格帯", "単価原価", "販売金額", "原価合計", "粗利額", "粗利率", "構成比", "販売期間"]
            full_prod_df = agg[[c for c in full_cols if c in agg.columns]].copy()
            mob_cols = ["番号", "得意先名", "商品コード", "商品名", "数量", "販売金額", "粗利率"]
            show_df = agg[[c for c in mob_cols if c in agg.columns]].copy() if is_mobile_view else full_prod_df
    else:
        full_prod_df, show_df, tot_sku_cnt = pd.DataFrame(), pd.DataFrame(), 0

    c_sum1, c_sum2 = st.columns([4, 1.2])
    with c_sum1:
        _tot_q_p = int(filtered["数量"].sum()) if not filtered.empty else 0
        st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>抽出期間:</b> <span style='color:#1a73e8; font-weight:bold;'>{period_text}</span> &nbsp;|&nbsp; <b>該当:</b> {tot_sku_cnt:,} 件 &nbsp;|&nbsp; <b>数量合計:</b> <span style='color:#1a73e8; font-weight:bold;'>{_tot_q_p:,} 個</span> &nbsp;|&nbsp; <b>販売金額合計:</b> <span style='color:#d93025; font-size:16px; font-weight:bold;'>¥{int(total_sales):,}</span></div>", unsafe_allow_html=True)
    with c_sum2:
        if not full_prod_df.empty:
            _xl_title = "商品別売上ランキング_SKU合算" if is_sku_total_mode else "商品別売上ランキング_得意先別"
            st.download_button(label="📥 Excelで保存", data=generate_excel_bytes(full_prod_df, _xl_title), file_name=f"{_xl_title}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

    st.write("")
    if not show_df.empty:
        if is_sku_total_mode:
            st.caption("💡 **「🔍 商品コード」** クリックで **在庫・確保数詳細**、**「🏢 導入社数」** クリックで **導入会社一覧（販売数・売上合計金額）** がポップアップ表示されます。")
        else:
            st.caption("💡 表内の **「🔍 商品コード」** をクリック（またはタップ）すると、その商品の **「ロジザード現在庫・弥生確保数・発注検討ステータス詳細」** がポップアップ表示されます。")
        clicked_prod = render_clickable_product_table(
            show_df,
            comp_key=f"prod_rank_clickable_tbl_{'sku' if is_sku_total_mode else 'det'}",
            max_h=600,
            clickable_cust_count=is_sku_total_mode,
        )
        if clicked_prod and isinstance(clicked_prod, dict) and clicked_prod.get("sku"):
            last_p_ts = st.session_state.get("_last_prod_click_ts", 0)
            cur_p_ts = clicked_prod.get("ts", 0)
            if cur_p_ts != last_p_ts:
                st.session_state["_last_prod_click_ts"] = cur_p_ts
                c_sku = clicked_prod["sku"]
                c_pname = code_to_name.get(c_sku, c_sku)
                if is_sku_total_mode and clicked_prod.get("action") == "customers":
                    show_product_customers_dialog(c_sku, c_pname, filtered[filtered["商品コード"] == c_sku], period_text)
                else:
                    show_product_inventory_dialog(c_sku, c_pname)
    else:
        st.info("該当期間のデータがありません。")
    st.stop()

# ========================================================
# ★ 👤 担当者別 売上＆目標達成分析
# ========================================================
elif view_type == '👤 担当者別 売上＆目標達成分析':
    st.markdown(f"#### 👤 担当者別 売上＆目標達成分析（対象期間: {period_text}）")
    if not filtered.empty:
        staff_agg = filtered.groupby("担当者").agg(
            販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"),
            粗利額=("粗利額", "sum"), 担当得意先数=("得意先名", "nunique"), 取扱品目数=("商品コード", "nunique")
        ).reset_index()
        staff_agg = staff_agg[staff_agg["担当者"].astype(str).str.strip() != ""]

        if not ly_filtered.empty:
            ly_st = ly_filtered.groupby("担当者").agg(前年売上額=("金額", "sum"), 前年粗利額=("粗利額", "sum")).reset_index()
            staff_agg = pd.merge(staff_agg, ly_st, on="担当者", how="left").fillna(0)
        else:
            staff_agg["前年売上額"], staff_agg["前年粗利額"] = 0, 0

        def calc_period_target(st_name):
            norm_s = normalize_target_staff_name(st_name)
            t_info = staff_target_master.get(norm_s, {})
            if not t_info: return 0
            m_map = t_info.get("monthly", {})
            return int(t_info.get("annual", 0)) if not active_months_list else int(sum(m_map.get(m, 0) for m in active_months_list))

        def calc_annual_target(st_name):
            return int(staff_target_master.get(normalize_target_staff_name(st_name), {}).get("annual", 0))

        # ★対象期間の開始日〜終了日（YYYY-MM-DD）を確定し、他月（例: 11月表示時の12月注文・来年1月先物・過去月滞留）を厳密に分離
        if date_mode == "年月で指定":
            bl_start_str = f"{s_y:04d}-{s_m:02d}-01"
            bl_end_str = (pd.Timestamp(year=e_y, month=e_m, day=1) + pd.offsets.MonthEnd(1)).strftime("%Y-%m-%d")
        else:
            bl_start_str = dt_s.strftime("%Y-%m-%d")
            bl_end_str = dt_e.strftime("%Y-%m-%d")
        today_jst_str = _now_jst_safe().strftime("%Y-%m-%d")
        is_past_closed_period = (bl_end_str < today_jst_str)

        def _norm_ymd10(val_s):
            s = str(val_s or "").strip()
            if len(s) < 10 or s.startswith("0000"):
                return ""
            cand = s[:10].replace("/", "-")
            return cand if re.match(r'^20\d{2}-\d{2}-\d{2}$', cand) else ""

        # ★Phase 3: B2B未出荷残（全件をキャッシュ展開し、対象期間内のみ着地見込へ算入＋期間外は参考分離）
        @st.cache_data(show_spinner=False, max_entries=1)
        def _calc_b2b_unship_raw_all_cached(b_path, b_mtime, b_size, df_len):
            order_rows = []
            detail_rows = []
            if not b_path or not os.path.exists(b_path):
                return pd.DataFrame(), pd.DataFrame()
            try:
                with open(b_path, "r", encoding="utf-8") as f_b:
                    b_orders = json.load(f_b).get("orders_map", {}).values()
                for od in b_orders:
                    st_nm = str(od.get("order_status_name", "")).strip()
                    if "キャンセル" in st_nm or "取消" in st_nm:
                        continue
                    c_dt = str(od.get("commit_date", "") or "").strip()
                    if c_dt and len(c_dt) >= 10 and not c_dt.startswith("0000"):
                        continue
                    oid = str(od.get("serial_order_id", "") or "").strip()
                    ec_oid = str(od.get("ec_order_id", "") or "").strip()
                    comp_b = clean_cust_name(str(od.get("order_company_name", "")).strip()) or str(od.get("order_name01", "")).strip()
                    s_raw = str(od.get("customer_charge", "") or "").strip()
                    s_norm = normalize_target_staff_name(s_raw) if s_raw else cached_cust_to_staff_map.get(comp_b, "")
                    ord_dt = str(od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or "").strip()[:16]
                    ord_ymd = _norm_ymd10(ord_dt)
                    hasso_dt = str(od.get("hasso_date", "") or "").strip()
                    hasso_ymd = _norm_ymd10(hasso_dt)
                    # 出荷予定日がある場合は出荷予定日を売上計上月基準、未設定の場合は受注日を基準にする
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

        _b2b_cands = [
            p for p in [
                os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json"),
                os.path.join(BASE_SHARE, "b2b_orders_cache.json"),
                os.path.join(BASE_DIR, "b2b_orders_cache.json"),
            ] if os.path.exists(p)
        ]
        _b2b_cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        b2b_cache_path = _b2b_cands[0] if _b2b_cands else ""
        if b2b_cache_path:
            _all_b2b_ord_df, _all_b2b_det_df = _calc_b2b_unship_raw_all_cached(
                b2b_cache_path, os.path.getmtime(b2b_cache_path), os.path.getsize(b2b_cache_path), len(df)
            )
        else:
            _all_b2b_ord_df, _all_b2b_det_df = pd.DataFrame(), pd.DataFrame()

        # 対象期間に属する未出荷注文だけを抽出（終了済の過去月・過去期間は未出荷見込＝0円）
        if is_past_closed_period or _all_b2b_ord_df.empty:
            b2b_unship_orders_df = _all_b2b_ord_df.iloc[0:0].copy() if not _all_b2b_ord_df.empty else pd.DataFrame()
            b2b_unship_details_df = _all_b2b_det_df.iloc[0:0].copy() if not _all_b2b_det_df.empty else pd.DataFrame()
            b2b_excluded_orders_df = _all_b2b_ord_df.copy()
            b2b_unship_by_staff = {}
        else:
            _in_ord_mask = (_all_b2b_ord_df["_基準日"] >= bl_start_str) & (_all_b2b_ord_df["_基準日"] <= bl_end_str)
            _in_det_mask = (_all_b2b_det_df["_基準日"] >= bl_start_str) & (_all_b2b_det_df["_基準日"] <= bl_end_str)
            b2b_unship_orders_df = _all_b2b_ord_df[_in_ord_mask].copy()
            b2b_unship_details_df = _all_b2b_det_df[_in_det_mask].copy()
            b2b_excluded_orders_df = _all_b2b_ord_df[~_in_ord_mask].copy()
            b2b_unship_by_staff = (
                b2b_unship_orders_df[b2b_unship_orders_df["担当者"] != "（未設定）"]
                .groupby("担当者")["未出荷金額"]
                .sum()
                .to_dict()
                if not b2b_unship_orders_df.empty else {}
            )

        if is_past_closed_period:
            bl_period_note = f"終了済の過去期間（{bl_start_str} 〜 {bl_end_str}）のため、現在未出荷の注文（今後の出荷分）は着地見込に含めていません（確定実績のみ）。"
        else:
            _ex_cnt = len(b2b_excluded_orders_df) if not b2b_excluded_orders_df.empty else 0
            _ex_amt = int(b2b_excluded_orders_df["未出荷金額"].sum()) if not b2b_excluded_orders_df.empty else 0
            bl_period_note = (
                f"着地見込の未出荷残は対象期間（{bl_start_str} 〜 {bl_end_str}）の出荷予定分（予定日空欄は受注日）のみ計上しています。"
                + (f" ※期間外（他月出荷予定／過去滞留）の {_ex_cnt:,}件 / ¥{_ex_amt:,} は自動除外済。" if _ex_cnt > 0 else "")
            )

        inc_kakuho = st.checkbox("📦 B2B未出荷残に加えて『弥生・在庫確保残（引当残）』の見込金額も着地予測に含める（対象期間の納入期日分のみ）", value=False, key="st_inc_yayoi_kakuho_chk")
        st.caption(f"🗓️ {bl_period_note}")

        # 弥生の在庫確保データ（yayoi_kakuho_df）はチェックON時かつ進行中期間のみ遅延読込・期間一致抽出
        yayoi_kakuho_by_staff = {}
        yayoi_kakuho_items_rows = []
        if inc_kakuho and not is_past_closed_period:
            ensure_inventory_masters()
            ensure_member_price_master()
            if not yayoi_kakuho_df.empty:
                sku_avg_price = df[df["数量"] > 0].groupby("商品コード")["単価"].last().to_dict() if not df.empty else {}
                for _, kr in yayoi_kakuho_df.iterrows():
                    due_ymd = _norm_ymd10(kr.get("納入期日", ""))
                    rec_ymd = _norm_ymd10(kr.get("受注日", ""))
                    kk_basis = due_ymd or rec_ymd
                    if kk_basis and not (bl_start_str <= kk_basis <= bl_end_str):
                        continue
                    st_k = normalize_target_staff_name(str(kr.get("担当者", "")).strip())
                    sk_k = str(kr.get("商品コード", "")).strip()
                    q_k = int(clean_num(kr.get("確保残数", 0)))
                    u_p = int(sku_avg_price.get(sk_k, member_default_min_map.get(sk_k, 0)))
                    if st_k and q_k > 0 and u_p > 0:
                        est_amt_k = q_k * u_p
                        yayoi_kakuho_by_staff[st_k] = yayoi_kakuho_by_staff.get(st_k, 0) + est_amt_k
                        yayoi_kakuho_items_rows.append({
                            "担当者": st_k,
                            "受注日": str(kr.get("受注日", "") or ""),
                            "受注番号": str(kr.get("受注番号", "") or ""),
                            "得意先名": str(kr.get("得意先名", "") or ""),
                            "倉庫": str(kr.get("倉庫", "") or ""),
                            "商品コード": sk_k,
                            "商品名": str(kr.get("商品名", "") or ""),
                            "確保残数": q_k,
                            "単価": u_p,
                            "見込金額": est_amt_k,
                            "納入期日": str(kr.get("納入期日", "") or ""),
                            "備考": str(kr.get("備考", "") or ""),
                        })
        yayoi_kakuho_items_df = pd.DataFrame(yayoi_kakuho_items_rows)

        def get_staff_backlog_amt(st_name):
            norm_s = normalize_target_staff_name(st_name)
            val = int(b2b_unship_by_staff.get(norm_s, 0))
            if inc_kakuho:
                val += int(yayoi_kakuho_by_staff.get(norm_s, 0))
            return val

        staff_agg["未出荷注文残"] = staff_agg["担当者"].map(get_staff_backlog_amt)
        staff_agg["着地見込額(残含)"] = staff_agg["販売金額"] + staff_agg["未出荷注文残"]
        staff_agg["期間目標額"] = staff_agg["担当者"].map(calc_period_target)
        staff_agg["目標差額"] = staff_agg["販売金額"] - staff_agg["期間目標額"]
        staff_agg["目標達成率"] = staff_agg.apply(lambda r: f"{(r['販売金額'] / r['期間目標額'] * 100):.1f}%" if r["期間目標額"] > 0 else "-", axis=1)
        staff_agg["見込達成率(残含)"] = staff_agg.apply(lambda r: f"✅ {(r['着地見込額(残含)'] / r['期間目標額'] * 100):.1f}%" if r["期間目標額"] > 0 and r['着地見込額(残含)'] >= r['期間目標額'] else (f"{(r['着地見込額(残含)'] / r['期間目標額'] * 100):.1f}%" if r["期間目標額"] > 0 else "-"), axis=1)
        staff_agg["見込目標差額"] = staff_agg["着地見込額(残含)"] - staff_agg["期間目標額"]
        staff_agg["通期目標額"] = staff_agg["担当者"].map(calc_annual_target)
        staff_agg["通期進捗率"] = staff_agg.apply(lambda r: f"{(r['販売金額'] / r['通期目標額'] * 100):.1f}%" if r["通期目標額"] > 0 else "-", axis=1)

        staff_agg["前年売上額"] = staff_agg["前年売上額"].astype(int)
        staff_agg["増減額"] = staff_agg["販売金額"] - staff_agg["前年売上額"]
        staff_agg["前年比"] = staff_agg.apply(lambda r: f"{(r['販売金額'] / r['前年売上額'] * 100):.1f}%" if r["前年売上額"] > 0 else "-", axis=1)
        staff_agg["粗利率"] = staff_agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
        staff_agg["構成比"] = (staff_agg["販売金額"] / total_sales * 100).round(1).map(lambda x: f"{x:.1f}%") if total_sales > 0 else "0.0%"
        staff_agg = staff_agg.sort_values(by="販売金額", ascending=False)
        staff_agg.insert(0, "順位", range(1, len(staff_agg) + 1))

        cols_st = [
            "順位", "担当者", "販売金額", "未出荷注文残", "着地見込額(残含)",
            "期間目標額", "目標達成率", "見込達成率(残含)", "目標差額", "見込目標差額",
            "通期目標額", "通期進捗率", "前年売上額", "前年比", "増減額",
            "粗利額", "粗利率", "数量", "担当得意先数", "取扱品目数", "構成比"
        ]
        show_st_df = staff_agg[[c for c in cols_st if c in staff_agg.columns]].copy()

        tot_prof = int(staff_agg["粗利額"].sum())
        tot_tgt = int(staff_agg["期間目標額"].sum())
        tot_ly = int(staff_agg["前年売上額"].sum())
        tot_backlog = int(staff_agg["未出荷注文残"].sum())
        tot_forecast = total_sales + tot_backlog
        tot_ach = f"{(total_sales / tot_tgt * 100):.1f}%" if tot_tgt > 0 else "-"
        tot_fc_ach = f"{(tot_forecast / tot_tgt * 100):.1f}%" if tot_tgt > 0 else "-"
        yoy_tot_str = f"{(total_sales / tot_ly * 100):.1f}%" if tot_ly > 0 else "-"

        c_sum1, c_sum2 = st.columns([4.2, 1.0])
        with c_sum1:
            st.markdown(
                f"<div class='total-card' style='margin-bottom:0;'>"
                f"<b>確定売上合計:</b> <span style='color:#d93025; font-size:16px; font-weight:bold;'>¥{total_sales:,}</span> (達成率: <b>{tot_ach}</b>) &nbsp;|&nbsp; "
                f"<b>⏳ 未出荷注文残:</b> <span style='color:#ea580c; font-weight:bold;'>+¥{tot_backlog:,}</span> &nbsp;|&nbsp; "
                f"<b>🚀 注文残出荷時の着地見込:</b> <span style='color:#15803d; font-size:16px; font-weight:bold;'>¥{tot_forecast:,}</span> (見込達成率: <b style='color:#1a73e8;'>{tot_fc_ach}</b>) &nbsp;|&nbsp; "
                f"<b>期間目標:</b> ¥{tot_tgt:,} &nbsp;|&nbsp; <b>粗利合計:</b> <span style='color:#188038; font-weight:bold;'>¥{tot_prof:,}</span>"
                f"</div>",
                unsafe_allow_html=True
            )
        with c_sum2:
            st.download_button(label="📥 Excelで保存", data=generate_excel_bytes(show_st_df, "担当者別分析"), file_name=f"担当者別売上分析_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        st.write("")
        st.caption("💡 表内の **「🔍 未出荷注文残」** の金額をクリックすると、その担当者の未出荷注文一覧・商品明細POPが開きます（下の内訳パネルでも全員分を横断検索・Excel保存できます）。")
        clicked_st_bl = render_clickable_staff_backlog_table(show_st_df, comp_key="staff_backlog_clickable_tbl_v1", max_h=480)
        if clicked_st_bl and isinstance(clicked_st_bl, dict) and clicked_st_bl.get("staff"):
            last_st_bl_ts = st.session_state.get("_last_staff_bl_click_ts", 0)
            cur_st_bl_ts = clicked_st_bl.get("ts", 0)
            if cur_st_bl_ts != last_st_bl_ts:
                st.session_state["_last_staff_bl_click_ts"] = cur_st_bl_ts
                show_staff_backlog_dialog(
                    clicked_st_bl["staff"],
                    b2b_unship_orders_df,
                    b2b_unship_details_df,
                    kakuho_items_df=yayoi_kakuho_items_df,
                    inc_kakuho=inc_kakuho,
                    period_note=bl_period_note,
                )

        # ★ 未出荷注文残の中身・注文明細パネル（常設：対象期間内＋参考・期間外除外分も確認可）
        if not b2b_unship_orders_df.empty or not b2b_excluded_orders_df.empty or (inc_kakuho and not yayoi_kakuho_items_df.empty):
            st.markdown("---")
            st.markdown("##### ⏳ 未出荷注文残の注文内容・内訳一覧（楽楽B2B未出荷" + (" ＋ 弥生在庫確保残" if inc_kakuho else "") + "）")
            bl_staff_choices = ["（すべての担当者）"] + [
                s for s in staff_agg["担当者"].tolist() if int(get_staff_backlog_amt(s)) > 0
            ]
            # 表に無い担当者（当月確定売上0だが未出荷残あり）も漏れなく選択肢に追加
            for _src_bl_df in (b2b_unship_orders_df, b2b_excluded_orders_df):
                if not _src_bl_df.empty:
                    for extra_s in sorted(_src_bl_df["担当者"].dropna().unique().tolist()):
                        if extra_s and extra_s not in bl_staff_choices:
                            bl_staff_choices.append(extra_s)

            bl_f1, bl_f2, bl_f3, bl_f4 = st.columns([1.3, 1.5, 1.5, 1.2])
            with bl_f1:
                _def_bl_idx = 0
                if sel_staff != "（すべて）" and sel_staff in bl_staff_choices:
                    _def_bl_idx = bl_staff_choices.index(sel_staff)
                sel_bl_staff = st.selectbox("👤 担当者で絞り込み", bl_staff_choices, index=_def_bl_idx, key="staff_bl_panel_staff_sel")
            with bl_f2:
                bl_status_opts = ["（すべてのステータス）"] + (
                    sorted([x for x in b2b_unship_orders_df["ステータス"].dropna().unique().tolist() if str(x).strip()])
                    if not b2b_unship_orders_df.empty else []
                )
                sel_bl_status = st.selectbox("📌 ステータス", bl_status_opts, key="staff_bl_panel_status_sel")
            with bl_f3:
                kw_bl = st.text_input("🔍 得意先・受注ID・品番・商品名検索", placeholder="例: 丸藤, 102, ABO-...", key="staff_bl_panel_kw")
            with bl_f4:
                bl_sort_mode = st.selectbox("並び替え", ["金額が高い順", "受注日が新しい順", "受注日が古い順(滞留確認)"], key="staff_bl_panel_sort")

            w_ord = b2b_unship_orders_df.copy() if not b2b_unship_orders_df.empty else pd.DataFrame()
            w_ex = b2b_excluded_orders_df.copy() if not b2b_excluded_orders_df.empty else pd.DataFrame()
            w_det = b2b_unship_details_df.copy() if not b2b_unship_details_df.empty else pd.DataFrame()
            w_kk = yayoi_kakuho_items_df.copy() if (inc_kakuho and not yayoi_kakuho_items_df.empty) else pd.DataFrame()

            if sel_bl_staff != "（すべての担当者）":
                norm_bl_s = normalize_target_staff_name(sel_bl_staff)
                if not w_ord.empty: w_ord = w_ord[w_ord["担当者"] == norm_bl_s]
                if not w_ex.empty: w_ex = w_ex[w_ex["担当者"] == norm_bl_s]
                if not w_det.empty: w_det = w_det[w_det["担当者"] == norm_bl_s]
                if not w_kk.empty: w_kk = w_kk[w_kk["担当者"] == norm_bl_s]
            if sel_bl_status != "（すべてのステータス）":
                if not w_ord.empty: w_ord = w_ord[w_ord["ステータス"] == sel_bl_status]
                if not w_ex.empty: w_ex = w_ex[w_ex["ステータス"] == sel_bl_status]
                if not w_det.empty: w_det = w_det[w_det["ステータス"] == sel_bl_status]
            if kw_bl.strip():
                k_b = kw_bl.strip()
                if not w_ord.empty:
                    w_ord = w_ord[
                        w_ord["得意先名"].str.contains(k_b, case=False, na=False)
                        | w_ord["受注ID"].str.contains(k_b, case=False, na=False)
                        | w_ord["EC注文番号"].str.contains(k_b, case=False, na=False)
                        | w_ord["商品概要"].str.contains(k_b, case=False, na=False)
                    ]
                if not w_ex.empty:
                    w_ex = w_ex[
                        w_ex["得意先名"].str.contains(k_b, case=False, na=False)
                        | w_ex["受注ID"].str.contains(k_b, case=False, na=False)
                        | w_ex["EC注文番号"].str.contains(k_b, case=False, na=False)
                        | w_ex["商品概要"].str.contains(k_b, case=False, na=False)
                    ]
                if not w_det.empty:
                    w_det = w_det[
                        w_det["得意先名"].str.contains(k_b, case=False, na=False)
                        | w_det["受注ID"].str.contains(k_b, case=False, na=False)
                        | w_det["商品コード"].str.contains(k_b, case=False, na=False)
                        | w_det["商品名"].str.contains(k_b, case=False, na=False)
                    ]
                if not w_kk.empty:
                    w_kk = w_kk[
                        w_kk["得意先名"].str.contains(k_b, case=False, na=False)
                        | w_kk["受注番号"].str.contains(k_b, case=False, na=False)
                        | w_kk["商品コード"].str.contains(k_b, case=False, na=False)
                        | w_kk["商品名"].str.contains(k_b, case=False, na=False)
                    ]

            bl_view_opts = [
                f"🧾 対象期間の未出荷伝票（{len(w_ord)}件 / ¥{int(w_ord['未出荷金額'].sum()) if not w_ord.empty else 0:,}）",
                f"🏢 得意先別サマリー（{w_ord['得意先名'].nunique() if not w_ord.empty else 0}社）",
                f"📦 商品明細一覧（{len(w_det)}行）",
                f"🚫 参考：期間外の未出荷（他月・滞留 {len(w_ex)}件 / ¥{int(w_ex['未出荷金額'].sum()) if not w_ex.empty else 0:,}）",
            ]
            if inc_kakuho:
                bl_view_opts.append(f"🔒 弥生在庫確保残（{len(w_kk)}行 / ¥{int(w_kk['見込金額'].sum()) if not w_kk.empty else 0:,}）")

            bl_mode = st.radio("内訳の表示形式", bl_view_opts, horizontal=True, key="staff_bl_view_radio")

            if bl_mode.startswith("🧾"):
                if not w_ord.empty:
                    if bl_sort_mode == "金額が高い順":
                        w_ord = w_ord.sort_values(["未出荷金額", "受注日時"], ascending=[False, False])
                    elif bl_sort_mode == "受注日が新しい順":
                        w_ord = w_ord.sort_values(["受注日時", "未出荷金額"], ascending=[False, False])
                    else:
                        w_ord = w_ord.sort_values(["受注日時", "未出荷金額"], ascending=[True, False])
                    w_ord = w_ord.reset_index(drop=True)
                    w_ord.insert(0, "番号", range(1, len(w_ord) + 1))
                    o_disp_cols = ["番号", "担当者", "受注ID", "EC注文番号", "受注日時", "出荷予定日", "ステータス", "得意先名", "品目数", "数量計", "未出荷金額", "商品概要"]
                    o_disp = w_ord[[c for c in o_disp_cols if c in w_ord.columns]]
                    bc1, bc2 = st.columns([3.8, 1.2])
                    with bc1:
                        st.markdown(f"<div class='total-card' style='border-left-color:#ea580c; margin-bottom:6px;'><b>抽出伝票数:</b> {len(o_disp):,} 件 &nbsp;|&nbsp; <b>数量合計:</b> {int(w_ord['数量計'].sum()):,} 個 &nbsp;|&nbsp; <b>未出荷金額計:</b> <span style='color:#c2410c; font-weight:bold;'>¥{int(w_ord['未出荷金額'].sum()):,}</span></div>", unsafe_allow_html=True)
                    with bc2:
                        st.download_button("📥 伝票一覧Excel", data=generate_excel_bytes(o_disp, "未出荷伝票一覧"), file_name=f"未出荷注文残_伝票一覧_{_now_jst_safe().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_panel_bl_ord")
                    render_universal_table(o_disp, max_h=420)
                else:
                    st.info("条件に一致する未出荷伝票はありません。")
            elif bl_mode.startswith("🏢"):
                if not w_ord.empty:
                    c_bl_agg = w_ord.groupby(["担当者", "得意先名"], as_index=False).agg(
                        伝票数=("受注ID", "count"),
                        数量計=("数量計", "sum"),
                        未出荷金額=("未出荷金額", "sum"),
                        最古受注日=("受注日時", "min"),
                        最新受注日=("受注日時", "max"),
                    ).sort_values("未出荷金額", ascending=False).reset_index(drop=True)
                    c_bl_agg.insert(0, "順位", range(1, len(c_bl_agg) + 1))
                    render_universal_table(c_bl_agg, max_h=420)
                else:
                    st.info("該当データがありません。")
            elif bl_mode.startswith("📦"):
                if not w_det.empty:
                    if bl_sort_mode == "金額が高い順":
                        w_det = w_det.sort_values(["金額", "受注日時"], ascending=[False, False])
                    elif bl_sort_mode == "受注日が新しい順":
                        w_det = w_det.sort_values(["受注日時", "金額"], ascending=[False, False])
                    else:
                        w_det = w_det.sort_values(["受注日時", "金額"], ascending=[True, False])
                    w_det = w_det.reset_index(drop=True)
                    w_det.insert(0, "番号", range(1, len(w_det) + 1))
                    d_disp_cols = ["番号", "担当者", "受注ID", "受注日時", "出荷予定日", "ステータス", "得意先名", "商品コード", "商品名", "数量", "単価", "金額"]
                    d_disp = w_det[[c for c in d_disp_cols if c in w_det.columns]]
                    dc1, dc2 = st.columns([3.8, 1.2])
                    with dc1:
                        st.markdown(f"<div class='total-card' style='border-left-color:#ea580c; margin-bottom:6px;'><b>抽出明細行数:</b> {len(d_disp):,} 行 &nbsp;|&nbsp; <b>数量合計:</b> {int(w_det['数量'].sum()):,} 個 &nbsp;|&nbsp; <b>金額計:</b> <span style='color:#c2410c; font-weight:bold;'>¥{int(w_det['金額'].sum()):,}</span></div>", unsafe_allow_html=True)
                    with dc2:
                        st.download_button("📥 商品明細Excel", data=generate_excel_bytes(d_disp, "未出荷商品明細"), file_name=f"未出荷注文残_商品明細_{_now_jst_safe().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_panel_bl_det")
                    render_universal_table(d_disp, max_h=420)
                else:
                    st.info("条件に一致する商品明細はありません。")
            elif bl_mode.startswith("🚫"):
                if not w_ex.empty:
                    w_ex = w_ex.sort_values(["出荷予定日", "未出荷金額"], ascending=[False, False]).reset_index(drop=True)
                    w_ex.insert(0, "番号", range(1, len(w_ex) + 1))
                    ex_cols = ["番号", "担当者", "受注ID", "EC注文番号", "受注日時", "出荷予定日", "ステータス", "得意先名", "品目数", "数量計", "未出荷金額", "商品概要"]
                    st.info("※以下の注文は選択中の期間（" + period_text + "）外のため、上の表の『未出荷注文残』『着地見込額』には含めていません。")
                    render_universal_table(w_ex[[c for c in ex_cols if c in w_ex.columns]], max_h=420)
                else:
                    st.success("期間外の未出荷注文はありません。")
            else:
                if not w_kk.empty:
                    w_kk = w_kk.sort_values(["見込金額", "受注日"], ascending=[False, False]).reset_index(drop=True)
                    w_kk.insert(0, "番号", range(1, len(w_kk) + 1))
                    k_disp_cols = ["番号", "担当者", "受注日", "受注番号", "得意先名", "倉庫", "商品コード", "商品名", "確保残数", "単価", "見込金額", "納入期日", "備考"]
                    render_universal_table(w_kk[[c for c in k_disp_cols if c in w_kk.columns]], max_h=420)
                else:
                    st.info("条件に一致する弥生在庫確保残はありません。")
        # ★ 担当者ズレ確認＆ワンクリック修復パネル（松平⇔原の2,520,735円ズレ解消用）
        with st.expander("🔧 担当者の内訳確認 ＆ 得意先別・担当者の一括修正（sales_cache.parquet 即時反映）", expanded=False):
            st.caption("※過去のキャッシュで別の担当者（例：原 ➔ 松平）に紐付いてしまった得意先を確認し、正しい担当者へ一発で修正・保存できます。")
            chk_staff = st.selectbox("確認したい現在の担当者を選択", ["原", "松平"] + [s for s in staff_agg["担当者"].tolist() if s not in ["原", "松平"]], key="chk_staff_fix_sel")
            sub_st_cust = filtered[filtered["担当者"] == chk_staff].groupby("得意先名").agg(
                当月売上=("金額", "sum"), 当月数量=("数量", "sum"), 伝票行数=("金額", "count")
            ).reset_index().sort_values("当月売上", ascending=False)
            st.dataframe(sub_st_cust, use_container_width=True, hide_index=True)

            fix_c1, fix_c2, fix_c3 = st.columns([2.2, 1.2, 1.4])
            with fix_c1:
                target_fix_custs = st.multiselect("担当者を変更したい得意先を選択（複数選択可）", sub_st_cust["得意先名"].tolist(), key="fix_cust_multi")
            with fix_c2:
                new_assign_staff = st.selectbox("正しい担当者", list(STAFF_MAP.values()), index=11, key="new_assign_staff_sel")
            with fix_c3:
                st.write("")
                if st.button("✅ 選択した得意先の担当者を更新して保存", type="primary", use_container_width=True):
                    if target_fix_custs:
                        df_fix = df.copy()
                        df_fix.loc[df_fix["得意先名"].isin(target_fix_custs), "担当者"] = new_assign_staff
                        save_parquet_and_sync(df_fix, CACHE_FILE, "sales_cache.parquet")
                        clear_all_app_caches()
                        st.success(f"✅ {len(target_fix_custs)} 社の担当者を『{new_assign_staff}』に更新し、データベースへ保存しました！")
                        time.sleep(0.5)
                        st.rerun()
    else:
        st.info("該当期間のデータがありません。")
    st.stop()

# ========================================================
# ★ ✨ 新商品売上分析（直近1年）
# ========================================================
elif view_type == '✨ 新商品売上分析（直近1年）':
    st.markdown(f"#### ✨ 新商品売上分析（{period_text}）")
    st.caption("※全データ履歴の中で「初回売上日」が直近1年以内の新商品のみを自動抽出しています。")
    if not filtered.empty:
        c_sort1, c_sort2, _ = st.columns([1.8, 1.8, 2.0])
        with c_sort1: np_sort_col = st.radio("📊 並び替え項目", ["販売金額", "数量", "導入社数"], horizontal=True, key="np_sort_col_radio")
        with c_sort2: np_sort_order = st.radio("🔃 並び順", ["⬇️ 降順（高い順）", "⬆️ 昇順（低い順）"], horizontal=True, key="np_sort_order_radio")
        is_asc = np_sort_order.startswith("⬆️")

        np_agg = filtered.groupby(["商品コード", "商品名"]).agg(
            販売金額=("金額", "sum"), 数量=("数量", "sum"), 単価原価=("単価原価", "first"),
            原価合計=("原価合計", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique"), 最終売上日=("日付", "max")
        ).reset_index()
        np_agg["初回売上日"] = np_agg["商品コード"].map(lambda c: prod_first_seen_dt.get(c).strftime('%Y/%m/%d') if pd.notna(prod_first_seen_dt.get(c)) else "-")
        np_agg["粗利率"] = np_agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
        np_agg = np_agg.sort_values(by=[np_sort_col, "販売金額"], ascending=[is_asc, False]).reset_index(drop=True)
        np_agg.insert(0, "順位", range(1, len(np_agg) + 1))
        if limit_val != "全件": np_agg = np_agg.head(int(limit_val))
        cols_np = ["順位", "商品コード", "商品名", "初回売上日", "最終売上日", "導入社数", "数量", "単価原価", "販売金額", "粗利額", "粗利率"]
        show_np_df = np_agg[[c for c in cols_np if c in np_agg.columns]].copy()

        c_sum1, c_sum2 = st.columns([4, 1.2])
        with c_sum1:
            st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>新商品 該当品目数:</b> <span style='color:#1a73e8; font-weight:bold;'>{len(show_np_df):,} 品目</span> &nbsp;|&nbsp; <b>新商品 売上合計:</b> <span style='color:#d93025; font-size:16px; font-weight:bold;'>¥{int(show_np_df['販売金額'].sum()):,}</span> &nbsp;|&nbsp; <b>現在の並び順:</b> <span style='color:#188038; font-weight:bold;'>{np_sort_col}（{'昇順' if is_asc else '降順'}）</span></div>", unsafe_allow_html=True)
        with c_sum2:
            st.download_button(label="📥 Excelで保存", data=generate_excel_bytes(show_np_df, "新商品売上分析"), file_name=f"新商品売上分析_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
        st.write("")
        render_universal_table(show_np_df)
    else:
        st.info("直近1年間に初登場した新商品の売上データはありません。")
    st.stop()

# ========================================================
# ★ 📊 営業会議用：上位社 売上比較シート
# ========================================================
elif view_type == '📊 営業会議用：上位社 売上比較シート':
    if "tgt_ym_meeting_v3" not in st.session_state:
        st.session_state["tgt_ym_meeting_v3"] = ym_start if ym_start in desc_valid_ym else desc_valid_ym[0]
    if "m_ed_ver" not in st.session_state:
        st.session_state["m_ed_ver"] = 0

    col_m1, col_m2, col_m3 = st.columns([2.1, 1.15, 1.25])
    with col_m1:
        _mc_cur = st.session_state.get("tgt_ym_meeting_v3", desc_valid_ym[0])
        if _mc_cur not in desc_valid_ym:
            _mc_cur = desc_valid_ym[0]
        target_meeting_ym = render_month_calendar_picker(
            "📅 対象月度（期間ショートカット連動）", desc_valid_ym, _mc_cur, mode="single", key="tgt_ym_meeting_v3"
        )
        st.session_state["tgt_ym_meeting_v3"] = target_meeting_ym
    with col_m2: compare_cust_count = st.selectbox("比較上位社数", [4, 6, 8, 10, 20, 30], index=0, key="compare_cust_count_meeting_v3")
    with col_m3:
        staff_options_meeting = ["（すべて）"] + list(cached_staff_list)
        _mtg_def_st = active_bookmark_staff if active_bookmark_staff in staff_options_meeting else "（すべて）"
        if st.session_state.get("meeting_staff_sel_v3") not in staff_options_meeting:
            st.session_state["meeting_staff_sel_v3"] = _mtg_def_st
        sel_staff_m = st.selectbox("担当者指定", staff_options_meeting, key="meeting_staff_sel_v3")

    tgt_y, tgt_m = int(target_meeting_ym[:4]), int(target_meeting_ym[5:7])
    ly_ym = f"{tgt_y - 1}年{tgt_m:02d}月"
    next_y = tgt_y + 1 if tgt_m == 12 else tgt_y
    next_m = 1 if tgt_m == 12 else tgt_m + 1
    next_ym = f"{next_y}年{next_m:02d}月"
    f_year = tgt_y if tgt_m >= 7 else tgt_y - 1
    prev_fy_ym = f"{next_y - 1}年{next_m:02d}月"

    df_clean_m = _exclude_smilekids_cust(df)
    df_scope = df_clean_m if sel_staff_m == "（すべて）" else df_clean_m[df_clean_m["担当者"] == sel_staff_m]
    cur_m_df = df_scope[df_scope["年月"] == target_meeting_ym] if not df_scope.empty else pd.DataFrame()
    ly_m_df = df_clean_m[df_clean_m["年月"] == ly_ym] if not df_clean_m.empty else pd.DataFrame()
    next_m_df = df_clean_m[df_clean_m["年月"] == next_ym] if not df_clean_m.empty else pd.DataFrame()
    prev_fy_df = df_clean_m[df_clean_m["年月"] == prev_fy_ym] if not df_clean_m.empty else pd.DataFrame()

    cust_id_lookup = {}
    if not customer_master_df.empty:
        c_name_col = "加盟店名" if "加盟店名" in customer_master_df.columns else customer_master_df.columns[0]
        c_id_col = "加盟店ID" if "加盟店ID" in customer_master_df.columns else ("顧客ID" if "顧客ID" in customer_master_df.columns else None)
        if c_id_col:
            for _, r_c in customer_master_df.iterrows():
                cn = clean_cust_name(str(r_c[c_name_col]))
                cid = str(r_c[c_id_col]).replace(".0", "").strip()
                if cn and cid != "nan": cust_id_lookup[cn] = cid

    cur_cust_sales = cur_m_df.groupby("得意先名")["金額"].sum() if not cur_m_df.empty else pd.Series()
    top_custs = cur_cust_sales.nlargest(compare_cust_count).index.tolist() if not cur_cust_sales.empty else []

    all_saved_meeting_dict = load_saved_meeting_sheet_data()
    month_saved_dict = all_saved_meeting_dict.get(target_meeting_ym, {})

    cards_data = [build_meeting_comparison_card_data(cust, cust_id_lookup.get(cust, ""), cur_m_df, ly_m_df, next_m_df, prev_fy_df, tgt_y, tgt_m, next_y, next_m, f_year, month_saved_dict) for cust in top_custs]

    m_ver = st.session_state["m_ed_ver"]
    with st.expander("📝 各社の「主な営業活動」「今後の予定」「売上進捗手動入力」を編集・保存する（帳票＆Excelに完全反映）", expanded=False):
        st.caption("※品番・単価・数量・金額は何度でも書き換え・削除（0または空欄化）が可能です。入力後は一番下の「💾 この月度の入力内容を保存する」を押してください。")
        current_edit_results = {}
        for c_item in cards_data:
            cn = c_item["cust_name"]
            col_title, col_rst = st.columns([3.5, 1.5])
            with col_title: st.markdown(f"##### 🏢 **{cn}**")
            with col_rst:
                if st.button(f"🔄 {cn} の進捗表を自動集計に戻す", key=f"rst_btn_{target_meeting_ym}_{cn}_{m_ver}"):
                    merge_and_save_meeting_sheet(target_meeting_ym, reset_cust=cn)
                    st.session_state["m_ed_ver"] += 1
                    st.rerun()

            ca1, ca2 = st.columns(2)
            with ca1: st.text_area("この1ヶ月の主な営業活動", value=c_item.get("activity_text", ""), key=f"inp_act_{target_meeting_ym}_{cn}_{m_ver}", height=70)
            with ca2: st.text_area("【今後の予定】", value=c_item.get("plan_text", ""), key=f"inp_pln_{target_meeting_ym}_{cn}_{m_ver}", height=70)

            st.caption("▼ 翌月売上進捗の上書き・手動修正（行を削除したい場合は品番を消すか数値を0にして保存してください）")
            edit_items_df = pd.DataFrame(c_item.get("next_rows", []))
            for c_col in ["sku", "price", "qty", "amt"]:
                if c_col not in edit_items_df.columns: edit_items_df[c_col] = "" if c_col == "sku" else 0
            edit_items_df["sku"] = edit_items_df["sku"].fillna("").astype(str)
            for n_col in ["price", "qty", "amt"]: edit_items_df[n_col] = edit_items_df[n_col].apply(clean_num).astype(int)

            edit_res = st.data_editor(
                edit_items_df[["sku", "price", "qty", "amt"]],
                column_config={
                    "sku": st.column_config.TextColumn("品番", width="medium"),
                    "price": st.column_config.NumberColumn("単価", min_value=0, step=1, format="¥%d"),
                    "qty": st.column_config.NumberColumn("数量", min_value=0, step=1, format="%d"),
                    "amt": st.column_config.NumberColumn("金額", min_value=0, step=1, format="¥%d")
                },
                num_rows="dynamic", use_container_width=True, hide_index=True, key=f"next_edit_tbl_{target_meeting_ym}_{cn}_{m_ver}"
            )
            current_edit_results[cn] = edit_res
            st.number_input("「その他」金額", value=int(c_item.get("next_other", 0)), step=1000, key=f"inp_oth_{target_meeting_ym}_{cn}_{m_ver}")
            st.markdown("---")

        if st.button("💾 この月度の入力内容を保存する", type="primary", use_container_width=True):
            month_cust_updates = {}
            for c_item in cards_data:
                cn = c_item["cust_name"]
                t_df = current_edit_results.get(cn, pd.DataFrame())
                o_key, act_k, pln_k = f"inp_oth_{target_meeting_ym}_{cn}_{m_ver}", f"inp_act_{target_meeting_ym}_{cn}_{m_ver}", f"inp_pln_{target_meeting_ym}_{cn}_{m_ver}"
                rows_to_save = []
                if isinstance(t_df, pd.DataFrame) and not t_df.empty:
                    for _, r in t_df.iterrows():
                        sku_v = str(r.get("sku", "") or "").strip()
                        if sku_v in ["None", "nan"]: sku_v = ""
                        p_val, q_val, a_val = int(clean_num(r.get("price", 0))), int(clean_num(r.get("qty", 0))), int(clean_num(r.get("amt", 0)))
                        if not sku_v and p_val == 0 and q_val == 0 and a_val == 0: continue
                        if a_val == 0 and p_val > 0 and q_val > 0: a_val = p_val * q_val
                        rows_to_save.append({"sku": sku_v, "price": p_val, "qty": q_val, "amt": a_val})
                while len(rows_to_save) < 5: rows_to_save.append({"sku": "", "price": 0, "qty": 0, "amt": 0})
                month_cust_updates[cn] = {
                    "activity": st.session_state.get(act_k, ""),
                    "plan": st.session_state.get(pln_k, ""),
                    "custom_next_rows": rows_to_save[:5],
                    "custom_next_other": int(clean_num(st.session_state.get(o_key, 0)))
                }
            merge_and_save_meeting_sheet(target_meeting_ym, cust_updates=month_cust_updates)
            st.session_state["m_ed_ver"] += 1
            st.success("✅ 入力内容をマージ保存しました！カード表示とExcel出力に反映されました。")
            time.sleep(0.4)
            st.rerun()

    st.download_button(label=f"📥 上位社 売上比較シート（{target_meeting_ym}）をExcel保存", data=generate_meeting_comparison_excel(cards_data, target_meeting_ym), file_name=f"営業会議_上位社売上比較シート_{target_meeting_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_btn_meeting_comp_v3")
    st.markdown(f"#### 📊 {tgt_y}年{tgt_m}月度 上位{len(top_custs)}社 売上比較シート（担当: {sel_staff_m}）")
    if not cards_data:
        st.info(f"{target_meeting_ym}（担当: {sel_staff_m}）の売上データがありません。")
    else:
        for idx_c in range(0, len(cards_data), 2):
            cols_card = st.columns(2)
            for sub_i in range(2):
                if idx_c + sub_i < len(cards_data):
                    with cols_card[sub_i]: st.markdown(render_meeting_card_html(cards_data[idx_c + sub_i]), unsafe_allow_html=True)
    st.stop()

# ========================================================
# ★ 📑 営業会議用：上位客先別売上実績
# ========================================================
elif view_type == '📑 営業会議用：上位客先別売上実績':
    if "tgt_ym_topcust_v3" not in st.session_state:
        st.session_state["tgt_ym_topcust_v3"] = ym_start if ym_start in desc_valid_ym else desc_valid_ym[0]

    col_m1, col_m2, col_m3 = st.columns([2.1, 1.15, 1.25])
    with col_m1:
        _tc_cur = st.session_state.get("tgt_ym_topcust_v3", desc_valid_ym[0])
        if _tc_cur not in desc_valid_ym:
            _tc_cur = desc_valid_ym[0]
        target_meeting_ym = render_month_calendar_picker(
            "📅 対象月度（期間ショートカット連動）", desc_valid_ym, _tc_cur, mode="single", key="tgt_ym_topcust_v3"
        )
        st.session_state["tgt_ym_topcust_v3"] = target_meeting_ym
    with col_m2: meeting_cust_count = st.selectbox("表示上位数", [10, 20, 30, 50, 100], index=0, key="meeting_cust_count_v3")
    with col_m3:
        staff_options_topcust = ["（すべて）"] + list(cached_staff_list)
        _tc_def_st = active_bookmark_staff if active_bookmark_staff in staff_options_topcust else "（すべて）"
        if st.session_state.get("topcust_staff_sel_v3") not in staff_options_topcust:
            st.session_state["topcust_staff_sel_v3"] = _tc_def_st
        sel_staff_tc = st.selectbox("担当者指定", staff_options_topcust, key="topcust_staff_sel_v3")

    tgt_y, tgt_m = int(target_meeting_ym[:4]), int(target_meeting_ym[5:7])
    ly_ym = f"{tgt_y - 1}年{tgt_m:02d}月"
    f_year = tgt_y if tgt_m >= 7 else tgt_y - 1
    term_start_ym, ly_term_start_ym, ly_term_end_ym = f"{f_year}年07月", f"{f_year - 1}年07月", f"{tgt_y - 1}年{tgt_m:02d}月"

    df_clean_tc = _exclude_smilekids_cust(df)
    df_scope = df_clean_tc if sel_staff_tc == "（すべて）" else df_clean_tc[df_clean_tc["担当者"] == sel_staff_tc]
    cur_m_df = df_scope[df_scope["年月"] == target_meeting_ym] if not df_scope.empty else pd.DataFrame()
    ly_m_df = df_clean_tc[df_clean_tc["年月"] == ly_ym] if not df_clean_tc.empty else pd.DataFrame()
    cur_ytd_df = df_clean_tc[(df_clean_tc["年月"] >= term_start_ym) & (df_clean_tc["年月"] <= target_meeting_ym)] if not df_clean_tc.empty else pd.DataFrame()
    ly_ytd_df = df_clean_tc[(df_clean_tc["年月"] >= ly_term_start_ym) & (df_clean_tc["年月"] <= ly_term_end_ym)] if not df_clean_tc.empty else pd.DataFrame()

    cur_cust_sales = cur_m_df.groupby("得意先名")["金額"].sum() if not cur_m_df.empty else pd.Series()
    ly_cust_sales = ly_m_df.groupby("得意先名")["金額"].sum() if not ly_m_df.empty else pd.Series()
    cur_ytd_sales = cur_ytd_df.groupby("得意先名")["金額"].sum() if not cur_ytd_df.empty else pd.Series()
    ly_ytd_sales = ly_ytd_df.groupby("得意先名")["金額"].sum() if not ly_ytd_df.empty else pd.Series()

    target_cust_list = cur_cust_sales.nlargest(meeting_cust_count).index.tolist() if not cur_cust_sales.empty else []
    m_rows, tot_cur_m, tot_ly_m, tot_cur_ytd, tot_ly_ytd = [], 0, 0, 0, 0

    for rank, cust in enumerate(target_cust_list, 1):
        s_cur, s_ly, ytd_cur, ytd_ly = int(cur_cust_sales.get(cust, 0)), int(ly_cust_sales.get(cust, 0)), int(cur_ytd_sales.get(cust, 0)), int(ly_ytd_sales.get(cust, 0))
        tot_cur_m += s_cur; tot_ly_m += s_ly; tot_cur_ytd += ytd_cur; tot_ly_ytd += ytd_ly
        m_rows.append({
            "順位": str(rank), "客先名": cust, "売上実績": s_cur, "前年実績": s_ly,
            "前年比": f"{(s_cur / s_ly * 100):.0f}%" if s_ly != 0 else "-", "増減": s_cur - s_ly,
            "今期累計実績": ytd_cur, "前期累計実績": ytd_ly,
            "累計前年比": f"{(ytd_cur / ytd_ly * 100):.0f}%" if ytd_ly != 0 else "-"
        })

    res_m_df = pd.DataFrame(m_rows)
    tot_row = pd.DataFrame([{
        "順位": "", "客先名": "合計", "売上実績": tot_cur_m, "前年実績": tot_ly_m,
        "前年比": f"{(tot_cur_m / tot_ly_m * 100):.0f}%" if tot_ly_m != 0 else "-", "増減": tot_cur_m - tot_ly_m,
        "今期累計実績": tot_cur_ytd, "前期累計実績": tot_ly_ytd,
        "累計前年比": f"{(tot_cur_ytd / tot_ly_ytd * 100):.0f}%" if tot_ly_ytd != 0 else "-"
    }])
    res_m_df_tot = pd.concat([res_m_df, tot_row], ignore_index=True)
    title_sheet = f"{tgt_m}月度上位{len(target_cust_list)}社客先別売上実績"

    st.download_button(label=f"📥 上位客先別売上実績（{target_meeting_ym}）をExcel保存", data=generate_meeting_top_cust_excel(res_m_df_tot, title_sheet), file_name=f"営業会議_{title_sheet}_{target_meeting_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_btn_top_cust_v3")
    st.markdown(f"### {title_sheet}（担当: {sel_staff_tc}）")
    render_universal_table(res_m_df_tot)
    st.stop()

# ========================================================
# ★ 📈 商品別 前年実績比較
# ========================================================
elif view_type == '📈 商品別 前年実績比較':
    st.markdown(f"#### 📈 商品別 前年実績比較（対象期間: {period_text}）")
    _cp_sort = st.radio("🔃 並び替え", ["当年売上（高い順）", "📈 増減額（アップ順）", "📉 増減額（ダウン順）", "前年売上（高い順）", "当年数量（多い順）"], horizontal=True, key="yoy_prod_sort_radio")
    cur_p = filtered.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not filtered.empty else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    ly_p = ly_filtered.groupby("商品コード", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"), 前年粗利=("粗利額", "sum")) if not ly_filtered.empty else pd.DataFrame(columns=["商品コード", "前年数量", "前年売上", "前年粗利"])
    comp_p = pd.merge(cur_p, ly_p, on="商品コード", how="outer").fillna(0)
    if not comp_p.empty:
        comp_p["商品名"] = comp_p.apply(lambda r: r["商品名"] if r["商品名"] not in [0, "0", ""] else code_to_name.get(r["商品コード"], r["商品コード"]), axis=1)
        for col_int in ["当年数量", "前年数量", "当年売上", "前年売上", "当年粗利", "前年粗利"]: comp_p[col_int] = comp_p[col_int].astype(int)
        comp_p["数量増減"] = comp_p["当年数量"] - comp_p["前年数量"]
        comp_p["増減額"] = comp_p["当年売上"] - comp_p["前年売上"]
        comp_p["前年比"] = comp_p.apply(lambda r: f"{(r['当年売上'] / r['前年売上'] * 100):.1f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)

        if _cp_sort.startswith("📈"): comp_p = comp_p.sort_values(by=["増減額", "当年売上"], ascending=[False, False])
        elif _cp_sort.startswith("📉"): comp_p = comp_p.sort_values(by=["増減額", "前年売上"], ascending=[True, False])
        elif _cp_sort.startswith("前年売上"): comp_p = comp_p.sort_values(by=["前年売上", "当年売上"], ascending=[False, False])
        elif _cp_sort.startswith("当年数量"): comp_p = comp_p.sort_values(by=["当年数量", "当年売上"], ascending=[False, False])
        else: comp_p = comp_p.sort_values(by=["当年売上", "前年売上"], ascending=[False, False])
        comp_p = comp_p.reset_index(drop=True)
        comp_p.insert(0, "順位", range(1, len(comp_p) + 1))

        tot_cy_p, tot_ly_p = int(comp_p["当年売上"].sum()), int(comp_p["前年売上"].sum())
        tot_cy_qp, tot_ly_qp = int(comp_p["当年数量"].sum()), int(comp_p["前年数量"].sum())
        tot_diff_p = tot_cy_p - tot_ly_p
        tot_yoy_p = f"{(tot_cy_p / tot_ly_p * 100):.1f}%" if tot_ly_p > 0 else "-"

        full_cp = comp_p[["順位", "商品コード", "商品名", "当年数量", "前年数量", "数量増減", "当年売上", "前年売上", "前年比", "増減額", "当年粗利"]].copy()
        show_cp = full_cp.head(int(limit_val)) if limit_val != "全件" else full_cp

        yc1, yc2 = st.columns([4.0, 1.2])
        with yc1:
            st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>全 {len(full_cp):,} 品番計:</b> 当年 <b>¥{tot_cy_p:,}</b> ({tot_cy_qp:,}個) &nbsp;|&nbsp; 前年 <b>¥{tot_ly_p:,}</b> ({tot_ly_qp:,}個) &nbsp;|&nbsp; 増減 <span style='color:{'#dc2626' if tot_diff_p < 0 else '#15803d'}; font-weight:bold;'>{tot_diff_p:+,}円</span>（前年比 <b>{tot_yoy_p}</b>）</div>", unsafe_allow_html=True)
        with yc2:
            st.download_button("📥 Excelで保存", data=generate_excel_bytes(full_cp, "商品別前年比較"), file_name=f"商品別前年比較_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_yoy_prod_xlsx")
        st.write("")
        render_universal_table(show_cp)
    else:
        st.info("該当する商品データがありません。")
    st.stop()

# ========================================================
# ★ 📊 得意先別 前年実績比較
# ========================================================
elif view_type == '📊 得意先別 前年実績比較':
    st.markdown(f"#### 📊 得意先別 前年実績比較（対象期間: {period_text}）")
    _cc_sort = st.radio("🔃 並び替え", ["当年売上（高い順）", "📈 増減額（アップ順）", "📉 増減額（ダウン順）", "前年売上（高い順）", "当年数量（多い順）"], horizontal=True, key="yoy_cust_sort_radio")
    cur_c = filtered.groupby("得意先名", as_index=False).agg(担当者=("担当者", "last"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum"), 当年数量=("数量", "sum")) if not filtered.empty else pd.DataFrame(columns=["得意先名", "担当者", "当年売上", "当年粗利", "当年数量"])
    ly_c = ly_filtered.groupby("得意先名", as_index=False).agg(担当者_前年=("担当者", "last"), 前年売上=("金額", "sum"), 前年粗利=("粗利額", "sum"), 前年数量=("数量", "sum")) if not ly_filtered.empty else pd.DataFrame(columns=["得意先名", "担当者_前年", "前年売上", "前年粗利", "前年数量"])
    comp_c = pd.merge(cur_c, ly_c, on="得意先名", how="outer").fillna(0)
    if not comp_c.empty:
        comp_c["担当者"] = comp_c.apply(lambda r: str(r["担当者"]).strip() if str(r["担当者"]).strip() not in ("", "0", "nan") else (str(r.get("担当者_前年", "")).strip() if str(r.get("担当者_前年", "")).strip() not in ("", "0", "nan") else ""), axis=1)
        for col_int in ["当年売上", "前年売上", "当年粗利", "前年粗利", "当年数量", "前年数量"]: comp_c[col_int] = comp_c[col_int].astype(int)
        comp_c["数量増減"] = comp_c["当年数量"] - comp_c["前年数量"]
        comp_c["増減額"] = comp_c["当年売上"] - comp_c["前年売上"]
        comp_c["前年比"] = comp_c.apply(lambda r: f"{(r['当年売上'] / r['前年売上'] * 100):.1f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)

        if _cc_sort.startswith("📈"): comp_c = comp_c.sort_values(by=["増減額", "当年売上"], ascending=[False, False])
        elif _cc_sort.startswith("📉"): comp_c = comp_c.sort_values(by=["増減額", "前年売上"], ascending=[True, False])
        elif _cc_sort.startswith("前年売上"): comp_c = comp_c.sort_values(by=["前年売上", "当年売上"], ascending=[False, False])
        elif _cc_sort.startswith("当年数量"): comp_c = comp_c.sort_values(by=["当年数量", "当年売上"], ascending=[False, False])
        else: comp_c = comp_c.sort_values(by=["当年売上", "前年売上"], ascending=[False, False])
        comp_c = comp_c.reset_index(drop=True)
        comp_c.insert(0, "順位", range(1, len(comp_c) + 1))

        tot_cy_c, tot_ly_c = int(comp_c["当年売上"].sum()), int(comp_c["前年売上"].sum())
        tot_cy_qc, tot_ly_qc = int(comp_c["当年数量"].sum()), int(comp_c["前年数量"].sum())
        tot_diff_c = tot_cy_c - tot_ly_c
        tot_yoy_c = f"{(tot_cy_c / tot_ly_c * 100):.1f}%" if tot_ly_c > 0 else "-"

        full_cc = comp_c[["順位", "得意先名", "担当者", "当年売上", "前年売上", "前年比", "増減額", "当年数量", "前年数量", "数量増減", "当年粗利"]].copy()
        show_cc = full_cc.head(int(limit_val)) if limit_val != "全件" else full_cc

        yc1, yc2 = st.columns([4.0, 1.2])
        with yc1:
            st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>全 {len(full_cc):,} 社計:</b> 当年 <b>¥{tot_cy_c:,}</b> ({tot_cy_qc:,}個) &nbsp;|&nbsp; 前年 <b>¥{tot_ly_c:,}</b> ({tot_ly_qc:,}個) &nbsp;|&nbsp; 増減 <span style='color:{'#dc2626' if tot_diff_c < 0 else '#15803d'}; font-weight:bold;'>{tot_diff_c:+,}円</span>（前年比 <b>{tot_yoy_c}</b>）</div>", unsafe_allow_html=True)
        with yc2:
            st.download_button("📥 Excelで保存", data=generate_excel_bytes(full_cc, "得意先別前年比較"), file_name=f"得意先別前年比較_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_yoy_cust_xlsx")
        st.write("")
        render_universal_table(show_cc)
    else:
        st.info("該当する得意先データがありません。")
    st.stop()
# ========================================================
# ★ 🚀 次回値上げ・価格改定シミュレーター（AAAa自動見積書原紙Ⅱ 第２弾 9 連動・横一列統合版）
# ========================================================
def _round_10(val):
    try:
        return int(round(float(val) / 10.0) * 10)
    except Exception:
        return 0

def _roundup_100(val):
    import math
    try:
        v = float(val)
        return int(math.ceil(v / 100.0) * 100) if v > 0 else 0
    except Exception:
        return 0

@st.cache_data(show_spinner=False, max_entries=1)
def load_price_revision_master(file_path, file_mtime):
    if not file_path or not os.path.exists(file_path):
        return pd.DataFrame()
    try:
        xls = pd.ExcelFile(file_path)
        s_name = next((s for s in xls.sheet_names if "商品一覧" in s), xls.sheet_names[0])
        raw_df = pd.read_excel(xls, sheet_name=s_name)
        rows = []
        for _, r in raw_df.iterrows():
            sku = clean_code_str(r.iloc[0]) if len(r) > 0 else ""
            if not sku:
                continue
            pname = str(r.iloc[1]).strip() if len(r) > 1 and pd.notna(r.iloc[1]) else ""
            jan = _extract_jan_13digits(r.iloc[6] if len(r) > 6 else "")
            sales_1y = int(clean_num(r.iloc[8])) if len(r) > 8 else 0
            cur_teika = r.iloc[12] if len(r) > 12 else ""
            cur_teika_num = int(clean_num(cur_teika)) if str(cur_teika).strip().lower() != "open" else 0
            cur_teika_str = "open" if str(cur_teika).strip().lower() == "open" else (str(cur_teika_num) if cur_teika_num > 0 else "-")

            cur_kumika = int(clean_num(r.iloc[14])) if len(r) > 14 else 0
            cur_jitsubai = int(clean_num(r.iloc[15])) if len(r) > 15 else 0
            cur_tsuhan = int(clean_num(r.iloc[16])) if len(r) > 16 else 0
            cost_r = int(round(clean_num(r.iloc[17]))) if len(r) > 17 else 0
            cur_min_s = round(clean_num(r.iloc[18]), 1) if len(r) > 18 else 0.0

            v_raw = r.iloc[21] if len(r) > 21 else ""
            v_str = str(v_raw).strip() if pd.notna(v_raw) else ""
            v_num = 0.0
            v_status = "価格改定(数値あり)"
            try:
                v_num = round(float(v_str), 1)
                if v_num <= 0:
                    v_status = "未設定"
            except Exception:
                v_num = 0.0
                v_status = v_str if v_str and v_str.lower() != "nan" else "未設定"

            rows.append({
                "A_機種名": sku,
                "B_商品名": pname,
                "G_JAN": jan,
                "I_直近1年販売数": sales_1y,
                "M_現定価": cur_teika_str,
                "M_現定価数値": cur_teika_num,
                "O_現組価": cur_kumika,
                "P_現実売": cur_jitsubai,
                "Q_現通販": cur_tsuhan,
                "R_原価": cost_r,
                "S_最低下代": cur_min_s,
                "V_ステータス区分": v_status,
                "V_元新下代": v_num if v_num > 0 else cur_min_s
            })
        return pd.DataFrame(rows)
    except Exception:
        return pd.DataFrame()

if view_type == '🚀 次回値上げ・価格改定シミュレーター':
    st.markdown("#### 🚀 次回値上げ・価格改定シミュレーター（『AAAa自動見積書原紙Ⅱ』連動）")

    REV_RANKS = ["新最低下代(1.0倍)", "1.05倍", "1.07倍", "1.1倍", "1.15倍", "1.2倍", "1.25倍", "1.3倍", "1.35倍", "1.4倍", "1.45倍", "1.5倍", "0.9倍", "先方単価/手動"]
    REV_RANK_MULTS = {
        "新最低下代(1.0倍)": 1.00, "1.05倍": 1.05, "1.07倍": 1.07, "1.1倍": 1.10, "1.15倍": 1.15,
        "1.2倍": 1.20, "1.25倍": 1.25, "1.3倍": 1.30, "1.35倍": 1.35, "1.4倍": 1.40,
        "1.45倍": 1.45, "1.5倍": 1.50, "0.9倍": 0.90
    }

    _sync_price_revision_master_from_gdrive(force=False)
    rev_path, rev_mtime = find_file_multidir("*自動見積書原紙*.xls*")
    if not rev_path:
        rev_path, rev_mtime = find_file_multidir("*AAAa*.xls*")

    col_up_rev, col_up_client = st.columns(2)
    with col_up_rev:
        up_rev_excel = st.file_uploader("📂 ①『AAAa自動見積書原紙Ⅱ』Excelを登録・更新（1回入れれば自動保存されます）", type=["xlsx", "xls"], key="up_rev_master_xlsx")
        if up_rev_excel:
            save_rev_p = os.path.join(GDRIVE_SYNC_DIR, "AAAa自動見積書原紙Ⅱ 第２弾 9.xlsx")
            with open(save_rev_p, "wb") as f_out:
                f_out.write(up_rev_excel.getbuffer())
            upload_file_to_gdrive(save_rev_p, "AAAa自動見積書原紙Ⅱ 第２弾 9.xlsx")
            st.cache_data.clear()
            st.success("✅ 原紙Excelを保存・同期しました！")
            st.rerun()

    rev_df = load_price_revision_master(rev_path, rev_mtime)
    if rev_df.empty:
        st.warning("⚠️ 『AAAa自動見積書原紙Ⅱ 第２弾 9.xlsx』がまだ検出されていません。上の①の枠にドラッグ＆ドロップするか、Googleドライブの「売上ダッシュボード」フォルダに入れてください。")
        st.stop()

    # 得意先（登録会社）選択 ＆ グループ連番・加盟店コード連動
    grp_comp_list = ["（会社を選択しない・原紙の最低下代を表示）"] + [k for k in member_group_master_dict.keys() if not re.search(r'^\s*$', str(k))]
    c_comp1, c_comp2, c_comp3, c_comp4 = st.columns([2.2, 0.9, 0.9, 1.2])
    with c_comp1:
        sel_rev_comp = st.selectbox("🏢 対象の登録会社を選択（選択すると現在の自社登録単価を呼び出します）", grp_comp_list, index=0, key="rev_comp_sel")
    grp_info_rev = lookup_group_info_by_comp(sel_rev_comp, member_group_master_dict) if sel_rev_comp != grp_comp_list[0] else {"group_no": "", "member_code": ""}
    with c_comp2:
        rev_grp_no = st.text_input("F列：グループ連番", value=grp_info_rev.get("group_no", ""), key=f"rev_gno_{sel_rev_comp}")
    with c_comp3:
        rev_mem_cd = st.text_input("G列：加盟店コード", value=grp_info_rev.get("member_code", ""), key=f"rev_mcd_{sel_rev_comp}")
    with c_comp4:
        show_extra_cols = st.checkbox("📋 I・M・O・P・Q列（販売数/現定価/現組価/現実売/現通販）も表示", value=False)

    # 先方（相手会社）の単価データExcel取込（商品番号・JAN・価格・加盟店コード）
    client_jan_price_map = {}
    client_sku_price_map = {}
    client_mem_cd_detected = ""
    with col_up_client:
        up_client_excel = st.file_uploader("📥 ② 相手会社の単価データExcelを取込（商品番号・JAN・価格・加盟店コード ➔ 販売価格＆現在単価へ反映）", type=["xlsx", "xls", "csv"], key="up_client_price_file")
        if up_client_excel:
            try:
                if up_client_excel.name.lower().endswith(".csv"):
                    c_df = pd.read_csv(up_client_excel, encoding="cp932", encoding_errors="replace")
                else:
                    c_df = pd.read_excel(up_client_excel)
                col_jan_c = next((c for c in c_df.columns if any(k in str(c).upper() for k in ["JAN", "ＪＡＮ", "カタログ"])), None)
                col_sku_c = next((c for c in c_df.columns if any(k in str(c).upper() for k in ["商品番号", "商品コード", "品番", "機種", "SKU"])), None)
                col_prc_c = next((c for c in c_df.columns if any(k in str(c) for k in ["価格", "単価", "下代", "売価", "納入"])), None)
                col_mcd_c = next((c for c in c_df.columns if any(k in str(c) for k in ["加盟店", "コード", "取引先"])), None)

                for _, r_c in c_df.iterrows():
                    p_val = clean_num(r_c[col_prc_c]) if col_prc_c else 0
                    if p_val <= 0:
                        continue
                    if col_jan_c and pd.notna(r_c[col_jan_c]):
                        j_s = _extract_jan_13digits(r_c[col_jan_c])
                        if j_s:
                            client_jan_price_map[j_s] = p_val
                    if col_sku_c and pd.notna(r_c[col_sku_c]):
                        s_s = clean_code_str(r_c[col_sku_c])
                        if s_s:
                            client_sku_price_map[s_s] = p_val
                    if col_mcd_c and pd.notna(r_c[col_mcd_c]) and not client_mem_cd_detected:
                        client_mem_cd_detected = clean_code_str(r_c[col_mcd_c])
                if client_mem_cd_detected and not rev_mem_cd:
                    rev_mem_cd = client_mem_cd_detected
                st.success(f"✅ 先方単価データ取込完了：JAN照合 {len(client_jan_price_map)}件 / 品番照合 {len(client_sku_price_map)}件（「販売価格」と「S:現最低下代」に反映しました）")
            except Exception as e:
                st.error(f"先方データ読込エラー: {e}")

    # フィルター＆ランク一括設定バー
    f_c1, f_c2, f_c3 = st.columns([1.7, 1.9, 1.4])
    all_v_statuses = sorted(rev_df["V_ステータス区分"].unique().tolist())
    with f_c1:
        v_filter_mode = st.radio(
            "🎯 V列（値上げ区分）フィルター",
            ["💰 価格改定対象（V列に数値あり）のみ", "📌 価格以外のステータス（見送り・廃番・据置等）のみ", "📋 すべて表示"],
            horizontal=False,
            key="rev_v_filter_mode"
        )
    with f_c2:
        if v_filter_mode.startswith("📌"):
            non_num_statuses = [s for s in all_v_statuses if s != "価格改定(数値あり)"]
            sel_v_sub = st.multiselect("🔍 絞り込むV列ステータス（複数選択可）", non_num_statuses, default=non_num_statuses)
        else:
            sel_v_sub = all_v_statuses
        kw_rev_sku = st.text_input("🔍 商品番号（A列）・商品名（B列）・JANで検索（カンマ・スペース区切りで複数指定可）", placeholder="例: ARO-4101, ABA-507, ABO-2907...")
    with f_c3:
        only_client_matched = st.checkbox("📥 取込した相手会社の単価データにある商品だけ表示", value=bool(client_jan_price_map or client_sku_price_map))

    # セッションステート管理（横一列テーブルのリアルタイム再計算用）
    client_sig = f"{len(client_jan_price_map)}_{len(client_sku_price_map)}"
    filter_sig = f"{sel_rev_comp}|{v_filter_mode}|{'_'.join(sel_v_sub)}|{kw_rev_sku.strip()}|{only_client_matched}|{client_sig}"
    if st.session_state.get("_rev_filter_sig") != filter_sig or "rev_table_rows" not in st.session_state:
        st.session_state["_rev_filter_sig"] = filter_sig
        st.session_state["rev_editor_ver"] = st.session_state.get("rev_editor_ver", 0) + 1

        work_rev = rev_df.copy()
        if v_filter_mode.startswith("💰"):
            work_rev = work_rev[work_rev["V_ステータス区分"] == "価格改定(数値あり)"]
        elif v_filter_mode.startswith("📌"):
            work_rev = work_rev[work_rev["V_ステータス区分"].isin(sel_v_sub)]

        if kw_rev_sku.strip():
            kws = [k.strip().upper() for k in re.split(r'[,\s、]+', kw_rev_sku.strip()) if k.strip()]
            if kws:
                work_rev = work_rev[work_rev.apply(lambda r: any(k in str(r["A_機種名"]).upper() or k in str(r["B_商品名"]).upper() or k in str(r["G_JAN"]) for k in kws), axis=1)]

        norm_rev_comp = re.sub(r'[\s\u3000\xa0]+', '', sel_rev_comp) if sel_rev_comp != grp_comp_list[0] else ""
        init_rows = []
        for _, r in work_rev.iterrows():
            sku = r["A_機種名"]
            jan = str(r["G_JAN"]).strip() or str(jan_master_dict.get(sku, "")).strip()

            our_reg_price = float(r["S_最低下代"])
            if sel_rev_comp != grp_comp_list[0]:
                if (sel_rev_comp, sku) in member_cust_sku_map:
                    our_reg_price = float(member_cust_sku_map[(sel_rev_comp, sku)])
                elif (norm_rev_comp, sku) in member_cust_sku_map:
                    our_reg_price = float(member_cust_sku_map[(norm_rev_comp, sku)])

            client_price = None
            if jan and jan in client_jan_price_map:
                client_price = float(client_jan_price_map[jan])
            elif sku in client_sku_price_map:
                client_price = float(client_sku_price_map[sku])

            if only_client_matched and client_price is None:
                continue

            price_diff_note = "自社基準"
            effective_s_price = our_reg_price
            v_new_base = float(r["V_元新下代"])

            if client_price is not None and client_price > 0:
                if abs(client_price - our_reg_price) >= 0.5:
                    price_diff_note = f"⚠️先方合わせ(自社:{int(our_reg_price)}→先方:{int(client_price)})"
                else:
                    price_diff_note = "✅先方一致"
                effective_s_price = client_price
                # 先方データ取込時は「販売価格」にも初期値として先方単価をセット
                init_rank = "先方単価/手動"
                init_sell_price = round(client_price, 1)
            else:
                init_rank = "新最低下代(1.0倍)"
                init_sell_price = round(v_new_base, 1)

            cost_r = int(r["R_原価"]) if int(r["R_原価"]) > 0 else int(cost_master_dict.get(sku, 0))

            init_rows.append({
                "選択": False,  # ★ご要望通り初期状態はチェックOFF
                "A_機種名": sku,
                "B_商品名": r["B_商品名"],
                "JANコード": jan,
                "V区分": r["V_ステータス区分"],
                "単価照合": price_diff_note,
                "I_販売数": int(r["I_直近1年販売数"]),
                "M_現定価": r["M_現定価"],
                "M_現定価数値": int(r["M_現定価数値"]),
                "O_現組価": int(r["O_現組価"]),
                "P_現実売": int(r["P_現実売"]),
                "Q_現通販": int(r["Q_現通販"]),
                "R_原価": cost_r,
                "S_現在単価": effective_s_price,
                "V_新最低下代": v_new_base,
                "適用ランク": init_rank,
                "販売価格": init_sell_price
            })
        st.session_state["rev_table_rows"] = init_rows

    if not st.session_state["rev_table_rows"]:
        st.info("条件に一致する商品がありません。フィルター条件を変更してください。")
        st.stop()

    # 一括操作バー（ランク一括変更・全選択・全解除）
    def _apply_bulk_rank_to_rev():
        target_rk = st.session_state.get("rev_bulk_rank_sel", "新最低下代(1.0倍)")
        mult = REV_RANK_MULTS.get(target_rk)
        for row_item in st.session_state["rev_table_rows"]:
            row_item["適用ランク"] = target_rk
            if mult is not None:
                v_base = float(clean_num(row_item["V_新最低下代"]))
                row_item["販売価格"] = float(int(round(v_base * mult))) if mult != 1.0 else round(v_base, 1)
        st.session_state["rev_editor_ver"] = st.session_state.get("rev_editor_ver", 0) + 1

    b_bar1, b_bar2, b_bar3, b_bar4 = st.columns([2.2, 1.0, 1.0, 2.5])
    with b_bar1:
        st.selectbox(
            "🏷️ ランク設定を一括変更（『V:新最低下代 × ランク倍率』で販売価格を一括更新）",
            REV_RANKS,
            index=0,
            key="rev_bulk_rank_sel",
            on_change=_apply_bulk_rank_to_rev
        )
    with b_bar2:
        st.write("")
        if st.button("☑️ 表示商品を全選択", use_container_width=True):
            for r_it in st.session_state["rev_table_rows"]:
                r_it["選択"] = True
            st.session_state["rev_editor_ver"] += 1
            st.rerun()
    with b_bar3:
        st.write("")
        if st.button("⬜ チェックを全解除", use_container_width=True):
            for r_it in st.session_state["rev_table_rows"]:
                r_it["選択"] = False
            st.session_state["rev_editor_ver"] += 1
            st.rerun()
    with b_bar4:
        st.write("")
        st.caption("💡 表の **「販売価格」** を手動入力するか **「適用ランク」** を選ぶと、同じ行の右側の **W〜AB列** が即座に連動計算されます。")

    # 横一列の表示用データフレーム構築（W, X, Y, Z, AA, AB を計算して同じ表に並べる）
    display_rows = []
    for r_it in st.session_state["rev_table_rows"]:
        r_cost = float(clean_num(r_it["R_原価"]))
        s_cur = float(clean_num(r_it["S_現在単価"]))
        v_min = float(clean_num(r_it["V_新最低下代"]))
        sell_p = float(clean_num(r_it["販売価格"]))
        m_num = int(clean_num(r_it["M_現定価数値"]))

        t_cur = round(s_cur - r_cost, 1)
        u_cur_pct = (t_cur / s_cur * 100.0) if s_cur > 0 else 0.0

        # ★「販売価格」を基準に W（値上率）・X（値上げ後利益率）・Y（新組価）・Z（新実売）・AA（新通販）・AB（新定価）をリアルタイム計算
        w_rate = (sell_p / s_cur) if (sell_p > 0 and s_cur > 0) else 0.0
        new_profit = round(sell_p - r_cost, 1) if sell_p > 0 else 0.0
        x_margin_pct = ((sell_p - r_cost) / sell_p * 100.0) if sell_p > 0 else 0.0
        y_kumika = _round_10(sell_p / 0.43) if sell_p > 0 else 0
        z_jitsubai = _round_10(sell_p / 0.45) if sell_p > 0 else 0
        aa_tsuhan = _round_10(sell_p / 0.40) if sell_p > 0 else 0
        ab_teika = _roundup_100(w_rate * m_num) if (w_rate > 0 and m_num > 0) else 0

        d_row = {
            "選択": bool(r_it["選択"]),
            "A_機種名": r_it["A_機種名"],
            "B_商品名": r_it["B_商品名"],
            "JANコード": r_it["JANコード"],
            "V区分": r_it["V区分"],
            "単価照合": r_it["単価照合"],
        }
        if show_extra_cols:
            d_row.update({
                "I_販売数": int(r_it["I_販売数"]),
                "M_現定価": r_it["M_現定価"],
                "O_現組価": int(r_it["O_現組価"]),
                "P_現実売": int(r_it["P_現実売"]),
                "Q_現通販": int(r_it["Q_現通販"]),
            })
        d_row.update({
            "R_原価": int(r_cost),
            "S_現在単価": s_cur,
            "T_現利益額": t_cur,
            "U_現利益率": f"{u_cur_pct:.1f}%",
            "V_新最低下代": v_min,
            "適用ランク": r_it["適用ランク"],
            "販売価格": sell_p,
            "新利益額": new_profit,
            "W_値上率": f"{w_rate*100:.1f}% ({w_rate:.2f}倍)" if w_rate > 0 else "-",
            "X_値上後利益率": f"{x_margin_pct:.1f}%" if sell_p > 0 else "-",
            "Y_新組価": y_kumika,
            "Z_新実売": z_jitsubai,
            "AA_新通販": aa_tsuhan,
            "AB_新定価": str(ab_teika) if ab_teika > 0 else str(r_it["M_現定価"])
        })
        display_rows.append(d_row)

    disp_df = pd.DataFrame(display_rows)

    # 横一列の統合 data_editor
    edited_df = st.data_editor(
        disp_df,
        column_config={
            "選択": st.column_config.CheckboxColumn("出力対象", default=False, width="small"),
            "A_機種名": st.column_config.TextColumn("A:機種名", disabled=True, width="small"),
            "B_商品名": st.column_config.TextColumn("B:商品名", disabled=True, width="medium"),
            "JANコード": st.column_config.TextColumn("G:JAN", disabled=True, width="medium"),
            "V区分": st.column_config.TextColumn("V列区分", disabled=True, width="small"),
            "単価照合": st.column_config.TextColumn("先方照合", disabled=True, width="small"),
            "I_販売数": st.column_config.NumberColumn("I:販売数", disabled=True, format="%d", width="small"),
            "M_現定価": st.column_config.TextColumn("M:現定価", disabled=True, width="small"),
            "O_現組価": st.column_config.NumberColumn("O:現組価", disabled=True, format="¥%d", width="small"),
            "P_現実売": st.column_config.NumberColumn("P:現実売", disabled=True, format="¥%d", width="small"),
            "Q_現通販": st.column_config.NumberColumn("Q:現通販", disabled=True, format="¥%d", width="small"),
            "R_原価": st.column_config.NumberColumn("R:原価", format="¥%d", width="small"),
            "S_現在単価": st.column_config.NumberColumn("S:ロット単価", format="¥%.1f", width="small"),
            "T_現利益額": st.column_config.NumberColumn("T:利益額", disabled=True, format="¥%.1f", width="small"),
            "U_現利益率": st.column_config.TextColumn("U:利益率", disabled=True, width="small"),
            "V_新最低下代": st.column_config.NumberColumn("V:新最低下代", min_value=0.0, step=1.0, format="¥%.1f", width="small"),
            "適用ランク": st.column_config.SelectboxColumn("🏷️ ランク(▼)", options=REV_RANKS, width="medium"),
            "販売価格": st.column_config.NumberColumn("✏️ 販売価格", min_value=0.0, step=1.0, format="¥%.1f", width="medium"),
            "新利益額": st.column_config.NumberColumn("新利益額", disabled=True, format="¥%.1f", width="small"),
            "W_値上率": st.column_config.TextColumn("W:値上率", disabled=True, width="small"),
            "X_値上後利益率": st.column_config.TextColumn("X:値上後利益率", disabled=True, width="small"),
            "Y_新組価": st.column_config.NumberColumn("Y:新組価(0.43)", disabled=True, format="¥%d", width="small"),
            "Z_新実売": st.column_config.NumberColumn("Z:新実売(0.45)", disabled=True, format="¥%d", width="small"),
            "AA_新通販": st.column_config.NumberColumn("AA:新通販(0.4)", disabled=True, format="¥%d", width="small"),
            "AB_新定価": st.column_config.TextColumn("AB:新定価", disabled=True, width="small")
        },
        use_container_width=True,
        hide_index=True,
        height=min(620, 75 + len(disp_df) * 36),
        key=f"rev_unified_editor_{st.session_state.get('rev_editor_ver', 0)}"
    )

    # 編集内容の検知とリアルタイム連動（ランク変更時は 新最低下代×ランク倍率、販売価格の手動変更時はそのまま反映）
    needs_rev_rerun = False
    for idx, r_ed in edited_df.iterrows():
        prev = st.session_state["rev_table_rows"][idx]
        new_sel = bool(r_ed["選択"])
        new_r_cost = int(clean_num(r_ed["R_原価"]))
        new_s_cur = float(clean_num(r_ed["S_現在単価"]))
        new_v_min = float(clean_num(r_ed["V_新最低下代"]))
        new_rank = str(r_ed["適用ランク"])
        new_sell_p = float(clean_num(r_ed["販売価格"]))

        if new_sel != prev["選択"]:
            prev["選択"] = new_sel

        # 1) 適用ランクが変更された場合 ➔ V:新最低下代 × ランク倍率 で販売価格を自動更新
        if new_rank != prev["適用ランク"]:
            prev["適用ランク"] = new_rank
            mult = REV_RANK_MULTS.get(new_rank)
            if mult is not None:
                prev["販売価格"] = float(int(round(new_v_min * mult))) if mult != 1.0 else round(new_v_min, 1)
            needs_rev_rerun = True
        # 2) V:新最低下代が変更された場合 ➔ 現在のランク倍率を掛けて販売価格も連動更新
        elif abs(new_v_min - prev["V_新最低下代"]) > 0.01:
            prev["V_新最低下代"] = new_v_min
            mult = REV_RANK_MULTS.get(new_rank)
            if mult is not None:
                prev["販売価格"] = float(int(round(new_v_min * mult))) if mult != 1.0 else round(new_v_min, 1)
            needs_rev_rerun = True
        # 3) 販売価格が直接手動で書き換えられた場合 ➔ ランク表示を「先方単価/手動」にして販売価格を反映
        elif abs(new_sell_p - prev["販売価格"]) > 0.01:
            prev["販売価格"] = new_sell_p
            prev["適用ランク"] = "先方単価/手動"
            needs_rev_rerun = True

        if new_r_cost != prev["R_原価"] or abs(new_s_cur - prev["S_現在単価"]) > 0.01:
            prev["R_原価"] = new_r_cost
            prev["S_現在単価"] = new_s_cur
            needs_rev_rerun = True

    if needs_rev_rerun:
        st.session_state["rev_editor_ver"] += 1
        st.rerun()

    # チェックされた商品の集計と出力ボタン
    checked_df = edited_df[edited_df["選択"]].copy()
    st.markdown(f"""
    <div class="total-card" style="margin-top:8px;">
        <b>表示件数:</b> {len(edited_df):,} 品目 &nbsp;|&nbsp;
        <b>☑️ 出力対象チェック数:</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">{len(checked_df):,} 品目</span>
        <span style="font-size:12px; color:#475569;">（※左端の「出力対象」にチェックを入れた商品だけがCSV・Excel・見積書に出力されます）</span>
    </div>
    """, unsafe_allow_html=True)

    if not checked_df.empty:
        lot_items_for_csv = [
            {
                "商品コード": r["A_機種名"],
                "商品名": r["B_商品名"],
                "登録区分": "更新 (u)",
                "登録単価": int(round(clean_num(r["販売価格"])))
            }
            for _, r in checked_df.iterrows() if clean_num(r["販売価格"]) > 0
        ]
        dl_b1, dl_b2, dl_b3 = st.columns(3)
        with dl_b1:
            st.download_button(
                label=f"🏷️ ① チェックした {len(lot_items_for_csv)}件 を item_class_lotmember.csv 出力",
                data=create_lotmember_csv_bytes(lot_items_for_csv, rev_grp_no, rev_mem_cd, lotmember_sku_meta_dict, default_ctrl="u"),
                file_name="item_class_lotmember.csv",
                mime="text/csv",
                type="primary",
                use_container_width=True
            )
        with dl_b2:
            comp_prefix = sel_rev_comp if sel_rev_comp != grp_comp_list[0] else "価格改定一覧"
            st.download_button(
                label=f"📥 ② チェックした {len(checked_df)}件 の価格改定表（Excel）をDL",
                data=generate_excel_bytes(checked_df.drop(columns=["選択"]), "価格改定見積一覧"),
                file_name=f"価格改定見積表_{comp_prefix}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with dl_b3:
            if st.button(f"💾 ③ チェックした {len(checked_df)}件 を簡易見積シミュレーターへ送る（PDF/角印Excel/保存）", use_container_width=True):
                est_staff_cur = st.session_state.get("est_staff_selector_box_v3", "水原")
                k_items_target = f"quotation_items_{est_staff_cur}"
                k_ver_target = f"editor_version_{est_staff_cur}"
                transferred_items = []
                for _, r in checked_df.iterrows():
                    sell_p_int = int(round(clean_num(r["販売価格"])))
                    r_c = int(clean_num(r["R_原価"]))
                    if sell_p_int <= 0:
                        continue
                    transferred_items.append({
                        "選択": False,
                        "商品コード": r["A_機種名"],
                        "商品名": r["B_商品名"],
                        "JANコード": r["JANコード"],
                        "最低下代": int(round(clean_num(r["V_新最低下代"]))),
                        "適用ランク": r["適用ランク"],
                        "数量": 1,
                        "見積単価": sell_p_int,
                        "合計金額": sell_p_int,
                        "単価原価": r_c,
                        "粗利額": sell_p_int - r_c,
                        "粗利率": f"{((sell_p_int - r_c) / sell_p_int * 100):.1f}%" if sell_p_int > 0 else "-"
                    })
                st.session_state[k_items_target] = transferred_items
                st.session_state[k_ver_target] = st.session_state.get(k_ver_target, 0) + 1
                if sel_rev_comp != grp_comp_list[0]:
                    st.session_state[f"in_cust_comp_{est_staff_cur}"] = sel_rev_comp
                    st.session_state[f"sel_cust_choice_{est_staff_cur}"] = sel_rev_comp
                st.success("✅ 簡易見積＆利益シミュレーターに選択した明細をセットしました！表示モードを『🧮 簡易見積＆利益シミュレーター』に切り替えると、角印付きExcel・PDF見積書の出力と保存が行えます。")
    st.stop()
# ========================================================
# ★ ⚡ 楽楽B2B（スマレジEC・B2B）API連携 ＆ リアルタイム受注・見込み売上速報
# ========================================================
import urllib.request
import urllib.parse

def _safe_st_secret_get(key, default=""):
    try:
        return st.secrets.get(key, default)
    except Exception:
        return default

B2B_DOMAIN = "https://smilekidsb2b.com"
B2B_CLIENT_ID = _safe_st_secret_get("b2b_client_id", "8d73234fec0c1e1a6e61feb41510c09d425e7ea4")
B2B_CLIENT_SECRET = _safe_st_secret_get("b2b_client_secret", "74b520b84e782458cf7c114188adbe87af287405")
B2B_REDIRECT_URI = "https://localhost:8501"
B2B_TOKEN_FILE = os.path.join(GDRIVE_SYNC_DIR, "b2b_oauth_token.json")
LOCAL_B2B_TOKEN_FILE = os.path.join(BASE_DIR, "b2b_oauth_token.json")

def _extract_token_dict(raw_obj):
    if not isinstance(raw_obj, dict):
        return {}
    # {"access_token": ...} または {"data": {"access_token": ...}} どちらにも対応
    d = dict(raw_obj.get("data")) if isinstance(raw_obj.get("data"), dict) else dict(raw_obj)
    acc = str(d.get("access_token", "") or "").strip()
    if acc:
        d["access_token"] = acc
        return d
    return {}

def load_b2b_token_info():
    # 0) まず st.secrets に直接設定されたトークンがあれば最優先で使用（再起動・スリープでも100%消えない）
    secret_acc = str(_safe_st_secret_get("b2b_access_token", "") or "").strip()
    secret_ref = str(_safe_st_secret_get("b2b_refresh_token", "") or "").strip()

    loaded_candidates = []
    for p in [B2B_TOKEN_FILE, LOCAL_B2B_TOKEN_FILE, os.path.join(BASE_SHARE, "b2b_oauth_token.json")]:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    d = _extract_token_dict(json.load(f))
                if d:
                    loaded_candidates.append(d)
            except Exception:
                pass

    # ローカルに無ければGoogleドライブから直接取得して復元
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
                        for p in [B2B_TOKEN_FILE, LOCAL_B2B_TOKEN_FILE]:
                            try:
                                os.makedirs(os.path.dirname(p), exist_ok=True)
                                with open(p, "w", encoding="utf-8") as f_out:
                                    json.dump(d, f_out, ensure_ascii=False, indent=2)
                            except Exception:
                                pass
            except Exception:
                pass

    if loaded_candidates:
        # saved_at が一番新しいものを採用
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
            "saved_at": time.time()
        }

    return {}

def save_b2b_token_info(t_dict):
    clean_d = _extract_token_dict(t_dict)
    if not clean_d:
        return
    prev_info = {}
    for p in [B2B_TOKEN_FILE, LOCAL_B2B_TOKEN_FILE]:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f_old:
                    prev_info = _extract_token_dict(json.load(f_old))
                if prev_info:
                    break
            except Exception:
                pass
    # 新しいレスポンスに refresh_token が含まれない場合は過去の refresh_token を引き継ぐ
    if not clean_d.get("refresh_token") and prev_info.get("refresh_token"):
        clean_d["refresh_token"] = prev_info["refresh_token"]
    clean_d["saved_at"] = time.time()
    if not clean_d.get("expires_in"):
        clean_d["expires_in"] = 8640000

    for p in [B2B_TOKEN_FILE, LOCAL_B2B_TOKEN_FILE]:
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            with open(p, "w", encoding="utf-8") as f:
                json.dump(clean_d, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    upload_file_to_gdrive(LOCAL_B2B_TOKEN_FILE, "b2b_oauth_token.json")

def exchange_b2b_code_for_token(raw_code_or_url):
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
        "redirect_uri": B2B_REDIRECT_URI
    }).encode("utf-8")
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Content-Type": "application/x-www-form-urlencoded"
    }
    req = urllib.request.Request(token_url, data=params, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            res_body = resp.read().decode("utf-8", errors="replace")
            res_json = json.loads(res_body)
            d_tok = _extract_token_dict(res_json)
            if d_tok:
                save_b2b_token_info(d_tok)
                return True, d_tok
            return False, res_json
    except urllib.error.HTTPError as e:
        err_body = ""
        try:
            err_body = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        return False, f"HTTP {e.code} 応答本文: {err_body[:400]}"

def refresh_b2b_access_token_with_status(refresh_tok):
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
                "refresh_token": refresh_tok
            }).encode("utf-8")
            req = urllib.request.Request(token_url, data=params, method="POST")
            with urllib.request.urlopen(req, timeout=15) as resp:
                res_json = json.loads(resp.read().decode("utf-8", errors="replace"))
                d_tok = _extract_token_dict(res_json)
                if d_tok:
                    if not d_tok.get("refresh_token"):
                        d_tok["refresh_token"] = refresh_tok
                    save_b2b_token_info(d_tok)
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

def get_valid_b2b_access_token():
    t_info = load_b2b_token_info()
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

    # 有効期限の1日前を切ったら自動更新を試行
    if ref_tok and expires_in >= 3600 and (time.time() - saved_at) > (expires_in - 86400):
        new_tok, reason_msg = refresh_b2b_access_token_with_status(ref_tok)
        if new_tok:
            st.session_state["_b2b_token_notice"] = "🔄 アクセストークンの有効期限が近づいていたため、新しいトークンへ自動更新しました。"
            st.session_state["_b2b_needs_reauth"] = False
            return new_tok
        st.session_state["_b2b_token_notice"] = f"⏳ {reason_msg}"
        st.session_state["_b2b_needs_reauth"] = True

    st.session_state["_b2b_needs_reauth"] = False
    return acc_tok

B2B_ORDERS_CACHE_FILE = os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json")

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
                "product_price_notax": dt.get("product_price_notax", dt.get("product_price", 0)),
                "plg_raku2_stock_price": dt.get("plg_raku2_stock_price") or 0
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
        "subtotal": od.get("subtotal", 0),
        "tax": od.get("tax", 0),
        "discount": od.get("discount", 0),
        "details": slim_details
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

def _sync_b2b_cache_from_source(force_drive=False, min_check_interval=60):
    """Googleドライブ(最新順)またはローカルGドライブに新しい b2b_orders_cache.json があれば自動取得する"""
    # 1) 社内PC（Gドライブ直結環境）では共有フォルダ側が新しければ直接反映
    local_share_b2b = os.path.join(BASE_SHARE, "b2b_orders_cache.json")
    if os.path.exists(local_share_b2b):
        try:
            if (not os.path.exists(B2B_ORDERS_CACHE_FILE)) or (os.path.getmtime(local_share_b2b) > os.path.getmtime(B2B_ORDERS_CACHE_FILE)):
                tmp_p = B2B_ORDERS_CACHE_FILE + f".{os.getpid()}.tmp"
                with open(local_share_b2b, "rb") as f_in, open(tmp_p, "wb") as f_out:
                    f_out.write(f_in.read())
                os.replace(tmp_p, B2B_ORDERS_CACHE_FILE)
                return True
        except Exception:
            pass
        return False

    # 2) Streamlit Cloud環境：スタッフモードは手動更新時（または初回未取得時）のみ同期
    if IS_STAFF_ROLE and (not force_drive) and os.path.exists(B2B_ORDERS_CACHE_FILE):
        return False
    now_ts = time.time()
    last_chk = float(st.session_state.get("_b2b_drive_check_ts", 0.0))
    need_chk = force_drive or (not os.path.exists(B2B_ORDERS_CACHE_FILE)) or ((now_ts - last_chk) >= min_check_interval)
    if not need_chk:
        return False

    st.session_state["_b2b_drive_check_ts"] = now_ts
    mtime_marker_file = B2B_ORDERS_CACHE_FILE + ".drive_mtime"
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
            includeItemsFromAllDrives=True
        ).execute().get("files", [])
        if not res:
            return False
        latest_item = res[0]
        drive_mtime = str(latest_item.get("modifiedTime", "") or "")
        if force_drive or (not os.path.exists(B2B_ORDERS_CACHE_FILE)) or (drive_mtime and drive_mtime != saved_drive_mtime):
            req = service.files().get_media(fileId=latest_item["id"], supportsAllDrives=True)
            fh = io.BytesIO()
            dl = MediaIoBaseDownload(fh, req)
            done = False
            while not done:
                _, done = dl.next_chunk()
            raw_bytes = fh.getvalue()
            if raw_bytes:
                tmp_p = B2B_ORDERS_CACHE_FILE + f".{os.getpid()}.tmp"
                with open(tmp_p, "wb") as f_out:
                    f_out.write(raw_bytes)
                os.replace(tmp_p, B2B_ORDERS_CACHE_FILE)
                try:
                    with open(mtime_marker_file, "w", encoding="utf-8") as fm:
                        fm.write(drive_mtime)
                except Exception:
                    pass
                return True
    except Exception:
        pass
    return False

def _load_b2b_orders_disk_cache(check_drive=True, force_drive=False):
    if check_drive or force_drive or (not os.path.exists(B2B_ORDERS_CACHE_FILE)):
        _sync_b2b_cache_from_source(force_drive=force_drive, min_check_interval=60)
    if os.path.exists(B2B_ORDERS_CACHE_FILE):
        try:
            mt = os.path.getmtime(B2B_ORDERS_CACHE_FILE)
            sz = os.path.getsize(B2B_ORDERS_CACHE_FILE)
            return _parse_b2b_orders_json_cached(B2B_ORDERS_CACHE_FILE, mt, sz)
        except Exception:
            pass
    return {"orders_map": {}, "updated_at": ""}

def _now_jst():
    return datetime.utcnow() + timedelta(hours=9)

def _save_b2b_orders_disk_cache(orders_map, sync_to_drive=False):
    import gc
    now_str = _now_jst().strftime("%Y/%m/%d %H:%M:%S")
    slim_map = {k: _slim_b2b_order(v) for k, v in orders_map.items()}
    payload = {"orders_map": slim_map, "updated_at": now_str}
    try:
        with open(B2B_ORDERS_CACHE_FILE, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        if sync_to_drive:
            upload_file_to_gdrive(B2B_ORDERS_CACHE_FILE, "b2b_orders_cache.json")
    except Exception:
        pass
    gc.collect()
    return now_str

def fetch_b2b_orders_into_cache(date_from_str, date_to_str, access_token, max_pages=45, silent=False, commit_from_str=None):
    if not access_token:
        return [], "アクセストークンが未設定です", ""
    cache_data = _load_b2b_orders_disk_cache()
    orders_map = cache_data.get("orders_map", {})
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
            with urllib.request.urlopen(req, timeout=25) as resp:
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
            up_str = _save_b2b_orders_disk_cache(orders_map, sync_to_drive=False)
            if e.code == 401:
                return list(orders_map.values()), f"AUTH_EXPIRED (401): {err_body}", up_str
            return list(orders_map.values()), f"HTTP {e.code} 拒否エラー: {err_body}", up_str
        except Exception as e:
            if prog_bar is not None:
                prog_bar.empty()
            up_str = _save_b2b_orders_disk_cache(orders_map, sync_to_drive=False)
            return list(orders_map.values()), f"API通信を確認できませんでした（{str(e)}）。", up_str

    # ステップ2：過去受注→当月出荷分の6件の取りこぼしを防ぐため、直近の期間から逆順（①15日前〜前日 ➔ ②35日前〜16日前 ➔ ③75日前〜36日前）で細かく区切って確実に全件スキャン！
    if commit_from_str and not silent:
        base_dt = pd.to_datetime(date_from_str)
        windows = [
            ((base_dt - pd.Timedelta(days=15)).strftime("%Y-%m-%d"), (base_dt - pd.Timedelta(days=1)).strftime("%Y-%m-%d"), 30),
            ((base_dt - pd.Timedelta(days=35)).strftime("%Y-%m-%d"), (base_dt - pd.Timedelta(days=16)).strftime("%Y-%m-%d"), 30),
            ((base_dt - pd.Timedelta(days=75)).strftime("%Y-%m-%d"), (base_dt - pd.Timedelta(days=36)).strftime("%Y-%m-%d"), 30),
        ]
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
                try:
                    with urllib.request.urlopen(req_p, timeout=20) as resp_p:
                        d_p = json.loads(resp_p.read().decode("utf-8", errors="replace"))
                    batch_p = d_p.get("orders", [])
                    if not batch_p:
                        break
                    for od_p in batch_p:
                        slim_p = _slim_b2b_order(od_p)
                        oid_p = slim_p.get("serial_order_id", "")
                        c_dt_p = slim_p.get("commit_date", "")[:10]
                        if oid_p and ((c_dt_p and c_dt_p >= commit_from_str) or not c_dt_p or c_dt_p.startswith("0000")):
                            orders_map[oid_p] = slim_p
                    if prog_bar is not None:
                        prog_bar.progress(min(1.0, (page_p + 1) / w_max_p), text=f"過去受注({w_from}〜{w_to})の当月出荷分を照合中... ({len(orders_map):,} 件)")
                    if len(batch_p) < limit:
                        break
                    offset_p += limit
                except Exception:
                    break

    if prog_bar is not None:
        prog_bar.empty()
    up_str = _save_b2b_orders_disk_cache(orders_map, sync_to_drive=(not silent))
    st.session_state["_last_b2b_auto_sync_ts"] = time.time()
    return list(orders_map.values()), "OK", up_str

if view_type == '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)':
    st.markdown("#### ⚡ 楽楽B2B（スマレジEC・B2B）リアルタイム受注 ＆ 見込み売上速報")

    auth_url = (
        f"{B2B_DOMAIN}/api/oauth/authorize.php?"
        f"client_id={B2B_CLIENT_ID}&redirect_uri={urllib.parse.quote(B2B_REDIRECT_URI)}"
        f"&response_type=code&state=asahi2026"
    )
    current_token = get_valid_b2b_access_token()
    if st.session_state.get("_b2b_token_notice"):
        st.info(st.session_state["_b2b_token_notice"])

    need_open_auth = (not bool(current_token)) or bool(st.session_state.get("_b2b_needs_reauth", False))
    with st.expander("🔑 API接続ステータス・トークン設定（100日間有効）", expanded=need_open_auth):
        if current_token and not st.session_state.get("_b2b_needs_reauth", False):
            t_info = load_b2b_token_info()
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
                        ok, res_obj = exchange_b2b_code_for_token(in_auth_code.strip())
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

    cache_obj = _load_b2b_orders_disk_cache()
    cached_orders_list = list(cache_obj.get("orders_map", {}).values())
    last_up_str = cache_obj.get("updated_at", "未取得")
    api_msg = "OK"

    last_sync_ts = st.session_state.get("_last_b2b_auto_sync_ts", 0.0)

    with c_ap5:
        st.write("")
        if st.button("⚡ ドライブから最新を読込", type="primary", use_container_width=True):
            cache_obj = _load_b2b_orders_disk_cache(check_drive=True, force_drive=True)
            cached_orders_list = list(cache_obj.get("orders_map", {}).values())
            last_up_str = cache_obj.get("updated_at", "未取得")
            st.rerun()
    with c_ap6:
        st.write("")
        if st.button("🔄 API直接取得(ローカル用)", use_container_width=True):
            cached_orders_list, api_msg, last_up_str = fetch_b2b_orders_into_cache(d_from_str, d_to_str, current_token, max_pages=50, silent=False, commit_from_str=d_from_str)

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
                updated_now = _sync_b2b_cache_from_source(force_drive=False, min_check_interval=0)
                st.session_state["_last_b2b_auto_sync_ts"] = time.time()
                gc.collect()
                if updated_now:
                    try:
                        st.rerun(scope="app")
                    except TypeError:
                        st.rerun()
        _b2b_background_poller()

    raw_orders = cached_orders_list
    if api_msg != "OK":
        if "AUTH_EXPIRED" in api_msg:
            st.session_state["_b2b_needs_reauth"] = True
            st.warning("⚠️ アクセストークンの有効期限が切れているため最新データを取得できませんでした。上の「🔑 API接続ステータス」から再連携してください（以下は保存済みキャッシュを表示しています）。")
        else:
            st.warning(f"⚠️ 最新API同期の注意: {api_msg}")
        if not raw_orders:
            st.stop()

    # ★Phase 3: B2B受注ヘッダ＆商品明細の展開をキャッシュ化＋担当者O(1)辞書参照で爆速化
    @st.cache_data(show_spinner=False, max_entries=2)
    def _build_b2b_tables_cached(cache_sig, d_from, d_to, basis_mode, cost_len, df_len):
        order_header_rows = []
        detail_rows = []
        for od in raw_orders:
            oid = str(od.get("serial_order_id", "")).strip()
            comp = clean_cust_name(str(od.get("order_company_name", "")).strip()) or str(od.get("order_name01", "")).strip()
            status_nm = str(od.get("order_status_name", "")).strip()
            if "キャンセル" in status_nm or "取消" in status_nm:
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

            staff_raw = str(od.get("customer_charge", "") or "").strip()
            staff_nm = normalize_target_staff_name(staff_raw) if staff_raw else ""
            if not staff_nm and comp:
                staff_nm = cached_cust_to_staff_map.get(comp, "")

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
                u_price = int(clean_num(dt_item.get("product_price_notax", dt_item.get("product_price", 0))))
                line_amt = u_price * qty
                api_cost = clean_num(dt_item.get("plg_raku2_stock_price", 0))
                u_cost = int(round(api_cost)) if api_cost > 0 else int(round(clean_num(cost_master_dict.get(sku, 0))))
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
                    "担当者": staff_nm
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
                "担当者": staff_nm
            })
        return pd.DataFrame(order_header_rows), pd.DataFrame(detail_rows)

    _b2b_sig = f"{last_up_str}_{len(raw_orders)}"
    hdr_df, det_df = _build_b2b_tables_cached(_b2b_sig, d_from_str, d_to_str, date_basis_mode, len(cost_master_dict), len(df))
    hdr_df = hdr_df.copy()
    det_df = det_df.copy()

    if hdr_df.empty:
        st.info("指定期間の受注データはありませんでした。")
        st.stop()

    # ========================================================
    # ★ 4大サマリーカード集計 ＆ クリックで即座に開く詳細POP（モーダル）データ構築
    # ========================================================
    today_str = now_d.strftime("%Y-%m-%d")
    today_slash = now_d.strftime("%Y/%m/%d")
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

    # ④ 新機能：「🚨 要確認アラート（低粗利30%未満・原価割れ明細 ＆ 未出荷商品の在庫不足チェック）」
    low_margin_det_df = det_df[(det_df["金額(税別)"] > 0) & (det_df["粗利率_数値"] < 30.0)].sort_values("粗利率_数値", ascending=True)
    unship_det_df = det_df[det_df["区分"].str.contains("未出荷")].copy()
    stock_short_rows = []
    if not unship_det_df.empty:
        unship_sku_agg = unship_det_df.groupby(["商品コード", "商品名"], as_index=False).agg(
            未出荷受注数=("数量", "sum"),
            未出荷金額=("金額(税別)", "sum"),
            件数=("受注ID", "nunique")
        ).sort_values("未出荷受注数", ascending=False)
        for _, ur in unship_sku_agg.iterrows():
            sk_u = str(ur["商品コード"]).strip()
            req_q = int(ur["未出荷受注数"])
            l_inf = (logi_inv_map or {}).get(sk_u, {})
            good_q = int(l_inf.get("good_qty", 0))
            y_res = int((yayoi_kakuho_map or {}).get(sk_u, 0))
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
                "is_alert": (after_ship_q < 0 or (sk_u in logi_inv_map and free_q < req_q))
            })
    stock_alert_cnt = sum(1 for x in stock_short_rows if x["is_alert"])
    low_mgn_cnt = len(low_margin_det_df)
    total_alert_cnt = low_mgn_cnt + stock_alert_cnt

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
    if not det_df.empty:
        prod_agg_df = det_df.groupby(["商品コード", "商品名", "JANコード"], as_index=False).agg(
            注文回数=("受注ID", "nunique"),
            売上数量=("数量", "sum"),
            売上金額_税別=("金額(税別)", "sum"),
            原価合計=("原価合計", "sum"),
            粗利額=("粗利額", "sum")
        )
        prod_agg_df["平均単価"] = (prod_agg_df["売上金額_税別"] / prod_agg_df["売上数量"].replace(0, 1)).round().astype(int)
        prod_agg_df["粗利率_数値"] = (prod_agg_df["粗利額"] / prod_agg_df["売上金額_税別"].replace(0, 1) * 100.0).round(1)
        prod_agg_df["粗利率"] = prod_agg_df.apply(lambda r: f"{r['粗利率_数値']:.1f}%" if r["売上金額_税別"] > 0 else "-", axis=1)
        prod_agg_df = prod_agg_df.sort_values(by="売上金額_税別", ascending=is_asc).reset_index(drop=True)
        prod_agg_df = prod_agg_df[["商品コード", "商品名", "JANコード", "注文回数", "売上数量", "平均単価", "売上金額_税別", "原価合計", "粗利額", "粗利率"]]
        prod_agg_df.columns = ["商品コード", "商品名", "JANコード", "注文伝票数", "売上数量", "平均単価", "金額(税別)", "原価合計", "粗利額", "粗利率"]
    else:
        prod_agg_df = pd.DataFrame()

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

    tab_b2b_1, tab_b2b_2, tab_b2b_3 = st.tabs([
        f"📋 ① 受注伝票一覧（{len(hdr_df):,} 件｜上部の4カードや会社名クリックでPOP表示）",
        f"🏆 ② 売れた商品ランキング（{len(prod_agg_df):,} 品目）",
        f"📦 ③ 商品明細・リアルタイム注文一覧（{len(det_df):,} 行）"
    ])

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
    st.stop()
# ========================================================
# ★ 💡 商品提案・進捗管理（ドライブ抽出連動・会議支援＆ポイント自動集計版）
# ========================================================
SAVED_PROPOSALS_FILE = os.path.join(BASE_SHARE, "saved_proposals.json")
LOCAL_PROPOSALS_FILE = os.path.join(BASE_DIR, "saved_proposals.json")
PROPOSALS_DRIVE_CACHE_CANDIDATES = [
    os.path.join(GDRIVE_SYNC_DIR, "proposals_drive_cache.json"),
    os.path.join(BASE_SHARE, "proposals_drive_cache.json"),
    os.path.join(BASE_DIR, "proposals_drive_cache.json"),
]
PROP_FILES_CACHE_DIR = os.path.join(GDRIVE_SYNC_DIR, "_prop_files")
os.makedirs(PROP_FILES_CACHE_DIR, exist_ok=True)

PROPOSAL_STATUS_LIST = [
    "起案中",
    "市場調査中",
    "原価・仕様検討",
    "サンプル確認",
    "営業預かり",
    "上長確認",
    "採用・商品化",
    "ヒット商品化",
    "見送り",
]

PROPOSAL_POINT_MAP = {
    "起案中": 1,
    "見送り": 1,
    "市場調査中": 10,
    "原価・仕様検討": 10,
    "サンプル確認": 10,
    "営業預かり": 10,
    "上長確認": 10,
    "採用・商品化": 25,
    "ヒット商品化": 50,
}

PROPOSAL_CLOSED_STATUSES = {"採用・商品化", "ヒット商品化", "見送り"}


def _get_proposal_stale_days(item):
    if item.get("status") in PROPOSAL_CLOSED_STATUSES:
        return None
    raw_dt = str(item.get("updated_at", "") or "").strip()
    if not raw_dt:
        return None
    try:
        dt_val = pd.to_datetime(raw_dt, errors="coerce")
        if pd.isna(dt_val):
            return None
        diff_days = (datetime.now() - dt_val.to_pydatetime().replace(tzinfo=None)).days
        return max(0, diff_days)
    except Exception:
        return None


def _get_proposal_ym(item):
    t_dt = str(item.get("target_date", "") or "").strip()
    m1 = re.search(r'(20\d{2})[-/年](\d{1,2})', t_dt)
    if m1:
        return f"{m1.group(1)}-{int(m1.group(2)):02d}"
    u_dt = str(item.get("updated_at", "") or "").strip()
    m2 = re.search(r'(20\d{2})[-/年](\d{1,2})', u_dt)
    if m2:
        return f"{m2.group(1)}-{int(m2.group(2)):02d}"
    return "年月不明"


def _fetch_proposal_file_from_gdrive(rel_path):
    if not rel_path:
        return ""
    norm_rel = str(rel_path).replace("\\", "/").strip("/")
    safe_name = re.sub(r'[\\/:*?"<>|]', '_', norm_rel)
    local_cache_path = os.path.join(PROP_FILES_CACHE_DIR, safe_name)
    if os.path.exists(local_cache_path) and os.path.getsize(local_cache_path) > 0:
        return local_cache_path

    g_local = os.path.join(BASE_SHARE, "商品提案", norm_rel.replace("/", os.sep))
    if os.path.exists(g_local):
        return g_local

    service, root_folder_id = get_gdrive_service_and_folder()
    if not service or not root_folder_id:
        return ""
    try:
        from googleapiclient.http import MediaIoBaseDownload
        parts = ["商品提案"] + [p for p in norm_rel.split("/") if p]
        curr_parent = root_folder_id

        for idx, part_name in enumerate(parts):
            esc_name = part_name.replace("'", "\\'")
            is_last = (idx == len(parts) - 1)
            if is_last:
                q = f"'{curr_parent}' in parents and name = '{esc_name}' and trashed = false"
            else:
                q = f"'{curr_parent}' in parents and name = '{esc_name}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
            res = service.files().list(
                q=q,
                fields="files(id, name, mimeType)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True
            ).execute().get("files", [])
            if not res:
                return ""
            if is_last:
                fid = res[0]["id"]
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
                fh = io.BytesIO()
                dl = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = dl.next_chunk()
                with open(local_cache_path, "wb") as f_out:
                    f_out.write(fh.getvalue())
                return local_cache_path
            else:
                curr_parent = res[0]["id"]
    except Exception:
        return ""
    return ""


@st.cache_data(show_spinner=False, max_entries=1)
def _parse_drive_extracted_proposals_cached(cp_path, cp_mtime, cp_size):
    try:
        with open(cp_path, "r", encoding="utf-8") as fp:
            data = json.load(fp)
        raw_items = data.get("items", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
        converted = []
        for idx, it in enumerate(raw_items, 1):
            if not isinstance(it, dict):
                continue
            rel_p = str(it.get("rel_path", "") or "").strip()
            fname = str(it.get("file_name", "") or "").strip()
            ext_u = str(it.get("ext", "") or "").upper()
            ym_s = str(it.get("ym") or "").strip()
            short_ym = ym_s.replace("-", "")[2:] if len(ym_s) >= 7 else "DRV"
            pid = f"{short_ym}-{idx:03d}"
            par_obj = {
                "prop_id": pid,
                "prod_name": str(it.get("title") or os.path.splitext(fname)[0] or pid).strip(),
                "staff": str(it.get("member") or "未設定").strip(),
                "status": "起案中",
                "target_date": ym_s,
                "memo": "",
                "comments": [],
                "likes": [],
                "img_file": "",
                "excel_file": "",
                "pdf_file": "",
                "drive_rel_path": rel_p,
                "drive_ext": ext_u,
                "file_name": fname,
                "updated_at": str(it.get("updated_at") or "").strip(),
                "from_drive_scan": True,
            }
            converted.append(par_obj)

            sheets_in_json = it.get("sheets") or []
            if isinstance(sheets_in_json, list):
                for s_i, s_nm in enumerate(sheets_in_json, 1):
                    ch_obj = dict(par_obj)
                    ch_obj["prop_id"] = f"{pid}-S{s_i:02d}"
                    ch_obj["parent_id"] = pid
                    ch_obj["sheet_name"] = str(s_nm)
                    ch_obj["prod_name"] = str(s_nm)
                    ch_obj["comments"] = []
                    ch_obj["likes"] = []
                    converted.append(ch_obj)
        return converted, str(data.get("updated_at", "") if isinstance(data, dict) else "")
    except Exception:
        return [], ""


def load_drive_extracted_proposals():
    for cp in PROPOSALS_DRIVE_CACHE_CANDIDATES:
        if os.path.exists(cp):
            try:
                converted, up_at = _parse_drive_extracted_proposals_cached(cp, os.path.getmtime(cp), os.path.getsize(cp))
                if converted or up_at:
                    return [dict(x) for x in converted], up_at
            except Exception:
                pass
    return [], ""


def _load_raw_saved_proposals(prefer_drive=False):
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive("saved_proposals.json", list)
        if remote is not None:
            return [p for p in remote if isinstance(p, dict) and "/" not in str(p.get("prop_id", ""))]
    loaded = _load_newest_json_from_paths(
        [SAVED_PROPOSALS_FILE, LOCAL_PROPOSALS_FILE, os.path.join(GDRIVE_SYNC_DIR, "saved_proposals.json")],
        expected_type=list
    )
    if not loaded:
        return []
    return [p for p in loaded if isinstance(p, dict) and "/" not in str(p.get("prop_id", ""))]


def load_saved_proposals(prefer_drive=False, include_deleted=False):
    saved_list = _load_raw_saved_proposals(prefer_drive=prefer_drive)
    deleted_ids = set()
    deleted_rels = set()
    active_saved = []
    for p in saved_list:
        if p.get("_deleted"):
            pid_del = str(p.get("prop_id", "")).strip()
            rel_del = str(p.get("drive_rel_path", "")).strip()
            if pid_del:
                deleted_ids.add(pid_del)
            if rel_del:
                deleted_rels.add(rel_del)
            if include_deleted:
                active_saved.append(p)
            continue
        if not isinstance(p.get("comments"), list):
            p["comments"] = []
        if not isinstance(p.get("likes"), list):
            p["likes"] = []
        active_saved.append(p)

    drive_list, _ = load_drive_extracted_proposals()
    if not drive_list:
        return active_saved

    saved_by_id = {str(p.get("prop_id", "")).strip(): p for p in active_saved if str(p.get("prop_id", "")).strip()}
    saved_by_rel = {
        str(p.get("drive_rel_path", "")).strip(): p
        for p in active_saved
        if str(p.get("drive_rel_path", "")).strip()
    }

    merged = list(active_saved)
    for d_item in drive_list:
        did = d_item["prop_id"]
        drel = d_item.get("drive_rel_path", "")
        is_child_item = bool(d_item.get("parent_id"))
        if did in deleted_ids or (not is_child_item and drel and drel in deleted_rels):
            continue
        if did in saved_by_id or (not is_child_item and drel and drel in saved_by_rel):
            continue
        merged.append(d_item)
    return merged


def save_proposals_list(p_list):
    target_f = SAVED_PROPOSALS_FILE if os.path.exists(os.path.dirname(SAVED_PROPOSALS_FILE)) else LOCAL_PROPOSALS_FILE
    try:
        _atomic_write_json(target_f, p_list, keep_backups=3)
        _mirror_json_to_sync_cache(p_list, "saved_proposals.json")
        upload_file_to_gdrive(target_f, "saved_proposals.json")
    except Exception:
        try:
            _atomic_write_json(LOCAL_PROPOSALS_FILE, p_list, keep_backups=3)
            _mirror_json_to_sync_cache(p_list, "saved_proposals.json")
            upload_file_to_gdrive(LOCAL_PROPOSALS_FILE, "saved_proposals.json")
        except Exception:
            pass


def merge_and_save_proposals(
    upsert_items=None,
    delete_ids=None,
    comment_add=None,
    comment_delete=None,
    like_toggle=None,
    status_update=None,
    insert_front=False
):
    """保存直前に最新JSONを読み直し、変更対象だけをマージして安全に保存する（同時編集の上書き防止）"""
    base_list = load_saved_proposals(prefer_drive=True, include_deleted=True)
    idx_map = {str(p.get("prop_id", "")).strip(): i for i, p in enumerate(base_list)}

    if status_update:
        pid, new_st, ts_str = status_update
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            base_list[idx_map[pid_s]]["status"] = new_st
            base_list[idx_map[pid_s]]["updated_at"] = ts_str

    if like_toggle:
        pid, user_nm = like_toggle
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            cur_likes = list(base_list[idx_map[pid_s]].get("likes", []) or [])
            if user_nm in cur_likes:
                cur_likes = [u for u in cur_likes if u != user_nm]
            else:
                cur_likes.append(user_nm)
            base_list[idx_map[pid_s]]["likes"] = cur_likes

    if comment_add:
        pid, cm_obj = comment_add
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            cur_cms = list(base_list[idx_map[pid_s]].get("comments", []) or [])
            cur_cms.append(cm_obj)
            base_list[idx_map[pid_s]]["comments"] = cur_cms
            base_list[idx_map[pid_s]]["updated_at"] = cm_obj.get("dt", _now_jst_safe().strftime("%Y/%m/%d %H:%M"))

    if comment_delete:
        pid, target_cm, fallback_idx = comment_delete
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            cur_cms = list(base_list[idx_map[pid_s]].get("comments", []) or [])
            removed = False
            if isinstance(target_cm, dict):
                for ci, c_it in enumerate(cur_cms):
                    if (
                        c_it.get("dt") == target_cm.get("dt")
                        and c_it.get("author") == target_cm.get("author")
                        and c_it.get("text") == target_cm.get("text")
                    ):
                        cur_cms.pop(ci)
                        removed = True
                        break
            if not removed and isinstance(fallback_idx, int) and 0 <= fallback_idx < len(cur_cms):
                cur_cms.pop(fallback_idx)
            base_list[idx_map[pid_s]]["comments"] = cur_cms

    if upsert_items:
        to_insert = []
        for u_item in upsert_items:
            u_pid = str(u_item.get("prop_id", "")).strip()
            if not u_pid:
                continue
            if u_pid in idx_map:
                existing_obj = base_list[idx_map[u_pid]]
                merged_obj = dict(existing_obj)
                merged_obj.update(u_item)
                merged_obj.pop("_deleted", None)
                # 他の人が追記したコメント・いいねを消さないよう最新側を保持（明示指定時除く）
                if "comments" not in u_item:
                    merged_obj["comments"] = existing_obj.get("comments", [])
                if "likes" not in u_item:
                    merged_obj["likes"] = existing_obj.get("likes", [])
                base_list[idx_map[u_pid]] = merged_obj
            else:
                to_insert.append(dict(u_item))
        if to_insert:
            if insert_front:
                for it_new in reversed(to_insert):
                    base_list.insert(0, it_new)
            else:
                base_list.extend(to_insert)

    if delete_ids:
        del_set = {str(x).strip() for x in delete_ids if str(x).strip()}
        new_base = []
        for p in base_list:
            p_id = str(p.get("prop_id", "")).strip()
            if p_id in del_set:
                # ドライブ抽出由来の提案は再表示を防ぐため削除マーク（tombstone）を残す
                if p.get("from_drive_scan") or p.get("drive_rel_path"):
                    new_base.append({
                        "prop_id": p_id,
                        "drive_rel_path": p.get("drive_rel_path", ""),
                        "_deleted": True,
                        "deleted_at": _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                    })
                continue
            new_base.append(p)
        base_list = new_base

    save_proposals_list(base_list)
    return base_list


def convert_excel_to_1page_pdf_via_gdrive(excel_bytes, temp_name="temp_proposal_xls"):
    import subprocess
    import tempfile

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, f"{temp_name}.xlsx")
            with open(xlsx_path, "wb") as f:
                f.write(excel_bytes)

            cmd = [
                "libreoffice",
                "--headless",
                "--convert-to", "pdf",
                "--outdir", tmpdir,
                xlsx_path
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            pdf_path = os.path.join(tmpdir, f"{temp_name}.pdf")

            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f_pdf:
                    return f_pdf.read(), "OK"
            else:
                return None, f"変換失敗: {res.stderr or res.stdout}"
    except FileNotFoundError:
        return None, "LibreOfficeが見つかりません。GitHubの packages.txt に libreoffice を追加してください。"
    except Exception as e:
        return None, str(e)


@st.cache_data(show_spinner=False, max_entries=6, ttl=600)
def render_excel_sheet_as_1page_png(excel_path, file_mtime, sheet_name):
    import gc
    import subprocess
    import tempfile
    import openpyxl
    import fitz

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            ext = os.path.splitext(excel_path)[1].lower()
            work_xlsx = excel_path

            if ext != ".xlsx":
                conv_cmd = [
                    "libreoffice",
                    "--headless",
                    "--convert-to", "xlsx",
                    "--outdir", tmpdir,
                    excel_path
                ]
                subprocess.run(conv_cmd, capture_output=True, text=True, timeout=60)
                base_name = os.path.splitext(os.path.basename(excel_path))[0] + ".xlsx"
                converted_path = os.path.join(tmpdir, base_name)
                if os.path.exists(converted_path):
                    work_xlsx = converted_path

            target_for_pdf = work_xlsx
            if work_xlsx.lower().endswith(".xlsx"):
                wb = openpyxl.load_workbook(work_xlsx)
                if sheet_name in wb.sheetnames:
                    for name in list(wb.sheetnames):
                        if name != sheet_name:
                            del wb[name]
                    ws = wb[sheet_name]
                else:
                    ws = wb.active
                if "水原" in os.path.basename(excel_path):
                    ws.print_area = None
                ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
                ws.page_setup.paperSize = ws.PAPERSIZE_A4
                ws.sheet_properties.pageSetUpPr.fitToPage = True
                ws.page_setup.fitToWidth = 1
                ws.page_setup.fitToHeight = 1
                ws.page_margins.left = 0.2
                ws.page_margins.right = 0.2
                ws.page_margins.top = 0.2
                ws.page_margins.bottom = 0.2

                tmp_xlsx = os.path.join(tmpdir, "target_sheet.xlsx")
                wb.save(tmp_xlsx)
                wb.close()
                del wb
                target_for_pdf = tmp_xlsx

            cmd = [
                "libreoffice",
                "--headless",
                "--convert-to", "pdf",
                "--outdir", tmpdir,
                target_for_pdf
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            base_pdf_name = os.path.splitext(os.path.basename(target_for_pdf))[0] + ".pdf"
            tmp_pdf = os.path.join(tmpdir, base_pdf_name)
            if not os.path.exists(tmp_pdf):
                return None, f"PDF変換失敗: {res.stderr or res.stdout}"

            doc = fitz.open(tmp_pdf)
            imgs = []
            for page in doc:
                pix = page.get_pixmap(dpi=120)
                imgs.append(pix.tobytes("png"))
            doc.close()
            del doc
            gc.collect()
            return imgs, "OK"
    except Exception as e:
        gc.collect()
        return None, str(e)


@st.cache_data(ttl=60, show_spinner=False, max_entries=1)
def _get_proposal_files_index():
    """提案資料フォルダのファイル一覧を60秒キャッシュし、毎回globスキャンする負荷を削減"""
    search_dirs = [GDRIVE_SYNC_DIR, BASE_DIR, OTHER_DATA_DIR, BASE_SHARE]
    entries = []
    for d in search_dirs:
        if not os.path.exists(d):
            continue
        try:
            for fn in os.listdir(d):
                ext = os.path.splitext(fn)[1].lower()
                if ext in (".png", ".jpg", ".jpeg", ".xlsx", ".xls", ".pdf"):
                    entries.append((fn.lower(), ext, os.path.join(d, fn)))
        except Exception:
            continue
    return entries


def find_proposal_attachments_all(prop_id, img_hint="", xls_hint="", pdf_hint=""):
    search_dirs = [GDRIVE_SYNC_DIR, BASE_DIR, OTHER_DATA_DIR, BASE_SHARE]
    found_imgs, found_excels, found_pdfs = [], [], []
    seen_names = set()

    def _add_unique(path_str, target_list):
        if not path_str or not os.path.exists(path_str):
            return
        bname = os.path.basename(path_str).lower()
        if bname not in seen_names:
            seen_names.add(bname)
            target_list.append(path_str)

    for hint, target_list in [(img_hint, found_imgs), (xls_hint, found_excels), (pdf_hint, found_pdfs)]:
        if hint:
            if os.path.isabs(hint) and os.path.exists(hint):
                _add_unique(hint, target_list)
            else:
                for d in search_dirs:
                    p = os.path.join(d, hint)
                    if os.path.exists(p):
                        _add_unique(p, target_list)
                        break

    pid_low = str(prop_id or "").lower()
    if pid_low:
        for fn_low, ext, full_p in _get_proposal_files_index():
            if pid_low in fn_low:
                if ext in (".png", ".jpg", ".jpeg"):
                    _add_unique(full_p, found_imgs)
                elif ext in (".xlsx", ".xls"):
                    _add_unique(full_p, found_excels)
                elif ext == ".pdf":
                    _add_unique(full_p, found_pdfs)

    return found_imgs, found_excels, found_pdfs


def render_proposal_tree_table(tree_rows, expanded_ids, selected_pid="", comp_key="proposal_tree_tbl_v1", max_h=380):
    """親コードを展開するとExcelのシート名が子行として表示され、進捗ステータスをプルダウン変更できるツリーテーブル"""
    import html as _html

    if not tree_rows:
        st.info("該当するデータがありません。")
        return None

    cols = ["商品コード", "提案商品名", "提案者", "進捗ステータス", "👍", "P", "資料", "目標時期", "進捗メモ", "更新日時"]
    center_cols = {"👍", "P", "目標時期", "更新日時"}

    header_html = "".join([
        f"<th style='text-align:{'center' if c in center_cols else 'left'};'>{c}</th>"
        for c in cols
    ])

    body_rows = []
    for r in tree_rows:
        is_child = bool(r.get("_is_child", False))
        is_excel_parent = bool(r.get("_is_excel_parent", False))
        pid = str(r.get("商品コード", ""))
        safe_pid = pid.replace('"', '&quot;')
        raw_status = str(r.get("_raw_status", "起案中"))
        is_exp = pid in expanded_ids
        is_sel = (pid == str(selected_pid))

        row_bg = "#dbeafe" if is_sel else ("#f0f9ff" if is_child else "")
        row_style = f" style='background:{row_bg};'" if row_bg else ""

        cells = []
        for c in cols:
            val_str = "" if pd.isna(r.get(c)) else str(r.get(c, ""))
            align = "center" if c in center_cols else "left"

            if c == "商品コード":
                if is_child:
                    cells.append(
                        f"<td style='text-align:left; padding-left:22px;'>"
                        f"<span class='sku-link' data-sku=\"{safe_pid}\" style='color:#0369a1;'>└ 📑 {val_str}</span></td>"
                    )
                elif is_excel_parent:
                    icon = "▼" if is_exp else "▶"
                    cells.append(
                        f"<td style='text-align:left;'>"
                        f"<span class='sku-link' data-sku=\"TOGGLE::{safe_pid}\" style='color:#1d4ed8; font-weight:bold;'>{icon} {val_str}</span></td>"
                    )
                else:
                    cells.append(
                        f"<td style='text-align:left;'>"
                        f"<span class='sku-link' data-sku=\"{safe_pid}\">🔍 {val_str}</span></td>"
                    )
            elif c == "提案商品名" and is_child:
                cells.append(
                    f"<td style='text-align:left;'>"
                    f"<span class='sku-link' data-sku=\"{safe_pid}\" style='color:#0369a1; font-weight:bold;'>{val_str}</span></td>"
                )
            elif c == "進捗ステータス":
                opts_html = []
                for st_opt in PROPOSAL_STATUS_LIST:
                    sel_attr = " selected" if st_opt == raw_status else ""
                    esc_opt = _html.escape(st_opt, quote=True)
                    opts_html.append(f"<option value=\"{esc_opt}\"{sel_attr}>{_html.escape(st_opt)}</option>")
                stale_note = ""
                if "⚠️" in val_str and "滞留" in val_str:
                    m_st = re.search(r'\((\d+日滞留)\)', val_str)
                    if m_st:
                        stale_note = f" <span style='color:#dc2626; font-size:11px; font-weight:bold;'>⚠️{m_st.group(1)}</span>"
                cells.append(
                    f"<td style='text-align:left;'>"
                    f"<select class='status-sel' data-pid=\"{safe_pid}\" style='padding:3px 6px; border:1px solid #94a3b8; border-radius:4px; background:#fff; color:#0f172a; font-size:12px; font-weight:600; cursor:pointer;'>"
                    f"{''.join(opts_html)}</select>{stale_note}</td>"
                )
            else:
                cells.append(f"<td style='text-align:{align};'>{val_str}</td>")
        body_rows.append(f"<tr{row_style}>{''.join(cells)}</tr>")

    full_html = (
        f"<div class='tbl-wrap' style='max-height:{max_h}px;'>"
        f"<table><thead><tr>{header_html}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody></table></div>"
        f"<script>"
        f"(function(){{"
        f"  const root = document.getElementById('root') || document;"
        f"  root.querySelectorAll('.status-sel').forEach(function(sel){{"
        f"    sel.addEventListener('change', function(){{"
        f"      sendValue({{action: 'status', pid: this.getAttribute('data-pid'), status: this.value, ts: Date.now()}});"
        f"    }});"
        f"  }});"
        f"}})();"
        f"</script>"
    )
    calc_h = min(max_h + 20, 80 + len(tree_rows) * 38)
    return _clickable_prod_table_func(table_html=full_html, height=calc_h, key=comp_key)


def render_proposal_detail_panel(prop_id, filtered_ids=None, current_user="水原", stale_threshold=14):
    proposals = load_saved_proposals()
    target_idx = next((i for i, p in enumerate(proposals) if str(p.get("prop_id")) == str(prop_id)), None)
    if target_idx is None:
        st.session_state.pop("selected_prop_id", None)
        return

    item = proposals[target_idx]
    likes_list = list(item.get("likes", []) or [])
    comments_list = list(item.get("comments", []) or [])
    pts = PROPOSAL_POINT_MAP.get(item.get("status", "起案中"), 1)
    stale_days = _get_proposal_stale_days(item)
    stale_badge = (
        f" &nbsp;|&nbsp; <span style='background:#dc2626; padding:2px 7px; border-radius:4px; font-size:12px;'>⚠️ 滞留 {stale_days}日</span>"
        if (stale_days is not None and stale_days >= stale_threshold) else ""
    )

    nav_ids = filtered_ids if (filtered_ids and str(prop_id) in filtered_ids) else [str(p.get("prop_id")) for p in proposals]
    cur_pos = nav_ids.index(str(prop_id)) if str(prop_id) in nav_ids else 0
    has_prev = cur_pos > 0
    has_next = cur_pos < len(nav_ids) - 1

    def _render_nav_bar(pos_suffix):
        nb1, nb2, nb3, nb4, nb5 = st.columns([1.2, 1.0, 1.2, 1.5, 1.1])
        with nb1:
            if st.button("⬅️ 前の提案", disabled=not has_prev, use_container_width=True, key=f"nav_prev_{prop_id}_{pos_suffix}"):
                st.session_state["selected_prop_id"] = nav_ids[cur_pos - 1]
                st.rerun()
        with nb2:
            st.markdown(
                f"<div style='text-align:center; padding-top:6px; font-weight:bold; color:#334155;'>{cur_pos + 1} / {len(nav_ids)} 件</div>",
                unsafe_allow_html=True
            )
        with nb3:
            if st.button("次の提案 ➡️", disabled=not has_next, use_container_width=True, key=f"nav_next_{prop_id}_{pos_suffix}"):
                st.session_state["selected_prop_id"] = nav_ids[cur_pos + 1]
                st.rerun()
        with nb4:
            liked_by_me = current_user in likes_list
            like_lbl = f"👍 いいね済 ({len(likes_list)})" if liked_by_me else f"👍 いいね ({len(likes_list)})"
            if st.button(like_lbl, type=("primary" if liked_by_me else "secondary"), use_container_width=True, key=f"btn_like_{prop_id}_{pos_suffix}"):
                merge_and_save_proposals(like_toggle=(prop_id, current_user))
                st.rerun()
        with nb5:
            if st.button("✖️ 詳細を閉じる", use_container_width=True, key=f"close_prop_{prop_id}_{pos_suffix}"):
                st.session_state.pop("selected_prop_id", None)
                st.rerun()

    _render_nav_bar("top")

    like_members_txt = f" ｜ 👍 投票: {', '.join(likes_list)}" if likes_list else ""
    st.markdown(
        f"<div class='side-panel-header' style='margin-top:4px; margin-bottom:6px;'>"
        f"💡 【{item['prop_id']}】 {item['prod_name']} &nbsp;|&nbsp; "
        f"提案者: {item.get('staff','')} &nbsp;|&nbsp; ステータス: {item.get('status','')}（{pts}P）"
        f"{stale_badge}{like_members_txt}"
        f"</div>",
        unsafe_allow_html=True
    )

    with st.expander("✏️ 進捗ステータス・担当者・添付資料を編集する", expanded=False):
        with st.form(f"edit_prop_form_{prop_id}"):
            c1, c2, c3 = st.columns([1.2, 1.4, 1.2])
            staff_opts = list(STAFF_MAP.values()) + ["未設定"]
            cur_staff_idx = staff_opts.index(item.get("staff", "水原")) if item.get("staff") in staff_opts else 0
            cur_stat_idx = PROPOSAL_STATUS_LIST.index(item.get("status", "起案中")) if item.get("status") in PROPOSAL_STATUS_LIST else 0

            with c1: new_staff = st.selectbox("👤 提案者", staff_opts, index=cur_staff_idx)
            with c2: new_status = st.selectbox("🚦 進捗ステータス", PROPOSAL_STATUS_LIST, index=cur_stat_idx)
            with c3: new_target_dt = st.text_input("📅 目標発売・確認日", value=item.get("target_date", ""))

            new_memo = st.text_area("📝 概要・進捗メモ", value=item.get("memo", ""), height=70)
            new_file = st.file_uploader("📎 提案書（Excel / PDF / 画像）を追加・差し替え ※Excelは自動で1ページPDF化されます", type=["xlsx", "xls", "pdf", "png", "jpg", "jpeg"])

            submitted = st.form_submit_button("💾 進捗・内容を保存してGoogleドライブへ同期", type="primary", use_container_width=True)

            if submitted:
                upd_fields = {
                    "prop_id": item["prop_id"],
                    "staff": new_staff,
                    "status": new_status,
                    "target_date": new_target_dt,
                    "memo": new_memo,
                    "updated_at": _now_jst_safe().strftime("%Y/%m/%d %H:%M"),
                }

                if new_file is not None:
                    ext = os.path.splitext(new_file.name)[1].lower()
                    save_fname = f"proposal_{prop_id}{ext}"
                    save_path = os.path.join(GDRIVE_SYNC_DIR, save_fname)
                    with open(save_path, "wb") as f_out:
                        f_out.write(new_file.getbuffer())
                    upload_file_to_gdrive(save_path, save_fname)

                    if ext in (".png", ".jpg", ".jpeg"):
                        upd_fields["img_file"] = save_fname
                    elif ext == ".pdf":
                        upd_fields["pdf_file"] = save_fname
                    elif ext in (".xlsx", ".xls"):
                        upd_fields["excel_file"] = save_fname
                        with st.spinner("Excelを1ページPDFに自動変換しています..."):
                            pdf_bytes, conv_err = convert_excel_to_1page_pdf_via_gdrive(new_file.getvalue(), f"tmp_{prop_id}")
                            if pdf_bytes:
                                pdf_fname = f"proposal_{prop_id}.pdf"
                                pdf_path = os.path.join(GDRIVE_SYNC_DIR, pdf_fname)
                                with open(pdf_path, "wb") as f_pdf:
                                    f_pdf.write(pdf_bytes)
                                upload_file_to_gdrive(pdf_path, pdf_fname)
                                upd_fields["pdf_file"] = pdf_fname
                            else:
                                st.warning(f"PDF自動変換をスキップしました: {conv_err}")

                merge_and_save_proposals(upsert_items=[upd_fields])
                st.success("✅ マージ保存しました！")
                time.sleep(0.4)
                st.rerun()

        _prop_del_key = f"_confirm_del_prop_{prop_id}"
        if not st.session_state.get(_prop_del_key):
            if st.button("🗑️ この提案を削除", key=f"req_del_prop_{prop_id}"):
                st.session_state[_prop_del_key] = True
                st.rerun()
        else:
            st.warning(f"⚠️ 提案 **【{item['prop_id']}】{item['prod_name']}** を本当に削除しますか？（誤操作防止の確認）")
            pd_c1, pd_c2 = st.columns([1.5, 1.5])
            with pd_c1:
                if st.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key=f"cfm_del_prop_yes_{prop_id}"):
                    st.session_state.pop(_prop_del_key, None)
                    merge_and_save_proposals(delete_ids=[prop_id])
                    st.session_state.pop("selected_prop_id", None)
                    st.warning("🗑️ 削除しました。")
                    time.sleep(0.4)
                    st.rerun()
            with pd_c2:
                if st.button("キャンセル", use_container_width=True, key=f"cfm_del_prop_no_{prop_id}"):
                    st.session_state.pop(_prop_del_key, None)
                    st.rerun()

    with st.expander(f"💬 会議コメント・時系列メモ履歴（{len(comments_list)}件）", expanded=bool(comments_list)):
        if comments_list:
            for c_idx, cm in enumerate(comments_list):
                cm_c1, cm_c2 = st.columns([5.5, 0.5])
                with cm_c1:
                    st.markdown(
                        f"<div style='background:#f8fafc; border-left:3px solid #2563eb; padding:6px 10px; border-radius:4px; margin-bottom:5px; font-size:13px;'>"
                        f"<span style='color:#64748b; font-size:11.5px;'>{cm.get('dt', '')}</span> &nbsp; "
                        f"<b style='color:#1e3a8a;'>{cm.get('author', '')}</b>： {cm.get('text', '')}"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                _cm_del_key = f"_confirm_del_cm_{prop_id}_{c_idx}"
                with cm_c2:
                    if not st.session_state.get(_cm_del_key):
                        if st.button("🗑️", key=f"del_cm_{prop_id}_{c_idx}", help="このコメントを削除"):
                            st.session_state[_cm_del_key] = True
                            st.rerun()
                    else:
                        if st.button("⚠️確定", key=f"del_cm_yes_{prop_id}_{c_idx}", type="primary", help="クリックで削除確定"):
                            st.session_state.pop(_cm_del_key, None)
                            merge_and_save_proposals(comment_delete=(prop_id, cm, c_idx))
                            st.rerun()
                        if st.button("戻す", key=f"del_cm_no_{prop_id}_{c_idx}"):
                            st.session_state.pop(_cm_del_key, None)
                            st.rerun()
        else:
            st.caption("まだコメント履歴はありません。下から会議メモやフィードバックを追記できます。")

        with st.form(f"add_comment_form_{prop_id}", clear_on_submit=True):
            cm_in1, cm_in2, cm_in3 = st.columns([1.1, 3.6, 1.0])
            author_opts = list(STAFF_MAP.values()) + ["上長", "その他"]
            def_auth_idx = author_opts.index(current_user) if current_user in author_opts else 0
            with cm_in1:
                cm_author = st.selectbox("発言者", author_opts, index=def_auth_idx, label_visibility="collapsed")
            with cm_in2:
                cm_text = st.text_input("コメント入力", placeholder="例: 下代450円以下なら採用 / 工場に再見積依頼中...", label_visibility="collapsed")
            with cm_in3:
                cm_submit = st.form_submit_button("💬 追記", type="primary", use_container_width=True)

            if cm_submit and cm_text.strip():
                now_ts = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                new_cm_obj = {
                    "dt": now_ts,
                    "author": cm_author,
                    "text": cm_text.strip()
                }
                merge_and_save_proposals(comment_add=(prop_id, new_cm_obj))
                st.rerun()

    img_paths, excel_paths, pdf_paths = find_proposal_attachments_all(
        prop_id, item.get("img_file", ""), item.get("excel_file", ""), item.get("pdf_file", "")
    )

    if item.get("drive_rel_path") and not (img_paths or excel_paths or pdf_paths):
        with st.spinner("☁️ Googleドライブから提案資料を取得しています..."):
            dl_path = _fetch_proposal_file_from_gdrive(item["drive_rel_path"])
        if dl_path and os.path.exists(dl_path):
            ext_dl = os.path.splitext(dl_path)[1].lower()
            if ext_dl in (".png", ".jpg", ".jpeg"):
                img_paths.append(dl_path)
            elif ext_dl == ".pdf":
                pdf_paths.append(dl_path)
            elif ext_dl in (".xlsx", ".xls"):
                excel_paths.append(dl_path)

    tab_pdf, tab_img, tab_xls = st.tabs([
        f"📄 1ページ資料プレビュー（{1 if (excel_paths or pdf_paths) else 0}件）",
        f"🖼️ キャプチャー画像（{len(img_paths)}件）",
        f"📊 Excel表データ（{len(excel_paths[:1])}件）"
    ])

    with tab_pdf:
        if excel_paths:
            ep = excel_paths[0]
            try:
                xls_obj = pd.ExcelFile(ep)
                sheet_names = xls_obj.sheet_names
            except Exception as e:
                sheet_names = []
                st.error(f"Excelシート読込エラー: {e}")

            if sheet_names:
                fixed_sheet = str(item.get("sheet_name", "") or "").strip()

                if len(sheet_names) > 1 and not fixed_sheet:
                    st.info(f"📑 このExcelには **{len(sheet_names)} シート** 入っています。シート（商品）ごとにステータス・いいね・コメントを個別管理できます。")
                    if st.button(f"✨ 全 {len(sheet_names)} シートを個別の提案として一覧に展開する", type="primary", key=f"btn_split_sheets_{prop_id}"):
                        existing_sheet_keys = {
                            (str(p.get("excel_file", "")), str(p.get("drive_rel_path", "")), str(p.get("sheet_name", "")))
                            for p in proposals
                        }
                        new_sub_items = []
                        for s_idx, s_name in enumerate(sheet_names, 1):
                            s_key = (str(item.get("excel_file", "")), str(item.get("drive_rel_path", "")), str(s_name))
                            if s_key in existing_sheet_keys:
                                continue
                            new_sub = dict(item)
                            new_sub["prop_id"] = f"{prop_id}-S{s_idx:02d}"
                            new_sub["prod_name"] = f"{s_name}（{item.get('prod_name', '')}）"
                            new_sub["sheet_name"] = s_name
                            new_sub["comments"] = []
                            new_sub["likes"] = []
                            new_sub["updated_at"] = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                            new_sub_items.append(new_sub)
                        added_cnt = len(new_sub_items)
                        if added_cnt > 0:
                            merge_and_save_proposals(upsert_items=new_sub_items)
                            st.success(f"✅ {added_cnt} 件のシート別提案を一覧に追加しました！")
                            time.sleep(0.5)
                            st.rerun()
                        else:
                            st.warning("すでに全シート展開済みです。")

                def_sh_idx = sheet_names.index(fixed_sheet) if fixed_sheet in sheet_names else 0

                c_p1, c_p2 = st.columns([3.5, 1.2])
                with c_p1:
                    sel_pdf_sheet = st.selectbox(
                        "📑 表示するシートを選択（自動で横向き1ページに収めます）",
                        sheet_names,
                        index=def_sh_idx,
                        key=f"prop_pdf_sh_{prop_id}_{os.path.basename(ep)}"
                    )
                with c_p2:
                    st.write("")
                    with open(ep, "rb") as f_xdl:
                        st.download_button(
                            label="📥 原本ExcelをDL",
                            data=f_xdl.read(),
                            file_name=os.path.basename(ep),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key=f"dl_prop_xls_from_pdf_{prop_id}_{os.path.basename(ep)}"
                        )

                with st.spinner(f"シート「{sel_pdf_sheet}」を1ページ資料として描画しています..."):
                    mtime = os.path.getmtime(ep)
                    png_list, err_msg = render_excel_sheet_as_1page_png(ep, mtime, sel_pdf_sheet)
                if png_list:
                    for p_idx, png_bytes in enumerate(png_list):
                        st.image(png_bytes, use_container_width=True)
                        if len(png_list) > 1:
                            st.caption(f"ページ {p_idx + 1} / {len(png_list)}")
                else:
                    st.error(f"プレビュー生成エラー: {err_msg}")

        elif pdf_paths:
            for pp in pdf_paths:
                c_p1, c_p2 = st.columns([3.5, 1.2])
                with c_p1:
                    st.caption(f"📄 ファイル: `{os.path.basename(pp)}`")
                with c_p2:
                    with open(pp, "rb") as f_pdl:
                        st.download_button(
                            label="📥 PDFをダウンロード",
                            data=f_pdl.read(),
                            file_name=os.path.basename(pp),
                            mime="application/pdf",
                            use_container_width=True,
                            key=f"dl_prop_pdf_{prop_id}_{os.path.basename(pp)}"
                        )
                try:
                    import fitz
                    doc = fitz.open(pp)
                    for page_idx, page in enumerate(doc):
                        pix = page.get_pixmap(dpi=120)
                        st.image(pix.tobytes("png"), use_container_width=True)
                        if len(doc) > 1:
                            st.caption(f"ページ {page_idx + 1} / {len(doc)}")
                    doc.close()
                except Exception as e:
                    st.error(f"PDF画像化エラー: {e}")
        else:
            st.info("まだ資料が見つかりませんでした。Googleドライブの「商品提案」フォルダにファイルがあるか確認してください。")

    with tab_img:
        if img_paths:
            for ip in img_paths:
                st.caption(f"📄 ファイル: `{os.path.basename(ip)}`")
                st.image(ip, use_container_width=True)
        else:
            st.info("まだキャプチャー画像が登録されていません。")

    with tab_xls:
        if excel_paths:
            for ep in excel_paths[:1]:
                c_x1, c_x2, c_x3 = st.columns([2.0, 1.8, 1.2])
                with c_x1:
                    xls = pd.ExcelFile(ep)
                    sel_sheet = st.selectbox("表示するシートを選択", xls.sheet_names, key=f"prop_sh_{prop_id}_{os.path.basename(ep)}")
                with c_x2:
                    tbl_size = st.radio(
                        "表の高さ",
                        ["標準 (500px)", "大 (750px)", "特大 (1000px)"],
                        index=1,
                        horizontal=True,
                        key=f"prop_sz_{prop_id}_{os.path.basename(ep)}"
                    )
                    h_map = {"標準 (500px)": 500, "大 (750px)": 750, "特大 (1000px)": 1000}
                with c_x3:
                    st.write("")
                    with open(ep, "rb") as f_dl:
                        st.download_button(
                            label="📥 原本ExcelをDL",
                            data=f_dl.read(),
                            file_name=os.path.basename(ep),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key=f"dl_prop_xls_{prop_id}_{os.path.basename(ep)}"
                        )
                try:
                    df_sheet = pd.read_excel(xls, sheet_name=sel_sheet).round(2).fillna("")
                    st.dataframe(df_sheet, use_container_width=True, height=h_map[tbl_size])
                except Exception as e:
                    st.error(f"Excel読込エラー: {e}")
        else:
            st.info("まだExcelファイルが登録されていません。")

    st.write("")
    _render_nav_bar("bottom")


if view_type == '💡 商品提案・進捗管理':
    st.markdown("#### 💡 商品提案・進捗管理ダッシュボード")
    _, drive_cache_updated_at = load_drive_extracted_proposals()
    proposals_list = load_saved_proposals()

    c_sync_p1, c_sync_p2, c_sync_p3, c_sync_p4 = st.columns([2.2, 1.2, 1.35, 0.95])
    with c_sync_p1:
        st.caption(
            f"📂 **Googleドライブ抽出データ連動中** ｜ 抽出キャッシュ更新: **{drive_cache_updated_at or '未同期'}**"
        )
    with c_sync_p2:
        staff_vals = list(STAFF_MAP.values())
        _prop_def_op = active_bookmark_staff if active_bookmark_staff in staff_vals else ("水原" if "水原" in staff_vals else staff_vals[0])
        if st.session_state.get("prop_current_operator") not in staff_vals:
            st.session_state["prop_current_operator"] = _prop_def_op
        cur_op_user = st.selectbox(
            "👤 操作ユーザー（いいね・コメント用）",
            staff_vals,
            key="prop_current_operator"
        )
    _prop_nb_sig = f"{len(proposals_list)}|{drive_cache_updated_at}|{sum(len(p.get('comments') or []) for p in proposals_list)}"
    if st.session_state.get("_prop_nb_md_sig") != _prop_nb_sig:
        st.session_state["_prop_nb_md_sig"] = _prop_nb_sig
        st.session_state.pop("_prop_nb_md_text", None)
    with c_sync_p3:
        st.write("")
        if st.session_state.get("_prop_nb_md_text"):
            st.download_button(
                "💾 全履歴台帳(.md)を保存",
                data=st.session_state["_prop_nb_md_text"].encode("utf-8"),
                file_name=f"商品提案_全履歴台帳_{_now_jst_safe().strftime('%Y%m%d')}.md",
                mime="text/markdown",
                type="primary",
                use_container_width=True,
                key="dl_prop_nb_md_go",
            )
        else:
            if st.button(
                "📘 Notebook用 全履歴台帳(.md)",
                use_container_width=True,
                key="prep_prop_nb_md_btn",
                help="全提案のID・提案年月・提案者・ステータス・メモ・社内コメント全文を1本のMarkdown台帳として出力します。Gemini Notebookの台帳ソースを差し替えると過去提案を即検索できます。",
            ):
                st.session_state["_prop_nb_md_text"] = build_proposals_notebook_markdown(proposals_list, drive_cache_updated_at)
                st.rerun()
    with c_sync_p4:
        st.write("")
        if st.button("🔄 再読込", use_container_width=True, key="reload_prop_drive_cache", help="Googleドライブから最新の商品提案データを再取得します"):
            sync_all_from_gdrive(force=True)
            clear_all_app_caches()
            st.rerun()

    if st.session_state.get("_prop_nb_md_text"):
        with st.expander("📋 商品提案 全履歴台帳(.md) プレビュー（Gemini Notebookへ差し替え・コピー可）", expanded=False):
            st.caption("💡 Gemini Notebook の『商品企画・リサーチ整理』ノートブックにある旧台帳を消してこの `.md` に差し替えると、最新のステータス・コメント込みで「いつ誰が何を提案したか」を即検索できます。")
            st.code(st.session_state["_prop_nb_md_text"][:18000], language="markdown")

    with st.expander("➕ 新しい商品提案を登録する（Excelは自動で1ページPDFに変換されます）", expanded=False):
        with st.form("new_proposal_form", clear_on_submit=True):
            existing_nums = [int(re.sub(r'\D', '', str(p.get("prop_id", "0"))) or 0) for p in proposals_list if str(p.get("prop_id", "")).startswith("P")]
            next_id = f"P{(max(existing_nums) + 1 if existing_nums else 1):03d}"

            nc1, nc2, nc3, nc4 = st.columns([1.0, 2.2, 1.2, 1.3])
            with nc1: new_pid = st.text_input("提案ID", value=next_id)
            with nc2: new_pname = st.text_input("提案商品名", placeholder="例: シリカゲル乾燥剤")
            _np_staff_vals = list(STAFF_MAP.values())
            _np_def_idx = _np_staff_vals.index(active_bookmark_staff) if active_bookmark_staff in _np_staff_vals else (7 if len(_np_staff_vals) > 7 else 0)
            with nc3: new_pstaff = st.selectbox("提案者", _np_staff_vals, index=_np_def_idx)
            with nc4: new_pstat = st.selectbox("初期ステータス", PROPOSAL_STATUS_LIST, index=0)

            nc5, nc6 = st.columns([2.5, 1.5])
            with nc5: new_pmemo = st.text_input("概要・ポイント・社内サーバーパス等", placeholder="例: 想定下代480円 / サーバー場所: \\\\server\\企画\\...")
            with nc6: new_ptarget = st.text_input("目標確認・発売時期", placeholder="例: 2026-12")

            up_prop_files = st.file_uploader("📎 提案書（Excel / PDF / 画像・複数同時OK）", type=["xlsx", "xls", "pdf", "png", "jpg", "jpeg"], accept_multiple_files=True)
            split_sheets_on_reg = st.checkbox("📑 Excelに複数シートがある場合、シートごとに個別提案として登録する", value=True)

            if st.form_submit_button("✅ 商品提案を登録する", type="primary", use_container_width=True):
                if not new_pname.strip():
                    st.warning("提案商品名を入力してください。")
                else:
                    img_f, xls_f, pdf_f = "", "", ""
                    saved_xls_path = ""
                    for uf in (up_prop_files or []):
                        ext = os.path.splitext(uf.name)[1].lower()
                        save_fn = f"proposal_{new_pid.strip()}{ext}"
                        save_p = os.path.join(GDRIVE_SYNC_DIR, save_fn)
                        with open(save_p, "wb") as f_o:
                            f_o.write(uf.getbuffer())
                        upload_file_to_gdrive(save_p, save_fn)

                        if ext in (".png", ".jpg", ".jpeg"):
                            img_f = save_fn
                        elif ext == ".pdf":
                            pdf_f = save_fn
                        elif ext in (".xlsx", ".xls"):
                            xls_f = save_fn
                            saved_xls_path = save_p

                    reg_sheets = []
                    if split_sheets_on_reg and saved_xls_path and os.path.exists(saved_xls_path):
                        try:
                            reg_sheets = pd.ExcelFile(saved_xls_path).sheet_names
                        except Exception:
                            reg_sheets = []

                    now_str = datetime.now().strftime("%Y/%m/%d %H:%M")
                    if len(reg_sheets) > 1:
                        new_regs = []
                        for s_idx, s_name in enumerate(reg_sheets, 1):
                            new_regs.append({
                                "prop_id": f"{new_pid.strip()}-S{s_idx:02d}",
                                "prod_name": f"{s_name}（{new_pname.strip()}）",
                                "sheet_name": s_name,
                                "staff": new_pstaff,
                                "status": new_pstat,
                                "target_date": new_ptarget.strip(),
                                "memo": new_pmemo.strip(),
                                "comments": [],
                                "likes": [],
                                "img_file": img_f,
                                "excel_file": xls_f,
                                "pdf_file": pdf_f,
                                "updated_at": now_str
                            })
                        merge_and_save_proposals(upsert_items=new_regs, insert_front=True)
                        st.success(f"✅ {len(reg_sheets)} シート分を個別の提案としてマージ登録しました！")
                    else:
                        new_reg = {
                            "prop_id": new_pid.strip(),
                            "prod_name": new_pname.strip(),
                            "sheet_name": reg_sheets[0] if reg_sheets else "",
                            "staff": new_pstaff,
                            "status": new_pstat,
                            "target_date": new_ptarget.strip(),
                            "memo": new_pmemo.strip(),
                            "comments": [],
                            "likes": [],
                            "img_file": img_f,
                            "excel_file": xls_f,
                            "pdf_file": pdf_f,
                            "updated_at": now_str
                        }
                        merge_and_save_proposals(upsert_items=[new_reg], insert_front=True)
                        st.success(f"✅ 【{new_pid}】{new_pname} をマージ登録しました！")
                    time.sleep(0.4)
                    st.rerun()

    with st.expander("🏆 報奨金ポイント自動集計（担当者別・月別｜提出1P / 継続検討10P / 商品化25P / ヒット50P）", expanded=False):
        if proposals_list:
            pt_rows = []
            for p in proposals_list:
                st_nm = p.get("status", "起案中")
                pt_val = PROPOSAL_POINT_MAP.get(st_nm, 1)
                pt_rows.append({
                    "提案者": p.get("staff", "未設定") or "未設定",
                    "年月": _get_proposal_ym(p),
                    "ステータス": st_nm,
                    "ポイント": pt_val,
                    "報奨金額(円)": pt_val * 100
                })
            pt_df = pd.DataFrame(pt_rows)

            pt_tab1, pt_tab2 = st.tabs(["👤 担当者別 累計ポイント", "📅 月別 × 担当者別 ポイント表"])
            with pt_tab1:
                staff_pt_agg = pt_df.groupby("提案者", as_index=False).agg(
                    提出件数=("ステータス", "count"),
                    継続検討数=("ポイント", lambda s: int((s == 10).sum())),
                    商品化数=("ポイント", lambda s: int((s == 25).sum())),
                    ヒット数=("ポイント", lambda s: int((s == 50).sum())),
                    獲得ポイント=("ポイント", "sum"),
                    報奨金見込_円=("報奨金額(円)", "sum")
                ).sort_values("獲得ポイント", ascending=False).reset_index(drop=True)
                staff_pt_agg.insert(0, "順位", range(1, len(staff_pt_agg) + 1))
                staff_pt_agg.rename(columns={"報奨金見込_円": "報奨金見込(円)"}, inplace=True)
                render_universal_table(staff_pt_agg, max_h=340)
                st.download_button(
                    "📥 担当者別ポイント集計をExcel保存",
                    data=generate_excel_bytes(staff_pt_agg, "担当者別ポイント集計"),
                    file_name=f"商品提案_報奨金ポイント集計_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_prop_points_staff"
                )
            with pt_tab2:
                ym_piv = pt_df.pivot_table(index="提案者", columns="年月", values="ポイント", aggfunc="sum", fill_value=0)
                ym_piv["合計P"] = ym_piv.sum(axis=1)
                ym_piv["報奨金見込(円)"] = ym_piv["合計P"] * 100
                ym_piv = ym_piv.sort_values("合計P", ascending=False).reset_index()
                render_universal_table(ym_piv, max_h=340)
        else:
            st.info("集計対象の提案データがありません。")

    stale_threshold_days = 14
    stale_count_all = sum(
        1 for p in proposals_list
        if (_get_proposal_stale_days(p) is not None and _get_proposal_stale_days(p) >= stale_threshold_days)
    )
    stat_counts = {s: sum(1 for p in proposals_list if p.get("status") == s) for s in PROPOSAL_STATUS_LIST}
    st.markdown(f"""
    <div class="total-card">
        <b>全提案数:</b> <span style="color:#1a73e8; font-size:16px; font-weight:bold;">{len(proposals_list)} 件</span> &nbsp;|&nbsp;
        起案中: <b>{stat_counts['起案中']}</b> &nbsp;|&nbsp;
        市場調査中: <b style="color:#0284c7;">{stat_counts['市場調査中']}</b> &nbsp;|&nbsp;
        原価・仕様検討: <b>{stat_counts['原価・仕様検討']}</b> &nbsp;|&nbsp;
        サンプル確認: <b>{stat_counts['サンプル確認']}</b> &nbsp;|&nbsp;
        営業預かり: <b style="color:#7c3aed;">{stat_counts['営業預かり']}</b> &nbsp;|&nbsp;
        上長確認: <b style="color:#ea580c;">{stat_counts['上長確認']}</b> &nbsp;|&nbsp;
        採用・商品化: <b style="color:#16a34a;">{stat_counts['採用・商品化']}</b> &nbsp;|&nbsp;
        ヒット: <b style="color:#d97706;">{stat_counts['ヒット商品化']}</b> &nbsp;|&nbsp;
        見送り: <b>{stat_counts['見送り']}</b> &nbsp;|&nbsp;
        <span style="color:#dc2626; font-weight:bold;">⚠️ 滞留({stale_threshold_days}日以上): {stale_count_all} 件</span>
    </div>
    """, unsafe_allow_html=True)

    pf1, pf2, pf3, pf4 = st.columns([1.2, 1.2, 1.8, 1.1])
    with pf1:
        f_pstaff = st.selectbox("👤 提案者で絞り込み", ["（すべて）"] + list(STAFF_MAP.values()) + ["未設定"], key="prop_filt_staff")
    with pf2:
        f_pstat = st.selectbox("🚦 進捗ステータスで絞り込み", ["（すべて）"] + PROPOSAL_STATUS_LIST, key="prop_filt_stat")
    with pf3:
        f_pkw = st.text_input("🔍 商品名・ID・メモ・コメントで検索", placeholder="キーワードを入力...", key="prop_filt_kw")
    with pf4:
        st.write("")
        only_stale_chk = st.checkbox(f"⚠️ 滞留({stale_threshold_days}日+)のみ", value=False, key="prop_only_stale")

    children_by_parent = {}
    parent_items = []
    for p in proposals_list:
        par_id = str(p.get("parent_id", "") or "").strip()
        if par_id:
            children_by_parent.setdefault(par_id, []).append(p)
        else:
            parent_items.append(p)

    collapsed_parents = st.session_state.setdefault("collapsed_prop_parents", set())
    expanded_parents = {pid for pid in children_by_parent.keys() if pid not in collapsed_parents}

    def _build_row_dict(p_obj, is_child=False, is_excel_parent=False):
        s_days = _get_proposal_stale_days(p_obj)
        is_stale = (s_days is not None and s_days >= stale_threshold_days)
        d_ext = str(p_obj.get("drive_ext", "")).upper()
        has_pdf = "📄" if (p_obj.get("pdf_file") or d_ext == "PDF") else "-"
        has_img = "🖼️" if (p_obj.get("img_file") or d_ext in ("PNG", "JPG", "JPEG")) else "-"
        has_xls = "📊" if (p_obj.get("excel_file") or d_ext in ("XLSX", "XLS")) else "-"

        st_label = p_obj.get("status", "起案中")
        if is_stale:
            st_label = f"⚠️ {st_label} ({s_days}日滞留)"

        likes_cnt = len(p_obj.get("likes", []) or [])
        cm_list = p_obj.get("comments", []) or []
        latest_memo = cm_list[-1]["text"] if cm_list else p_obj.get("memo", "")
        if cm_list:
            latest_memo = f"💬({len(cm_list)}) {cm_list[-1].get('author','')}: {latest_memo}"

        return {
            "_is_child": is_child,
            "_is_excel_parent": is_excel_parent,
            "_raw_status": p_obj.get("status", "起案中"),
            "商品コード": str(p_obj.get("prop_id", "")),
            "提案商品名": p_obj.get("prod_name", ""),
            "提案者": p_obj.get("staff", ""),
            "進捗ステータス": st_label,
            "👍": f"👍{likes_cnt}" if likes_cnt > 0 else "-",
            "P": PROPOSAL_POINT_MAP.get(p_obj.get("status", "起案中"), 1),
            "資料": f"{has_pdf} / {has_img} / {has_xls}",
            "目標時期": p_obj.get("target_date", ""),
            "進捗メモ": latest_memo,
            "更新日時": p_obj.get("updated_at", "")
        }

    tree_rows = []
    filtered_ids = []
    for p in parent_items:
        pid_str = str(p.get("prop_id", ""))
        my_children = children_by_parent.get(pid_str, [])

        def _match_filter(obj):
            if f_pstaff != "（すべて）" and obj.get("staff") != f_pstaff:
                return False
            if f_pstat != "（すべて）" and obj.get("status") != f_pstat:
                return False
            if f_pkw.strip():
                kw_low = f_pkw.strip().lower()
                cm_txt = " ".join(str(c.get("text", "")) + " " + str(c.get("author", "")) for c in (obj.get("comments") or []))
                hay = f"{obj.get('prop_id','')} {obj.get('prod_name','')} {obj.get('staff','')} {obj.get('status','')} {obj.get('memo','')} {obj.get('target_date','')} {cm_txt}".lower()
                if kw_low not in hay:
                    return False
            if only_stale_chk:
                sd = _get_proposal_stale_days(obj)
                if not (sd is not None and sd >= stale_threshold_days):
                    return False
            return True

        matched_children = [ch for ch in my_children if _match_filter(ch)]
        if not _match_filter(p) and not matched_children:
            continue

        d_ext = str(p.get("drive_ext", "")).upper()
        is_excel_par = bool(p.get("excel_file")) or d_ext in ("XLSX", "XLS") or bool(my_children)

        tree_rows.append(_build_row_dict(p, is_child=False, is_excel_parent=is_excel_par))
        if not is_excel_par:
            filtered_ids.append(pid_str)

        if pid_str in expanded_parents:
            show_chs = matched_children if (f_pstat != "（すべて）" or f_pkw.strip() or only_stale_chk) else my_children
            for ch in show_chs:
                tree_rows.append(_build_row_dict(ch, is_child=True, is_excel_parent=False))
                filtered_ids.append(str(ch.get("prop_id", "")))

    if tree_rows:
        st.caption("💡 Excelの親コード（**▶ 提案ID**）をクリックすると配下のシート名が展開されます。シート名をクリックすると下に1ページ資料が表示されます。")
        clicked_prop = render_proposal_tree_table(
            tree_rows,
            expanded_ids=expanded_parents,
            selected_pid=st.session_state.get("selected_prop_id", ""),
            comp_key="proposal_tree_tbl_v1",
            max_h=380
        )

        if clicked_prop and isinstance(clicked_prop, dict):
            last_pr_ts = st.session_state.get("_last_prop_click_ts", 0)
            cur_pr_ts = clicked_prop.get("ts", 0)
            if cur_pr_ts != last_pr_ts:
                st.session_state["_last_prop_click_ts"] = cur_pr_ts

                # プルダウンからステータスが変更された場合
                if clicked_prop.get("action") == "status":
                    t_pid = str(clicked_prop.get("pid", ""))
                    new_st = str(clicked_prop.get("status", ""))
                    if t_pid and new_st in PROPOSAL_STATUS_LIST:
                        merge_and_save_proposals(status_update=(t_pid, new_st, _now_jst_safe().strftime("%Y/%m/%d %H:%M")))
                        st.rerun()

                elif clicked_prop.get("sku"):
                    clicked_sku = str(clicked_prop["sku"])

                    if clicked_sku.startswith("TOGGLE::"):
                        t_pid = clicked_sku.replace("TOGGLE::", "", 1)
                        if t_pid in children_by_parent:
                            if t_pid in collapsed_parents:
                                collapsed_parents.remove(t_pid)
                            else:
                                collapsed_parents.add(t_pid)
                        else:
                            collapsed_parents.discard(t_pid)
                            par_obj = next((x for x in proposals_list if str(x.get("prop_id")) == t_pid), None)
                            if par_obj:
                                _, xlss, _ = find_proposal_attachments_all(
                                    t_pid, par_obj.get("img_file", ""), par_obj.get("excel_file", ""), par_obj.get("pdf_file", "")
                                )
                                ep_target = xlss[0] if xlss else ""
                                if not ep_target and par_obj.get("drive_rel_path"):
                                    with st.spinner("☁️ Excelのシート一覧を取得しています..."):
                                        ep_target = _fetch_proposal_file_from_gdrive(par_obj["drive_rel_path"])
                                if ep_target and os.path.exists(ep_target):
                                    try:
                                        s_names = pd.ExcelFile(ep_target).sheet_names
                                        new_children = []
                                        for s_i, s_nm in enumerate(s_names, 1):
                                            new_ch = dict(par_obj)
                                            new_ch["prop_id"] = f"{t_pid}-S{s_i:02d}"
                                            new_ch["parent_id"] = t_pid
                                            new_ch["sheet_name"] = s_nm
                                            new_ch["prod_name"] = s_nm
                                            new_ch["comments"] = []
                                            new_ch["likes"] = []
                                            new_children.append(new_ch)
                                        if new_children:
                                            merge_and_save_proposals(upsert_items=new_children)
                                    except Exception as e_sh:
                                        st.error(f"シート読込エラー: {e_sh}")
                        st.rerun()
                    else:
                        st.session_state["selected_prop_id"] = clicked_sku
                        st.rerun()

        sel_pid = st.session_state.get("selected_prop_id")
        if sel_pid:
            st.divider()
            render_proposal_detail_panel(
                sel_pid,
                filtered_ids=filtered_ids,
                current_user=cur_op_user,
                stale_threshold=stale_threshold_days
            )
    else:
        st.info("条件に一致する商品提案がありません。検索条件を変更するか、上の「➕ 新しい商品提案を登録する」から追加してください。")
    st.stop()
# ========================================================
# ★ 🔍 Amazon売れ筋リサーチ（高速Parquetキャッシュ＋部分再描画版）
# ========================================================
AMZ_RESEARCH_DIR = os.path.join(GDRIVE_SYNC_DIR, "amazon_research")
os.makedirs(AMZ_RESEARCH_DIR, exist_ok=True)
AMZ_RESEARCH_PQ = os.path.join(GDRIVE_SYNC_DIR, "_amz_research_cache.parquet")
AMZ_RESEARCH_META = os.path.join(GDRIVE_SYNC_DIR, "_amz_research_meta.json")

_SS_KEEP_COLS = {
    "ASIN", "親ASIN", "ブランド", "BuyBoxセラー", "タイトル", "強み", "製品概要",
    "親カテゴリー", "子カテゴリー", "カテゴリー", "URL", "メイン画像",
    "月間販売数", "月間販売額(円)", "価格(円)",
    "月間販売数前月比成長率", "月間販売数前年比成長率",
    "評価値", "評価数", "月間評価値増加数", "FBA(円)", "粗利益",
    "LQS", "セラー数", "バリエーション数", "出品日付",
    "商品サイズ区分", "梱包サイズ", "重量", "A+ページ", "動画紹介", "セラー所在地"
}


def _clean_ss_pct(val):
    if pd.isna(val):
        return 0.0
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "-"):
        return 0.0
    has_pct = "%" in s
    num = clean_num(s)
    return num if has_pct else (num * 100.0 if abs(num) <= 20 else num)


def _format_amz_file_label(fname):
    """ファイル名から表示用グループ名を生成（商品リサーチ系は '商品リサーチ-YYYY年M月' に統一）"""
    stem = os.path.splitext(os.path.basename(str(fname)))[0].strip()
    if "商品リサーチ" in stem:
        m = re.search(r'(20\d{2})\s*[.\-_/年]\s*(1[0-2]|0?[1-9])(?!\d)', stem)
        if not m:
            m = re.search(r'(20\d{2})(1[0-2]|0[1-9])(?!\d)', stem)
        if m:
            return f"商品リサーチ-{int(m.group(1))}年{int(m.group(2))}月"
    return stem


def _vec_clean_num(series):
    """数万行のSellerSprite列をPythonループではなくCレベル正規表現＋to_numericで20倍高速変換"""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    s = series.fillna("").astype(str).str.replace(r'[^\d.\-]', '', regex=True)
    return pd.to_numeric(s, errors="coerce").fillna(0.0)


def _vec_clean_ss_pct(series):
    if pd.api.types.is_numeric_dtype(series):
        num = pd.to_numeric(series, errors="coerce").fillna(0.0)
        return num.where(num.abs() > 20, num * 100.0)
    s = series.fillna("").astype(str).str.strip()
    has_pct = s.str.contains("%", regex=False, na=False)
    num = pd.to_numeric(s.str.replace(r'[^\d.\-]', '', regex=True), errors="coerce").fillna(0.0)
    return num.where(has_pct | (num.abs() > 20), num * 100.0)


def _parse_one_sellersprite_excel(args_tuple):
    bn, fp = args_tuple
    def _keep_col_fn(c_name):
        return re.sub(r'[\u200b-\u200d\ufeff]', '', str(c_name)).strip() in _SS_KEEP_COLS
    try:
        with pd.ExcelFile(fp) as xls:
            target_sh = next((s for s in xls.sheet_names if ("Competitor" in s or "Product" in s)), xls.sheet_names[0])
            raw = pd.read_excel(xls, sheet_name=target_sh, usecols=_keep_col_fn)
        if raw.empty:
            return None
        raw.columns = [re.sub(r'[\u200b-\u200d\ufeff]', '', str(c)).strip() for c in raw.columns]
        if "ASIN" not in raw.columns:
            return None

        asin_s = raw["ASIN"].fillna("").astype(str).str.strip()
        valid_mask = asin_s.ne("") & ~asin_s.isin(["nan", "None"])
        if not valid_mask.any():
            return None
        raw = raw.loc[valid_mask]
        idx_valid = raw.index

        def _col(name, default=""):
            return raw[name] if name in raw.columns else pd.Series([default] * len(idx_valid), index=idx_valid)

        df_one = pd.DataFrame(index=idx_valid)
        df_one["ASIN"] = asin_s.loc[idx_valid]
        raw_parent = _col("親ASIN").fillna("").astype(str).str.strip()
        df_one["親ASIN"] = raw_parent.where(raw_parent.ne("") & ~raw_parent.isin(["nan", "None"]), df_one["ASIN"])
        for sc in ("ブランド", "BuyBoxセラー", "タイトル", "強み", "製品概要", "親カテゴリー", "子カテゴリー", "カテゴリー", "URL", "メイン画像"):
            df_one[sc] = _col(sc).fillna("").astype(str).str.strip()

        df_one["月間販売数"] = _vec_clean_num(_col("月間販売数")).round().astype("int32")
        df_one["月間販売額"] = _vec_clean_num(_col("月間販売額(円)")).round().astype("int64")
        df_one["価格"] = _vec_clean_num(_col("価格(円)")).round().astype("int32")
        df_one["前月比成長率"] = _vec_clean_ss_pct(_col("月間販売数前月比成長率")).round(1).astype("float32")
        df_one["前年比成長率"] = _vec_clean_ss_pct(_col("月間販売数前年比成長率")).round(1).astype("float32")

        df_one["評価値"] = _vec_clean_num(_col("評価値")).round(2).astype("float32")
        df_one["評価数"] = _vec_clean_num(_col("評価数")).round().astype("int32")
        df_one["月間レビュー増"] = _vec_clean_num(_col("月間評価値増加数")).round().astype("int32")
        df_one["FBA手数料"] = _vec_clean_num(_col("FBA(円)")).round().astype("int32")
        df_one["粗利率_SS"] = _vec_clean_ss_pct(_col("粗利益")).round(1).astype("float32")
        df_one["LQS"] = _vec_clean_num(_col("LQS")).round(1).astype("float32")
        df_one["セラー数"] = _vec_clean_num(_col("セラー数")).round().astype("int32")
        df_one["バリエーション数"] = _vec_clean_num(_col("バリエーション数")).round().astype("int32")

        df_one["出品日付"] = _col("出品日付").fillna("").astype(str).str.slice(0, 10)
        df_one["商品サイズ区分"] = _col("商品サイズ区分").fillna("").astype(str).str.strip()
        df_one["梱包サイズ"] = _col("梱包サイズ").fillna("").astype(str).str.strip()
        df_one["重量"] = _col("重量").fillna("").astype(str).str.strip()
        df_one["Aプラス"] = _col("A+ページ").fillna("").astype(str).str.strip()
        df_one["動画"] = _col("動画紹介").fillna("").astype(str).str.strip()
        df_one["セラー所在地"] = _col("セラー所在地").fillna("").astype(str).str.strip()
        df_one["元ファイル"] = bn
        df_one["表示グループ"] = _format_amz_file_label(bn)

        df_one["_search_blob"] = (
            df_one["タイトル"] + " " + df_one["強み"] + " " +
            df_one["製品概要"] + " " + df_one["子カテゴリー"] + " " + df_one["ASIN"]
        ).str.lower()
        return bn, df_one
    except Exception:
        return None


@st.cache_resource(show_spinner=False, max_entries=1)
def load_sellersprite_competitor_files(file_sig="", drive_excel_sig=""):
    """Parquetキャッシュを最優先利用（Drive Parquet直読も対応）し、変更時のみ並列＋ベクトル化で高速読込"""
    if os.path.exists(AMZ_RESEARCH_PQ) and os.path.exists(AMZ_RESEARCH_META):
        try:
            with open(AMZ_RESEARCH_META, "r", encoding="utf-8") as fm:
                meta_j = json.load(fm)
            sig_ok = (bool(file_sig) and meta_j.get("sig") == file_sig)
            drive_ok = (not file_sig) and (
                (bool(drive_excel_sig) and meta_j.get("drive_excel_sig") == drive_excel_sig)
                or (not drive_excel_sig and bool(meta_j.get("loaded_names")))
            )
            if sig_ok or drive_ok:
                cached_df = pd.read_parquet(AMZ_RESEARCH_PQ)
                if not cached_df.empty:
                    cached_df["出品日付_dt"] = pd.to_datetime(cached_df["出品日付"], errors="coerce")
                    return cached_df, meta_j.get("loaded_names", [])
        except Exception:
            pass

    search_files = []
    local_ss_dir = os.path.join(BASE_SHARE, "セラースプライト")
    for d in [AMZ_RESEARCH_DIR, local_ss_dir, GDRIVE_SYNC_DIR, BASE_SHARE, BASE_DIR]:
        if os.path.exists(d):
            if d in (AMZ_RESEARCH_DIR, local_ss_dir):
                for ext in ("*.xlsx", "*.xls"):
                    search_files.extend(glob.glob(os.path.join(d, ext)))
            else:
                for pat in ("*Competitor*.xlsx", "*Competitor*.xls", "*セラースプライト*.xlsx", "*Amazonリサーチ*.xlsx"):
                    search_files.extend(glob.glob(os.path.join(d, pat)))

    unique_files = {}
    for fp in search_files:
        bn = os.path.basename(fp)
        if bn.startswith("~$"):
            continue
        if bn not in unique_files or AMZ_RESEARCH_DIR in os.path.abspath(fp):
            unique_files[bn] = fp

    sorted_pairs = sorted(unique_files.items())
    if not sorted_pairs:
        if os.path.exists(AMZ_RESEARCH_PQ):
            try:
                cached_df = pd.read_parquet(AMZ_RESEARCH_PQ)
                if not cached_df.empty:
                    cached_df["出品日付_dt"] = pd.to_datetime(cached_df["出品日付"], errors="coerce")
                    lnames = []
                    if os.path.exists(AMZ_RESEARCH_META):
                        with open(AMZ_RESEARCH_META, "r", encoding="utf-8") as fm:
                            lnames = json.load(fm).get("loaded_names", [])
                    return cached_df, lnames or ["キャッシュ読込済"]
            except Exception:
                pass
        return pd.DataFrame(), []

    all_dfs = []
    loaded_names = []
    max_w = min(4, len(sorted_pairs))
    if max_w >= 2:
        with ThreadPoolExecutor(max_workers=max_w) as ex:
            results = list(ex.map(_parse_one_sellersprite_excel, sorted_pairs))
    else:
        results = [_parse_one_sellersprite_excel(sorted_pairs[0])]

    for res_one in results:
        if res_one is not None:
            bn, df_one = res_one
            all_dfs.append(df_one)
            loaded_names.append(bn)

    if not all_dfs:
        return pd.DataFrame(), []

    merged = pd.concat(all_dfs, ignore_index=True)
    merged = merged.sort_values(by=["月間販売数", "月間販売額"], ascending=[False, False]).reset_index(drop=True)

    # ディスクにParquetキャッシュ保存＋Driveの「セラースプライト」フォルダへ共有キャッシュを自動アップロード
    meta_payload = {
        "sig": file_sig,
        "drive_excel_sig": drive_excel_sig,
        "loaded_names": loaded_names,
    }
    try:
        merged.to_parquet(AMZ_RESEARCH_PQ, index=False)
        with open(AMZ_RESEARCH_META, "w", encoding="utf-8") as fm:
            json.dump(meta_payload, fm, ensure_ascii=False)
        if os.path.exists(local_ss_dir):
            try:
                merged.to_parquet(os.path.join(local_ss_dir, "_amz_research_cache.parquet"), index=False)
                with open(os.path.join(local_ss_dir, "_amz_research_meta.json"), "w", encoding="utf-8") as fm2:
                    json.dump(meta_payload, fm2, ensure_ascii=False)
            except Exception:
                pass
        elif drive_excel_sig and (not LOCAL_MEETING_MODE):
            try:
                upload_file_to_gdrive(AMZ_RESEARCH_PQ, "_amz_research_cache.parquet", subfolder_parts=["セラースプライト"])
                upload_file_to_gdrive(AMZ_RESEARCH_META, "_amz_research_meta.json", subfolder_parts=["セラースプライト"])
            except Exception:
                pass
    except Exception:
        pass

    merged["出品日付_dt"] = pd.to_datetime(merged["出品日付"], errors="coerce")
    gc.collect()
    return merged, loaded_names


@st.cache_data(show_spinner=False, max_entries=16, ttl=600)
def _get_amz_research_base_cached(res_len, file_sig, sel_file, dedup_variations):
    """対象データ選択・親ASIN/同一画像の重複除去・親カテゴリー件数集計をキャッシュ（操作ごとに数万行を再計算しない）"""
    base_df = res_df[res_df["表示グループ"] == sel_file] if sel_file != "（すべてのデータ合算）" else res_df
    base_df = base_df.drop_duplicates(subset=["ASIN"], keep="first")
    if dedup_variations and not base_df.empty:
        base_df = base_df.drop_duplicates(subset=["親ASIN"], keep="first")
        has_img_mask = base_df["メイン画像"].str.startswith("http", na=False)
        img_key = base_df["ブランド"].fillna("") + "||" + base_df["メイン画像"].fillna("")
        base_df = base_df.assign(_img_dedup_key=img_key.where(has_img_mask, base_df["ASIN"]))
        base_df = base_df.drop_duplicates(subset=["_img_dedup_key"], keep="first").drop(columns=["_img_dedup_key"])
    pcat_counts = base_df["親カテゴリー"].value_counts()
    pcat_map = {"（すべて）": None}
    for k, v in pcat_counts.items():
        if k:
            pcat_map[f"{k} ({v}件)"] = k
    return base_df, pcat_map


if view_type == '🔍 Amazon売れ筋リサーチ':
    st.markdown("#### 🔍 Amazon売れ筋リサーチ・商品発掘（セラースプライト連動）")
    _sync_sellersprite_from_gdrive(force=False)

    up_col1, up_col2, up_col3 = st.columns([2.1, 2.3, 1.1])
    with up_col1:
        with st.expander("📥 セラースプライトExcelを手動追加（任意）", expanded=False):
            up_ss_files = st.file_uploader(
                "Competitor / 商品リサーチ Excelを選択（複数可）",
                type=["xlsx", "xls"],
                accept_multiple_files=True,
                key="ss_competitor_uploader"
            )
            if up_ss_files:
                for uf in up_ss_files:
                    save_p = os.path.join(AMZ_RESEARCH_DIR, uf.name)
                    with open(save_p, "wb") as f_out:
                        f_out.write(uf.getbuffer())
                    upload_file_to_gdrive(save_p, uf.name, subfolder_parts=["セラースプライト"])
                _clear_sellersprite_caches_only()
                st.success(f"✅ {len(up_ss_files)} 件のリサーチExcelを保存・同期しました！")
                time.sleep(0.3)
                st.rerun()
    with up_col3:
        if st.button("🔄 最新Excelを取得", use_container_width=True, key="ss_manual_sync_btn", help="Googleドライブ『セラースプライト』から最新ファイルを再取得します"):
            with st.spinner("最新のリサーチデータを取得中..."):
                _sync_sellersprite_from_gdrive(force=True)
                _clear_sellersprite_caches_only()
            st.rerun()

    # ★修正：Excelファイル(.xlsx/.xls)のみ署名対象にする（_ss_sync_meta.jsonの更新でキャッシュが毎回壊れるバグを完全解消！）
    sig_list = []
    for chk_d in [AMZ_RESEARCH_DIR, os.path.join(BASE_SHARE, "セラースプライト")]:
        if os.path.exists(chk_d):
            for fn in sorted(os.listdir(chk_d)):
                if fn.startswith("~$") or not fn.lower().endswith((".xlsx", ".xls")):
                    continue
                fp = os.path.join(chk_d, fn)
                if os.path.isfile(fp):
                    sig_list.append(f"{fn}_{int(os.path.getmtime(fp))}_{os.path.getsize(fp)}")
    _ss_sig_str = "|".join(sig_list)
    _ss_drv_sig = str(st.session_state.get("_ss_drive_excel_sig", "") or "")
    res_df, loaded_file_names = load_sellersprite_competitor_files(_ss_sig_str, _ss_drv_sig)

    with up_col2:
        if loaded_file_names:
            st.info(
                f"⚡ 読込済み: **{len(res_df):,} 行**（{len(loaded_file_names)}件） ｜ "
                f"`{', '.join(loaded_file_names[:4])}{' ...' if len(loaded_file_names) > 4 else ''}`"
            )
        else:
            st.warning("まだセラースプライトのExcelが登録されていません。左の枠から追加するか、右上の「🔄 最新Excelを取得」を押してください。")
            st.stop()

    _frag_dec = getattr(st, "fragment", lambda fn: fn)

    @_frag_dec
    def _render_amz_research_interactive():
        p_col1, p_col2 = st.columns([3.8, 1.4])
        with p_col1:
            preset_choice = st.radio(
                "🎯 発掘プリセット（ワンクリック絞り込み）",
                [
                    "📋 すべて表示（標準）",
                    "🔥 売れ筋定番（月間1,000個以上）",
                    "🌱 発売1年以内の新星ヒット（直近1年出品 × 月間300個以上）",
                    "🛠️ 改良して勝てる隙間商品（月間300個以上 × 評価3.9以下）",
                    "📦 小型・軽量商材（送料コスト安・低単価向け）"
                ],
                horizontal=True,
                key="amz_res_preset_radio"
            )
        with p_col2:
            st.write("")
            dedup_variations = st.checkbox(
                "🔁 重複データ（親ASIN・同一画像）を非表示",
                value=True,
                key="amz_res_dedup_var"
            )

        # --- 階層連動フィルターバー（対象データ → 親カテゴリー → 子カテゴリー） ---
        top_f1, top_f2, top_f3 = st.columns([1.4, 1.3, 1.5])
        with top_f1:
            uniq_groups = [g for g in res_df["表示グループ"].dropna().unique().tolist() if str(g).strip()]
            ym_groups = []
            other_groups = []
            for g in uniq_groups:
                m_g = re.match(r'^商品リサーチ-(\d{4})年(\d{1,2})月$', str(g))
                if m_g:
                    ym_groups.append((int(m_g.group(1)), int(m_g.group(2)), g))
                else:
                    other_groups.append(g)
            ym_groups.sort(key=lambda x: (x[0], x[1]), reverse=True)
            sorted_groups = [x[2] for x in ym_groups] + sorted(other_groups)

            file_opts = ["（すべてのデータ合算）"] + sorted_groups
            if st.session_state.get("amz_res_file") not in file_opts:
                st.session_state["amz_res_file"] = "（すべてのデータ合算）"
            sel_file = st.selectbox("📁 ① 対象データ（年月 / ショップ）", file_opts, key="amz_res_file")

        base_df, pcat_map = _get_amz_research_base_cached(len(res_df), _ss_sig_str or _ss_drv_sig, sel_file, dedup_variations)

        with top_f2:
            pcat_opts = list(pcat_map.keys())
            if st.session_state.get("amz_res_pcat") not in pcat_opts:
                st.session_state["amz_res_pcat"] = "（すべて）"
            sel_pcat_lbl = st.selectbox("🗂️ ② 親カテゴリー（件数順）", pcat_opts, key="amz_res_pcat")

        sel_pcat_val = pcat_map.get(sel_pcat_lbl)
        pcat_df = base_df[base_df["親カテゴリー"] == sel_pcat_val] if sel_pcat_val else base_df

        with top_f3:
            subcat_counts = pcat_df["子カテゴリー"].value_counts()
            subcat_map = {"（すべて）": None}
            for k, v in subcat_counts.items():
                if k:
                    subcat_map[f"{k} ({v}件)"] = k
            subcat_opts = list(subcat_map.keys())
            if st.session_state.get("amz_res_subcat") not in subcat_opts:
                st.session_state["amz_res_subcat"] = "（すべて）"
            sel_subcat_lbl = st.selectbox("📂 ③ 子カテゴリー（親に連動）", subcat_opts, key="amz_res_subcat")

        sel_subcat_val = subcat_map.get(sel_subcat_lbl)
        cat_df = pcat_df[pcat_df["子カテゴリー"] == sel_subcat_val] if sel_subcat_val else pcat_df

        # --- 詳細フィルターバー ---
        rf1, rf2, rf3 = st.columns([2.2, 1.4, 1.2])
        with rf1:
            kw_search = st.text_input(
                "🔍 キーワード検索（商品名・強み・製品概要を横断検索｜スペース区切りでAND検索）",
                placeholder="例: 簡易トイレ / 防犯 / 耐震 / 排水口 / 日本製...",
                key="amz_res_kw"
            )
        with rf2:
            brand_opts = ["（すべて）"] + sorted([b for b in cat_df["ブランド"].unique() if b])
            if st.session_state.get("amz_res_brand") not in brand_opts:
                st.session_state["amz_res_brand"] = "（すべて）"
            sel_brand = st.selectbox("🏷️ ブランド / ショップ", brand_opts, key="amz_res_brand")
        with rf3:
            sort_by_col = st.selectbox(
                "🔃 並び順",
                ["月間販売数（多い順）", "月間販売額（高い順）", "出品日付（新しい順）", "月間レビュー増（多い順）", "前月比成長率（高い順）", "価格（安い順）", "価格（高い順）"],
                key="amz_res_sort"
            )

        rf5, rf6, rf7, rf8, rf9 = st.columns([1.0, 1.0, 1.0, 1.0, 1.0])
        with rf5:
            min_sales_qty = st.number_input("月間販売数（下限）", min_value=0, value=0, step=100, key="amz_res_min_qty")
        with rf6:
            min_price = st.number_input("価格 下限（円）", min_value=0, value=0, step=100, key="amz_res_min_p")
        with rf7:
            max_price = st.number_input("価格 上限（0=無制限）", min_value=0, value=0, step=500, key="amz_res_max_p")
        with rf8:
            max_rating = st.number_input("評価値 上限（0=無制限）", min_value=0.0, max_value=5.0, value=0.0, step=0.1, key="amz_res_max_rt")
        with rf9:
            sel_loc = st.selectbox("🌏 セラー所在地", ["（すべて）", "🇯🇵 日本(JP)のみ", "🇨🇳 中国(CN系)のみ"], key="amz_res_loc")

        # フィルタリング適用
        w_df = cat_df
        if preset_choice.startswith("🔥"):
            w_df = w_df[w_df["月間販売数"] >= 1000]
        elif preset_choice.startswith("🌱"):
            one_yr_ago = pd.Timestamp.now() - pd.Timedelta(days=365)
            w_df = w_df[(w_df["出品日付_dt"] >= one_yr_ago) & (w_df["月間販売数"] >= 300)]
        elif preset_choice.startswith("🛠️"):
            w_df = w_df[(w_df["月間販売数"] >= 300) & (w_df["評価値"] > 0) & (w_df["評価値"] <= 3.9)]
        elif preset_choice.startswith("📦"):
            w_df = w_df[w_df["商品サイズ区分"].str.contains("小型", na=False)]

        if sel_brand != "（すべて）":
            w_df = w_df[w_df["ブランド"] == sel_brand]
        if sel_loc == "🇯🇵 日本(JP)のみ":
            w_df = w_df[w_df["セラー所在地"] == "JP"]
        elif sel_loc == "🇨🇳 中国(CN系)のみ":
            w_df = w_df[w_df["セラー所在地"].str.startswith("CN", na=False)]

        if min_sales_qty > 0:
            w_df = w_df[w_df["月間販売数"] >= int(min_sales_qty)]
        if min_price > 0:
            w_df = w_df[w_df["価格"] >= int(min_price)]
        if max_price > 0:
            w_df = w_df[w_df["価格"] <= int(max_price)]
        if max_rating > 0:
            w_df = w_df[(w_df["評価値"] > 0) & (w_df["評価値"] <= float(max_rating))]

        if kw_search.strip():
            kws = [k.strip().lower() for k in re.split(r'[\s ,、]+', kw_search.strip()) if k.strip()]
            blob = w_df["_search_blob"] if "_search_blob" in w_df.columns else (w_df["タイトル"].fillna("") + " " + w_df["強み"].fillna("")).str.lower()
            mask_kw = pd.Series(True, index=w_df.index)
            for k in kws:
                mask_kw &= blob.str.contains(k, regex=False, na=False)
            w_df = w_df[mask_kw]

        sort_map = {
            "月間販売数（多い順）": (["月間販売数", "月間販売額"], [False, False]),
            "月間販売額（高い順）": (["月間販売額", "月間販売数"], [False, False]),
            "出品日付（新しい順）": (["出品日付_dt", "月間販売数"], [False, False]),
            "月間レビュー増（多い順）": (["月間レビュー増", "月間販売数"], [False, False]),
            "前月比成長率（高い順）": (["前月比成長率", "月間販売数"], [False, False]),
            "価格（安い順）": (["価格", "月間販売数"], [True, False]),
            "価格（高い順）": (["価格", "月間販売数"], [False, False]),
        }
        s_cols, s_asc = sort_map.get(sort_by_col, (["月間販売数"], [False]))
        w_df = w_df.sort_values(by=s_cols, ascending=s_asc, na_position="last").reset_index(drop=True)

        tot_hit = len(w_df)
        tot_mo_qty = int(w_df["月間販売数"].sum()) if tot_hit > 0 else 0
        tot_mo_sales = int(w_df["月間販売額"].sum()) if tot_hit > 0 else 0
        avg_price = int(w_df["価格"].mean()) if tot_hit > 0 else 0

        filter_sig = f"{sel_file}|{sel_pcat_val}|{sel_subcat_val}|{sel_brand}|{sel_loc}|{preset_choice}|{dedup_variations}|{kw_search}|{min_sales_qty}|{min_price}|{max_price}|{max_rating}|{sort_by_col}"

        sc1, sc2, sc3 = st.columns([3.2, 1.05, 1.25])
        with sc1:
            st.markdown(f"""
            <div class="total-card" style="margin-bottom:0;">
                <b>該当商品数:</b> <span style="color:#1a73e8; font-size:16px; font-weight:bold;">{tot_hit:,} 件</span> &nbsp;|&nbsp;
                <b>月間販売数 合計:</b> <span style="font-weight:bold;">{tot_mo_qty:,} 個</span> &nbsp;|&nbsp;
                <b>月間販売額 合計:</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">¥{tot_mo_sales:,}</span> &nbsp;|&nbsp;
                <b>平均販売価格:</b> ¥{avg_price:,}
            </div>
            """, unsafe_allow_html=True)
        with sc2:
            if tot_hit > 0:
                # 押されたときだけExcelを生成（普段のページ送りで無駄なExcel生成をしない）
                if st.session_state.get("_amz_xls_sig") == filter_sig and st.session_state.get("_amz_xls_bytes"):
                    st.download_button(
                        "💾 Excel保存",
                        data=st.session_state["_amz_xls_bytes"],
                        file_name=f"Amazon売れ筋リサーチ_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
                else:
                    if st.button("📥 Excel出力", use_container_width=True, key="amz_prep_excel_btn"):
                        exp_df = w_df.drop(columns=["出品日付_dt", "_search_blob"], errors="ignore")
                        st.session_state["_amz_xls_bytes"] = generate_excel_bytes(exp_df, "Amazon売れ筋リサーチ")
                        st.session_state["_amz_xls_sig"] = filter_sig
                        st.rerun()
        with sc3:
            if tot_hit > 0:
                _res_tag = re.sub(r'[\/:*?"<>|\s]+', '_', (kw_search.strip() or sel_subcat_val or sel_pcat_val or "市場分析"))[:24]
                if st.session_state.get("_amz_nb_md_sig") == filter_sig and st.session_state.get("_amz_nb_md_text"):
                    st.download_button(
                        "💾 AI企画用(.md)保存",
                        data=st.session_state["_amz_nb_md_text"].encode("utf-8"),
                        file_name=f"Amazonリサーチ_{_res_tag}_{_now_jst_safe().strftime('%Y%m%d')}.md",
                        mime="text/markdown",
                        type="primary",
                        use_container_width=True,
                        key="amz_dl_nb_md_go",
                    )
                else:
                    if st.button(
                        "📘 AI・Notebook用(.md)",
                        use_container_width=True,
                        key="amz_prep_nb_md_btn",
                        help="絞り込んだ売れ筋上位商品の価格・販売数・評価・強み・概要をMarkdown出力します。Gemini Notebookに入れて商品企画・競合弱点分析に使えます。",
                    ):
                        _cond_r = {
                            "file": sel_file,
                            "preset": preset_choice,
                            "pcat": sel_pcat_val or "すべて",
                            "subcat": sel_subcat_val or "すべて",
                            "kw": kw_search.strip(),
                            "brand": sel_brand,
                            "loc": sel_loc,
                            "sort": sort_by_col,
                        }
                        st.session_state["_amz_nb_md_text"] = build_amazon_research_notebook_markdown(w_df, _cond_r)
                        st.session_state["_amz_nb_md_sig"] = filter_sig
                        st.rerun()

        if st.session_state.get("_amz_nb_md_sig") == filter_sig and st.session_state.get("_amz_nb_md_text"):
            with st.expander("📋 Amazon売れ筋リサーチ AI企画用(.md) プレビュー（コピー可）", expanded=False):
                st.code(st.session_state["_amz_nb_md_text"][:18000], language="markdown")

        st.write("")
        if tot_hit == 0:
            st.info("条件に一致する商品がありません。フィルター条件を緩めてみてください。")
            return

        # st.tabsの代わりに表示切替ラジオを使用（選択中のビューだけ描画して高速化）
        view_sub_mode = st.radio(
            "表示形式",
            [
                "🖼️ 画像付きカード一覧",
                f"📊 データ一覧テーブル（全 {tot_hit:,} 件）",
                "📂 子カテゴリー別 売れ筋集計"
            ],
            horizontal=True,
            label_visibility="collapsed",
            key="amz_res_view_sub_mode"
        )

        if view_sub_mode.startswith("🖼️"):
            c_pg1, c_pg2 = st.columns([1.3, 3.7])
            with c_pg1:
                card_limit = st.selectbox("1ページの表示件数", [20, 40, 60, 100], index=0, key="amz_card_limit")
            with c_pg2:
                st.caption("💡 気になった商品の **「💡 企画提案へ送る」** を押すと、「💡 商品提案・進捗管理」にライバルの強み・参考価格・Amazon URL付きで起案データが作成されます。")

            page_sig = f"{filter_sig}|{card_limit}"
            if st.session_state.get("_amz_card_page_sig") != page_sig:
                st.session_state["_amz_card_page_sig"] = page_sig
                st.session_state["amz_card_page"] = 1

            total_pages = max(1, (tot_hit + int(card_limit) - 1) // int(card_limit))
            cur_page = max(1, min(int(st.session_state.get("amz_card_page", 1)), total_pages))
            st.session_state["amz_card_page"] = cur_page

            start_idx = (cur_page - 1) * int(card_limit)
            end_idx = min(start_idx + int(card_limit), tot_hit)

            if st.session_state.pop("_amz_scroll_top", False):
                components.html(
                    f"""
                    <script>
                    (function() {{
                        // {cur_page}_{time.time()}
                        function scrollToTop() {{
                            try {{
                                var pWin = window.parent;
                                var pDoc = pWin.document;
                                pWin.scrollTo(0, 0);
                                if (pDoc.documentElement) pDoc.documentElement.scrollTop = 0;
                                if (pDoc.body) pDoc.body.scrollTop = 0;
                                pDoc.querySelectorAll('section.stMain, section.main, [data-testid="stAppViewContainer"], [data-testid="stMain"]').forEach(function(el) {{
                                    el.scrollTop = 0;
                                }});
                            }} catch (e) {{}}
                        }}
                        scrollToTop();
                        setTimeout(scrollToTop, 80);
                        setTimeout(scrollToTop, 250);
                    }})();
                    </script>
                    """,
                    height=0,
                )

            def _go_amz_page(target_p):
                st.session_state["amz_card_page"] = target_p
                st.session_state["_amz_scroll_top"] = True

            def _render_amz_pager(pos_tag):
                pg_c1, pg_c2, pg_c3 = st.columns([1.2, 2.6, 1.2])
                with pg_c1:
                    st.button(
                        "⬅️ 前のページ",
                        disabled=(cur_page <= 1),
                        use_container_width=True,
                        on_click=_go_amz_page,
                        args=(cur_page - 1,),
                        key=f"amz_prev_{pos_tag}_{cur_page}"
                    )
                with pg_c2:
                    st.markdown(
                        f"<div style='text-align:center; padding-top:6px; font-weight:bold; color:#334155;'>"
                        f"ページ {cur_page} / {total_pages} （{start_idx + 1:,}〜{end_idx:,} 件目 / 全 {tot_hit:,} 件）"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                with pg_c3:
                    st.button(
                        "次のページ ➡️",
                        disabled=(cur_page >= total_pages),
                        use_container_width=True,
                        on_click=_go_amz_page,
                        args=(cur_page + 1,),
                        key=f"amz_next_{pos_tag}_{cur_page}"
                    )

            _render_amz_pager("top")

            disp_cards = w_df.iloc[start_idx:end_idx]
            for offset_i, (_, row) in enumerate(disp_cards.iterrows()):
                rank_no = start_idx + offset_i + 1
                asin = row["ASIN"]
                # サムネイル画像を軽量版(200px)に自動変換して描画を高速化
                img_url = str(row["メイン画像"]).replace("_AC_US600_", "_AC_US200_")
                amz_url = row["URL"] or f"https://www.amazon.co.jp/dp/{asin}"
                title_txt = row["タイトル"]
                strength_txt = row["強み"]
                sub_cat = row["子カテゴリー"] or row["親カテゴリー"]
                rating_val = row["評価値"]
                rev_cnt = row["評価数"]
                loc_val = row.get("セラー所在地", "") or "-"
                rt_color = "#dc2626" if (0 < rating_val <= 3.9) else "#16a34a"

                with st.container(border=True):
                    cc_img, cc_body, cc_act = st.columns([0.75, 3.85, 1.2])
                    with cc_img:
                        if img_url.startswith("http"):
                            st.markdown(
                                f"<a href='{amz_url}' target='_blank'>"
                                f"<img src='{img_url}' loading='lazy' style='width:100%; max-height:130px; object-fit:contain; border-radius:4px;' />"
                                f"</a>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.caption("画像なし")
                    with cc_body:
                        st.markdown(
                            f"**#{rank_no} 【{row['ブランド']}】 [{title_txt}]({amz_url})**\n\n"
                            f"📦 月間販売数: **<span style='color:#d93025; font-size:15px;'>{row['月間販売数']:,} 個</span>** ｜ "
                            f"💰 月商: **¥{row['月間販売額']:,}** ｜ "
                            f"🏷️ 価格: **¥{row['価格']:,}** ｜ "
                            f"⭐ 評価: **<span style='color:{rt_color};'>{rating_val}</span>** ({rev_cnt:,}件 / 月+{row['月間レビュー増']}) ｜ "
                            f"📅 出品日: `{row['出品日付']}` ｜ 🌏 `{loc_val}`",
                            unsafe_allow_html=True
                        )
                        st.caption(f"📂 {sub_cat} ｜ ASIN: `{asin}` ｜ バリエーション: {row['バリエーション数']}種 ｜ サイズ: {row['商品サイズ区分']}（{row['梱包サイズ']} / {row['重量']}） ｜ FBA手数料: ¥{row['FBA手数料']:,} ｜ A+: {row['Aプラス'] or '-'} / 動画: {row['動画'] or '-'}")
                        if strength_txt:
                            st.markdown(f"<div style='background:#f8fafc; border-left:3px solid #2563eb; padding:5px 9px; font-size:12.5px; color:#1e293b;'><b>💡 特徴・強み：</b>{strength_txt}</div>", unsafe_allow_html=True)
                    with cc_act:
                        st.link_button("🔗 Amazonで見る", amz_url, use_container_width=True)
                        if st.button("💡 企画提案へ送る", key=f"send_to_prop_{asin}_{rank_no}", use_container_width=True):
                            p_list = load_saved_proposals()
                            ex_nums = [int(re.sub(r'\D', '', str(p.get("prop_id", "0"))) or 0) for p in p_list if str(p.get("prop_id", "")).startswith("P")]
                            new_pid = f"P{(max(ex_nums) + 1 if ex_nums else 1):03d}"
                            memo_auto = (
                                f"【Amazonリサーチ参考】{row['ブランド']} / 価格:¥{row['価格']:,} / 月販:{row['月間販売数']:,}個 / "
                                f"URL: {amz_url} / 特徴: {strength_txt[:120]}"
                            )
                            amz_prop_item = {
                                "prop_id": new_pid,
                                "prod_name": f"【参考】{title_txt[:45]}",
                                "staff": active_bookmark_staff or "水原",
                                "status": "起案中",
                                "target_date": _now_jst_safe().strftime("%Y-%m"),
                                "memo": memo_auto,
                                "comments": [],
                                "likes": [],
                                "img_file": "",
                                "excel_file": "",
                                "pdf_file": "",
                                "updated_at": _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                            }
                            merge_and_save_proposals(upsert_items=[amz_prop_item], insert_front=True)
                            st.toast(f"✅ {new_pid} として商品提案リストへ登録しました！")

            st.write("")
            _render_amz_pager("bottom")

        elif view_sub_mode.startswith("📊"):
            tbl_cols = [
                "表示グループ", "ASIN", "ブランド", "セラー所在地", "タイトル", "子カテゴリー", "月間販売数", "月間販売額",
                "価格", "前月比成長率", "評価値", "評価数", "月間レビュー増", "出品日付", "商品サイズ区分", "FBA手数料", "URL"
            ]
            disp_tbl = w_df[[c for c in tbl_cols if c in w_df.columns]].copy()
            st.dataframe(
                disp_tbl,
                column_config={
                    "URL": st.column_config.LinkColumn("Amazonリンク", display_text="開く"),
                    "月間販売数": st.column_config.NumberColumn("月間販売数", format="%d 個"),
                    "月間販売額": st.column_config.NumberColumn("月間販売額", format="¥%d"),
                    "価格": st.column_config.NumberColumn("価格", format="¥%d"),
                    "FBA手数料": st.column_config.NumberColumn("FBA手数料", format="¥%d"),
                    "前月比成長率": st.column_config.NumberColumn("前月比", format="%.1f%%"),
                },
                use_container_width=True,
                height=600,
                hide_index=True
            )

        else:
            cat_agg = w_df.groupby(["親カテゴリー", "子カテゴリー"], as_index=False).agg(
                商品数=("ASIN", "count"),
                月間販売数合計=("月間販売数", "sum"),
                月間販売額合計=("月間販売額", "sum"),
                平均価格=("価格", "mean"),
                平均評価=("評価値", "mean")
            ).sort_values("月間販売額合計", ascending=False).reset_index(drop=True)
            cat_agg["平均価格"] = cat_agg["平均価格"].round().astype(int)
            cat_agg["平均評価"] = cat_agg["平均評価"].round(2)
            cat_agg.insert(0, "順位", range(1, len(cat_agg) + 1))
            render_universal_table(cat_agg, max_h=560)

    _render_amz_research_interactive()
    st.stop()
# ========================================================
# ★ 📢 Amazon広告ROAS・損益分岐分析（ベンダー＆セラー統合・原価マスタ突合版）
# ========================================================
def _parse_gdrive_mtime_ts(mtime_str):
    if not mtime_str:
        return None
    try:
        s = str(mtime_str).strip().replace("Z", "+00:00")
        return datetime.fromisoformat(s).timestamp()
    except Exception:
        return None


def _sync_amazon_ad_csvs_from_gdrive(force=False, min_interval_sec=90):
    """Amazon広告画面専用の超軽量・自動Googleドライブ同期（アマゾン売上・広告済み・アマゾン広告を自動巡回し、古いキャッシュを完全削除）"""
    now_ts = time.time()
    last_ts = float(st.session_state.get("_amz_ad_autosync_ts", 0.0))
    if not force and (now_ts - last_ts) < min_interval_sec:
        return False

    if IS_STAFF_ROLE and (not force):
        _has_cached_ad = any(
            os.path.isfile(p) and _is_amazon_ad_csv_name(p)
            for p in glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*"))
        )
        if _has_cached_ad:
            st.session_state["_amz_ad_autosync_ts"] = now_ts
            st.session_state["_amz_ad_autosync_msg"] = "⚡ スタッフモード（キャッシュ表示中／最新化は右の取得ボタンから）"
            return False

    # 社内PC（Gドライブ直結環境）ではローカルGドライブを直接読むため通信不要
    if os.path.exists(os.path.join(BASE_SHARE, "アマゾン売上")) or os.path.exists(os.path.join(BASE_SHARE, "アマゾン広告")):
        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_amz_ad_autosync_msg"] = f"💻 ローカルGドライブ直結読込（{_now_jst_safe().strftime('%H:%M:%S')}）"
        return False

    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id:
        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_amz_ad_autosync_msg"] = "⚠️ Googleドライブ未接続（ローカルキャッシュのみ表示）"
        return False

    try:
        from googleapiclient.http import MediaIoBaseDownload
        os.makedirs(GDRIVE_SYNC_DIR, exist_ok=True)
        ad_meta_path = os.path.join(GDRIVE_SYNC_DIR, "_ad_sync_meta.json")
        ad_meta = {}
        if os.path.exists(ad_meta_path):
            try:
                with open(ad_meta_path, "r", encoding="utf-8") as fm:
                    ad_meta = json.load(fm)
            except Exception:
                ad_meta = {}

        def _list_all_children(pfid):
            out = []
            ptok = None
            while True:
                kw = dict(
                    q=f"'{pfid}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType, modifiedTime, shortcutDetails)",
                    pageSize=300,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                if ptok:
                    kw["pageToken"] = ptok
                res = service.files().list(**kw).execute()
                out.extend(res.get("files", []))
                ptok = res.get("nextPageToken")
                if not ptok:
                    break
            return out

        def _resolve_shortcut(item_obj):
            fid = item_obj["id"]
            mt = item_obj.get("mimeType", "")
            mod = item_obj.get("modifiedTime", "")
            nm = item_obj.get("name", "")
            if mt == "application/vnd.google-apps.shortcut":
                sc = item_obj.get("shortcutDetails") or {}
                tid = sc.get("targetId")
                if tid:
                    fid = tid
                    mt = sc.get("targetMimeType", mt)
                    try:
                        tm = service.files().get(
                            fileId=fid, fields="name, mimeType, modifiedTime", supportsAllDrives=True
                        ).execute()
                        mod = tm.get("modifiedTime", mod)
                        mt = tm.get("mimeType", mt)
                    except Exception:
                        pass
            return fid, nm, mt, mod

        def _dl_ad_file(fid, dst_path, is_gsheet=False, mod_str=""):
            if is_gsheet:
                req = service.files().export_media(
                    fileId=fid,
                    mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            else:
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
            fh = io.BytesIO()
            dl = MediaIoBaseDownload(fh, req)
            done = False
            while not done:
                _, done = dl.next_chunk()
            tmp_p = f"{dst_path}.{os.getpid()}.tmp"
            with open(tmp_p, "wb") as f_o:
                f_o.write(fh.getvalue())
            os.replace(tmp_p, dst_path)
            ts_v = _parse_gdrive_mtime_ts(mod_str)
            if ts_v:
                try:
                    os.utime(dst_path, (ts_v, ts_v))
                except Exception:
                    pass

        def _is_candidate_ad_file(name_s, mime_s, in_ad_folder):
            low = str(name_s or "").lower()
            m_low = str(mime_s or "").lower()
            is_ch_named = any(k in low for k in ("ベンダー", "セラー", "vendor", "seller"))
            is_ad_named = _is_amazon_ad_csv_name(name_s) or (in_ad_folder and is_ch_named)
            if not is_ad_named:
                return False, False, name_s
            is_gsheet = (m_low == "application/vnd.google-apps.spreadsheet")
            if low.endswith(".csv") or ("csv" in m_low):
                out_nm = name_s if low.endswith(".csv") else f"{name_s}.csv"
                return True, False, out_nm
            if low.endswith((".xlsx", ".xls")) or is_gsheet:
                out_nm = name_s if low.endswith((".xlsx", ".xls")) else f"{name_s}.xlsx"
                return True, is_gsheet, out_nm
            # 拡張子なしで「広告」と付いているテキスト/バイナリもCSVとして試す
            if in_ad_folder and is_ch_named and ("text/" in m_low or "octet-stream" in m_low or "excel" in m_low):
                return True, False, f"{name_s}.csv"
            return False, False, name_s

        keep_ad_names = set()
        found_diag = []
        changed_cnt = 0

        def _walk_drive(pfid, folder_label="", in_ad_folder=False, depth=0):
            nonlocal changed_cnt
            if depth > 5:
                return
            for it in _list_all_children(pfid):
                fid, nm, mt, mod = _resolve_shortcut(it)
                if mt == "application/vnd.google-apps.folder":
                    # ルート直下(depth==0)は「アマゾン売上」「アマゾン広告」「広告」系フォルダのみ潜る
                    # ★高速化：日別(24フォルダ)・出荷・セラースプライト・バックアップ等の無関係フォルダには潜らない！
                    if any(skip_k in nm for skip_k in ("日別", "出荷", "セラースプライト", "_backups", "バックアップ")):
                        continue
                    if depth == 0:
                        if any(k in nm for k in ("アマゾン売上", "アマゾン広告", "広告")):
                            _walk_drive(fid, nm, in_ad_folder=("広告" in nm), depth=depth + 1)
                    else:
                        if in_ad_folder or ("広告" in nm) or re.match(r'^20\d{2}', nm):
                            _walk_drive(fid, nm, in_ad_folder=(in_ad_folder or ("広告" in nm)), depth=depth + 1)
                    continue

                ok_ad, is_gs, norm_nm = _is_candidate_ad_file(nm, mt, in_ad_folder)
                if not ok_ad:
                    continue

                # フォルダ名に「広告済」が含まれる場合は必ずファイル名に残す
                if "広告済" in str(folder_label) and "広告済" not in norm_nm:
                    save_nm = f"amz_ad_広告済み_{norm_nm}"
                elif norm_nm.startswith("amz_ad_"):
                    save_nm = norm_nm
                else:
                    save_nm = f"amz_ad_{norm_nm}"

                keep_ad_names.add(save_nm)
                found_diag.append(f"{folder_label or '直下'}/{nm}")
                dst_p = os.path.join(GDRIVE_SYNC_DIR, save_nm)
                meta_key = f"{fid}|{save_nm}"
                if force or (not os.path.exists(dst_p)) or ad_meta.get(meta_key) != mod:
                    _dl_ad_file(fid, dst_p, is_gsheet=is_gs, mod_str=mod)
                    ad_meta[meta_key] = mod
                    changed_cnt += 1

        _walk_drive(folder_id, folder_label="", in_ad_folder=False, depth=0)

        # 古いキャッシュファイル（amz_ベンダー広告.csv / amz_セラー広告.csv 含む）を完全削除
        removed_cnt = 0
        for old_f in glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*")):
            if not os.path.isfile(old_f):
                continue
            bn = os.path.basename(old_f)
            if bn.lower().endswith((".csv", ".xlsx", ".xls")) and _is_amazon_ad_csv_name(bn) and bn not in keep_ad_names:
                try:
                    os.remove(old_f)
                    removed_cnt += 1
                except Exception:
                    pass

        with open(ad_meta_path, "w", encoding="utf-8") as fm:
            json.dump(ad_meta, fm, ensure_ascii=False, indent=2)

        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_gdrive_ad_diag"] = found_diag
        t_str = _now_jst_safe().strftime("%H:%M:%S")
        if found_diag:
            st.session_state["_amz_ad_autosync_msg"] = (
                f"☁️ 広告CSV自動同期OK（{t_str}）｜ドライブ検出 {len(found_diag)}件"
                f"（更新 {changed_cnt}件 / 旧キャッシュ掃除 {removed_cnt}件）：" + " / ".join(found_diag[:6])
            )
        else:
            st.session_state["_amz_ad_autosync_msg"] = f"⚠️ ドライブ同期完了（{t_str}）ですが広告CSVが0件でした（フォルダ名・共有権限を確認してください）"

        if changed_cnt > 0 or removed_cnt > 0:
            _load_amazon_ad_csv_cached.clear()
            return True
        return False
    except Exception as e:
        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_amz_ad_autosync_msg"] = f"❌ 広告CSV自動同期エラー: {e}"
        return False


def _normalize_ad_fname_digits(text):
    """全角数字・全角スペース等を半角へ正規化する（例: １１月 -> 11月）"""
    trans = str.maketrans(
        "０１２３４５６７８９　－ー＿／",
        "0123456789 --_/"
    )
    return str(text or "").translate(trans)


def _parse_ad_ym_from_filename(fname, file_mtime=None, ref_dt=None):
    """広告CSVファイル名（例: 11月ベンダー広告.csv / １１月セラー広告.csv / 2026年12月...）から YYYY年MM月 と明示フラグを返す"""
    ref = ref_dt or _now_jst_safe()
    s_raw = str(fname or "")
    s = _normalize_ad_fname_digits(s_raw)
    bn = os.path.basename(s)
    is_archived = ("広告済" in s)

    # 1) 西暦＋月が明示されている場合（例: 2026年11月, 2026-11, 2026_11, 202611）
    m_full = re.search(r'(20\d{2})[年/\-_ ]*(1[0-2]|0?[1-9])(?:月|(?!\d))', bn)
    if m_full:
        return f"{int(m_full.group(1))}年{int(m_full.group(2)):02d}月", True

    # 2) 月が明示されている場合（例: 11月ベンダー広告.csv, １２月セラー広告.csv, 11ベンダー広告.csv, 広告済み_11月...）
    m_mon = re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*月', bn)
    if not m_mon:
        m_mon = re.search(r'(?:^|[_\-/ ])(1[0-2]|0?[1-9])[_\- ]*(?:ベンダー|セラー|vendor|seller)', bn, re.IGNORECASE)
    if m_mon:
        mon = int(m_mon.group(1))
        file_dt = (datetime.utcfromtimestamp(file_mtime) + timedelta(hours=9)) if (file_mtime and file_mtime > 0) else ref
        ref_abs = ref.year * 12 + ref.month
        cands = []
        for y in (ref.year - 1, ref.year, ref.year + 1):
            diff = (y * 12 + mon) - ref_abs
            if -11 <= diff <= 1:
                cands.append((y, diff))
        if len(cands) == 1:
            return f"{cands[0][0]}年{mon:02d}月", True
        elif len(cands) >= 2:
            if is_archived or (ref - file_dt).days > 30:
                chosen_y = min(c[0] for c in cands)
            else:
                chosen_y = max(c[0] for c in cands)
            return f"{chosen_y}年{mon:02d}月", True
        return f"{ref.year}年{mon:02d}月", True

    # 3) 月名がない旧ファイル名（ベンダー広告.csv 等）は更新日時の月を仮採用（explicit=False）
    file_dt = (datetime.utcfromtimestamp(file_mtime) + timedelta(hours=9)) if (file_mtime and file_mtime > 0) else ref
    return f"{file_dt.year}年{file_dt.month:02d}月", False


def _ym_to_abs_month(ym_str):
    m = re.search(r'(20\d{2})年(1[0-2]|0?[1-9])月', str(ym_str or ""))
    if not m:
        return None
    return int(m.group(1)) * 12 + int(m.group(2))


def _discover_monthly_amazon_ad_csvs(keep_months=12, return_diag=False):
    """進行中フォルダ・広告済みフォルダ（再帰検索）・Googleドライブ同期キャッシュから直近1年分の月別広告CSVを自動検出する"""
    found_files = []  # list of (fp, dir_archived, src_priority)
    seen_realpaths = set()

    def _add_candidate(fp, dir_arch, prio):
        if not os.path.isfile(fp):
            return
        rp = os.path.abspath(fp)
        if rp in seen_realpaths:
            return
        seen_realpaths.add(rp)
        found_files.append((fp, dir_arch, prio))

    # 1) ローカル共有フォルダ（G:\マイドライブ\売上ダッシュボード\アマゾン売上・アマゾン広告配下は再帰走査）
    for root_ad_dir, base_prio in [
        (os.path.join(BASE_SHARE, "アマゾン売上"), 3),
        (os.path.join(BASE_SHARE, "アマゾン広告"), 3),
    ]:
        if root_ad_dir and os.path.exists(root_ad_dir):
            try:
                for cur_r, _, files_in_r in os.walk(root_ad_dir):
                    dir_is_arch = ("広告済" in cur_r)
                    for fn in files_in_r:
                        if not fn.lower().endswith((".csv", ".xlsx")):
                            continue
                        fp = os.path.join(cur_r, fn)
                        if _is_amazon_ad_csv_name(fp) or dir_is_arch:
                            _add_candidate(fp, dir_is_arch, base_prio)
            except Exception:
                pass

    # 2) BASE_SHARE直下・GDRIVE_SYNC_DIR・BASE_DIR
    for flat_dir, prio in [
        (BASE_SHARE, 2),
        (GDRIVE_SYNC_DIR, 2),
        (BASE_DIR, 1),
    ]:
        if not flat_dir or not os.path.exists(flat_dir):
            continue
        try:
            for fn in os.listdir(flat_dir):
                if not fn.lower().endswith((".csv", ".xlsx")):
                    continue
                fp = os.path.join(flat_dir, fn)
                if _is_amazon_ad_csv_name(fp):
                    _add_candidate(fp, ("広告済" in fn), prio)
        except Exception:
            continue

    raw_recs = []
    for fp, dir_arch, prio in found_files:
        fn = os.path.basename(fp)
        fn_low = fn.lower()
        if "ベンダー" in fn or "vendor" in fn_low:
            ch = "ベンダー"
        elif "セラー" in fn or "seller" in fn_low:
            ch = "セラー"
        else:
            continue
        mt = os.path.getmtime(fp)
        is_arch = dir_arch or ("広告済" in fn) or ("広告済" in fp)
        ym, has_explicit = _parse_ad_ym_from_filename(fp, file_mtime=mt)
        raw_recs.append({
            "path": fp,
            "mtime": mt,
            "name": fn,
            "folder": os.path.basename(os.path.dirname(fp)),
            "ch": ch,
            "ym": ym,
            "archived": is_arch,
            "explicit": has_explicit,
            "prio": prio,
        })

    # ★重要：月名付きファイル（例: 11月ベンダー広告.csv / 12月ベンダー広告.csv）が1件でもあるチャネルでは、
    # 旧ファイル名（月名なしの ベンダー広告.csv / amz_ad_ベンダー広告.csv）が更新日時で「12月」に誤混入するのを完全防止する
    has_explicit_ch = {r["ch"] for r in raw_recs if r["explicit"]}

    monthly_map = {}
    diag_rows = []

    for cand in raw_recs:
        ch = cand["ch"]
        ym = cand["ym"]
        if (not cand["explicit"]) and (ch in has_explicit_ch):
            diag_rows.append({
                "状態": "⏭️ 除外(月名なし旧ファイル)",
                "判定月度": ym,
                "チャネル": ch,
                "区分": "📦 広告済み" if cand["archived"] else "🔥 進行中",
                "ファイル名": cand["name"],
                "フォルダ": cand["folder"],
            })
            continue

        entry = monthly_map.setdefault(ym, {"ベンダー": None, "セラー": None, "archived": False})
        if cand["archived"]:
            entry["archived"] = True

        cur = entry[ch]
        if cur is None:
            entry[ch] = cand
        else:
            # 1) 月名明示優先 2) ローカル共有フォルダ(prio=3)優先 3) 更新日時が新しい方優先
            cand_rank = (1 if cand["explicit"] else 0, cand["prio"], cand["mtime"])
            cur_rank = (1 if cur["explicit"] else 0, cur["prio"], cur["mtime"])
            if cand_rank > cur_rank:
                entry[ch] = cand

    # 1年（直近12ヶ月）を超える古い月は自動除外
    if monthly_map and keep_months and keep_months > 0:
        now_abs = _now_jst_safe().year * 12 + _now_jst_safe().month
        valid_abs_list = [a for ym in monthly_map.keys() for a in [_ym_to_abs_month(ym)] if a is not None]
        max_abs = max(valid_abs_list + [now_abs]) if valid_abs_list else now_abs
        min_keep_abs = max_abs - (keep_months - 1)
        monthly_map = {
            ym: info for ym, info in monthly_map.items()
            if (_ym_to_abs_month(ym) is None) or (_ym_to_abs_month(ym) >= min_keep_abs)
        }

    ordered_yms = sorted(monthly_map.keys(), reverse=True)
    ordered_map = {ym: monthly_map[ym] for ym in ordered_yms}

    if return_diag:
        adopted_paths = set()
        for ym_k, info_k in ordered_map.items():
            for ch_k in ("ベンダー", "セラー"):
                rc = info_k.get(ch_k)
                if rc:
                    adopted_paths.add(rc["path"])
                    diag_rows.append({
                        "状態": "✅ 採用中",
                        "判定月度": ym_k,
                        "チャネル": ch_k,
                        "区分": "📦 広告済み" if rc["archived"] else "🔥 進行中",
                        "ファイル名": rc["name"],
                        "フォルダ": rc["folder"],
                    })
        for cand in raw_recs:
            if cand["path"] not in adopted_paths and not ((not cand["explicit"]) and (cand["ch"] in has_explicit_ch)):
                diag_rows.append({
                    "状態": "⚪ 重複/対象外",
                    "判定月度": cand["ym"],
                    "チャネル": cand["ch"],
                    "区分": "📦 広告済み" if cand["archived"] else "🔥 進行中",
                    "ファイル名": cand["name"],
                    "フォルダ": cand["folder"],
                })
        return ordered_map, diag_rows
    return ordered_map


def _find_amazon_ad_csvs():
    """後方互換ヘルパー：最新月のベンダー／セラー広告CSVを返す"""
    m_map = _discover_monthly_amazon_ad_csvs(keep_months=12)
    if not m_map:
        return (None, 0.0), (None, 0.0)
    latest_info = next(iter(m_map.values()))
    v_rec = latest_info.get("ベンダー")
    s_rec = latest_info.get("セラー")
    return (
        (v_rec["path"], v_rec["mtime"]) if v_rec else (None, 0.0),
        (s_rec["path"], s_rec["mtime"]) if s_rec else (None, 0.0),
    )


def _extract_sku_from_ad_campaign(name):
    s = str(name or "").strip()
    if not s:
        return ""
    trans = str.maketrans(
        "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９－ー＿",
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789---"
    )
    s_u = s.translate(trans).upper()
    for pat in (
        r'\b([A-Z]{2,5}-[0-9]{2,5}[A-Z0-9-]*)\b',
        r'([A-Z]{2,5}-[0-9]{2,5}[A-Z0-9]*)',
        r'([A-Z]{2,5}[0-9]{2,5}-[A-Z0-9]+)',
    ):
        m = re.search(pat, s_u)
        if m:
            return m.group(1).rstrip("-")
    return ""


def _lookup_sku_in_map(sku, target_map):
    """完全一致を最優先し、色違い親品番（例: ADC-07 -> ADC-07BK）の場合は前方一致で補完する"""
    if not sku or not target_map:
        return None, False
    if sku in target_map:
        return target_map[sku], True
    # 前方一致フォールバック（色違いバリエーション平均／先頭）
    matches = [v for k, v in target_map.items() if str(k).startswith(sku) and len(str(k)) > len(sku)]
    if matches:
        if all(isinstance(v, (int, float)) for v in matches):
            return float(sum(matches) / len(matches)), False
        return matches[0], False
    return None, False


@st.cache_data(show_spinner=False, max_entries=24)
def _load_amazon_ad_csv_cached(file_path, file_mtime, channel_label):
    if not file_path or not os.path.exists(file_path):
        return pd.DataFrame()
    raw_df = None
    if str(file_path).lower().endswith((".xlsx", ".xls")):
        try:
            raw_df = pd.read_excel(file_path)
        except Exception:
            raw_df = None
    else:
        for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
            try:
                raw_df = pd.read_csv(file_path, encoding=enc, encoding_errors="replace", low_memory=False)
                if raw_df is not None and not raw_df.empty:
                    break
            except Exception:
                continue
    if raw_df is None or raw_df.empty:
        return pd.DataFrame()

    cols = list(raw_df.columns)
    c_state = next((c for c in cols if str(c).strip() == "状態"), None)
    c_name = next((c for c in cols if "キャンペーン名" in str(c)), cols[0])
    c_cid = next((c for c in cols if "キャンペーンID" in str(c)), None)
    c_status = next((c for c in cols if "ステータス" in str(c)), None)
    c_type = next((c for c in cols if "タイプ" in str(c)), None)
    c_target = next((c for c in cols if "ターゲティング" in str(c)), None)
    c_start = next((c for c in cols if "開始日" in str(c)), None)
    c_budget = next((c for c in cols if str(c).strip() == "キャンペーン予算額"), None) or next((c for c in cols if "予算額" in str(c)), None)
    c_spend = next((c for c in cols if str(c).strip() == "合計費用"), None) or next((c for c in cols if "費用" in str(c)), None)
    c_sales = next((c for c in cols if str(c).strip() == "売上"), None) or next((c for c in cols if "売上" in str(c)), None)
    c_orders = next((c for c in cols if "購入数" in str(c) or "注文" in str(c)), None)
    c_clicks = next((c for c in cols if "クリック数" in str(c)), None)
    c_ctr = next((c for c in cols if str(c).strip() == "CTR"), None)
    c_cpc = next((c for c in cols if str(c).strip() == "CPC"), None) or next((c for c in cols if "CPC" in str(c)), None)
    c_roas = next((c for c in cols if str(c).strip() == "ROAS"), None)
    c_imp_share = next((c for c in cols if "インプレッションシェア" in str(c)), None)

    out_rows = []
    for _, r in raw_df.iterrows():
        cname = str(r.get(c_name, "") or "").strip()
        if not cname or cname.lower() in ("nan", "total", "合計"):
            continue
        spend = clean_num(r.get(c_spend, 0)) if c_spend else 0.0
        sales = clean_num(r.get(c_sales, 0)) if c_sales else 0.0
        budget = clean_num(r.get(c_budget, 0)) if c_budget else 0.0
        orders = int(round(clean_num(r.get(c_orders, 0)))) if c_orders else 0
        clicks = int(round(clean_num(r.get(c_clicks, 0)))) if c_clicks else 0
        ctr_raw = clean_num(r.get(c_ctr, 0)) if c_ctr else 0.0
        ctr_pct = (ctr_raw * 100.0) if (0 < ctr_raw <= 1.0) else ctr_raw
        cpc_val = clean_num(r.get(c_cpc, 0)) if c_cpc else (spend / clicks if clicks > 0 else 0.0)
        roas_csv = clean_num(r.get(c_roas, 0)) if c_roas else 0.0
        imp_s = str(r.get(c_imp_share, "") or "").strip() if c_imp_share else ""
        if imp_s.lower() == "nan":
            imp_s = ""

        out_rows.append({
            "チャネル": channel_label,
            "状態": str(r.get(c_state, "") or "").strip() if c_state else "",
            "ステータス": str(r.get(c_status, "") or "").strip() if c_status else "",
            "ターゲティング": str(r.get(c_target, "") or "").strip() if c_target else "",
            "タイプ": str(r.get(c_type, "") or "").strip() if c_type else "",
            "開始日": str(r.get(c_start, "") or "").strip() if c_start else "",
            "キャンペーンID": str(r.get(c_cid, "") or "").strip() if c_cid else "",
            "キャンペーン名": cname,
            "商品コード": _extract_sku_from_ad_campaign(cname),
            "日予算": int(round(budget)),
            "広告費用": int(round(spend)),
            "広告売上": int(round(sales)),
            "購入数": orders,
            "クリック数": clicks,
            "CTR_pct": round(ctr_pct, 2),
            "CPC": round(cpc_val, 1),
            "ROAS_csv": round(roas_csv, 2),
            "検索上部IS": imp_s,
        })
    return pd.DataFrame(out_rows)


@st.cache_data(show_spinner=False, max_entries=1)
def _build_amazon_hist_price_maps(df_len, sig):
    """売上DBからベンダー／セラー別の実績平均単価をキャッシュ算出"""
    v_map, s_map = {}, {}
    if df.empty or "得意先名" not in df.columns or "商品コード" not in df.columns:
        return v_map, s_map
    sub_pos = df[(df["数量"] > 0) & (df["金額"] > 0)]
    if sub_pos.empty:
        return v_map, s_map
    v_sub = sub_pos[sub_pos["得意先名"].str.contains("アマゾンベンダー", na=False)]
    if not v_sub.empty:
        v_agg = v_sub.groupby("商品コード").agg(a=("金額", "sum"), q=("数量", "sum"))
        v_map = (v_agg["a"] / v_agg["q"]).to_dict()
    s_sub = sub_pos[sub_pos["得意先名"] == "アマゾンセラー"]
    if not s_sub.empty:
        s_agg = s_sub.groupby("商品コード").agg(a=("金額", "sum"), q=("数量", "sum"))
        s_map = (s_agg["a"] / s_agg["q"]).to_dict()
    return v_map, s_map


def _evaluate_amazon_ads_profitability(
    ads_df,
    cost_dict,
    min_price_dict,
    seller_prof_map,
    vendor_prof_map,
    hist_v_price_map,
    hist_s_price_map,
    default_vendor_margin_pct=30.0,
    default_seller_margin_pct=30.0,
    seller_fee_pct=25.0,
    star_roas_th=15.0,
    star_sales_th=30000,
    bleed_click_th=20,
):
    """各キャンペーンに原価マスタ・利益計算マスタを突合し、損益分岐ROAS・推定広告純利益・赤字判定を付与する"""
    if ads_df is None or ads_df.empty:
        return pd.DataFrame()

    rows = []
    for _, r in ads_df.iterrows():
        ch = r["チャネル"]
        sku = str(r["商品コード"] or "").strip()
        spend = float(r["広告費用"])
        sales = float(r["広告売上"])
        orders = int(r["購入数"])
        clicks = int(r["クリック数"])
        roas = (sales / spend) if spend > 0 else 0.0
        acos_pct = (spend / sales * 100.0) if sales > 0 else None
        cvr_pct = (orders / clicks * 100.0) if clicks > 0 else 0.0
        cpa = (spend / orders) if orders > 0 else None

        unit_cost = 0.0
        unit_profit = None
        eff_margin_pct = None
        cost_basis = "想定粗利率"

        c_val, _ = _lookup_sku_in_map(sku, cost_dict)
        if c_val is not None and float(c_val) > 0:
            unit_cost = float(c_val)

        if ch == "ベンダー":
            vp, _ = _lookup_sku_in_map(sku, vendor_prof_map)
            if isinstance(vp, dict) and vp.get("unit_profit", 0) > 0:
                unit_profit = float(vp["unit_profit"])
                if vp.get("cost", 0) > 0:
                    unit_cost = float(vp["cost"])
                cost_basis = "利益計算マスタ(V)"
            elif unit_cost > 0:
                hv_p, _ = _lookup_sku_in_map(sku, hist_v_price_map)
                if hv_p is not None and float(hv_p) > unit_cost:
                    unit_profit = float(hv_p) - unit_cost
                    cost_basis = "原価+弥生ベンダー単価"
                else:
                    mp_v, _ = _lookup_sku_in_map(sku, min_price_dict)
                    if mp_v is not None and float(mp_v) > unit_cost:
                        unit_profit = float(mp_v) - unit_cost
                        cost_basis = "原価+最低下代"

            if unit_profit is not None and orders > 0 and sales > 0:
                est_gross_profit = unit_profit * orders
                eff_margin_pct = (est_gross_profit / sales) * 100.0
            else:
                # 売上0円または原価不明時は、単価が分かれば小売想定比、無ければデフォルト粗利率
                eff_margin_pct = float(default_vendor_margin_pct)
                est_gross_profit = sales * (eff_margin_pct / 100.0) if sales > 0 else 0.0
        else:
            # セラー広告
            sp, _ = _lookup_sku_in_map(sku, seller_prof_map)
            if isinstance(sp, dict) and sp.get("unit_profit", 0) > 0:
                unit_profit = float(sp["unit_profit"])
                m_raw = float(sp.get("margin_rate", 0) or 0)
                m_norm = (m_raw * 100.0) if (0 < m_raw <= 1.0) else m_raw
                cost_basis = "利益計算マスタ(S)"
                if orders > 0 and sales > 0:
                    est_gross_profit = unit_profit * orders
                    eff_margin_pct = (est_gross_profit / sales) * 100.0
                elif m_norm > 0:
                    eff_margin_pct = m_norm
                    est_gross_profit = 0.0
                else:
                    eff_margin_pct = float(default_seller_margin_pct)
                    est_gross_profit = 0.0
            elif unit_cost > 0:
                if orders > 0 and sales > 0:
                    aov_ex_tax = (sales / orders) / 1.10
                    unit_profit = aov_ex_tax * (1.0 - seller_fee_pct / 100.0) - unit_cost
                    est_gross_profit = unit_profit * orders
                    eff_margin_pct = (est_gross_profit / sales) * 100.0
                    cost_basis = f"原価+広告単価(手数料{int(seller_fee_pct)}%)"
                else:
                    hs_p, _ = _lookup_sku_in_map(sku, hist_s_price_map)
                    if hs_p is not None and float(hs_p) > 0:
                        unit_profit = float(hs_p) * (1.0 - seller_fee_pct / 100.0) - unit_cost
                        eff_margin_pct = (unit_profit / (float(hs_p) * 1.10)) * 100.0
                        cost_basis = f"原価+実績単価(手数料{int(seller_fee_pct)}%)"
                    else:
                        eff_margin_pct = float(default_seller_margin_pct)
                    est_gross_profit = 0.0
            else:
                eff_margin_pct = float(default_seller_margin_pct)
                est_gross_profit = sales * (eff_margin_pct / 100.0) if sales > 0 else 0.0

        # 損益分岐ROAS（粗利率<=0なら算出不可＝常に赤字）
        if eff_margin_pct is not None and eff_margin_pct > 0.5:
            be_roas = 100.0 / eff_margin_pct
        else:
            be_roas = None

        ad_net_profit = est_gross_profit - spend

        # 赤字・黒字・チャンス判定
        is_low_is = ("<5%" in str(r["検索上部IS"])) or (str(r["検索上部IS"]).strip() == "0")
        if spend <= 0:
            verdict = "⚪ 未消化(費用0)"
        elif sales <= 0:
            if clicks >= bleed_click_th or spend >= 300:
                verdict = "🚨 赤字(売上0円・要停止)"
            else:
                verdict = "⚠️ 様子見(売上0円・少額)"
        elif ad_net_profit < 0 or (be_roas is not None and roas < be_roas):
            verdict = "🚨 赤字(ROAS不足)"
        elif be_roas is not None and roas < (be_roas * 1.3):
            verdict = "⚠️ ギリギリ黒字(要注意)"
        elif roas >= star_roas_th and sales >= star_sales_th and is_low_is and r["状態"] == "有効":
            verdict = "🌟 増額チャンス"
        else:
            verdict = "✅ 黒字(良好)"

        if spend <= 0:
            roas_band = "0. 稼働なし(費用0円)"
        elif sales <= 0:
            roas_band = "1. 売上0円(赤字)"
        elif roas < 3.0:
            roas_band = "2. ROAS 3倍未満"
        elif roas < 5.0:
            roas_band = "3. ROAS 3〜5倍"
        elif roas < 10.0:
            roas_band = "4. ROAS 5〜10倍"
        else:
            roas_band = "5. ROAS 10倍以上"

        row_out = dict(r)
        row_out.update({
            "ROAS": round(roas, 2),
            "ROAS表示": f"{roas:.2f}倍" if spend > 0 else "-",
            "ACOS_数値": round(acos_pct, 1) if acos_pct is not None else None,
            "ACOS": f"{acos_pct:.1f}%" if acos_pct is not None else ("∞" if spend > 0 else "-"),
            "CVR": f"{cvr_pct:.1f}%" if clicks > 0 else "-",
            "CPA": int(round(cpa)) if cpa is not None else 0,
            "単価原価": int(round(unit_cost)),
            "1個粗利": int(round(unit_profit)) if unit_profit is not None else 0,
            "実効粗利率_数値": round(eff_margin_pct, 1) if eff_margin_pct is not None else 0.0,
            "実効粗利率": f"{eff_margin_pct:.1f}%" if eff_margin_pct is not None else "-",
            "損益分岐ROAS_数値": round(be_roas, 2) if be_roas is not None else 999.0,
            "損益分岐ROAS": f"{be_roas:.2f}倍" if be_roas is not None else "赤字原価",
            "推定粗利額": int(round(est_gross_profit)),
            "広告純利益": int(round(ad_net_profit)),
            "原価根拠": cost_basis,
            "判定": verdict,
            "ROAS帯": roas_band,
        })
        rows.append(row_out)

    return pd.DataFrame(rows)


AMAZON_AD_HISTORY_FILENAME = "amazon_ad_history.json"
AMAZON_AD_RETENTION_DAYS = 365
AMAZON_AD_RETENTION_MONTHS = 12
SAVED_AMZ_AD_HIST_FILE = os.path.join(BASE_SHARE, AMAZON_AD_HISTORY_FILENAME)
LOCAL_AMZ_AD_HIST_FILE = os.path.join(BASE_DIR, AMAZON_AD_HISTORY_FILENAME)


def _ad_campaign_key(row):
    ch = str(row.get("チャネル", "") or "").strip()
    cid = str(row.get("キャンペーンID", "") or "").strip()
    cname = str(row.get("キャンペーン名", "") or "").strip()
    return f"{ch}|{cid}" if cid else f"{ch}|{cname}"


def _compute_ad_dataset_hash(eval_df):
    import hashlib
    if eval_df is None or eval_df.empty:
        return ""
    recs = []
    for _, r in eval_df.iterrows():
        recs.append((
            _ad_campaign_key(r),
            str(r.get("状態", "")),
            int(r.get("広告費用", 0)),
            int(r.get("広告売上", 0)),
            int(r.get("購入数", 0)),
            int(r.get("クリック数", 0)),
        ))
    recs.sort()
    payload = json.dumps(recs, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()[:20]


def _build_ad_snapshot(eval_df, ym_label="", v_label="", s_label="", custom_label=""):
    now_dt = _now_jst_safe()
    ym_val = ym_label or now_dt.strftime("%Y年%m月")
    items = {}
    for _, r in eval_df.iterrows():
        k = _ad_campaign_key(r)
        clicks_i = int(r.get("クリック数", 0))
        orders_i = int(r.get("購入数", 0))
        spend_i = int(r.get("広告費用", 0))
        cvr_v = round((orders_i / clicks_i * 100.0), 2) if clicks_i > 0 else 0.0
        cpc_v = round((spend_i / clicks_i), 1) if clicks_i > 0 else 0.0
        items[k] = {
            "ch": str(r.get("チャネル", "")),
            "cid": str(r.get("キャンペーンID", "")),
            "name": str(r.get("キャンペーン名", "")),
            "sku": str(r.get("商品コード", "")),
            "state": str(r.get("状態", "")),
            "spend": spend_i,
            "sales": int(r.get("広告売上", 0)),
            "orders": orders_i,
            "clicks": clicks_i,
            "cpc": cpc_v,
            "cvr": cvr_v,
            "is_str": str(r.get("検索上部IS", "")),
            "roas": round(float(r.get("ROAS", 0.0)), 2),
            "be_roas": round(float(r.get("損益分岐ROAS_数値", 0.0)), 2),
            "net_profit": int(r.get("広告純利益", 0)),
            "verdict": str(r.get("判定", "")),
        }
    tot_sp = int(eval_df["広告費用"].sum())
    tot_sl = int(eval_df["広告売上"].sum())
    tot_clk = int(eval_df["クリック数"].sum())
    tot_ord = int(eval_df["購入数"].sum())
    v_sub = eval_df[eval_df["チャネル"] == "ベンダー"]
    s_sub = eval_df[eval_df["チャネル"] == "セラー"]
    v_sp, v_sl = int(v_sub["広告費用"].sum()), int(v_sub["広告売上"].sum())
    s_sp, s_sl = int(s_sub["広告費用"].sum()), int(s_sub["広告売上"].sum())
    return {
        "snapshot_id": now_dt.strftime("%Y%m%d_%H%M%S"),
        "ym": ym_val,
        "saved_ts": time.time(),
        "saved_at": custom_label or now_dt.strftime("%Y/%m/%d %H:%M"),
        "data_hash": _compute_ad_dataset_hash(eval_df),
        "sources": {"vendor": v_label, "seller": s_label},
        "summary": {
            "total_spend": tot_sp,
            "total_sales": tot_sl,
            "total_roas": round(tot_sl / tot_sp, 2) if tot_sp > 0 else 0.0,
            "total_clicks": tot_clk,
            "total_orders": tot_ord,
            "avg_cpc": round(tot_sp / tot_clk, 1) if tot_clk > 0 else 0.0,
            "avg_cvr": round(tot_ord / tot_clk * 100.0, 2) if tot_clk > 0 else 0.0,
            "vendor_spend": v_sp,
            "vendor_sales": v_sl,
            "vendor_roas": round(v_sl / v_sp, 2) if v_sp > 0 else 0.0,
            "seller_spend": s_sp,
            "seller_sales": s_sl,
            "seller_roas": round(s_sl / s_sp, 2) if s_sp > 0 else 0.0,
        },
        "items": items,
    }


def _prune_ad_history_1year(hist_list):
    """広告履歴を直近1年（365日・12ヶ月）以内に自動整理し、過去月は月末確定版へ圧縮して軽量に保つ"""
    if not isinstance(hist_list, list):
        return []
    now_ts = time.time()
    cutoff_ts = now_ts - (AMAZON_AD_RETENTION_DAYS * 86400)
    now_abs = _now_jst_safe().year * 12 + _now_jst_safe().month
    min_abs = now_abs - (AMAZON_AD_RETENTION_MONTHS - 1)

    valid = []
    for h in hist_list:
        if not isinstance(h, dict):
            continue
        ts_v = h.get("saved_ts")
        if ts_v is None:
            try:
                dt_p = datetime.strptime(str(h.get("saved_at", ""))[:16], "%Y/%m/%d %H:%M")
                ts_v = (dt_p - timedelta(hours=9)).timestamp()
            except Exception:
                ts_v = now_ts
        if float(ts_v) < cutoff_ts:
            continue
        ym_s = str(h.get("ym", "") or "")
        ym_abs = _ym_to_abs_month(ym_s)
        if ym_abs is not None and ym_abs < min_abs:
            continue
        valid.append(h)

    if not valid:
        return []

    # 最新月（進行中）は直近20回の日々スナップショットを保持、過去月は各月最新2件までに圧縮
    yms_present = [str(h.get("ym", "") or "") for h in valid if h.get("ym")]
    latest_ym_in_hist = max(yms_present) if yms_present else ""
    per_ym_cnt = {}
    pruned = []
    for h in valid:
        ym_k = str(h.get("ym", "") or "legacy")
        cap = 20 if (ym_k == latest_ym_in_hist or ym_k == "legacy") else 2
        cur_c = per_ym_cnt.get(ym_k, 0)
        if cur_c < cap:
            pruned.append(h)
            per_ym_cnt[ym_k] = cur_c + 1
    return pruned[:45]


def load_amazon_ad_history(prefer_drive=False):
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive(AMAZON_AD_HISTORY_FILENAME, list)
        if remote is not None:
            return _prune_ad_history_1year(remote)
    data = _load_newest_json_from_paths(
        [
            SAVED_AMZ_AD_HIST_FILE,
            LOCAL_AMZ_AD_HIST_FILE,
            os.path.join(GDRIVE_SYNC_DIR, AMAZON_AD_HISTORY_FILENAME),
        ],
        expected_type=list,
    )
    return _prune_ad_history_1year(data) if isinstance(data, list) else []


def save_amazon_ad_history(hist_list):
    trimmed = _prune_ad_history_1year(hist_list)
    target_f = SAVED_AMZ_AD_HIST_FILE if os.path.exists(os.path.dirname(SAVED_AMZ_AD_HIST_FILE)) else LOCAL_AMZ_AD_HIST_FILE
    try:
        _atomic_write_json(target_f, trimmed, keep_backups=3)
        _mirror_json_to_sync_cache(trimmed, AMAZON_AD_HISTORY_FILENAME)
        upload_file_to_gdrive(target_f, AMAZON_AD_HISTORY_FILENAME)
    except Exception:
        try:
            _atomic_write_json(LOCAL_AMZ_AD_HIST_FILE, trimmed, keep_backups=3)
            _mirror_json_to_sync_cache(trimmed, AMAZON_AD_HISTORY_FILENAME)
            upload_file_to_gdrive(LOCAL_AMZ_AD_HIST_FILE, AMAZON_AD_HISTORY_FILENAME)
        except Exception:
            pass
    return trimmed


def _auto_record_ad_snapshot(eval_df, ym_label="", v_label="", s_label=""):
    """対象月のCSVの中身が変わっていたら自動で新スナップショットを記録（直近1年自動保持）"""
    cur_hash = _compute_ad_dataset_hash(eval_df)
    hist = load_amazon_ad_history(prefer_drive=False)
    same_ym_hist = [h for h in hist if (str(h.get("ym", "") or "") == ym_label) or (not h.get("ym") and not ym_label)]

    if not same_ym_hist:
        snap = _build_ad_snapshot(eval_df, ym_label=ym_label, v_label=v_label, s_label=s_label)
        hist = save_amazon_ad_history([snap] + hist)
        return hist, "INIT"

    if IS_STAFF_ROLE:
        return hist, "SAME"
    latest_ym_hash = str(same_ym_hist[0].get("data_hash", "") or "")
    if cur_hash and cur_hash != latest_ym_hash:
        remote_hist = load_amazon_ad_history(prefer_drive=True)
        if remote_hist:
            hist = remote_hist
            same_ym_hist = [h for h in hist if str(h.get("ym", "") or "") == ym_label]
        if not same_ym_hist or str(same_ym_hist[0].get("data_hash", "") or "") != cur_hash:
            snap = _build_ad_snapshot(eval_df, ym_label=ym_label, v_label=v_label, s_label=s_label)
            hist = save_amazon_ad_history([snap] + hist)
            return hist, "UPDATED"
    return hist, "SAME"


def _compute_ad_roas_news(
    eval_df,
    prev_snapshot,
    min_spend_th=300,
    roas_abs_th=3.0,
    roas_pct_th=20.0,
):
    """前回（または前月）スナップショットと今回データを突き合わせ、悪化NEWS・改善NEWS・全件差分テーブル＆原因要因を算出する"""
    if eval_df is None or eval_df.empty or not isinstance(prev_snapshot, dict):
        return [], [], pd.DataFrame(), {}

    prev_items = prev_snapshot.get("items", {}) or {}
    bad_news = []
    good_news = []
    diff_rows = []
    delta_label_map = {}

    for _, r in eval_df.iterrows():
        k = _ad_campaign_key(r)
        p = prev_items.get(k)
        ch = str(r.get("チャネル", ""))
        sku = str(r.get("商品コード", ""))
        cname = str(r.get("キャンペーン名", ""))
        state = str(r.get("状態", ""))
        cur_sp = int(r.get("広告費用", 0))
        cur_sl = int(r.get("広告売上", 0))
        cur_clk = int(r.get("クリック数", 0))
        cur_ord = int(r.get("購入数", 0))
        cur_cpc = round(cur_sp / cur_clk, 1) if cur_clk > 0 else 0.0
        cur_cvr = round(cur_ord / cur_clk * 100.0, 2) if cur_clk > 0 else 0.0
        cur_roas = float(r.get("ROAS", 0.0))
        cur_be = float(r.get("損益分岐ROAS_数値", 3.33))
        cur_net = int(r.get("広告純利益", 0))
        cur_is = str(r.get("検索上部IS", ""))

        if not p:
            if cur_sp >= min_spend_th:
                delta_label_map[k] = "🆕新規"
                if cur_sl >= 5000 and cur_roas >= 10.0:
                    rec_g = {
                        "NEWS区分": "🌟 新規ヒット",
                        "チャネル": ch, "状態": state, "商品コード": sku, "キャンペーン名": cname,
                        "前回ROAS": "-", "今回ROAS": f"{cur_roas:.2f}倍", "ROAS変動": f"🔺+{cur_roas:.2f}倍", "変化率": "新規",
                        "費用増減": cur_sp, "売上増減": cur_sl, "純利益増減": cur_net,
                        "今回費用": cur_sp, "今回売上": cur_sl, "今回純利益": cur_net, "前回費用": 0, "前回純利益": 0,
                        "要因メモ": "新規立ち上げ好調", "_cpc_pct": None, "_cvr_pct": None, "_is_str": cur_is,
                        "_roas_diff_num": cur_roas, "_score": cur_net + cur_roas * 100.0,
                    }
                    good_news.append(rec_g)
                    diff_rows.append(rec_g)
                elif cur_sl == 0 and cur_sp >= max(min_spend_th, 300):
                    rec_b = {
                        "NEWS区分": "💸 新規0円赤字",
                        "チャネル": ch, "状態": state, "商品コード": sku, "キャンペーン名": cname,
                        "前回ROAS": "-", "今回ROAS": "0.00倍", "ROAS変動": "🔻売上0円", "変化率": "新規",
                        "費用増減": cur_sp, "売上増減": 0, "純利益増減": cur_net,
                        "今回費用": cur_sp, "今回売上": 0, "今回純利益": cur_net, "前回費用": 0, "前回純利益": 0,
                        "要因メモ": f"{cur_clk}クリック売上0", "_cpc_pct": None, "_cvr_pct": -100.0, "_is_str": cur_is,
                        "_roas_diff_num": -99.0, "_score": cur_sp * 2.0,
                    }
                    bad_news.append(rec_b)
                    diff_rows.append(rec_b)
            else:
                delta_label_map[k] = "-"
            continue

        prev_sp = int(p.get("spend", 0))
        prev_sl = int(p.get("sales", 0))
        prev_clk = int(p.get("clicks", 0))
        prev_ord = int(p.get("orders", 0))
        prev_cpc = float(p.get("cpc", (prev_sp / prev_clk if prev_clk > 0 else 0.0)))
        prev_cvr = float(p.get("cvr", (prev_ord / prev_clk * 100.0 if prev_clk > 0 else 0.0)))
        prev_roas = float(p.get("roas", 0.0))
        prev_be = float(p.get("be_roas", cur_be) or cur_be)
        prev_net = int(p.get("net_profit", 0))

        sp_diff = cur_sp - prev_sp
        sl_diff = cur_sl - prev_sl
        net_diff = cur_net - prev_net
        roas_diff = round(cur_roas - prev_roas, 2)
        roas_pct = ((roas_diff / prev_roas) * 100.0) if prev_roas > 0 else None
        cpc_pct = ((cur_cpc - prev_cpc) / prev_cpc * 100.0) if (prev_cpc > 0 and cur_cpc > 0) else None
        cvr_pct = ((cur_cvr - prev_cvr) / prev_cvr * 100.0) if (prev_cvr > 0 and cur_clk > 0) else None

        # 要因タグ生成（CPC高騰・CVR低下・CVR向上など）
        cause_parts = []
        if cpc_pct is not None and cpc_pct >= 20.0:
            cause_parts.append(f"CPC高騰({prev_cpc:.0f}→{cur_cpc:.0f}円)")
        elif cpc_pct is not None and cpc_pct <= -15.0:
            cause_parts.append(f"CPC改善({prev_cpc:.0f}→{cur_cpc:.0f}円)")
        if cvr_pct is not None and cvr_pct <= -25.0:
            cause_parts.append(f"CVR低下({prev_cvr:.1f}%→{cur_cvr:.1f}%)")
        elif cvr_pct is not None and cvr_pct >= 25.0:
            cause_parts.append(f"CVR上昇({prev_cvr:.1f}%→{cur_cvr:.1f}%)")
        cause_memo = " / ".join(cause_parts) if cause_parts else "-"

        if cur_sp == 0 and prev_sp == 0:
            delta_label_map[k] = "-"
            continue

        if abs(roas_diff) < 0.05:
            delta_label_map[k] = "→±0.00"
        elif roas_diff > 0:
            delta_label_map[k] = f"🔺+{roas_diff:.2f}倍"
        else:
            delta_label_map[k] = f"🔻{roas_diff:.2f}倍"

        if max(cur_sp, prev_sp) < min_spend_th:
            continue

        prev_profitable = (prev_sp >= min_spend_th) and (prev_sl > 0) and (prev_roas >= prev_be)
        cur_profitable = (cur_sl > 0) and (cur_roas >= cur_be)
        prev_loss = (prev_sp >= min_spend_th) and ((prev_sl == 0) or (prev_roas < prev_be))
        cur_loss = (cur_sp >= min_spend_th) and ((cur_sl == 0) or (cur_roas < cur_be))

        news_tag = ""
        is_bad = False
        is_good = False
        score = 0.0

        if prev_profitable and cur_loss:
            news_tag = "🔥 赤字転落"
            is_bad = True
            score = 100000.0 + abs(net_diff) + abs(roas_diff) * 200.0
        elif cur_sl == 0 and cur_sp >= min_spend_th and sp_diff >= max(200, int(min_spend_th * 0.7)):
            news_tag = "💸 0円赤字拡大"
            is_bad = True
            score = 50000.0 + sp_diff * 5.0
        elif prev_roas > 0 and cur_sp >= min_spend_th and (
            (cur_roas == 0) or (roas_diff <= -float(roas_abs_th) and (roas_pct is not None and roas_pct <= -float(roas_pct_th)))
        ):
            news_tag = "📉 ROAS急落"
            is_bad = True
            score = 10000.0 + abs(roas_diff) * 300.0 + max(0, -net_diff) * 0.5
        elif prev_loss and cur_profitable:
            news_tag = "✨ 黒字転換"
            is_good = True
            score = 100000.0 + max(0, net_diff) + abs(roas_diff) * 200.0
        elif prev_roas > 0 and cur_sp >= min_spend_th and (
            roas_diff >= float(roas_abs_th) and (roas_pct is not None and roas_pct >= float(roas_pct_th))
        ):
            news_tag = "🚀 ROAS急上昇"
            is_good = True
            score = 10000.0 + roas_diff * 300.0 + max(0, net_diff) * 0.5
        elif prev_sl == 0 and cur_sl >= 5000 and cur_roas >= 10.0:
            news_tag = "🌟 新規ヒット"
            is_good = True
            score = 20000.0 + cur_net

        pct_str = f"{roas_pct:+.0f}%" if roas_pct is not None else ("新規" if cur_roas > 0 else "-")
        rec = {
            "NEWS区分": news_tag if news_tag else ("🔺改善" if roas_diff > 0 else ("🔻悪化" if roas_diff < 0 else "→横ばい")),
            "チャネル": ch, "状態": state, "商品コード": sku, "キャンペーン名": cname,
            "前回ROAS": f"{prev_roas:.2f}倍" if prev_sp > 0 else "-",
            "今回ROAS": f"{cur_roas:.2f}倍" if cur_sp > 0 else "-",
            "ROAS変動": delta_label_map[k],
            "変化率": pct_str,
            "要因メモ": cause_memo,
            "費用増減": sp_diff, "売上増減": sl_diff, "純利益増減": net_diff,
            "今回費用": cur_sp, "今回売上": cur_sl, "今回純利益": cur_net,
            "前回費用": prev_sp, "前回純利益": prev_net,
            "_cpc_pct": cpc_pct, "_cvr_pct": cvr_pct, "_is_str": cur_is,
            "_roas_diff_num": roas_diff, "_score": score,
        }

        if is_bad:
            bad_news.append(rec)
        elif is_good:
            good_news.append(rec)

        if abs(roas_diff) >= 0.05 or sp_diff != 0 or sl_diff != 0:
            diff_rows.append(rec)

    bad_news.sort(key=lambda x: x["_score"], reverse=True)
    good_news.sort(key=lambda x: x["_score"], reverse=True)
    diff_df = pd.DataFrame(diff_rows)
    if not diff_df.empty:
        diff_df = diff_df.sort_values(["_roas_diff_num", "純利益増減"], ascending=[True, True]).reset_index(drop=True)
    return bad_news, good_news, diff_df, delta_label_map


def _render_ad_news_banner(bad_news, good_news, cur_summary, prev_snapshot, snap_status, compare_label="", show_max=5):
    """画面上部に目立つNEWS速報ボックスをHTMLでレンダリングする"""
    if not prev_snapshot:
        st.markdown(f"""
        <div class="ad-news-wrap">
            <div class="ad-news-hdr">
                <div><span class="ad-news-badge" style="background:#0284c7;">BASELINE</span><b>📰 Amazon広告 ROAS変動速報 NEWS</b></div>
                <div style="font-size:12px; color:#cbd5e1;">初回基準を記録済み（{_now_jst_safe().strftime('%Y/%m/%d %H:%M')}）</div>
            </div>
            <div style="padding:10px 14px; font-size:13px; color:#334155; background:#f8fafc;">
                ✅ 今回の広告データ（全体ROAS <b>{cur_summary['total_roas']:.2f}倍</b>）を<b>基準スナップショット</b>として自動保存しました（直近1年分を自動管理）。<br>
                同じ月のCSVを更新すると<b>「⏱️ 同月内の日々の変化」</b>、翌月（例：12月）のCSVを入れると<b>「🗓️ 前月比較（11月 ➔ 12月）」</b>のNEWS速報がここに自動表示されます。
            </div>
        </div>
        """, unsafe_allow_html=True)
        return

    p_sum = prev_snapshot.get("summary", {}) or {}
    p_roas = float(p_sum.get("total_roas", 0.0))
    c_roas = float(cur_summary.get("total_roas", 0.0))
    d_roas = c_roas - p_roas
    d_roas_html = (
        f"<span style='color:#86efac; font-weight:800;'>+{d_roas:.2f}倍 ▲</span>"
        if d_roas > 0.01
        else (f"<span style='color:#fca5a5; font-weight:800;'>{d_roas:.2f}倍 ▼</span>" if d_roas < -0.01 else "<span style='color:#e2e8f0;'>±0.00倍</span>")
    )
    badge_txt = "NEW 更新検知" if snap_status == "UPDATED" else "NEWS 速報"
    badge_bg = "#ef4444" if (snap_status == "UPDATED" or bad_news) else "#2563eb"
    comp_txt = compare_label or f"{prev_snapshot.get('saved_at', '-')} ➔ 最新"

    def _build_news_items_html(items_list, is_bad_side):
        if not items_list:
            empty_msg = "大きなROAS悪化・赤字転落は検知されていません。" if is_bad_side else "大きなROAS急上昇・黒字転換はまだありません。"
            return f"<div style='font-size:12px; color:#64748b; padding:6px 2px;'>{empty_msg}</div>"
        html_parts = []
        for it in items_list[:show_max]:
            tag_cls = "ad-tag-bad" if ("赤字" in it["NEWS区分"] or "急落" in it["NEWS区分"]) else ("ad-tag-warn" if "0円" in it["NEWS区分"] else "ad-tag-good")
            arrow_color = "#dc2626" if is_bad_side else "#15803d"
            net_d_str = f"{int(it['純利益増減']):+,}円"
            cause_s = f" ｜ <span style='color:#475569;'>{it['要因メモ']}</span>" if it.get("要因メモ") and it["要因メモ"] != "-" else ""
            html_parts.append(
                f"<div class='ad-news-item'>"
                f"<div><span class='ad-tag {tag_cls}'>{it['NEWS区分']}</span>"
                f"<span class='ad-tag ad-tag-ch'>{it['チャネル']}</span>"
                f"<b>{it['キャンペーン名']}</b></div>"
                f"<div style='margin-top:3px; color:#334155;'>"
                f"ROAS: <b>{it['前回ROAS']}</b> ➔ <b style='color:{arrow_color}; font-size:13px;'>{it['今回ROAS']}</b> "
                f"(<span style='color:{arrow_color}; font-weight:700;'>{it['ROAS変動']} / {it['変化率']}</span>) ｜ "
                f"純利益差: <b style='color:{arrow_color};'>{net_d_str}</b> ｜ 今回費用: ¥{int(it['今回費用']):,}{cause_s}"
                f"</div></div>"
            )
        if len(items_list) > show_max:
            html_parts.append(f"<div style='font-size:11px; color:#475569; text-align:right; margin-top:4px;'>…ほか {len(items_list) - show_max} 件（下の「📰 ③ 前回比較・変動NEWS一覧」で全件確認）</div>")
        return "".join(html_parts)

    bad_html = _build_news_items_html(bad_news, is_bad_side=True)
    good_html = _build_news_items_html(good_news, is_bad_side=False)

    st.markdown(f"""
    <div class="ad-news-wrap">
        <div class="ad-news-hdr">
            <div>
                <span class="ad-news-badge" style="background:{badge_bg};">{badge_txt}</span>
                <b>📰 Amazon広告 ROAS変動速報 NEWS</b>
                <span style="font-size:12px; color:#cbd5e1; margin-left:8px;">比較: {comp_txt}</span>
            </div>
            <div>
                全体ROAS: <b>{p_roas:.2f}倍</b> ➔ <b>{c_roas:.2f}倍</b> ({d_roas_html})
            </div>
        </div>
        <div class="ad-news-grid">
            <div class="ad-news-col-bad">
                <div class="ad-news-col-title" style="color:#991b1b;">
                    <span>🔻 悪化・赤字転落アラート</span>
                    <span style="font-size:12px; background:#fee2e2; padding:1px 8px; border-radius:999px;">{len(bad_news)} 件</span>
                </div>
                {bad_html}
            </div>
            <div class="ad-news-col-good">
                <div class="ad-news-col-title" style="color:#166534;">
                    <span>🔺 急上昇・黒字転換ハイライト</span>
                    <span style="font-size:12px; background:#dcfce7; padding:1px 8px; border-radius:999px;">{len(good_news)} 件</span>
                </div>
                {good_html}
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)


def _render_ad_insights_panel(eval_df, prev_snapshot, bad_news, good_news, is_mom_mode=False, sel_ym="", prev_ym=""):
    """日々の変化・前月比較から自動で気づき・改善アクションを診断して表示する"""
    if eval_df is None or eval_df.empty:
        return

    cur_sp = int(eval_df["広告費用"].sum())
    cur_sl = int(eval_df["広告売上"].sum())
    cur_clk = int(eval_df["クリック数"].sum())
    cur_ord = int(eval_df["購入数"].sum())
    cur_cpc = (cur_sp / cur_clk) if cur_clk > 0 else 0.0
    cur_cvr = (cur_ord / cur_clk * 100.0) if cur_clk > 0 else 0.0

    cards = []

    # ① 全体効率変化 & 月初ブレ注意喚起
    if prev_snapshot:
        ps = prev_snapshot.get("summary", {}) or {}
        p_sp = int(ps.get("total_spend", 0))
        p_cpc = float(ps.get("avg_cpc", 0.0))
        p_cvr = float(ps.get("avg_cvr", 0.0))
        msg_1 = []
        if p_cpc > 0 and cur_cpc > 0:
            cpc_d_pct = (cur_cpc - p_cpc) / p_cpc * 100.0
            if cpc_d_pct >= 12:
                msg_1.append(f"⚠️ <b>平均CPCが上昇</b>（{p_cpc:.1f}円 ➔ <b>{cur_cpc:.1f}円</b> / {cpc_d_pct:+.0f}%）。繁忙期や競合入札の影響が出ているため、ROAS低下商品の入札上限を1〜2割抑えるのが有効です。")
            elif cpc_d_pct <= -10:
                msg_1.append(f"✅ <b>平均CPCが低下</b>（{p_cpc:.1f}円 ➔ <b>{cur_cpc:.1f}円</b> / {cpc_d_pct:+.0f}%）。効率よくクリックを獲得できています。")
            else:
                msg_1.append(f"平均CPCは安定推移（{p_cpc:.1f}円 ➔ <b>{cur_cpc:.1f}円</b>）。")
        if p_cvr > 0 and cur_cvr > 0:
            cvr_d = cur_cvr - p_cvr
            if cvr_d <= -1.5:
                msg_1.append(f"⚠️ <b>平均CVRが低下</b>（{p_cvr:.1f}% ➔ <b>{cur_cvr:.1f}%</b>）。価格競争力・カート獲得率・在庫切れ（特に主力SKU）を確認してください。")
            elif cvr_d >= 1.5:
                msg_1.append(f"✅ <b>平均CVRが改善</b>（{p_cvr:.1f}% ➔ <b>{cur_cvr:.1f}%</b>）。需要期に乗っているため増額好機です。")
        if is_mom_mode and p_sp > 0 and cur_sp < (p_sp * 0.35):
            msg_1.append(f"📅 <b>月序盤のブレに注意：</b>{sel_ym}の消化費用（¥{cur_sp:,}）は{prev_ym}比 <b>{cur_sp/p_sp*100:.0f}%</b> のため、個別商品の停止判断はクリック20回以上溜まってから行うのが安全です。")
        if msg_1:
            cards.append(("📊 全体効率（CPC・CVR）の診断", "<br>".join(msg_1)))

    # ② 悪化商品の原因切り分け
    if bad_news:
        cpc_up_skus = [x["商品コード"] or x["キャンペーン名"][:12] for x in bad_news if x.get("_cpc_pct") is not None and x["_cpc_pct"] >= 20.0]
        cvr_dn_skus = [x["商品コード"] or x["キャンペーン名"][:12] for x in bad_news if x.get("_cvr_pct") is not None and x["_cvr_pct"] <= -25.0]
        zero_skus = [x["商品コード"] or x["キャンペーン名"][:12] for x in bad_news if "0円" in x.get("NEWS区分", "")]
        parts_2 = []
        if zero_skus:
            parts_2.append(f"💸 <b>売上0円赤字（{len(zero_skus)}件）：</b>{', '.join(zero_skus[:4])} ➔ 即一時停止または除外KW設定を検討")
        if cpc_up_skus:
            parts_2.append(f"📈 <b>入札高騰型（CPC+20%超）：</b>{', '.join(cpc_up_skus[:4])} ➔ 上限入札額を10〜20%引き下げ")
        if cvr_dn_skus:
            parts_2.append(f"🛒 <b>転換低下型（CVR-25%超）：</b>{', '.join(cvr_dn_skus[:4])} ➔ カート獲得・在庫・価格・レビューを確認")
        if not parts_2:
            top_b = ", ".join([(x["商品コード"] or x["キャンペーン名"][:12]) for x in bad_news[:4]])
            parts_2.append(f"🔻 <b>優先見直し対象：</b>{top_b}（クリック数と検索語句レポートでムダ流入を確認）")
        cards.append(("🔧 悪化商品の原因別アクション", "<br>".join(parts_2)))

    # ③ 好調商品・増額チャンスの具体提案
    star_df = eval_df[eval_df["判定"] == "🌟 増額チャンス"].sort_values("広告純利益", ascending=False)
    boost_good = [x for x in good_news if ("<5%" in str(x.get("_is_str", "")) or str(x.get("_is_str", "")).strip() == "0")]
    parts_3 = []
    if boost_good:
        g_skus = ", ".join([(x["商品コード"] or x["キャンペーン名"][:12]) for x in boost_good[:4]])
        parts_3.append(f"🚀 <b>急上昇＆露出余地あり：</b>{g_skus} ➔ 検索上部ISが低く伸びしろ大。日予算UP推奨")
    if not star_df.empty:
        top_stars = ", ".join(star_df["商品コード"].replace("", "—").head(4).tolist())
        parts_3.append(f"🌟 <b>増額チャンス主力（{len(star_df)}件）：</b>{top_stars} 等。予算引き上げ前に<b>商品コードクリックでロジザード在庫</b>を確認してください。")
    if parts_3:
        cards.append(("🚀 伸ばすべき商品の提案", "<br>".join(parts_3)))

    # ④ チャネル効率（ベンダー vs セラー）
    v_sub = eval_df[eval_df["チャネル"] == "ベンダー"]
    s_sub = eval_df[eval_df["チャネル"] == "セラー"]
    if not v_sub.empty and not s_sub.empty and v_sub["広告費用"].sum() > 0 and s_sub["広告費用"].sum() > 0:
        v_r = v_sub["広告売上"].sum() / v_sub["広告費用"].sum()
        s_r = s_sub["広告売上"].sum() / s_sub["広告費用"].sum()
        v_cvr = (v_sub["購入数"].sum() / max(1, v_sub["クリック数"].sum())) * 100.0
        s_cvr = (s_sub["購入数"].sum() / max(1, s_sub["クリック数"].sum())) * 100.0
        v_cpc = v_sub["広告費用"].sum() / max(1, v_sub["クリック数"].sum())
        s_cpc = s_sub["広告費用"].sum() / max(1, s_sub["クリック数"].sum())
        ch_msg = (
            f"🏢 ベンダー（ROAS <b>{v_r:.1f}倍</b> / CPC {v_cpc:.1f}円 / CVR {v_cvr:.1f}%） vs "
            f"🛒 セラー（ROAS <b>{s_r:.1f}倍</b> / CPC {s_cpc:.1f}円 / CVR {s_cvr:.1f}%）。"
        )
        if v_r > s_r * 1.25:
            ch_msg += "<br>💡 ベンダー側が明確に高効率です。重複出稿している品番は「⚖️ ④ 重複出稿チェック」でベンダーへ寄せる余地があります。"
        elif s_r > v_r * 1.25:
            ch_msg += "<br>💡 セラー側が高効率です。利益額の大きいセラー主力への予算配分を優先してください。"
        cards.append(("⚖️ ベンダー vs セラー効率バランス", ch_msg))

    if not cards:
        return

    card_html = "".join(
        f"<div class='ad-advice-card'><div style='font-weight:800; color:#0f172a; margin-bottom:3px;'>{t}</div><div>{b}</div></div>"
        for t, b in cards
    )
    st.markdown(f"""
    <div class="ad-advice-wrap">
        <div class="ad-advice-title">
            <span>💡 日々の変化・前月比較からの気づき＆改善アドバイス（自動診断）</span>
            <span style="font-size:11px; color:#64748b; font-weight:600;">直近1年データ連動</span>
        </div>
        <div class="ad-advice-grid">{card_html}</div>
    </div>
    """, unsafe_allow_html=True)


if view_type == '📢 Amazon広告ROAS・損益分岐分析':
    st.markdown("#### 📢 Amazon広告ROAS・損益分岐分析（月別自動切替・直近1年保持・ROAS変動NEWS）")
    # 画面を開いた瞬間にGoogleドライブの「アマゾン売上」「広告済み」から最新広告CSVだけ超軽量自動同期（古い11:02キャッシュも自動掃除）
    _sync_amazon_ad_csvs_from_gdrive(force=False, min_interval_sec=90)
    _ad_sync_msg = st.session_state.get("_amz_ad_autosync_msg", "")
    if _ad_sync_msg:
        st.caption(f"{_ad_sync_msg}")
    else:
        st.caption("※`アマゾン売上`（進行中）と `アマゾン売上\\広告済み`（確定済）の `11月ベンダー広告.csv`・`12月セラー広告.csv` 等を月別に自動検出します。")

    monthly_ad_map, ad_file_diag_rows = _discover_monthly_amazon_ad_csvs(keep_months=AMAZON_AD_RETENTION_MONTHS, return_diag=True)
    avail_ad_yms = list(monthly_ad_map.keys())

    # 月選択バー ＋ 比較モード切替 ＋ CSV更新パネル
    top_m1, top_m2, top_m3 = st.columns([2.05, 1.9, 1.55])
    with top_m1:
        if avail_ad_yms:
            _ad_cur = st.session_state.get("amz_ad_target_ym_sel", avail_ad_yms[0])
            if _ad_cur not in avail_ad_yms:
                _ad_cur = avail_ad_yms[0]
            sel_ad_ym = render_month_calendar_picker(
                "📅 表示対象月（直近1年自動保持）", avail_ad_yms, _ad_cur, mode="single", key="amz_ad_target_ym_sel"
            )
            st.session_state["amz_ad_target_ym_sel"] = sel_ad_ym
            _info_ad_m = monthly_ad_map[sel_ad_ym]
            _tag_ad = "📦 広告済み" if _info_ad_m.get("archived") else "🔥 進行中"
            _chs_ad = [c for c, k in (("V", "ベンダー"), ("S", "セラー")) if _info_ad_m.get(k)]
            st.caption(f"状態: **{_tag_ad}** ／ 読込済: **{'+'.join(_chs_ad) or '-'}**")
        else:
            sel_ad_ym = _now_jst_safe().strftime("%Y年%m月")
            st.warning("広告CSVが未検出です")

    cur_month_info = monthly_ad_map.get(sel_ad_ym, {"ベンダー": None, "セラー": None, "archived": False})
    v_rec = cur_month_info.get("ベンダー")
    s_rec = cur_month_info.get("セラー")
    v_ad_path, v_ad_mt = (v_rec["path"], v_rec["mtime"]) if v_rec else (None, 0.0)
    s_ad_path, s_ad_mt = (s_rec["path"], s_rec["mtime"]) if s_rec else (None, 0.0)

    # 前月（sel_ad_ymより古い直近の月）を特定
    sel_ym_idx = avail_ad_yms.index(sel_ad_ym) if sel_ad_ym in avail_ad_yms else -1
    prev_month_ym = avail_ad_yms[sel_ym_idx + 1] if (0 <= sel_ym_idx < len(avail_ad_yms) - 1) else None

    df_ad_v = _load_amazon_ad_csv_cached(v_ad_path, v_ad_mt, "ベンダー") if v_ad_path else pd.DataFrame()
    df_ad_s = _load_amazon_ad_csv_cached(s_ad_path, s_ad_mt, "セラー") if s_ad_path else pd.DataFrame()

    with top_m2:
        _v_dt_s = (datetime.utcfromtimestamp(v_ad_mt) + timedelta(hours=9)).strftime("%m/%d %H:%M") if v_ad_path else "未検出"
        _s_dt_s = (datetime.utcfromtimestamp(s_ad_mt) + timedelta(hours=9)).strftime("%m/%d %H:%M") if s_ad_path else "未検出"
        _v_bn = os.path.basename(v_ad_path) if v_ad_path else "なし"
        _s_bn = os.path.basename(s_ad_path) if s_ad_path else "なし"
        _v_stat = (
            f"費¥{int(df_ad_v['広告費用'].sum()):,} / 売¥{int(df_ad_v['広告売上'].sum()):,} / 購入{int(df_ad_v['購入数'].sum()):,} / ROAS {(df_ad_v['広告売上'].sum()/max(1, df_ad_v['広告費用'].sum())):.2f}"
            if not df_ad_v.empty else "読込なし"
        )
        _s_stat = (
            f"費¥{int(df_ad_s['広告費用'].sum()):,} / 売¥{int(df_ad_s['広告売上'].sum()):,} / 購入{int(df_ad_s['購入数'].sum()):,} / ROAS {(df_ad_s['広告売上'].sum()/max(1, df_ad_s['広告費用'].sum())):.2f}"
            if not df_ad_s.empty else "読込なし"
        )
        st.markdown(
            f"<div style='border:1px solid #cbd5e1; border-radius:6px; padding:6px 10px; background:#f8fafc; font-size:11.5px; line-height:1.5; margin-top:2px;'>"
            f"🏢 <b>ベンダー:</b> {_v_bn} <span style='color:#64748b;'>({_v_dt_s})</span><br>"
            f"<span style='color:#1e40af; font-weight:700;'>　└ CSV単独計: {_v_stat}</span><br>"
            f"🛒 <b>セラー:</b> {_s_bn} <span style='color:#64748b;'>({_s_dt_s})</span><br>"
            f"<span style='color:#0f766e; font-weight:700;'>　└ CSV単独計: {_s_stat}</span>"
            f"</div>",
            unsafe_allow_html=True
        )

    with top_m3:
        if st.button("🔄 ドライブから最新広告CSVを今すぐ取得", type="primary", use_container_width=True, key="sync_amz_ad_fast_btn"):
            _sync_amazon_ad_csvs_from_gdrive(force=True)
            _load_amazon_ad_csv_cached.clear()
            st.rerun()
        with st.expander("📥 広告CSVを手動アップロード", expanded=(not v_ad_path and not s_ad_path)):
            up_ad_files = st.file_uploader(
                "月別広告CSV（例: 12月ベンダー広告.csv / 12月セラー広告.csv）を直接登録",
                type=["csv", "xlsx"],
                accept_multiple_files=True,
                key="amz_ad_csv_direct_up"
            )
            if up_ad_files and st.button("💾 広告CSVを保存してNEWS更新", use_container_width=True, key="save_amz_ad_csv_btn"):
                saved_ad_cnt = 0
                for af in up_ad_files:
                    fn_ad = af.name
                    save_fn_ad = fn_ad if fn_ad.startswith("amz_ad_") else f"amz_ad_{fn_ad}"
                    dst_ad = os.path.join(GDRIVE_SYNC_DIR, save_fn_ad)
                    with open(dst_ad, "wb") as f_out:
                        f_out.write(af.getbuffer())
                    upload_file_to_gdrive(dst_ad, save_fn_ad)
                    saved_ad_cnt += 1
                if saved_ad_cnt > 0:
                    _load_amazon_ad_csv_cached.clear()
                    st.session_state["_amz_ad_autosync_ts"] = time.time()
                    st.success(f"✅ {saved_ad_cnt} 件の広告CSVを保存しました！")
                    time.sleep(0.4)
                    st.rerun()

    with st.expander(f"🔍 読込済み広告CSVファイル一覧・検算診断（検出 {len(ad_file_diag_rows)} ファイル / 対象月 {len(avail_ad_yms)} ヶ月）", expanded=False):
        st.caption("※他月のデータが混ざることはありません（選択中の対象月＝1ファイルずつ単独読込）。Amazon管理画面の数値と違う場合は、下の『採用中』ファイル名と『CSV単独計』を確認し、Amazonコンソールで日付を正しく選んでダウンロードしたか照合してください。")
        if ad_file_diag_rows:
            render_universal_table(pd.DataFrame(ad_file_diag_rows), max_h=240)
        _gd_ad_log = st.session_state.get("_gdrive_ad_diag", [])
        if _gd_ad_log:
            st.caption("☁️ 直近ドライブ同期で検出した広告ファイル: " + " ｜ ".join(_gd_ad_log[:12]))

    raw_ads_df = pd.concat([d for d in [df_ad_v, df_ad_s] if not d.empty], ignore_index=True) if (not df_ad_v.empty or not df_ad_s.empty) else pd.DataFrame()

    if raw_ads_df.empty:
        st.info("まだ広告CSVが読み込まれていません。Googleドライブの `アマゾン売上`（または `広告済み`）に `12月ベンダー広告.csv` 等を置いて「☁️ 再同期」を押すか、右上のアップローダーから登録してください。")
        st.stop()

    _, _, _amz_seller_prof_map, _amz_vendor_prof_map = load_amazon_sku_and_profit_masters()
    _hist_v_pmap, _hist_s_pmap = _build_amazon_hist_price_maps(len(df), _data_sig)

    with st.expander("⚙️ 損益分岐・赤字判定 ＆ NEWS速報の感度設定", expanded=False):
        p_c1, p_c2, p_c3, p_c4 = st.columns(4)
        with p_c1:
            ad_def_v_mgn = st.slider("ベンダー未登録時の想定粗利率(%)", 10, 60, 30, step=5, key="ad_def_v_mgn")
        with p_c2:
            ad_def_s_mgn = st.slider("セラー未登録時の想定粗利率(%)", 10, 60, 30, step=5, key="ad_def_s_mgn")
        with p_c3:
            ad_seller_fee = st.slider("セラーAmazon手数料＋FBA率(%)", 10, 45, 25, step=1, key="ad_seller_fee")
        with p_c4:
            ad_star_roas = st.slider("🌟 増額チャンス判定ROAS下限(倍)", 8, 30, 15, step=1, key="ad_star_roas")
        n_c1, n_c2, n_c3 = st.columns(3)
        with n_c1:
            news_min_spend = st.slider("📰 NEWS対象の最低広告費(円)", 100, 3000, 300, step=100, key="ad_news_min_spend")
        with n_c2:
            news_roas_abs = st.slider("📰 ROAS急落・急上昇の変動幅(±倍)", 1.0, 10.0, 3.0, step=0.5, key="ad_news_roas_abs")
        with n_c3:
            news_roas_pct = st.slider("📰 ROAS変化率のしきい値(±%)", 10, 60, 20, step=5, key="ad_news_roas_pct")

    def _eval_month_bundle(month_info_dict):
        vr = month_info_dict.get("ベンダー")
        sr = month_info_dict.get("セラー")
        dv = _load_amazon_ad_csv_cached(vr["path"], vr["mtime"], "ベンダー") if vr else pd.DataFrame()
        ds = _load_amazon_ad_csv_cached(sr["path"], sr["mtime"], "セラー") if sr else pd.DataFrame()
        parts = [d for d in (dv, ds) if not d.empty]
        if not parts:
            return pd.DataFrame()
        return _evaluate_amazon_ads_profitability(
            pd.concat(parts, ignore_index=True),
            cost_master_dict,
            member_default_min_map,
            _amz_seller_prof_map,
            _amz_vendor_prof_map,
            _hist_v_pmap,
            _hist_s_pmap,
            default_vendor_margin_pct=ad_def_v_mgn,
            default_seller_margin_pct=ad_def_s_mgn,
            seller_fee_pct=ad_seller_fee,
            star_roas_th=float(ad_star_roas),
        )

    eval_df = _evaluate_amazon_ads_profitability(
        raw_ads_df,
        cost_master_dict,
        member_default_min_map,
        _amz_seller_prof_map,
        _amz_vendor_prof_map,
        _hist_v_pmap,
        _hist_s_pmap,
        default_vendor_margin_pct=ad_def_v_mgn,
        default_seller_margin_pct=ad_def_s_mgn,
        seller_fee_pct=ad_seller_fee,
        star_roas_th=float(ad_star_roas),
    )

    # 自動スナップショット記録（直近1年自動保持）
    ad_hist_list, ad_snap_status = _auto_record_ad_snapshot(eval_df, ym_label=sel_ad_ym, v_label=_v_dt_s, s_label=_s_dt_s)
    same_ym_prev_snaps = [h for h in ad_hist_list if str(h.get("ym", "") or "") == sel_ad_ym][1:]

    # 比較モード（前月比較 vs 同月内・日々の変化）
    comp_opts = []
    if prev_month_ym:
        comp_opts.append(f"🗓️ 前月比較（{prev_month_ym} ➔ {sel_ad_ym}）")
    if same_ym_prev_snaps:
        comp_opts.append(f"⏱️ 同月内の日々の変化（{sel_ad_ym}：前回更新比 / 履歴{len(same_ym_prev_snaps)}件）")
    if not comp_opts:
        comp_opts = ["⏱️ 同月内の日々の変化（次回更新から自動比較）"]

    # デフォルト：同月内で今更新された直後なら日々の変化、月初（同月内履歴まだ無し）なら前月比較を優先
    default_comp_idx = 0
    if len(comp_opts) >= 2 and ad_snap_status == "UPDATED":
        default_comp_idx = 1

    cmp_c1, cmp_c2 = st.columns([2.6, 2.2])
    with cmp_c1:
        sel_comp_mode = st.radio("🔄 NEWS比較モード", comp_opts, index=default_comp_idx, horizontal=True, key=f"ad_comp_mode_{sel_ad_ym}")

    is_mom_compare = sel_comp_mode.startswith("🗓️") and (prev_month_ym is not None)
    selected_prev_snap = None
    compare_banner_label = ""

    if is_mom_compare:
        prev_m_eval = _eval_month_bundle(monthly_ad_map[prev_month_ym])
        if not prev_m_eval.empty:
            selected_prev_snap = _build_ad_snapshot(prev_m_eval, ym_label=prev_month_ym, custom_label=f"{prev_month_ym}実績")
            compare_banner_label = f"{prev_month_ym} ➔ {sel_ad_ym}（月次比較）"
    elif same_ym_prev_snaps:
        with cmp_c2:
            if len(same_ym_prev_snaps) == 1:
                selected_prev_snap = same_ym_prev_snaps[0]
            else:
                _prev_labels = [
                    f"{i+1}回前：{sp.get('saved_at', '-')}（ROAS {sp.get('summary', {}).get('total_roas', 0):.2f}倍 / ¥{int(sp.get('summary', {}).get('total_spend', 0)):,}）"
                    for i, sp in enumerate(same_ym_prev_snaps)
                ]
                _sel_prev_idx = st.selectbox(
                    "比較する過去更新時点",
                    range(len(_prev_labels)),
                    format_func=lambda idx_i: _prev_labels[idx_i],
                    index=0,
                    key=f"ad_news_prev_snap_sel_{sel_ad_ym}"
                )
                selected_prev_snap = same_ym_prev_snaps[_sel_prev_idx]
        if selected_prev_snap:
            compare_banner_label = f"{sel_ad_ym}内 {selected_prev_snap.get('saved_at', '-')} ➔ 最新（日々の変化）"

    cur_summary_obj = {
        "total_spend": int(eval_df["広告費用"].sum()),
        "total_sales": int(eval_df["広告売上"].sum()),
        "total_roas": round(eval_df["広告売上"].sum() / eval_df["広告費用"].sum(), 2) if eval_df["広告費用"].sum() > 0 else 0.0,
    }
    bad_news_list, good_news_list, news_diff_df, roas_delta_map = _compute_ad_roas_news(
        eval_df,
        selected_prev_snap,
        min_spend_th=news_min_spend,
        roas_abs_th=news_roas_abs,
        roas_pct_th=news_roas_pct,
    )
    eval_df["前回比ROAS"] = eval_df.apply(lambda r: roas_delta_map.get(_ad_campaign_key(r), "-"), axis=1)

    # 📰 見逃さないROAS変動速報NEWSパネル
    _render_ad_news_banner(bad_news_list, good_news_list, cur_summary_obj, selected_prev_snap, ad_snap_status, compare_label=compare_banner_label, show_max=5)

    # 💡 日々の変化・前月比較からの気づき＆改善アドバイス（自動診断）
    _render_ad_insights_panel(eval_df, selected_prev_snap, bad_news_list, good_news_list, is_mom_mode=is_mom_compare, sel_ym=sel_ad_ym, prev_ym=(prev_month_ym or ""))

    # 全体KPIサマリー
    tot_spend = int(eval_df["広告費用"].sum())
    tot_sales = int(eval_df["広告売上"].sum())
    tot_gp = int(eval_df["推定粗利額"].sum())
    tot_net = int(eval_df["広告純利益"].sum())
    tot_roas = (tot_sales / tot_spend) if tot_spend > 0 else 0.0
    tot_acos = (tot_spend / tot_sales * 100.0) if tot_sales > 0 else 0.0

    v_sub_kpi = eval_df[eval_df["チャネル"] == "ベンダー"]
    s_sub_kpi = eval_df[eval_df["チャネル"] == "セラー"]
    v_roas_k = (v_sub_kpi["広告売上"].sum() / v_sub_kpi["広告費用"].sum()) if v_sub_kpi["広告費用"].sum() > 0 else 0.0
    s_roas_k = (s_sub_kpi["広告売上"].sum() / s_sub_kpi["広告費用"].sum()) if s_sub_kpi["広告費用"].sum() > 0 else 0.0

    act_red_df = eval_df[(eval_df["状態"] == "有効") & (eval_df["判定"].str.contains("🚨"))]
    act_red_spend = int(act_red_df["広告費用"].sum())
    act_star_df = eval_df[eval_df["判定"] == "🌟 増額チャンス"]
    matched_cnt = int((eval_df["原価根拠"] != "想定粗利率").sum())

    st.markdown(f"""
    <div style="display:grid; grid-template-columns: repeat(4, 1fr); gap:10px; margin:8px 0 12px 0;">
        <div style="border:1px solid #cbd5e1; border-top:4px solid #2563eb; border-radius:6px; padding:10px 12px; background:#f8fafc;">
            <div style="font-size:12px; color:#475569; font-weight:700;">💸 {sel_ad_ym} 広告費用合計（全{len(eval_df):,}件）</div>
            <div style="font-size:21px; font-weight:800; color:#0f172a; margin-top:2px;">¥{tot_spend:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:2px;">ベンダー: <b>¥{int(v_sub_kpi['広告費用'].sum()):,}</b> ｜ セラー: <b>¥{int(s_sub_kpi['広告費用'].sum()):,}</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:6px; padding:10px 12px; background:#eff6ff;">
            <div style="font-size:12px; color:#1e40af; font-weight:700;">💰 広告経由売上 ／ ROAS（ACOS）</div>
            <div style="font-size:21px; font-weight:800; color:#1d4ed8; margin-top:2px;">¥{tot_sales:,} <span style="font-size:14px;">({tot_roas:.2f}倍)</span></div>
            <div style="font-size:11px; color:#1e3a8a; margin-top:2px;">ACOS: <b>{tot_acos:.1f}%</b> ｜ V: <b>{v_roas_k:.2f}倍</b> / S: <b>{s_roas_k:.2f}倍</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid {'#16a34a' if tot_net >= 0 else '#dc2626'}; border-radius:6px; padding:10px 12px; background:{'#f0fdf4' if tot_net >= 0 else '#fef2f2'};">
            <div style="font-size:12px; color:{'#166534' if tot_net >= 0 else '#991b1b'}; font-weight:700;">📈 推定広告純利益（粗利 − 広告費）</div>
            <div style="font-size:21px; font-weight:800; color:{'#15803d' if tot_net >= 0 else '#dc2626'}; margin-top:2px;">¥{tot_net:+,}</div>
            <div style="font-size:11px; color:#334155; margin-top:2px;">推定粗利: <b>¥{tot_gp:,}</b> ｜ 原価突合済: <b>{matched_cnt:,}/{len(eval_df):,}件</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #dc2626; border-radius:6px; padding:10px 12px; background:#fef2f2;">
            <div style="font-size:12px; color:#991b1b; font-weight:700;">🚨 配信中の赤字警戒 ／ 🌟 増額チャンス</div>
            <div style="font-size:21px; font-weight:800; color:#dc2626; margin-top:2px;">{len(act_red_df):,} 件 <span style="font-size:13px; color:#7f1d1d;">(¥{act_red_spend:,})</span></div>
            <div style="font-size:11px; color:#166534; margin-top:2px;">🌟 高ROAS＆露出5%未満の主力: <b>{len(act_star_df):,} 件</b></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    news_tot_cnt = len(bad_news_list) + len(good_news_list)
    ad_sub_view = st.radio(
        "表示切替",
        [
            "📋 ① 全キャンペーン損益分岐・赤字判定一覧",
            f"🚨 ② 即アクション：停止候補({len(act_red_df)}件) ＆ 増額チャンス({len(act_star_df)}件)",
            f"📰 ③ 前回/前月比較・変動NEWS一覧({news_tot_cnt}件)",
            "⚖️ ④ ベンダー×セラー 重複出稿チェック",
            "📊 ⑤ ROAS帯別パフォーマンス集計",
            f"📆 ⑥ 月別推移（直近1年 / {len(avail_ad_yms)}ヶ月分）",
        ],
        horizontal=True,
        key="amz_ad_sub_view_radio"
    )

    if ad_sub_view.startswith("📋"):
        fc1, fc2, fc3, fc4, fc5 = st.columns([1.0, 1.0, 1.4, 1.5, 1.2])
        with fc1:
            sel_ad_ch = st.selectbox("チャネル", ["（すべて）", "ベンダー", "セラー"], key="ad_f_ch")
        with fc2:
            sel_ad_state = st.selectbox("配信状態", ["（すべて）", "有効のみ", "一時停止・終了"], index=0, key="ad_f_state")
        with fc3:
            verdict_opts = ["（すべて）", "🚨 赤字のみ(売上0円＋ROAS不足)", "🚨 赤字(売上0円・要停止)", "🚨 赤字(ROAS不足)", "⚠️ ギリギリ黒字(要注意)", "🌟 増額チャンス", "✅ 黒字(良好)"]
            sel_ad_verdict = st.selectbox("赤字・黒字判定", verdict_opts, key="ad_f_verdict")
        with fc4:
            kw_ad = st.text_input("🔍 品番(SKU)・キャンペーン名検索", placeholder="例: AKS-201, ADC-07, トイレ...", key="ad_f_kw")
        with fc5:
            sort_ad_col = st.selectbox("並び替え", ["広告費用 (高い順)", "広告純利益 (低い順=赤字優先)", "広告純利益 (高い順)", "広告売上 (高い順)", "ROAS (低い順)", "ROAS (高い順)"], index=0, key="ad_f_sort")

        chk_c1, chk_c2 = st.columns([2.5, 1.5])
        with chk_c1:
            only_spend_pos = st.checkbox("💸 費用が発生しているキャンペーンのみ表示（費用0円を隠す）", value=True, key="ad_only_spend_chk")

        w_ad = eval_df.copy()
        if sel_ad_ch != "（すべて）":
            w_ad = w_ad[w_ad["チャネル"] == sel_ad_ch]
        if sel_ad_state == "有効のみ":
            w_ad = w_ad[w_ad["状態"] == "有効"]
        elif sel_ad_state == "一時停止・終了":
            w_ad = w_ad[w_ad["状態"] != "有効"]
        if only_spend_pos:
            w_ad = w_ad[w_ad["広告費用"] > 0]
        if sel_ad_verdict == "🚨 赤字のみ(売上0円＋ROAS不足)":
            w_ad = w_ad[w_ad["判定"].str.contains("🚨")]
        elif sel_ad_verdict != "（すべて）":
            w_ad = w_ad[w_ad["判定"] == sel_ad_verdict]
        if kw_ad.strip():
            k_a = kw_ad.strip()
            w_ad = w_ad[w_ad["商品コード"].str.contains(k_a, case=False, na=False) | w_ad["キャンペーン名"].str.contains(k_a, case=False, na=False)]

        if sort_ad_col == "広告費用 (高い順)":
            w_ad = w_ad.sort_values(["広告費用", "広告純利益"], ascending=[False, True])
        elif sort_ad_col == "広告純利益 (低い順=赤字優先)":
            w_ad = w_ad.sort_values(["広告純利益", "広告費用"], ascending=[True, False])
        elif sort_ad_col == "広告純利益 (高い順)":
            w_ad = w_ad.sort_values("広告純利益", ascending=False)
        elif sort_ad_col == "広告売上 (高い順)":
            w_ad = w_ad.sort_values("広告売上", ascending=False)
        elif sort_ad_col == "ROAS (低い順)":
            w_ad = w_ad.sort_values(["ROAS", "広告費用"], ascending=[True, False])
        else:
            w_ad = w_ad.sort_values(["ROAS", "広告売上"], ascending=[False, False])

        w_ad = w_ad.reset_index(drop=True)
        disp_cols_ad = [
            "判定", "チャネル", "状態", "商品コード", "キャンペーン名",
            "日予算", "広告費用", "広告売上", "ROAS表示", "前回比ROAS", "損益分岐ROAS", "ACOS",
            "推定粗利額", "広告純利益", "購入数", "クリック数", "CPC", "CVR",
            "単価原価", "1個粗利", "実効粗利率", "検索上部IS", "原価根拠"
        ]
        out_ad_tbl = w_ad[[c for c in disp_cols_ad if c in w_ad.columns]].rename(columns={"ROAS表示": "ROAS"}).copy()
        out_ad_tbl.insert(0, "番号", range(1, len(out_ad_tbl) + 1))

        f_sp = int(w_ad["広告費用"].sum())
        f_sl = int(w_ad["広告売上"].sum())
        f_np = int(w_ad["広告純利益"].sum())
        f_roas = (f_sl / f_sp) if f_sp > 0 else 0.0
        with chk_c2:
            st.download_button(
                "📥 抽出結果をExcel保存",
                data=generate_excel_bytes(out_ad_tbl, f"Amazon広告_{sel_ad_ym}"),
                file_name=f"Amazon広告ROAS分析_{sel_ad_ym}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_amz_ad_all_xlsx"
            )
        st.markdown(
            f"<div class='total-card' style='margin-bottom:6px;'>"
            f"<b>抽出件数:</b> {len(w_ad):,} 件 &nbsp;|&nbsp; "
            f"<b>広告費計:</b> ¥{f_sp:,} &nbsp;|&nbsp; "
            f"<b>広告売上計:</b> ¥{f_sl:,}（ROAS: <b>{f_roas:.2f}倍</b>） &nbsp;|&nbsp; "
            f"<b>推定広告純利益:</b> <span style='color:{'#16a34a' if f_np >= 0 else '#dc2626'}; font-weight:bold;'>¥{f_np:+,}</span>"
            f"</div>",
            unsafe_allow_html=True
        )
        st.caption("💡 表内の **「🔍 商品コード」** をクリックすると、ロジザード現在庫・弥生確保数の詳細POPが開きます（在庫が少ない商品の広告停止判断にも使えます）。")
        clicked_ad_sku = render_clickable_product_table(out_ad_tbl, comp_key=f"amz_ad_main_tbl_{sel_ad_ym}", max_h=560)
        if clicked_ad_sku and isinstance(clicked_ad_sku, dict) and clicked_ad_sku.get("sku"):
            last_ad_ts = st.session_state.get("_last_ad_sku_click_ts", 0)
            cur_ad_ts = clicked_ad_sku.get("ts", 0)
            if cur_ad_ts != last_ad_ts:
                st.session_state["_last_ad_sku_click_ts"] = cur_ad_ts
                c_sk = clicked_ad_sku["sku"]
                show_product_inventory_dialog(c_sk, jan_title_dict.get(c_sk, c_sk))

    elif ad_sub_view.startswith("🚨"):
        st.markdown("##### 🚨 ① 今すぐ停止・入札見直しすべき配信中キャンペーン（赤字・売上0円）")
        red_list = eval_df[(eval_df["状態"] == "有効") & (eval_df["判定"].str.contains("🚨"))].sort_values("広告純利益", ascending=True).reset_index(drop=True)
        if not red_list.empty:
            red_cols = ["判定", "チャネル", "ターゲティング", "商品コード", "キャンペーン名", "日予算", "広告費用", "広告売上", "ROAS表示", "前回比ROAS", "損益分岐ROAS", "広告純利益", "クリック数", "購入数", "CPC", "原価根拠"]
            red_out = red_list[red_cols].rename(columns={"ROAS表示": "ROAS"})
            red_out.insert(0, "優先", range(1, len(red_out) + 1))
            r_c1, r_c2 = st.columns([3.8, 1.2])
            with r_c1:
                st.markdown(f"<div class='total-card' style='border-left-color:#dc2626;'><b>配信中の赤字件数:</b> {len(red_list)} 件 &nbsp;|&nbsp; <b>ムダ広告費計:</b> <span style='color:#dc2626; font-weight:bold;'>¥{int(red_list['広告費用'].sum()):,}</span> &nbsp;|&nbsp; <b>推定赤字額:</b> <span style='color:#dc2626; font-weight:bold;'>¥{int(red_list['広告純利益'].sum()):+,}</span></div>", unsafe_allow_html=True)
            with r_c2:
                st.download_button("📥 停止候補Excel", data=generate_excel_bytes(red_out, "広告停止候補"), file_name=f"Amazon広告_停止候補_{sel_ad_ym}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_ad_red_xlsx")
            render_universal_table(red_out, max_h=340)
        else:
            st.success("✅ 現在配信中の赤字キャンペーンはありません。")

        st.markdown("---")
        st.markdown(f"##### 🌟 ② 日予算・検索上部入札を引き上げるべき主力キャンペーン（有効・ROAS {ad_star_roas}倍以上・検索上部露出5%未満）")
        star_list = eval_df[eval_df["判定"] == "🌟 増額チャンス"].sort_values("広告純利益", ascending=False).reset_index(drop=True)
        if not star_list.empty:
            star_cols = ["チャネル", "商品コード", "キャンペーン名", "日予算", "広告費用", "広告売上", "ROAS表示", "前回比ROAS", "損益分岐ROAS", "広告純利益", "購入数", "CPC", "CVR", "検索上部IS", "原価根拠"]
            star_out = star_list[star_cols].rename(columns={"ROAS表示": "ROAS"})
            star_out.insert(0, "順位", range(1, len(star_out) + 1))
            s_c1, s_c2 = st.columns([3.8, 1.2])
            with s_c1:
                st.markdown(f"<div class='total-card' style='border-left-color:#16a34a;'><b>増額チャンス:</b> {len(star_list)} 件 &nbsp;|&nbsp; <b>売上計:</b> ¥{int(star_list['広告売上'].sum()):,} &nbsp;|&nbsp; <b>平均ROAS:</b> <b>{(star_list['広告売上'].sum()/max(1, star_list['広告費用'].sum())):.2f}倍</b> &nbsp;|&nbsp; <b>推定純利益:</b> <span style='color:#16a34a; font-weight:bold;'>¥{int(star_list['広告純利益'].sum()):+,}</span></div>", unsafe_allow_html=True)
            with s_c2:
                st.download_button("📥 増額候補Excel", data=generate_excel_bytes(star_out, "広告増額チャンス"), file_name=f"Amazon広告_増額チャンス_{sel_ad_ym}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_ad_star_xlsx")
            render_universal_table(star_out, max_h=380)
        else:
            st.info("現在の基準に該当する増額チャンスはありません。パラメータのROAS下限を下げて確認してください。")

    elif ad_sub_view.startswith("📰"):
        st.markdown(f"##### 📰 ROAS変動NEWS 全件一覧（{compare_banner_label or '比較基準待ち'}）")
        if not selected_prev_snap or news_diff_df.empty:
            st.info("比較できる過去データとの差分がまだありません。同月のCSVを更新するか、前月ファイルを `広告済み` フォルダへ配置すると自動比較されます。")
        else:
            nd_f1, nd_f2, nd_f3 = st.columns([1.8, 1.2, 1.2])
            with nd_f1:
                nd_mode = st.radio("絞り込み", ["🔥 大きな変動NEWSのみ（悪化＋改善）", "🔻 悪化NEWSのみ", "🔺 改善NEWSのみ", "📋 変動あり全件"], horizontal=True, key="ad_nd_mode_radio")
            with nd_f2:
                nd_ch = st.selectbox("チャネル", ["（すべて）", "ベンダー", "セラー"], key="ad_nd_ch_sel")

            if nd_mode.startswith("🔥"):
                work_nd = pd.DataFrame(bad_news_list + good_news_list)
            elif nd_mode.startswith("🔻"):
                work_nd = pd.DataFrame(bad_news_list)
            elif nd_mode.startswith("🔺"):
                work_nd = pd.DataFrame(good_news_list)
            else:
                work_nd = news_diff_df.copy()

            if not work_nd.empty and nd_ch != "（すべて）":
                work_nd = work_nd[work_nd["チャネル"] == nd_ch]

            if not work_nd.empty:
                nd_cols = ["NEWS区分", "チャネル", "状態", "商品コード", "キャンペーン名", "前回ROAS", "今回ROAS", "ROAS変動", "変化率", "要因メモ", "今回費用", "費用増減", "今回売上", "売上増減", "今回純利益", "純利益増減"]
                nd_out = work_nd[[c for c in nd_cols if c in work_nd.columns]].reset_index(drop=True)
                nd_out.insert(0, "番号", range(1, len(nd_out) + 1))
                with nd_f3:
                    st.write("")
                    st.download_button(
                        "📥 変動NEWS一覧をExcel保存",
                        data=generate_excel_bytes(nd_out, "ROAS変動NEWS"),
                        file_name=f"Amazon広告_ROAS変動NEWS_{sel_ad_ym}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_ad_news_diff_xlsx"
                    )
                render_universal_table(nd_out, max_h=540)
            else:
                st.info("該当する変動NEWSはありません。")

            with st.expander(f"📚 {sel_ad_ym} の日々更新スナップショット履歴（1年自動ローテーション）", expanded=False):
                same_all = [h for h in ad_hist_list if str(h.get("ym", "") or "") == sel_ad_ym]
                if same_all:
                    hist_tbl = pd.DataFrame([
                        {
                            "履歴": "最新" if i == 0 else f"{i}回前",
                            "月度": h.get("ym", "-"),
                            "記録日時": h.get("saved_at", ""),
                            "広告費用計": int(h.get("summary", {}).get("total_spend", 0)),
                            "広告売上計": int(h.get("summary", {}).get("total_sales", 0)),
                            "ROAS": f"{float(h.get('summary', {}).get('total_roas', 0)):.2f}倍",
                            "平均CPC": f"{float(h.get('summary', {}).get('avg_cpc', 0)):.1f}円",
                            "平均CVR": f"{float(h.get('summary', {}).get('avg_cvr', 0)):.1f}%",
                        }
                        for i, h in enumerate(same_all)
                    ])
                    render_universal_table(hist_tbl, max_h=240)

    elif ad_sub_view.startswith("⚖️"):
        st.markdown("##### ⚖️ ベンダー広告 × セラー広告 重複出稿SKUチェック（自社競合の洗い出し）")
        sp_pos = eval_df[(eval_df["広告費用"] > 0) & (eval_df["商品コード"] != "")]
        v_g = sp_pos[sp_pos["チャネル"] == "ベンダー"].groupby("商品コード", as_index=False).agg(
            V費用=("広告費用", "sum"), V売上=("広告売上", "sum"), V純利益=("広告純利益", "sum"), V有効=("状態", lambda x: int((x == "有効").sum()))
        )
        s_g = sp_pos[sp_pos["チャネル"] == "セラー"].groupby("商品コード", as_index=False).agg(
            S費用=("広告費用", "sum"), S売上=("広告売上", "sum"), S純利益=("広告純利益", "sum"), S有効=("状態", lambda x: int((x == "有効").sum()))
        )
        ov_df = pd.merge(v_g, s_g, on="商品コード", how="inner")
        if not ov_df.empty:
            ov_df["商品名"] = ov_df["商品コード"].map(lambda c: jan_title_dict.get(c, ""))
            ov_df["V_ROAS"] = ov_df.apply(lambda r: f"{(r['V売上']/r['V費用']):.2f}倍" if r["V費用"] > 0 else "-", axis=1)
            ov_df["S_ROAS"] = ov_df.apply(lambda r: f"{(r['S売上']/r['S費用']):.2f}倍" if r["S費用"] > 0 else "-", axis=1)
            ov_df["合計費用"] = ov_df["V費用"] + ov_df["S費用"]
            def _ov_rec(r):
                if r["V売上"] == 0 and r["S売上"] == 0:
                    return "🚨 両方売上0（両方停止）"
                if r["V売上"] == 0 and r["S売上"] > 0:
                    return "🛒 セラーへ一本化"
                if r["S売上"] == 0 and r["V売上"] > 0:
                    return "🏢 ベンダーへ一本化"
                return "🏢 ベンダー優勢" if r["V純利益"] >= r["S純利益"] else "🛒 セラー優勢"
            ov_df["整理方針"] = ov_df.apply(_ov_rec, axis=1)
            ov_df = ov_df.sort_values("合計費用", ascending=False).reset_index(drop=True)
            ov_df.insert(0, "番号", range(1, len(ov_df) + 1))
            ov_show = ov_df[["番号", "整理方針", "商品コード", "商品名", "V有効", "V費用", "V売上", "V_ROAS", "V純利益", "S有効", "S費用", "S売上", "S_ROAS", "S純利益"]]
            st.markdown(f"<div class='total-card'><b>両チャネル重複出稿SKU:</b> <span style='color:#d93025; font-weight:bold;'>{len(ov_df)} 品番</span> &nbsp;|&nbsp; <b>重複合計広告費:</b> ¥{int(ov_df['合計費用'].sum()):,}</div>", unsafe_allow_html=True)
            render_universal_table(ov_show, max_h=480)
        else:
            st.success("✅ ベンダー・セラー間で費用が重複しているSKUはありません。")

    elif ad_sub_view.startswith("📊"):
        st.markdown("##### 📊 ROAS帯別 パフォーマンス集計（どこで稼いで・どこで損しているか）")
        band_ch_filter = st.radio("集計対象チャネル", ["合計（ベンダー＋セラー）", "ベンダーのみ", "セラーのみ"], horizontal=True, key="ad_band_ch_radio")
        b_src = eval_df if band_ch_filter.startswith("合計") else eval_df[eval_df["チャネル"] == ("ベンダー" if "ベンダー" in band_ch_filter else "セラー")]
        b_agg = b_src.groupby("ROAS帯", as_index=False).agg(
            件数=("キャンペーン名", "count"),
            有効件数=("状態", lambda x: int((x == "有効").sum())),
            広告費用=("広告費用", "sum"),
            広告売上=("広告売上", "sum"),
            推定粗利額=("推定粗利額", "sum"),
            広告純利益=("広告純利益", "sum"),
            購入数=("購入数", "sum"),
            クリック数=("クリック数", "sum"),
        ).sort_values("ROAS帯")
        tot_b_sp = max(1, b_agg["広告費用"].sum())
        tot_b_sl = max(1, b_agg["広告売上"].sum())
        b_agg["ROAS"] = b_agg.apply(lambda r: f"{(r['広告売上']/r['広告費用']):.2f}倍" if r["広告費用"] > 0 else "-", axis=1)
        b_agg["ACOS"] = b_agg.apply(lambda r: f"{(r['広告費用']/r['広告売上']*100):.1f}%" if r["広告売上"] > 0 else "-", axis=1)
        b_agg["費用構成比"] = b_agg["広告費用"].map(lambda x: f"{x/tot_b_sp*100:.1f}%")
        b_agg["売上構成比"] = b_agg["広告売上"].map(lambda x: f"{x/tot_b_sl*100:.1f}%")
        render_universal_table(b_agg[["ROAS帯", "件数", "有効件数", "広告費用", "費用構成比", "広告売上", "売上構成比", "ROAS", "ACOS", "推定粗利額", "広告純利益", "購入数", "クリック数"]], max_h=380)

    else:
        st.markdown("##### 📆 月別推移・前月比較サマリー（直近1年分を自動集計）")
        st.caption("※`アマゾン売上`（進行中）と `アマゾン売上\\広告済み`（完了分）に格納されている直近12ヶ月分の広告CSVを自動集計しています。")
        m_trend_rows = []
        # 古い月から順に計算して前月比を付与し、最後に新しい月を上へ並べる
        prev_m_roas = None
        for ym_k in sorted(avail_ad_yms):
            ev_m = _eval_month_bundle(monthly_ad_map[ym_k])
            if ev_m.empty:
                continue
            sp_m = int(ev_m["広告費用"].sum())
            sl_m = int(ev_m["広告売上"].sum())
            gp_m = int(ev_m["推定粗利額"].sum())
            np_m = int(ev_m["広告純利益"].sum())
            clk_m = int(ev_m["クリック数"].sum())
            ord_m = int(ev_m["購入数"].sum())
            roas_m = (sl_m / sp_m) if sp_m > 0 else 0.0
            acos_m = (sp_m / sl_m * 100.0) if sl_m > 0 else 0.0
            vm = ev_m[ev_m["チャネル"] == "ベンダー"]
            sm = ev_m[ev_m["チャネル"] == "セラー"]
            vr_m = (vm["広告売上"].sum() / vm["広告費用"].sum()) if vm["広告費用"].sum() > 0 else 0.0
            sr_m = (sm["広告売上"].sum() / sm["広告費用"].sum()) if sm["広告費用"].sum() > 0 else 0.0
            if prev_m_roas is None or prev_m_roas <= 0:
                mom_str = "-"
            else:
                dm = roas_m - prev_m_roas
                mom_str = f"🔺+{dm:.2f}倍" if dm > 0.05 else (f"🔻{dm:.2f}倍" if dm < -0.05 else "→±0.00")
            prev_m_roas = roas_m

            m_trend_rows.append({
                "月度": ym_k,
                "区分": "📦 広告済み" if monthly_ad_map[ym_k].get("archived") else "🔥 進行中",
                "広告費用": sp_m,
                "広告売上": sl_m,
                "ROAS": f"{roas_m:.2f}倍",
                "前回比ROAS": mom_str,
                "ACOS": f"{acos_m:.1f}%",
                "推定粗利額": gp_m,
                "広告純利益": np_m,
                "ベンダーROAS": f"{vr_m:.2f}倍" if vm["広告費用"].sum() > 0 else "-",
                "セラーROAS": f"{sr_m:.2f}倍" if sm["広告費用"].sum() > 0 else "-",
                "平均CPC": f"{(sp_m/clk_m):.1f}円" if clk_m > 0 else "-",
                "平均CVR": f"{(ord_m/clk_m*100):.1f}%" if clk_m > 0 else "-",
                "購入数": ord_m,
            })

        if m_trend_rows:
            mt_df = pd.DataFrame(m_trend_rows[::-1])
            mc1, mc2 = st.columns([3.8, 1.2])
            with mc1:
                st.markdown(
                    f"<div class='total-card'><b>集計対象:</b> 直近 {len(mt_df)} ヶ月 &nbsp;|&nbsp; "
                    f"<b>期間広告費計:</b> ¥{int(mt_df['広告費用'].sum()):,} &nbsp;|&nbsp; "
                    f"<b>期間広告売上計:</b> ¥{int(mt_df['広告売上'].sum()):,} &nbsp;|&nbsp; "
                    f"<b>期間推定純利益計:</b> <span style='color:#16a34a; font-weight:bold;'>¥{int(mt_df['広告純利益'].sum()):+,}</span></div>",
                    unsafe_allow_html=True
                )
            with mc2:
                st.download_button(
                    "📥 月別推移をExcel保存",
                    data=generate_excel_bytes(mt_df, "Amazon広告_月別推移"),
                    file_name=f"Amazon広告_月別推移_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_ad_monthly_trend_xlsx"
                )
            render_universal_table(mt_df, max_h=440)
        else:
            st.info("月別推移データがありません。")

    st.stop()


# ==============================================================================
# ★ 🚚 Amazon FBA出荷実績（SP-API：sync_amazon_sp_local.py 出力CSV自動連携）
# ==============================================================================
def _sync_fba_shipments_from_gdrive_light(force=False):
    """Amazon FBA出荷画面専用の軽量Googleドライブ自動同期（アマゾン出荷フォルダのCSVを同期）"""
    local_ship_dir = os.path.join(BASE_SHARE, "アマゾン出荷")
    if (not force) and os.path.exists(local_ship_dir):
        return False
    if IS_STAFF_ROLE and (not force) and glob.glob(os.path.join(AMZ_SHIP_CACHE_DIR, "*.csv")):
        return False

    now_ts = time.time()
    last_ts = st.session_state.get("_last_fba_ship_sync_ts", 0)
    if (not force) and (now_ts - last_ts < 300):
        return False

    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id:
        return False

    try:
        from googleapiclient.http import MediaIoBaseDownload
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        meta_path = os.path.join(AMZ_SHIP_CACHE_DIR, "_fba_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}

        q_sub = (
            f"'{folder_id}' in parents and name = 'アマゾン出荷' "
            f"and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        )
        sub_folders = service.files().list(
            q=q_sub,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])

        if not sub_folders:
            st.session_state["_last_fba_ship_sync_ts"] = now_ts
            return False

        downloaded = []
        current_names = set()
        for sf in sub_folders:
            sf_id = sf["id"]
            page_tok = None
            while True:
                res = service.files().list(
                    q=f"'{sf_id}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType, modifiedTime, shortcutDetails)",
                    pageSize=200,
                    pageToken=page_tok,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                ).execute()
                for it in res.get("files", []):
                    mtype = it.get("mimeType", "")
                    if mtype == "application/vnd.google-apps.folder":
                        continue
                    fname = it.get("name", "")
                    fid = it["id"]
                    mtime = it.get("modifiedTime", "")
                    if mtype == "application/vnd.google-apps.shortcut":
                        t_id = (it.get("shortcutDetails") or {}).get("targetId")
                        if t_id:
                            fid = t_id
                            try:
                                tm = service.files().get(
                                    fileId=fid,
                                    fields="name, modifiedTime",
                                    supportsAllDrives=True,
                                ).execute()
                                mtime = tm.get("modifiedTime", mtime)
                            except Exception:
                                pass
                    if not fname.lower().endswith(".csv"):
                        continue
                    _now_fj = _now_jst_safe()
                    _prev_fj = _now_fj.replace(day=1) - timedelta(days=1)
                    _rec_f_pref = (
                        f"{_now_fj.year:04d}年{_now_fj.month:02d}月",
                        f"{_prev_fj.year:04d}年{_prev_fj.month:02d}月",
                    )
                    if (not force) and (not any(fname.startswith(p) for p in _rec_f_pref)) and ("手数料見積" not in fname):
                        continue
                    current_names.add(fname)
                    dst_p = os.path.join(AMZ_SHIP_CACHE_DIR, fname)
                    if force or (not os.path.exists(dst_p)) or local_meta.get(fid) != mtime:
                        req = service.files().get_media(fileId=fid, supportsAllDrives=True)
                        buf = io.BytesIO()
                        dl = MediaIoBaseDownload(buf, req)
                        done = False
                        while not done:
                            _, done = dl.next_chunk()
                        tmp_p = f"{dst_p}.tmp"
                        with open(tmp_p, "wb") as f_out:
                            f_out.write(buf.getvalue())
                        os.replace(tmp_p, dst_p)
                        local_meta[fid] = mtime
                        downloaded.append(fname)
                page_tok = res.get("nextPageToken")
                if not page_tok:
                    break

        for old_f in glob.glob(os.path.join(AMZ_SHIP_CACHE_DIR, "*.csv")):
            if os.path.isfile(old_f) and os.path.basename(old_f) not in current_names:
                try:
                    os.remove(old_f)
                except Exception:
                    pass

        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump(local_meta, f, ensure_ascii=False, indent=2)
        st.session_state["_last_fba_ship_sync_ts"] = now_ts
        if downloaded:
            for _fn_fb in ("load_fba_detail_df", "load_fba_summary_df", "load_amz_order_detail_df", "load_amz_order_summary_df", "load_amz_fee_summary_map", "load_amz_fee_estimate_map"):
                _fo_fb = globals().get(_fn_fb)
                if _fo_fb is not None and hasattr(_fo_fb, "clear"):
                    try:
                        _fo_fb.clear()
                    except Exception:
                        pass
        return bool(downloaded)
    except Exception:
        st.session_state["_last_fba_ship_sync_ts"] = now_ts
        return False


def _parse_fba_ym_from_filename(fname):
    bn = os.path.basename(str(fname or ""))
    m = re.search(r"(20\d{2})[年\-_/](\d{1,2})月?", bn)
    if m:
        return f"{int(m.group(1)):04d}年{int(m.group(2)):02d}月"
    return None


def discover_fba_shipment_files():
    """
    ローカル共有フォルダ（G:\マイドライブ\売上ダッシュボード\アマゾン出荷）および
    Googleドライブ同期キャッシュ（AMZ_SHIP_CACHE_DIR）から月別のFBA出荷CSVを検出する。
    同一ファイル名がある場合は更新日時(mtime)が新しい方を優先する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_by_name = {}
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "FBA出荷" not in bn:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if bn not in best_by_name or mt > best_by_name[bn][1]:
                best_by_name[bn] = (fp, mt)

    monthly_map = {}
    for bn, (fp, mt) in best_by_name.items():
        ym = _parse_fba_ym_from_filename(bn) or "不明月"
        rec = monthly_map.setdefault(ym, {"detail": None, "summary": None, "mtime": 0.0})
        if "明細" in bn:
            rec["detail"] = fp
        elif "集計" in bn or "SKU" in bn.upper():
            rec["summary"] = fp
        else:
            if not rec["detail"]:
                rec["detail"] = fp
        if mt > rec["mtime"]:
            rec["mtime"] = mt
    return monthly_map


def discover_amz_order_files():
    """
    注文ベースCSV（YYYY年MM月_Amazon注文明細.csv / YYYY年MM月_Amazon注文集計_SKU別.csv）を検出し、
    まだ注文ベースCSVが未出力の月については月次セラー売上CSV（YYYY年MM月_アマゾンセラー売上.csv）を
    フォールバック集計ソースとして自動検出する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_by_name = {}
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "Amazon注文" not in bn and "アマゾン注文" not in bn:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if bn not in best_by_name or mt > best_by_name[bn][1]:
                best_by_name[bn] = (fp, mt)

    monthly_map = {}
    for bn, (fp, mt) in best_by_name.items():
        ym = _parse_fba_ym_from_filename(bn) or "不明月"
        rec = monthly_map.setdefault(ym, {"detail": None, "summary": None, "sales_fallback": None, "mtime": 0.0})
        if "明細" in bn:
            rec["detail"] = fp
        elif "集計" in bn or "SKU" in bn.upper():
            rec["summary"] = fp
        else:
            if not rec["detail"]:
                rec["detail"] = fp
        if mt > rec["mtime"]:
            rec["mtime"] = mt

    # フォールバック：アマゾン売上フォルダ／同期キャッシュにある月次セラー売上CSVも検出
    sales_scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン売上"),
        GDRIVE_SYNC_DIR,
        BASE_DIR,
    ]
    for sd in sales_scan_dirs:
        if not os.path.exists(sd):
            continue
        for fp in glob.glob(os.path.join(sd, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if _is_amazon_ad_csv_name(fp) or "FBA出荷" in bn or "Amazon注文" in bn:
                continue
            norm_bn = re.sub(r"^amz_", "", bn)
            if re.match(r"^\d{1,2}[-_]\d{1,2}\.csv$", norm_bn):
                continue
            if "アマゾンセラー売上" not in norm_bn:
                continue
            ym = _parse_fba_ym_from_filename(norm_bn)
            if not ym:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            rec = monthly_map.setdefault(ym, {"detail": None, "summary": None, "sales_fallback": None, "mtime": 0.0})
            prev_fb = rec.get("sales_fallback")
            if not prev_fb or mt > (os.path.getmtime(prev_fb) if os.path.exists(prev_fb) else 0.0):
                rec["sales_fallback"] = fp
            if (not rec["detail"]) and (not rec["summary"]) and mt > rec["mtime"]:
                rec["mtime"] = mt

    return monthly_map


def _read_csv_flexible_fba(path):
    if not path or not os.path.exists(path):
        return pd.DataFrame()
    for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            df_r = pd.read_csv(path, encoding=enc, dtype=str, keep_default_na=False)
            if not df_r.empty or len(df_r.columns) > 0:
                df_r.columns = [str(c).strip() for c in df_r.columns]
                return df_r
        except Exception:
            continue
    return pd.DataFrame()


@st.cache_data(show_spinner=False, max_entries=16)
def load_fba_detail_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    for col in ("出荷数量", "商品金額", "商品税額", "配送料"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    for col in (
        "出荷日時(JST)", "出荷日", "Amazon注文番号", "出荷ID", "出荷明細ID",
        "SKU", "商品名", "通貨", "フルフィルメントセンター", "配送業者",
        "追跡番号", "配送チャネル", "お届け予定日"
    ):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


@st.cache_data(show_spinner=False, max_entries=16)
def load_fba_summary_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    for col in ("出荷件数", "出荷数量合計", "商品金額合計", "商品税額合計", "配送料合計"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    for col in ("SKU", "商品名"):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


@st.cache_data(show_spinner=False, max_entries=16)
def load_amz_order_detail_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    for col in ("注文数量", "商品金額(税込)", "商品金額(税抜)", "商品税額", "配送料"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    if "商品金額(税抜)" not in d.columns or (d["商品金額(税抜)"].sum() == 0 and d["商品金額(税込)"].sum() > 0):
        d["商品金額(税抜)"] = (d["商品金額(税込)"] / 1.10).round().astype(int)
    for col in (
        "注文日時(JST)", "注文日", "Amazon注文番号", "注文ステータス", "明細ステータス",
        "SKU", "ASIN", "商品名", "通貨", "金額種別", "B2B注文", "配送経路",
        "配送レベル", "都道府県", "販売チャネル"
    ):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


@st.cache_data(show_spinner=False, max_entries=16)
def load_amz_order_summary_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    # 月次セラー売上CSV（フォールバック）形式の自動変換にも対応
    if "注文数量合計" not in d.columns and "注文された商品点数" in d.columns:
        out = pd.DataFrame()
        out["SKU"] = d["SKU"].astype(str).str.strip() if "SKU" in d.columns else d.iloc[:, 0].astype(str).str.strip()
        out["ASIN"] = d["（子）ASIN"].astype(str).str.strip() if "（子）ASIN" in d.columns else ""
        out["商品名"] = d["タイトル"].astype(str).str.strip() if "タイトル" in d.columns else out["SKU"]
        out["注文明細件数"] = d["注文品目総数"].apply(lambda x: int(round(clean_num(x)))) if "注文品目総数" in d.columns else 0
        out["注文数量合計"] = d["注文された商品点数"].apply(lambda x: int(round(clean_num(x))))
        out["商品金額合計(税込)"] = d["注文商品の売上額"].apply(lambda x: int(round(clean_num(x)))) if "注文商品の売上額" in d.columns else 0
        out["商品金額合計(税抜)"] = (out["商品金額合計(税込)"] / 1.10).round().astype(int)
        out["商品税額合計"] = (out["商品金額合計(税込)"] - out["商品金額合計(税抜)"]).clip(lower=0)
        out["配送料合計"] = 0
        out["B2B数量合計"] = d["注文された商品点数 - B2B"].apply(lambda x: int(round(clean_num(x)))) if "注文された商品点数 - B2B" in d.columns else 0
        return out[out["SKU"].ne("") & ~out["SKU"].isin(["nan", "None"])].reset_index(drop=True)

    for col in ("注文明細件数", "注文数量合計", "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    if d["商品金額合計(税抜)"].sum() == 0 and d["商品金額合計(税込)"].sum() > 0:
        d["商品金額合計(税抜)"] = (d["商品金額合計(税込)"] / 1.10).round().astype(int)
    for col in ("SKU", "ASIN", "商品名"):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


def build_fba_sku_summary_from_detail(detail_df):
    if detail_df is None or detail_df.empty:
        return pd.DataFrame(columns=["SKU", "商品名", "出荷件数", "出荷数量合計", "商品金額合計", "商品税額合計", "配送料合計"])
    g = (
        detail_df.groupby("SKU", as_index=False)
        .agg(
            商品名=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            出荷件数=("Amazon注文番号", "count"),
            出荷数量合計=("出荷数量", "sum"),
            商品金額合計=("商品金額", "sum"),
            商品税額合計=("商品税額", "sum"),
            配送料合計=("配送料", "sum"),
        )
        .sort_values(["出荷数量合計", "商品金額合計"], ascending=[False, False])
        .reset_index(drop=True)
    )
    return g


def build_amz_order_summary_from_detail(detail_df):
    if detail_df is None or detail_df.empty:
        return pd.DataFrame(
            columns=["SKU", "ASIN", "商品名", "注文明細件数", "注文数量合計", "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"]
        )
    w = detail_df.copy()
    w["_b2b_qty"] = w.apply(lambda r: int(r["注文数量"]) if str(r.get("B2B注文", "")).upper() == "B2B" else 0, axis=1)
    g = (
        w.groupby("SKU", as_index=False)
        .agg(
            ASIN=("ASIN", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            商品名=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            注文明細件数=("Amazon注文番号", "count"),
            注文数量合計=("注文数量", "sum"),
            **{
                "商品金額合計(税込)": ("商品金額(税込)", "sum"),
                "商品税額合計": ("商品税額", "sum"),
                "配送料合計": ("配送料", "sum"),
                "B2B数量合計": ("_b2b_qty", "sum"),
            }
        )
        .sort_values(["注文数量合計", "商品金額合計(税込)"], ascending=[False, False])
        .reset_index(drop=True)
    )
    g["商品金額合計(税抜)"] = (g["商品金額合計(税込)"] / 1.10).round().astype(int)
    return g[["SKU", "ASIN", "商品名", "注文明細件数", "注文数量合計", "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"]]


@st.cache_data(show_spinner=False, max_entries=2)
def load_amazon_fee_master_from_excel(prof_path, prof_mtime):
    """
    アマゾン利益計算.xlsx（アマゾン出荷商品シート）からSKUごとの
    販売手数料・出荷手数料・ポイント・倉庫手数料・商品原価を読み込む。
    金額（円）と率（%・小数）の両形式を自動判別して保持する。
    """
    fee_map = {}
    detected_cols = {}
    if not prof_path or not os.path.exists(prof_path):
        return fee_map, detected_cols
    try:
        xls = pd.ExcelFile(prof_path)
        target_sheet = None
        for sn in xls.sheet_names:
            if "アマゾン出荷" in sn or "セラー" in sn:
                target_sheet = sn
                break
        if not target_sheet:
            return fee_map, detected_cols

        adf = pd.read_excel(xls, sheet_name=target_sheet)
        if adf.empty:
            return fee_map, detected_cols
        cols = [str(c).strip() for c in adf.columns]
        adf.columns = cols

        def _find_col(keywords, exclude=None):
            ex = exclude or ()
            for kw in keywords:
                for c in cols:
                    if kw in c and not any(e in c for e in ex):
                        return c
            return None

        c_sku = _find_col(["SKU", "商品コード", "品番", "商品"], exclude=("商品名", "商品金額", "商品原価"))
        c_sell = _find_col(["アマゾン売値", "Amazon売値", "販売価格", "売値", "価格"], exclude=("旭電機", "税抜"))
        c_ref = _find_col(["販売手数料", "紹介料", "成約料"], exclude=("率",))
        c_ref_rate = _find_col(["販売手数料率", "手数料率", "紹介料率"])
        c_ful = _find_col(["出荷手数料", "配送代行", "FBA手数料", "発送手数料", "出荷代行", "出荷料"])
        c_pts = _find_col(["ポイント", "Amazonポイント", "付与ポイント"], exclude=("率",))
        c_pts_rate = _find_col(["ポイント率", "ポイント％", "ポイント%"])
        c_sto = _find_col(["倉庫手数料", "保管手数料", "在庫保管", "保管料", "倉庫料", "倉庫"])
        c_cost = _find_col(["商品原価", "仕入原価", "原価", "下代"])
        c_prof = _find_col(["粗利", "利益額"], exclude=("率", "合計"))

        detected_cols = {
            "sheet": target_sheet,
            "sku": c_sku, "sell": c_sell, "ref": c_ref, "ref_rate": c_ref_rate,
            "ful": c_ful, "pts": c_pts, "pts_rate": c_pts_rate, "sto": c_sto, "cost": c_cost,
        }
        if not c_sku:
            return fee_map, detected_cols

        def _parse_fee_or_rate(raw_v, is_rate_col=False):
            if pd.isna(raw_v):
                return None, None
            s = str(raw_v).strip()
            if not s or s.lower() in ("nan", "none", "-"):
                return None, None
            has_pct = ("%" in s) or ("％" in s)
            num = clean_num(s)
            if has_pct:
                return None, (num / 100.0)
            if is_rate_col:
                return None, (num / 100.0 if num > 1.0 else num)
            if 0 < num < 0.6:
                return None, num
            return num, None

        for _, r in adf.iterrows():
            sk = clean_code_str(r.get(c_sku, ""))
            if not sk:
                continue
            ref_yen, ref_rate = _parse_fee_or_rate(r.get(c_ref) if c_ref else None, is_rate_col=False)
            if c_ref_rate:
                _, rr2 = _parse_fee_or_rate(r.get(c_ref_rate), is_rate_col=True)
                if rr2 is not None:
                    ref_rate = rr2
            ful_yen = clean_num(r.get(c_ful)) if (c_ful and pd.notna(r.get(c_ful))) else None
            pts_yen, pts_rate = _parse_fee_or_rate(r.get(c_pts) if c_pts else None, is_rate_col=False)
            if c_pts_rate:
                _, pr2 = _parse_fee_or_rate(r.get(c_pts_rate), is_rate_col=True)
                if pr2 is not None:
                    pts_rate = pr2
            sto_yen = clean_num(r.get(c_sto)) if (c_sto and pd.notna(r.get(c_sto))) else None
            cost_yen = clean_num(r.get(c_cost)) if (c_cost and pd.notna(r.get(c_cost))) else None
            sell_yen = clean_num(r.get(c_sell)) if (c_sell and pd.notna(r.get(c_sell))) else None
            prof_yen = clean_num(r.get(c_prof)) if (c_prof and pd.notna(r.get(c_prof))) else None

            fee_map[sk] = {
                "sell_price": sell_yen,
                "ref_yen": ref_yen,
                "ref_rate": ref_rate,
                "ful_yen": ful_yen,
                "pts_yen": pts_yen,
                "pts_rate": pts_rate,
                "sto_yen": sto_yen,
                "cost_yen": cost_yen,
                "unit_profit_excel": prof_yen,
            }
    except Exception:
        pass
    return fee_map, detected_cols


def discover_amz_fee_files():
    """
    SP-API Finances API が出力する月別手数料実績CSV
    （YYYY年MM月_Amazon手数料集計_SKU別.csv）を検出する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_by_ym = {}
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "Amazon手数料集計" not in bn and "アマゾン手数料集計" not in bn:
                continue
            ym = _parse_fba_ym_from_filename(bn)
            if not ym:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if ym not in best_by_ym or mt > best_by_ym[ym][1]:
                best_by_ym[ym] = (fp, mt)
    return {ym: fp for ym, (fp, _) in best_by_ym.items()}


def discover_amz_fee_estimate_file():
    """
    SP-API Product Fees API + FBA月次保管料レポートが出力する
    Amazon手数料見積_SKU別.csv を検出する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_fp, best_mt = None, 0.0
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "Amazon手数料見積" not in bn and "アマゾン手数料見積" not in bn:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if mt > best_mt:
                best_fp, best_mt = fp, mt
    return best_fp, best_mt


@st.cache_data(show_spinner=False, max_entries=16)
def load_amz_fee_summary_map(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    out = {}
    if d.empty or "SKU" not in d.columns:
        return out
    for _, r in d.iterrows():
        sk = str(r.get("SKU", "")).strip()
        if not sk:
            continue
        out[sk] = {
            "qty": int(round(clean_num(r.get("計上数量", 0)))),
            "ref": int(round(clean_num(r.get("販売手数料_実績", 0)))),
            "ful": int(round(clean_num(r.get("出荷手数料_実績", 0)))),
            "pts": int(round(clean_num(r.get("ポイント_実績", 0)))),
            "sto": int(round(clean_num(r.get("倉庫手数料_実績", 0)))),
            "other": int(round(clean_num(r.get("その他手数料_実績", 0)))),
        }
    return out


@st.cache_data(show_spinner=False, max_entries=8)
def load_amz_fee_estimate_map(path, mtime_key=0.0):
    if not path or not os.path.exists(path):
        return {}
    d = _read_csv_flexible_fba(path)
    out = {}
    if d.empty or "SKU" not in d.columns:
        return out
    for _, r in d.iterrows():
        sk = str(r.get("SKU", "")).strip()
        if not sk:
            continue
        out[sk] = {
            "asin": str(r.get("ASIN", "") or "").strip(),
            "est_price": int(round(clean_num(r.get("見積売価_税込", 0)))),
            "ref_est": int(round(clean_num(r.get("販売手数料_見積", 0)))),
            "ful_est": int(round(clean_num(r.get("出荷手数料_見積", 0)))),
            "other_est": int(round(clean_num(r.get("その他手数料_見積", 0)))),
            "sto_est": int(round(clean_num(r.get("倉庫手数料_1個目安", 0)))),
            "sto_month": str(r.get("保管料対象月", "") or "").strip(),
            "fetched_at": str(r.get("取得日時", "") or "").strip(),
        }
    return out


def compute_sku_fee_and_profit(
    sku, qty, sales_inc, sales_basis,
    excel_fee_map, cost_master_map, sp_fee_map,
    fee_source_mode, default_cfg, sp_est_map=None
):
    """
    1SKU分の 販売手数料・出荷手数料・ポイント・倉庫手数料・商品原価・粗利・両利益率・根拠 を算出する。
    """
    qty_i = max(0, int(qty))
    sales_inc_f = float(sales_inc)
    sales_basis_f = float(sales_basis)

    def_ref_rate = float(default_cfg.get("ref_rate", 0.10))
    def_ful_unit = float(default_cfg.get("ful_unit", 434.0))
    def_pts_rate = float(default_cfg.get("pts_rate", 0.01))
    def_sto_unit = float(default_cfg.get("sto_unit", 15.0))

    ex_rec = (excel_fee_map or {}).get(sku, {})
    sp_rec = (sp_fee_map or {}).get(sku, {})
    est_rec = (sp_est_map or {}).get(sku, {})

    # 1) 商品原価（order_r 原価マスタ優先 → アマゾン利益計算.xlsx）
    unit_cost = float((cost_master_map or {}).get(sku, 0.0) or 0.0)
    if unit_cost <= 0 and ex_rec.get("cost_yen"):
        unit_cost = float(ex_rec["cost_yen"])
    prod_cost = int(round(unit_cost * qty_i))

    def _fallback_pts():
        if ex_rec.get("pts_yen") is not None:
            return int(round(float(ex_rec["pts_yen"]) * qty_i))
        if ex_rec.get("pts_rate") is not None:
            return int(round(sales_inc_f * float(ex_rec["pts_rate"])))
        return int(round(sales_inc_f * def_pts_rate))

    def _fallback_sto():
        if est_rec.get("sto_est") is not None and int(est_rec.get("sto_est", 0)) > 0:
            return int(round(float(est_rec["sto_est"]) * qty_i))
        if ex_rec.get("sto_yen") is not None and float(ex_rec.get("sto_yen", 0)) > 0:
            return int(round(float(ex_rec["sto_yen"]) * qty_i))
        return int(round(def_sto_unit * qty_i))

    # 2) 各手数料の算出（SP-API実績 / SP-API見積 / アマゾン利益計算.xlsx / 既定値）
    use_sp_fin = (fee_source_mode == "auto") and bool(sp_rec) and (int(sp_rec.get("qty", 0)) > 0)
    use_sp_est = (fee_source_mode in ("auto", "sp_est")) and bool(est_rec) and (
        int(est_rec.get("ref_est", 0)) > 0 or int(est_rec.get("ful_est", 0)) > 0
    )
    use_excel = (fee_source_mode in ("auto", "sp_est", "excel")) and bool(ex_rec)

    if use_sp_fin:
        sp_qty = max(1, int(sp_rec.get("qty", 1)))
        scale = (qty_i / sp_qty) if (qty_i > 0 and sp_qty != qty_i) else 1.0
        ref_fee = int(round(float(sp_rec.get("ref", 0)) * scale))
        ful_fee = int(round(float(sp_rec.get("ful", 0)) * scale))
        pts_fee = int(round(float(sp_rec.get("pts", 0)) * scale))
        sto_fee = int(round(float(sp_rec.get("sto", 0)) * scale))
        if sto_fee == 0:
            sto_fee = _fallback_sto()
        src_lbl = "SP-API実績(Finances)"
    elif use_sp_est:
        est_p = float(est_rec.get("est_price", 0) or 0)
        # 売価が取得時と大きく変わった場合は販売手数料のみ売価比で補正
        if est_p > 0 and sales_inc_f > 0 and qty_i > 0:
            unit_now = sales_inc_f / qty_i
            ref_unit = float(est_rec.get("ref_est", 0)) * (unit_now / est_p)
        else:
            ref_unit = float(est_rec.get("ref_est", 0))
        ref_fee = int(round(ref_unit * qty_i))
        ful_fee = int(round(float(est_rec.get("ful_est", 0)) * qty_i))
        pts_fee = _fallback_pts()
        sto_fee = _fallback_sto()
        src_lbl = "SP-API見積(Fees API)"
    elif use_excel:
        if ex_rec.get("ref_yen") is not None:
            ref_fee = int(round(float(ex_rec["ref_yen"]) * qty_i))
        elif ex_rec.get("ref_rate") is not None:
            ref_fee = int(round(sales_inc_f * float(ex_rec["ref_rate"])))
        else:
            ref_fee = int(round(sales_inc_f * def_ref_rate))

        if ex_rec.get("ful_yen") is not None:
            ful_fee = int(round(float(ex_rec["ful_yen"]) * qty_i))
        else:
            ful_fee = int(round(def_ful_unit * qty_i))

        pts_fee = _fallback_pts()

        if ex_rec.get("sto_yen") is not None:
            sto_fee = int(round(float(ex_rec["sto_yen"]) * qty_i))
        else:
            sto_fee = int(round(def_sto_unit * qty_i))

        has_any_ex_fee = any(
            ex_rec.get(k) is not None for k in ("ref_yen", "ref_rate", "ful_yen", "pts_yen", "pts_rate", "sto_yen")
        )
        src_lbl = "利益計算Excel" if has_any_ex_fee else "既定値試算"
    else:
        ref_fee = int(round(sales_inc_f * def_ref_rate))
        ful_fee = int(round(def_ful_unit * qty_i))
        pts_fee = int(round(sales_inc_f * def_pts_rate))
        sto_fee = int(round(def_sto_unit * qty_i))
        src_lbl = "既定値試算"

    gross_profit = int(round(sales_basis_f)) - ref_fee - ful_fee - pts_fee - sto_fee - prod_cost
    margin_sales_val = (gross_profit / sales_basis_f * 100.0) if sales_basis_f > 0 else None
    margin_cost_val = (gross_profit / prod_cost * 100.0) if prod_cost > 0 else None
    return {
        "販売手数料": ref_fee,
        "出荷手数料": ful_fee,
        "ポイント": pts_fee,
        "倉庫手数料": sto_fee,
        "商品原価": prod_cost,
        "粗利": gross_profit,
        "粗利率": f"{margin_sales_val:.1f}%" if margin_sales_val is not None else "-",
        "粗利率_num": margin_sales_val,
        "原価利益率": f"{margin_cost_val:.1f}%" if margin_cost_val is not None else "-",
        "原価利益率_num": margin_cost_val,
        "手数料根拠": src_lbl,
    }


def compute_sku_unit_comparison(
    sku, unit_price_inc,
    excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
    fee_source_mode, default_cfg,
    diff_thresh_yen=50, diff_thresh_pct=3.0
):
    """
    1個売れたときの「今回採用（SP-API等）」と「Excel基準（アマゾン利益計算.xlsx）」を
    項目別に比較し、差額・ズレ判定・両利益率（販売ベース／原価ベース）を返す。
    """
    unit_p = int(round(float(unit_price_inc or 0)))
    adopted = compute_sku_fee_and_profit(
        sku, 1, unit_p, unit_p,
        excel_fee_map, cost_master_map, sp_fee_map,
        fee_source_mode, default_cfg, sp_est_map=sp_est_map,
    )

    ex_rec = (excel_fee_map or {}).get(sku)
    has_excel = bool(ex_rec)

    ex_vals = None
    diffs = {}
    alert_items = []

    if has_excel:
        # Excelに記載されている各項目を1個あたり金額に換算（未記載項目はNone）
        if ex_rec.get("ref_yen") is not None:
            ex_ref = int(round(float(ex_rec["ref_yen"])))
        elif ex_rec.get("ref_rate") is not None:
            ex_ref = int(round(unit_p * float(ex_rec["ref_rate"])))
        else:
            ex_ref = None

        ex_ful = int(round(float(ex_rec["ful_yen"]))) if ex_rec.get("ful_yen") is not None else None

        if ex_rec.get("pts_yen") is not None:
            ex_pts = int(round(float(ex_rec["pts_yen"])))
        elif ex_rec.get("pts_rate") is not None:
            ex_pts = int(round(unit_p * float(ex_rec["pts_rate"])))
        else:
            ex_pts = None

        ex_sto = int(round(float(ex_rec["sto_yen"]))) if ex_rec.get("sto_yen") is not None else None
        ex_cost = int(round(float(ex_rec["cost_yen"]))) if (ex_rec.get("cost_yen") is not None and float(ex_rec["cost_yen"]) > 0) else None

        # Excel上の控除・粗利（未記載項目は今回採用値で補完して公平比較）
        eff_ref = ex_ref if ex_ref is not None else adopted["販売手数料"]
        eff_ful = ex_ful if ex_ful is not None else adopted["出荷手数料"]
        eff_pts = ex_pts if ex_pts is not None else adopted["ポイント"]
        eff_sto = ex_sto if ex_sto is not None else adopted["倉庫手数料"]
        eff_cost = ex_cost if ex_cost is not None else adopted["商品原価"]
        ex_deduct = eff_ref + eff_ful + eff_pts + eff_sto + eff_cost
        ex_prof = unit_p - ex_deduct
        ex_ms = (ex_prof / unit_p * 100.0) if unit_p > 0 else None
        ex_mc = (ex_prof / eff_cost * 100.0) if eff_cost > 0 else None

        ex_vals = {
            "販売手数料": ex_ref,
            "出荷手数料": ex_ful,
            "ポイント": ex_pts,
            "倉庫手数料": ex_sto,
            "商品原価": ex_cost,
            "控除合計": ex_deduct,
            "粗利": ex_prof,
            "粗利率": f"{ex_ms:.1f}%" if ex_ms is not None else "-",
            "粗利率_num": ex_ms,
            "原価利益率": f"{ex_mc:.1f}%" if ex_mc is not None else "-",
            "原価利益率_num": ex_mc,
            "sell_price_excel": int(round(float(ex_rec["sell_price"]))) if ex_rec.get("sell_price") else None,
        }

        for k in ("販売手数料", "出荷手数料", "ポイント", "倉庫手数料", "商品原価"):
            if ex_vals[k] is not None:
                d_v = int(adopted[k]) - int(ex_vals[k])
                diffs[k] = d_v
                if abs(d_v) >= int(diff_thresh_yen):
                    alert_items.append(f"{k} {d_v:+,}円")
            else:
                diffs[k] = None

        adopted_deduct = (
            adopted["販売手数料"] + adopted["出荷手数料"] + adopted["ポイント"]
            + adopted["倉庫手数料"] + adopted["商品原価"]
        )
        diffs["控除合計"] = adopted_deduct - ex_deduct
        diffs["粗利"] = int(adopted["粗利"]) - int(ex_prof)
        if adopted["粗利率_num"] is not None and ex_ms is not None:
            diffs["粗利率_pt"] = round(adopted["粗利率_num"] - ex_ms, 1)
        else:
            diffs["粗利率_pt"] = None
        if adopted["原価利益率_num"] is not None and ex_mc is not None:
            diffs["原価利益率_pt"] = round(adopted["原価利益率_num"] - ex_mc, 1)
        else:
            diffs["原価利益率_pt"] = None

        if abs(diffs["粗利"]) >= max(int(diff_thresh_yen), 100) and not any("粗利" in a for a in alert_items):
            alert_items.append(f"1個粗利 {diffs['粗利']:+,}円")
        if diffs["粗利率_pt"] is not None and abs(diffs["粗利率_pt"]) >= float(diff_thresh_pct):
            alert_items.append(f"販売粗利率 {diffs['粗利率_pt']:+.1f}pt")

    cost_missing = (int(adopted["商品原価"]) <= 0)
    if cost_missing:
        status = "🚨 原価未登録"
    elif not has_excel:
        status = "📝 Excel未登録"
    elif alert_items:
        status = "⚠️ Excelとズレあり"
    else:
        status = "✅ Excelと一致"

    return {
        "unit_price": unit_p,
        "adopted": adopted,
        "excel": ex_vals,
        "diffs": diffs,
        "has_excel": has_excel,
        "cost_missing": cost_missing,
        "alert_items": alert_items,
        "status": status,
    }


def enrich_fba_summary_table(sum_df, sku_name_map=None, code_to_name=None):
    if sum_df is None or sum_df.empty:
        return pd.DataFrame()
    out = sum_df.copy()
    sku_map = sku_name_map or {}
    c_map = code_to_name or {}

    def _resolve_internal_name(row):
        sk = str(row.get("SKU", "")).strip()
        if sk in sku_map and str(sku_map[sk]).strip():
            return str(sku_map[sk]).strip()
        if sk in c_map and str(c_map[sk]).strip():
            return str(c_map[sk]).strip()
        return str(row.get("商品名", "")).strip()

    out["社内商品名"] = out.apply(_resolve_internal_name, axis=1)
    tot_qty = int(out["出荷数量合計"].sum())
    out["構成比"] = out["出荷数量合計"].apply(
        lambda q: f"{(q / tot_qty * 100.0):.1f}%" if tot_qty > 0 else "0.0%"
    )
    out["商品金額合計(税込)"] = out["商品金額合計"].astype(int)
    out["平均単価(税込)"] = out.apply(
        lambda r: int(round(r["商品金額合計(税込)"] / r["出荷数量合計"])) if int(r["出荷数量合計"]) > 0 else 0,
        axis=1,
    )
    out.insert(0, "順位", range(1, len(out) + 1))
    cols = [
        "順位", "SKU", "社内商品名", "出荷件数", "出荷数量合計", "構成比",
        "商品金額合計(税込)", "平均単価(税込)", "配送料合計",
    ]
    return out[[c for c in cols if c in out.columns]]


def enrich_amz_order_summary_table(sum_df, sku_name_map=None, code_to_name=None):
    if sum_df is None or sum_df.empty:
        return pd.DataFrame()
    out = sum_df.copy()
    sku_map = sku_name_map or {}
    c_map = code_to_name or {}

    def _resolve_internal_name(row):
        sk = str(row.get("SKU", "")).strip()
        if sk in sku_map and str(sku_map[sk]).strip():
            return str(sku_map[sk]).strip()
        if sk in c_map and str(c_map[sk]).strip():
            return str(c_map[sk]).strip()
        return str(row.get("商品名", "")).strip()

    out["社内商品名"] = out.apply(_resolve_internal_name, axis=1)
    tot_qty = int(out["注文数量合計"].sum())
    out["構成比"] = out["注文数量合計"].apply(
        lambda q: f"{(q / tot_qty * 100.0):.1f}%" if tot_qty > 0 else "0.0%"
    )
    out["売上合計(税込)"] = out["商品金額合計(税込)"].astype(int)
    out["平均単価(税込)"] = out.apply(
        lambda r: int(round(r["売上合計(税込)"] / r["注文数量合計"])) if int(r["注文数量合計"]) > 0 else 0,
        axis=1,
    )
    out.insert(0, "順位", range(1, len(out) + 1))
    cols = [
        "順位", "SKU", "社内商品名", "注文明細件数", "注文数量合計", "構成比",
        "売上合計(税込)", "平均単価(税込)", "B2B数量合計",
    ]
    return out[[c for c in cols if c in out.columns]]


def _render_sku_unit_profit_panel(
    sku, internal_name, unit_price_inc,
    excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
    fee_source_mode, default_cfg,
    diff_thresh_yen=50, diff_thresh_pct=3.0, freshness_caption=""
):
    """右側の空きスペースに、選択SKUが1個売れたときの手数料内訳・両利益率・Excelとの差額比較を表示する"""
    if not sku:
        st.info("左の表で **「🔍 SKU」** をクリックすると、1個売れたときの手数料内訳・両利益率・Excelとの差額を表示します。")
        return

    cmp = compute_sku_unit_comparison(
        sku, unit_price_inc,
        excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
        fee_source_mode, default_cfg,
        diff_thresh_yen=diff_thresh_yen, diff_thresh_pct=diff_thresh_pct,
    )
    ad = cmp["adopted"]
    ex = cmp["excel"]
    diffs = cmp["diffs"]
    unit_p = cmp["unit_price"]

    ref_f = int(ad["販売手数料"])
    ful_f = int(ad["出荷手数料"])
    pts_f = int(ad["ポイント"])
    sto_f = int(ad["倉庫手数料"])
    cost_f = int(ad["商品原価"])
    tot_deduct = ref_f + ful_f + pts_f + sto_f + cost_f
    unit_prof = int(ad["粗利"])
    margin_sales = ad["粗利率"]
    margin_cost = ad["原価利益率"]

    p_col = "#15803d" if unit_prof >= 0 else "#dc2626"
    p_bg = "#f0fdf4" if unit_prof >= 0 else "#fef2f2"
    p_bd = "#86efac" if unit_prof >= 0 else "#fca5a5"

    st_lbl = cmp["status"]
    if "🚨" in st_lbl:
        st_bg, st_fg = "#fee2e2", "#991b1b"
    elif "⚠️" in st_lbl:
        st_bg, st_fg = "#fef3c7", "#92400e"
    elif "📝" in st_lbl:
        st_bg, st_fg = "#e0f2fe", "#075985"
    else:
        st_bg, st_fg = "#dcfce7", "#166534"

    st.markdown(
        "<div class='side-panel-header'>💰 1個あたりの粗利＆Excelズレ比較</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div style='border:1px solid #cbd5e1; border-radius:6px; padding:9px 12px; background:#ffffff; margin-bottom:8px;'>"
        f"<div style='display:flex; justify-content:space-between; align-items:center; gap:6px;'>"
        f"<span style='font-size:15px; font-weight:800; color:#1e3a8a;'>{sku}</span>"
        f"<span style='background:{st_bg}; color:{st_fg}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;'>{st_lbl}</span>"
        f"</div>"
        f"<div style='font-size:12.5px; color:#0f172a; margin-top:3px;'>{internal_name}</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    ex_sub_html = ""
    if ex is not None:
        d_prof = diffs.get("粗利")
        d_prof_s = f"{d_prof:+,}円" if d_prof is not None else "-"
        ex_sub_html = (
            f"<div style='font-size:11.5px; color:#475569; margin-top:6px; padding-top:5px; border-top:1px dashed {p_bd};'>"
            f"Excel基準：粗利 <b>¥{int(ex['粗利']):,}</b>（販売 <b>{ex['粗利率']}</b> ／ 商品 <b>{ex['原価利益率']}</b>）｜差額 <b>{d_prof_s}</b>"
            f"</div>"
        )

    st.markdown(
        f"<div style='border:1px solid {p_bd}; border-left:5px solid {p_col}; border-radius:6px; padding:10px 13px; background:{p_bg}; margin-bottom:8px;'>"
        f"<div style='font-size:11.5px; color:#475569; font-weight:700;'>1個売れたときの粗利 ＆ 2種類の利益率（税込売価ベース）</div>"
        f"<div style='display:flex; justify-content:space-between; align-items:baseline; margin-top:4px; flex-wrap:wrap; gap:6px;'>"
        f"<span style='font-size:23px; font-weight:800; color:{p_col};'>¥{unit_prof:,}</span>"
        f"<span style='font-size:13px; font-weight:700; color:#0f172a;'>"
        f"販売ベース <b style='color:{p_col}; font-size:15px;'>{margin_sales}</b> &nbsp;/&nbsp; "
        f"商品ベース(原価) <b style='color:#1d4ed8; font-size:15px;'>{margin_cost}</b>"
        f"</span>"
        f"</div>"
        f"{ex_sub_html}"
        f"</div>",
        unsafe_allow_html=True,
    )

    # ズレ・未登録アラート表示
    if cmp["cost_missing"]:
        st.error("🚨 **商品原価が未登録（0円）** です。`order_r（マスター）.xlsx` または `アマゾン利益計算.xlsx` に原価を登録してください。")
    if not cmp["has_excel"]:
        st.info("📝 `アマゾン利益計算.xlsx` に未登録のSKUです（SP-API / 既定値で計算中）。")
    elif cmp["alert_items"]:
        st.warning("⚠️ **Excel（アマゾン利益計算.xlsx）とのズレを検知：** " + " ／ ".join(cmp["alert_items"]))

    def _fmt_neg_yen(v):
        return f"-¥{int(v):,}" if v is not None else "未登録"

    def _fmt_diff_yen(d):
        if d is None:
            return "-"
        if d == 0:
            return "±¥0"
        return f"{d:+,}円"

    def _fmt_diff_pt(d):
        if d is None:
            return "-"
        if abs(d) < 0.05:
            return "±0.0pt"
        return f"{d:+.1f}pt"

    ex_sell_s = f"¥{ex['sell_price_excel']:,}" if (ex and ex.get("sell_price_excel")) else ("未登録" if not ex else "-")
    d_sell_s = (
        _fmt_diff_yen(unit_p - ex["sell_price_excel"])
        if (ex and ex.get("sell_price_excel")) else "-"
    )

    breakdown_rows = [
        {"項目": "販売価格（税込）", "今回採用": f"¥{unit_p:,}", "Excel基準": ex_sell_s, "差額": d_sell_s},
        {"項目": "販売手数料", "今回採用": f"-¥{ref_f:,}", "Excel基準": _fmt_neg_yen(ex["販売手数料"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("販売手数料"))},
        {"項目": "出荷手数料", "今回採用": f"-¥{ful_f:,}", "Excel基準": _fmt_neg_yen(ex["出荷手数料"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("出荷手数料"))},
        {"項目": "ポイント", "今回採用": f"-¥{pts_f:,}", "Excel基準": _fmt_neg_yen(ex["ポイント"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("ポイント"))},
        {"項目": "倉庫手数料", "今回採用": f"-¥{sto_f:,}", "Excel基準": _fmt_neg_yen(ex["倉庫手数料"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("倉庫手数料"))},
        {"項目": "商品原価", "今回採用": f"-¥{cost_f:,}", "Excel基準": _fmt_neg_yen(ex["商品原価"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("商品原価"))},
        {"項目": "控除合計（手数料＋原価）", "今回採用": f"-¥{tot_deduct:,}", "Excel基準": _fmt_neg_yen(ex["控除合計"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("控除合計"))},
        {"項目": "1個あたり粗利", "今回採用": f"¥{unit_prof:,}", "Excel基準": (f"¥{int(ex['粗利']):,}" if ex else "未登録"), "差額": _fmt_diff_yen(diffs.get("粗利"))},
        {"項目": "販売ベース粗利率(÷売価)", "今回採用": margin_sales, "Excel基準": (ex["粗利率"] if ex else "-"), "差額": _fmt_diff_pt(diffs.get("粗利率_pt"))},
        {"項目": "商品ベース利益率(÷原価)", "今回採用": margin_cost, "Excel基準": (ex["原価利益率"] if ex else "-"), "差額": _fmt_diff_pt(diffs.get("原価利益率_pt"))},
    ]
    st.dataframe(pd.DataFrame(breakdown_rows), use_container_width=True, hide_index=True)

    cap_parts = [f"採用データ: **{ad['手数料根拠']}**"]
    if freshness_caption:
        cap_parts.append(freshness_caption)
    st.caption(" ｜ ".join(cap_parts))


def _render_amz_discrepancy_expander(
    sum_df, excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
    fee_source_mode, default_cfg, diff_thresh_yen, diff_thresh_pct, key_prefix
):
    """
    当月の全稼働SKUを対象に「Excelとのズレ」「Excel未登録」「原価0円」を一括チェックする折りたたみパネル。
    メイン表をシンプルに保ったまま、要確認SKUだけを一覧＆Excel出力できる。
    """
    if sum_df is None or sum_df.empty:
        return

    rows = []
    cnt_diff = cnt_unreg = cnt_nocost = 0
    for _, r in sum_df.iterrows():
        sk = str(r.get("SKU", "")).strip()
        if not sk:
            continue
        up = int(r.get("平均単価(税込)", 0) or 0)
        cmp = compute_sku_unit_comparison(
            sk, up, excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
            fee_source_mode, default_cfg,
            diff_thresh_yen=diff_thresh_yen, diff_thresh_pct=diff_thresh_pct,
        )
        if cmp["status"] == "✅ Excelと一致":
            continue
        if "🚨" in cmp["status"]:
            cnt_nocost += 1
        elif "📝" in cmp["status"]:
            cnt_unreg += 1
        elif "⚠️" in cmp["status"]:
            cnt_diff += 1

        ad = cmp["adopted"]
        ex = cmp["excel"]
        diffs = cmp["diffs"]
        rows.append({
            "判定": cmp["status"],
            "SKU": sk,
            "社内商品名": str(r.get("社内商品名", "")),
            "平均単価(税込)": up,
            "今回1個粗利": int(ad["粗利"]),
            "Excel1個粗利": (int(ex["粗利"]) if ex else None),
            "粗利差額": diffs.get("粗利"),
            "販売ベース率": ad["粗利率"],
            "商品ベース率": ad["原価利益率"],
            "ズレ項目メモ": " / ".join(cmp["alert_items"]) if cmp["alert_items"] else ("原価0円" if cmp["cost_missing"] else "Excel未登録"),
        })

    tot_alerts = len(rows)
    title_lbl = (
        f"🔍 Excelとのズレ・未登録SKU 一括チェック"
        f"（ズレ: {cnt_diff}件 ／ Excel未登録: {cnt_unreg}件 ／ 原価0円: {cnt_nocost}件）"
        if tot_alerts > 0 else
        "✅ Excelとのズレ・未登録SKU 一括チェック（全SKU問題なし）"
    )
    with st.expander(title_lbl, expanded=False):
        if not rows:
            st.success("現在表示中の全SKUで、原価未登録・Excel未登録・しきい値以上のズレはありません。")
            return
        chk_df = pd.DataFrame(rows)
        c_f1, c_f2 = st.columns([3.0, 1.3])
        with c_f1:
            flt = st.radio(
                "表示フィルタ",
                ["すべて", "⚠️ Excelとズレあり", "📝 Excel未登録", "🚨 原価未登録"],
                horizontal=True,
                key=f"{key_prefix}_disc_flt",
            )
        if flt != "すべて":
            chk_df = chk_df[chk_df["判定"] == flt].reset_index(drop=True)
        with c_f2:
            st.download_button(
                "📥 ズレ一覧をExcel保存",
                data=generate_excel_bytes(chk_df, "Amazon手数料Excelズレ一覧"),
                file_name=f"Amazon手数料_Excelズレ一覧_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"{key_prefix}_dl_disc_xlsx",
            )
        render_universal_table(chk_df, max_h=340)


if view_type == '📦 Amazon注文・FBA出荷実績（SP-API）':
    _sync_fba_shipments_from_gdrive_light(force=False)

    st.markdown("#### 📦 Amazon注文・FBA出荷実績（SP-API 自動取得）")

    basis_mode = st.radio(
        "📊 集計基準を切り替え",
        ["🛒 注文ベース（リアルタイム・基本）", "🚚 FBA出荷完了ベース（倉庫・追跡番号）"],
        horizontal=True,
        index=0,
        key="amz_sp_basis_mode_radio",
    )
    is_order_basis = basis_mode.startswith("🛒")

    # SKUマスタ・原価マスタ・アマゾン利益計算.xlsx・SP-API手数料CSV（Finances実績＆Fees見積）の読込
    try:
        _, _fba_sku_name_map, _, _ = load_amazon_sku_and_profit_masters()
    except Exception:
        _fba_sku_name_map = {}

    _prof_xlsx_path, _prof_xlsx_mt = find_file_multidir("*アマゾン利益計算*.xls*")
    _excel_fee_map, _excel_fee_cols = load_amazon_fee_master_from_excel(_prof_xlsx_path, _prof_xlsx_mt)
    _sp_fee_files_by_ym = discover_amz_fee_files()
    _sp_est_path, _sp_est_mt = discover_amz_fee_estimate_file()
    _sp_est_map = load_amz_fee_estimate_map(_sp_est_path, _sp_est_mt) if _sp_est_path else {}

    _fba_code_to_name = _get_code_to_name_fast(len(df), _data_sig, len(jan_title_dict or {}))

    def _fmt_mt_short(mt):
        if not mt or mt <= 0:
            return "未検出"
        return (datetime.utcfromtimestamp(mt) + timedelta(hours=9)).strftime("%m/%d %H:%M")

    with st.expander("⚙️ SKUクリック時の手数料・原価・ズレ検知設定", expanded=False):
        set_c1, set_c2, set_c3, set_c4, set_c5 = st.columns([2.0, 0.85, 0.85, 0.85, 0.85])
        with set_c1:
            fee_src_lbl = st.selectbox(
                "手数料の参照優先順",
                [
                    "自動（SP実績 → SP見積 → 利益計算Excel → 既定値）",
                    "SP-API見積優先（Fees API）",
                    "利益計算Excel優先（未登録は既定値）",
                    "既定値のみで一括試算",
                ],
                index=0,
                key="amz_sp_fee_src_sel",
            )
            if fee_src_lbl.startswith("自動"):
                fee_source_mode = "auto"
            elif fee_src_lbl.startswith("SP-API見積"):
                fee_source_mode = "sp_est"
            elif fee_src_lbl.startswith("利益計算"):
                fee_source_mode = "excel"
            else:
                fee_source_mode = "default"
        with set_c2:
            def_ref_pct = st.number_input("既定 販売手数料(%)", min_value=0.0, max_value=45.0, value=10.0, step=0.5, key="amz_sp_def_ref_pct")
        with set_c3:
            def_ful_yen = st.number_input("既定 出荷手数料(円)", min_value=0, max_value=5000, value=434, step=10, key="amz_sp_def_ful_yen")
        with set_c4:
            def_pts_pct = st.number_input("既定 ポイント(%)", min_value=0.0, max_value=30.0, value=1.0, step=0.5, key="amz_sp_def_pts_pct")
        with set_c5:
            def_sto_yen = st.number_input("既定 倉庫料(円)", min_value=0, max_value=1000, value=15, step=5, key="amz_sp_def_sto_yen")

        th_c1, th_c2, th_c3 = st.columns([1.0, 1.0, 3.4])
        with th_c1:
            diff_thresh_yen = st.number_input("ズレ警告しきい値(円)", min_value=1, max_value=5000, value=50, step=10, key="amz_sp_diff_yen")
        with th_c2:
            diff_thresh_pct = st.number_input("ズレ警告 利益率差(pt)", min_value=0.5, max_value=50.0, value=3.0, step=0.5, key="amz_sp_diff_pct")
        with th_c3:
            st.write("")
            st.caption(
                f"📁 読込状況：利益計算Excel **{len(_excel_fee_map):,}SKU**（更新 {_fmt_mt_short(_prof_xlsx_mt)}）｜ "
                f"SP見積CSV **{len(_sp_est_map):,}SKU**（更新 {_fmt_mt_short(_sp_est_mt)}）｜ "
                f"SP実績CSV **{len(_sp_fee_files_by_ym)}ヶ月分**"
            )

    default_fee_cfg = {
        "ref_rate": def_ref_pct / 100.0,
        "ful_unit": float(def_ful_yen),
        "pts_rate": def_pts_pct / 100.0,
        "sto_unit": float(def_sto_yen),
    }

    def _load_sp_fee_map_for_yms(yms_list):
        merged = {}
        latest_f_mt = 0.0
        for _ym_f in yms_list:
            fp_f = _sp_fee_files_by_ym.get(_ym_f)
            if not fp_f or not os.path.exists(fp_f):
                continue
            mt_f = os.path.getmtime(fp_f)
            if mt_f > latest_f_mt:
                latest_f_mt = mt_f
            part = load_amz_fee_summary_map(fp_f, mt_f)
            for sk, rv in part.items():
                if sk not in merged:
                    merged[sk] = dict(rv)
                else:
                    for k_m in ("qty", "ref", "ful", "pts", "sto", "other"):
                        merged[sk][k_m] = int(merged[sk].get(k_m, 0)) + int(rv.get(k_m, 0))
        return merged, latest_f_mt

    # ==========================================================================
    # ★ モードA: 🛒 注文ベース（デフォルト・税込統一）
    # ==========================================================================
    if is_order_basis:
        st.caption(
            "※ **注文ベース（税込表記）**：Amazonセラーセントラルと同じ税込金額・注文ベースでリアルタイム集計しています。"
            "表内の **「🔍 SKU」** をクリックすると、右側スペースに **1個売れたときの手数料内訳・販売/商品ベース両利益率・Excelとの差額** が表示されます。"
        )
        ord_monthly_map = discover_amz_order_files()
        sorted_ord_yms = sorted(ord_monthly_map.keys(), reverse=True)

        top_c1, top_c2, top_c3 = st.columns([2.05, 0.95, 1.55])
        with top_c1:
            if sorted_ord_yms:
                _ord_cur = st.session_state.get("amz_ord_ym_sel", sorted_ord_yms[0])
                _ord_is_all = (_ord_cur == "（全月合算）") and (len(sorted_ord_yms) >= 2)
                if (not _ord_is_all) and (_ord_cur not in sorted_ord_yms):
                    _ord_cur = sorted_ord_yms[0]
                sel_ord_ym = render_month_calendar_picker(
                    "📅 対象月を選択",
                    sorted_ord_yms,
                    sorted_ord_yms[0] if _ord_is_all else _ord_cur,
                    mode="single",
                    key="amz_ord_ym_sel",
                    allow_all=(len(sorted_ord_yms) >= 2),
                    is_all_selected=_ord_is_all,
                )
                st.session_state["amz_ord_ym_sel"] = sel_ord_ym
            else:
                sel_ord_ym = "（データなし）"
        with top_c2:
            st.write("")
            if st.button("🔄 最新CSVを再読込", use_container_width=True, key="amz_ord_reload_btn"):
                _sync_fba_shipments_from_gdrive_light(force=True)
                st.cache_data.clear()
                st.rerun()
        with top_c3:
            with st.expander("📥 注文・手数料CSVを手動アップロード（任意）", expanded=False):
                up_ord_files = st.file_uploader(
                    "Amazon注文明細 / SKU別注文集計 / 手数料実績・見積 CSVを選択（複数可）",
                    type=["csv"],
                    accept_multiple_files=True,
                    key="amz_ord_manual_uploader",
                )
                if up_ord_files:
                    os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
                    for _uf in up_ord_files:
                        _dst = os.path.join(AMZ_SHIP_CACHE_DIR, _uf.name)
                        with open(_dst, "wb") as _fo:
                            _fo.write(_uf.getbuffer())
                    st.cache_data.clear()
                    st.success(f"✅ {len(up_ord_files)} 件のCSVを読み込みました。")
                    time.sleep(0.3)
                    st.rerun()

        if not sorted_ord_yms:
            st.info(
                "まだAmazon注文CSVが見つかりません。\n\n"
                "1. PCで最新の `sync_amazon_sp_local.py` を実行して `G:\\マイドライブ\\売上ダッシュボード\\アマゾン出荷` へCSVを出力してください。\n"
                "2. クラウド版から閲覧している場合は、Googleドライブへの同期反映後に上の **「🔄 最新CSVを再読込」** を押してください。"
            )
            st.stop()

        ord_detail_dfs = []
        ord_summary_dfs = []
        used_fallback_only = False
        latest_mt = 0.0
        target_yms_load = sorted_ord_yms if sel_ord_ym == "（全月合算）" else [sel_ord_ym]
        sp_fee_map, sp_fee_mt = _load_sp_fee_map_for_yms(target_yms_load)
        freshness_cap = (
            f"Excel更新: {_fmt_mt_short(_prof_xlsx_mt)} / "
            f"SP実績: {_fmt_mt_short(sp_fee_mt)} / "
            f"SP見積: {_fmt_mt_short(_sp_est_mt)}"
        )

        for _ym in target_yms_load:
            rec = ord_monthly_map.get(_ym, {})
            if rec.get("mtime", 0.0) > latest_mt:
                latest_mt = rec["mtime"]
            has_ord_csv = False
            if rec.get("detail"):
                _d_part = load_amz_order_detail_df(rec["detail"], os.path.getmtime(rec["detail"]))
                if not _d_part.empty:
                    _d_part = _d_part.copy()
                    _d_part["対象月"] = _ym
                    ord_detail_dfs.append(_d_part)
                    has_ord_csv = True
            if rec.get("summary") and sel_ord_ym != "（全月合算）":
                _s_part = load_amz_order_summary_df(rec["summary"], os.path.getmtime(rec["summary"]))
                if not _s_part.empty:
                    ord_summary_dfs.append(_s_part)
                    has_ord_csv = True
            if (not has_ord_csv) and rec.get("sales_fallback"):
                _fb_part = load_amz_order_summary_df(rec["sales_fallback"], os.path.getmtime(rec["sales_fallback"]))
                if not _fb_part.empty:
                    ord_summary_dfs.append(_fb_part)
                    used_fallback_only = True

        ord_detail_df = pd.concat(ord_detail_dfs, ignore_index=True) if ord_detail_dfs else pd.DataFrame()
        if not ord_detail_df.empty:
            ord_detail_df = ord_detail_df.sort_values(["注文日時(JST)", "Amazon注文番号"], ascending=[False, False]).reset_index(drop=True)

        if ord_summary_dfs:
            ord_summary_raw = pd.concat(ord_summary_dfs, ignore_index=True)
            if sel_ord_ym == "（全月合算）" and not ord_summary_raw.empty:
                ord_summary_raw = (
                    ord_summary_raw.groupby("SKU", as_index=False)
                    .agg(
                        ASIN=("ASIN", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
                        商品名=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
                        注文明細件数=("注文明細件数", "sum"),
                        注文数量合計=("注文数量合計", "sum"),
                        **{
                            "商品金額合計(税込)": ("商品金額合計(税込)", "sum"),
                            "商品金額合計(税抜)": ("商品金額合計(税抜)", "sum"),
                            "商品税額合計": ("商品税額合計", "sum"),
                            "配送料合計": ("配送料合計", "sum"),
                            "B2B数量合計": ("B2B数量合計", "sum"),
                        }
                    )
                    .sort_values(["注文数量合計", "商品金額合計(税込)"], ascending=[False, False])
                    .reset_index(drop=True)
                )
        elif not ord_detail_df.empty:
            ord_summary_raw = build_amz_order_summary_from_detail(ord_detail_df)
        else:
            ord_summary_raw = pd.DataFrame()

        sum_view_df = enrich_amz_order_summary_table(ord_summary_raw, _fba_sku_name_map, _fba_code_to_name)

        if not ord_summary_raw.empty:
            kpi_qty = int(ord_summary_raw["注文数量合計"].sum())
            kpi_inc = int(ord_summary_raw["商品金額合計(税込)"].sum())
            kpi_skus = int(ord_summary_raw["SKU"].nunique())
        elif not ord_detail_df.empty:
            kpi_qty = int(ord_detail_df["注文数量"].sum())
            kpi_inc = int(ord_detail_df["商品金額(税込)"].sum())
            kpi_skus = int(ord_detail_df["SKU"].nunique())
        else:
            kpi_qty = kpi_inc = kpi_skus = 0

        if not ord_detail_df.empty:
            kpi_lines = len(ord_detail_df)
            kpi_orders = int(ord_detail_df["Amazon注文番号"].nunique())
        elif not ord_summary_raw.empty:
            kpi_lines = int(ord_summary_raw["注文明細件数"].sum())
            kpi_orders = kpi_lines
        else:
            kpi_lines = kpi_orders = 0

        upd_lbl = (
            (datetime.utcfromtimestamp(latest_mt) + timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
            if latest_mt > 0 else "-"
        )
        avg_per_order = (kpi_qty / kpi_orders) if kpi_orders > 0 else 0.0

        st.markdown(
            f"<div class='total-card'>"
            f"<b>対象:</b> {sel_ord_ym}（🛒 注文ベース） &nbsp;|&nbsp; "
            f"<b>注文数量合計:</b> <span style='color:#1d4ed8; font-size:16px; font-weight:800;'>{kpi_qty:,} 個</span> &nbsp;|&nbsp; "
            f"<b>注文明細:</b> {kpi_lines:,} 件（ユニーク注文: {kpi_orders:,} 件 / 平均 {avg_per_order:.2f} 個） &nbsp;|&nbsp; "
            f"<b>売上合計(税込):</b> <span style='color:#d93025; font-size:16px; font-weight:800;'>¥{kpi_inc:,}</span> &nbsp;|&nbsp; "
            f"<b>稼働SKU:</b> {kpi_skus:,} SKU &nbsp;|&nbsp; "
            f"<span style='color:#475569; font-size:12px;'>最終更新: {upd_lbl}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )

        if used_fallback_only and ord_detail_df.empty:
            st.info(
                "💡 現在は月次セラー売上CSVからSKU別集計を表示中です。PCで最新版 `sync_amazon_sp_local.py` を1回実行すると、"
                "「📋 注文明細 検索」と「📈 日別・ステータス別・地域別 推移」も自動で表示されるようになります。"
            )

        _ord_sub_view = st.radio(
            "表示切替（注文ベース）",
            [
                "📦 SKU別 注文集計",
                "📋 注文明細 検索",
                "📈 日別・ステータス別・地域別 推移",
            ],
            horizontal=True,
            label_visibility="collapsed",
            key="amz_ord_sub_view_radio",
        )

        # ---------- Order Tab 1: SKU別 注文集計（左：表 / 右：1個あたり手数料＆両利益率＆Excel比較） ----------
        if _ord_sub_view.startswith("📦"):
            if sum_view_df.empty:
                st.info("この月のSKU別注文データはまだありません（注文0件）。")
            else:
                sc1, sc2, sc3 = st.columns([2.2, 1.4, 1.2])
                with sc1:
                    sku_kw = st.text_input(
                        "🔎 SKU・社内商品名で絞り込み",
                        value="",
                        placeholder="例: AHM-201 / ADP-220 / ハンドメガホン",
                        key="amz_ord_sku_kw_input",
                    ).strip()
                with sc2:
                    sku_sort_opt = st.selectbox(
                        "並び順",
                        ["売上合計(税込)（多い順）", "注文数量合計（多い順）", "注文明細件数（多い順）", "SKU（昇順）"],
                        index=0,
                        key="amz_ord_sku_sort_sel",
                    )
                with sc3:
                    st.write("")
                    st.write("")

                filt_sum = sum_view_df.copy()
                if sku_kw:
                    kw_l = sku_kw.lower()
                    mask_s = (
                        filt_sum["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_sum["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    )
                    filt_sum = filt_sum[mask_s].copy()

                if sku_sort_opt == "売上合計(税込)（多い順）":
                    filt_sum = filt_sum.sort_values(["売上合計(税込)", "注文数量合計"], ascending=[False, False])
                elif sku_sort_opt == "注文数量合計（多い順）":
                    filt_sum = filt_sum.sort_values(["注文数量合計", "売上合計(税込)"], ascending=[False, False])
                elif sku_sort_opt == "注文明細件数（多い順）":
                    filt_sum = filt_sum.sort_values(["注文明細件数", "注文数量合計"], ascending=[False, False])
                else:
                    filt_sum = filt_sum.sort_values("SKU", ascending=True)

                filt_sum = filt_sum.reset_index(drop=True)
                filt_sum["順位"] = range(1, len(filt_sum) + 1)

                dl_c1, dl_c2 = st.columns([3.5, 1.3])
                with dl_c1:
                    st.caption(
                        f"表示中: **{len(filt_sum):,} SKU** ／ "
                        f"注文数量計: **{int(filt_sum['注文数量合計'].sum()):,} 個** ／ "
                        f"売上計(税込): **¥{int(filt_sum['売上合計(税込)'].sum()):,}**"
                    )
                with dl_c2:
                    st.download_button(
                        "📥 SKU別注文集計をExcel保存",
                        data=generate_excel_bytes(filt_sum, f"Amazon注文SKU別_{sel_ord_ym}"),
                        file_name=f"Amazon注文集計_SKU別_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_amz_ord_sku_xlsx",
                    )

                col_tbl, col_side = st.columns([2.85, 1.85]) if not is_mobile_view else (st.container(), st.container())
                with col_tbl:
                    clicked_ord_sku = render_clickable_product_table(filt_sum, comp_key="amz_ord_sku_clickable_tbl", max_h=560)
                    if clicked_ord_sku and isinstance(clicked_ord_sku, dict) and clicked_ord_sku.get("sku"):
                        if clicked_ord_sku.get("ts") != st.session_state.get("_last_amz_ord_sku_ts", 0):
                            st.session_state["_last_amz_ord_sku_ts"] = clicked_ord_sku.get("ts")
                            st.session_state["amz_ord_selected_sku"] = str(clicked_ord_sku["sku"]).strip()

                sel_sku = st.session_state.get("amz_ord_selected_sku", "")
                if (not sel_sku) or (sel_sku not in filt_sum["SKU"].values):
                    sel_sku = str(filt_sum["SKU"].iloc[0]) if not filt_sum.empty else ""

                with col_side:
                    if sel_sku and not filt_sum.empty:
                        sel_row = filt_sum[filt_sum["SKU"] == sel_sku].iloc[0]
                        _render_sku_unit_profit_panel(
                            sel_sku,
                            str(sel_row["社内商品名"]),
                            int(sel_row["平均単価(税込)"]),
                            _excel_fee_map, cost_master_dict, sp_fee_map, _sp_est_map,
                            fee_source_mode, default_fee_cfg,
                            diff_thresh_yen=diff_thresh_yen,
                            diff_thresh_pct=diff_thresh_pct,
                            freshness_caption=freshness_cap,
                        )
                    else:
                        _render_sku_unit_profit_panel(
                            "", "", 0, _excel_fee_map, cost_master_dict, sp_fee_map, _sp_est_map,
                            fee_source_mode, default_fee_cfg,
                            diff_thresh_yen=diff_thresh_yen,
                            diff_thresh_pct=diff_thresh_pct,
                            freshness_caption=freshness_cap,
                        )

                _render_amz_discrepancy_expander(
                    filt_sum, _excel_fee_map, cost_master_dict, sp_fee_map, _sp_est_map,
                    fee_source_mode, default_fee_cfg, diff_thresh_yen, diff_thresh_pct,
                    key_prefix="amz_ord",
                )

        # ---------- Order Tab 2: 注文明細 検索 ----------
        elif _ord_sub_view.startswith("📋"):
            if ord_detail_df.empty:
                st.info(
                    "この月の注文明細CSV（`YYYY年MM月_Amazon注文明細.csv`）はまだ生成されていません。\n\n"
                    "PCで最新版 `sync_amazon_sp_local.py` に差し替えて `python sync_amazon_sp_local.py --mode sales` を実行してください。"
                )
            else:
                det_work = ord_detail_df.copy()
                det_work["社内商品名"] = det_work["SKU"].apply(
                    lambda sk: _fba_sku_name_map.get(sk) or _fba_code_to_name.get(sk) or ""
                )

                valid_dates = sorted([d for d in det_work["注文日"].unique() if re.match(r"^\d{4}-\d{2}-\d{2}$", str(d))])
                st_opts = ["（すべて）"] + sorted([x for x in det_work["注文ステータス"].unique() if x])
                fc_opts = ["（すべて）"] + sorted([x for x in det_work["配送経路"].unique() if x])
                b2b_opts = ["（すべて）"] + sorted([x for x in det_work["B2B注文"].unique() if x])

                fc1, fc2, fc3, fc4, fc5 = st.columns([2.2, 1.1, 1.0, 0.9, 0.9])
                with fc1:
                    det_kw = st.text_input(
                        "🔎 横断検索（注文番号・SKU・ASIN・社内商品名・都道府県）",
                        value="",
                        placeholder="例: 250- / AHM-201 / 大阪府",
                        key="amz_ord_det_kw_input",
                    ).strip()
                with fc2:
                    date_opts = ["（全期間）"] + valid_dates[::-1]
                    sel_det_day = st.selectbox("注文日", date_opts, index=0, key="amz_ord_det_day_sel")
                with fc3:
                    sel_ord_st = st.selectbox("注文ステータス", st_opts, index=0, key="amz_ord_det_st_sel")
                with fc4:
                    sel_ord_fc = st.selectbox("配送経路", fc_opts, index=0, key="amz_ord_det_fc_sel")
                with fc5:
                    sel_ord_b2b = st.selectbox("区分", b2b_opts, index=0, key="amz_ord_det_b2b_sel")

                filt_det = det_work.copy()
                if det_kw:
                    kw_l = det_kw.lower()
                    mask_d = (
                        filt_det["Amazon注文番号"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["ASIN"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["都道府県"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    )
                    filt_det = filt_det[mask_d].copy()

                if sel_det_day != "（全期間）":
                    filt_det = filt_det[filt_det["注文日"] == sel_det_day].copy()
                if sel_ord_st != "（すべて）":
                    filt_det = filt_det[filt_det["注文ステータス"] == sel_ord_st].copy()
                if sel_ord_fc != "（すべて）":
                    filt_det = filt_det[filt_det["配送経路"] == sel_ord_fc].copy()
                if sel_ord_b2b != "（すべて）":
                    filt_det = filt_det[filt_det["B2B注文"] == sel_ord_b2b].copy()

                disp_cols = [
                    "注文日時(JST)", "Amazon注文番号", "注文ステータス", "SKU", "社内商品名",
                    "注文数量", "商品金額(税込)", "金額種別",
                    "配送経路", "B2B注文", "都道府県", "配送レベル",
                ]
                filt_det_disp = filt_det[[c for c in disp_cols if c in filt_det.columns]].reset_index(drop=True)

                dc1, dc2, dc3, dc4 = st.columns([2.2, 1.0, 1.0, 1.0])
                with dc1:
                    st.caption(
                        f"該当明細: **{len(filt_det_disp):,} 件** ／ "
                        f"注文数量計: **{int(filt_det_disp['注文数量'].sum()):,} 個** ／ "
                        f"売上計(税込): **¥{int(filt_det_disp['商品金額(税込)'].sum()):,}**"
                    )
                with dc2:
                    max_rows_lbl = st.selectbox(
                        "表示件数上限",
                        ["最新300件", "最新1,000件", "全件表示"],
                        index=0,
                        label_visibility="collapsed",
                        key="amz_ord_det_limit_sel",
                    )
                with dc3:
                    st.download_button(
                        "📥 注文明細をExcel保存",
                        data=generate_excel_bytes(filt_det_disp, f"Amazon注文明細_{sel_ord_ym}"),
                        file_name=f"Amazon注文明細_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_amz_ord_det_xlsx",
                    )
                with dc4:
                    st.download_button(
                        "📥 注文明細をCSV保存",
                        data=filt_det_disp.to_csv(index=False).encode("utf-8-sig"),
                        file_name=f"Amazon注文明細_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.csv",
                        mime="text/csv",
                        use_container_width=True,
                        key="dl_amz_ord_det_csv",
                    )

                if max_rows_lbl == "最新300件":
                    show_det_df = filt_det_disp.head(300)
                elif max_rows_lbl == "最新1,000件":
                    show_det_df = filt_det_disp.head(1000)
                else:
                    show_det_df = filt_det_disp

                if len(filt_det_disp) > len(show_det_df):
                    st.caption(f"※高速表示のため先頭 {len(show_det_df):,} 件を表示中（Excel/CSV保存には全 {len(filt_det_disp):,} 件が出力されます）。")

                render_universal_table(show_det_df, max_h=560)

        # ---------- Order Tab 3: 日別・ステータス別・地域別 推移 ----------
        else:
            if ord_detail_df.empty:
                st.info("日別・ステータス別の集計には注文明細CSV（`YYYY年MM月_Amazon注文明細.csv`）が必要です。最新版 `sync_amazon_sp_local.py` を1回実行してください。")
            else:
                daily_agg = (
                    ord_detail_df[ord_detail_df["注文日"].astype(str).str.strip().ne("")]
                    .groupby("注文日", as_index=False)
                    .agg(
                        注文数=("Amazon注文番号", "nunique"),
                        明細件数=("Amazon注文番号", "count"),
                        注文数量=("注文数量", "sum"),
                        **{"売上合計(税込)": ("商品金額(税込)", "sum")},
                    )
                    .sort_values("注文日", ascending=True)
                    .reset_index(drop=True)
                )
                if not daily_agg.empty:
                    st.markdown("##### 📅 日別 Amazon注文数量推移（リアルタイム）")
                    st.bar_chart(daily_agg.set_index("注文日")[["注文数量"]], height=260, use_container_width=True)

                    td1, td2 = st.columns([3.5, 1.3])
                    with td1:
                        st.caption(f"集計日数: **{len(daily_agg)} 日** ／ 1日平均注文数: **{daily_agg['注文数量'].mean():.1f} 個**")
                    with td2:
                        st.download_button(
                            "📥 日別注文推移をExcel保存",
                            data=generate_excel_bytes(daily_agg.iloc[::-1].reset_index(drop=True), f"Amazon注文日別_{sel_ord_ym}"),
                            file_name=f"Amazon注文日別推移_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="dl_amz_ord_daily_xlsx",
                        )
                    render_universal_table(daily_agg.iloc[::-1].reset_index(drop=True), max_h=340)

                st.markdown("---")
                tc1, tc2 = st.columns(2)
                tot_q_tr = max(1, int(ord_detail_df["注文数量"].sum()))

                with tc1:
                    st.markdown("##### 📌 注文ステータス別（出荷済 / 保留 / 未出荷）")
                    st_agg = (
                        ord_detail_df.assign(
                            注文ステータス=ord_detail_df["注文ステータス"].replace("", "（不明）")
                        )
                        .groupby("注文ステータス", as_index=False)
                        .agg(
                            明細件数=("Amazon注文番号", "count"),
                            注文数量合計=("注文数量", "sum"),
                            **{"売上合計(税込)": ("商品金額(税込)", "sum")},
                        )
                        .sort_values("注文数量合計", ascending=False)
                        .reset_index(drop=True)
                    )
                    st_agg["構成比"] = st_agg["注文数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                    render_universal_table(st_agg[["注文ステータス", "明細件数", "注文数量合計", "構成比", "売上合計(税込)"]], max_h=320)

                with tc2:
                    st.markdown("##### 🗾 都道府県別 注文ランキング（上位20）")
                    pref_agg = (
                        ord_detail_df.assign(
                            都道府県=ord_detail_df["都道府県"].replace("", "（未確定・保留中）")
                        )
                        .groupby("都道府県", as_index=False)
                        .agg(
                            明細件数=("Amazon注文番号", "count"),
                            注文数量合計=("注文数量", "sum"),
                            **{"売上合計(税込)": ("商品金額(税込)", "sum")},
                        )
                        .sort_values("注文数量合計", ascending=False)
                        .head(20)
                        .reset_index(drop=True)
                    )
                    pref_agg["構成比"] = pref_agg["注文数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                    render_universal_table(pref_agg[["都道府県", "明細件数", "注文数量合計", "構成比", "売上合計(税込)"]], max_h=320)

        st.stop()

    # ==========================================================================
    # ★ モードB: 🚚 FBA出荷完了ベース（税込統一・SKUクリックで1個粗利＆Excel比較）
    # ==========================================================================
    st.caption(
        "※ **FBA出荷完了ベース（税込表記）**：Amazon倉庫から実際に発送完了した時点の明細（倉庫FC・配送業者・追跡番号）を表示します。"
        "表内の **「🔍 SKU」** をクリックすると、右側スペースに **1個売れたときの手数料内訳・販売/商品ベース両利益率・Excelとの差額** が表示されます。"
    )
    fba_monthly_map = discover_fba_shipment_files()
    sorted_fba_yms = sorted(fba_monthly_map.keys(), reverse=True)

    top_c1, top_c2, top_c3 = st.columns([2.05, 0.95, 1.55])
    with top_c1:
        if sorted_fba_yms:
            _fba_cur = st.session_state.get("fba_ship_ym_sel", sorted_fba_yms[0])
            _fba_is_all = (_fba_cur == "（全月合算）") and (len(sorted_fba_yms) >= 2)
            if (not _fba_is_all) and (_fba_cur not in sorted_fba_yms):
                _fba_cur = sorted_fba_yms[0]
            sel_fba_ym = render_month_calendar_picker(
                "📅 対象月を選択",
                sorted_fba_yms,
                sorted_fba_yms[0] if _fba_is_all else _fba_cur,
                mode="single",
                key="fba_ship_ym_sel",
                allow_all=(len(sorted_fba_yms) >= 2),
                is_all_selected=_fba_is_all,
            )
            st.session_state["fba_ship_ym_sel"] = sel_fba_ym
        else:
            sel_fba_ym = "（データなし）"
    with top_c2:
        st.write("")
        if st.button("🔄 最新CSVを再読込", use_container_width=True, key="fba_ship_reload_btn"):
            _sync_fba_shipments_from_gdrive_light(force=True)
            st.cache_data.clear()
            st.rerun()
    with top_c3:
        with st.expander("📥 FBA出荷・手数料CSVを手動アップロード（任意）", expanded=False):
            up_fba_files = st.file_uploader(
                "FBA出荷明細 / SKU別集計 / 手数料実績・見積 CSVを選択（複数可）",
                type=["csv"],
                accept_multiple_files=True,
                key="fba_ship_manual_uploader",
            )
            if up_fba_files:
                os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
                for _uf in up_fba_files:
                    _dst = os.path.join(AMZ_SHIP_CACHE_DIR, _uf.name)
                    with open(_dst, "wb") as _fo:
                        _fo.write(_uf.getbuffer())
                st.cache_data.clear()
                st.success(f"✅ {len(up_fba_files)} 件のCSVを読み込みました。")
                time.sleep(0.3)
                st.rerun()

    if not sorted_fba_yms:
        st.info(
            "まだFBA出荷CSVが見つかりません。\n\n"
            "1. PCで `python sync_amazon_sp_local.py --mode shipments` を実行して `G:\\マイドライブ\\売上ダッシュボード\\アマゾン出荷` へCSVを出力してください。\n"
            "2. クラウド版から閲覧している場合は、Googleドライブへの同期反映後に上の **「🔄 最新CSVを再読込」** を押してください。"
        )
        st.stop()

    detail_dfs = []
    summary_dfs = []
    latest_mt = 0.0
    target_yms_load = sorted_fba_yms if sel_fba_ym == "（全月合算）" else [sel_fba_ym]
    sp_fee_map_fba, sp_fee_mt_fba = _load_sp_fee_map_for_yms(target_yms_load)
    freshness_cap_fba = (
        f"Excel更新: {_fmt_mt_short(_prof_xlsx_mt)} / "
        f"SP実績: {_fmt_mt_short(sp_fee_mt_fba)} / "
        f"SP見積: {_fmt_mt_short(_sp_est_mt)}"
    )

    for _ym in target_yms_load:
        rec = fba_monthly_map.get(_ym, {})
        if rec.get("mtime", 0.0) > latest_mt:
            latest_mt = rec["mtime"]
        if rec.get("detail"):
            _d_part = load_fba_detail_df(rec["detail"], os.path.getmtime(rec["detail"]))
            if not _d_part.empty:
                _d_part = _d_part.copy()
                _d_part["対象月"] = _ym
                detail_dfs.append(_d_part)
        if rec.get("summary") and sel_fba_ym != "（全月合算）":
            _s_part = load_fba_summary_df(rec["summary"], os.path.getmtime(rec["summary"]))
            if not _s_part.empty:
                summary_dfs.append(_s_part)

    fba_detail_df = pd.concat(detail_dfs, ignore_index=True) if detail_dfs else pd.DataFrame()
    if not fba_detail_df.empty:
        fba_detail_df = fba_detail_df.sort_values(["出荷日時(JST)", "Amazon注文番号"], ascending=[False, False]).reset_index(drop=True)

    if summary_dfs:
        fba_summary_raw = pd.concat(summary_dfs, ignore_index=True)
    elif not fba_detail_df.empty:
        fba_summary_raw = build_fba_sku_summary_from_detail(fba_detail_df)
    else:
        fba_summary_raw = pd.DataFrame()

    sum_view_df = enrich_fba_summary_table(fba_summary_raw, _fba_sku_name_map, _fba_code_to_name)

    if not fba_detail_df.empty:
        kpi_qty = int(fba_detail_df["出荷数量"].sum())
        kpi_lines = len(fba_detail_df)
        kpi_orders = int(fba_detail_df["Amazon注文番号"].nunique())
        kpi_amt = int(fba_detail_df["商品金額"].sum())
        kpi_skus = int(fba_detail_df["SKU"].nunique())
    elif not fba_summary_raw.empty:
        kpi_qty = int(fba_summary_raw["出荷数量合計"].sum())
        kpi_lines = int(fba_summary_raw["出荷件数"].sum())
        kpi_orders = kpi_lines
        kpi_amt = int(fba_summary_raw["商品金額合計"].sum())
        kpi_skus = int(fba_summary_raw["SKU"].nunique())
    else:
        kpi_qty = kpi_lines = kpi_orders = kpi_amt = kpi_skus = 0

    upd_lbl = (
        (datetime.utcfromtimestamp(latest_mt) + timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
        if latest_mt > 0 else "-"
    )
    avg_per_order = (kpi_qty / kpi_orders) if kpi_orders > 0 else 0.0

    st.markdown(
        f"<div class='total-card'>"
        f"<b>対象:</b> {sel_fba_ym}（🚚 FBA出荷ベース） &nbsp;|&nbsp; "
        f"<b>出荷数量合計:</b> <span style='color:#1d4ed8; font-size:16px; font-weight:800;'>{kpi_qty:,} 個</span> &nbsp;|&nbsp; "
        f"<b>出荷明細:</b> {kpi_lines:,} 件（ユニーク注文: {kpi_orders:,} 件 / 平均 {avg_per_order:.2f} 個） &nbsp;|&nbsp; "
        f"<b>商品金額合計(税込):</b> <span style='color:#d93025; font-size:16px; font-weight:800;'>¥{kpi_amt:,}</span> &nbsp;|&nbsp; "
        f"<b>稼働SKU:</b> {kpi_skus:,} SKU &nbsp;|&nbsp; "
        f"<span style='color:#475569; font-size:12px;'>最終更新: {upd_lbl}</span>"
        f"</div>",
        unsafe_allow_html=True,
    )

    _fba_sub_view = st.radio(
        "表示切替（FBA出荷ベース）",
        [
            "📦 SKU別 出荷集計",
            "📋 FBA出荷明細 検索",
            "📈 日別・倉庫別・配送業者別 推移",
        ],
        horizontal=True,
        label_visibility="collapsed",
        key="amz_fba_sub_view_radio",
    )

    # ---------- Tab 1: SKU別 出荷集計（左：表 / 右：1個あたり手数料＆両利益率＆Excel比較） ----------
    if _fba_sub_view.startswith("📦"):
        if sum_view_df.empty:
            st.info("この月のSKU別集計データはまだありません（出荷0件）。")
        else:
            sc1, sc2, sc3 = st.columns([2.2, 1.4, 1.2])
            with sc1:
                sku_kw = st.text_input(
                    "🔎 SKU・社内商品名で絞り込み",
                    value="",
                    placeholder="例: ABO-08 / 防災トイレ / 電池チェッカー",
                    key="fba_sku_kw_input",
                ).strip()
            with sc2:
                sku_sort_opt = st.selectbox(
                    "並び順",
                    ["商品金額合計(税込)（多い順）", "出荷数量合計（多い順）", "出荷件数（多い順）", "SKU（昇順）"],
                    index=0,
                    key="fba_sku_sort_sel",
                )
            with sc3:
                st.write("")
                st.write("")

            filt_sum = sum_view_df.copy()
            if sku_kw:
                kw_l = sku_kw.lower()
                mask_s = (
                    filt_sum["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_sum["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                )
                filt_sum = filt_sum[mask_s].copy()

            if sku_sort_opt == "商品金額合計(税込)（多い順）":
                filt_sum = filt_sum.sort_values(["商品金額合計(税込)", "出荷数量合計"], ascending=[False, False])
            elif sku_sort_opt == "出荷数量合計（多い順）":
                filt_sum = filt_sum.sort_values(["出荷数量合計", "商品金額合計(税込)"], ascending=[False, False])
            elif sku_sort_opt == "出荷件数（多い順）":
                filt_sum = filt_sum.sort_values(["出荷件数", "出荷数量合計"], ascending=[False, False])
            else:
                filt_sum = filt_sum.sort_values("SKU", ascending=True)

            filt_sum = filt_sum.reset_index(drop=True)
            filt_sum["順位"] = range(1, len(filt_sum) + 1)

            dl_c1, dl_c2 = st.columns([3.5, 1.3])
            with dl_c1:
                st.caption(
                    f"表示中: **{len(filt_sum):,} SKU** ／ "
                    f"出荷数量計: **{int(filt_sum['出荷数量合計'].sum()):,} 個** ／ "
                    f"商品金額計(税込): **¥{int(filt_sum['商品金額合計(税込)'].sum()):,}**"
                )
            with dl_c2:
                st.download_button(
                    "📥 SKU別出荷集計をExcel保存",
                    data=generate_excel_bytes(filt_sum, f"FBA出荷SKU別_{sel_fba_ym}"),
                    file_name=f"FBA出荷集計_SKU別_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_fba_sku_xlsx",
                )

            col_tbl_f, col_side_f = st.columns([2.85, 1.85]) if not is_mobile_view else (st.container(), st.container())
            with col_tbl_f:
                clicked_fba_sku = render_clickable_product_table(filt_sum, comp_key="amz_fba_sku_clickable_tbl", max_h=560)
                if clicked_fba_sku and isinstance(clicked_fba_sku, dict) and clicked_fba_sku.get("sku"):
                    if clicked_fba_sku.get("ts") != st.session_state.get("_last_amz_fba_sku_ts", 0):
                        st.session_state["_last_amz_fba_sku_ts"] = clicked_fba_sku.get("ts")
                        st.session_state["amz_fba_selected_sku"] = str(clicked_fba_sku["sku"]).strip()

            sel_fba_sku = st.session_state.get("amz_fba_selected_sku", "")
            if (not sel_fba_sku) or (sel_fba_sku not in filt_sum["SKU"].values):
                sel_fba_sku = str(filt_sum["SKU"].iloc[0]) if not filt_sum.empty else ""

            with col_side_f:
                if sel_fba_sku and not filt_sum.empty:
                    sel_row_f = filt_sum[filt_sum["SKU"] == sel_fba_sku].iloc[0]
                    _render_sku_unit_profit_panel(
                        sel_fba_sku,
                        str(sel_row_f["社内商品名"]),
                        int(sel_row_f["平均単価(税込)"]),
                        _excel_fee_map, cost_master_dict, sp_fee_map_fba, _sp_est_map,
                        fee_source_mode, default_fee_cfg,
                        diff_thresh_yen=diff_thresh_yen,
                        diff_thresh_pct=diff_thresh_pct,
                        freshness_caption=freshness_cap_fba,
                    )
                else:
                    _render_sku_unit_profit_panel(
                        "", "", 0, _excel_fee_map, cost_master_dict, sp_fee_map_fba, _sp_est_map,
                        fee_source_mode, default_fee_cfg,
                        diff_thresh_yen=diff_thresh_yen,
                        diff_thresh_pct=diff_thresh_pct,
                        freshness_caption=freshness_cap_fba,
                    )

            _render_amz_discrepancy_expander(
                filt_sum, _excel_fee_map, cost_master_dict, sp_fee_map_fba, _sp_est_map,
                fee_source_mode, default_fee_cfg, diff_thresh_yen, diff_thresh_pct,
                key_prefix="amz_fba",
            )

    # ---------- Tab 2: FBA出荷明細 検索 ----------
    elif _fba_sub_view.startswith("📋"):
        if fba_detail_df.empty:
            st.info("この月のFBA出荷明細CSVが見つからないか、出荷件数が0件です。")
        else:
            det_work = fba_detail_df.copy()
            det_work["社内商品名"] = det_work["SKU"].apply(
                lambda sk: _fba_sku_name_map.get(sk) or _fba_code_to_name.get(sk) or ""
            )

            valid_dates = sorted([d for d in det_work["出荷日"].unique() if re.match(r"^\d{4}-\d{2}-\d{2}$", str(d))])
            fc_opts = ["（すべて）"] + sorted([x for x in det_work["フルフィルメントセンター"].unique() if x])
            car_opts = ["（すべて）"] + sorted([x for x in det_work["配送業者"].unique() if x])

            fc1, fc2, fc3, fc4 = st.columns([2.2, 1.2, 1.1, 1.1])
            with fc1:
                det_kw = st.text_input(
                    "🔎 横断検索（注文番号・SKU・社内商品名・追跡番号・出荷ID）",
                    value="",
                    placeholder="例: 250- / ABO-08 / 追跡番号",
                    key="fba_det_kw_input",
                ).strip()
            with fc2:
                if valid_dates:
                    date_opts = ["（全期間）"] + valid_dates[::-1]
                    sel_det_day = st.selectbox("出荷日（単日絞り込み）", date_opts, index=0, key="fba_det_day_sel")
                else:
                    sel_det_day = "（全期間）"
            with fc3:
                sel_fc = st.selectbox("倉庫（FC）", fc_opts, index=0, key="fba_det_fc_sel")
            with fc4:
                sel_car = st.selectbox("配送業者", car_opts, index=0, key="fba_det_car_sel")

            filt_det = det_work.copy()
            if det_kw:
                kw_l = det_kw.lower()
                mask_d = (
                    filt_det["Amazon注文番号"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["追跡番号"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["出荷ID"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                )
                filt_det = filt_det[mask_d].copy()

            if sel_det_day != "（全期間）":
                filt_det = filt_det[filt_det["出荷日"] == sel_det_day].copy()
            if sel_fc != "（すべて）":
                filt_det = filt_det[filt_det["フルフィルメントセンター"] == sel_fc].copy()
            if sel_car != "（すべて）":
                filt_det = filt_det[filt_det["配送業者"] == sel_car].copy()

            disp_cols = [
                "出荷日時(JST)", "Amazon注文番号", "SKU", "社内商品名", "出荷数量",
                "商品金額", "配送料", "フルフィルメントセンター",
                "配送業者", "追跡番号", "お届け予定日", "出荷ID",
            ]
            filt_det_disp = filt_det[[c for c in disp_cols if c in filt_det.columns]].rename(
                columns={"商品金額": "商品金額(税込)"}
            ).reset_index(drop=True)

            dc1, dc2, dc3, dc4 = st.columns([2.2, 1.0, 1.0, 1.0])
            with dc1:
                st.caption(
                    f"該当明細: **{len(filt_det_disp):,} 件** ／ "
                    f"出荷数量計: **{int(filt_det_disp['出荷数量'].sum()):,} 個** ／ "
                    f"商品金額計(税込): **¥{int(filt_det_disp['商品金額(税込)'].sum()):,}**"
                )
            with dc2:
                max_rows_lbl = st.selectbox(
                    "表示件数上限",
                    ["最新300件", "最新1,000件", "全件表示"],
                    index=0,
                    label_visibility="collapsed",
                    key="fba_det_limit_sel",
                )
            with dc3:
                st.download_button(
                    "📥 明細をExcel保存",
                    data=generate_excel_bytes(filt_det_disp, f"FBA出荷明細_{sel_fba_ym}"),
                    file_name=f"FBA出荷明細_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_fba_det_xlsx",
                )
            with dc4:
                st.download_button(
                    "📥 明細をCSV保存",
                    data=filt_det_disp.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"FBA出荷明細_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="dl_fba_det_csv",
                )

            if max_rows_lbl == "最新300件":
                show_det_df = filt_det_disp.head(300)
            elif max_rows_lbl == "最新1,000件":
                show_det_df = filt_det_disp.head(1000)
            else:
                show_det_df = filt_det_disp

            if len(filt_det_disp) > len(show_det_df):
                st.caption(f"※高速表示のため先頭 {len(show_det_df):,} 件を表示中（Excel/CSV保存には全 {len(filt_det_disp):,} 件が出力されます）。")

            render_universal_table(show_det_df, max_h=560)

    # ---------- Tab 3: 日別・倉庫別・配送業者別 推移 ----------
    else:
        if fba_detail_df.empty:
            st.info("日別・倉庫別の集計にはFBA出荷明細CSVが必要です。")
        else:
            daily_agg = (
                fba_detail_df[fba_detail_df["出荷日"].astype(str).str.strip().ne("")]
                .groupby("出荷日", as_index=False)
                .agg(
                    注文数=("Amazon注文番号", "nunique"),
                    明細件数=("Amazon注文番号", "count"),
                    出荷数量=("出荷数量", "sum"),
                    **{"商品金額合計(税込)": ("商品金額", "sum")},
                )
                .sort_values("出荷日", ascending=True)
                .reset_index(drop=True)
            )
            if not daily_agg.empty:
                st.markdown("##### 📅 日別 FBA出荷数量推移")
                st.bar_chart(daily_agg.set_index("出荷日")[["出荷数量"]], height=260, use_container_width=True)

                td1, td2 = st.columns([3.5, 1.3])
                with td1:
                    st.caption(f"集計日数: **{len(daily_agg)} 日** ／ 1日平均出荷数: **{daily_agg['出荷数量'].mean():.1f} 個**")
                with td2:
                    st.download_button(
                        "📥 日別推移をExcel保存",
                        data=generate_excel_bytes(daily_agg.iloc[::-1].reset_index(drop=True), f"FBA日別推移_{sel_fba_ym}"),
                        file_name=f"FBA日別推移_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_fba_daily_xlsx",
                    )
                render_universal_table(daily_agg.iloc[::-1].reset_index(drop=True), max_h=340)

            st.markdown("---")
            tc1, tc2 = st.columns(2)
            tot_q_tr = max(1, int(fba_detail_df["出荷数量"].sum()))

            with tc1:
                st.markdown("##### 🏭 フルフィルメントセンター（倉庫）別")
                fc_agg = (
                    fba_detail_df.assign(
                        フルフィルメントセンター=fba_detail_df["フルフィルメントセンター"].replace("", "（不明）")
                    )
                    .groupby("フルフィルメントセンター", as_index=False)
                    .agg(
                        出荷件数=("Amazon注文番号", "count"),
                        出荷数量合計=("出荷数量", "sum"),
                        **{"商品金額合計(税込)": ("商品金額", "sum")},
                    )
                    .sort_values("出荷数量合計", ascending=False)
                    .reset_index(drop=True)
                )
                fc_agg["構成比"] = fc_agg["出荷数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                render_universal_table(fc_agg[["フルフィルメントセンター", "出荷件数", "出荷数量合計", "構成比", "商品金額合計(税込)"]], max_h=360)

            with tc2:
                st.markdown("##### 🚛 配送業者別")
                car_agg = (
                    fba_detail_df.assign(
                        配送業者=fba_detail_df["配送業者"].replace("", "（不明）")
                    )
                    .groupby("配送業者", as_index=False)
                    .agg(
                        出荷件数=("Amazon注文番号", "count"),
                        出荷数量合計=("出荷数量", "sum"),
                        **{"商品金額合計(税込)": ("商品金額", "sum")},
                    )
                    .sort_values("出荷数量合計", ascending=False)
                    .reset_index(drop=True)
                )
                car_agg["構成比"] = car_agg["出荷数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                render_universal_table(car_agg[["配送業者", "出荷件数", "出荷数量合計", "構成比", "商品金額合計(税込)"]], max_h=360)

    st.stop()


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
