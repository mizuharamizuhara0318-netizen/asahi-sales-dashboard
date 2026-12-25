# -*- coding: utf-8 -*-
"""
外出先スマホ「5秒即答 在庫チャット」専用即答カードUI
- スクロールゼロの1画面凝縮レイアウト（PC / モバイル両対応）
- 大口4段階判定（確信度C時は🟢即納OK強制ロック）
- 青山／名古屋別の即納在庫・未検品・確保（誰の確保か折りたたみ）・次回入荷日＆個数・計算根拠1行
- 画面をゴチャつかせない4気配り：
  1. 色違い・同シリーズ1タップ切替
  2. 不足／処分品時のみ自動「分納提案＆即納代替品」表示
  3. 社名付き質問時の「御社確定単価＆JAN即答＋1タップ見積転送」
  4. 1タップ返信文（社外秘マスク済み）＆社内確保依頼メモコピー
"""
import html as _html
import math
import numbers
import os
import re
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from core.inventory_calc import (
    build_stock_quick_reply_and_internal_memo,
    compute_pseudo_rt_sku_stock,
    detect_yayoi_b2b_overlaps,
    detect_yayoi_smaregi_kakuho_overlaps,
    find_instock_alternative_skus,
    find_same_series_skus,
    format_smaregi_dept_breakdown_text,
    split_kakuho_breakdown_for_sku,
)
from core.normalizers import clean_code_str, clean_num


_STOCK_HERO_COMP_FUNC = None
_STOCK_INV_TBL_COMP_FUNC = None

_STOCK_INV_TBL_COMP_HTML = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body { margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Hiragino Kaku Gothic ProN', 'Yu Gothic', sans-serif; font-size: 13px; background: transparent; }
  .tbl-wrap { overflow: auto; border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff; }
  table { width: 100%; border-collapse: collapse; }
  th { border: 1px solid #cbd5e1; padding: 8px 10px; background: #f1f5f9; white-space: nowrap; position: sticky; top: 0; z-index: 1; color: #0f172a; }
  td { border: 1px solid #e2e8f0; padding: 6px 10px; font-variant-numeric: tabular-nums; white-space: nowrap; color: #0f172a; }
  tr:hover { background: #eff6ff !important; }
  .kakuho-cell-link {
    color: #dc2626;
    font-weight: 800;
    text-decoration: underline;
    text-underline-offset: 2px;
    cursor: pointer;
    background: #fef2f2;
    padding: 2px 8px;
    border-radius: 4px;
    border: 1px solid #fca5a5;
    display: inline-block;
  }
  .kakuho-cell-link:hover {
    background: #fee2e2;
    color: #991b1b;
    border-color: #f87171;
  }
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
  if (!event.data || event.data.type !== "streamlit:render") return;
  var args = event.data.args || {};
  var root = document.getElementById("root");
  root.innerHTML = args.table_html || "";
  var links = root.querySelectorAll(".kakuho-cell-link");
  links.forEach(function(el) {
    el.addEventListener("click", function() {
      var s_code = this.getAttribute("data-sku") || "";
      var s_qty = parseInt(this.getAttribute("data-qty") || "0", 10) || 0;
      sendValue({sku: s_code, qty: s_qty, action: "kakuho", ts: Date.now()});
    });
  });
  setFrameHeight(args.height || 360);
});
init();
</script>
</body>
</html>"""

_STOCK_HERO_COMP_HTML = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0;
    font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, 'Hiragino Kaku Gothic ProN', 'Yu Gothic', sans-serif;
    background: transparent;
    overflow: hidden;
  }
  #root { padding: 3px 2px 4px 2px; }
  .kakuho-click-box {
    cursor: pointer;
    transition: background-color 0.15s ease, box-shadow 0.15s ease, transform 0.1s ease;
  }
  .kakuho-click-box:hover {
    background: #fee2e2 !important;
    box-shadow: 0 2px 8px rgba(220, 38, 38, 0.22);
    transform: translateY(-1px);
  }
  .kakuho-click-num {
    text-decoration: underline;
    text-underline-offset: 3px;
  }
  .stk-grid-4 {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-top: 11px;
  }
  .stk-grid-4 > .stk-box {
    flex: 1;
    min-width: 130px;
  }
  .stk-grid-2 {
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-top: 8px;
  }
  .stk-mob .stk-card-outer {
    padding: 10px 11px !important;
    border-radius: 10px !important;
  }
  .stk-mob .stk-sku-title {
    font-size: 16px !important;
  }
  .stk-mob .stk-prod-name {
    font-size: 12.5px !important;
    margin-left: 4px !important;
  }
  .stk-mob .stk-status-pill {
    font-size: 13px !important;
    padding: 4px 10px !important;
  }
  .stk-mob .stk-grid-4 {
    display: grid !important;
    grid-template-columns: 1fr 1fr !important;
    gap: 6px !important;
    margin-top: 8px !important;
  }
  .stk-mob .stk-grid-4 > .stk-box {
    min-width: 0 !important;
    padding: 7px 8px !important;
  }
  .stk-mob .stk-box-num {
    font-size: 18px !important;
  }
  .stk-mob .stk-box-lbl,
  .stk-mob .stk-box-sub {
    font-size: 10.5px !important;
    line-height: 1.3 !important;
  }
  .stk-mob .stk-grid-2 {
    display: grid !important;
    grid-template-columns: 1fr !important;
    gap: 6px !important;
    margin-top: 6px !important;
  }
  .stk-mob .stk-free-box,
  .stk-mob .stk-inc-box {
    min-width: 0 !important;
    padding: 8px 10px !important;
  }
  .stk-mob .stk-free-num {
    font-size: 21px !important;
  }
  .stk-mob .stk-inc-num {
    font-size: 19px !important;
  }
  @media (max-width: 480px) {
    .stk-card-outer { padding: 10px 11px !important; border-radius: 10px !important; }
    .stk-sku-title { font-size: 16px !important; }
    .stk-prod-name { font-size: 12.5px !important; }
    .stk-status-pill { font-size: 13px !important; padding: 4px 10px !important; }
    .stk-grid-4 { display: grid !important; grid-template-columns: 1fr 1fr !important; gap: 6px !important; margin-top: 8px !important; }
    .stk-grid-4 > .stk-box { min-width: 0 !important; padding: 7px 8px !important; }
    .stk-box-num { font-size: 18px !important; }
    .stk-box-lbl, .stk-box-sub { font-size: 10.5px !important; line-height: 1.3 !important; }
    .stk-grid-2 { display: grid !important; grid-template-columns: 1fr !important; gap: 6px !important; margin-top: 6px !important; }
    .stk-free-box, .stk-inc-box { min-width: 0 !important; padding: 8px 10px !important; }
    .stk-free-num { font-size: 21px !important; }
    .stk-inc-num { font-size: 19px !important; }
  }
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

var _ro = null;
function syncHeight() {
  var root = document.getElementById("root");
  if (!root) return;
  var h = Math.ceil(root.getBoundingClientRect().height) + 6;
  if (h < 120) h = 120;
  setFrameHeight(h);
}

window.addEventListener("message", function(event) {
  if (!event.data || event.data.type !== "streamlit:render") return;
  var args = event.data.args || {};
  var root = document.getElementById("root");
  root.innerHTML = args.card_html || "";
  var triggers = root.querySelectorAll(".kakuho-click-box");
  triggers.forEach(function(el) {
    el.addEventListener("click", function() {
      var s_code = this.getAttribute("data-sku") || "";
      sendValue({sku: s_code, action: "kakuho", ts: Date.now()});
    });
  });
  if (typeof ResizeObserver !== "undefined") {
    if (_ro) { _ro.disconnect(); }
    _ro = new ResizeObserver(function() { syncHeight(); });
    _ro.observe(root);
  }
  requestAnimationFrame(syncHeight);
  setTimeout(syncHeight, 60);
});
init();
</script>
</body>
</html>"""


def _get_stock_hero_component():
    """在庫即答カード用のクリック対応カスタムコンポーネントを遅延初期化する"""
    global _STOCK_HERO_COMP_FUNC
    if _STOCK_HERO_COMP_FUNC is not None:
        return _STOCK_HERO_COMP_FUNC
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    comp_dir = os.path.join(base_dir, "_stock_hero_card_comp_v1")
    os.makedirs(comp_dir, exist_ok=True)
    comp_html_path = os.path.join(comp_dir, "index.html")
    need_write = True
    if os.path.exists(comp_html_path):
        try:
            with open(comp_html_path, "r", encoding="utf-8") as fp:
                if fp.read() == _STOCK_HERO_COMP_HTML:
                    need_write = False
        except Exception:
            pass
    if need_write:
        with open(comp_html_path, "w", encoding="utf-8") as fp:
            fp.write(_STOCK_HERO_COMP_HTML)
    _STOCK_HERO_COMP_FUNC = components.declare_component("stock_hero_card_comp_v1", path=comp_dir)
    return _STOCK_HERO_COMP_FUNC


def _get_stock_inv_table_component():
    """在庫・発注検討一覧表用の弥生確保クリック対応コンポーネントを遅延初期化する"""
    global _STOCK_INV_TBL_COMP_FUNC
    if _STOCK_INV_TBL_COMP_FUNC is not None:
        return _STOCK_INV_TBL_COMP_FUNC
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    comp_dir = os.path.join(base_dir, "_stock_inv_table_comp_v1")
    os.makedirs(comp_dir, exist_ok=True)
    comp_html_path = os.path.join(comp_dir, "index.html")
    need_write = True
    if os.path.exists(comp_html_path):
        try:
            with open(comp_html_path, "r", encoding="utf-8") as fp:
                if fp.read() == _STOCK_INV_TBL_COMP_HTML:
                    need_write = False
        except Exception:
            pass
    if need_write:
        with open(comp_html_path, "w", encoding="utf-8") as fp:
            fp.write(_STOCK_INV_TBL_COMP_HTML)
    _STOCK_INV_TBL_COMP_FUNC = components.declare_component("stock_inv_table_comp_v1", path=comp_dir)
    return _STOCK_INV_TBL_COMP_FUNC


def _shorten_kakuho_prod_name(raw_name, sku_code="", jan_title_dict=None):
    """確保明細の商品名を短い統一表記（例: マグネット式 置き配プレート...）へ整形する純粋ヘルパー"""
    sk = clean_code_str(sku_code)
    if sk and isinstance(jan_title_dict, dict):
        jt = str(jan_title_dict.get(sk, "") or "").strip()
        if jt and jt.lower() not in ("nan", "none"):
            s_jt = jt.split("】", 1)[-1].strip() if "】" in jt else jt
            s_jt = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', s_jt).strip()
            if s_jt:
                return s_jt
    if raw_name is None or (isinstance(raw_name, float) and pd.isna(raw_name)):
        return ""
    s = str(raw_name).strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    if "】" in s:
        s = s.split("】", 1)[-1].strip()
    s = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', s).strip()
    return s


def _format_kakuho_warehouse_short(val):
    """POP表示用に倉庫名を簡潔表記へ変換する（データ本体は変更せず表示のみ整形）"""
    s = str(val or "").strip()
    if "スマレジ" in s:
        if "1課" in s or "１課" in s:
            return "スマレジ（1課）"
        if "2課" in s or "２課" in s:
            return "スマレジ（2課）"
        return "スマレジ"
    return s


def format_kakuho_kubun_label(val):
    """確保明細の倉庫名から区分（弥生／スマレジ）ラベルを生成する純粋関数"""
    s = str(val or "").strip()
    if "スマレジ" in s:
        if "1課" in s or "１課" in s:
            return "スマレジ(1課)"
        if "2課" in s or "２課" in s:
            return "スマレジ(2課)"
        return "スマレジ"
    return "弥生"


def build_single_sku_kakuho_display_df(active_kakuho_df):
    """
    単一品番の確保明細モーダル用：商品コード・商品名を省き、
    『得意先名・確保残数・担当者・区分・受注日』の5列順へ整形する純粋関数。
    """
    out_cols = ["得意先名", "確保残数", "担当者", "区分", "受注日"]
    if active_kakuho_df is None or active_kakuho_df.empty:
        return pd.DataFrame(columns=out_cols)
    rows = []
    for _, r in active_kakuho_df.iterrows():
        wh_raw = r.get("倉庫", r.get("倉庫名", ""))
        qty_v = int(clean_num(r.get("確保残数", r.get("数量", 0))))
        rows.append({
            "得意先名": str(r.get("得意先名", "") or "").strip(),
            "確保残数": qty_v,
            "担当者": str(r.get("担当者", r.get("担当者名", "")) or "").strip(),
            "区分": format_kakuho_kubun_label(wh_raw),
            "受注日": str(r.get("受注日", "") or "").strip(),
        })
    return pd.DataFrame(rows, columns=out_cols)


def _build_mobile_kakuho_cards_html(disp_df, raw_df=None):
    """幅375pxのiPhone向け：横スクロールなしで1件2行で見やすく表示する確保明細カードHTML"""
    if disp_df is None or disp_df.empty:
        return ""
    notes_list = []
    if raw_df is not None and not raw_df.empty and "備考" in raw_df.columns:
        notes_list = [str(v or "").strip() for v in raw_df["備考"].tolist()]
    cards = []
    for idx, (_, r) in enumerate(disp_df.iterrows()):
        cust = _esc_1line(r.get("得意先名", "") or "-")
        qty_v = int(clean_num(r.get("確保残数", 0)))
        staff = _esc_1line(r.get("担当者", "") or "-")
        kubun = str(r.get("区分", "") or "弥生")
        ord_dt = _esc_1line(r.get("受注日", "") or "-")
        is_sm = "スマレジ" in kubun
        kb_bg = "#fff7ed" if is_sm else "#eff6ff"
        kb_bd = "#fdba74" if is_sm else "#93c5fd"
        kb_tx = "#c2410c" if is_sm else "#1d4ed8"
        note_s = _esc_1line(notes_list[idx]) if idx < len(notes_list) else ""
        note_html = (
            f"<div style='font-size:11px; color:#64748b; margin-top:3px; word-break:break-word;'>📝 {note_s[:60]}</div>"
            if note_s else ""
        )
        cards.append(
            f"<div style='background:#ffffff; border:1px solid #cbd5e1; border-radius:8px; padding:8px 10px; margin-bottom:6px;'>"
            f"<div style='display:flex; justify-content:space-between; align-items:center; gap:8px;'>"
            f"<div style='font-size:13.5px; font-weight:800; color:#0f172a; min-width:0; word-break:break-word;'>{cust}</div>"
            f"<div style='font-size:15px; font-weight:900; color:#dc2626; white-space:nowrap;'>{qty_v:,} 個</div>"
            f"</div>"
            f"<div style='display:flex; flex-wrap:wrap; align-items:center; gap:6px; margin-top:4px; font-size:11.5px; color:#334155;'>"
            f"<span style='background:{kb_bg}; border:1px solid {kb_bd}; color:{kb_tx}; font-weight:800; padding:1px 7px; border-radius:999px; font-size:11px;'>{_esc_1line(kubun)}</span>"
            f"<span>👤 {staff}</span>"
            f"<span>📅 {ord_dt}</span>"
            f"</div>"
            f"{note_html}"
            f"</div>"
        )
    return f"<div style='max-height:420px; overflow-y:auto; padding-right:2px;'>{''.join(cards)}</div>"


def _build_compact_kakuho_table_html(df_k, max_h=440):
    """在庫確保明細POP用：横スクロールなしで1ページに全項目が収まる見やすいHTMLテーブルを生成する"""
    if df_k is None or df_k.empty:
        return ""
    cols = list(df_k.columns)
    nowrap_cols = {"商品コード", "受注日", "受注番号", "担当者", "倉庫", "区分", "確保残数", "納入期日"}
    right_cols = {"確保残数"}
    center_cols = {"受注日", "受注番号", "担当者", "倉庫", "区分", "納入期日"}

    th_cells = []
    for c in cols:
        align = "right" if c in right_cols else ("center" if c in center_cols else "left")
        th_cells.append(
            f"<th style='border:1px solid #cbd5e1; padding:6px 7px; background:#f1f5f9; "
            f"color:#0f172a; text-align:{align}; white-space:nowrap; font-size:12.5px; font-weight:800; "
            f"position:sticky; top:0; z-index:1;'>{_esc_1line(c)}</th>"
        )

    tr_rows = []
    for idx, (_, row) in enumerate(df_k.iterrows()):
        bg = "#ffffff" if idx % 2 == 0 else "#f8fafc"
        td_cells = []
        for c in cols:
            v = row.get(c, "")
            if v is None or (isinstance(v, float) and pd.isna(v)):
                v_str = ""
            elif c == "確保残数":
                try:
                    v_str = f"{int(round(float(v))):,}"
                except Exception:
                    v_str = str(v).strip()
            elif c == "倉庫":
                v_str = _format_kakuho_warehouse_short(v)
            else:
                v_str = str(v).strip()
            align = "right" if c in right_cols else ("center" if c in center_cols else "left")
            ws_css = "white-space:nowrap;" if c in nowrap_cols else "white-space:normal; word-break:break-word;"
            if c == "確保残数":
                extra = "color:#dc2626; font-size:15px; font-weight:900; padding:6px 9px;"
            elif c in ("受注日", "受注番号", "納入期日"):
                extra = "color:#0f172a; font-size:13px; font-weight:600;"
            else:
                extra = "color:#0f172a; font-size:12.5px;"
            width_hint = ""
            if c == "商品名":
                width_hint = "min-width:140px; max-width:240px;"
            elif c == "得意先名":
                width_hint = "min-width:110px; max-width:185px;"
            elif c == "備考":
                width_hint = "min-width:60px; max-width:180px;"
            td_cells.append(
                f"<td style='border:1px solid #e2e8f0; padding:6px 7px; text-align:{align}; "
                f"line-height:1.4; font-variant-numeric:tabular-nums; "
                f"{ws_css} {width_hint} {extra}'>{_esc_1line(v_str)}</td>"
            )
        tr_rows.append(f"<tr style='background:{bg};'>{''.join(td_cells)}</tr>")

    return (
        f"<div style='width:100%; max-height:{int(max_h)}px; overflow-y:auto; overflow-x:hidden; "
        f"border:1px solid #cbd5e1; border-radius:6px; background:#ffffff;'>"
        f"<table style='width:100%; border-collapse:collapse; table-layout:auto;'>"
        f"<thead><tr>{''.join(th_cells)}</tr></thead>"
        f"<tbody>{''.join(tr_rows)}</tbody>"
        f"</table></div>"
    )


def _extract_yayoi_kakuho_df(yayoi_kakuho_df, target_skus, jan_title_dict=None):
    """指定SKU群の弥生・在庫確保明細DataFrameを整形抽出する純粋ヘルパー"""
    kakuho_cols_with_sku = ["商品コード", "商品名", "受注日", "受注番号", "得意先名", "担当者", "倉庫", "確保残数", "納入期日", "備考"]
    clean_targets = [clean_code_str(s) for s in (target_skus or []) if clean_code_str(s)]
    if not clean_targets or yayoi_kakuho_df is None or yayoi_kakuho_df.empty or "商品コード" not in yayoi_kakuho_df.columns:
        return pd.DataFrame(columns=kakuho_cols_with_sku)
    sub_k_raw = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str).isin(clean_targets)].copy()
    if sub_k_raw.empty:
        return pd.DataFrame(columns=kakuho_cols_with_sku)

    def _safe_kakuho_name(r):
        return _shorten_kakuho_prod_name(
            r.get("商品名", ""),
            sku_code=r.get("商品コード", ""),
            jan_title_dict=jan_title_dict,
        )

    sub_k_raw["商品名"] = sub_k_raw.apply(_safe_kakuho_name, axis=1)
    sort_cols = [c for c in ("商品コード", "受注日", "受注番号") if c in sub_k_raw.columns]
    sort_asc = [True if c == "商品コード" else False for c in sort_cols]
    if sort_cols:
        sub_k_df = sub_k_raw.sort_values(by=sort_cols, ascending=sort_asc).reset_index(drop=True)
    else:
        sub_k_df = sub_k_raw.reset_index(drop=True)
    return sub_k_df[[c for c in kakuho_cols_with_sku if c in sub_k_df.columns]]


@st.dialog("🔒 在庫確保明細", width="large")
def _show_yayoi_kakuho_popup(sku_code, prod_name, active_kakuho_df, total_kakuho_qty, all_kakuho_df=None, all_skus=None, render_universal_table_fn=None, is_mobile_view=False):
    st.markdown(
        "<style>"
        "div[data-testid='stDialog'] div[role='dialog'] { width: min(1180px, 96vw) !important; max-width: min(1180px, 96vw) !important; }"
        "</style>",
        unsafe_allow_html=True,
    )
    _brk_p = split_kakuho_breakdown_for_sku(active_kakuho_df, sku_code, total_kakuho_qty=total_kakuho_qty)
    _dept_p = format_smaregi_dept_breakdown_text(_brk_p, compact=is_mobile_view)
    _dept_p_sfx = f"［{_dept_p}］" if _dept_p else ""
    _brk_txt = (
        f"（弥生:{_brk_p['yayoi_only_qty']:,} ／ スマレジ:{_brk_p['smaregi_qty']:,}{_dept_p_sfx}）"
        if _brk_p["smaregi_qty"] > 0
        else ""
    )
    short_hdr_name = _shorten_kakuho_prod_name(prod_name, sku_code=sku_code)
    _hdr_pad = "9px 11px" if is_mobile_view else "12px 16px"
    _hdr_f1 = "14px" if is_mobile_view else "16.5px"
    _hdr_f2 = "13.5px" if is_mobile_view else "16px"
    _hdr_num = "15px" if is_mobile_view else "17px"
    st.markdown(
        f"<div style='background:#fef2f2; border:1px solid #fecaca; border-radius:8px; padding:{_hdr_pad}; margin-bottom:8px;'>"
        f"<div style='font-size:{_hdr_f1}; font-weight:900; color:#991b1b; line-height:1.35; word-break:break-word;'>📦 {_esc_1line(sku_code)}　{_esc_1line(short_hdr_name)}</div>"
        f"<div style='font-size:{_hdr_f2}; font-weight:700; color:#7f1d1d; margin-top:4px; line-height:1.45;'>確保計：<b style='font-size:{_hdr_num}; color:#b91c1c;'>{int(total_kakuho_qty):,} 個</b>{_brk_txt} ｜ <b>{len(active_kakuho_df):,} 件</b></div>"
        f"</div>",
        unsafe_allow_html=True,
    )
    if _brk_p["stale_count"] > 0:
        _st_txt = " ／ ".join(f"{x['得意先名']}({x['数量']:,}個・{x['理由']})" for x in _brk_p["stale_items"][:5])
        st.warning(f"⏰ **長期確保・期日超過注意（スマレジ在庫確保）**：{_st_txt}。出荷済みやキャンセルの戻し忘れがないかご確認ください。")
    if active_kakuho_df is not None and not active_kakuho_df.empty:
        single_disp_df = build_single_sku_kakuho_display_df(active_kakuho_df)
        if is_mobile_view:
            st.markdown(_build_mobile_kakuho_cards_html(single_disp_df, raw_df=active_kakuho_df), unsafe_allow_html=True)
        else:
            st.markdown(_build_compact_kakuho_table_html(single_disp_df, max_h=420), unsafe_allow_html=True)
    else:
        st.info(f"現在 **{sku_code}** の在庫確保明細（弥生・スマレジ）はありません。")

    if (
        all_skus and len(all_skus) > 1
        and all_kakuho_df is not None and not all_kakuho_df.empty
        and len(all_kakuho_df) > len(active_kakuho_df)
    ):
        with st.expander(f"📋 ヒットした全{len(all_skus)}品番の在庫確保明細をまとめて表示（全{len(all_kakuho_df):,}件）", expanded=False):
            st.markdown(_build_compact_kakuho_table_html(all_kakuho_df, max_h=340), unsafe_allow_html=True)


def _esc_1line(val):
    """HTMLブロック内での改行によるCommonMarkコードブロック化を完全防止"""
    s = re.sub(r'[\r\n]+', ' ', str(val or "")).strip()
    return _html.escape(s)


def render_instant_stock_chat_card(
    target_skus,
    *,
    req_qty=1,
    customer_name="",
    staff_name="",
    act_idx=0,
    all_skus=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    yayoi_kakuho_df=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    jan_master_dict=None,
    member_cust_sku_map=None,
    member_default_min_map=None,
    est_cust_rank_map=None,
    rank_price_master_map=None,
    rank_multipliers=None,
    norm_comp_fn=None,
    normalize_rank_fn=None,
    b2b_rt_summary=None,
    freshness_info=None,
    render_universal_table_fn=None,
    is_mobile_view=False,
    client_safe_mode=False,
):
    """
    指定SKU群（1品番〜複数品番）の「5秒即答 在庫チャットカード」を描画する。
    """
    skus = list(dict.fromkeys(
        clean_code_str(s) for s in (target_skus or [])
        if clean_code_str(s) and clean_code_str(s) not in ("nan", "None")
    ))
    if not skus:
        return

    # 4ソース鮮度バー（最上段1行）
    fresh = freshness_info or {"grade": "B", "grade_label": "🟡 確信度B（通常）", "lock_immediate_ok": False, "summary_line": "", "reasons": []}
    f_bg = "#ecfdf5" if fresh["grade"] == "A" else ("#fffbeb" if fresh["grade"] == "B" else "#fef2f2")
    f_bd = "#6ee7b7" if fresh["grade"] == "A" else ("#fcd34d" if fresh["grade"] == "B" else "#fca5a5")
    f_tx = "#065f46" if fresh["grade"] == "A" else ("#92400e" if fresh["grade"] == "B" else "#991b1b")
    st.markdown(
        f"<div style='background:{f_bg}; border:1px solid {f_bd}; border-radius:8px; padding:6px 11px; "
        f"font-size:12px; color:{f_tx}; font-weight:700; margin-bottom:8px;'>"
        f"📡 {_esc_1line(fresh.get('summary_line') or fresh.get('grade_label', ''))}"
        f"</div>",
        unsafe_allow_html=True,
    )
    if fresh.get("grade") == "C" and fresh.get("reasons"):
        st.warning("⚠️ " + " ／ ".join(fresh["reasons"]) + "（誤回答防止のため「🟢即納OK」を自動ロックしています）")

    # 複数品番がヒットした場合：上部チップで即切替（モバイルは2列折り返しで縦積み・潰れ防止）
    sel_sk_key = f"_ai_stk_card_sku_{act_idx}"
    if st.session_state.get(sel_sk_key) not in skus:
        st.session_state[sel_sk_key] = skus[0]
    active_sk = st.session_state[sel_sk_key]

    if len(skus) > 1:
        top_sw = skus[:6]
        per_row = 2 if is_mobile_view else len(top_sw)
        for row_s in range(0, len(top_sw), per_row):
            chunk = top_sw[row_s:row_s + per_row]
            sw_cols = st.columns(len(chunk))
            for ci_s, s_opt in enumerate(chunk):
                si = row_s + ci_s
                with sw_cols[ci_s]:
                    is_cur = (s_opt == active_sk)
                    if st.button(
                        f"{'▶ ' if is_cur else '📦 '}{s_opt}",
                        key=f"ai_stk_sw_{act_idx}_{si}_{s_opt}",
                        type="primary" if is_cur else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state[sel_sk_key] = s_opt
                        st.rerun()

    info = compute_pseudo_rt_sku_stock(
        active_sk,
        req_qty=req_qty,
        logi_inv_map=logi_inv_map,
        yayoi_kakuho_map=yayoi_kakuho_map,
        hacchu_master_map=hacchu_master_map,
        jan_title_dict=jan_title_dict,
        b2b_rt_summary=b2b_rt_summary,
        freshness_info=fresh,
    )

    # 社名付き質問時の確定単価＆JAN解決
    unit_price = None
    price_basis = ""
    jan_cd = str((jan_master_dict or {}).get(active_sk, "") or "")
    if customer_name:
        lot_map = member_cust_sku_map or {}
        c_lot = int(clean_num(lot_map.get((customer_name, active_sk), 0)))
        if c_lot <= 0 and norm_comp_fn:
            cn = norm_comp_fn(customer_name)
            for (mc, ms), mp in lot_map.items():
                if ms == active_sk and norm_comp_fn(mc) == cn and clean_num(mp) > 0:
                    c_lot = int(clean_num(mp))
                    break
        if c_lot > 0 and c_lot != 99999:
            unit_price = c_lot
            price_basis = "ロット単価"
        else:
            c_rk = (est_cust_rank_map or {}).get(customer_name, "")
            if not c_rk and norm_comp_fn:
                cn = norm_comp_fn(customer_name)
                for ek, ev in (est_cust_rank_map or {}).items():
                    if norm_comp_fn(ek) == cn:
                        c_rk = ev
                        break
            if c_rk and normalize_rank_fn:
                rk_n = normalize_rank_fn(c_rk)
                rp = int(clean_num((rank_price_master_map or {}).get((active_sk, rk_n), 0)))
                if rp <= 0 and rank_multipliers and rk_n in rank_multipliers:
                    mp_min = int(clean_num((member_default_min_map or {}).get(active_sk, 0)))
                    if mp_min > 0:
                        rp = int(round(mp_min * rank_multipliers[rk_n]))
                if rp > 0 and rp != 99999:
                    unit_price = rp
                    price_basis = f"ランク({rk_n})"

    # ==========================================================
    # スクロールゼロ 専用在庫即答ヒーローカード（上段4箱独立 → 下段2箱［フリー在庫＆安全在庫／次回入荷予定］）
    # インデントゼロ結合＆改行無害化でコードブロック化を完全防止
    # ==========================================================
    disc_badge = (
        " <span style='background:#dc2626; color:#fff; padding:2px 7px; border-radius:4px; font-size:11px;'>処分品</span>"
        if info["is_discontinued"] else ""
    )
    req_txt = f"ご希望 {info['req_qty']:,}個 → " if info["req_qty"] > 1 else ""
    memo_suffix = f" ｜ 📝 {_esc_1line(str(info.get('decision_memo') or '')[:35])}" if info.get("decision_memo") else ""
    raw_b2b_lbl = str(info.get("b2b_shipped_label") or "B2B当日済")
    b2b_short_lbl = _esc_1line("当日済" if raw_b2b_lbl == "B2B当日済" else raw_b2b_lbl.replace("B2B", "").strip("()"))

    disp_free = int(info["rt_imm_free"])
    free_with_uninsp = int(info["after_uninsp"])
    logi_after_smaregi = int(info["avail_qty"]) - int(info["b2b_net_deduct"])
    tot_kakuho_disp = int(info["yayoi_res"]) + int(info.get("dashboard_res", 0) or 0)
    h_inf_cur = (hacchu_master_map or {}).get(active_sk, {})
    safety_stock = int(info.get("safety_stock", 0) or clean_num(h_inf_cur.get("safety_stock", 0)) or 0)
    # 安全在庫は「未検品を足した合計フリー在庫（free_with_uninsp）」から判定する
    safe_margin_qty = free_with_uninsp - safety_stock
    after_req_rem = free_with_uninsp - int(info["req_qty"])
    hits_safety_stock = (
        safety_stock > 0
        and free_with_uninsp >= int(info["req_qty"])
        and after_req_rem < safety_stock
    )
    is_below_safety = (safety_stock > 0 and free_with_uninsp < safety_stock)

    # 対策①：弥生確保 ⇄ スマレジ発送待ち（未出荷）のかぶり自動検知（安全側表示＋警告）
    ov_qty, ov_list = detect_yayoi_b2b_overlaps(
        yayoi_kakuho_df,
        active_sk,
        b2b_rt_summary=b2b_rt_summary,
        norm_comp_fn=norm_comp_fn,
    )
    # 移行期ガード：弥生確保 ⇄ スマレジ在庫確保フォルダの二重確保検知
    ov_kk_qty, ov_kk_list = detect_yayoi_smaregi_kakuho_overlaps(
        yayoi_kakuho_df,
        active_sk,
        norm_comp_fn=norm_comp_fn,
    )

    if safety_stock > 0:
        if is_below_safety:
            short_safe = safety_stock - free_with_uninsp
            safe_badge_html = (
                f'<span style="background:#fef2f2; color:#b91c1c; border:1px solid #fca5a5; '
                f'padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:800;">'
                f'🚨 安全在庫割れ注意（安全在庫 {safety_stock:,}個 に対し未検込み計 {free_with_uninsp:,}個：−{short_safe:,}個）</span>'
            )
        elif hits_safety_stock:
            safe_badge_html = (
                f'<span style="background:#fffbeb; color:#b45309; border:1px solid #fde68a; '
                f'padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:800;">'
                f'⚠️ {info["req_qty"]:,}個出荷で未検込み残{after_req_rem:,}個（安全在庫{safety_stock:,}個を下回ります）</span>'
            )
        else:
            safe_badge_html = (
                f'<span style="background:#ecfdf5; color:#047857; border:1px solid #a7f3d0; '
                f'padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:800;">'
                f'🛡️ 安全在庫 {safety_stock:,}個を確保（未検込み余裕枠 {safe_margin_qty:,}個）</span>'
            )
    else:
        safe_badge_html = '<span style="font-size:11px; color:#64748b;">🛡️ 安全在庫：設定なし</span>'

    logi_res_note = (
        f'（参考：ロジ区分13確保 {int(info["reserved_logi"]):,}個）'
        if int(info.get("reserved_logi", 0) or 0) > 0 else ""
    )
    free_num_color = "#dc2626" if is_below_safety else "#15803d"
    free_sub_color = "#b91c1c" if is_below_safety else "#166534"

    # 在庫確保明細を事前抽出（③在庫確保数の内訳表示＆クリックPOP表示に共通使用）
    sub_k_df = _extract_yayoi_kakuho_df(yayoi_kakuho_df, skus, jan_title_dict=jan_title_dict)
    active_k_df = _extract_yayoi_kakuho_df(yayoi_kakuho_df, [active_sk], jan_title_dict=jan_title_dict)
    kk_brk = split_kakuho_breakdown_for_sku(active_k_df, active_sk, total_kakuho_qty=tot_kakuho_disp)
    _sm_dept_cmp = format_smaregi_dept_breakdown_text(kk_brk, compact=True)
    if client_safe_mode:
        kakuho_box_title = "③ 🔒 在庫確保数"
        kakuho_sub_hint = "🕶️ 商談モード中（他社名非表示）"
        kakuho_formula_lbl = f"在庫確保 {tot_kakuho_disp:,}"
        kakuho_num_cls = ""
    elif kk_brk["smaregi_qty"] > 0:
        kakuho_box_title = "③ 🔒 在庫確保数"
        _sm_sub_d = f"({_sm_dept_cmp})" if _sm_dept_cmp else ""
        kakuho_sub_hint = f"弥生 {kk_brk['yayoi_only_qty']:,} / スマレジ {kk_brk['smaregi_qty']:,}{_sm_sub_d}（{len(active_k_df)}件・詳細）"
        kakuho_formula_lbl = f"在庫確保 {tot_kakuho_disp:,}（弥生{kk_brk['yayoi_only_qty']:,}+スマレジ{kk_brk['smaregi_qty']:,}{_sm_sub_d}）"
        kakuho_num_cls = "kakuho-click-num" if (tot_kakuho_disp > 0 or not active_k_df.empty) else ""
    else:
        kakuho_box_title = "③ 🔒 在庫確保数"
        kakuho_sub_hint = (
            f"🔍 クリックで誰の確保か表示（{len(active_k_df)}件）"
            if (tot_kakuho_disp > 0 or not active_k_df.empty)
            else "🔍 クリックで確保明細を確認（0件）"
        )
        kakuho_formula_lbl = f"在庫確保 {tot_kakuho_disp:,}"
        kakuho_num_cls = "kakuho-click-num" if (tot_kakuho_disp > 0 or not active_k_df.empty) else ""
    safe_attr_sku = _esc_1line(active_sk).replace('"', '&quot;')

    _mob_wrap_cls = "stk-mob" if is_mobile_view else ""
    hero_html = "".join([
        f'<div class="{_mob_wrap_cls}">',
        f'<div class="stk-card-outer" style="background:#ffffff; border:2px solid {info["status_color"]}; border-radius:12px; padding:14px 16px; margin-bottom:2px; box-shadow:0 2px 6px rgba(15,23,42,0.08);">',
        '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:6px;">',
        '<div>',
        f'<span class="stk-sku-title" style="font-size:18px; font-weight:900; color:#0f172a;">📦 {_esc_1line(info["sku"])}</span>',
        f'<span class="stk-prod-name" style="font-size:14px; font-weight:700; color:#334155; margin-left:6px;">{_esc_1line(info["name"])}</span>',
        disc_badge,
        f'<div style="font-size:11.5px; color:#64748b; margin-top:2px;">JAN: {_esc_1line(jan_cd or "-")} ｜ 倉庫: {_esc_1line(info["wh_str"])}{memo_suffix}</div>',
        '</div>',
        f'<div class="stk-status-pill" style="background:{info["status_color"]}; color:#ffffff; font-size:15px; font-weight:900; padding:6px 14px; border-radius:999px; max-width:100%; word-break:break-word;">{_esc_1line(req_txt + info["status_label"])}</div>',
        '</div>',
        '<div class="stk-grid-4">',
        '<div class="stk-box" style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:8px 10px;">',
        '<div class="stk-box-lbl" style="font-size:11px; color:#334155; font-weight:700;">① 🏭 ロジザード在庫</div>',
        f'<div class="stk-box-num" style="font-size:20px; font-weight:900; color:#0f172a;">{info["avail_qty"]:,} 個</div>',
        f'<div class="stk-box-sub" style="font-size:11px; color:#475569;">青山 {info["aoyama_avail"]:,} / 名古屋 {info["nagoya_avail"]:,}</div>',
        '</div>',
        '<div class="stk-box" style="background:#fff7ed; border:1px solid #fed7aa; border-radius:8px; padding:8px 10px;">',
        '<div class="stk-box-lbl" style="font-size:11px; color:#9a3412; font-weight:700;">② 🛒 スマレジ注文数</div>',
        f'<div class="stk-box-num" style="font-size:20px; font-weight:900; color:#ea580c;">{info["b2b_net_deduct"]:,} 個</div>',
        f'<div class="stk-box-sub" style="font-size:11px; color:#9a3412;">当日 {info.get("b2b_today_ordered", info["b2b_shipped_today"]):,} ・ 未出荷 {info.get("b2b_past_unshipped", info["b2b_unshipped"]):,}</div>',
        '</div>',
        f'<div class="stk-box kakuho-click-box" data-sku="{safe_attr_sku}" title="クリックして在庫確保明細（弥生・スマレジ｜誰の確保か）をポップアップ表示" style="background:#fef2f2; border:1.5px solid #fca5a5; border-radius:8px; padding:8px 10px;">',
        f'<div class="stk-box-lbl" style="font-size:11px; color:#991b1b; font-weight:700;">{kakuho_box_title}</div>',
        f'<div class="stk-box-num {kakuho_num_cls}" style="font-size:20px; font-weight:900; color:#dc2626;">{tot_kakuho_disp:,} 個</div>',
        f'<div class="stk-box-sub" style="font-size:11px; color:#991b1b; font-weight:700;">{kakuho_sub_hint}</div>',
        '</div>',
        '<div class="stk-box" style="background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:8px 10px;">',
        '<div class="stk-box-lbl" style="font-size:11px; color:#92400e; font-weight:700;">④ 🔍 未検品在庫</div>',
        f'<div class="stk-box-num" style="font-size:20px; font-weight:900; color:#b45309;">{info["uninspected_qty"]:,} 個</div>',
        '<div class="stk-box-sub" style="font-size:11px; color:#92400e;">検品完了で出荷可能へ</div>',
        '</div>',
        '</div>',
        '<div class="stk-grid-2">',
        '<div class="stk-free-box" style="flex:1.5; min-width:240px; background:#f0fdf4; border:2px solid #86efac; border-radius:8px; padding:9px 12px;">',
        '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:6px;">',
        '<span style="font-size:11.5px; color:#166534; font-weight:800;">✅ フリー在庫数（今すぐ出荷できる目安）</span>',
        safe_badge_html,
        '</div>',
        '<div style="display:flex; flex-wrap:wrap; align-items:baseline; gap:10px; margin-top:3px;">',
        f'<span class="stk-free-num" style="font-size:24px; font-weight:900; color:{free_num_color};">{disp_free:,} 個</span>',
        f'<span style="font-size:12px; color:{free_sub_color}; font-weight:700;">（未検品込みフリー：{free_with_uninsp:,} 個）</span>',
        '</div>',
        f'<div style="font-size:11px; color:#15803d; margin-top:3px; word-break:break-word;">📐 ロジザード {info["avail_qty"]:,} − スマレジ注文 {info["b2b_net_deduct"]:,}（＝実動残 {logi_after_smaregi:,}） − {kakuho_formula_lbl} ＝ <b>{disp_free:,}個</b>{logi_res_note}</div>',
        '</div>',
        '<div class="stk-inc-box" style="flex:1; min-width:180px; background:#eff6ff; border:1px solid #bfdbfe; border-radius:8px; padding:9px 12px;">',
        '<div style="font-size:11.5px; color:#1e40af; font-weight:800;">🚢 次回入荷予定</div>',
        f'<div class="stk-inc-num" style="font-size:22px; font-weight:900; color:#1d4ed8; margin-top:2px;">{info["incoming_qty"]:,} 個</div>',
        f'<div style="font-size:11px; color:#1e40af; margin-top:3px;">予定日：<b>{_esc_1line(info["incoming_date"] or "未定")}</b> ｜ 入荷込み計：{info["after_inc"]:,}個</div>',
        '</div>',
        '</div>',
        '</div>',
        '</div>',
    ])

    _hero_comp = _get_stock_hero_component()
    _card_click = _hero_comp(card_html=hero_html, key=f"ai_stk_hero_card_{act_idx}_{active_sk}")
    if isinstance(_card_click, dict) and _card_click.get("action") == "kakuho":
        _click_ts = _card_click.get("ts")
        if _click_ts and st.session_state.get("_last_stk_card_kakuho_ts") != _click_ts:
            st.session_state["_last_stk_card_kakuho_ts"] = _click_ts
            if client_safe_mode:
                st.info("🕶️ 商談モードONのため、他社名を含む在庫確保明細は非表示にしています。")
            else:
                _show_yayoi_kakuho_popup(
                    active_sk,
                    info["name"],
                    active_k_df,
                    tot_kakuho_disp,
                    all_kakuho_df=sub_k_df,
                    all_skus=skus,
                    render_universal_table_fn=render_universal_table_fn,
                    is_mobile_view=is_mobile_view,
                )

    # 対策①：弥生確保 ⇄ スマレジ発送待ち かぶり注意警告（安全側表示 ※商談モード時は他社名保護のため非表示）
    if (not client_safe_mode) and ov_qty > 0:
        ov_summary = " ／ ".join(
            f"{x['得意先名']}（弥生確保 {x['弥生確保']:,}個 ⇄ スマレジ発送待ち {x['スマレジ発送待ち']:,}個）"
            for x in ov_list
        )
        st.warning(
            f"⚠️ **重複注意（対策①・安全側表示中）**：{ov_summary} が弥生確保とスマレジ発送待ちの両方にあります。"
            f"同一案件なら二重引きのため、実質フリー在庫は **＋{ov_qty:,}個（計 {disp_free + ov_qty:,}個）** です。"
        )

    # 移行期ガード：弥生確保 ⇄ スマレジ在庫確保フォルダ 二重確保警告（※商談モード時は非表示）
    if (not client_safe_mode) and ov_kk_qty > 0:
        ov_kk_summary = " ／ ".join(
            f"{x['得意先名']}（弥生確保 {x['弥生確保']:,}個 ⇄ スマレジ在庫確保 {x['スマレジ在庫確保']:,}個）"
            for x in ov_kk_list
        )
        st.warning(
            f"⚠️ **二重確保注意（弥生 ⇄ スマレジ在庫確保）**：{ov_kk_summary} が弥生確保とスマレジ在庫確保フォルダの両方に入っています。"
            f"同一案件なら二重引きのため、実質フリー在庫は **＋{ov_kk_qty:,}個（計 {disp_free + ov_kk_qty:,}個）** です。"
        )

    # 長期放置・期日超過のスマレジ在庫確保アラート（※商談モード時は非表示）
    if (not client_safe_mode) and kk_brk["stale_count"] > 0:
        _st_summary = " ／ ".join(
            f"{x['得意先名']}（{x['数量']:,}個・{x['理由']}）" for x in kk_brk["stale_items"][:4]
        )
        st.info(
            f"⏰ **長期確保注意（スマレジ在庫確保フォルダ）**：{_st_summary}。"
            f"出荷済やキャンセルの戻し忘れがないか、上の「③在庫確保数」をクリックして明細をご確認ください。"
        )

    # 安全在庫割れ・出荷後割れアラート（未検品込みフリー在庫で判定）
    if is_below_safety:
        st.error(
            f"🚨 **安全在庫割れ注意**：未検品込みフリー在庫（**{free_with_uninsp:,}個**）が、発注検討表の安全在庫（**{safety_stock:,}個**）を "
            f"**{safety_stock - free_with_uninsp:,}個** 下回っています。大口受注時は欠品リスクに注意してください。"
        )
    elif hits_safety_stock:
        st.warning(
            f"🛡️ **安全在庫アラート**：{info['req_qty']:,}個出荷すると未検品込みの残りが **{after_req_rem:,}個** になり、"
            f"発注検討表の安全在庫（**{safety_stock:,}個**）を下回ります。出荷自体は可能ですが、通常販売の欠品に注意し発注検討をおすすめします。"
        )

    # 気配り③：社名付き質問時の「御社確定単価＆JAN即答＋1タップ見積転送」
    if customer_name:
        pc1, pc2 = st.columns([2.6, 1.4])
        with pc1:
            if unit_price:
                st.success(f"🏷️ **{customer_name}** 様 確定単価：**¥{unit_price:,}**（{price_basis}） ｜ JAN：`{jan_cd or '-'}`")
            else:
                st.info(f"🏷️ **{customer_name}** 様：単価未登録（見積画面で過去見積ガイドを確認できます） ｜ JAN：`{jan_cd or '-'}`")
        with pc2:
            if st.button("📝 この条件で見積画面へ1タップ転送", type="primary", use_container_width=True, key=f"ai_stk_to_q_{act_idx}_{active_sk}"):
                st.session_state["_ai_transfer_to_quote"] = {
                    "tab": "quote",
                    "company": customer_name,
                    "items": [{"sku": active_sk, "qty": info["req_qty"], "price": None}],
                }
                st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
                st.rerun()

    # 気配り②：不足／処分品時のみ自動「分納提案＆即納代替品」表示
    if info["split_plan"]:
        st.info(f"📦 {info['split_plan']}")
    if info["status_code"] in ("SHORT", "INCOMING") or info["is_discontinued"]:
        alts = find_instock_alternative_skus(
            active_sk,
            all_skus=all_skus or [],
            jan_title_dict=jan_title_dict,
            logi_inv_map=logi_inv_map,
            yayoi_kakuho_map=yayoi_kakuho_map,
            hacchu_master_map=hacchu_master_map,
            b2b_rt_summary=b2b_rt_summary,
            freshness_info=fresh,
            min_free=1,
            max_items=4,
        )
        if alts:
            st.caption("💡 **即納できる代替候補（1タップで在庫確認へ切替）**：")
            a_per = 2 if is_mobile_view else len(alts)
            for ar_s in range(0, len(alts), a_per):
                a_chunk = alts[ar_s:ar_s + a_per]
                acols = st.columns(len(a_chunk))
                for ac_i, alt in enumerate(a_chunk):
                    ai_idx = ar_s + ac_i
                    with acols[ac_i]:
                        if st.button(
                            f"✨ {alt['sku']} (即納{alt['free_qty']:,})",
                            key=f"ai_stk_alt_{act_idx}_{active_sk}_{ai_idx}",
                            use_container_width=True,
                            help=alt["name"],
                        ):
                            st.session_state["_ai_pending_prompt"] = f"{customer_name} {alt['sku']} {info['req_qty']}個いける？".strip()
                            st.session_state["_ai_pending_fresh"] = True
                            st.rerun()

    # 気配り①：色違い・同シリーズ1タップ切替チップ
    sibs = find_same_series_skus(active_sk, all_skus or [], max_items=6)
    if sibs:
        st.caption("🎨 **色違い・同シリーズを1タップで確認**：")
        s_per = 2 if is_mobile_view else min(len(sibs), 6)
        for sr_s in range(0, len(sibs), s_per):
            s_chunk = sibs[sr_s:sr_s + s_per]
            scols = st.columns(len(s_chunk))
            for sc_i, sib_sk in enumerate(s_chunk):
                sib_i = sr_s + sc_i
                with scols[sc_i]:
                    if st.button(
                        f"🔄 {sib_sk}",
                        key=f"ai_stk_sib_{act_idx}_{active_sk}_{sib_i}",
                        use_container_width=True,
                        help=str((jan_title_dict or {}).get(sib_sk, sib_sk)),
                    ):
                        st.session_state["_ai_pending_prompt"] = f"{customer_name} {sib_sk} {info['req_qty']}個いける？".strip()
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

    # 気配り④：1タップ返信文（社外秘マスク済み）＆ 社内確保依頼メモ（※誰の確保かは③弥生確保数クリックでPOP表示！）
    cust_reply, int_memo = build_stock_quick_reply_and_internal_memo(
        info, customer_name=customer_name, unit_price=unit_price, staff_name=staff_name
    )
    if client_safe_mode:
        with st.expander("✉️ お客様返信文（社外秘マスク済）を開く", expanded=False):
            st.code(cust_reply, language="text")
    elif is_mobile_view:
        with st.expander("✉️ お客様返信文 ＆ 社内確保依頼メモを開く", expanded=False):
            ex1, ex2 = st.tabs([
                "✉️ お客様返信文（社外秘マスク済）",
                "📌 社内確保依頼メモ",
            ])
            with ex1:
                st.code(cust_reply, language="text")
            with ex2:
                st.code(int_memo, language="text")
    else:
        ex1, ex2 = st.tabs([
            "✉️ お客様返信文（社外秘マスク済）",
            "📌 社内確保依頼メモ",
        ])
        with ex1:
            st.code(cust_reply, language="text")
        with ex2:
            st.code(int_memo, language="text")


def render_clickable_inventory_table_with_kakuho_popup(
    df_data,
    *,
    yayoi_kakuho_df=None,
    jan_title_dict=None,
    render_universal_table_fn=None,
    max_h=340,
    comp_key="ai_inv_tbl_kakuho",
    is_mobile_view=False,
    client_safe_mode=False,
):
    """
    ヒット品番の在庫・発注検討一覧表を描画し、「弥生確保数」列の数値（>0）をクリックすると
    在庫カードと同じ「🔒 弥生・在庫確保明細（誰の確保か）」ポップアップを表示する。
    """
    if df_data is None or df_data.empty:
        st.info("該当するデータがありません。")
        return

    center_cols = {"番号", "順位", "優先", "判定", "倉庫", "センター", "入荷予定日"}
    left_cols = {"商品コード", "商品名", "得意先名", "備考"}
    narrow_cols = {"番号", "順位", "優先"}
    signed_cols = {"増減", "増減額", "数量増減", "発注検討差", "確保ズレ"}

    header_cells = []
    for c in df_data.columns:
        align = "center" if c in center_cols else ("left" if c in left_cols else "right")
        w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
        header_cells.append(f"<th style='text-align:{align}; {w_style}'>{_esc_1line(c)}</th>")

    has_sku_col = "商品コード" in df_data.columns
    sku_to_name = {}
    body_rows = []
    for r_idx, (_, row) in enumerate(df_data.iterrows()):
        bg = "#ffffff" if r_idx % 2 == 0 else "#f8fafc"
        row_sku = clean_code_str(row.get("商品コード", "")) if has_sku_col else ""
        if row_sku and "商品名" in df_data.columns and pd.notna(row.get("商品名")):
            sku_to_name[row_sku] = str(row.get("商品名")).strip()
        cells = []
        for c in df_data.columns:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
            _is_fin_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            num_int = int(round(float(val))) if _is_fin_num else 0
            if _is_fin_num and c not in center_cols:
                val_str = f"{num_int:+,}" if c in signed_cols else f"{num_int:,}"
            if (not client_safe_mode) and c in ("弥生確保数", "在庫確保数") and row_sku and _is_fin_num and num_int > 0:
                safe_sk = _esc_1line(row_sku).replace('"', '&quot;')
                cells.append(
                    f"<td style='text-align:right; {w_style}'>"
                    f"<span class='kakuho-cell-link' data-sku=\"{safe_sk}\" data-qty=\"{num_int}\" "
                    f"title='クリックして誰の確保か（弥生・スマレジ在庫確保明細）をポップアップ表示'>{val_str}</span>"
                    f"</td>"
                )
            else:
                is_neg = (_is_fin_num and float(val) < 0) or (
                    isinstance(val_str, str) and (
                        val_str.startswith("-") or val_str.startswith("▲-")
                        or "🚨" in val_str or "🔻" in val_str or "🔥" in val_str or "📉" in val_str
                    )
                )
                style_extra = (
                    "color: #dc2626; font-weight: bold;" if is_neg
                    else ("color: #16a34a; font-weight: bold;" if any(k in val_str for k in ("✅", "🌟", "🔺", "🚀", "✨")) else "color: #0f172a;")
                )
                cells.append(f"<td style='text-align:{align}; {w_style} {style_extra}'>{_esc_1line(val_str)}</td>")
        body_rows.append(f"<tr style='background:{bg};'>{''.join(cells)}</tr>")

    table_html = (
        f"<div class='tbl-wrap' style='max-height:{int(max_h)}px;'>"
        f"<table><thead><tr>{''.join(header_cells)}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody></table></div>"
    )
    calc_h = min(int(max_h) + 20, 80 + len(df_data) * 36)
    _tbl_comp = _get_stock_inv_table_component()
    _tbl_click = _tbl_comp(table_html=table_html, height=calc_h, key=comp_key)
    if isinstance(_tbl_click, dict) and _tbl_click.get("action") == "kakuho":
        _click_ts = _tbl_click.get("ts")
        if _click_ts and st.session_state.get("_last_stk_tbl_kakuho_ts") != _click_ts:
            st.session_state["_last_stk_tbl_kakuho_ts"] = _click_ts
            clicked_sku = clean_code_str(_tbl_click.get("sku", ""))
            clicked_qty = int(clean_num(_tbl_click.get("qty", 0)))
            clicked_name = sku_to_name.get(clicked_sku) or str((jan_title_dict or {}).get(clicked_sku, clicked_sku))
            active_k_df = _extract_yayoi_kakuho_df(yayoi_kakuho_df, [clicked_sku], jan_title_dict=jan_title_dict)
            _show_yayoi_kakuho_popup(
                clicked_sku,
                clicked_name,
                active_k_df,
                clicked_qty,
                all_kakuho_df=None,
                all_skus=[clicked_sku],
                render_universal_table_fn=render_universal_table_fn,
                is_mobile_view=is_mobile_view,
            )
