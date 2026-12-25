# -*- coding: utf-8 -*-
"""
ランク価格マスタ一覧ビュー
(app.py から Step 3-12a として分離)
"""
from datetime import datetime
import os

import pandas as pd
import streamlit as st

from core.normalizers import ALLOWED_EXACT_RANKS, clean_code_str, clean_num
from exports.excel_export import generate_excel_bytes


RANK_PRICE_WORK_COLS = ["商品番号", "商品名", "ランク名", "ロット単価", "原価"]
RANK_PRICE_OUT_COLS = ["番号", "商品番号", "商品名", "ランク名", "ロット単価", "原価", "ロット粗利額", "粗利率"]


def _pick_col_by_priority(columns, candidates, fallback=None):
    """候補リスト優先で列を選択（完全一致優先 → 部分一致）。D列『商品管理番号』よりE列『商品番号』を確実に優先する。"""
    col_list = list(columns)
    for cand in candidates:
        for c in col_list:
            if str(c).strip() == cand:
                return c
    for cand in candidates:
        for c in col_list:
            if cand in str(c):
                return c
    return fallback


def build_rank_code_to_name_map(df, jan_title_dict):
    """売上DFとJANタイトル辞書から商品コード→商品名マップを構築する純粋関数"""
    if df is not None and not df.empty and "商品コード" in df.columns and "商品名" in df.columns:
        code_to_name_map = (
            df.dropna(subset=["商品コード", "商品名"])
            .drop_duplicates(subset=["商品コード"])
            .set_index("商品コード")["商品名"]
            .to_dict()
        )
    else:
        code_to_name_map = {}
    for k_t, v_t in (jan_title_dict or {}).items():
        if v_t and str(v_t).strip() not in ("", "nan"):
            code_to_name_map[str(k_t).strip()] = str(v_t).strip()
    return code_to_name_map


def prepare_rank_price_df(
    raw_rank_df,
    code_to_name_map,
    jan_title_dict,
    cost_master_dict,
    allowed_ranks=ALLOWED_EXACT_RANKS,
):
    """生ランク価格DFから指定12ランク・有効単価(0<単価<90000)の標準DFを構築する純粋関数"""
    if raw_rank_df is None or raw_rank_df.empty:
        return pd.DataFrame(columns=RANK_PRICE_WORK_COLS)

    c2n = code_to_name_map or {}
    jt = jan_title_dict or {}
    cm = cost_master_dict or {}

    rank_col = _pick_col_by_priority(raw_rank_df.columns, ["ランク名", "ランク", "会社名", "取引先", "グループ"], None)
    sku_col = _pick_col_by_priority(raw_rank_df.columns, ["商品番号", "商品コード", "SKU", "品番", "商品管理番号"], raw_rank_df.columns[0])
    mgmt_col = _pick_col_by_priority(raw_rank_df.columns, ["商品管理番号"], None)
    price_col = _pick_col_by_priority(raw_rank_df.columns, ["ロット単価", "単価", "下代", "価格"], None)
    cost_col = _pick_col_by_priority(raw_rank_df.columns, ["原価"], None)

    work_rk = pd.DataFrame(index=raw_rank_df.index)
    sku_series = raw_rank_df[sku_col].map(clean_code_str)
    if mgmt_col is not None and mgmt_col != sku_col:
        mgmt_series = raw_rank_df[mgmt_col].map(clean_code_str)
        sku_series = sku_series.where(sku_series != "", mgmt_series)
    work_rk["商品番号"] = sku_series
    work_rk = work_rk[~work_rk["商品番号"].isin(["", "nan", "None"])].copy()

    def _resolve_prod_name(idx_val, sku_val):
        if "商品名" in raw_rank_df.columns:
            raw_n = raw_rank_df.at[idx_val, "商品名"]
            if pd.notna(raw_n):
                s_n = str(raw_n).strip()
                if s_n and s_n.lower() not in ("nan", "none"):
                    return s_n
        name_v = c2n.get(sku_val) or jt.get(sku_val) or ""
        if not name_v and mgmt_col is not None:
            m_val = clean_code_str(raw_rank_df.at[idx_val, mgmt_col])
            if m_val:
                name_v = c2n.get(m_val) or jt.get(m_val) or ""
        return name_v

    work_rk["商品名"] = [_resolve_prod_name(i_v, s_v) for i_v, s_v in work_rk["商品番号"].items()]
    work_rk["ランク名"] = raw_rank_df.loc[work_rk.index, rank_col].astype(str).str.strip() if rank_col is not None else "1.1倍"
    work_rk = work_rk[work_rk["ランク名"].isin(allowed_ranks)].copy()
    work_rk["ロット単価"] = raw_rank_df.loc[work_rk.index, price_col].apply(clean_num).astype(int) if price_col is not None else 0
    work_rk["原価"] = (
        raw_rank_df.loc[work_rk.index, cost_col].apply(clean_num).astype(int)
        if cost_col is not None
        else work_rk["商品番号"].map(lambda c: int(cm.get(c, 0)))
    )
    work_rk = work_rk[(work_rk["ロット単価"] > 0) & (work_rk["ロット単価"] < 90000)].copy()
    return work_rk[RANK_PRICE_WORK_COLS]


def filter_and_format_rank_price_df(work_rk, sel_rank="（すべて）", search_kw=""):
    """ランク・キーワードで絞り込み、粗利額・粗利率・番号列を付与する純粋関数"""
    if work_rk is None or work_rk.empty:
        return pd.DataFrame(columns=RANK_PRICE_OUT_COLS)
    filt_rank_df = work_rk.copy()
    if sel_rank != "（すべて）":
        filt_rank_df = filt_rank_df[filt_rank_df["ランク名"] == sel_rank]
    if search_kw and str(search_kw).strip():
        kws_rp = [k for k in str(search_kw).replace("　", " ").strip().split() if k]
        for kw_rp in kws_rp:
            filt_rank_df = filt_rank_df[
                filt_rank_df["商品番号"].str.contains(kw_rp, case=False, na=False, regex=False)
                | filt_rank_df["商品名"].str.contains(kw_rp, case=False, na=False, regex=False)
            ]

    if filt_rank_df.empty:
        return pd.DataFrame(columns=RANK_PRICE_OUT_COLS)

    filt_rank_df["ロット粗利額"] = filt_rank_df["ロット単価"] - filt_rank_df["原価"]
    filt_rank_df["粗利率"] = filt_rank_df.apply(
        lambda r: f"{(r['ロット粗利額'] / r['ロット単価'] * 100):.1f}%" if r["ロット単価"] > 0 else "-",
        axis=1,
    )
    disp_rank_cols = ["商品番号", "商品名", "ランク名", "ロット単価", "原価", "ロット粗利額", "粗利率"]
    out_rank_df = filt_rank_df[disp_rank_cols].reset_index(drop=True)
    out_rank_df.insert(0, "番号", range(1, len(out_rank_df) + 1))
    return out_rank_df


@st.cache_data(show_spinner=False, max_entries=2, ttl=300)
def _prepare_rank_price_df_cached(
    cache_sig,
    _raw_rank_df,
    _df,
    _jan_title_dict,
    _cost_master_dict,
):
    c2n = build_rank_code_to_name_map(_df, _jan_title_dict)
    return prepare_rank_price_df(
        _raw_rank_df, c2n, _jan_title_dict, _cost_master_dict, allowed_ranks=ALLOWED_EXACT_RANKS
    )


def render_rank_price_view(ctx):
    """🏷️ ランク価格マスタ一覧画面を描画"""
    df = ctx["df"]
    cost_master_dict = ctx["cost_master_dict"]
    jan_title_dict = ctx["jan_title_dict"]
    member_p_path = ctx["member_p_path"]
    member_p_mtime = ctx["member_p_mtime"]
    get_rank_price_file_info = ctx["get_rank_price_file_info"]
    load_rank_price_master = ctx["load_rank_price_master"]
    render_universal_table = ctx["render_universal_table"]

    raw_rank_path, raw_rank_mtime = get_rank_price_file_info()
    raw_rank_df = load_rank_price_master(raw_rank_path, raw_rank_mtime)
    _used_rank_mtime = raw_rank_mtime
    if raw_rank_df.empty and member_p_path and os.path.exists(member_p_path):
        raw_rank_df = load_rank_price_master(member_p_path, member_p_mtime)
        _used_rank_mtime = member_p_mtime
    if raw_rank_df.empty:
        st.error("ランク価格データが見つかりませんでした。")
        st.stop()

    _rk_cache_sig = (
        len(raw_rank_df),
        str(_used_rank_mtime),
        len(df) if df is not None else 0,
        len(jan_title_dict or {}),
        len(cost_master_dict or {}),
    )
    work_rk = _prepare_rank_price_df_cached(
        _rk_cache_sig, raw_rank_df, df, jan_title_dict, cost_master_dict
    )

    r_col1, r_col2, r_col3 = st.columns([1.5, 1.5, 1.0])
    with r_col1:
        avail_ranks = [rk for rk in ALLOWED_EXACT_RANKS if rk in work_rk["ランク名"].values]
        sel_rank = st.selectbox("🎯 ランクで絞り込み", ["（すべて）"] + avail_ranks)
    with r_col2:
        search_rank_prod = st.text_input("🔍 商品番号・商品名で検索", placeholder="例：ABO-03...")
    with r_col3:
        rank_limit_val = st.selectbox("表示件数", [50, 100, 200, 500, "全件"], index=0)

    out_rank_df = filter_and_format_rank_price_df(work_rk, sel_rank=sel_rank, search_kw=search_rank_prod)

    r_top_c1, r_top_c2 = st.columns([4, 1.5])
    with r_top_c1:
        st.markdown(
            f"<div class='total-card' style='margin-bottom:0;'><b>対象ランク:</b> <span style='color:#1a73e8; font-weight:bold;'>{sel_rank}</span> &nbsp;|&nbsp; <b>該当件数:</b> <span style='font-size:16px; font-weight:bold; color:#d93025;'>{len(out_rank_df):,} 件</span></div>",
            unsafe_allow_html=True,
        )
    with r_top_c2:
        st.download_button(
            label="📥 ランク価格一覧をExcel保存",
            data=lambda _o=out_rank_df: generate_excel_bytes(_o, "ランク価格一覧"),
            file_name=f"ランク価格_{sel_rank}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.write("")
    if rank_limit_val != "全件":
        out_rank_df = out_rank_df.head(int(rank_limit_val))
    render_universal_table(out_rank_df)
    st.stop()
