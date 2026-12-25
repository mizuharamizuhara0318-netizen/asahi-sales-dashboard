# -*- coding: utf-8 -*-
"""
在庫・確保数＆発注検討アラートビュー
(app.py から Step 3-11 として分離)
"""
import html as _html

import pandas as pd
import streamlit as st

from core.inventory_calc import resolve_valid_incoming_qty
from core.normalizers import _now_jst_safe, clean_code_str, clean_num, clean_product_name
from exports.excel_export import generate_excel_bytes


INV_ALERT_COLS = [
    "判定", "倉庫", "商品コード", "商品名", "良品在庫", "未検品", "入荷予定",
    "弥生確保数", "ロジ確保分", "確保ズレ", "有効フリー在庫", "発注点(5ヶ月)",
    "発注検討差", "直近30日出荷", "在庫日数目安", "入荷予定日", "決定事項",
]

MOBILE_INV_COLS = [
    "番号", "判定", "商品コード", "商品名", "良品在庫", "未検品", "入荷予定", "入荷予定日", "弥生確保数", "有効フリー在庫", "発注検討差",
]

KAKUHO_DETAIL_COLS = [
    "受注日", "受注番号", "得意先名", "担当者", "倉庫", "確保残数", "納入期日", "備考",
]


def build_inventory_code_to_name_map(df, jan_title_dict):
    """売上DataFrameとJANタイトル辞書から商品コード→商品名マップを構築する純粋関数"""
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


def build_inventory_alert_df(
    df,
    max_date,
    jan_title_dict,
    logi_inv_map,
    yayoi_kakuho_map,
    hacchu_master_map,
):
    """在庫・確保数・発注検討アラート一覧DataFrameを構築する純粋関数"""
    logi_map = logi_inv_map or {}
    kk_map = yayoi_kakuho_map or {}
    hc_map = hacchu_master_map or {}

    code_to_name_map = build_inventory_code_to_name_map(df, jan_title_dict)

    if df is not None and not df.empty and "日付_dt" in df.columns:
        dt_30_ago = pd.Timestamp(max_date) - pd.Timedelta(days=30)
        dt_90_ago = pd.Timestamp(max_date) - pd.Timedelta(days=90)
        sales_30_map = df[df["日付_dt"] >= dt_30_ago].groupby("商品コード")["数量"].sum().to_dict()
        sales_90_map = df[df["日付_dt"] >= dt_90_ago].groupby("商品コード")["数量"].sum().to_dict()
    else:
        sales_30_map = {}
        sales_90_map = {}

    all_inv_skus = sorted(list(set(list(logi_map.keys()) + list(kk_map.keys()) + list(hc_map.keys()))))
    inv_rows = []
    for sku in all_inv_skus:
        if not sku or sku in ("nan", "None"):
            continue
        l_info = logi_map.get(sku, {})
        h_info = hc_map.get(sku, {})
        y_res = int(clean_num(kk_map.get(sku, h_info.get("sheet_yayoi_res", 0))))

        if sku in logi_map:
            good_q = int(clean_num(l_info.get("good_qty", 0)))
            uninsp_q = int(clean_num(l_info.get("uninspected_qty", 0)))
            total_logi_q = good_q + uninsp_q
            logi_res_q = int(clean_num(l_info.get("reserved_logi", 0)))
            inc_q = resolve_valid_incoming_qty(l_info.get("incoming_qty", 0), h_info.get("sheet_incoming", 0), h_info.get("incoming_date", ""))
            wh_str = "/".join(sorted(list(l_info.get("wh_set", set())))) or h_info.get("center", "-")
        else:
            good_q = int(clean_num(h_info.get("sheet_logi_stock", 0)))
            uninsp_q = 0
            total_logi_q = good_q
            logi_res_q = int(clean_num(h_info.get("sheet_logi_res", 0)))
            inc_q = resolve_valid_incoming_qty(0, h_info.get("sheet_incoming", 0), h_info.get("incoming_date", ""))
            wh_str = h_info.get("center", "-")

        p_name = code_to_name_map.get(sku, h_info.get("category", clean_product_name(l_info.get("name", sku))))
        ord_pt = int(round(clean_num(h_info.get("order_point", 0))))
        free_after_inc = (total_logi_q + inc_q) - y_res
        immediate_free = good_q - y_res
        order_diff = free_after_inc - ord_pt
        res_gap = logi_res_q - y_res

        q_30 = int(clean_num(sales_30_map.get(sku, 0)))
        q_90 = int(clean_num(sales_90_map.get(sku, 0)))
        daily_avg = q_90 / 90.0 if q_90 > 0 else (clean_num(h_info.get("term77_qty", 0)) / 365.0)
        days_left_str = f"{int(round(max(0, free_after_inc) / daily_avg))}日分" if daily_avg > 0 else "-"

        if h_info.get("discontinued") == "処分品":
            status_lbl = "⏹️ 処分品"
        elif free_after_inc < 0:
            status_lbl = "🚨 確保割れ(不足)"
        elif ord_pt > 0 and order_diff < 0:
            status_lbl = "🚨 要発注検討"
        elif immediate_free < 0 and (inc_q > 0 or uninsp_q > 0):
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
            "決定事項": h_info.get("decision") or h_info.get("prev_note", ""),
        })

    if not inv_rows:
        return pd.DataFrame(columns=INV_ALERT_COLS), all_inv_skus
    return pd.DataFrame(inv_rows), all_inv_skus


def filter_and_sort_inventory_df(inv_df, filter_mode="（すべて表示）", sel_wh="（すべて）", kw_inv=""):
    """ステータス・倉庫・キーワードで絞り込み、発注検討差昇順で番号を付与する純粋関数"""
    if inv_df is None or inv_df.empty:
        return pd.DataFrame(columns=["番号"] + INV_ALERT_COLS)
    work_inv = inv_df.copy()
    if filter_mode == "🚨 要発注・確保割れのみ":
        work_inv = work_inv[work_inv["判定"].str.contains("🚨")]
    elif filter_mode == "🔒 弥生確保ありのみ":
        work_inv = work_inv[work_inv["弥生確保数"] > 0]
    elif filter_mode == "⚖️ 確保数にズレがある商品":
        work_inv = work_inv[work_inv["確保ズレ"] != 0]
    elif filter_mode == "✅ 適正のみ":
        work_inv = work_inv[work_inv["判定"] == "✅ 適正"]

    if sel_wh != "（すべて）":
        work_inv = work_inv[work_inv["倉庫"].str.contains(sel_wh, na=False, regex=False)]
    if kw_inv and str(kw_inv).strip():
        kws = [k for k in str(kw_inv).replace("　", " ").strip().split() if k]
        for kw_i in kws:
            work_inv = work_inv[
                work_inv["商品コード"].str.contains(kw_i, case=False, na=False, regex=False)
                | work_inv["商品名"].str.contains(kw_i, case=False, na=False, regex=False)
            ]

    work_inv = work_inv.sort_values(by=["発注検討差", "有効フリー在庫"], ascending=[True, True]).reset_index(drop=True)
    work_inv.insert(0, "番号", range(1, len(work_inv) + 1))
    return work_inv


def select_inventory_display_df(work_inv, inv_limit, is_mobile_view=False):
    """表示件数制限とモバイル8列抽出を行う純粋関数"""
    if work_inv is None or work_inv.empty:
        return pd.DataFrame(columns=MOBILE_INV_COLS if is_mobile_view else (["番号"] + INV_ALERT_COLS))
    disp_inv_df = work_inv.head(int(inv_limit)) if inv_limit != "全件" else work_inv
    if is_mobile_view:
        disp_inv_df = disp_inv_df[[c for c in MOBILE_INV_COLS if c in disp_inv_df.columns]]
    return disp_inv_df


def build_sku_kakuho_detail_df(yayoi_kakuho_df, sku):
    """指定SKUの弥生在庫確保明細を受注日・受注番号降順で抽出する純粋関数"""
    sk_clean = clean_code_str(sku)
    if yayoi_kakuho_df is None or yayoi_kakuho_df.empty or not sk_clean or "商品コード" not in yayoi_kakuho_df.columns:
        return pd.DataFrame(columns=KAKUHO_DETAIL_COLS)
    sub = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str) == sk_clean]
    if sub.empty:
        return pd.DataFrame(columns=KAKUHO_DETAIL_COLS)
    sort_cs = [c for c in ("受注日", "受注番号") if c in sub.columns]
    if sort_cs:
        sub = sub.sort_values(by=sort_cs, ascending=[False] * len(sort_cs))
    sub = sub.reset_index(drop=True)
    return sub[[c for c in KAKUHO_DETAIL_COLS if c in sub.columns]]


@st.cache_data(show_spinner=False, max_entries=2, ttl=300)
def _build_inventory_alert_df_cached(
    cache_sig,
    _df,
    _max_date,
    _jan_title_dict,
    _logi_inv_map,
    _yayoi_kakuho_map,
    _hacchu_master_map,
):
    return build_inventory_alert_df(
        _df, _max_date, _jan_title_dict, _logi_inv_map, _yayoi_kakuho_map, _hacchu_master_map
    )


def render_inventory_alert_view(ctx):
    """🏭 在庫・確保数＆発注検討アラート画面を描画"""
    df = ctx["df"]
    max_date = ctx["max_date"]
    jan_title_dict = ctx["jan_title_dict"]
    logi_inv_map = ctx["logi_inv_map"]
    yayoi_kakuho_map = ctx["yayoi_kakuho_map"]
    yayoi_kakuho_df = ctx["yayoi_kakuho_df"]
    hacchu_master_map = ctx["hacchu_master_map"]
    is_mobile_view = ctx["is_mobile_view"]
    client_safe_mode = bool(ctx.get("client_safe_mode", False))
    render_universal_table = ctx["render_universal_table"]

    _inv_cache_sig = (
        len(df) if df is not None else 0,
        str(max_date),
        len(jan_title_dict or {}),
        len(logi_inv_map or {}),
        sum(int(clean_num((v or {}).get("good_qty", 0))) for v in (logi_inv_map or {}).values()),
        len(yayoi_kakuho_map or {}),
        sum(int(clean_num(v)) for v in (yayoi_kakuho_map or {}).values()),
        len(hacchu_master_map or {}),
    )
    inv_df, all_inv_skus = _build_inventory_alert_df_cached(
        _inv_cache_sig, df, max_date, jan_title_dict, logi_inv_map, yayoi_kakuho_map, hacchu_master_map
    )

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

    work_inv = filter_and_sort_inventory_df(inv_df, filter_mode=inv_filter_mode, sel_wh=sel_wh, kw_inv=kw_inv)

    alert_cnt = len(inv_df[inv_df["判定"].str.contains("🚨")]) if not inv_df.empty else 0
    short_cnt = len(inv_df[inv_df["有効フリー在庫"] < 0]) if not inv_df.empty else 0
    sum_c1, sum_c2 = st.columns([4.0, 1.2])
    with sum_c1:
        st.markdown(
            "".join([
                '<div class="total-card" style="margin-bottom:0;">',
                f'<b>表示対象:</b> <span style="color:#1a73e8; font-weight:bold;">{len(work_inv):,} 品番</span> &nbsp;|&nbsp; ',
                f'<b>🚨 要発注検討(発注点割れ):</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">{alert_cnt:,} 品番</span> &nbsp;|&nbsp; ',
                f'<b>⚠️ 確保割れ(フリー在庫マイナス):</b> <span style="color:#d93025; font-weight:bold;">{short_cnt:,} 品番</span>',
                '</div>',
            ]),
            unsafe_allow_html=True,
        )
    with sum_c2:
        st.download_button(
            "📥 在庫・発注検討表をExcel保存",
            data=lambda _w=work_inv: generate_excel_bytes(_w, "在庫_発注検討一覧"),
            file_name=f"在庫_発注検討一覧_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    st.write("")
    insp_col1, insp_col2 = st.columns([1.5, 2.5])
    sku_choices = work_inv["商品コード"].tolist() if not work_inv.empty else all_inv_skus
    with insp_col1:
        sel_insp_sku = st.selectbox("🔍 商品を選択して「得意先別の確保内訳・倉庫別在庫」を詳しく見る", sku_choices if sku_choices else ["（なし）"])
    if sel_insp_sku and sel_insp_sku != "（なし）":
        row_s = inv_df[inv_df["商品コード"] == sel_insp_sku].iloc[0] if not inv_df[inv_df["商品コード"] == sel_insp_sku].empty else {}
        l_det = (logi_inv_map or {}).get(sel_insp_sku, {})
        with insp_col2:
            st.markdown(
                "".join([
                    '<div class="total-card" style="margin-top:2px; padding:8px 14px; background:#eff6ff; border-left:5px solid #1d4ed8;">',
                    f'<b>【{_html.escape(str(sel_insp_sku))}】 {_html.escape(str(row_s.get("商品名", "")))}</b> &nbsp;➔&nbsp; ',
                    f'良品: <b>{int(clean_num(row_s.get("良品在庫", 0))):,}</b> (青山:{int(clean_num(l_det.get("aoyama_good", 0))):,} / 名古屋:{int(clean_num(l_det.get("nagoya_good", 0))):,}) ｜ ',
                    f'未検品: <b>{int(clean_num(row_s.get("未検品", 0))):,}</b> ｜ ',
                    f'弥生確保: <b style="color:#d93025;">{int(clean_num(row_s.get("弥生確保数", 0))):,}</b> ｜ ',
                    f'有効フリー在庫: <b style="color:#16a34a; font-size:15px;">{int(clean_num(row_s.get("有効フリー在庫", 0))):,} 個</b>',
                    '</div>',
                ]),
                unsafe_allow_html=True,
            )

        sub_k_df = build_sku_kakuho_detail_df(yayoi_kakuho_df, sel_insp_sku)
        if (not client_safe_mode) and (not sub_k_df.empty):
            with st.expander(f"🔒 【{sel_insp_sku}】弥生・在庫確保の得意先別明細（{len(sub_k_df)}件 / 合計 {int(sub_k_df['確保残数'].sum()):,} 個）", expanded=True):
                render_universal_table(sub_k_df, max_h=240)
        elif client_safe_mode and (not sub_k_df.empty):
            st.caption(f"🕶️ 商談モードONのため【{sel_insp_sku}】の他社在庫確保明細（{len(sub_k_df)}件）は非表示にしています。")

    disp_inv_df = select_inventory_display_df(work_inv, inv_limit, is_mobile_view=is_mobile_view)
    render_universal_table(disp_inv_df, max_h=560)
    st.stop()
