# -*- coding: utf-8 -*-
"""
売上分析系8画面 ＆ AI/Notebookレポート出力ビュー
(app.py から Step 3-12b として分離)
"""
from datetime import datetime
import json
import os
import re
import time

import pandas as pd
import streamlit as st

from core.normalizers import (
    STAFF_MAP,
    _exclude_smilekids_cust,
    _now_jst_safe,
    clean_code_str,
    clean_cust_name,
    clean_num,
    clean_product_name,
    normalize_target_staff_name,
)
from core.phase1_helpers import mask_df_for_client_safe_mode
from core.sales_calc import build_customer_all_products_df
from exports.excel_export import (
    build_meeting_comparison_card_data,
    generate_excel_bytes,
    generate_meeting_comparison_excel,
    generate_meeting_top_cust_excel,
    render_meeting_card_html,
)


SALES_ANALYSIS_VIEW_TYPES = frozenset({
    "🏢 得意先別ランキング",
    "📦 商品別売上ランキング",
    "👤 担当者別 売上＆目標達成分析",
    "✨ 新商品売上分析（直近1年）",
    "📊 営業会議用：上位社 売上比較シート",
    "📑 営業会議用：上位客先別売上実績",
    "📈 商品別 前年実績比較",
    "📊 得意先別 前年実績比較",
})


def _default_df_to_md_table(df_in, max_rows=30):
    """単体テスト・フォールバック用の軽量Markdownテーブル変換"""
    if df_in is None or df_in.empty:
        return "（該当データなし）"
    sub = df_in.head(max_rows)
    cols = [str(c) for c in sub.columns]
    lines = [
        "| " + " | ".join(cols) + " |",
        "| " + " | ".join(["---"] * len(cols)) + " |",
    ]
    for _, r in sub.iterrows():
        vals = [str(v).replace("|", "\\|").replace("\n", " ") for v in r.tolist()]
        lines.append("| " + " | ".join(vals) + " |")
    return "\n".join(lines)


def _norm_ymd10(val_s):
    s = str(val_s or "").strip()
    if len(s) < 10 or s.startswith("0000"):
        return ""
    cand = s[:10].replace("/", "-")
    return cand if re.match(r'^20\d{2}-\d{2}-\d{2}$', cand) else ""


@st.cache_data(show_spinner=False, max_entries=1)
def _calc_b2b_unship_raw_all_cached(b_path, b_mtime, b_size, df_len, _cust_to_staff_map=None):
    """B2B未出荷残（全件）をキャッシュ展開するヘルパー"""
    c2s_map = _cust_to_staff_map or {}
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
            ord_ymd = _norm_ymd10(ord_dt)
            hasso_dt = str(od.get("hasso_date", "") or "").strip()
            hasso_ymd = _norm_ymd10(hasso_dt)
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


def build_meeting_top_customers_summary_df(df, target_meeting_ym, sel_staff="（すべて）", top_n=10):
    """📑 営業会議用：上位客先別売上実績（合計行付き）の純粋計算関数"""
    tgt_y, tgt_m = int(target_meeting_ym[:4]), int(target_meeting_ym[5:7])
    ly_ym = f"{tgt_y - 1}年{tgt_m:02d}月"
    f_year = tgt_y if tgt_m >= 7 else tgt_y - 1
    term_start_ym, ly_term_start_ym, ly_term_end_ym = f"{f_year}年07月", f"{f_year - 1}年07月", f"{tgt_y - 1}年{tgt_m:02d}月"

    df_clean_tc = _exclude_smilekids_cust(df) if (df is not None and not df.empty) else pd.DataFrame()
    _tc_dept_map = {
        "__DEPT_1__": ("小泉", "水原", "西山", "松平", "河端"),
        "__DEPT_2__": ("壯太", "壮太", "社長", "鈴木", "穴山", "川村", "田中"),
    }
    if df_clean_tc.empty or sel_staff == "（すべて）":
        df_scope = df_clean_tc
    elif sel_staff in _tc_dept_map:
        _dk = _tc_dept_map[sel_staff]
        df_scope = df_clean_tc[df_clean_tc["担当者"].astype(str).map(lambda x: (sel_staff == "__DEPT_2__" and (x.strip() == "原" or x.strip().startswith("原"))) or any(k in x for k in _dk))]
    else:
        df_scope = df_clean_tc[df_clean_tc["担当者"] == sel_staff]
    cur_m_df = df_scope[df_scope["年月"] == target_meeting_ym] if not df_scope.empty else pd.DataFrame()
    ly_m_df = df_clean_tc[df_clean_tc["年月"] == ly_ym] if not df_clean_tc.empty else pd.DataFrame()
    cur_ytd_df = df_clean_tc[(df_clean_tc["年月"] >= term_start_ym) & (df_clean_tc["年月"] <= target_meeting_ym)] if not df_clean_tc.empty else pd.DataFrame()
    ly_ytd_df = df_clean_tc[(df_clean_tc["年月"] >= ly_term_start_ym) & (df_clean_tc["年月"] <= ly_term_end_ym)] if not df_clean_tc.empty else pd.DataFrame()

    cur_cust_sales = cur_m_df.groupby("得意先名")["金額"].sum() if not cur_m_df.empty else pd.Series(dtype=float)
    ly_cust_sales = ly_m_df.groupby("得意先名")["金額"].sum() if not ly_m_df.empty else pd.Series(dtype=float)
    cur_ytd_sales = cur_ytd_df.groupby("得意先名")["金額"].sum() if not cur_ytd_df.empty else pd.Series(dtype=float)
    ly_ytd_sales = ly_ytd_df.groupby("得意先名")["金額"].sum() if not ly_ytd_df.empty else pd.Series(dtype=float)

    target_cust_list = cur_cust_sales.nlargest(top_n).index.tolist() if not cur_cust_sales.empty else []
    m_rows, tot_cur_m, tot_ly_m, tot_cur_ytd, tot_ly_ytd = [], 0, 0, 0, 0

    for rank, cust in enumerate(target_cust_list, 1):
        s_cur, s_ly, ytd_cur, ytd_ly = (
            int(cur_cust_sales.get(cust, 0)),
            int(ly_cust_sales.get(cust, 0)),
            int(cur_ytd_sales.get(cust, 0)),
            int(ly_ytd_sales.get(cust, 0)),
        )
        tot_cur_m += s_cur; tot_ly_m += s_ly; tot_cur_ytd += ytd_cur; tot_ly_ytd += ytd_ly
        m_rows.append({
            "順位": str(rank), "客先名": cust, "売上実績": s_cur, "前年実績": s_ly,
            "前年比": f"{(s_cur / s_ly * 100):.0f}%" if s_ly != 0 else "-", "増減": s_cur - s_ly,
            "今期累計実績": ytd_cur, "前期累計実績": ytd_ly,
            "累計前年比": f"{(ytd_cur / ytd_ly * 100):.0f}%" if ytd_ly != 0 else "-",
        })

    res_m_df = pd.DataFrame(m_rows)
    tot_row = pd.DataFrame([{
        "順位": "", "客先名": "合計", "売上実績": tot_cur_m, "前年実績": tot_ly_m,
        "前年比": f"{(tot_cur_m / tot_ly_m * 100):.0f}%" if tot_ly_m != 0 else "-", "増減": tot_cur_m - tot_ly_m,
        "今期累計実績": tot_cur_ytd, "前期累計実績": tot_ly_ytd,
        "累計前年比": f"{(tot_cur_ytd / tot_ly_ytd * 100):.0f}%" if tot_ly_ytd != 0 else "-",
    }])
    res_m_df_tot = pd.concat([res_m_df, tot_row], ignore_index=True)
    title_sheet = f"{tgt_m}月度上位{len(target_cust_list)}社客先別売上実績"
    return res_m_df_tot, title_sheet


def build_yoy_product_comparison_df(filtered_df, ly_filtered_df, code_to_name, sort_mode="当年売上（高い順）", limit_val="全件"):
    """📈 商品別 前年実績比較の純粋計算関数"""
    c2n = code_to_name or {}
    cur_p = filtered_df.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")
    ) if (filtered_df is not None and not filtered_df.empty) else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    ly_p = ly_filtered_df.groupby("商品コード", as_index=False).agg(
        前年数量=("数量", "sum"), 前年売上=("金額", "sum"), 前年粗利=("粗利額", "sum")
    ) if (ly_filtered_df is not None and not ly_filtered_df.empty) else pd.DataFrame(columns=["商品コード", "前年数量", "前年売上", "前年粗利"])
    comp_p = pd.merge(cur_p, ly_p, on="商品コード", how="outer").fillna(0)
    if comp_p.empty:
        return pd.DataFrame(), pd.DataFrame(), {"tot_cy": 0, "tot_ly": 0, "tot_cy_qty": 0, "tot_ly_qty": 0, "tot_diff": 0, "tot_yoy": "-"}

    comp_p["商品名"] = comp_p.apply(lambda r: r["商品名"] if r["商品名"] not in [0, "0", ""] else c2n.get(r["商品コード"], r["商品コード"]), axis=1)
    for col_int in ["当年数量", "前年数量", "当年売上", "前年売上", "当年粗利", "前年粗利"]:
        comp_p[col_int] = comp_p[col_int].astype(int)
    comp_p["数量増減"] = comp_p["当年数量"] - comp_p["前年数量"]
    comp_p["増減額"] = comp_p["当年売上"] - comp_p["前年売上"]
    comp_p["前年比"] = comp_p.apply(lambda r: f"{(r['当年売上'] / r['前年売上'] * 100):.1f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)

    if sort_mode.startswith("📈"):
        comp_p = comp_p.sort_values(by=["増減額", "当年売上"], ascending=[False, False])
    elif sort_mode.startswith("📉"):
        comp_p = comp_p.sort_values(by=["増減額", "前年売上"], ascending=[True, False])
    elif sort_mode.startswith("前年売上"):
        comp_p = comp_p.sort_values(by=["前年売上", "当年売上"], ascending=[False, False])
    elif sort_mode.startswith("当年数量"):
        comp_p = comp_p.sort_values(by=["当年数量", "当年売上"], ascending=[False, False])
    else:
        comp_p = comp_p.sort_values(by=["当年売上", "前年売上"], ascending=[False, False])
    comp_p = comp_p.reset_index(drop=True)
    comp_p.insert(0, "順位", range(1, len(comp_p) + 1))

    tot_cy_p, tot_ly_p = int(comp_p["当年売上"].sum()), int(comp_p["前年売上"].sum())
    tot_cy_qp, tot_ly_qp = int(comp_p["当年数量"].sum()), int(comp_p["前年数量"].sum())
    tot_diff_p = tot_cy_p - tot_ly_p
    tot_yoy_p = f"{(tot_cy_p / tot_ly_p * 100):.1f}%" if tot_ly_p > 0 else "-"

    full_cp = comp_p[["順位", "商品コード", "商品名", "当年数量", "前年数量", "数量増減", "当年売上", "前年売上", "前年比", "増減額", "当年粗利"]].copy()
    show_cp = full_cp.head(int(limit_val)) if limit_val != "全件" else full_cp
    return full_cp, show_cp, {
        "tot_cy": tot_cy_p,
        "tot_ly": tot_ly_p,
        "tot_cy_qty": tot_cy_qp,
        "tot_ly_qty": tot_ly_qp,
        "tot_diff": tot_diff_p,
        "tot_yoy": tot_yoy_p,
    }


def build_yoy_customer_comparison_df(filtered_df, ly_filtered_df, sort_mode="当年売上（高い順）", limit_val="全件"):
    """📊 得意先別 前年実績比較の純粋計算関数"""
    cur_c = filtered_df.groupby("得意先名", as_index=False).agg(
        担当者=("担当者", "last"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum"), 当年数量=("数量", "sum")
    ) if (filtered_df is not None and not filtered_df.empty) else pd.DataFrame(columns=["得意先名", "担当者", "当年売上", "当年粗利", "当年数量"])
    ly_c = ly_filtered_df.groupby("得意先名", as_index=False).agg(
        担当者_前年=("担当者", "last"), 前年売上=("金額", "sum"), 前年粗利=("粗利額", "sum"), 前年数量=("数量", "sum")
    ) if (ly_filtered_df is not None and not ly_filtered_df.empty) else pd.DataFrame(columns=["得意先名", "担当者_前年", "前年売上", "前年粗利", "前年数量"])
    comp_c = pd.merge(cur_c, ly_c, on="得意先名", how="outer").fillna(0)
    if comp_c.empty:
        return pd.DataFrame(), pd.DataFrame(), {"tot_cy": 0, "tot_ly": 0, "tot_cy_qty": 0, "tot_ly_qty": 0, "tot_diff": 0, "tot_yoy": "-"}

    comp_c["担当者"] = comp_c.apply(
        lambda r: str(r["担当者"]).strip()
        if str(r["担当者"]).strip() not in ("", "0", "nan")
        else (str(r.get("担当者_前年", "")).strip() if str(r.get("担当者_前年", "")).strip() not in ("", "0", "nan") else ""),
        axis=1,
    )
    for col_int in ["当年売上", "前年売上", "当年粗利", "前年粗利", "当年数量", "前年数量"]:
        comp_c[col_int] = comp_c[col_int].astype(int)
    comp_c["数量増減"] = comp_c["当年数量"] - comp_c["前年数量"]
    comp_c["増減額"] = comp_c["当年売上"] - comp_c["前年売上"]
    comp_c["前年比"] = comp_c.apply(lambda r: f"{(r['当年売上'] / r['前年売上'] * 100):.1f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)

    if sort_mode.startswith("📈"):
        comp_c = comp_c.sort_values(by=["増減額", "当年売上"], ascending=[False, False])
    elif sort_mode.startswith("📉"):
        comp_c = comp_c.sort_values(by=["増減額", "前年売上"], ascending=[True, False])
    elif sort_mode.startswith("前年売上"):
        comp_c = comp_c.sort_values(by=["前年売上", "当年売上"], ascending=[False, False])
    elif sort_mode.startswith("当年数量"):
        comp_c = comp_c.sort_values(by=["当年数量", "当年売上"], ascending=[False, False])
    else:
        comp_c = comp_c.sort_values(by=["当年売上", "前年売上"], ascending=[False, False])
    comp_c = comp_c.reset_index(drop=True)
    comp_c.insert(0, "順位", range(1, len(comp_c) + 1))

    tot_cy_c, tot_ly_c = int(comp_c["当年売上"].sum()), int(comp_c["前年売上"].sum())
    tot_cy_qc, tot_ly_qc = int(comp_c["当年数量"].sum()), int(comp_c["前年数量"].sum())
    tot_diff_c = tot_cy_c - tot_ly_c
    tot_yoy_c = f"{(tot_cy_c / tot_ly_c * 100):.1f}%" if tot_ly_c > 0 else "-"

    full_cc = comp_c[["順位", "得意先名", "担当者", "当年売上", "前年売上", "前年比", "増減額", "当年数量", "前年数量", "数量増減", "当年粗利"]].copy()
    show_cc = full_cc.head(int(limit_val)) if limit_val != "全件" else full_cc
    return full_cc, show_cc, {
        "tot_cy": tot_cy_c,
        "tot_ly": tot_ly_c,
        "tot_cy_qty": tot_cy_qc,
        "tot_ly_qty": tot_ly_qc,
        "tot_diff": tot_diff_c,
        "tot_yoy": tot_yoy_c,
    }


def build_sales_analysis_notebook_markdown(
    view_label,
    period_label,
    cur_df,
    ly_df,
    cond_dict,
    max_yayoi_str="",
    max_rows_each=100,
    df_to_md_table_fn=None,
):
    """現在の絞り込み結果から、1円・1個単位で正確な Gemini Notebook / AI資料作成用 Markdown を生成する"""
    _md_tbl = df_to_md_table_fn or _default_df_to_md_table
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
            _md_tbl(m_agg[["年月", "数量", "販売金額", "粗利額", "粗利率", "取引社数", "稼働品番数"]], max_rows=60),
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
        _md_tbl(p_cur[["順位", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率", "導入社数", "前年数量", "前年売上", "前年比"]], max_rows=max_rows_each),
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
        _md_tbl(c_cur[["順位", "得意先名", "担当者", "数量", "販売金額", "粗利額", "粗利率", "構成比", "取扱品目数", "前年数量", "前年売上", "前年比"]], max_rows=max_rows_each),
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
        _md_tbl(cx[["番号", "得意先名", "担当者", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率"]], max_rows=min(150, max_rows_each + 50)),
        "",
        "## 7. AI・Gemini Notebook 活用プロンプト例",
        "- 「このデータをもとに、主力品番と主要取引先の傾向・前年比のポイントを営業会議用に3スライド構成でまとめて」",
        "- 「上位取引先のうち未導入品番がある会社への拡販提案トークを作って」",
        "- 「月別推移から需要のピーク月を特定し、来期の仕入れ・発注タイミングの提案書を作成して」",
    ]
    return "\n".join(md_parts)


def render_sales_analysis_views(ctx):
    """売上分析系8画面を描画"""
    BASE_DIR = ctx["BASE_DIR"]
    BASE_SHARE = ctx["BASE_SHARE"]
    CACHE_FILE = ctx["CACHE_FILE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]

    view_type = ctx["view_type"]
    is_mobile_view = ctx["is_mobile_view"]
    client_safe_mode = bool(ctx.get("client_safe_mode", False))
    active_bookmark_staff = ctx["active_bookmark_staff"]
    df = ctx["df"]
    desc_valid_ym = ctx["desc_valid_ym"]
    cached_staff_list = ctx["cached_staff_list"]
    cached_cust_to_staff_map = ctx["cached_cust_to_staff_map"]
    staff_target_master = ctx["staff_target_master"]
    customer_master_df = ctx["customer_master_df"]
    yayoi_kakuho_df = ctx["yayoi_kakuho_df"]
    member_default_min_map = ctx["member_default_min_map"]

    filtered = ctx["filtered"]
    ly_filtered = ctx["ly_filtered"]
    period_text = ctx["period_text"]
    date_mode = ctx["date_mode"]
    active_months_list = ctx["active_months_list"]
    limit_val = ctx["limit_val"]
    sel_staff = ctx["sel_staff"]
    prod_first_seen_dt = ctx["prod_first_seen_dt"]
    code_to_name = ctx["code_to_name"]
    total_sales = ctx.get("total_sales", 0)
    ym_start = ctx.get("ym_start", "")
    s_y = ctx.get("s_y")
    s_m = ctx.get("s_m")
    e_y = ctx.get("e_y")
    e_m = ctx.get("e_m")
    dt_s = ctx.get("dt_s")
    dt_e = ctx.get("dt_e")

    clear_all_app_caches = ctx["clear_all_app_caches"]
    ensure_inventory_masters = ctx["ensure_inventory_masters"]
    ensure_member_price_master = ctx["ensure_member_price_master"]
    load_saved_meeting_sheet_data = ctx["load_saved_meeting_sheet_data"]
    merge_and_save_meeting_sheet = ctx["merge_and_save_meeting_sheet"]
    render_clickable_customer_table = ctx["render_clickable_customer_table"]
    render_clickable_product_table = ctx["render_clickable_product_table"]
    render_clickable_staff_backlog_table = ctx["render_clickable_staff_backlog_table"]
    render_month_calendar_picker = ctx["render_month_calendar_picker"]
    render_universal_table = ctx["render_universal_table"]
    save_parquet_and_sync = ctx["save_parquet_and_sync"]
    show_customer_top10_dialog = ctx["show_customer_top10_dialog"]
    show_product_customers_dialog = ctx["show_product_customers_dialog"]
    show_product_inventory_dialog = ctx["show_product_inventory_dialog"]
    show_staff_backlog_dialog = ctx["show_staff_backlog_dialog"]
    show_staff_customers_sales_dialog = ctx.get("show_staff_customers_sales_dialog")
    render_mobile_other_views_footer = ctx.get("render_mobile_other_views_footer")

    def _finish_sales_view_stop():
        if is_mobile_view and callable(render_mobile_other_views_footer):
            render_mobile_other_views_footer(view_type)
        st.stop()

    def _render_empty_result_with_escape(key_prefix):
        st.info(f"該当期間（{period_text}）のデータがありません。期間を広げるか、絞り込み条件を解除してご確認ください。")
        ec1, ec2, _ = st.columns([1.3, 1.4, 2.3])
        with ec1:
            if st.button("📅 直近12ヶ月に広げる", type="primary", use_container_width=True, key=f"{key_prefix}_esc_12m"):
                st.session_state["_ana_expand_12m_req"] = True
                st.rerun()
        with ec2:
            if st.button("🔄 得意先・商品フィルタを外す", use_container_width=True, key=f"{key_prefix}_esc_clr"):
                st.session_state["_ana_reset_filters_req"] = True
                st.rerun()

    # ========================================================
    # ★ 🏢 得意先別ランキング
    # ========================================================
    if view_type == '🏢 得意先別ランキング':
        _cust_hdr1, _cust_hdr2 = st.columns([3.7, 1.5])
        with _cust_hdr1:
            _cust_sort_opts = ["販売金額", "数量"] if client_safe_mode else ["販売金額", "数量", "粗利額"]
            if st.session_state.get("cust_rank_sort_radio") not in _cust_sort_opts:
                st.session_state["cust_rank_sort_radio"] = "販売金額"
            _cust_sort_col = st.radio("🔃 並び替え", _cust_sort_opts, horizontal=True, key="cust_rank_sort_radio")
        group_cols = [c for c in ["得意先名", "担当者"] if c in filtered.columns]
        agg = filtered.groupby(group_cols).agg(販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"), 粗利額=("粗利額", "sum"), 取扱品目数=("商品コード", "nunique")).reset_index() if not filtered.empty else pd.DataFrame()
        if not agg.empty:
            agg["粗利率"] = agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
            agg["構成比"] = (agg["販売金額"] / total_sales * 100).round(2).map(lambda x: f"{x:.2f}%") if total_sales > 0 else "0.00%"
            agg = agg.sort_values(by=[_cust_sort_col, "販売金額"], ascending=[False, False])
            agg.insert(0, "順位", range(1, len(agg) + 1))
            if limit_val != "全件": agg = agg.head(int(limit_val))
            full_cust_df = agg[["順位", "得意先名", "担当者", "販売金額", "粗利額", "粗利率", "原価合計", "数量", "取扱品目数", "構成比"]].copy()
            if client_safe_mode:
                full_cust_df = mask_df_for_client_safe_mode(full_cust_df)
                show_df = agg[["順位", "得意先名", "販売金額", "数量"]].copy() if is_mobile_view else full_cust_df
            else:
                show_df = agg[["順位", "得意先名", "販売金額", "粗利額", "粗利率"]].copy() if is_mobile_view else full_cust_df
        else:
            full_cust_df, show_df = pd.DataFrame(), pd.DataFrame()

        with _cust_hdr2:
            if not full_cust_df.empty:
                st.download_button(label="📥 ランキングをExcel保存", data=lambda _d=full_cust_df: generate_excel_bytes(_d, "得意先別ランキング"), file_name=f"得意先別ランキング_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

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
                    if client_safe_mode and not side_prod_df.empty:
                        side_prod_df = mask_df_for_client_safe_mode(side_prod_df)
                    st.markdown(f"<div class='side-panel-header'>🎯 {target_side_cust} の購入商品内訳（全件）</div>", unsafe_allow_html=True)
                    if not side_prod_df.empty:
                        s_cnt, s_qty, s_amt = len(side_prod_df), int(side_prod_df["数量"].sum()), int(side_prod_df["販売金額"].sum())
                        sc1, sc2 = st.columns([2.6, 1.4])
                        with sc1:
                            st.markdown(f"<div class='total-card' style='margin-bottom:6px; padding:7px 12px; font-size:13px;'><b>該当品目数:</b> <span style='color:#1a73e8; font-weight:bold;'>{s_cnt:,} 品目</span> &nbsp;|&nbsp; <b>数量合計:</b> {s_qty:,} 個 &nbsp;|&nbsp; <b>売上合計:</b> <span style='color:#d93025; font-weight:bold;'>¥{s_amt:,}</span></div>", unsafe_allow_html=True)
                        with sc2:
                            st.download_button(label="📥 この得意先の内訳をExcel保存", data=lambda _d=side_prod_df, _c=target_side_cust: generate_excel_bytes(_d, f"{_c}_商品内訳"), file_name=f"得意先別商品内訳_{target_side_cust}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"dl_side_cust_{target_side_cust}")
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
            _render_empty_result_with_escape("cust_rank")
        _finish_sales_view_stop()

    # ========================================================
    # ★ 📦 商品別売上ランキング
    # ========================================================
    elif view_type == '📦 商品別売上ランキング':
        pr_c1, pr_c2, pr_c3 = st.columns([2.5, 1.4, 1.1])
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
            _prod_sort_opts = ["販売金額", "数量"] if client_safe_mode else ["販売金額", "数量", "粗利額"]
            if is_mobile_view and "prod_rank_sort_radio" not in st.session_state:
                st.session_state["prod_rank_sort_radio"] = "数量"
            if st.session_state.get("prod_rank_sort_radio") not in _prod_sort_opts:
                st.session_state["prod_rank_sort_radio"] = "数量" if is_mobile_view else "販売金額"
            prod_sort_col = st.radio("🔃 並び替え", _prod_sort_opts, horizontal=True, key="prod_rank_sort_radio")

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

                m_disp_base = mask_df_for_client_safe_mode(m_agg) if client_safe_mode else m_agg
                with pr_c3:
                    st.download_button(label="📥 月別推移Excel", data=lambda _d=m_disp_base: generate_excel_bytes(_d, "商品月別推移"), file_name=f"商品月別推移_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_prod_monthly_xlsx")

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
                _m_tbl_all = pd.concat([m_tot_row, m_agg.iloc[::-1].reset_index(drop=True)], ignore_index=True)
                if client_safe_mode:
                    _m_tbl_all = mask_df_for_client_safe_mode(_m_tbl_all)
                render_universal_table(_m_tbl_all, max_h=480)
            else:
                st.info("該当期間のデータがありません。")
            _finish_sales_view_stop()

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
                mob_cols = ["順位", "商品コード", "商品名", "数量", "販売金額", "導入社数", "粗利率"]
                show_df = agg[[c for c in mob_cols if c in agg.columns]].copy() if is_mobile_view else full_prod_df
                if client_safe_mode:
                    full_prod_df = mask_df_for_client_safe_mode(full_prod_df)
                    show_df = mask_df_for_client_safe_mode(show_df)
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
                if client_safe_mode:
                    full_prod_df = mask_df_for_client_safe_mode(full_prod_df)
                    show_df = mask_df_for_client_safe_mode(show_df)
        else:
            full_prod_df, show_df, tot_sku_cnt = pd.DataFrame(), pd.DataFrame(), 0

        with pr_c3:
            if not full_prod_df.empty:
                _xl_title = "商品別売上ランキング_SKU合算" if is_sku_total_mode else "商品別売上ランキング_得意先別"
                st.download_button(label="📥 Excelで保存", data=lambda _d=full_prod_df, _t=_xl_title: generate_excel_bytes(_d, _t), file_name=f"{_xl_title}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

        if not show_df.empty:
            if is_sku_total_mode and not client_safe_mode:
                st.caption("💡 **「🔍 商品コード」** クリックで **在庫・確保数詳細**、**「🏢 導入社数」** クリックで **導入会社一覧（販売数・売上合計金額）** がポップアップ表示されます。")
            else:
                st.caption("💡 表内の **「🔍 商品コード」** をクリック（またはタップ）すると、その商品の **「ロジザード現在庫・弥生確保数・発注検討ステータス詳細」** がポップアップ表示されます。")
            clicked_prod = render_clickable_product_table(
                show_df,
                comp_key=f"prod_rank_clickable_tbl_{'sku' if is_sku_total_mode else 'det'}",
                max_h=600,
                clickable_cust_count=(is_sku_total_mode and not client_safe_mode),
                two_line_sku_name=is_mobile_view,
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
            _render_empty_result_with_escape("prod_rank")
        _finish_sales_view_stop()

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
                    b2b_cache_path, os.path.getmtime(b2b_cache_path), os.path.getsize(b2b_cache_path), len(df),
                    _cust_to_staff_map=cached_cust_to_staff_map,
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
                _, _, yayoi_kakuho_df, _ = ensure_inventory_masters()
                _, member_default_min_map = ensure_member_price_master()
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
            if client_safe_mode:
                show_st_df = mask_df_for_client_safe_mode(show_st_df)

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
                _st_prof_part = "" if client_safe_mode else f" &nbsp;|&nbsp; <b>粗利合計:</b> <span style='color:#15803d; font-weight:bold;'>¥{tot_prof:,}</span>"
                st.markdown(
                    f"<div class='total-card' style='margin-bottom:0;'>"
                    f"<b>確定売上合計:</b> <span style='color:#1e3a8a; font-size:17px; font-weight:900;'>¥{total_sales:,}</span> (達成率: <b>{tot_ach}</b>) &nbsp;|&nbsp; "
                    f"<b>⏳ 未出荷注文残:</b> <span style='color:#c2410c; font-weight:bold;'>+¥{tot_backlog:,}</span> &nbsp;|&nbsp; "
                    f"<b>🚀 注文残出荷時の着地見込:</b> <span style='color:#15803d; font-size:17px; font-weight:900;'>¥{tot_forecast:,}</span> (見込達成率: <b style='color:#2563eb;'>{tot_fc_ach}</b>) &nbsp;|&nbsp; "
                    f"<b>期間目標:</b> ¥{tot_tgt:,}{_st_prof_part}"
                    f"</div>",
                    unsafe_allow_html=True
                )
            with c_sum2:
                st.download_button(label="📥 Excelで保存", data=lambda _d=show_st_df: generate_excel_bytes(_d, "担当者別分析"), file_name=f"担当者別売上分析_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            st.write("")
            st.caption("💡 表内の **「💰 販売金額」** をクリックするとその担当者の **会社別売れ数・売上内訳POP**、**「🔍 未出荷注文残」** をクリックすると **未出荷注文一覧・商品明細POP** が開きます（下の内訳パネルでも全員分を横断検索・Excel保存できます）。")
            clicked_st_bl = render_clickable_staff_backlog_table(
                show_st_df,
                comp_key="staff_backlog_clickable_tbl_v1",
                max_h=480,
                clickable_sales_amount=True,
            )
            if clicked_st_bl and isinstance(clicked_st_bl, dict) and clicked_st_bl.get("staff"):
                last_st_bl_ts = st.session_state.get("_last_staff_bl_click_ts", 0)
                cur_st_bl_ts = clicked_st_bl.get("ts", 0)
                if cur_st_bl_ts != last_st_bl_ts:
                    st.session_state["_last_staff_bl_click_ts"] = cur_st_bl_ts
                    _clk_action = str(clicked_st_bl.get("action") or "backlog")
                    _clk_staff = clicked_st_bl["staff"]
                    if _clk_action == "sales" and show_staff_customers_sales_dialog is not None:
                        _st_sub_df = (
                            filtered[filtered["担当者"] == _clk_staff]
                            if (not filtered.empty and "担当者" in filtered.columns)
                            else pd.DataFrame()
                        )
                        show_staff_customers_sales_dialog(_clk_staff, _st_sub_df, period_text)
                    else:
                        show_staff_backlog_dialog(
                            _clk_staff,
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
                            w_ord["得意先名"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_ord["受注ID"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_ord["EC注文番号"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_ord["商品概要"].str.contains(k_b, case=False, na=False, regex=False)
                        ]
                    if not w_ex.empty:
                        w_ex = w_ex[
                            w_ex["得意先名"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_ex["受注ID"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_ex["EC注文番号"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_ex["商品概要"].str.contains(k_b, case=False, na=False, regex=False)
                        ]
                    if not w_det.empty:
                        w_det = w_det[
                            w_det["得意先名"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_det["受注ID"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_det["商品コード"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_det["商品名"].str.contains(k_b, case=False, na=False, regex=False)
                        ]
                    if not w_kk.empty:
                        w_kk = w_kk[
                            w_kk["得意先名"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_kk["受注番号"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_kk["商品コード"].str.contains(k_b, case=False, na=False, regex=False)
                            | w_kk["商品名"].str.contains(k_b, case=False, na=False, regex=False)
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
                            st.download_button("📥 伝票一覧Excel", data=lambda _d=o_disp: generate_excel_bytes(_d, "未出荷伝票一覧"), file_name=f"未出荷注文残_伝票一覧_{_now_jst_safe().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_panel_bl_ord")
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
                            st.download_button("📥 商品明細Excel", data=lambda _d=d_disp: generate_excel_bytes(_d, "未出荷商品明細"), file_name=f"未出荷注文残_商品明細_{_now_jst_safe().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_panel_bl_det")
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
            _render_empty_result_with_escape("staff_rank")
        _finish_sales_view_stop()

    # ========================================================
    # ★ ✨ 新商品売上分析（直近1年）
    # ========================================================
    elif view_type == '✨ 新商品売上分析（直近1年）':
        st.markdown(f"#### ✨ 新商品売上分析（{period_text}）")
        st.caption("※全データ履歴の中で「初回売上日」が直近1年以内の新商品のみを自動抽出しています。")
        if not filtered.empty:
            c_sort1, c_sort2, c_sort3 = st.columns([1.8, 1.8, 1.4])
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
            if client_safe_mode:
                show_np_df = mask_df_for_client_safe_mode(show_np_df)

            with c_sort3:
                st.download_button(label="📥 Excelで保存", data=lambda _d=show_np_df: generate_excel_bytes(_d, "新商品売上分析"), file_name=f"新商品売上分析_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            render_universal_table(show_np_df)
        else:
            _render_empty_result_with_escape("new_prod")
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

        st.download_button(label=f"📥 上位社 売上比較シート（{target_meeting_ym}）をExcel保存", data=lambda _c=cards_data, _ym=target_meeting_ym: generate_meeting_comparison_excel(_c, _ym), file_name=f"営業会議_上位社売上比較シート_{target_meeting_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_btn_meeting_comp_v3")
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

        res_m_df_tot, title_sheet = build_meeting_top_customers_summary_df(
            df, target_meeting_ym, sel_staff=sel_staff_tc, top_n=meeting_cust_count
        )

        st.download_button(label=f"📥 上位客先別売上実績（{target_meeting_ym}）をExcel保存", data=lambda _r=res_m_df_tot, _t=title_sheet: generate_meeting_top_cust_excel(_r, _t), file_name=f"営業会議_{title_sheet}_{target_meeting_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_btn_top_cust_v3")
        st.markdown(f"### {title_sheet}（担当: {sel_staff_tc}）")
        render_universal_table(res_m_df_tot)
        st.stop()

    # ========================================================
    # ★ 📈 商品別 前年実績比較
    # ========================================================
    elif view_type == '📈 商品別 前年実績比較':
        yp_r1, yp_r2 = st.columns([3.9, 1.2])
        with yp_r1:
            _cp_sort = st.radio("🔃 並び替え", ["当年売上（高い順）", "📈 増減額（アップ順）", "📉 増減額（ダウン順）", "前年売上（高い順）", "当年数量（多い順）"], horizontal=True, key="yoy_prod_sort_radio")
        full_cp, show_cp, _yp_sum = build_yoy_product_comparison_df(
            filtered, ly_filtered, code_to_name, sort_mode=_cp_sort, limit_val=limit_val
        )
        if not full_cp.empty:
            tot_cy_p = _yp_sum["tot_cy"]
            tot_ly_p = _yp_sum["tot_ly"]
            tot_cy_qp = _yp_sum["tot_cy_qty"]
            tot_ly_qp = _yp_sum["tot_ly_qty"]
            tot_diff_p = _yp_sum["tot_diff"]
            tot_yoy_p = _yp_sum["tot_yoy"]

            if client_safe_mode:
                full_cp = mask_df_for_client_safe_mode(full_cp)
                show_cp = mask_df_for_client_safe_mode(show_cp)
            with yp_r2:
                st.download_button("📥 Excelで保存", data=lambda _d=full_cp: generate_excel_bytes(_d, "商品別前年比較"), file_name=f"商品別前年比較_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_yoy_prod_xlsx")
            st.markdown(f"<div class='total-card' style='margin-bottom:6px; font-size:15px;'><b>全 {len(full_cp):,} 品番計:</b> 当年 <b style='font-size:17px;'>¥{tot_cy_p:,}</b>（{tot_cy_qp:,}個） &nbsp;｜&nbsp; 前年 <b style='font-size:16px;'>¥{tot_ly_p:,}</b>（{tot_ly_qp:,}個） &nbsp;｜&nbsp; 増減 <span style='color:{'#dc2626' if tot_diff_p < 0 else '#15803d'}; font-weight:900; font-size:17px;'>{tot_diff_p:+,}円</span>（前年比 <b style='font-size:16px;'>{tot_yoy_p}</b>）</div>", unsafe_allow_html=True)
            render_universal_table(show_cp)
        else:
            _render_empty_result_with_escape("yoy_prod")
        st.stop()

    # ========================================================
    # ★ 📊 得意先別 前年実績比較
    # ========================================================
    elif view_type == '📊 得意先別 前年実績比較':
        yc_r1, yc_r2 = st.columns([3.9, 1.2])
        with yc_r1:
            _cc_sort = st.radio("🔃 並び替え", ["当年売上（高い順）", "📈 増減額（アップ順）", "📉 増減額（ダウン順）", "前年売上（高い順）", "当年数量（多い順）"], horizontal=True, key="yoy_cust_sort_radio")
        full_cc, show_cc, _yc_sum = build_yoy_customer_comparison_df(
            filtered, ly_filtered, sort_mode=_cc_sort, limit_val=limit_val
        )
        if not full_cc.empty:
            tot_cy_c = _yc_sum["tot_cy"]
            tot_ly_c = _yc_sum["tot_ly"]
            tot_cy_qc = _yc_sum["tot_cy_qty"]
            tot_ly_qc = _yc_sum["tot_ly_qty"]
            tot_diff_c = _yc_sum["tot_diff"]
            tot_yoy_c = _yc_sum["tot_yoy"]

            if client_safe_mode:
                full_cc = mask_df_for_client_safe_mode(full_cc)
                show_cc = mask_df_for_client_safe_mode(show_cc)
            with yc_r2:
                st.download_button("📥 Excelで保存", data=lambda _d=full_cc: generate_excel_bytes(_d, "得意先別前年比較"), file_name=f"得意先別前年比較_{datetime.now().strftime('%Y%m%d')}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_yoy_cust_xlsx")
            st.markdown(f"<div class='total-card' style='margin-bottom:6px; font-size:15px;'><b>全 {len(full_cc):,} 社計:</b> 当年 <b style='font-size:17px;'>¥{tot_cy_c:,}</b>（{tot_cy_qc:,}個） &nbsp;｜&nbsp; 前年 <b style='font-size:16px;'>¥{tot_ly_c:,}</b>（{tot_ly_qc:,}個） &nbsp;｜&nbsp; 増減 <span style='color:{'#dc2626' if tot_diff_c < 0 else '#15803d'}; font-weight:900; font-size:17px;'>{tot_diff_c:+,}円</span>（前年比 <b style='font-size:16px;'>{tot_yoy_c}</b>）</div>", unsafe_allow_html=True)
            render_universal_table(show_cc)
        else:
            _render_empty_result_with_escape("yoy_cust")
        st.stop()
