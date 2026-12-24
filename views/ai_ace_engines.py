# -*- coding: utf-8 -*-
"""
🏆 AI営業参謀 エース完全体エンジン群（完全無料・ローカル確定集計）
  1) 売上が上がったところ＆下がったところ 同時比較エンジン（会話2手目引き継ぎ対応）
  2) 得意先名クリック → 360°得意先攻略カルテ（内訳・リピート切れ・提案済未稼働・未提案・値上げ候補）
  3) 🔥 商談前「1分ブリーフ」作成エンジン
  4) 💰 単価バラつき・安売りチェック（価格統制モニター）
  5) 🔗 一緒に売れる商品（ついで買い・クロスセル自動発掘）
  6) 📅 来月・再来月の「季節先取りヒット予告」
  7) 🖱️ クリック対応AIテーブル（得意先名／商品コードクリックで即攻略カルテを展開）
"""
import html as _html
import math
import numbers
import re
import unicodedata

import pandas as pd
try:
    import plotly.graph_objects as go
except Exception:
    go = None
import streamlit as st

from core.normalizers import _exclude_smilekids_cust, _now_jst_safe, clean_num
from exports.assistant_pptx_export import generate_sales_assistant_pptx_bytes


def _norm_txt(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = unicodedata.normalize("NFKC", str(val)).lower()
    s = s.replace("株式会社", "㈱").replace("(株)", "㈱").replace("有限会社", "㈲").replace("(有)", "㈲")
    return re.sub(r'[\s\u3000\xa0]+', '', s)


def _df_to_md(df_in, max_rows=30):
    if df_in is None or df_in.empty:
        return "（該当なし）"
    sub = df_in.head(max_rows)
    cols = [str(c) for c in sub.columns]
    lines = ["| " + " | ".join(cols) + " |", "| " + " | ".join(["---"] * len(cols)) + " |"]
    for row in sub.itertuples(index=False):
        lines.append("| " + " | ".join(str(v).replace("|", "｜").replace("\n", " ") for v in row) + " |")
    return "\n".join(lines)


def _filter_df_by_prod_scope(
    df_in,
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    sku_norm_pairs=None,
    pname_norm_pairs=None,
):
    """商品名キーワード・品番の絞り込み（ai_assistant_view と完全同一基準）"""
    if df_in is None or df_in.empty:
        return df_in
    ex_set = {str(x).upper() for x in (exact_skus or []) if x}
    px_list = [str(x).upper() for x in (prefix_skus or []) if x]
    kws = list(product_keywords or [])
    if not ex_set and not px_list and not kws:
        return df_in

    mask = pd.Series(False, index=df_in.index)
    if ex_set:
        mask = mask | df_in["商品コード"].astype(str).str.upper().isin(ex_set)
    if px_list:
        s_up = df_in["商品コード"].astype(str).str.upper()
        for px in px_list:
            mask = mask | s_up.str.startswith(px)
    if kws:
        def _clause_ok(norm_s, cl):
            if isinstance(cl, tuple):
                return any(_norm_txt(x) in norm_s for x in cl if x)
            return _norm_txt(cl) in norm_s

        if sku_norm_pairs:
            hit_skus = {sk for sk, n_s in sku_norm_pairs if all(_clause_ok(n_s, cl) for cl in kws)}
            mask = mask | df_in["商品コード"].astype(str).isin(hit_skus)
        else:
            comb = (df_in["商品コード"].astype(str) + " " + df_in["商品名"].astype(str)).map(_norm_txt)
            kw_m = pd.Series(True, index=df_in.index)
            for cl in kws:
                if isinstance(cl, tuple):
                    sub_m = pd.Series(False, index=df_in.index)
                    for alt in cl:
                        an = _norm_txt(alt)
                        if an:
                            sub_m = sub_m | comb.str.contains(re.escape(an), na=False)
                    kw_m = kw_m & sub_m
                else:
                    kn = _norm_txt(cl)
                    if kn:
                        kw_m = kw_m & comb.str.contains(re.escape(kn), na=False)
            mask = mask | kw_m
    return df_in[mask]


def _format_prod_scope_label(exact_skus=None, prefix_skus=None, product_keywords=None):
    parts = []
    if exact_skus:
        parts.append("・".join(list(exact_skus)[:3]))
    if prefix_skus:
        parts.append("・".join(f"{x}系" for x in list(prefix_skus)[:2]))
    if product_keywords:
        kw_s = []
        for cl in product_keywords:
            if isinstance(cl, tuple):
                kw_s.append("/".join(str(x) for x in cl[:2]))
            else:
                kw_s.append(str(cl))
        parts.append("×".join(kw_s[:3]))
    return " ".join(parts)


# =====================================================================
# 1) 📈📉 売上が上がったところ＆下がったところ 同時比較エンジン（会話2手目対応！）
# =====================================================================
def execute_trend_both_query(
    metric,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    target_customers=None,
    cust_disp="",
    staff_filter="",
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    sku_norm_pairs=None,
    pname_norm_pairs=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    top_n=None,
    exclude_smilekids=False,
):
    """
    「電池チェッカー → ここ1年で売上が上がったところと下がったところを確認したい」のように、
    直前の商品/会社条件を引き継いだまま『伸びた得意先・落ちた得意先・伸びた商品・落ちた商品』を1画面4タブで同時比較！
    """
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "増減同時分析", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    sub = base_df
    if target_customers:
        sub = sub[sub["得意先名"].isin(target_customers)]
    if staff_filter:
        sub = sub[sub["担当者"] == staff_filter]
    sub = _filter_df_by_prod_scope(
        sub,
        exact_skus=exact_skus,
        prefix_skus=prefix_skus,
        product_keywords=product_keywords,
        sku_norm_pairs=sku_norm_pairs,
        pname_norm_pairs=pname_norm_pairs,
    )

    cur_df = sub[(sub["年月"] >= s_ym) & (sub["年月"] <= e_ym)]
    ly_df = sub[(sub["年月"] >= ly_s_ym) & (sub["年月"] <= ly_e_ym)]

    is_qty = (metric == "qty")
    diff_col = "数量増減" if is_qty else "売上増減"
    met_ja = "売れ数" if is_qty else "売上"
    lim = int(top_n) if top_n else 40
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}

    scope_parts = []
    if cust_disp:
        scope_parts.append(cust_disp)
    if staff_filter:
        scope_parts.append(f"{staff_filter}担当")
    p_lbl = _format_prod_scope_label(exact_skus, prefix_skus, product_keywords)
    if p_lbl:
        scope_parts.append(f"「{p_lbl}」")
    scope_lbl = " × ".join(scope_parts) if scope_parts else "全社"

    # A) 得意先別の前年比較（伸長・減少の両方を作成！）
    c_cur = cur_df.groupby("得意先名", as_index=False).agg(
        担当者=("担当者", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")
    ) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "担当者", "当年数量", "当年売上", "当年粗利"])
    c_ly = ly_df.groupby("得意先名", as_index=False).agg(
        担当者_前年=("担当者", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")
    ) if not ly_df.empty else pd.DataFrame(columns=["得意先名", "担当者_前年", "前年数量", "前年売上"])
    c_mrg = pd.merge(c_cur, c_ly, on="得意先名", how="outer").fillna(0)

    c_up = pd.DataFrame()
    c_dn = pd.DataFrame()
    if not c_mrg.empty:
        c_mrg["担当者"] = c_mrg.apply(lambda r: r["担当者"] if r["担当者"] not in (0, "0", "") else str(r.get("担当者_前年", "")), axis=1)
        for ci in ("当年数量", "当年売上", "当年粗利", "前年数量", "前年売上"):
            c_mrg[ci] = c_mrg[ci].astype(int)
        c_mrg["売上増減"] = c_mrg["当年売上"] - c_mrg["前年売上"]
        c_mrg["数量増減"] = c_mrg["当年数量"] - c_mrg["前年数量"]
        c_mrg["前年比"] = c_mrg.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "0%"), axis=1)
        c_mrg["粗利率"] = c_mrg.apply(lambda r: f"{(r['当年粗利']/r['当年売上']*100):.1f}%" if r["当年売上"] > 0 else "-", axis=1)

        # 上位得意先の増減要因品番を特定
        def _attach_cust_driver(df_part, is_down_flag):
            if df_part.empty:
                return df_part
            df_p = df_part.copy()
            top_cs = df_p["得意先名"].head(25).tolist()
            drv_map = {}
            if top_cs:
                sc = cur_df[cur_df["得意先名"].isin(top_cs)].groupby(["得意先名", "商品コード"])["金額" if not is_qty else "数量"].sum() if not cur_df.empty else pd.Series(dtype=float)
                sl = ly_df[ly_df["得意先名"].isin(top_cs)].groupby(["得意先名", "商品コード"])["金額" if not is_qty else "数量"].sum() if not ly_df.empty else pd.Series(dtype=float)
                idx_u = sc.index.union(sl.index)
                ddf = sc.reindex(idx_u, fill_value=0) - sl.reindex(idx_u, fill_value=0)
                unit = "個" if is_qty else "円"
                for cn in top_cs:
                    if cn in ddf.index.get_level_values(0):
                        s_c = ddf.loc[cn]
                        s_c = s_c[s_c < 0].sort_values(ascending=True).head(2) if is_down_flag else s_c[s_c > 0].sort_values(ascending=False).head(2)
                        drv_map[cn] = " ／ ".join([f"{k}({int(v):+,}{unit})" for k, v in s_c.items()])
            col_nm = "主な減少要因（品番）" if is_down_flag else "主な伸長要因（品番）"
            df_p[col_nm] = df_p["得意先名"].map(lambda x: drv_map.get(x, "-"))
            df_p.insert(0, "順位", range(1, len(df_p) + 1))
            return df_p[["順位", "得意先名", "担当者", "当年売上", "前年売上", "売上増減", "前年比", "当年数量", "数量増減", "粗利率", col_nm]]

        c_up_raw = c_mrg[c_mrg[diff_col] > 0].sort_values(diff_col, ascending=False).head(lim).reset_index(drop=True)
        c_dn_raw = c_mrg[c_mrg[diff_col] < 0].sort_values(diff_col, ascending=True).head(lim).reset_index(drop=True)
        c_up = _attach_cust_driver(c_up_raw, False)
        c_dn = _attach_cust_driver(c_dn_raw, True)

    # B) 商品別の前年比較（伸長・減少の両方を作成！）
    p_cur = cur_df.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")
    ) if not cur_df.empty else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    p_ly = ly_df.groupby("商品コード", as_index=False).agg(
        商品名_前年=("商品名", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")
    ) if not ly_df.empty else pd.DataFrame(columns=["商品コード", "商品名_前年", "前年数量", "前年売上"])
    p_mrg = pd.merge(p_cur, p_ly, on="商品コード", how="outer").fillna(0)

    p_up = pd.DataFrame()
    p_dn = pd.DataFrame()
    if not p_mrg.empty:
        p_mrg["商品名"] = p_mrg.apply(lambda r: r["商品名"] if r["商品名"] not in (0, "0", "") else str(r.get("商品名_前年", r["商品コード"])), axis=1)
        for ci in ("当年数量", "当年売上", "当年粗利", "前年数量", "前年売上"):
            p_mrg[ci] = p_mrg[ci].astype(int)
        p_mrg["売上増減"] = p_mrg["当年売上"] - p_mrg["前年売上"]
        p_mrg["数量増減"] = p_mrg["当年数量"] - p_mrg["前年数量"]
        p_mrg["前年比"] = p_mrg.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "0%"), axis=1)
        p_mrg["粗利率"] = p_mrg.apply(lambda r: f"{(r['当年粗利']/r['当年売上']*100):.1f}%" if r["当年売上"] > 0 else "-", axis=1)

        def _attach_prod_driver(df_part, is_down_flag):
            if df_part.empty:
                return df_part
            df_p = df_part.copy()
            top_ss = df_p["商品コード"].head(20).tolist()
            drv_map = {}
            if top_ss:
                sc = cur_df[cur_df["商品コード"].isin(top_ss)].groupby(["商品コード", "得意先名"])["金額" if not is_qty else "数量"].sum() if not cur_df.empty else pd.Series(dtype=float)
                sl = ly_df[ly_df["商品コード"].isin(top_ss)].groupby(["商品コード", "得意先名"])["金額" if not is_qty else "数量"].sum() if not ly_df.empty else pd.Series(dtype=float)
                idx_u = sc.index.union(sl.index)
                ddf = sc.reindex(idx_u, fill_value=0) - sl.reindex(idx_u, fill_value=0)
                unit = "個" if is_qty else "円"
                for sk in top_ss:
                    if sk in ddf.index.get_level_values(0):
                        s_s = ddf.loc[sk]
                        s_s = s_s[s_s < 0].sort_values(ascending=True).head(2) if is_down_flag else s_s[s_s > 0].sort_values(ascending=False).head(2)
                        drv_map[sk] = " ／ ".join([f"{str(k).replace('株式会社','㈱')[:10]}({int(v):+,}{unit})" for k, v in s_s.items()])
            col_nm = "主な減少要因（得意先）" if is_down_flag else "主な伸長要因（得意先）"
            df_p[col_nm] = df_p["商品コード"].map(lambda x: drv_map.get(x, "-"))
            if logi:
                df_p["有効フリー在庫"] = df_p["商品コード"].map(
                    lambda sk: int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0))
                )
            else:
                df_p["有効フリー在庫"] = "-"
            df_p.insert(0, "順位", range(1, len(df_p) + 1))
            return df_p[["順位", "商品コード", "商品名", "当年売上", "前年売上", "売上増減", "前年比", "当年数量", "数量増減", "粗利率", "有効フリー在庫", col_nm]]

        p_up = _attach_prod_driver(p_mrg[p_mrg[diff_col] > 0].sort_values(diff_col, ascending=False).head(lim).reset_index(drop=True), False)
        p_dn = _attach_prod_driver(p_mrg[p_mrg[diff_col] < 0].sort_values(diff_col, ascending=True).head(lim).reset_index(drop=True), True)

    cur_tot = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    ly_tot = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    net_diff = cur_tot - ly_tot
    yoy_s = f"{(cur_tot / ly_tot * 100):.1f}%" if ly_tot > 0 else ("新規" if cur_tot > 0 else "-")
    up_amt = int(c_up["売上増減"].sum()) if not c_up.empty else 0
    dn_amt = int(c_dn["売上増減"].sum()) if not c_dn.empty else 0

    insights = [
        f"**{scope_lbl}（{period_label}）の増減全体像**：当年売上 **¥{cur_tot:,}**（前年 ¥{ly_tot:,} ／ 前年比 **{yoy_s}** ／ 差額 **{net_diff:+,}円**）。",
        f"**伸長 vs 減少バランス**：上がった得意先 **{len(c_up):,}社（+{up_amt:,}円）** ／ 下がった得意先 **{len(c_dn):,}社（{dn_amt:+,}円）**。",
    ]
    if not c_up.empty:
        u1 = c_up.iloc[0]
        insights.append(f"**最も伸びた得意先**：**{u1['得意先名']}**（担当：{u1['担当者']} ／ **{int(u1['売上増減']):+,}円**・前年比 {u1['前年比']} ／ 要因：{u1['主な伸長要因（品番）']}）。")
    if not c_dn.empty:
        d1 = c_dn.iloc[0]
        insights.append(f"**最も下がった得意先（要フォロー1位）**：**{d1['得意先名']}**（担当：{d1['担当者']} ／ **{int(d1['売上増減']):+,}円**・前年比 {d1['前年比']} ／ 要因：{d1['主な減少要因（品番）']}）。")

    kpis = [
        {"label": f"合計{met_ja}増減（純増減）", "value": f"{net_diff:+,} 円", "sub": f"当年 ¥{cur_tot:,}（前年比 {yoy_s}）"},
        {"label": "📈 売上が上がった得意先", "value": f"{len(c_up):,} 社", "sub": f"伸長額合計 +{up_amt:,}円"},
        {"label": "📉 売上が下がった得意先", "value": f"{len(c_dn):,} 社", "sub": f"減少額合計 {dn_amt:+,}円"},
        {"label": "要フォロー1位 得意先", "value": str(c_dn.iloc[0]["得意先名"])[:10] if not c_dn.empty else "-", "sub": f"{int(c_dn.iloc[0]['売上増減']):+,}円" if not c_dn.empty else "-"},
    ]

    tabs = []
    if not c_up.empty:
        tabs.append((f"📈 上がった得意先（{len(c_up):,}社）", c_up))
    if not c_dn.empty:
        tabs.append((f"📉 下がった得意先（{len(c_dn):,}社）", c_dn))
    if not p_up.empty:
        tabs.append((f"📈 上がった商品（{len(p_up):,}品番）", p_up))
    if not p_dn.empty:
        tabs.append((f"📉 下がった商品（{len(p_dn):,}品番）", p_dn))

    main_df = c_up if not c_up.empty else (c_dn if not c_dn.empty else p_up)
    top_custs = (c_dn["得意先名"].head(5).tolist() if not c_dn.empty else []) + (c_up["得意先名"].head(5).tolist() if not c_up.empty else [])
    top_skus = (p_up["商品コード"].head(5).tolist() if not p_up.empty else []) + (p_dn["商品コード"].head(5).tolist() if not p_dn.empty else [])

    return {
        "title": f"{scope_lbl}_増減同時比較",
        "pptx_title": f"{scope_lbl} 売上伸長＆減少 同時分析（{period_label}）",
        "period_label": period_label,
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": list(dict.fromkeys(top_custs))[:10],
        "top_skus": list(dict.fromkeys(top_skus))[:10],
        "next_actions": [],
        "summary_md": f"### 📈📉 【{scope_lbl}】売上が上がったところ＆下がったところ同時分析（{period_label}）",
        "summary_rows": [("対象", scope_lbl), ("期間", period_label), ("当年売上", cur_tot), ("前年売上", ly_tot), ("純増減", net_diff), ("伸長社数", len(c_up)), ("減少社数", len(c_dn))],
        "df": main_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# 売上増減同時分析：{scope_lbl}（{period_label}）\n\n## 上がった得意先\n{_df_to_md(c_up, 25)}\n\n## 下がった得意先\n{_df_to_md(c_dn, 25)}\n\n## 上がった商品\n{_df_to_md(p_up, 25)}\n\n## 下がった商品\n{_df_to_md(p_dn, 25)}",
    }


# =====================================================================
# 2) 💰 単価バラつき・安売りチェック（価格統制モニター）
# =====================================================================
def execute_price_dispersion_audit_query(
    df,
    s_ym,
    e_ym,
    period_label,
    *,
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    customer_filter="",
    staff_filter="",
    sku_norm_pairs=None,
    pname_norm_pairs=None,
    member_default_min_map=None,
    cost_master_dict=None,
    top_n=None,
    exclude_smilekids=False,
):
    """
    同じ品番なのに得意先によって卸単価が安すぎるケース（全社平均卸単価や最低ロット基準より10%以上割安）を自動発見し、
    標準単価へ引き戻した場合の『増益インパクト試算（円）』まで算出する価格統制モニター！
    """
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "単価バラつきチェック", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    cur = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)]
    cur = cur[(cur["数量"] > 0) & (cur["金額"] > 0)]
    cur = _filter_df_by_prod_scope(
        cur,
        exact_skus=exact_skus,
        prefix_skus=prefix_skus,
        product_keywords=product_keywords,
        sku_norm_pairs=sku_norm_pairs,
        pname_norm_pairs=pname_norm_pairs,
    )
    if cur.empty:
        return {"title": "単価バラつきチェック", "summary_md": "対象期間・条件に該当する売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    # まず全社ベースで品番別平均卸単価を算出
    sku_avg = cur.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"),
        全社数量=("数量", "sum"),
        全社金額=("金額", "sum"),
        導入社数=("得意先名", "nunique"),
    )
    sku_avg["全社平均単価"] = (sku_avg["全社金額"] / sku_avg["全社数量"].replace(0, 1)).round().astype(int)
    avg_map = dict(zip(sku_avg["商品コード"], sku_avg["全社平均単価"]))

    # 得意先×品番ごとの実売単価を集計
    cs = cur.groupby(["商品コード", "商品名", "得意先名"], as_index=False).agg(
        担当者=("担当者", "last"),
        数量=("数量", "sum"),
        販売金額=("金額", "sum"),
        粗利額=("粗利額", "sum"),
    )
    cs["実売平均単価"] = (cs["販売金額"] / cs["数量"].replace(0, 1)).round().astype(int)
    cs["全社平均単価"] = cs["商品コード"].map(avg_map).fillna(0).astype(int)
    min_map = member_default_min_map or {}
    cs["基準最低単価"] = cs["商品コード"].map(lambda sk: int(clean_num(min_map.get(sk, 0))))
    cs["基準単価"] = cs.apply(lambda r: max(r["全社平均単価"], r["基準最低単価"]) if r["基準最低単価"] > 0 else r["全社平均単価"], axis=1)
    cs["単価乖離率"] = cs.apply(lambda r: round((r["実売平均単価"] - r["基準単価"]) / r["基準単価"] * 100.0, 1) if r["基準単価"] > 0 else 0.0, axis=1)
    cs["粗利率"] = cs.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    cs["単価是正増益試算"] = cs.apply(lambda r: max(0, int((r["基準単価"] - r["実売平均単価"]) * r["数量"])), axis=1)

    if customer_filter:
        cs = cs[cs["得意先名"] == customer_filter]
    if staff_filter:
        cs = cs[cs["担当者"] == staff_filter]

    # 安売りアラート（基準単価より10%以上安く、かつ是正インパクトが大きい順）
    under = cs[(cs["単価乖離率"] <= -10.0) & (cs["数量"] >= 5)].copy()
    under = under.sort_values(["単価是正増益試算", "単価乖離率"], ascending=[False, True]).reset_index(drop=True)
    lim = int(top_n) if top_n else 60
    under = under.head(lim).reset_index(drop=True)
    if not under.empty:
        under["単価乖離"] = under["単価乖離率"].map(lambda x: f"{x:+.1f}%")
        under.insert(0, "順位", range(1, len(under) + 1))
        under_disp = under[["順位", "得意先名", "担当者", "商品コード", "商品名", "数量", "実売平均単価", "全社平均単価", "基準最低単価", "単価乖離", "粗利率", "単価是正増益試算"]]
    else:
        under_disp = pd.DataFrame()

    # 品番ごとの最高値 vs 最安値 格差ランキング（2社以上購入している品番）
    sku_spread = cs.groupby(["商品コード", "商品名"], as_index=False).agg(
        購入社数=("得意先名", "nunique"),
        最高単価=("実売平均単価", "max"),
        最安単価=("実売平均単価", "min"),
        平均単価=("実売平均単価", "mean"),
        販売金額=("販売金額", "sum"),
    )
    sku_spread = sku_spread[sku_spread["購入社数"] >= 2].copy()
    if not sku_spread.empty:
        sku_spread["平均単価"] = sku_spread["平均単価"].round().astype(int)
        sku_spread["単価差"] = sku_spread["最高単価"] - sku_spread["最安単価"]
        sku_spread["格差率"] = sku_spread.apply(lambda r: f"{(r['単価差']/r['最高単価']*100):.1f}%" if r["最高単価"] > 0 else "0%", axis=1)
        sku_spread = sku_spread.sort_values(["単価差", "販売金額"], ascending=[False, False]).head(lim).reset_index(drop=True)
        sku_spread.insert(0, "順位", range(1, len(sku_spread) + 1))
        sku_spread = sku_spread[["順位", "商品コード", "商品名", "購入社数", "最高単価", "平均単価", "最安単価", "単価差", "格差率", "販売金額"]]

    tot_gain = int(under_disp["単価是正増益試算"].sum()) if not under_disp.empty else 0
    scope_lbl = _format_prod_scope_label(exact_skus, prefix_skus, product_keywords) or customer_filter or (f"{staff_filter}担当" if staff_filter else "全社")
    insights = [
        f"**価格統制・安売り診断（{scope_lbl}／{period_label}）**：基準単価より10%以上安く出ている取引が **{len(under_disp):,}件**。標準単価へ是正した場合の増益インパクト合計は **+¥{tot_gain:,}** です。",
    ]
    if not under_disp.empty:
        u1 = under_disp.iloc[0]
        insights.append(
            f"**最優先の価格見直し案件**：**{u1['得意先名']}**（担当：{u1['担当者']}）の **`{u1['商品コード']}` {u1['商品名']}** が実売 ¥{int(u1['実売平均単価']):,}（全社平均 ¥{int(u1['全社平均単価']):,} 比 **{u1['単価乖離']}** ／ 粗利率 {u1['粗利率']} ／ 是正効果 **+¥{int(u1['単価是正増益試算']):,}**）。"
        )
    if not sku_spread.empty:
        s1 = sku_spread.iloc[0]
        insights.append(
            f"**単価バラつき最大品番**：**`{s1['商品コード']}` {s1['商品名']}**（最高 ¥{int(s1['最高単価']):,} ↔ 最安 ¥{int(s1['最安単価']):,} ／ 差額 ¥{int(s1['単価差']):,}・{s1['格差率']}）。"
        )

    kpis = [
        {"label": "割安取引アラート件数", "value": f"{len(under_disp):,} 件", "sub": "基準単価比 -10%以下"},
        {"label": "単価是正 増益インパクト", "value": f"+¥{tot_gain:,}", "sub": "標準単価へ戻した試算"},
        {"label": "価格格差あり品番数", "value": f"{len(sku_spread):,} 品番", "sub": "2社以上取引あり"},
        {"label": "最優先見直し先", "value": str(under_disp.iloc[0]["得意先名"])[:10] if not under_disp.empty else "-", "sub": f"+¥{int(under_disp.iloc[0]['単価是正増益試算']):,}" if not under_disp.empty else "-"},
    ]
    tabs = []
    if not under_disp.empty:
        tabs.append((f"💰 割安・単価見直し候補（{len(under_disp):,}件）", under_disp))
    if not sku_spread.empty:
        tabs.append((f"📊 品番別 最高↔最安 単価格差（{len(sku_spread):,}品番）", sku_spread))

    return {
        "title": f"{scope_lbl}_単価バラつき価格統制",
        "pptx_title": f"{scope_lbl} 単価バラつき・価格是正モニター",
        "period_label": period_label,
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": under_disp["得意先名"].drop_duplicates().head(10).tolist() if not under_disp.empty else [],
        "top_skus": under_disp["商品コード"].drop_duplicates().head(10).tolist() if not under_disp.empty else [],
        "next_actions": [],
        "summary_md": f"### 💰 【{scope_lbl}】単価バラつき・安売りチェック（{period_label}）",
        "summary_rows": [("対象", scope_lbl), ("期間", period_label), ("割安アラート件数", len(under_disp)), ("単価是正増益試算", tot_gain)],
        "df": under_disp if not under_disp.empty else sku_spread,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# 単価バラつき・安売りチェック：{scope_lbl}（{period_label}）\n\n{_df_to_md(under_disp, 35)}\n\n## 品番別単価格差\n{_df_to_md(sku_spread, 25)}",
    }


# =====================================================================
# 3) 🔗 一緒に売れる商品（ついで買い・クロスセル自動発掘）
# =====================================================================
def execute_cross_sell_basket_query(
    df,
    s_ym,
    e_ym,
    period_label,
    *,
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    sku_norm_pairs=None,
    pname_norm_pairs=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    top_n=None,
    exclude_smilekids=False,
):
    """
    指定品番・カテゴリ（例：ABO-2830A / 電池チェッカー / 防災トイレ）を買っている得意先が
    『一緒に買っている商品（併売率TOP）』と、『まだ片方しか買っていない未導入チャンス得意先』を自動発掘！
    """
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "ついで買い・クロスセル", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    cur = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)]
    cur = cur[cur["数量"] > 0]
    anchor_df = _filter_df_by_prod_scope(
        cur,
        exact_skus=exact_skus,
        prefix_skus=prefix_skus,
        product_keywords=product_keywords,
        sku_norm_pairs=sku_norm_pairs,
        pname_norm_pairs=pname_norm_pairs,
    )
    # 対象品番指定が無い場合は期間売上1位の主力品番を自動で軸にする
    if (not exact_skus and not prefix_skus and not product_keywords) and not cur.empty:
        top1_sk = cur.groupby("商品コード")["金額"].sum().idxmax()
        exact_skus = [str(top1_sk)]
        anchor_df = cur[cur["商品コード"] == top1_sk]

    anchor_skus = set(anchor_df["商品コード"].dropna().astype(str).unique().tolist())
    anchor_custs = set(anchor_df["得意先名"].dropna().astype(str).unique().tolist())
    scope_lbl = _format_prod_scope_label(exact_skus, prefix_skus, product_keywords) or (next(iter(anchor_skus), "対象商品"))

    if not anchor_custs:
        return {"title": f"{scope_lbl}_ついで買い", "summary_md": f"対象期間に「{scope_lbl}」の購入得意先がありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    # 軸商品を買っている得意先群が、他に買っている商品を集計
    co_df = cur[(cur["得意先名"].isin(anchor_custs)) & (~cur["商品コード"].isin(anchor_skus))]
    n_base = len(anchor_custs)
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    lim = int(top_n) if top_n else 30

    pair_df = pd.DataFrame()
    opp_df = pd.DataFrame()
    if not co_df.empty:
        agg = co_df.groupby("商品コード", as_index=False).agg(
            商品名=("商品名", "last"),
            併売社数=("得意先名", "nunique"),
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
        )
        agg["併売率数値"] = (agg["併売社数"] / max(1, n_base) * 100.0).round(1)
        agg["併売率"] = agg["併売率数値"].map(lambda x: f"{x:.1f}%")
        agg["未導入チャンス社数"] = (n_base - agg["併売社数"]).astype(int)
        agg["粗利率"] = agg.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        if logi:
            agg["有効フリー在庫"] = agg["商品コード"].map(
                lambda sk: int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0))
            )
        else:
            agg["有効フリー在庫"] = "-"
        agg = agg.sort_values(["併売社数", "販売金額"], ascending=[False, False]).head(lim).reset_index(drop=True)
        agg.insert(0, "順位", range(1, len(agg) + 1))
        pair_df = agg[["順位", "商品コード", "商品名", "併売社数", "併売率", "未導入チャンス社数", "数量", "販売金額", "粗利率", "有効フリー在庫"]]

        # 上位5つの「セット売れ定番」のうち未導入がある得意先リストを自動作成！
        top5_co = pair_df["商品コード"].head(5).tolist()
        top5_nm = dict(zip(pair_df["商品コード"].head(5), pair_df["商品名"].head(5)))
        cust_bought_co = co_df[co_df["商品コード"].isin(top5_co)].groupby("得意先名")["商品コード"].apply(set).to_dict()
        a_cust_agg = anchor_df.groupby("得意先名", as_index=False).agg(担当者=("担当者", "last"), 軸商品売上=("金額", "sum"), 軸商品数量=("数量", "sum")).sort_values("軸商品売上", ascending=False)
        opp_rows = []
        for _, r in a_cust_agg.iterrows():
            cn = r["得意先名"]
            has_set = cust_bought_co.get(cn, set())
            missing = [sk for sk in top5_co if sk not in has_set]
            if missing:
                opp_rows.append({
                    "得意先名": cn,
                    "担当者": r["担当者"],
                    "軸商品売上": int(r["軸商品売上"]),
                    "軸商品数量": int(r["軸商品数量"]),
                    "セット導入済数": f"{len(has_set)} / {len(top5_co)}",
                    "提案チャンス（未導入品番）": " ／ ".join(f"{sk}({str(top5_nm.get(sk,''))[:10]})" for sk in missing[:3]),
                })
        if opp_rows:
            opp_df = pd.DataFrame(opp_rows)
            opp_df.insert(0, "順位", range(1, len(opp_df) + 1))

    insights = [
        f"**「{scope_lbl}」のセット売れ・クロスセル分析（{period_label}）**：購入中の **{n_base:,}社** の購買パターンから、一緒に売れている定番セット商品を **{len(pair_df):,}品番** 特定しました。",
    ]
    if not pair_df.empty:
        p1 = pair_df.iloc[0]
        insights.append(
            f"**最強のセット売れ1位**：**`{p1['商品コード']}` {p1['商品名']}**（併売率 **{p1['併売率']}**〔{int(p1['併売社数'])}/{n_base}社〕）。まだ導入していない **{int(p1['未導入チャンス社数'])}社** にそのままセット提案できます！"
        )
    if not opp_df.empty:
        o1 = opp_df.iloc[0]
        insights.append(
            f"**今すぐセット提案すべき1位得意先**：**{o1['得意先名']}**（担当：{o1['担当者']} ／ 軸商品売上 ¥{int(o1['軸商品売上']):,}）へ **{o1['提案チャンス（未導入品番）']}** の追加導入が有力。"
        )

    kpis = [
        {"label": "軸商品の導入社数", "value": f"{n_base:,} 社", "sub": scope_lbl[:18]},
        {"label": "最強セット売れ1位", "value": str(pair_df.iloc[0]["商品コード"]) if not pair_df.empty else "-", "sub": f"併売率 {pair_df.iloc[0]['併売率']}" if not pair_df.empty else "-"},
        {"label": "セット提案チャンス社", "value": f"{len(opp_df):,} 社", "sub": "TOP5セット品のうち未導入あり"},
        {"label": "抽出セット候補数", "value": f"{len(pair_df):,} 品番", "sub": period_label},
    ]
    tabs = []
    if not pair_df.empty:
        tabs.append((f"🔗 一緒に売れる商品TOP（{len(pair_df):,}品番）", pair_df))
    if not opp_df.empty:
        tabs.append((f"🎯 セット提案チャンス得意先（{len(opp_df):,}社）", opp_df))

    return {
        "title": f"{scope_lbl}_ついで買いクロスセル",
        "pptx_title": f"「{scope_lbl}」セット売れ・クロスセル提案レポート",
        "period_label": period_label,
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": opp_df["得意先名"].head(10).tolist() if not opp_df.empty else [],
        "top_skus": pair_df["商品コード"].head(10).tolist() if not pair_df.empty else [],
        "next_actions": [],
        "summary_md": f"### 🔗 【{scope_lbl}】一緒に売れる商品＆セット提案チャンス発掘（{period_label}）",
        "summary_rows": [("軸商品", scope_lbl), ("軸導入社数", n_base), ("セット提案チャンス社数", len(opp_df))],
        "df": pair_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# ついで買い・クロスセル分析：{scope_lbl}\n\n## 一緒に売れる商品\n{_df_to_md(pair_df, 25)}\n\n## セット提案チャンス得意先\n{_df_to_md(opp_df, 30)}",
    }


# =====================================================================
# 4) 📅 来月・再来月の「季節先取りヒット予告」
# =====================================================================
def execute_seasonal_preview_query(
    df,
    latest_ym,
    *,
    staff_filter="",
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    top_n=None,
    exclude_smilekids=False,
):
    """
    最新月の翌月・翌々月（例：2026年12月なら『昨年1月・2月』）の過去実績から、
    これから需要が跳ねる季節ヒット商品＋今のフリー在庫（欠品警告付）＋昨年買った得意先リストを先回り予告！
    """
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "季節先取りヒット予告", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}
    if staff_filter:
        base_df = base_df[base_df["担当者"] == staff_filter]

    m_lt = re.search(r'(\d{4})\D+(\d{1,2})', str(latest_ym or ""))
    cur_y, cur_m = (int(m_lt.group(1)), int(m_lt.group(2))) if m_lt else (_now_jst_safe().year, _now_jst_safe().month)
    # 翌月・翌々月の「前年同月」を算出（例: 2026年12月 -> 2026年01月・2026年02月 / 2026年05月 -> 2025年06月・2025年07月）
    target_yms = []
    target_mo_labels = []
    for offset in (1, 2):
        nm = cur_m + offset
        ny = cur_y + (1 if nm > 12 else 0)
        nm = nm - 12 if nm > 12 else nm
        target_yms.append(f"{ny - 1}年{nm:02d}月")
        target_mo_labels.append(f"{nm}月")

    sub = base_df[base_df["年月"].isin(target_yms)]
    # もしその前年同月が無ければ、利用可能な全過去データの該当月（例: 01月・02月）から自動取得
    if sub.empty:
        mo_suffixes = tuple(f"年{int(m.replace('月','')):02d}月" for m in target_mo_labels)
        sub = base_df[base_df["年月"].astype(str).str.endswith(mo_suffixes)]
        ref_lbl = f"過去データの {'・'.join(target_mo_labels)}"
    else:
        ref_lbl = "・".join(target_yms)

    if sub.empty:
        return {"title": "季節先取りヒット予告", "summary_md": f"参照対象（{ref_lbl}）の過去データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    lim = int(top_n) if top_n else 35

    p_agg = sub.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"),
        昨年同月数量=("数量", "sum"),
        昨年同月売上=("金額", "sum"),
        粗利額=("粗利額", "sum"),
        購入社数=("得意先名", "nunique"),
    ).sort_values("昨年同月売上", ascending=False).head(lim).reset_index(drop=True)
    p_agg["粗利率"] = p_agg.apply(lambda r: f"{(r['粗利額']/r['昨年同月売上']*100):.1f}%" if r["昨年同月売上"] > 0 else "-", axis=1)
    if logi:
        p_agg["現在フリー在庫"] = p_agg["商品コード"].map(
            lambda sk: int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0))
        )
        p_agg["欠品リスク"] = p_agg.apply(
            lambda r: "🚨 在庫不足注意" if r["現在フリー在庫"] < r["昨年同月数量"] * 0.5 else ("⚠️ やや少なめ" if r["現在フリー在庫"] < r["昨年同月数量"] else "✅ 在庫十分"),
            axis=1,
        )
    else:
        p_agg["現在フリー在庫"] = "-"
        p_agg["欠品リスク"] = "-"
    p_agg.insert(0, "順位", range(1, len(p_agg) + 1))
    p_disp = p_agg[["順位", "商品コード", "商品名", "昨年同月数量", "昨年同月売上", "粗利率", "購入社数", "現在フリー在庫", "欠品リスク"]]

    c_agg = sub.groupby("得意先名", as_index=False).agg(
        担当者=("担当者", "last"),
        昨年同月売上=("金額", "sum"),
        昨年同月数量=("数量", "sum"),
        品目数=("商品コード", "nunique"),
    ).sort_values("昨年同月売上", ascending=False).head(lim).reset_index(drop=True)
    top_p_by_c = sub.groupby(["得意先名", "商品コード", "商品名"], as_index=False)["金額"].sum().sort_values("金額", ascending=False).groupby("得意先名", as_index=False).first()
    top_p_by_c["前年主力商品"] = top_p_by_c["商品コード"].astype(str) + " " + top_p_by_c["商品名"].astype(str).str[:14]
    c_agg = pd.merge(c_agg, top_p_by_c[["得意先名", "前年主力商品"]], on="得意先名", how="left")
    c_agg["アクション提案"] = c_agg["前年主力商品"].map(lambda x: f"「{str(x)[:14]}」の早期在庫確保・先行案内")
    c_agg.insert(0, "順位", range(1, len(c_agg) + 1))
    c_disp = c_agg[["順位", "得意先名", "担当者", "昨年同月売上", "昨年同月数量", "品目数", "前年主力商品", "アクション提案"]]

    risk_cnt = int((p_disp["欠品リスク"] == "🚨 在庫不足注意").sum()) if "欠品リスク" in p_disp.columns else 0
    tot_ly_sales = int(sub["金額"].sum())
    st_lbl = f"{staff_filter}担当" if staff_filter else "全社"
    mo_txt = "・".join(target_mo_labels)

    insights = [
        f"**{mo_txt}の季節先取りヒット予告（{st_lbl}／参照：{ref_lbl}）**：昨年同2ヶ月間の実績合計は **¥{tot_ly_sales:,}**。",
        f"**在庫先回りチェック**：上位{len(p_disp)}品番のうち、現在フリー在庫が昨年同月売れ数の半分未満の **欠品リスク商品が {risk_cnt}品番** あります。早めの発注・確保を推奨！",
    ]
    if not p_disp.empty:
        p1 = p_disp.iloc[0]
        insights.append(f"**{mo_txt}の主力ヒット予測1位**：**`{p1['商品コード']}` {p1['商品名']}**（昨年同月 {int(p1['昨年同月数量']):,}個 ／ ¥{int(p1['昨年同月売上']):,} ／ 在庫判定：{p1['欠品リスク']}）。")
    if not c_disp.empty:
        c1 = c_disp.iloc[0]
        insights.append(f"**先行アプローチ1位得意先**：**{c1['得意先名']}**（担当：{c1['担当者']} ／ 昨年同月 ¥{int(c1['昨年同月売上']):,} ／ 主力：{c1['前年主力商品']}）。")

    kpis = [
        {"label": f"先取り対象月", "value": mo_txt, "sub": f"参照：{ref_lbl}"},
        {"label": "昨年同2ヶ月 売上規模", "value": f"¥{tot_ly_sales:,}", "sub": f"{st_lbl}"},
        {"label": "🚨 欠品リスク予告品番", "value": f"{risk_cnt:,} 品番", "sub": "現在フリー在庫 < 昨年売数の50%"},
        {"label": "先行案内1位 得意先", "value": str(c_disp.iloc[0]["得意先名"])[:10] if not c_disp.empty else "-", "sub": f"昨年 ¥{int(c_disp.iloc[0]['昨年同月売上']):,}" if not c_disp.empty else "-"},
    ]
    tabs = [
        (f"📅 {mo_txt} ヒット予告商品＆在庫（{len(p_disp)}品番）", p_disp),
        (f"🏢 先行アプローチ得意先（{len(c_disp)}社）", c_disp),
    ]
    return {
        "title": f"{st_lbl}_{mo_txt}季節先取りヒット予告",
        "pptx_title": f"{mo_txt} 季節先取りヒット予告＆先行営業リスト（{st_lbl}）",
        "period_label": f"参照：{ref_lbl}",
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": c_disp["得意先名"].head(10).tolist(),
        "top_skus": p_disp["商品コード"].head(10).tolist(),
        "next_actions": [],
        "summary_md": f"### 📅 【{st_lbl}】{mo_txt}の季節先取りヒット予告（参照：{ref_lbl}）",
        "summary_rows": [("対象月", mo_txt), ("参照期間", ref_lbl), ("昨年売上規模", tot_ly_sales), ("欠品リスク品番", risk_cnt)],
        "df": p_disp,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# {mo_txt} 季節先取りヒット予告（{st_lbl}）\n\n## ヒット予告商品\n{_df_to_md(p_disp, 30)}\n\n## 先行案内得意先\n{_df_to_md(c_disp, 30)}",
    }


# =====================================================================
# 5) 🏢 得意先360°攻略カルテ ＆ 🔥 商談前「1分ブリーフ」エンジン
# =====================================================================
def build_customer_ace_dossier(
    target_customers,
    cust_disp,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    member_cust_sku_map=None,
    member_default_min_map=None,
    est_cust_rank_map=None,
    cost_master_dict=None,
    jan_title_dict=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    norm_comp_fn=None,
):
    """
    🏢 得意先名クリック＆🔥 商談前「1分ブリーフ」の共通コアエンジン！
    1社（複数口座合算対応）に対し：
      ① 通常通りの購入商品内訳（売上・数量・粗利・前年比）
      ② リピート切れ商品（昨年買ってたのに当年0）
      ③ 提案済み（ロット単価登録済）なのに売れてない商品
      ④ まだ提案していない売れ筋おすすめTOP20（在庫あり）
      ⑤ 低粗利・値上げ要注意品（粗利率35%未満）
      ⑥ 直近12ヶ月トレンド
    をすべて1回で算出する純粋関数！
    """
    t_list = list(target_customers) if target_customers else ([cust_disp] if cust_disp else [])
    if df is None or df.empty or not t_list:
        return None

    c_all = df[df["得意先名"].isin(t_list)]
    cur_df = c_all[(c_all["年月"] >= s_ym) & (c_all["年月"] <= e_ym)]
    ly_df = c_all[(c_all["年月"] >= ly_s_ym) & (c_all["年月"] <= ly_e_ym)]

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else ("新規" if tot_amt > 0 else "-")

    # ランク取得
    c_rk = "-"
    if est_cust_rank_map:
        for cn in t_list:
            if cn in est_cust_rank_map:
                c_rk = str(est_cust_rank_map[cn])
                break
        if c_rk == "-" and norm_comp_fn:
            nk_set = {norm_comp_fn(x) for x in t_list}
            for ek, ev in est_cust_rank_map.items():
                if norm_comp_fn(ek) in nk_set:
                    c_rk = str(ev)
                    break

    # 登録ロット単価の収集（複数口座合算）
    reg_skus = {}
    if member_cust_sku_map:
        nk_set = {norm_comp_fn(x) for x in t_list} if norm_comp_fn else set()
        for (mc, ms), mp in member_cust_sku_map.items():
            if mc in t_list or (nk_set and norm_comp_fn and norm_comp_fn(mc) in nk_set):
                val = clean_num(mp)
                if val > 0:
                    reg_skus[str(ms)] = int(round(val))

    # ① 購入商品内訳（前年比較付き）
    p_cur = cur_df.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum")
    ) if not cur_df.empty else pd.DataFrame(columns=["商品コード", "商品名", "数量", "販売金額", "粗利額"])
    p_ly = ly_df.groupby("商品コード", as_index=False).agg(
        商品名_前年=("商品名", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")
    ) if not ly_df.empty else pd.DataFrame(columns=["商品コード", "商品名_前年", "前年数量", "前年売上"])

    bought_df = pd.merge(p_cur, p_ly, on="商品コード", how="left").fillna(0)
    if not bought_df.empty:
        for ci in ("数量", "販売金額", "粗利額", "前年数量", "前年売上"):
            bought_df[ci] = bought_df[ci].astype(int)
        bought_df["平均単価"] = (bought_df["販売金額"] / bought_df["数量"].replace(0, 1)).round().astype(int)
        bought_df["登録ロット単価"] = bought_df["商品コード"].map(lambda sk: reg_skus.get(str(sk), "-"))
        bought_df["粗利率数値"] = bought_df.apply(lambda r: (r["粗利額"] / r["販売金額"] * 100.0) if r["販売金額"] > 0 else 0.0, axis=1)
        bought_df["粗利率"] = bought_df["粗利率数値"].map(lambda x: f"{x:.1f}%")
        bought_df["売上増減"] = bought_df["販売金額"] - bought_df["前年売上"]
        bought_df["前年比"] = bought_df.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "新規", axis=1)
        bought_df = bought_df.sort_values("販売金額", ascending=False).reset_index(drop=True)
        bought_df.insert(0, "順位", range(1, len(bought_df) + 1))

    # ② リピート切れ（前年購入あり → 当年0）
    cur_skus_set = set(p_cur["商品コード"].astype(str).tolist()) if not p_cur.empty else set()
    stopped_df = p_ly[~p_ly["商品コード"].astype(str).isin(cur_skus_set)].copy() if not p_ly.empty else pd.DataFrame()
    if not stopped_df.empty:
        stopped_df.rename(columns={"商品名_前年": "商品名"}, inplace=True)
        stopped_df["前年数量"] = stopped_df["前年数量"].astype(int)
        stopped_df["前年売上"] = stopped_df["前年売上"].astype(int)
        stopped_df = stopped_df.sort_values("前年売上", ascending=False).head(30).reset_index(drop=True)
        stopped_df.insert(0, "順位", range(1, len(stopped_df) + 1))
        stopped_df = stopped_df[["順位", "商品コード", "商品名", "前年数量", "前年売上"]]

    # ③ 提案済み（ロット単価登録済）だが売れてない商品（当年<=30個）
    cur_qty_map = dict(zip(p_cur["商品コード"].astype(str), p_cur["数量"])) if not p_cur.empty else {}
    jt = jan_title_dict or {}
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    all_cur_sales = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym)]
    all_sku_agg = all_cur_sales.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"), 全社数量=("数量", "sum"), 全社売上=("金額", "sum"), 導入社数=("得意先名", "nunique")
    ) if not all_cur_sales.empty else pd.DataFrame(columns=["商品コード", "商品名", "全社数量", "全社売上", "導入社数"])
    all_sku_map = all_sku_agg.set_index("商品コード").to_dict("index") if not all_sku_agg.empty else {}

    slow_rows = []
    for sk, reg_p in reg_skus.items():
        cq = int(cur_qty_map.get(sk, 0))
        if cq <= 30:
            am = all_sku_map.get(sk) or {}
            free_q = int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0)) if logi else 0
            slow_rows.append({
                "商品コード": sk,
                "商品名": str(jt.get(sk) or am.get("商品名") or sk),
                "登録ロット単価": reg_p,
                "同社当年数量": cq,
                "全社売上": int(am.get("全社売上", 0)),
                "導入社数": int(am.get("導入社数", 0)),
                "有効フリー在庫": free_q if logi else "-",
            })
    slow_df = pd.DataFrame(slow_rows)
    if not slow_df.empty:
        slow_df = slow_df.sort_values(["全社売上", "導入社数"], ascending=[False, False]).head(30).reset_index(drop=True)
        slow_df.insert(0, "順位", range(1, len(slow_df) + 1))

    # ④ 未提案のおすすめ売れ筋TOP20（過去実績なし かつ ロット単価未登録 かつ 在庫あり）
    ever_bought = set(c_all["商品コード"].dropna().astype(str).unique().tolist())
    already_prop = ever_bought | set(reg_skus.keys())
    unprop_rows = []
    min_map = member_default_min_map or {}
    if not all_sku_agg.empty:
        cand = all_sku_agg[~all_sku_agg["商品コード"].astype(str).isin(already_prop)].sort_values(["導入社数", "全社売上"], ascending=[False, False]).head(80)
        for _, r in cand.iterrows():
            sk = str(r["商品コード"])
            free_q = int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0)) if logi else 100
            if logi and free_q <= 0:
                continue
            unprop_rows.append({
                "商品コード": sk,
                "商品名": str(jt.get(sk) or r["商品名"] or sk),
                "導入社数": int(r["導入社数"]),
                "全社数量": int(r["全社数量"]),
                "全社売上": int(r["全社売上"]),
                "参考ロット下代": int(clean_num(min_map.get(sk, 0))) or "-",
                "有効フリー在庫": free_q if logi else "-",
                "提案理由": f"他社{int(r['導入社数'])}社で実績・即納在庫あり",
            })
            if len(unprop_rows) >= 20:
                break
    unprop_df = pd.DataFrame(unprop_rows)
    if not unprop_df.empty:
        unprop_df.insert(0, "順位", range(1, len(unprop_df) + 1))

    # ⑤ 低粗利・値上げ要注意品（粗利率35%未満）
    low_mgn_df = pd.DataFrame()
    if not bought_df.empty:
        lm = bought_df[(bought_df["販売金額"] >= 10000) & (bought_df["粗利率数値"] < 35.0)].copy()
        if not lm.empty:
            lm["10%値上げ増益試算"] = (lm["販売金額"] * 0.10).round().astype(int)
            lm = lm.sort_values("販売金額", ascending=False).head(25).reset_index(drop=True)
            lm["順位"] = range(1, len(lm) + 1)
            low_mgn_df = lm[["順位", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率", "10%値上げ増益試算"]]

    # ⑥ 直近12ヶ月推移
    all_yms = sorted(df["年月"].dropna().astype(str).unique().tolist())[-12:]
    t_sub = c_all[c_all["年月"].isin(all_yms)]
    trend_df = t_sub.groupby("年月", as_index=False).agg(数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum")).sort_values("年月") if not t_sub.empty else pd.DataFrame(columns=["年月", "数量", "販売金額", "粗利額"])

    bought_disp = bought_df[["順位", "商品コード", "商品名", "数量", "平均単価", "登録ロット単価", "販売金額", "粗利額", "粗利率", "前年売上", "売上増減", "前年比"]] if not bought_df.empty else pd.DataFrame()

    insights = [
        f"**{cust_disp}（{period_label}）の全体業績**：売上 **¥{tot_amt:,}**（前年 ¥{ly_amt:,} ／ 前年比 **{yoy_s}**）、粗利率 **{mgn_s}**、加盟店ランク **{c_rk}**。",
        f"**商談の4つの攻め口**：①リピート切れ **{len(stopped_df)}品番**（前年売上 ¥{int(stopped_df['前年売上'].sum()) if not stopped_df.empty else 0:,}） ／ ②提案済・未稼働 **{len(slow_df)}品番** ／ ③未提案おすすめ **{len(unprop_df)}品番** ／ ④低粗利(35%未満) **{len(low_mgn_df)}品番**。",
    ]
    if not stopped_df.empty:
        st1 = stopped_df.iloc[0]
        insights.append(f"**守り（最優先リピート挽回）**：昨年 ¥{int(st1['前年売上']):,} 売れていた **`{st1['商品コード']}` {st1['商品名']}** が今年止まっています。在庫状況の確認から切り出すのが効果的！")
    if not unprop_df.empty:
        up1 = unprop_df.iloc[0]
        insights.append(f"**攻め（最優先の新提案）**：他社 **{int(up1['導入社数'])}社** で売れている **`{up1['商品コード']}` {up1['商品名']}** が完全未提案かつ即納在庫あり。")

    kpis = [
        {"label": f"売上合計（{period_label[:8]}）", "value": f"¥{tot_amt:,}", "sub": f"前年比 {yoy_s}（前年 ¥{ly_amt:,}）"},
        {"label": "粗利率 ／ ランク", "value": mgn_s, "sub": f"粗利 ¥{tot_prof:,} ／ ランク {c_rk}"},
        {"label": "🚨 リピート切れ ／ 低粗利", "value": f"{len(stopped_df)} / {len(low_mgn_df)} 品番", "sub": "守り・値上げ見直し対象"},
        {"label": "💡 未提案おすすめ候補", "value": f"{len(unprop_df)} 品番", "sub": f"提案済・未稼働 {len(slow_df)}品番"},
    ]

    tabs = []
    if not bought_disp.empty:
        tabs.append((f"📦 購入商品内訳（{len(bought_disp)}品番）", bought_disp))
    if not stopped_df.empty:
        tabs.append((f"🚨 リピート切れ（{len(stopped_df)}品番）", stopped_df))
    if not unprop_df.empty:
        tabs.append((f"💡 未提案おすすめ（{len(unprop_df)}品番）", unprop_df))
    if not slow_df.empty:
        tabs.append((f"⚠️ 提案済・未稼働（{len(slow_df)}品番）", slow_df))
    if not low_mgn_df.empty:
        tabs.append((f"🏷️ 低粗利・値上げ候補（{len(low_mgn_df)}品番）", low_mgn_df))

    return {
        "title": f"{cust_disp}_商談1分ブリーフ",
        "pptx_title": f"{cust_disp} 様 商談攻略ブリーフ＆ご提案",
        "customer_name": cust_disp,
        "period_label": period_label,
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": [cust_disp],
        "top_skus": (unprop_df["商品コード"].head(5).tolist() if not unprop_df.empty else []) + (bought_disp["商品コード"].head(5).tolist() if not bought_disp.empty else []),
        "next_actions": [],
        "bought_df": bought_disp,
        "stopped_df": stopped_df,
        "slow_df": slow_df,
        "unprop_df": unprop_df,
        "low_mgn_df": low_mgn_df,
        "trend_df": trend_df,
        "summary_md": f"### 🔥 【{cust_disp}】商談前1分ブリーフ ＆ 360°攻略カルテ（{period_label}）",
        "summary_rows": [("得意先名", cust_disp), ("期間", period_label), ("売上合計", tot_amt), ("前年比", yoy_s), ("粗利率", mgn_s), ("リピート切れ", len(stopped_df)), ("未提案おすすめ", len(unprop_df))],
        "df": unprop_df if not unprop_df.empty else bought_disp,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# 商談攻略ブリーフ：{cust_disp}（{period_label}）\n\n## 購入商品内訳\n{_df_to_md(bought_disp, 25)}\n\n## リピート切れ\n{_df_to_md(stopped_df, 20)}\n\n## 未提案おすすめ\n{_df_to_md(unprop_df, 20)}\n\n## 低粗利・値上げ候補\n{_df_to_md(low_mgn_df, 20)}",
    }


def render_customer_ace_dossier_panel(
    dossier,
    *,
    act_idx,
    render_universal_table,
    generate_multisheet_excel_bytes_fn,
):
    """表の得意先名クリック時にその場で展開する『🏢 得意先・360°攻略カルテ』パネル"""
    if not dossier:
        return
    c_nm = dossier["customer_name"]
    today_s = _now_jst_safe().strftime("%Y/%m/%d")
    today_fn = _now_jst_safe().strftime("%Y%m%d")

    with st.container(border=True):
        h1, h2 = st.columns([4.2, 0.9])
        with h1:
            st.markdown(f"##### 🏢 取引先別詳細：**{c_nm}**（{dossier['period_label']}）")
        with h2:
            if st.button("✖️ 閉じる", key=f"ai_close_cdos_{act_idx}", use_container_width=True):
                st.session_state.pop(f"_ai_clicked_cust_{act_idx}", None)
                st.rerun()

        # KPI 4枚
        colors = ["#2563eb", "#0d9488", "#dc2626", "#d97706"]
        cards = []
        for i, kp in enumerate(dossier["kpis"][:4]):
            ac = colors[i % len(colors)]
            cards.append(
                f'<div style="flex:1; min-width:165px; background:#f8fafc; border:1px solid #cbd5e1; border-left:4px solid {ac}; border-radius:8px; padding:9px 12px;">'
                f'<div style="font-size:11px; font-weight:700; color:#64748b;">{kp["label"]}</div>'
                f'<div style="font-size:18px; font-weight:800; color:#0f172a; margin-top:2px;">{kp["value"]}</div>'
                f'<div style="font-size:11px; font-weight:600; color:{ac}; margin-top:2px;">{kp["sub"]}</div>'
                f'</div>'
            )
        st.markdown('<div style="display:flex; flex-wrap:wrap; gap:8px; margin:4px 0 10px 0;">' + "".join(cards) + "</div>", unsafe_allow_html=True)

        g_col, i_col = st.columns([1.35, 1.0])
        with g_col:
            tdf = dossier["trend_df"]
            if go is not None and not tdf.empty:
                fig = go.Figure()
                fig.add_trace(go.Bar(x=tdf["年月"], y=tdf["販売金額"], marker_color="#0d9488", text=tdf["販売金額"].map(lambda v: f"¥{int(v/10000):,}万" if v >= 10000 else f"¥{int(v):,}"), textposition="outside"))
                fig.update_layout(
                    title=dict(text=f"📅 {c_nm[:16]} 直近12ヶ月 売上推移", font=dict(size=13)),
                    height=235, margin=dict(l=12, r=12, t=34, b=20),
                    plot_bgcolor="#ffffff", paper_bgcolor="#ffffff", yaxis=dict(gridcolor="#e2e8f0"),
                )
                st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})
        with i_col:
            for ins in dossier["insights"]:
                st.markdown(f"- {ins}")
            ok_tabs = [(tl, td) for tl, td in dossier["tabs"] if not td.empty]
            if ok_tabs:
                b1, b2 = st.columns(2)
                with b1:
                    st.download_button(
                        "🤝 この会社への提案書PPTX",
                        data=lambda _dos=dossier, _c=c_nm, _d=today_s: generate_sales_assistant_pptx_bytes(_dos, query_text=f"{_c} ご提案", created_date=_d, mode="proposal"),
                        file_name=f"{c_nm[:18]}_提案書_{today_fn}.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        type="primary",
                        use_container_width=True,
                        key=f"ai_cdos_pptx_{act_idx}_{c_nm[:10]}",
                    )
                with b2:
                    st.download_button(
                        "📥 取引先別詳細Excel",
                        data=lambda _ot=ok_tabs, _sr=dossier["summary_rows"], _ins=dossier["insights"]: generate_multisheet_excel_bytes_fn(
                            [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or "一覧", td) for tl, td in _ot],
                            summary_rows=_sr, insights=_ins, sort_by="sales",
                        ),
                        file_name=f"{c_nm[:18]}_取引先詳細_{today_fn}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key=f"ai_cdos_xlsx_{act_idx}_{c_nm[:10]}",
                    )

        if ok_tabs:
            ui_t = st.tabs([tl for tl, _ in ok_tabs])
            for ti, (_, tdf_i) in enumerate(ok_tabs):
                with ui_t[ti]:
                    render_universal_table(tdf_i.head(150), max_h=300)


# =====================================================================
# 6) 🖱️ クリック対応AIテーブル（得意先名・商品コードを直接クリック！）
# =====================================================================
def render_clickable_ai_table(df_data, clickable_prod_func, comp_key, max_h=420):
    """
    AIアシスタントの結果表の『得意先名』『商品コード』を青いクリックリンクにして描画。
    ・得意先名クリック → {"sku": "CUST::<得意先名>", "ts": ...}
    ・商品コードクリック → {"sku": "SKU::<商品コード>", "ts": ...}
    """
    if df_data is None or df_data.empty or clickable_prod_func is None:
        return None

    center_cols = {"番号", "順位", "優先", "日付", "年月", "月度", "前年比", "数量前年比", "粗利率", "構成比", "判定", "単価乖離", "格差率", "併売率", "セット導入済数", "P", "👍", "最終購入月", "稼働月数", "入荷予定日", "受注日", "納入期日", "受注番号"}
    left_cols = {
        "得意先名", "主な得意先", "商品コード", "主な品番", "商品名", "担当者", "区分", "倉庫", "備考",
        "主な伸長要因（得意先）", "主な減少要因（得意先）",
        "主な伸長要因（品番）", "主な減少要因（品番）", "提案チャンス（未導入品番）", "アクション提案",
        "前年主力商品", "定番リピート商品", "欠品リスク", "提案理由", "おすすめ理由", "未導入の会社",
        "提案ID", "提案商品名", "提案者", "進捗ステータス", "関連資料", "概要・メモ", "最新コメント",
    }
    narrow_cols = {"番号", "順位", "優先"}

    header_cells = []
    for c in df_data.columns:
        align = "center" if c in center_cols else ("left" if c in left_cols else "right")
        w_st = "width:46px; min-width:46px;" if c in narrow_cols else ""
        header_cells.append(f"<th style='text-align:{align}; {w_st}'>{_html.escape(str(c))}</th>")

    body_rows = []
    for r_i, (_, row) in enumerate(df_data.iterrows()):
        cells = []
        for c in df_data.columns:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            _is_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            if _is_num and c not in center_cols:
                val_str = f"{int(round(val)):+,}" if c in ("増減", "増減額", "数量増減", "売上増減", "粗利増減", "単価是正増益試算") else f"{int(round(val)):,}"
            esc_v = _html.escape(val_str)

            if c == "得意先名" and val_str and val_str not in ("合計", "【合計】", "-"):
                safe_c = _html.escape(val_str, quote=True)
                cells.append(f"<td style='text-align:left;'><span class='sku-link' data-sku=\"CUST::{safe_c}\" title='クリックで取引先別詳細を表示'>🏢 {esc_v}</span></td>")
            elif c == "商品コード" and val_str and val_str not in ("合計", "【合計】", "-"):
                safe_s = _html.escape(val_str, quote=True)
                cells.append(f"<td style='text-align:left;'><span class='sku-link' data-sku=\"SKU::{safe_s}\" title='クリックで品番別詳細へ切替'>📦 {esc_v}</span></td>")
            else:
                is_neg = (_is_num and val < 0) or (val_str.startswith("-") and c in ("増減額", "売上増減", "数量増減", "単価乖離")) or any(k in val_str for k in ("🚨", "📉"))
                st_ex = "color:#dc2626; font-weight:700;" if is_neg else ("color:#16a34a; font-weight:700;" if any(k in val_str for k in ("✅", "📈", "🌟")) else "color:#0f172a;")
                cells.append(f"<td style='text-align:{align}; {st_ex}'>{esc_v}</td>")
        body_rows.append(f"<tr>{''.join(cells)}</tr>")

    tbl_html = (
        f"<div class='tbl-wrap' style='max-height:{max_h}px;'>"
        f"<table><thead><tr>{''.join(header_cells)}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody></table></div>"
    )
    calc_h = min(max_h + 18, 74 + len(df_data) * 35)
    return clickable_prod_func(table_html=tbl_html, height=calc_h, key=comp_key)
