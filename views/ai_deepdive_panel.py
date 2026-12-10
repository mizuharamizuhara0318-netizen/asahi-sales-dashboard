# -*- coding: utf-8 -*-
"""
🔬 エース営業マン専用：インライン商品カルテ ＆ 複数品番・複数会社 徹底比較パネル
親の抽出結果（例：防災トイレ一覧）を失わずに、その場で
  1) 1クリック品番切替（ABO-2830A → ABO-2710A → ABO-20050 の360°カルテ）
  2) 複数品番の横並び徹底比較（実績比較表・12ヶ月重ね合わせグラフ・得意先×品番クロス導入マトリクス・PPTX/Excel出力）
  3) 複数得意先の横並び徹底比較（12ヶ月推移比較・片方だけ導入済みの商品ギャップ表）
を完結させるモジュール。
"""
import re
import unicodedata

import pandas as pd
try:
    import plotly.graph_objects as go
except Exception:
    go = None
import streamlit as st

from core.normalizers import _now_jst_safe, clean_num
from exports.assistant_pptx_export import generate_sales_assistant_pptx_bytes


def _norm_key(text):
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    return re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】]+', '', s)


def _get_sku_inv_info(sku, logi_inv_map, yayoi_kakuho_map, hacchu_master_map):
    li = (logi_inv_map or {}).get(sku, {})
    hi = (hacchu_master_map or {}).get(sku, {})
    good_q = int(li.get("good_qty", hi.get("sheet_logi_stock", 0)))
    aoyama = int(li.get("aoyama_good", 0))
    nagoya = int(li.get("nagoya_good", 0))
    uninsp = int(li.get("uninspected_qty", 0))
    inc_q = int(max(li.get("incoming_qty", 0), hi.get("sheet_incoming", 0)))
    y_res = int((yayoi_kakuho_map or {}).get(sku, hi.get("sheet_yayoi_res", 0)))
    free_q = good_q + uninsp + inc_q - y_res
    ord_pt = int(round(clean_num(hi.get("order_point", 0))))
    inc_dt = str(hi.get("incoming_date", "") or "")
    status = "🚨 確保割れ" if free_q < 0 else ("🚨 要発注" if (ord_pt > 0 and free_q < ord_pt) else "✅ 適正")
    return {
        "good_qty": good_q,
        "aoyama": aoyama,
        "nagoya": nagoya,
        "incoming": inc_q,
        "yayoi_res": y_res,
        "free_qty": free_q,
        "order_point": ord_pt,
        "incoming_date": inc_dt,
        "status": status,
    }


def build_single_sku_dossier(
    sku,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    parent_cust_pool=None,
    cost_master_dict=None,
    jan_title_dict=None,
    jan_master_dict=None,
    member_default_min_map=None,
    member_cust_sku_map=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    norm_comp_fn=None,
):
    """
    指定1品番（例：ABO-2830A）の360°商品カルテを1円・1個単位で構築する純粋関数。
    - 期間実績＋前年同期比＋原価/基準下代＋青山/名古屋在庫＆入荷予定
    - 直近12ヶ月の月別推移
    - 購入全得意先一覧（平均卸単価・ロット登録単価・粗利率・前年比つき）
    - 親リスト（例：防災トイレ購入社）の中でこの品番だけ未導入の有望先リスト！
    """
    sk = str(sku or "").strip()
    if df is None or df.empty or not sk:
        return {"sku": sk, "name": sk, "kpis": [], "buyers_df": pd.DataFrame(), "trend_df": pd.DataFrame(), "unadopted_df": pd.DataFrame()}

    sku_all = df[df["商品コード"] == sk]
    cur = sku_all[(sku_all["年月"] >= s_ym) & (sku_all["年月"] <= e_ym)] if not sku_all.empty else pd.DataFrame()
    ly = sku_all[(sku_all["年月"] >= ly_s_ym) & (sku_all["年月"] <= ly_e_ym)] if not sku_all.empty else pd.DataFrame()

    pname = (jan_title_dict or {}).get(sk) or (str(sku_all["商品名"].iloc[-1]) if not sku_all.empty else sk)
    jan = (jan_master_dict or {}).get(sk, "")
    cost_v = int(round(clean_num((cost_master_dict or {}).get(sk, 0))))
    min_p = int(round(clean_num((member_default_min_map or {}).get(sk, 0))))
    inv = _get_sku_inv_info(sk, logi_inv_map, yayoi_kakuho_map, hacchu_master_map)

    tot_amt = int(cur["金額"].sum()) if not cur.empty else 0
    tot_qty = int(cur["数量"].sum()) if not cur.empty else 0
    tot_prof = int(cur["粗利額"].sum()) if not cur.empty else 0
    avg_u = int(round(tot_amt / max(tot_qty, 1))) if tot_qty > 0 else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    n_cust = int(cur["得意先名"].nunique()) if not cur.empty else 0
    ly_amt = int(ly["金額"].sum()) if not ly.empty else 0
    ly_qty = int(ly["数量"].sum()) if not ly.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else ("新規" if tot_amt > 0 else "-")

    # 得意先別の個別ロット単価ルックアップ（この品番分のみ高速抽出）
    lot_by_cust = {}
    for (mc_k, sk_k), pr_v in (member_cust_sku_map or {}).items():
        if str(sk_k).strip() == sk and int(clean_num(pr_v)) > 0:
            lot_by_cust[_norm_key(mc_k)] = int(clean_num(pr_v))

    # 1) 購入全得意先一覧
    if not cur.empty:
        buyers_df = cur.groupby("得意先名", as_index=False).agg(
            担当者=("担当者", "last"),
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
        )
        if not ly.empty:
            ly_c = ly.groupby("得意先名", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"))
            buyers_df = pd.merge(buyers_df, ly_c, on="得意先名", how="left").fillna({"前年数量": 0, "前年売上": 0})
            buyers_df["前年数量"] = buyers_df["前年数量"].astype(int)
            buyers_df["前年売上"] = buyers_df["前年売上"].astype(int)
            buyers_df["前年比"] = buyers_df.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "新規", axis=1)
        else:
            buyers_df["前年数量"], buyers_df["前年売上"], buyers_df["前年比"] = 0, 0, "-"
        buyers_df["平均卸単価"] = (buyers_df["販売金額"] / buyers_df["数量"].replace(0, 1)).round().astype(int)
        buyers_df["登録ロット単価"] = buyers_df["得意先名"].map(lambda c: lot_by_cust.get(_norm_key(c), 0))
        buyers_df["粗利率"] = buyers_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        buyers_df["構成比"] = buyers_df["販売金額"].map(lambda x: f"{(x/tot_amt*100):.1f}%" if tot_amt > 0 else "0.0%")
        buyers_df = buyers_df.sort_values(["数量", "販売金額"], ascending=[False, False]).reset_index(drop=True)
        buyers_df.insert(0, "順位", range(1, len(buyers_df) + 1))
        buyers_df = buyers_df[["順位", "得意先名", "担当者", "数量", "平均卸単価", "登録ロット単価", "販売金額", "粗利額", "粗利率", "構成比", "前年数量", "前年比"]]
    else:
        buyers_df = pd.DataFrame()

    # 2) 直近12ヶ月の月別推移
    if not sku_all.empty:
        trend_df = sku_all.groupby("年月", as_index=False).agg(
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
            稼働社数=("得意先名", "nunique"),
        ).sort_values("年月").tail(12).reset_index(drop=True)
        trend_df["平均単価"] = (trend_df["販売金額"] / trend_df["数量"].replace(0, 1)).round().astype(int)
        trend_df["粗利率"] = trend_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    else:
        trend_df = pd.DataFrame()

    # 3) 親カテゴリ（例：防災トイレ）を買っているのに、この品番だけまだ未導入の有望先
    unadopted_rows = []
    if parent_cust_pool is not None and not parent_cust_pool.empty and "得意先名" in parent_cust_pool.columns:
        bought_set = set(buyers_df["得意先名"].tolist()) if not buyers_df.empty else set()
        for _, cr in parent_cust_pool.iterrows():
            cn = str(cr["得意先名"])
            if cn not in bought_set:
                unadopted_rows.append({
                    "得意先名": cn,
                    "担当者": cr.get("担当者", ""),
                    "親カテゴリ購入数": int(cr.get("数量", 0)),
                    "親カテゴリ売上": int(cr.get("販売金額", cr.get("当年売上", 0))),
                    "ロット単価登録": lot_by_cust.get(_norm_key(cn), 0),
                    "アクション": f"👉 {sk} の追加導入を提案",
                })
    unadopted_df = pd.DataFrame(unadopted_rows)
    if not unadopted_df.empty:
        unadopted_df = unadopted_df.sort_values("親カテゴリ売上", ascending=False).head(30).reset_index(drop=True)
        unadopted_df.insert(0, "順位", range(1, len(unadopted_df) + 1))

    kpis = [
        {"label": f"期間販売金額（{period_label.split('（')[0]}）", "value": f"¥{tot_amt:,}", "sub": f"前年比 {yoy_s}（前年 ¥{ly_amt:,}）"},
        {"label": "期間販売数量 / 導入社数", "value": f"{tot_qty:,} 個", "sub": f"{n_cust:,} 社導入（前年 {ly_qty:,}個）"},
        {"label": "平均卸単価 / 原価 / 粗利率", "value": f"¥{avg_u:,}（{mgn_s}）", "sub": f"原価 ¥{cost_v:,} ／ 基準下代 ¥{min_p:,}"},
        {"label": f"有効フリー在庫（{inv['status']}）", "value": f"{inv['free_qty']:,} 個", "sub": f"青山 {inv['aoyama']:,} / 名古屋 {inv['nagoya']:,} / 確保 {inv['yayoi_res']:,}"},
    ]

    insights = [
        f"**商品カルテ（`{sk}`）**：{pname}（JAN: {jan or '未登録'}）。期間売上 **¥{tot_amt:,}**（**{tot_qty:,}個**・**{n_cust}社**）、平均単価 **¥{avg_u:,}**・粗利率 **{mgn_s}**・前年比 **{yoy_s}**。",
        f"**在庫・供給状況**：有効フリー在庫 **{inv['free_qty']:,}個**（良品 {inv['good_qty']:,}＋入荷予定 {inv['incoming']:,}−弥生確保 {inv['yayoi_res']:,} ／ 判定：{inv['status']}）。",
    ]
    if not buyers_df.empty:
        b1 = buyers_df.iloc[0]
        insights.append(f"**トップ購入先**：1位は **{b1['得意先名']}**（担当：{b1['担当者']} ／ **{int(b1['数量']):,}個**・平均単価 ¥{int(b1['平均卸単価']):,}・粗利率 {b1['粗利率']}）。")
    if not unadopted_df.empty:
        insights.append(f"**即効横展開チャンス**：同カテゴリ購入社のうち **{len(unadopted_df)}社** が `{sk}` を未導入。まずは **{unadopted_df.iloc[0]['得意先名']}** への追加提案が最有力。")

    return {
        "sku": sk,
        "name": pname,
        "jan": jan,
        "inv": inv,
        "title": f"{sk}_商品カルテ",
        "pptx_title": f"商品カルテ：{sk} {pname[:24]}",
        "period_label": period_label,
        "sort_by": "qty",
        "kpis": kpis,
        "insights": insights,
        "buyers_df": buyers_df,
        "trend_df": trend_df,
        "unadopted_df": unadopted_df,
        "top_customers": buyers_df["得意先名"].head(10).tolist() if not buyers_df.empty else [],
        "top_skus": [sk],
        "tabs": [
            (f"🏢 会社別・{sk}購入先（{len(buyers_df)}社）", buyers_df),
            (f"🎯 未導入・横展開チャンス（{len(unadopted_df)}社）", unadopted_df),
            (f"📅 月別推移（{len(trend_df)}ヶ月）", trend_df),
        ],
        "summary_rows": [
            ("商品コード", sk), ("商品名", pname), ("期間", period_label),
            ("販売金額", tot_amt), ("販売数量", tot_qty), ("平均卸単価", avg_u),
            ("粗利率", mgn_s), ("有効フリー在庫", inv["free_qty"]),
        ],
    }


def build_multi_sku_comparison(
    skus,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    cost_master_dict=None,
    jan_title_dict=None,
    member_default_min_map=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
):
    """
    ⚖️ 複数品番（例：ABO-2830A × ABO-2710A × ABO-20050）の徹底横並び比較を構築する純粋関数。
    - ① 横並び実績・粗利・在庫比較表
    - ② 12ヶ月トレンド重ね合わせ用データ
    - ③ 得意先 × 選択品番 導入マトリクス（ピボット表＋「ここを提案！」未導入品番列つき）
    """
    sku_list = [str(s).strip() for s in (skus or []) if str(s).strip()]
    sku_list = list(dict.fromkeys(sku_list))[:8]
    if df is None or df.empty or not sku_list:
        return {"title": "複数品番比較", "summary_df": pd.DataFrame(), "trend_long_df": pd.DataFrame(), "matrix_df": pd.DataFrame(), "tabs": [], "kpis": [], "insights": []}

    sub_all = df[df["商品コード"].isin(sku_list)]
    cur = sub_all[(sub_all["年月"] >= s_ym) & (sub_all["年月"] <= e_ym)] if not sub_all.empty else pd.DataFrame()
    ly = sub_all[(sub_all["年月"] >= ly_s_ym) & (sub_all["年月"] <= ly_e_ym)] if not sub_all.empty else pd.DataFrame()

    comp_rows = []
    for sk in sku_list:
        c_s = cur[cur["商品コード"] == sk] if not cur.empty else pd.DataFrame()
        l_s = ly[ly["商品コード"] == sk] if not ly.empty else pd.DataFrame()
        amt = int(c_s["金額"].sum()) if not c_s.empty else 0
        qty = int(c_s["数量"].sum()) if not c_s.empty else 0
        prof = int(c_s["粗利額"].sum()) if not c_s.empty else 0
        n_c = int(c_s["得意先名"].nunique()) if not c_s.empty else 0
        l_amt = int(l_s["金額"].sum()) if not l_s.empty else 0
        avg_u = int(round(amt / max(qty, 1))) if qty > 0 else 0
        mgn_s = f"{(prof / amt * 100):.1f}%" if amt > 0 else "-"
        yoy_s = f"{(amt / l_amt * 100):.0f}%" if l_amt > 0 else ("新規" if amt > 0 else "-")
        top_c = c_s.groupby("得意先名")["数量"].sum().sort_values(ascending=False).index[0] if not c_s.empty else "-"
        inv = _get_sku_inv_info(sk, logi_inv_map, yayoi_kakuho_map, hacchu_master_map)
        nm = (jan_title_dict or {}).get(sk) or (str(c_s["商品名"].iloc[-1]) if not c_s.empty else sk)
        comp_rows.append({
            "商品コード": sk,
            "商品名": nm,
            "数量": qty,
            "販売金額": amt,
            "平均単価": avg_u,
            "原価": int(round(clean_num((cost_master_dict or {}).get(sk, 0)))),
            "粗利額": prof,
            "粗利率": mgn_s,
            "前年比": yoy_s,
            "導入社数": n_c,
            "有効フリー在庫": inv["free_qty"],
            "在庫判定": inv["status"],
            "トップ購入社": str(top_c).replace("株式会社", "㈱")[:14],
        })
    summary_df = pd.DataFrame(comp_rows).sort_values(["数量", "販売金額"], ascending=[False, False]).reset_index(drop=True)
    summary_df.insert(0, "順位", range(1, len(summary_df) + 1))

    # ② 直近12ヶ月の重ね合わせ推移
    if not sub_all.empty:
        all_yms = sorted(sub_all["年月"].dropna().unique().tolist())[-12:]
        t_sub = sub_all[sub_all["年月"].isin(all_yms)]
        trend_long_df = t_sub.groupby(["年月", "商品コード"], as_index=False).agg(数量=("数量", "sum"), 販売金額=("金額", "sum")).sort_values(["年月", "商品コード"])
    else:
        trend_long_df = pd.DataFrame()

    # ③ 得意先 × 選択品番 クロス導入マトリクス（ピボット表＋未導入提案列！）
    if not cur.empty:
        piv = cur.pivot_table(index="得意先名", columns="商品コード", values="数量", aggfunc="sum", fill_value=0)
        for sk in sku_list:
            if sk not in piv.columns:
                piv[sk] = 0
        piv = piv[sku_list].copy()
        staff_map = cur.groupby("得意先名")["担当者"].last().to_dict()
        amt_map = cur.groupby("得意先名")["金額"].sum().to_dict()
        piv["合計数量"] = piv[sku_list].sum(axis=1).astype(int)
        piv["合計販売金額"] = [int(amt_map.get(cn, 0)) for cn in piv.index]
        piv["導入品番数"] = (piv[sku_list] > 0).sum(axis=1).astype(int)
        piv["提案チャンス（未導入品番）"] = [
            (" ／ ".join([sk for sk in sku_list if int(piv.loc[cn, sk]) == 0]) or "✅ 全品番導入済")
            for cn in piv.index
        ]
        piv.insert(0, "担当者", [staff_map.get(cn, "") for cn in piv.index])
        matrix_df = piv.reset_index().sort_values(["合計数量", "合計販売金額"], ascending=[False, False]).reset_index(drop=True)
        matrix_df.insert(0, "順位", range(1, len(matrix_df) + 1))
    else:
        matrix_df = pd.DataFrame()

    tot_amt = int(summary_df["販売金額"].sum())
    tot_qty = int(summary_df["数量"].sum())
    tot_prof = int(summary_df["粗利額"].sum())
    mgn_tot = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    gap_cust_cnt = int((matrix_df["導入品番数"] < len(sku_list)).sum()) if not matrix_df.empty else 0

    best_qty = summary_df.iloc[0]
    best_amt = summary_df.sort_values("販売金額", ascending=False).iloc[0]
    insights = [
        f"**比較サマリー（{' vs '.join(sku_list)}）**：選択{len(sku_list)}品番の合計は **¥{tot_amt:,}**（**{tot_qty:,}個**・平均粗利率 **{mgn_tot}**）。",
        f"**売れ数1位 vs 金額1位**：数量トップは **`{best_qty['商品コード']}`**（**{int(best_qty['数量']):,}個**・単価 ¥{int(best_qty['平均単価']):,}）、金額トップは **`{best_amt['商品コード']}`**（**¥{int(best_amt['販売金額']):,}**・粗利率 {best_amt['粗利率']}）。",
    ]
    if not matrix_df.empty and gap_cust_cnt > 0:
        g1 = matrix_df[matrix_df["導入品番数"] < len(sku_list)].iloc[0]
        insights.append(
            f"**クロス導入ギャップ発見**：購入社のうち **{gap_cust_cnt}社** が選択品番の一部しか導入していません。最有力は **{g1['得意先名']}**（合計 {int(g1['合計数量']):,}個購入中 → **{g1['提案チャンス（未導入品番）']}** を即提案可能！）。"
        )

    kpis = [
        {"label": f"比較対象（{len(sku_list)}品番合計）", "value": f"¥{tot_amt:,}", "sub": f"合計 {tot_qty:,}個 ／ 粗利率 {mgn_tot}"},
        {"label": "売れ数トップ品番", "value": str(best_qty["商品コード"]), "sub": f"{int(best_qty['数量']):,}個（導入 {int(best_qty['導入社数'])}社）"},
        {"label": "金額トップ品番", "value": str(best_amt["商品コード"]), "sub": f"¥{int(best_amt['販売金額']):,}（粗利率 {best_amt['粗利率']}）"},
        {"label": "一部未導入の横展開先", "value": f"{gap_cust_cnt:,} 社", "sub": "クロス導入マトリクス参照"},
    ]

    tabs = [
        (f"📦 商品別・横並び比較（{len(summary_df)}品番）", summary_df),
        (f"🔀 得意先×品番 導入マトリクス（{len(matrix_df)}社）", matrix_df),
    ]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    return {
        "title": f"{'_'.join(sku_list[:3])}_徹底比較",
        "pptx_title": f"品番徹底比較：{' vs '.join(sku_list[:4])}",
        "period_label": period_label,
        "sort_by": "qty",
        "kpis": kpis,
        "insights": insights,
        "summary_df": summary_df,
        "trend_long_df": trend_long_df,
        "matrix_df": matrix_df,
        "top_customers": matrix_df["得意先名"].head(10).tolist() if not matrix_df.empty else [],
        "top_skus": sku_list,
        "tabs": tabs,
        "summary_rows": [("比較品番", ", ".join(sku_list)), ("期間", period_label), ("合計売上", tot_amt), ("合計数量", tot_qty), ("平均粗利率", mgn_tot), ("横展開対象社数", gap_cust_cnt)],
        "df": summary_df,
        "draft_text": "",
        "notebook_md": f"# 品番徹底比較：{' vs '.join(sku_list)}（{period_label}）\n",
    }


def build_multi_customer_comparison(customers, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label):
    """🏢 複数得意先の横並び徹底比較（実績比較・12ヶ月推移重ね合わせ・商品×会社ギャップ表）"""
    cust_list = [str(c).strip() for c in (customers or []) if str(c).strip()]
    cust_list = list(dict.fromkeys(cust_list))[:6]
    if df is None or df.empty or not cust_list:
        return {"summary_df": pd.DataFrame(), "trend_long_df": pd.DataFrame(), "gap_df": pd.DataFrame(), "insights": []}

    c_norms = {_norm_key(c): c for c in cust_list}
    sub_all = df[df["得意先名"].map(lambda x: _norm_key(x) in c_norms)].copy()
    cur = sub_all[(sub_all["年月"] >= s_ym) & (sub_all["年月"] <= e_ym)] if not sub_all.empty else pd.DataFrame()
    ly = sub_all[(sub_all["年月"] >= ly_s_ym) & (sub_all["年月"] <= ly_e_ym)] if not sub_all.empty else pd.DataFrame()

    rows = []
    for cn in cust_list:
        ck = _norm_key(cn)
        c_s = cur[cur["得意先名"].map(_norm_key) == ck] if not cur.empty else pd.DataFrame()
        l_s = ly[ly["得意先名"].map(_norm_key) == ck] if not ly.empty else pd.DataFrame()
        amt = int(c_s["金額"].sum()) if not c_s.empty else 0
        qty = int(c_s["数量"].sum()) if not c_s.empty else 0
        prof = int(c_s["粗利額"].sum()) if not c_s.empty else 0
        n_sk = int(c_s["商品コード"].nunique()) if not c_s.empty else 0
        l_amt = int(l_s["金額"].sum()) if not l_s.empty else 0
        rows.append({
            "得意先名": cn,
            "担当者": str(c_s["担当者"].iloc[-1]) if not c_s.empty else "-",
            "数量": qty,
            "販売金額": amt,
            "粗利額": prof,
            "粗利率": f"{(prof/amt*100):.1f}%" if amt > 0 else "-",
            "取扱品目数": n_sk,
            "前年売上": l_amt,
            "前年比": f"{(amt/l_amt*100):.0f}%" if l_amt > 0 else ("新規" if amt > 0 else "-"),
        })
    summary_df = pd.DataFrame(rows).sort_values("販売金額", ascending=False).reset_index(drop=True)
    summary_df.insert(0, "順位", range(1, len(summary_df) + 1))

    if not sub_all.empty:
        all_yms = sorted(sub_all["年月"].dropna().unique().tolist())[-12:]
        trend_long_df = sub_all[sub_all["年月"].isin(all_yms)].groupby(["年月", "得意先名"], as_index=False).agg(販売金額=("金額", "sum"), 数量=("数量", "sum")).sort_values(["年月", "得意先名"])
    else:
        trend_long_df = pd.DataFrame()

    # 商品 × 選択会社 ギャップ表（片方だけ売れている商品を発見！）
    if not cur.empty:
        piv = cur.pivot_table(index=["商品コード", "商品名"], columns="得意先名", values="数量", aggfunc="sum", fill_value=0)
        for cn in cust_list:
            if cn not in piv.columns:
                piv[cn] = 0
        piv = piv[cust_list].copy()
        piv["合計数量"] = piv[cust_list].sum(axis=1).astype(int)
        piv["未導入の会社"] = [
            (" ／ ".join([c.replace("株式会社", "㈱")[:10] for c in cust_list if int(piv.loc[idx, c]) == 0]) or "✅ 全社導入済")
            for idx in piv.index
        ]
        gap_df = piv.reset_index().sort_values("合計数量", ascending=False).head(60).reset_index(drop=True)
        gap_df.insert(0, "順位", range(1, len(gap_df) + 1))
    else:
        gap_df = pd.DataFrame()

    return {"summary_df": summary_df, "trend_long_df": trend_long_df, "gap_df": gap_df}


def _render_kpi_strip_inline(kpis):
    if not kpis:
        return
    colors = ["#2563eb", "#0d9488", "#d97706", "#1e3a8a"]
    parts = []
    for idx, kp in enumerate(kpis[:4]):
        ac = colors[idx % len(colors)]
        parts.append(
            f'<div style="flex:1; min-width:165px; background:#f8fafc; border:1px solid #cbd5e1; border-left:4px solid {ac}; border-radius:8px; padding:9px 12px;">'
            f'<div style="font-size:11px; font-weight:700; color:#64748b;">{kp.get("label", "")}</div>'
            f'<div style="font-size:18px; font-weight:800; color:#0f172a; margin-top:2px;">{kp.get("value", "-")}</div>'
            f'<div style="font-size:11px; font-weight:600; color:{ac}; margin-top:2px;">{kp.get("sub", "")}</div>'
            f'</div>'
        )
    st.markdown('<div style="display:flex; flex-wrap:wrap; gap:8px; margin:6px 0 10px 0;">' + "".join(parts) + "</div>", unsafe_allow_html=True)


def render_inline_sku_and_cust_inspector(
    *,
    act_idx,
    cur_parsed,
    res,
    tabs_data,
    df,
    all_skus,
    all_customers,
    cost_master_dict,
    jan_title_dict,
    jan_master_dict,
    member_default_min_map,
    member_cust_sku_map,
    logi_inv_map,
    yayoi_kakuho_map,
    hacchu_master_map,
    norm_comp_fn,
    render_universal_table,
    generate_multisheet_excel_bytes_fn,
):
    """
    🔬 親の抽出結果（防災トイレ等）を保ったまま、その場で
      ・ABO-2830A / ABO-2710A / ABO-20050 を 1クリックで次々深掘り（360°商品カルテ）
      ・複数品番を並べて徹底比較（比較表＋12ヶ月重ね合わせグラフ＋得意先×品番導入マトリクス＋PPTX/Excel保存）
      ・複数得意先を並べて徹底比較（12ヶ月比較＋商品導入ギャップ表）
    を行えるエース営業マン用インライン比較・深掘りパネルを描画する。
    """
    # 現在の結果に含まれる品番・得意先を上位順に収集
    res_skus = []
    res_custs = []
    parent_cust_df = pd.DataFrame()
    for tl, td in tabs_data:
        if "商品コード" in td.columns:
            for sk in td["商品コード"].dropna().astype(str).tolist():
                if sk not in res_skus:
                    res_skus.append(sk)
        if "得意先名" in td.columns:
            if parent_cust_df.empty and ("会社別" in str(tl) or "得意先" in str(tl)):
                parent_cust_df = td
            for cn in td["得意先名"].dropna().astype(str).tolist():
                if cn not in res_custs:
                    res_custs.append(cn)

    s_ym = cur_parsed.get("s_ym", "")
    e_ym = cur_parsed.get("e_ym", "")
    ly_s_ym = cur_parsed.get("ly_s_ym", "")
    ly_e_ym = cur_parsed.get("ly_e_ym", "")
    period_label = cur_parsed.get("period_label", "")
    today_s = _now_jst_safe().strftime("%Y/%m/%d")
    today_fn = _now_jst_safe().strftime("%Y%m%d")

    sku_pool = res_skus + [s for s in all_skus if s not in res_skus]
    cust_pool = res_custs + [c for c in all_customers if c not in res_custs]

    with st.container(border=True):
        st.markdown("**🔬 エース深掘り ＆ 見比べボード（親リストを消さずに1クリック切替・複数徹底比較）**")
        insp_t1, insp_t2, insp_t3 = st.tabs([
            "⚡ 品番を1クリック切替（360°カルテ）",
            "⚖️ 複数品番を並べて徹底比較",
            "🏢 複数会社を並べて徹底比較",
        ])

        # ==========================================================
        # Tab 1: 品番を1クリック切替（ABO-2830A → ABO-2710A → ABO-20050 を即確認！）
        # ==========================================================
        with insp_t1:
            sel_key = f"_ai_inline_sku_{act_idx}"
            if sel_key not in st.session_state:
                st.session_state[sel_key] = res_skus[0] if res_skus else (all_skus[0] if all_skus else "")

            # 上位8品番の1クリック切替チップボタン（親リストから即ジャンプ！）
            top_chips = res_skus[:8]
            if top_chips:
                st.caption("👆 気になる品番をクリックすると、下の360°カルテが即切り替わります（親の分析は消えません）：")
                for row_s in range(0, len(top_chips), 4):
                    chunk = top_chips[row_s: row_s + 4]
                    ccols = st.columns(len(chunk))
                    for ci, c_sk in enumerate(chunk):
                        is_on = (st.session_state.get(sel_key) == c_sk)
                        short_nm = str((jan_title_dict or {}).get(c_sk, ""))[:10]
                        with ccols[ci]:
                            if st.button(
                                f"{'▶ ' if is_on else '📦 '}{c_sk} {short_nm}",
                                key=f"ai_chip_sku_{act_idx}_{row_s + ci}",
                                type="primary" if is_on else "secondary",
                                use_container_width=True,
                            ):
                                st.session_state[sel_key] = c_sk
                                st.rerun()

            # 任意の品番を直接検索選択できるプルダウン（57品番以上でも一発指定！）
            cur_sk = st.session_state.get(sel_key) or (sku_pool[0] if sku_pool else "")
            pick_idx = sku_pool.index(cur_sk) if cur_sk in sku_pool else 0
            picked_sk = st.selectbox(
                "🔍 他の品番も直接検索・切替（現在の結果が上位に並んでいます）",
                sku_pool[:400],
                index=min(pick_idx, max(0, min(len(sku_pool), 400) - 1)),
                format_func=lambda s: f"{s} ｜ {(jan_title_dict or {}).get(s, '')[:28]}",
                key=f"ai_inline_sku_sb_{act_idx}",
            ) if sku_pool else ""
            if picked_sk and picked_sk != st.session_state.get(sel_key):
                st.session_state[sel_key] = picked_sk

            active_sk = st.session_state.get(sel_key)
            if active_sk:
                dos = build_single_sku_dossier(
                    active_sk, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
                    parent_cust_pool=parent_cust_df,
                    cost_master_dict=cost_master_dict,
                    jan_title_dict=jan_title_dict,
                    jan_master_dict=jan_master_dict,
                    member_default_min_map=member_default_min_map,
                    member_cust_sku_map=member_cust_sku_map,
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    hacchu_master_map=hacchu_master_map,
                    norm_comp_fn=norm_comp_fn,
                )
                st.markdown(f"##### 📋 【`{dos['sku']}`】 {dos['name']}　`JAN: {dos['jan'] or '-'}`")
                _render_kpi_strip_inline(dos["kpis"])

                # 12ヶ月推移グラフ（左）＋ 単体カルテ出力ボタン＆所見（右）
                g_col, i_col = st.columns([1.4, 1.0])
                with g_col:
                    tdf = dos["trend_df"]
                    if go is not None and not tdf.empty:
                        fig_t = go.Figure()
                        fig_t.add_trace(go.Bar(x=tdf["年月"], y=tdf["数量"], name="数量(個)", marker_color="#2563eb", text=tdf["数量"].map(lambda v: f"{int(v):,}"), textposition="outside"))
                        fig_t.update_layout(
                            title=dict(text=f"📅 {active_sk} 直近12ヶ月 売れ数推移", font=dict(size=13)),
                            height=250, margin=dict(l=12, r=12, t=34, b=20),
                            plot_bgcolor="#ffffff", paper_bgcolor="#ffffff", yaxis=dict(gridcolor="#e2e8f0"),
                        )
                        st.plotly_chart(fig_t, use_container_width=True, config={"displayModeBar": False})
                with i_col:
                    for ins in dos["insights"]:
                        st.markdown(f"- {ins}")
                    dos_tabs_ok = [(tl, td) for tl, td in dos["tabs"] if not td.empty]
                    if dos_tabs_ok:
                        d_pptx = generate_sales_assistant_pptx_bytes(dos, query_text=f"{active_sk} 商品カルテ", created_date=today_s, mode="meeting")
                        d_xlsx = generate_multisheet_excel_bytes_fn(
                            [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or "一覧", td) for tl, td in dos_tabs_ok],
                            summary_rows=dos["summary_rows"], insights=dos["insights"], sort_by="qty",
                        )
                        b1, b2 = st.columns(2)
                        with b1:
                            st.download_button(f"📊 {active_sk} PPTX", data=d_pptx, file_name=f"{active_sk}_カルテ_{today_fn}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True, key=f"ai_dos_pptx_{act_idx}_{active_sk}")
                        with b2:
                            st.download_button(f"📥 {active_sk} Excel", data=d_xlsx, file_name=f"{active_sk}_カルテ_{today_fn}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"ai_dos_xlsx_{act_idx}_{active_sk}")

                dt1, dt2, dt3 = st.tabs([
                    f"🏢 購入全得意先（{len(dos['buyers_df'])}社・卸単価＆ロット単価付）",
                    f"🎯 同カテゴリ購入中だが {active_sk} 未導入（{len(dos['unadopted_df'])}社）",
                    f"📅 直近12ヶ月数値表（{len(dos['trend_df'])}ヶ月）",
                ])
                with dt1:
                    if not dos["buyers_df"].empty:
                        render_universal_table(dos["buyers_df"].head(200), max_h=320)
                    else:
                        st.info("対象期間の購入実績はありません。")
                with dt2:
                    if not dos["unadopted_df"].empty:
                        render_universal_table(dos["unadopted_df"].head(100), max_h=320)
                    else:
                        st.info("同カテゴリ購入社はすべて導入済み、または単体分析モードです。")
                with dt3:
                    if not dos["trend_df"].empty:
                        render_universal_table(dos["trend_df"], max_h=320)

        # ==========================================================
        # Tab 2: 複数品番を並べて徹底比較（ABO-2830A vs ABO-2710A vs ABO-20050！）
        # ==========================================================
        with insp_t2:
            def_cmp = res_skus[:3] if len(res_skus) >= 2 else sku_pool[:3]
            cmp_skus = st.multiselect(
                "⚖️ 見比べたい品番を複数選択してください（例：ABO-2830A, ABO-2710A, ABO-20050 — 最大8品番）",
                sku_pool[:400],
                default=[s for s in def_cmp if s in sku_pool[:400]],
                format_func=lambda s: f"{s} ｜ {(jan_title_dict or {}).get(s, '')[:20]}",
                max_selections=8,
                key=f"ai_cmp_skus_{act_idx}",
            )
            if len(cmp_skus) >= 2:
                cmp_res = build_multi_sku_comparison(
                    cmp_skus, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
                    cost_master_dict=cost_master_dict,
                    jan_title_dict=jan_title_dict,
                    member_default_min_map=member_default_min_map,
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    hacchu_master_map=hacchu_master_map,
                )
                _render_kpi_strip_inline(cmp_res["kpis"])
                for ins in cmp_res["insights"]:
                    st.markdown(f"- {ins}")

                # 12ヶ月トレンド重ね合わせ折れ線グラフ
                t_long = cmp_res["trend_long_df"]
                if go is not None and not t_long.empty:
                    fig_ov = go.Figure()
                    palette = ["#2563eb", "#059669", "#d97706", "#dc2626", "#7c3aed", "#0891b2", "#be123c", "#475569"]
                    for si, sk in enumerate(cmp_skus):
                        s_sub = t_long[t_long["商品コード"] == sk]
                        if not s_sub.empty:
                            fig_ov.add_trace(go.Scatter(
                                x=s_sub["年月"], y=s_sub["数量"], mode="lines+markers",
                                name=f"{sk}", line=dict(width=2.6, color=palette[si % len(palette)]),
                            ))
                    fig_ov.update_layout(
                        title=dict(text="📈 選択品番 直近12ヶ月 売れ数トレンド重ね合わせ比較", font=dict(size=13.5)),
                        height=280, margin=dict(l=16, r=16, t=36, b=24),
                        plot_bgcolor="#ffffff", paper_bgcolor="#ffffff", yaxis=dict(gridcolor="#e2e8f0"),
                        legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1),
                    )
                    st.plotly_chart(fig_ov, use_container_width=True, config={"displayModeBar": False})

                # 比較レポート PPTX / Excel 即保存
                cmp_tabs_ok = [(tl, td) for tl, td in cmp_res["tabs"] if not td.empty]
                if cmp_tabs_ok:
                    c_pptx = generate_sales_assistant_pptx_bytes(cmp_res, query_text=f"{' vs '.join(cmp_skus)} 比較", created_date=today_s, mode="meeting")
                    c_xlsx = generate_multisheet_excel_bytes_fn(
                        [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or "比較", td) for tl, td in cmp_tabs_ok],
                        summary_rows=cmp_res["summary_rows"], insights=cmp_res["insights"], sort_by="qty",
                    )
                    cb1, cb2 = st.columns(2)
                    with cb1:
                        st.download_button("📊 この複数品番比較を PowerPoint (.pptx) 保存", data=c_pptx, file_name=f"品番比較_{today_fn}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", type="primary", use_container_width=True, key=f"ai_cmp_pptx_{act_idx}")
                    with cb2:
                        st.download_button("📥 この複数品番比較を Excel (.xlsx) 保存", data=c_xlsx, file_name=f"品番比較_{today_fn}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"ai_cmp_xlsx_{act_idx}")

                ct1, ct2 = st.tabs([
                    f"📊 横並びスペック＆実績比較（{len(cmp_res['summary_df'])}品番）",
                    f"🔀 得意先×選択品番 導入マトリクス（{len(cmp_res['matrix_df'])}社・未導入提案付き）",
                ])
                with ct1:
                    render_universal_table(cmp_res["summary_df"], max_h=320)
                with ct2:
                    if not cmp_res["matrix_df"].empty:
                        render_universal_table(cmp_res["matrix_df"].head(200), max_h=340)
            else:
                st.info("👆 2品番以上を選択すると、横並び比較表・12ヶ月重ね合わせグラフ・得意先×品番クロス導入マトリクスが即表示されます！")

        # ==========================================================
        # Tab 3: 複数会社を並べて徹底比較
        # ==========================================================
        with insp_t3:
            def_cc = res_custs[:3] if len(res_custs) >= 2 else cust_pool[:3]
            cmp_custs = st.multiselect(
                "🏢 見比べたい得意先を複数選択してください（最大6社）",
                cust_pool[:400],
                default=[c for c in def_cc if c in cust_pool[:400]],
                max_selections=6,
                key=f"ai_cmp_custs_{act_idx}",
            )
            if len(cmp_custs) >= 2:
                c_cmp = build_multi_customer_comparison(cmp_custs, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label)
                tlc = c_cmp["trend_long_df"]
                if go is not None and not tlc.empty:
                    fig_cc = go.Figure()
                    palette = ["#0d9488", "#2563eb", "#d97706", "#dc2626", "#7c3aed", "#475569"]
                    for ci_k, cn in enumerate(cmp_custs):
                        c_sub_t = tlc[tlc["得意先名"] == cn]
                        if not c_sub_t.empty:
                            fig_cc.add_trace(go.Scatter(
                                x=c_sub_t["年月"], y=c_sub_t["販売金額"], mode="lines+markers",
                                name=cn.replace("株式会社", "㈱")[:14],
                                line=dict(width=2.6, color=palette[ci_k % len(palette)]),
                            ))
                    fig_cc.update_layout(
                        title=dict(text="📈 選択得意先 直近12ヶ月 売上トレンド比較", font=dict(size=13.5)),
                        height=270, margin=dict(l=16, r=16, t=36, b=24),
                        plot_bgcolor="#ffffff", paper_bgcolor="#ffffff", yaxis=dict(gridcolor="#e2e8f0"),
                        legend=dict(orientation="h", yanchor="bottom", y=1.01, xanchor="right", x=1),
                    )
                    st.plotly_chart(fig_cc, use_container_width=True, config={"displayModeBar": False})

                cct1, cct2 = st.tabs([
                    f"🏢 会社別 横並び比較（{len(c_cmp['summary_df'])}社）",
                    f"🎯 商品×選択会社 導入ギャップ表（片方だけ買ってる商品）",
                ])
                with cct1:
                    render_universal_table(c_cmp["summary_df"], max_h=300)
                with cct2:
                    if not c_cmp["gap_df"].empty:
                        render_universal_table(c_cmp["gap_df"], max_h=340)
            else:
                st.info("👆 2社以上を選択すると、売上推移の重ね合わせグラフと「A社は買ってるけどB社は未導入の商品」ギャップ表が即表示されます！")
