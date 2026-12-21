# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント：各種集計・診断・提案クエリ実行エンジン群
（Streamlit 非依存の確定集計ロジック）
"""
import re
import unicodedata

import pandas as pd

from core.chat_datagen import to_hiragana_norm
from core.inventory_calc import compute_pseudo_rt_sku_stock
from core.normalizers import (
    _exclude_smilekids_cust,
    _now_jst_safe,
    clean_num,
    normalize_target_staff_name,
)
from views.ai_query_parser import (
    _format_clause_label,
    _norm_search_text,
    _norm_text_for_match,
    _shift_ym_years,
    _strip_corp_suffix,
)
from views.proposals_view import (
    PROPOSAL_POINT_MAP,
    PROPOSAL_STATUS_LIST,
    _get_proposal_stale_days,
    _get_proposal_ym,
    build_proposals_notebook_markdown,
)


def _df_to_simple_md(df_in, max_rows=30):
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
    if len(df_in) > max_rows:
        lines.append(f"\n*※上位 {max_rows} 件を抜粋（全 {len(df_in):,} 件）*")
    return "\n".join(lines)


def _match_clauses_on_blob(blob, norm_clauses):
    for cl in norm_clauses:
        if isinstance(cl, tuple):
            if not any(sub in blob for sub in cl):
                return False
        else:
            if cl not in blob:
                return False
    return True


def _filter_df_by_skus_and_keywords(df_in, exact_skus, prefix_skus, product_keywords, sku_norm_pairs=None, pname_norm_pairs=None):
    """売上分析画面と同一の正規化基準で商品絞り込みを行う純粋関数（OR同義語グループ＋AND検索対応）"""
    if df_in is None or df_in.empty:
        return pd.DataFrame()
    mask = pd.Series(False, index=df_in.index)

    sku_targets = set(exact_skus or [])
    for _, hits in (prefix_skus or []):
        sku_targets.update(hits)
    if sku_targets:
        mask = mask | df_in["商品コード"].isin(sku_targets)

    if product_keywords:
        norm_clauses = []
        for k in product_keywords:
            if isinstance(k, tuple):
                t_n = tuple(_norm_search_text(x) for x in k if _norm_search_text(x))
                if t_n:
                    norm_clauses.append(t_n)
            else:
                kn = _norm_search_text(k)
                if kn:
                    norm_clauses.append(kn)
        if norm_clauses:
            if sku_norm_pairs is not None and pname_norm_pairs is not None:
                matched_skus = {sk for sk, blob in sku_norm_pairs if _match_clauses_on_blob(blob, norm_clauses)}
                matched_pnames = {pn for pn, npn in pname_norm_pairs if _match_clauses_on_blob(npn, norm_clauses)}
                if matched_skus:
                    mask = mask | df_in["商品コード"].isin(matched_skus)
                if matched_pnames:
                    mask = mask | df_in["商品名"].isin(matched_pnames)
            else:
                blob_s = (df_in["商品コード"].astype(str) + " " + df_in["商品名"].astype(str)).map(_norm_search_text)
                kw_m = blob_s.map(lambda b: _match_clauses_on_blob(b, norm_clauses))
                mask = mask | kw_m

    return df_in[mask]


def _build_product_sales_insights_and_crosssell(prod_df, cust_df, cur_df, ly_df, tot_amt, tot_qty, tot_prof, ly_amt, sort_by):
    """確定集計データから営業会議でそのまま語れる所見・気づき＆未導入横展開リストを自動生成"""
    insights = []
    mgn_pct = (tot_prof / tot_amt * 100.0) if tot_amt > 0 else 0.0
    mgn_eval = "高収益商材" if mgn_pct >= 50 else ("標準収益帯" if mgn_pct >= 35 else "粗利改善余地あり")

    # 1) 規模＆前年比所見
    if ly_amt > 0:
        yoy = tot_amt / ly_amt * 100.0
        diff_amt = tot_amt - ly_amt
        tone = "大幅伸長" if yoy >= 130 else ("堅調推移" if yoy >= 100 else "前年割れ・要フォロー")
        insights.append(
            f"**全体概況**：販売金額 **¥{tot_amt:,}**（数量 **{tot_qty:,}個**）で前年比 **{yoy:.1f}%**（{diff_amt:+,}円・{tone}）。粗利率は **{mgn_pct:.1f}%**（{mgn_eval}）。"
        )
    else:
        insights.append(
            f"**全体概況**：販売金額 **¥{tot_amt:,}**（数量 **{tot_qty:,}個**）、粗利額 **¥{tot_prof:,}**（粗利率 **{mgn_pct:.1f}%**・{mgn_eval}）。"
        )

    # 2) 主力品番（売れ数1位 vs 金額1位・高粗利）
    if prod_df is not None and not prod_df.empty:
        p1 = prod_df.iloc[0]
        top3_p_amt = int(prod_df.head(3)["販売金額"].sum())
        top3_p_share = (top3_p_amt / tot_amt * 100.0) if tot_amt > 0 else 0.0
        metric_lbl = "売れ数1位" if sort_by == "qty" else "売上1位"
        insights.append(
            f"**主力品番**：{metric_lbl}は **`{p1['商品コード']}` {p1['商品名']}**（**{int(p1['数量']):,}個** ／ ¥{int(p1['販売金額']):,} ／ 粗利率 {p1['粗利率']}）。上位3品番で売上の **{top3_p_share:.1f}%** を構成。"
        )

    # 3) 得意先集中度（パレート診断）
    if cust_df is not None and not cust_df.empty:
        c1 = cust_df.iloc[0]
        top3_c_amt = int(cust_df.head(3)["販売金額"].sum())
        top3_c_share = (top3_c_amt / tot_amt * 100.0) if tot_amt > 0 else 0.0
        c1_share = (int(c1["販売金額"]) / tot_amt * 100.0) if tot_amt > 0 else 0.0
        risk_txt = "上位集中度が高いため、主力先フォローと中堅層への横展開が鍵" if top3_c_share >= 50 else "幅広い得意先へ分散導入されており安定した売れ方"
        insights.append(
            f"**得意先構造**：1位は **{c1['得意先名']}**（担当：{c1['担当者']} ／ **{int(c1['数量']):,}個**・¥{int(c1['販売金額']):,}・構成比 {c1_share:.1f}%）。上位3社シェア **{top3_c_share:.1f}%**（{risk_txt}）。"
        )

    # 4) 前年比の牽引・減少ドライバー
    if cust_df is not None and not cust_df.empty and "前年売上" in cust_df.columns:
        tmp_c = cust_df.copy()
        tmp_c["_diff"] = tmp_c["販売金額"] - tmp_c["前年売上"]
        up_top = tmp_c[tmp_c["_diff"] > 0].sort_values("_diff", ascending=False).head(2)
        if not up_top.empty:
            up_str = "・".join([f"{r['得意先名']}(+¥{int(r['_diff']):,})" for _, r in up_top.iterrows()])
            insights.append(f"**成長ドライバー**：前年からの売上伸長を牽引したのは **{up_str}**。")

    if ly_df is not None and not ly_df.empty and cur_df is not None:
        ly_c_sum = ly_df.groupby("得意先名")["金額"].sum()
        cur_c_sum = cur_df.groupby("得意先名")["金額"].sum() if not cur_df.empty else pd.Series(dtype=float)
        diff_s = (cur_c_sum.reindex(ly_c_sum.index).fillna(0) - ly_c_sum).sort_values()
        drops = diff_s[diff_s < 0].head(2)
        if not drops.empty:
            drop_str = "・".join([f"{k}({int(v):+,}円)" for k, v in drops.items()])
            insights.append(f"**要フォロー先（前年比減）**：前年実績から落としている優先確認先は **{drop_str}**。")

    # 5) 未導入・横展開（クロスセル）チャンス表を自動生成
    crosssell_df = pd.DataFrame()
    if prod_df is not None and len(prod_df) >= 2 and cur_df is not None and not cur_df.empty and cust_df is not None and not cust_df.empty:
        top_skus = prod_df.head(3)["商品コード"].tolist()
        sku_name_map = dict(zip(prod_df["商品コード"], prod_df["商品名"]))
        cust_bought = cur_df.groupby("得意先名")["商品コード"].apply(set).to_dict()
        cs_rows = []
        for _, cr in cust_df.head(25).iterrows():
            cn = cr["得意先名"]
            bought = cust_bought.get(cn, set())
            missing = [f"{sk}({str(sku_name_map.get(sk, ''))[:12]})" for sk in top_skus if sk not in bought]
            if missing:
                cs_rows.append({
                    "得意先名": cn,
                    "担当者": cr["担当者"],
                    "購入済品目数": int(cr["取扱品目数"]),
                    "数量": int(cr["数量"]),
                    "販売金額": int(cr["販売金額"]),
                    "提案候補（未導入の主力品番）": " ／ ".join(missing),
                })
        if cs_rows:
            crosssell_df = pd.DataFrame(cs_rows)
            crosssell_df.insert(0, "順位", range(1, len(crosssell_df) + 1))
            top_cs = crosssell_df.iloc[0]
            insights.append(
                f"**横展開（次の一手）**：購入実績がある上位社のうち **{len(crosssell_df)}社** が主力TOP3品番のいずれかを未導入。まずは **{top_cs['得意先名']}**（担当：{top_cs['担当者']}）へ **{top_cs['提案候補（未導入の主力品番）']}** の追加提案が有力。"
            )

    return insights, crosssell_df


def execute_customer_price_query(
    cust_name,
    df,
    s_ym,
    e_ym,
    period_label,
    *,
    member_cust_sku_map,
    est_cust_rank_map,
    rank_price_master_map,
    member_default_min_map,
    cost_master_dict,
    jan_master_dict,
    jan_title_dict,
    norm_comp_fn,
    raise_pct=None,
    sort_by="sales",
):
    """指定会社の現状登録価格（ロット単価＋購入実績品目のランク単価）と直近売上を100%正確に抽出"""
    c_raw = str(cust_name or "").strip()
    c_nosp = re.sub(r'[\s\u3000\xa0]+', '', c_raw)
    c_norm = norm_comp_fn(c_raw) if norm_comp_fn else c_nosp
    key_cands = {k for k in (c_raw, c_nosp, c_norm) if k}

    lot_sku_prices = {}
    for (mc_k, sk_k), pr_v in (member_cust_sku_map or {}).items():
        if mc_k in key_cands and int(clean_num(pr_v)) > 0:
            lot_sku_prices[str(sk_k).strip()] = int(clean_num(pr_v))

    cust_rank = ""
    for ck in (c_raw, c_norm):
        if ck and ck in (est_cust_rank_map or {}):
            cust_rank = est_cust_rank_map[ck]
            break

    sales_by_sku, qty_by_sku, name_from_df = {}, {}, {}
    if df is not None and not df.empty:
        c_scope = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym)]
        c_sub = c_scope[c_scope["得意先名"].map(lambda x: _norm_text_for_match(x) == _norm_text_for_match(c_raw))]
        if not c_sub.empty:
            grp = c_sub.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 数量=("数量", "sum"), 金額=("金額", "sum"))
            for _, gr in grp.iterrows():
                sk = str(gr["商品コード"]).strip()
                sales_by_sku[sk] = int(gr["金額"])
                qty_by_sku[sk] = int(gr["数量"])
                name_from_df[sk] = str(gr["商品名"]).strip()

    all_target_skus = sorted(set(lot_sku_prices.keys()) | set(sales_by_sku.keys()))
    rows = []
    for sk in all_target_skus:
        lot_p = lot_sku_prices.get(sk, 0)
        rk_p = int((rank_price_master_map or {}).get((sk, cust_rank), 0) or 0) if cust_rank else 0
        min_p = int((member_default_min_map or {}).get(sk, 0) or 0)
        if lot_p > 0:
            cur_p, price_src = lot_p, "ロット単価（個別登録）"
        elif rk_p > 0:
            cur_p, price_src = rk_p, f"ランク価格（{cust_rank}）"
        else:
            cur_p, price_src = 0, "未登録（実績のみ）"

        cost_v = int(round(clean_num((cost_master_dict or {}).get(sk, 0))))
        prof_u = (cur_p - cost_v) if cur_p > 0 else 0
        mgn_s = f"{(prof_u / cur_p * 100):.1f}%" if cur_p > 0 else "-"
        pname = (jan_title_dict or {}).get(sk) or name_from_df.get(sk) or sk
        jan = (jan_master_dict or {}).get(sk, "")
        q_hist = qty_by_sku.get(sk, 0)
        s_hist = sales_by_sku.get(sk, 0)

        row_d = {
            "商品コード": sk,
            "商品名": pname,
            "JANコード": jan,
            "単価区分": price_src,
            "現状登録単価": cur_p,
            "現行原価": cost_v,
            "現行粗利額": prof_u,
            "現行粗利率": mgn_s,
            "基準最低下代": min_p,
            "期間販売数": q_hist,
            "期間販売金額": s_hist,
        }
        if raise_pct is not None and raise_pct > 0:
            new_p = int(round(cur_p * (1.0 + raise_pct / 100.0))) if cur_p > 0 else 0
            new_mgn = f"{((new_p - cost_v) / new_p * 100):.1f}%" if new_p > 0 else "-"
            row_d[f"試算単価(+{raise_pct:g}%)"] = new_p
            row_d["改定後粗利率"] = new_mgn
            row_d["年間増収試算"] = (new_p - cur_p) * q_hist if (new_p > 0 and cur_p > 0) else 0
        rows.append(row_d)

    res_df = pd.DataFrame(rows)
    if not res_df.empty:
        sort_cols = ["期間販売数", "期間販売金額"] if sort_by == "qty" else ["期間販売金額", "期間販売数"]
        res_df = res_df.sort_values(by=sort_cols + ["現状登録単価"], ascending=[False, False, False]).reset_index(drop=True)
        res_df.insert(0, "番号", range(1, len(res_df) + 1))

    tot_sales = int(res_df["期間販売金額"].sum()) if not res_df.empty else 0
    lot_cnt = len(lot_sku_prices)
    active_cnt = len(sales_by_sku)
    inc_tot = int(res_df["年間増収試算"].sum()) if (raise_pct and not res_df.empty and "年間増収試算" in res_df.columns) else 0

    low_mgn_cnt = 0
    if not res_df.empty:
        low_mgn_cnt = int(res_df.apply(lambda r: (r["現状登録単価"] > 0 and r["現行原価"] > 0 and (r["現行粗利額"] / r["現状登録単価"]) < 0.35), axis=1).sum())

    insights = [
        f"**価格登録状況**：個別ロット単価 **{lot_cnt:,}品目**・加盟店ランク **`{cust_rank or '未設定'}`**・直近稼働 **{active_cnt:,}品目**（合計売上 **¥{tot_sales:,}**）。",
    ]
    if low_mgn_cnt > 0:
        insights.append(f"**粗利改善の優先対象**：現行粗利率35%未満の品目が **{low_mgn_cnt}品目** あります。値上げ交渉ではこれらの品目から優先的に改定根拠を提示するのが効果的です。")
    if raise_pct and inc_tot > 0:
        insights.append(f"**値上げインパクト試算**：一律 **+{raise_pct:g}%** 改定した場合、直近販売数ベースで **+¥{inc_tot:,}** の粗利・売上改善が見込めます。")

    kpis = [
        {"label": "対象品目数", "value": f"{len(res_df):,} 品目", "sub": f"個別登録 {lot_cnt:,} / 稼働 {active_cnt:,}"},
        {"label": "期間売上合計", "value": f"¥{tot_sales:,}", "sub": f"ランク：{cust_rank or '未設定'}"},
        {"label": "粗利35%未満品目", "value": f"{low_mgn_cnt:,} 品目", "sub": "値上げ優先見直し候補"},
        {"label": f"+{raise_pct:g}% 増収試算" if raise_pct else "改定試算", "value": f"+¥{inc_tot:,}" if raise_pct else "未指定", "sub": "直近販売数ベース"},
    ]

    raise_note = f"（**+{raise_pct:g}% 値上げ試算付き**）" if raise_pct else ""
    summary_md = (
        f"### 🏷️ 【{c_raw}】の現状登録価格 ＆ 実績データ{raise_note}\n"
        f"- **個別ロット単価 登録品目数**：**{lot_cnt:,} 品目** ／ **加盟店ランク**：`{cust_rank or '未設定'}`\n"
        f"- **参照売上期間（{period_label}）**：稼働 **{active_cnt:,} 品目** ／ 合計売上 **¥{tot_sales:,}**"
    )
    summary_rows = [
        ("対象得意先", c_raw),
        ("加盟店ランク", cust_rank or "未設定"),
        ("個別ロット単価登録数", lot_cnt),
        ("参照売上期間", period_label),
        ("期間売上合計(税別)", tot_sales),
        ("抽出対象品目数", len(res_df)),
    ]
    if raise_pct and inc_tot > 0:
        summary_rows.append((f"+{raise_pct:g}% 増収インパクト試算", inc_tot))

    draft_mail = (
        f"件名：商品価格改定のお願い（スマイルキッズ株式会社）\n\n"
        f"{c_raw}\nご担当者様\n\n"
        f"平素は格別のご高配を賜り、厚く御礼申し上げます。\n"
        f"スマイルキッズ株式会社でございます。\n\n"
        f"さて、昨今の原材料価格および物流コストの高騰に伴い、誠に心苦しい限りではございますが、\n"
        f"貴社お取引商品（対象 {len(res_df):,} 品目）につきまして価格改定をお願い申し上げたくご連絡いたしました。\n"
        f"現行価格および改定案の詳細につきましては、添付の価格一覧（Excel）をご確認いただけますと幸いです。\n\n"
        f"何卒諸事情ご賢察のうえ、ご理解とご協力を賜りますようお願い申し上げます。"
    )
    nb_md = (
        f"# 値上げ・現状登録価格レポート：{c_raw}\n"
        f"- 参照売上期間: {period_label} / 合計売上: ¥{tot_sales:,}\n"
        f"- 個別登録品目数: {lot_cnt:,} / ランク: {cust_rank or '未設定'}\n\n"
        f"## 登録価格・直近売上一覧\n" + _df_to_simple_md(res_df, max_rows=80)
    )
    next_actions = [
        (f"📈 {c_raw[:12]} の10%値上げ試算を出す", f"{c_raw} の現状の価格登録データを出して（10%値上げ試算）") if not raise_pct else (f"📈 {c_raw[:12]} の15%値上げ試算を比較", f"{c_raw} の現状の価格登録データを出して（15%値上げ試算）"),
        (f"🏢 {c_raw[:12]} の今年度売上と前年比を見る", f"{c_raw} の今年度の売上と前年比を出して"),
    ]
    return {
        "title": f"{c_raw}_現状登録価格一覧",
        "pptx_title": f"{c_raw} 価格改定・現状登録単価レポート",
        "period_label": period_label,
        "sort_by": sort_by,
        "kpis": kpis,
        "insights": insights,
        "next_actions": next_actions,
        "summary_md": summary_md,
        "summary_rows": summary_rows,
        "df": res_df,
        "tabs": [("🏷️ 現状登録価格一覧", res_df)],
        "draft_text": draft_mail,
        "notebook_md": nb_md,
    }


def _apply_sort_and_top_n(df_in, sort_by, amt_col="販売金額", qty_col="数量", prof_col="粗利額", ly_amt_col="前年売上", top_n=None, rank_col="順位"):
    """指定ソート順（数量/金額/粗利額/高粗利率/低粗利率/前年増減）と上位N件制限を適用するヘルパー"""
    if df_in is None or df_in.empty:
        return df_in
    d = df_in.copy()
    if amt_col in d.columns and prof_col in d.columns:
        d["_mgn_num"] = d.apply(lambda r: (r[prof_col] / r[amt_col] * 100.0) if r[amt_col] > 0 else -999.0, axis=1)
    else:
        d["_mgn_num"] = 0.0
    if amt_col in d.columns and ly_amt_col in d.columns:
        d["_diff_num"] = d[amt_col] - d[ly_amt_col]
    else:
        d["_diff_num"] = 0

    if sort_by == "qty" and qty_col in d.columns:
        d = d.sort_values([qty_col, amt_col], ascending=[False, False])
    elif sort_by == "profit" and prof_col in d.columns:
        d = d.sort_values([prof_col, amt_col], ascending=[False, False])
    elif sort_by == "margin_desc":
        d = d.sort_values(["_mgn_num", amt_col], ascending=[False, False])
    elif sort_by == "margin_asc":
        d["_mgn_sort"] = d["_mgn_num"].map(lambda x: 9999.0 if x < -900 else x)
        d = d.sort_values(["_mgn_sort", amt_col], ascending=[True, False]).drop(columns=["_mgn_sort"])
    elif sort_by == "diff_asc":
        d = d.sort_values(["_diff_num", amt_col], ascending=[True, False])
    elif sort_by == "diff_desc":
        d = d.sort_values(["_diff_num", amt_col], ascending=[False, False])
    else:
        d = d.sort_values([amt_col, qty_col], ascending=[False, False])

    d = d.drop(columns=["_mgn_num", "_diff_num"], errors="ignore").reset_index(drop=True)
    if top_n and int(top_n) > 0:
        d = d.head(int(top_n)).reset_index(drop=True)
    if rank_col in d.columns:
        d = d.drop(columns=[rank_col])
    d.insert(0, rank_col, range(1, len(d) + 1))
    return d


def execute_product_sales_query(
    exact_skus,
    prefix_skus,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    product_keywords=None,
    resolution_notes=None,
    alt_keywords=None,
    customer_filter="",
    staff_filter="",
    sort_by="sales",
    top_n=None,
    axes=None,
    jan_title_dict=None,
    sku_norm_pairs=None,
    pname_norm_pairs=None,
    exclude_smilekids=False,
):
    """
    指定商品（品番・シリーズ・日本語キーワード／複合語言い換え）の確定売上・売れ数を
    【商品別】【会社別】【未導入・横展開チャンス】【会社×商品クロス】【月別推移】で抽出し、
    営業アシスタントの所見・PowerPoint用KPI・次の一手ボタンを自動生成する。
    """
    label_parts = list(exact_skus or [])
    for pref, hits in (prefix_skus or []):
        label_parts.append(f"{pref}*({len(hits)}品番)")
    for kw in (product_keywords or []):
        label_parts.append(f"「{_format_clause_label(kw)}」")
    label_sku = " × ".join(label_parts) if label_parts else "対象商品"
    if customer_filter:
        label_sku = f"{customer_filter} × {label_sku}"
    if staff_filter:
        label_sku = f"{staff_filter}担当 × {label_sku}"

    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": f"{label_sku}_売上集計", "summary_md": f"⚠️ `{label_sku}` の売上データが見つかりませんでした。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    if customer_filter:
        c_n = _norm_text_for_match(customer_filter)
        base_df = base_df[base_df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_n)]
    if staff_filter:
        base_df = base_df[base_df["担当者"] == staff_filter]

    matched_all = _filter_df_by_skus_and_keywords(
        base_df, exact_skus, prefix_skus, product_keywords,
        sku_norm_pairs=sku_norm_pairs, pname_norm_pairs=pname_norm_pairs,
    )
    cur_df = matched_all[(matched_all["年月"] >= s_ym) & (matched_all["年月"] <= e_ym)] if not matched_all.empty else pd.DataFrame()
    ly_df = matched_all[(matched_all["年月"] >= ly_s_ym) & (matched_all["年月"] <= ly_e_ym)] if not matched_all.empty else pd.DataFrame()

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_cost = int(cur_df["原価合計"].sum()) if (not cur_df.empty and "原価合計" in cur_df.columns) else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    n_cust = int(cur_df["得意先名"].nunique()) if not cur_df.empty else 0
    n_skus = int(cur_df["商品コード"].nunique()) if not cur_df.empty else 0

    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    ly_qty = int(ly_df["数量"].sum()) if not ly_df.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else ("新規" if tot_amt > 0 else "-")

    sort_lbl = {
        "qty": "売れ数（数量）多い順",
        "sales": "販売金額高い順",
        "profit": "粗利額多い順",
        "margin_desc": "粗利率高い順",
        "margin_asc": "粗利率低い順（利益改善チェック）",
        "diff_asc": "前年比ダウン大きい順",
        "diff_desc": "前年比アップ大きい順",
    }.get(sort_by, "販売金額高い順")
    if top_n:
        sort_lbl += f"（上位{int(top_n)}件表示）"

    if not cur_df.empty:
        prod_df = cur_df.groupby("商品コード", as_index=False).agg(
            商品名=("商品名", "last"),
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            原価合計=("原価合計", "sum") if "原価合計" in cur_df.columns else ("金額", lambda s: 0),
            粗利額=("粗利額", "sum"),
            導入社数=("得意先名", "nunique"),
        )
        if not ly_df.empty:
            ly_p = ly_df.groupby("商品コード", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"))
            prod_df = pd.merge(prod_df, ly_p, on="商品コード", how="left").fillna({"前年数量": 0, "前年売上": 0})
            prod_df["前年数量"] = prod_df["前年数量"].astype(int)
            prod_df["前年売上"] = prod_df["前年売上"].astype(int)
            prod_df["前年比"] = prod_df.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "新規", axis=1)
        else:
            prod_df["前年数量"], prod_df["前年売上"], prod_df["前年比"] = 0, 0, "-"
        prod_df["平均単価"] = (prod_df["販売金額"] / prod_df["数量"].replace(0, 1)).round().astype(int)
        prod_df["粗利率"] = prod_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        prod_df["構成比"] = prod_df["販売金額"].map(lambda x: f"{(x/tot_amt*100):.1f}%" if tot_amt > 0 else "0.0%")
        prod_df = _apply_sort_and_top_n(prod_df, sort_by, top_n=top_n, rank_col="順位")
        prod_df = prod_df[["順位", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率", "導入社数", "構成比", "前年数量", "前年売上", "前年比"]]

        cust_df = cur_df.groupby("得意先名", as_index=False).agg(
            担当者=("担当者", "last"),
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            原価合計=("原価合計", "sum") if "原価合計" in cur_df.columns else ("金額", lambda s: 0),
            粗利額=("粗利額", "sum"),
            取扱品目数=("商品コード", "nunique"),
        )
        if not ly_df.empty:
            ly_c = ly_df.groupby("得意先名", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"))
            cust_df = pd.merge(cust_df, ly_c, on="得意先名", how="left").fillna({"前年数量": 0, "前年売上": 0})
            cust_df["前年数量"] = cust_df["前年数量"].astype(int)
            cust_df["前年売上"] = cust_df["前年売上"].astype(int)
            cust_df["前年比"] = cust_df.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "新規", axis=1)
        else:
            cust_df["前年数量"], cust_df["前年売上"], cust_df["前年比"] = 0, 0, "-"
        cust_df["粗利率"] = cust_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        cust_df["構成比"] = cust_df["販売金額"].map(lambda x: f"{(x/tot_amt*100):.1f}%" if tot_amt > 0 else "0.0%")
        cust_df = _apply_sort_and_top_n(cust_df, sort_by, top_n=top_n, rank_col="順位")
        cust_df = cust_df[["順位", "得意先名", "担当者", "数量", "販売金額", "粗利額", "粗利率", "取扱品目数", "構成比", "前年数量", "前年売上", "前年比"]]

        cross_df = cur_df.groupby(["得意先名", "担当者", "商品コード", "商品名"], as_index=False).agg(
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
        )
        cross_df["平均単価"] = (cross_df["販売金額"] / cross_df["数量"].replace(0, 1)).round().astype(int)
        cross_df["粗利率"] = cross_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        cross_df = _apply_sort_and_top_n(cross_df, sort_by, top_n=top_n, rank_col="番号")
        cross_df = cross_df[["番号", "得意先名", "担当者", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率"]]

        m_trend = cur_df.groupby("年月", as_index=False).agg(
            数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 稼働社数=("得意先名", "nunique"), 品番数=("商品コード", "nunique")
        ).sort_values("年月").reset_index(drop=True)
        m_trend["粗利率"] = m_trend.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    else:
        prod_df = cust_df = cross_df = m_trend = pd.DataFrame()

    insights, crosssell_df = _build_product_sales_insights_and_crosssell(
        prod_df, cust_df, cur_df, ly_df, tot_amt, tot_qty, tot_prof, ly_amt, sort_by
    )

    tab_pool = {
        "product": (f"📦 商品別（{len(prod_df):,}品番）", prod_df),
        "customer": (f"🏢 会社別（{len(cust_df):,}社）", cust_df),
        "crosssell": (f"🎯 未導入・横展開チャンス（{len(crosssell_df):,}社）", crosssell_df),
        "cross": (f"🔀 会社×商品クロス（{len(cross_df):,}組）", cross_df),
        "month": (f"📅 月別推移（{len(m_trend)}ヶ月）", m_trend),
    }
    ordered_keys = []
    for ax in (axes or []):
        if ax in tab_pool and ax not in ordered_keys:
            ordered_keys.append(ax)
    default_order = ["product", "customer", "crosssell", "cross", "month"] if len(prod_df) > 1 else ["customer", "product", "cross", "month"]
    for dk in default_order:
        if dk not in ordered_keys:
            ordered_keys.append(dk)
    tabs = [tab_pool[k] for k in ordered_keys if not tab_pool[k][1].empty]

    first_name = (jan_title_dict or {}).get(exact_skus[0], "") if (exact_skus and len(exact_skus) == 1 and not product_keywords and not prefix_skus) else ""
    title_disp = f"{label_sku}（{first_name}）" if first_name else label_sku
    kpis = [
        {"label": "販売金額合計（税別）", "value": f"¥{tot_amt:,}", "sub": f"前年同期 ¥{ly_amt:,}"},
        {"label": "販売数量合計", "value": f"{tot_qty:,} 個", "sub": f"{n_cust:,} 社・{n_skus:,} 品番"},
        {"label": "粗利額（粗利率）", "value": f"¥{tot_prof:,}", "sub": f"粗利率 {mgn_s}"},
        {"label": "前年同期比", "value": yoy_s, "sub": f"差額 {tot_amt - ly_amt:+,}円"},
    ]

    summary_md = (
        f"### 📦 【{title_disp}】の確定売上・売れ数レポート（{period_label}）\n"
        f"- **販売金額合計**：**¥{tot_amt:,}** ／ **販売数量**：**{tot_qty:,} 個**（**{n_cust:,} 社・{n_skus:,} 品番**）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年同期比**：**{yoy_s}**（前年 ¥{ly_amt:,} / {ly_qty:,}個）\n"
        f"- **並び順**：**{sort_lbl}**"
    )
    summary_rows = [
        ("抽出対象", title_disp),
        ("抽出期間", period_label),
        ("並び順", sort_lbl),
        ("販売金額合計(税別)", tot_amt),
        ("販売数量合計(個)", tot_qty),
        ("原価合計", tot_cost),
        ("粗利額", tot_prof),
        ("粗利率", mgn_s),
        ("前年同期売上", ly_amt),
        ("前年比", yoy_s),
        ("該当社数 / 品番数", f"{n_cust:,} 社 / {n_skus:,} 品番"),
    ]

    # ワンクリック深掘り「次の一手」ボタン生成（コンテキスト引き継ぎ前提の自然な深掘りコマンド！）
    top_customers_list = cust_df["得意先名"].head(10).tolist() if (cust_df is not None and not cust_df.empty) else []
    top_skus_list = prod_df["商品コード"].head(10).tolist() if (prod_df is not None and not prod_df.empty) else []
    next_actions = []
    if top_customers_list and not customer_filter:
        c1_name = str(top_customers_list[0])
        next_actions.append((f"🏢 1位「{c1_name[:10]}」を深掘り", f"1位の会社を詳しく見せて"))
        next_actions.append((f"🏷️ 1位「{c1_name[:10]}」の現状価格", f"1位の会社の現状の価格登録データを出して"))
    if top_skus_list:
        p1_sku = str(top_skus_list[0])
        next_actions.append((f"🏭 1位品番「{p1_sku}」の在庫確認", f"{p1_sku} の在庫と確保数を教えて"))
    next_actions.append(("📅 この条件で直近12ヶ月推移", "同じ条件で直近12ヶ月の月別推移を出して"))
    next_actions.append(("⚠️ 粗利率が低い順でチェック", "この中で粗利率が低い順にして"))
    next_actions.append(("📉 前年比ダウンが大きい順", "この中で前年より落ちている順にして"))
    if not top_n:
        next_actions.append(("🔟 上位10件に絞って会議資料化", "この中で上位10件に絞って"))
    if not exclude_smilekids:
        next_actions.append(("🚫 自社(スマイルキッズ)を除外", "この中からスマイルキッズを除外して"))

    nb_md = (
        f"# 営業会議レポート：{title_disp}（{period_label}）\n"
        f"- 販売金額: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 粗利: ¥{tot_prof:,}（{mgn_s}） / 前年比: {yoy_s} / {n_cust:,}社・{n_skus:,}品番\n\n"
        f"## 営業アシスタント所見\n" + "\n".join([f"- {x}" for x in insights]) + "\n\n"
        f"## 1. 商品別（{sort_lbl}）\n{_df_to_simple_md(prod_df, max_rows=50)}\n\n"
        f"## 2. 会社別（{sort_lbl}）\n{_df_to_simple_md(cust_df, max_rows=50)}\n\n"
        f"## 3. 未導入・横展開チャンス\n{_df_to_simple_md(crosssell_df, max_rows=30)}"
    )
    primary_df = tabs[0][1] if tabs else pd.DataFrame()
    return {
        "title": f"{label_sku}_売上売れ数レポート",
        "pptx_title": f"{title_disp} 営業分析・売れ筋レポート",
        "period_label": period_label,
        "sort_by": sort_by,
        "kpis": kpis,
        "insights": insights,
        "resolution_notes": resolution_notes or [],
        "alt_keywords": alt_keywords or [],
        "next_actions": next_actions,
        "top_customers": top_customers_list,
        "top_skus": top_skus_list,
        "summary_md": summary_md,
        "summary_rows": summary_rows,
        "df": primary_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_customer_sales_query(
    cust_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, est_cust_rank_map=None, norm_comp_fn=None, sort_by="sales", top_n=None,
):
    """指定得意先の売上サマリー・前年比・購入商品内訳（売れ順）＆月別推移を抽出"""
    c_raw = str(cust_name or "").strip()
    if df is None or df.empty:
        return {"title": f"{c_raw}_売上分析", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    c_norm_t = _norm_text_for_match(c_raw)
    cur_df = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym) & (df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_norm_t))]
    ly_df = df[(df["年月"] >= ly_s_ym) & (df["年月"] <= ly_e_ym) & (df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_norm_t))]

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else ("新規" if tot_amt > 0 else "-")

    cur_p = cur_df.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    ly_p = ly_df.groupby("商品コード", as_index=False).agg(商品名_前年=("商品名", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["商品コード", "商品名_前年", "前年数量", "前年売上"])
    prod_df = pd.merge(cur_p, ly_p, on="商品コード", how="outer").fillna(0)
    if not prod_df.empty:
        prod_df["商品名"] = prod_df.apply(lambda r: r["商品名"] if r["商品名"] not in (0, "0", "") else str(r.get("商品名_前年", r["商品コード"])), axis=1)
        for ci in ("当年数量", "当年売上", "当年粗利", "前年数量", "前年売上"):
            prod_df[ci] = prod_df[ci].astype(int)
        prod_df["増減額"] = prod_df["当年売上"] - prod_df["前年売上"]
        prod_df["前年比"] = prod_df.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        prod_df = _apply_sort_and_top_n(prod_df, sort_by, amt_col="当年売上", qty_col="当年数量", prof_col="当年粗利", ly_amt_col="前年売上", top_n=top_n, rank_col="順位")
        prod_df = prod_df[["順位", "商品コード", "商品名", "当年数量", "当年売上", "前年売上", "増減額", "前年比", "当年粗利"]]

    m_trend = cur_df.groupby("年月", as_index=False).agg(数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum")).sort_values("年月").reset_index(drop=True) if not cur_df.empty else pd.DataFrame()
    if not m_trend.empty:
        m_trend["粗利率"] = m_trend.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    c_rk = (est_cust_rank_map or {}).get(c_raw) or ((est_cust_rank_map or {}).get(norm_comp_fn(c_raw)) if norm_comp_fn else "") or "未設定"

    insights = [
        f"**取引概況**：売上 **¥{tot_amt:,}**（数量 **{tot_qty:,}個**・粗利率 **{mgn_s}**・ランク `{c_rk}`）、前年差 **{tot_amt - ly_amt:+,}円**（前年比 **{yoy_s}**）。"
    ]
    if not prod_df.empty:
        p1 = prod_df.iloc[0]
        insights.append(f"**主力購入品番**：1位は **`{p1['商品コード']}` {p1['商品名']}**（¥{int(p1['当年売上']):,} ／ {int(p1['当年数量']):,}個）。")
        drops = prod_df[prod_df["増減額"] < 0].sort_values("増減額").head(2)
        if not drops.empty:
            d_txt = "・".join([f"{r['商品コード']}({int(r['増減額']):+,}円)" for _, r in drops.iterrows()])
            insights.append(f"**前年比ダウン品番**：商談でフォローすべき減少品番は **{d_txt}**。")

    kpis = [
        {"label": "販売金額（税別）", "value": f"¥{tot_amt:,}", "sub": f"前年 ¥{ly_amt:,}"},
        {"label": "販売数量", "value": f"{tot_qty:,} 個", "sub": f"加盟店ランク：{c_rk}"},
        {"label": "粗利額（粗利率）", "value": f"¥{tot_prof:,}", "sub": f"粗利率 {mgn_s}"},
        {"label": "前年同期比", "value": yoy_s, "sub": f"差額 {tot_amt - ly_amt:+,}円"},
    ]
    summary_md = (
        f"### 🏢 【{c_raw}】の売上分析（{period_label}）\n"
        f"- **販売金額**：**¥{tot_amt:,}**（数量：**{tot_qty:,} 個** ／ 加盟店ランク：`{c_rk}`）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年同期比**：**{yoy_s}**（前年 ¥{ly_amt:,} ／ 差額 {tot_amt - ly_amt:+,}円）"
    )
    tabs = [("📦 商品別（購入内訳）", prod_df)]
    if not m_trend.empty:
        tabs.append(("📅 月別推移", m_trend))
    next_actions = [
        (f"🏷️ {c_raw[:12]} の現状登録価格を出す", f"{c_raw} の現状の価格登録データを出して"),
        (f"📈 {c_raw[:12]} の10%値上げ試算を出す", f"{c_raw} の現状の価格登録データを出して（10%値上げ試算）"),
        (f"📉 {c_raw[:12]} の落ちている品番順で見る", f"{c_raw} の落ちている商品を教えて"),
    ]
    nb_md = (
        f"# 得意先別 確定売上レポート：{c_raw}（{period_label}）\n"
        f"- 販売金額: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 粗利: ¥{tot_prof:,}（{mgn_s}） / 前年比: {yoy_s}\n\n"
        f"## 購入商品別 前年比較\n{_df_to_simple_md(prod_df, max_rows=60)}"
    )
    return {
        "title": f"{c_raw}_売上分析",
        "pptx_title": f"{c_raw} 取引実績・商品別分析レポート",
        "period_label": period_label,
        "sort_by": sort_by,
        "kpis": kpis,
        "insights": insights,
        "next_actions": next_actions,
        "top_customers": [c_raw],
        "top_skus": prod_df["商品コード"].head(10).tolist() if not prod_df.empty else [],
        "summary_md": summary_md,
        "summary_rows": [("得意先名", c_raw), ("期間", period_label), ("販売金額", tot_amt), ("販売数量", tot_qty), ("粗利額", tot_prof), ("粗利率", mgn_s), ("前年比", yoy_s)],
        "df": prod_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_staff_summary_query(
    staff_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, staff_target_master=None, valid_ym=None, sort_by="sales", top_n=None, axes=None, exclude_smilekids=False,
):
    """担当者別（または全社）の達成率・売上ランキング（売れ順／ダウン順）を商品別・会社別で抽出"""
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "業績サマリー", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    cur_all = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)]
    ly_all = base_df[(base_df["年月"] >= ly_s_ym) & (base_df["年月"] <= ly_e_ym)]
    cur_df = cur_all[cur_all["担当者"] == staff_name] if staff_name else cur_all
    ly_df = ly_all[ly_all["担当者"] == staff_name] if staff_name else ly_all

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else "-"

    act_months = [int(ym[5:7]) for ym in (valid_ym or []) if s_ym <= ym <= e_ym] or [int(e_ym[5:7])]
    tgt_master = staff_target_master or {}
    if staff_name:
        t_info = tgt_master.get(normalize_target_staff_name(staff_name), {})
        tgt_amt = int(sum(t_info.get("monthly", {}).get(m, 0) for m in act_months))
    else:
        tgt_amt = int(sum(sum(ti.get("monthly", {}).get(m, 0) for m in act_months) for ti in tgt_master.values()))
    ach_s = f"{(tot_amt / tgt_amt * 100):.1f}%" if tgt_amt > 0 else "-"

    c_cur = cur_df.groupby("得意先名", as_index=False).agg(数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "数量", "当年売上", "当年粗利"])
    c_ly = ly_df.groupby("得意先名", as_index=False).agg(前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["得意先名", "前年売上"])
    cust_df = pd.merge(c_cur, c_ly, on="得意先名", how="outer").fillna(0)
    if not cust_df.empty:
        for ci in ("数量", "当年売上", "当年粗利", "前年売上"):
            cust_df[ci] = cust_df[ci].astype(int)
        cust_df["増減額"] = cust_df["当年売上"] - cust_df["前年売上"]
        cust_df["前年比"] = cust_df.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        cust_df = _apply_sort_and_top_n(cust_df, sort_by, amt_col="当年売上", qty_col="数量", prof_col="当年粗利", ly_amt_col="前年売上", top_n=top_n, rank_col="順位")

    if not cur_df.empty:
        prod_df = cur_df.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique"))
        prod_df["粗利率"] = prod_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        prod_df = _apply_sort_and_top_n(prod_df, sort_by, amt_col="販売金額", qty_col="数量", prof_col="粗利額", top_n=top_n, rank_col="順位")
    else:
        prod_df = pd.DataFrame()

    sort_lbl = {"diff_asc": "前年比ダウン大きい順", "diff_desc": "前年比アップ大きい順", "qty": "売れ数（数量）多い順"}.get(sort_by, "売上金額高い順")
    st_lbl = f"{staff_name} 担当" if staff_name else "全社"

    insights = [
        f"**達成進捗**：確定売上 **¥{tot_amt:,}** ／ 期間目標 **¥{tgt_amt:,}**（達成率 **{ach_s}**・残額 **{max(0, tgt_amt - tot_amt):,}円**）。前年比 **{yoy_s}**（{tot_amt - ly_amt:+,}円）。"
    ]
    if not cust_df.empty:
        top_c = cust_df.sort_values("当年売上", ascending=False).iloc[0]
        drop_c = cust_df.sort_values("増減額", ascending=True).iloc[0]
        insights.append(f"**主力得意先**：売上1位は **{top_c['得意先名']}**（¥{int(top_c['当年売上']):,}）。")
        if int(drop_c["増減額"]) < 0:
            insights.append(f"**最優先フォロー先**：前年差マイナス最大は **{drop_c['得意先名']}**（{int(drop_c['増減額']):+,}円）。")

    kpis = [
        {"label": "確定売上（税別）", "value": f"¥{tot_amt:,}", "sub": f"数量 {tot_qty:,} 個"},
        {"label": "目標達成率", "value": ach_s, "sub": f"期間目標 ¥{tgt_amt:,}"},
        {"label": "粗利額（粗利率）", "value": f"¥{tot_prof:,}", "sub": f"粗利率 {mgn_s}"},
        {"label": "前年同期比", "value": yoy_s, "sub": f"差額 {tot_amt - ly_amt:+,}円"},
    ]

    summary_md = (
        f"### 👤 【{st_lbl}】の業績レポート（{period_label}）\n"
        f"- **確定売上**：**¥{tot_amt:,}**（数量：**{tot_qty:,} 個**） ／ **期間目標**：¥{tgt_amt:,}（達成率：**{ach_s}**）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年比**：**{yoy_s}**（前年差 {tot_amt - ly_amt:+,}円）\n"
        f"- **並び順**：**{sort_lbl}**"
    )
    tabs = [("📦 商品別", prod_df), ("🏢 会社別", cust_df)] if (axes and axes[0] == "product") else [("🏢 会社別", cust_df), ("📦 商品別", prod_df)]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    top_c_list = cust_df["得意先名"].head(10).tolist() if not cust_df.empty else []
    top_s_list = prod_df["商品コード"].head(10).tolist() if not prod_df.empty else []
    next_actions = []
    if top_c_list:
        next_actions.append((f"🏢 1位「{str(top_c_list[0])[:10]}」を深掘り", "1位の会社を詳しく見せて"))
    next_actions.extend([
        ("📉 前年比ダウン大きい順", "この中で前年より落ちている順にして"),
        ("📈 前年比伸びている順", "この中で前年より伸びている順にして"),
        ("🔟 上位10社に絞る", "この中で上位10社に絞って"),
    ])
    nb_md = (
        f"# 業績レポート：{st_lbl}（{period_label}）\n"
        f"- 売上: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 目標: ¥{tgt_amt:,}（{ach_s}） / 前年比: {yoy_s}\n\n"
        f"## 会社別（{sort_lbl}）\n{_df_to_simple_md(cust_df, max_rows=50)}\n\n"
        f"## 商品別\n{_df_to_simple_md(prod_df, max_rows=50)}"
    )
    return {
        "title": f"{st_lbl}_業績レポート",
        "pptx_title": f"{st_lbl} 営業会議・業績レビュー",
        "period_label": period_label,
        "sort_by": sort_by,
        "kpis": kpis,
        "insights": insights,
        "next_actions": next_actions,
        "top_customers": top_c_list,
        "top_skus": top_s_list,
        "summary_md": summary_md,
        "summary_rows": [("対象", st_lbl), ("期間", period_label), ("確定売上", tot_amt), ("販売数量", tot_qty), ("期間目標", tgt_amt), ("達成率", ach_s), ("前年比", yoy_s)],
        "df": tabs[0][1] if tabs else pd.DataFrame(),
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_inventory_query(
    exact_skus,
    prefix_skus,
    *,
    product_keywords=None,
    logi_inv_map,
    yayoi_kakuho_map,
    hacchu_master_map,
    jan_title_dict,
    b2b_rt_summary=None,
    freshness_info=None,
    req_qty=1,
    allow_alert_fallback=None,
    extra_name_map=None,
):
    """指定商品（品番・シリーズ・日本語キーワード／未指定かつ明示アラート時はアラート上位）の在庫・確保数・入荷予定を抽出（即答カードと完全同一の疑似RT計算エンジンを使用）"""
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hc = hacchu_master_map or {}
    jt = jan_title_dict or {}
    ex_names = extra_name_map or {}

    all_keys = sorted(set(logi.keys()) | set(yayoi.keys()) | set(hc.keys()))
    has_explicit_filter = bool(exact_skus or prefix_skus or product_keywords)
    if allow_alert_fallback is None:
        allow_alert_fallback = not has_explicit_filter

    target_skus = list(exact_skus or [])
    for _, hits in (prefix_skus or []):
        for h in hits:
            if h not in target_skus:
                target_skus.append(h)
    # ★ 重要：明示品番（exact_skus / prefix_skus）が1件でも確定していたら、product_keywordsによる無関係品番のOR混入を絶対に起こさない！
    if (not target_skus) and product_keywords:
        norm_clauses = []
        for k in product_keywords:
            if isinstance(k, tuple):
                t_n = tuple(_norm_search_text(x) for x in k if _norm_search_text(x))
                if t_n:
                    norm_clauses.append(t_n)
            else:
                kn = _norm_search_text(k)
                if kn:
                    norm_clauses.append(kn)
        if norm_clauses:
            hira_clauses = [
                tuple(to_hiragana_norm(x) for x in cl) if isinstance(cl, tuple) else to_hiragana_norm(cl)
                for cl in norm_clauses
            ]
            for sk in all_keys:
                raw_blob = f"{sk} {jt.get(sk, '')} {(logi.get(sk) or {}).get('name', '')} {ex_names.get(sk, '')}"
                blob = _norm_search_text(raw_blob)
                blob_h = to_hiragana_norm(raw_blob)
                if (_match_clauses_on_blob(blob, norm_clauses) or _match_clauses_on_blob(blob_h, hira_clauses)) and sk not in target_skus:
                    target_skus.append(sk)

    # ★ 重要修正：商品名・品番指定があるのに0件だった場合は絶対に50件アラート一覧へフォールバックしない！
    if target_skus:
        pool = target_skus
    elif allow_alert_fallback:
        pool = all_keys
    else:
        pool = []
    rows = []
    for sk in pool:
        if not sk or sk in ("nan", "None"):
            continue
        info = compute_pseudo_rt_sku_stock(
            sk,
            req_qty=req_qty,
            logi_inv_map=logi,
            yayoi_kakuho_map=yayoi,
            hacchu_master_map=hc,
            jan_title_dict=jt,
            b2b_rt_summary=b2b_rt_summary,
            freshness_info=freshness_info,
        )
        ord_pt = int(info.get("order_point", 0))
        free_after_inc = int(info["after_inc"])
        diff_pt = free_after_inc - ord_pt
        if info["is_discontinued"]:
            st_lbl = "⏹️ 処分品"
        elif free_after_inc < 0:
            st_lbl = "🚨 確保割れ"
        elif ord_pt > 0 and diff_pt < 0:
            st_lbl = "🚨 要発注"
        else:
            st_lbl = info["status_label"] if target_skus else "✅ 適正"
        if (not target_skus) and ("🚨" not in st_lbl):
            continue
        rows.append({
            "判定": st_lbl,
            "商品コード": sk,
            "商品名": info["name"],
            "疑似RT即納可能": int(info["rt_imm_free"]),
            "出荷可能数": int(info["avail_qty"]),
            "青山": int(info["aoyama_avail"]),
            "名古屋": int(info["nagoya_avail"]),
            "未検品": int(info["uninspected_qty"]),
            "弥生確保数": int(info["yayoi_res"]),
            "B2B差引": int(info["b2b_net_deduct"]),
            "入荷予定": int(info["incoming_qty"]),
            "有効フリー在庫": free_after_inc,
            "良品在庫": int(info["good_qty"]),
            "発注点": ord_pt,
            "入荷予定日": info["incoming_date"],
        })
    res_df = pd.DataFrame(rows)
    if not res_df.empty:
        res_df = res_df.sort_values(["疑似RT即納可能", "有効フリー在庫"], ascending=[True, True]).reset_index(drop=True)
        res_df.insert(0, "番号", range(1, len(res_df) + 1))

    short_cnt = int((res_df["判定"] == "🚨 確保割れ").sum()) if not res_df.empty else 0
    order_cnt = int((res_df["判定"] == "🚨 要発注").sum()) if not res_df.empty else 0
    hdr_lbl = " / ".join([_format_clause_label(k) for k in (product_keywords or [])] + target_skus[:5]) if (product_keywords or target_skus) else "確保割れ・要発注アラート品目"
    kpis = [
        {"label": "対象品番数", "value": f"{len(res_df):,} 品番", "sub": hdr_lbl[:20]},
        {"label": "確保割れ（最優先）", "value": f"{short_cnt:,} 品番", "sub": "有効フリー在庫 < 0"},
        {"label": "要発注（発注点割れ）", "value": f"{order_cnt:,} 品番", "sub": "手配・納期確認推奨"},
        {"label": "良品在庫合計", "value": f"{int(res_df['良品在庫'].sum()):,} 個" if not res_df.empty else "0 個", "sub": "青山＋名古屋"},
    ]
    insights = [
        f"**在庫診断**：対象 **{len(res_df):,}品番** のうち、確保割れ **{short_cnt}品番**・要発注 **{order_cnt}品番**。",
    ]
    if not res_df.empty and short_cnt > 0:
        w1 = res_df.iloc[0]
        insights.append(f"**最優先対応**：**`{w1['商品コード']}` {w1['商品名']}** の有効フリー在庫が **{int(w1['有効フリー在庫']):,}個**（弥生確保 {int(w1['弥生確保数']):,}個）。")

    summary_md = f"### 🏭 在庫・確保状況（対象：{hdr_lbl} ／ **{len(res_df):,} 品番**）"
    return {
        "title": "在庫・確保状況抽出",
        "pptx_title": f"在庫・確保状況レポート（{hdr_lbl[:20]}）",
        "period_label": _now_jst_safe().strftime("%Y/%m/%d 時点"),
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "next_actions": [],
        "summary_md": summary_md,
        "summary_rows": [("対象", hdr_lbl), ("該当品番数", len(res_df)), ("確保割れ", short_cnt), ("要発注", order_cnt)],
        "df": res_df,
        "tabs": [("🏭 在庫・確保状況", res_df)],
        "draft_text": "",
        "notebook_md": f"# 在庫・確保状況レポート\n\n{_df_to_simple_md(res_df, max_rows=50)}",
    }


def execute_risk_recovery_query(
    staff_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, staff_target_master=None, valid_ym=None, top_n=None, exclude_smilekids=False,
):
    """🚨 営業の困った解決①：離脱リスク（前年大口→当期未発注）＆大幅減少フォロー先＆目標挽回逆算"""
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "離脱リスク・挽回診断", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    cur_all = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)]
    ly_all = base_df[(base_df["年月"] >= ly_s_ym) & (base_df["年月"] <= ly_e_ym)]
    cur_df = cur_all[cur_all["担当者"] == staff_name] if staff_name else cur_all
    ly_df = ly_all[ly_all["担当者"] == staff_name] if staff_name else ly_all

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    act_months = [int(ym[5:7]) for ym in (valid_ym or []) if s_ym <= ym <= e_ym] or [int(e_ym[5:7])]
    tgt_master = staff_target_master or {}
    if staff_name:
        t_info = tgt_master.get(normalize_target_staff_name(staff_name), {})
        tgt_amt = int(sum(t_info.get("monthly", {}).get(m, 0) for m in act_months))
    else:
        tgt_amt = int(sum(sum(ti.get("monthly", {}).get(m, 0) for m in act_months) for ti in tgt_master.values()))
    gap_amt = max(0, tgt_amt - tot_amt)

    c_cur = cur_df.groupby("得意先名", as_index=False).agg(当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "当年売上", "当年粗利"])
    if not ly_df.empty:
        ly_top_sku = ly_df.sort_values("金額", ascending=False).groupby("得意先名", as_index=False).first()[["得意先名", "商品コード", "商品名"]]
        ly_top_sku["前年主力商品"] = ly_top_sku["商品コード"].astype(str) + " " + ly_top_sku["商品名"].astype(str).str[:16]
        c_ly = ly_df.groupby("得意先名", as_index=False).agg(担当者=("担当者", "last"), 前年売上=("金額", "sum"), 前年数量=("数量", "sum"))
        c_ly = pd.merge(c_ly, ly_top_sku[["得意先名", "前年主力商品"]], on="得意先名", how="left")
    else:
        c_ly = pd.DataFrame(columns=["得意先名", "担当者", "前年売上", "前年数量", "前年主力商品"])

    mrg = pd.merge(c_ly, c_cur, on="得意先名", how="left").fillna({"当年売上": 0, "当年粗利": 0})
    if not mrg.empty:
        for ci in ("前年売上", "前年数量", "当年売上", "当年粗利"):
            mrg[ci] = mrg[ci].astype(int)
        mrg["増減額"] = mrg["当年売上"] - mrg["前年売上"]
        mrg["前年比"] = mrg.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "-", axis=1)

    # 1) 離脱リスク（前年購入あり → 当期 0円）
    churn_df = mrg[(mrg["前年売上"] > 0) & (mrg["当年売上"] == 0)].sort_values("前年売上", ascending=False).reset_index(drop=True)
    if not churn_df.empty:
        churn_df["アクション提案"] = churn_df["前年主力商品"].map(lambda x: f"「{str(x)[:14]}」のリピート・在庫案内で即連絡")
        if top_n:
            churn_df = churn_df.head(int(top_n)).reset_index(drop=True)
        churn_df.insert(0, "順位", range(1, len(churn_df) + 1))
        churn_df = churn_df[["順位", "得意先名", "担当者", "前年売上", "前年数量", "前年主力商品", "アクション提案"]]

    # 2) 大幅減少フォロー先（当期実績はあるが前年割れ）
    drop_df = mrg[(mrg["当年売上"] > 0) & (mrg["増減額"] < 0)].sort_values("増減額", ascending=True).reset_index(drop=True)
    if not drop_df.empty:
        if top_n:
            drop_df = drop_df.head(int(top_n)).reset_index(drop=True)
        drop_df.insert(0, "順位", range(1, len(drop_df) + 1))
        drop_df = drop_df[["順位", "得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比", "前年主力商品"]]

    churn_tot = int(churn_df["前年売上"].sum()) if not churn_df.empty else 0
    drop_tot = int(abs(drop_df["増減額"].sum())) if not drop_df.empty else 0
    st_lbl = f"{staff_name} 担当" if staff_name else "全社"

    insights = [
        f"**離脱リスク診断**：前年実績があるのに当期未発注の得意先が **{len(churn_df):,}社**（前年売上合計 **¥{churn_tot:,}**）。",
        f"**前年割れフォロー**：稼働中ながら前年より落としている得意先が **{len(drop_df):,}社**（減少合計 **-¥{drop_tot:,}**）。",
    ]
    if gap_amt > 0:
        top5_rec = int(churn_df.head(5)["前年売上"].sum()) if not churn_df.empty else 0
        insights.append(
            f"**目標挽回シミュレーション**：期間目標まであと **¥{gap_amt:,}**。未発注上位5社（前年規模 **¥{top5_rec:,}**）への即フォローで挽回インパクト大！"
        )
    if not churn_df.empty:
        c1 = churn_df.iloc[0]
        insights.append(
            f"**最優先コール先**：1位は **{c1['得意先名']}**（担当：{c1['担当者']} ／ 前年 ¥{int(c1['前年売上']):,} ／ 主力：{c1['前年主力商品']}）。"
        )

    kpis = [
        {"label": "離脱リスク先（未発注）", "value": f"{len(churn_df):,} 社", "sub": f"前年売上 ¥{churn_tot:,}"},
        {"label": "大幅減少先（前年割れ）", "value": f"{len(drop_df):,} 社", "sub": f"減少額 -¥{drop_tot:,}"},
        {"label": "当期確定売上", "value": f"¥{tot_amt:,}", "sub": f"前年比 {(tot_amt/ly_amt*100):.1f}%" if ly_amt > 0 else "-"},
        {"label": "目標達成までの残額", "value": f"¥{gap_amt:,}", "sub": f"期間目標 ¥{tgt_amt:,}"},
    ]

    first_c = churn_df.iloc[0]["得意先名"] if not churn_df.empty else "貴社"
    first_prod = churn_df.iloc[0]["前年主力商品"] if not churn_df.empty else "ご好評いただいております定番商品"
    draft_mail = (
        f"件名：季節需要・在庫確保のご案内（スマイルキッズ株式会社）\n\n"
        f"{first_c}\nご担当者様\n\n"
        f"いつも大変お世話になっております。スマイルキッズ株式会社でございます。\n"
        f"昨年この時期にご好評いただきました「{first_prod}」をはじめ、主力商品の最新在庫・納期状況のご案内でお連絡いたしました。\n\n"
        f"現在、繁忙期に向けて一部売れ筋品目の動きが活発になっております。\n"
        f"ご入用のタイミングに合わせて在庫確保・お見積りのご用意が可能ですので、ぜひご状況をお聞かせください。\n\n"
        f"引き続きよろしくお願い申し上げます。"
    )
    tabs = [
        (f"🚨 離脱リスク先・未発注（{len(churn_df):,}社）", churn_df),
        (f"📉 前年割れフォロー先（{len(drop_df):,}社）", drop_df),
    ]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    top_custs = (churn_df["得意先名"].head(5).tolist() if not churn_df.empty else []) + (drop_df["得意先名"].head(5).tolist() if not drop_df.empty else [])
    return {
        "title": f"{st_lbl}_離脱リスク挽回診断",
        "pptx_title": f"{st_lbl} 離脱リスク・目標挽回アクションプラン",
        "period_label": period_label,
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": list(dict.fromkeys(top_custs))[:10],
        "top_skus": [],
        "next_actions": [
            (f"💡 1位「{str(first_c)[:10]}」への提案ネタを作る", f"{first_c} に何を提案すればいい？") if not churn_df.empty else ("📦 全社売れ筋を見る", "今月の売上を商品別と会社別で出して"),
            (f"🏷️ 1位「{str(first_c)[:10]}」の現状価格を見る", f"{first_c} の現状の価格登録データを出して") if not churn_df.empty else ("⚠️ 低粗利チェック", "低粗利チェックをして"),
        ],
        "summary_md": f"### 🚨 【{st_lbl}】離脱リスク ＆ 目標挽回診断（{period_label}）",
        "summary_rows": [("対象", st_lbl), ("期間", period_label), ("離脱リスク社数", len(churn_df)), ("離脱前年規模", churn_tot), ("目標残額", gap_amt)],
        "df": tabs[0][1] if tabs else pd.DataFrame(),
        "tabs": tabs,
        "draft_text": draft_mail,
        "notebook_md": f"# 離脱リスク・挽回診断：{st_lbl}（{period_label}）\n\n## 離脱リスク先\n{_df_to_simple_md(churn_df, max_rows=30)}\n\n## 前年割れ先\n{_df_to_simple_md(drop_df, max_rows=30)}",
    }


def _cust_base_key(name):
    """括弧付き支店・口座区分を除いたベース社名キー（例：'アマゾンベンダー（アクセサリー）' -> 'アマゾンベンダー'）"""
    s = unicodedata.normalize("NFKC", str(name or "")).strip()
    no_p = re.sub(r'[（(][^）)]*[）)]', '', s)
    return _strip_corp_suffix(_norm_text_for_match(no_p))


def _resolve_target_customer_group(cand_customers, raw_query="", override_customer=""):
    """
    「アマゾンベンダー」等のように複数口座（ホーム／アクセサリー等）を持つ取引先を指定された場合、
    個別口座の明示がなければ全口座合算リストを返し、別口座の売上（ASC-001等）の見落としを完全に防ぐ。
    戻り値: (target_customers: list[str], display_label: str, alt_switch_list: list[str])
    """
    if override_customer:
        return [override_customer], override_customer, []
    cands = [str(c).strip() for c in (cand_customers or []) if str(c).strip()]
    if not cands:
        return [], "", []
    if len(cands) == 1:
        return [cands[0]], cands[0], []

    q_norm = _norm_text_for_match(raw_query)
    # ユーザーが特定口座のフル表記（例：「アマゾンベンダー（アクセサリー）」）を明示していたら単一口座
    first_norm = _norm_text_for_match(cands[0])
    if first_norm and first_norm in q_norm:
        return [cands[0]], cands[0], cands[1:6]

    base0 = _cust_base_key(cands[0])
    siblings = [c for c in cands if _cust_base_key(c) == base0] if base0 else [cands[0]]
    if len(siblings) >= 2:
        disp_base = re.sub(r'[（(][^）)]*[）)]', '', unicodedata.normalize("NFKC", siblings[0])).strip()
        return siblings, f"{disp_base}（全{len(siblings)}口座合算）", siblings[:6]
    return [cands[0]], cands[0], cands[1:6]


def _collect_registered_skus_for_group(target_customers, member_cust_sku_map, norm_comp_fn=None):
    """対象取引先（複数口座合算対応）にロット単価が登録されている全SKUを {sku: price} で収集"""
    if not target_customers or not member_cust_sku_map:
        return {}
    exact_keys = set()
    base_keys = set()
    for c in target_customers:
        c_raw = str(c or "").strip()
        if not c_raw:
            continue
        exact_keys.add(c_raw)
        exact_keys.add(re.sub(r'[\s\u3000\xa0]+', '', c_raw))
        exact_keys.add(_norm_text_for_match(c_raw))
        exact_keys.add(_strip_corp_suffix(_norm_text_for_match(c_raw)))
        if norm_comp_fn:
            exact_keys.add(norm_comp_fn(c_raw))
        bk = _cust_base_key(c_raw)
        if bk and len(bk) >= 3:
            base_keys.add(bk)

    reg = {}
    is_group = len(target_customers) >= 2
    for (mc_k, sk_k), pr_v in (member_cust_sku_map or {}).items():
        pv = int(clean_num(pr_v))
        if pv <= 0:
            continue
        mc_str = str(mc_k or "").strip()
        mc_norm = _norm_text_for_match(mc_str)
        mc_core = _strip_corp_suffix(mc_norm)
        mc_base = _cust_base_key(mc_str)
        matched = (
            mc_str in exact_keys
            or mc_norm in exact_keys
            or (mc_core and mc_core in exact_keys)
            or (is_group and mc_base and mc_base in base_keys)
            or (mc_base and mc_base in base_keys and mc_core == mc_base)
        )
        if matched:
            sk = str(sk_k).strip()
            if sk:
                reg[sk] = max(reg.get(sk, 0), pv)
    return reg


def execute_customer_proposal_query(
    cust_name, df, s_ym, e_ym, period_label,
    *, target_customers=None, member_cust_sku_map=None, proposal_mode="recommend",
    logi_inv_map=None, yayoi_kakuho_map=None, member_default_min_map=None,
    cost_master_dict=None, jan_title_dict=None, est_cust_rank_map=None, norm_comp_fn=None, top_n=None,
):
    """
    💡 営業の困った解決②（業務ルール厳密適用）：
    - 「ロット単価にある商品は提案済み」「売れている商品は提案済み」
    - 複数口座（アマゾンベンダー全口座等）を自動合算し、別口座で売れている商品の誤判定を完全防止！
    - proposal_mode='recommend' / 'unproposed'：完全未提案（ロット未登録かつ全口座で売上0個）の在庫あり売れ筋を抽出
    - proposal_mode='proposed_but_slow'（「提案してるけど売れてない」）：ロット単価登録済みなのに全口座合算で0〜30個以下の品目を抽出
    """
    c_raw = str(cust_name or "").strip()
    targets = [str(x).strip() for x in (target_customers or ([c_raw] if c_raw else [])) if str(x).strip()]
    if df is None or df.empty or not targets:
        return {"title": f"{c_raw}_提案ネタ", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    target_norms = {_norm_text_for_match(t) for t in targets}
    scope = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym)]
    c_sub = scope[scope["得意先名"].map(lambda x: _norm_text_for_match(x) in target_norms)]
    c_all_hist = df[df["得意先名"].map(lambda x: _norm_text_for_match(x) in target_norms)]

    period_qty_map = c_sub.groupby("商品コード")["数量"].sum().to_dict() if not c_sub.empty else {}
    period_amt_map = c_sub.groupby("商品コード")["金額"].sum().to_dict() if not c_sub.empty else {}
    bought_skus = {str(sk).strip() for sk, q in period_qty_map.items() if int(q) > 0}
    ever_bought_skus = set(c_all_hist["商品コード"].dropna().astype(str).unique().tolist()) if not c_all_hist.empty else set()
    c_tot_amt = int(c_sub["金額"].sum()) if not c_sub.empty else 0

    # ロット単価登録済み（＝提案済み）SKUを全対象口座＋ベース社名で漏れなく収集
    registered_skus = _collect_registered_skus_for_group(targets, member_cust_sku_map, norm_comp_fn=norm_comp_fn)
    # 業務ルール：ロット単価にある商品 OR 過去に売れている商品 ＝ すべて「提案済み」
    already_proposed_skus = ever_bought_skus | set(registered_skus.keys())

    all_p = scope.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"),
        全社販売数=("数量", "sum"),
        全社売上=("金額", "sum"),
        全社粗利=("粗利額", "sum"),
        導入社数=("得意先名", "nunique"),
    )
    all_p_map = {str(r["商品コード"]).strip(): r for _, r in all_p.iterrows()}

    # 1) 完全未提案・おすすめ商品（ロット未登録 AND 全期間売上0個 AND 在庫あり）
    cand = all_p[~all_p["商品コード"].isin(already_proposed_skus)].copy()
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    min_m = member_default_min_map or {}

    rows = []
    for _, r in cand.sort_values(["導入社数", "全社売上"], ascending=[False, False]).head(160).iterrows():
        sk = str(r["商品コード"]).strip()
        li = logi.get(sk, {})
        good_q = int(li.get("good_qty", 0))
        inc_q = int(li.get("incoming_qty", 0))
        y_res = int(yayoi.get(sk, 0))
        free_q = good_q + inc_q - y_res
        if logi and free_q <= 0:
            continue
        amt = int(r["全社売上"])
        qty = int(r["全社販売数"])
        prof = int(r["全社粗利"])
        mgn = (prof / amt * 100.0) if amt > 0 else 0.0
        avg_u = int(round(amt / max(qty, 1)))
        min_p = int(min_m.get(sk, 0) or 0)
        reason = "完全未提案・全国定番" if int(r["導入社数"]) >= 10 else ("完全未提案・高粗利" if mgn >= 50 else "完全未提案・売れ筋")
        rows.append({
            "商品コード": sk,
            "商品名": (jan_title_dict or {}).get(sk) or str(r["商品名"]),
            "導入社数": int(r["導入社数"]),
            "全社販売数": qty,
            "全社売上": amt,
            "平均単価": avg_u,
            "参考基準下代": min_p if min_p > 0 else avg_u,
            "粗利率": f"{mgn:.1f}%",
            "有効フリー在庫": free_q if logi else "-",
            "提案ポイント": reason,
        })

    prop_df = pd.DataFrame(rows)
    if not prop_df.empty:
        prop_df = prop_df.head(int(top_n) if top_n else 25).reset_index(drop=True)
        prop_df.insert(0, "順位", range(1, len(prop_df) + 1))

    # 2) 「提案してるけど売れてない商品」（ロット単価登録済み なのに 全口座合算で 0〜30個以下）
    slow_threshold = 30
    prop_slow_rows = []
    for sk, reg_p in registered_skus.items():
        q_c = int(period_qty_map.get(sk, 0))
        if q_c > slow_threshold:
            continue  # 31個以上売れている好調品は絶対に含めない！
        rp = all_p_map.get(sk)
        all_q = int(rp["全社販売数"]) if rp is not None else 0
        all_c = int(rp["導入社数"]) if rp is not None else 0
        li = logi.get(sk, {})
        free_q = (int(li.get("good_qty", 0)) + int(li.get("incoming_qty", 0)) - int(yayoi.get(sk, 0))) if logi else "-"
        prop_slow_rows.append({
            "商品コード": sk,
            "商品名": (jan_title_dict or {}).get(sk) or (str(rp["商品名"]) if rp is not None else sk),
            "登録済ロット単価": reg_p,
            "対象社数量": q_c,
            "対象社売上": int(period_amt_map.get(sk, 0)),
            "全社販売数": all_q,
            "導入社数": all_c,
            "有効フリー在庫": free_q,
            "判定": "🚨 提案済・未受注(0個)" if q_c == 0 else f"🐢 提案済・低稼働({q_c}個)",
        })
    prop_slow_df = pd.DataFrame(prop_slow_rows)
    if not prop_slow_df.empty:
        prop_slow_df = prop_slow_df.sort_values(["対象社数量", "全社販売数"], ascending=[True, False]).reset_index(drop=True)
        if top_n:
            prop_slow_df = prop_slow_df.head(int(top_n)).reset_index(drop=True)
        prop_slow_df.insert(0, "順位", range(1, len(prop_slow_df) + 1))

    bought_df = c_sub.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum")
    ).sort_values("販売金額", ascending=False).reset_index(drop=True) if not c_sub.empty else pd.DataFrame()
    if not bought_df.empty:
        bought_df["粗利率"] = bought_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        bought_df.insert(0, "順位", range(1, len(bought_df) + 1))

    is_slow_mode = (proposal_mode == "proposed_but_slow")
    mode_title = "提案済み（ロット登録有）だが売れてない商品" if is_slow_mode else ("完全未提案商品の発掘" if proposal_mode == "unproposed" else "まだ提案していないおすすめ商品")
    insights = [
        f"**提案・取引状況（{c_raw}）**：稼働 **{len(bought_skus):,}品番**（売上 **¥{c_tot_amt:,}**）／ ロット単価登録済み（＝提案済み）**{len(registered_skus):,}品番**。",
        f"**完全未提案のおすすめ**：ロット単価未登録 **かつ** 売上0個の完全未提案品から、全国売れ筋＆在庫ありの **{len(prop_df):,}品番** を厳選（提案済み・販売済み品は完全除外）。",
        f"**提案済みだが売れてない商品**：ロット単価登録済みなのに期間販売が **0〜{slow_threshold}個** の品目が **{len(prop_slow_df):,}品番**（うち未受注0個：**{int((prop_slow_df['対象社数量']==0).sum()) if not prop_slow_df.empty else 0:,}品番**）。",
    ]
    proposal_points = [
        f"{c_raw} 様にまだご提案できていない全国定番・高回転ラインナップを厳選してご案内いたします。",
        "すべて現行在庫を確認済みの品番を厳選しており、初回導入・定番棚替えともにスムーズな出荷が可能です。",
    ]
    if not prop_df.empty:
        p1 = prop_df.iloc[0]
        proposal_points.append(f"最優先おすすめは「{p1['商品コード']} {p1['商品名']}」（全国 {int(p1['導入社数']):,}社で導入実績あり・直近 {int(p1['全社販売数']):,}個出荷）。")

    top3_names = "\n".join([f"・{r['商品コード']} {r['商品名']}（参考下代 ¥{int(r['参考基準下代']):,}）" for _, r in prop_df.head(3).iterrows()]) if not prop_df.empty else ""
    draft_mail = (
        f"件名：売れ筋定番商品のご提案（スマイルキッズ株式会社）\n\n"
        f"{c_raw}\nご担当者様\n\n"
        f"いつも大変お世話になっております。スマイルキッズ株式会社でございます。\n"
        f"現在全国のお取引先様で特に動きの良い売れ筋商品のうち、貴社にてまだご案内できていない主力品をご紹介申し上げます。\n\n"
        f"【おすすめ3品目】\n{top3_names}\n\n"
        f"いずれも即納可能な在庫を確保しております。商品資料（添付）をご覧のうえ、サンプルや個別お見積りのご要望がございましたらお気軽にお申し付けください。"
    )

    kpis = [
        {"label": "完全未提案・おすすめ数", "value": f"{len(prop_df):,} 品番", "sub": "ロット未登録＆売上0個×在庫有"},
        {"label": "提案済だが売れてない", "value": f"{len(prop_slow_df):,} 品番", "sub": f"ロット登録済×0〜{slow_threshold}個"},
        {"label": "対象社の稼働品目数", "value": f"{len(bought_skus):,} 品番", "sub": f"期間売上 ¥{c_tot_amt:,}"},
        {"label": "ロット単価登録総数", "value": f"{len(registered_skus):,} 品番", "sub": "＝提案済み判定ベース"},
    ]
    t_unprop = (f"💡 おすすめ提案・完全未提案（{len(prop_df):,}品番）", prop_df)
    t_slow = (f"🚨 提案済（ロット登録済）だが売れてない（{len(prop_slow_df):,}品番）", prop_slow_df)
    t_bought = (f"📦 既存取引・販売済み（{len(bought_df):,}品番）", bought_df)
    tabs = [t_slow, t_unprop, t_bought] if is_slow_mode else [t_unprop, t_slow, t_bought]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    primary_df = prop_slow_df if (is_slow_mode and not prop_slow_df.empty) else prop_df

    return {
        "title": f"{c_raw}_{'提案済売れてない' if is_slow_mode else ('未提案商品' if proposal_mode == 'unproposed' else 'おすすめ提案')}",
        "pptx_title": f"{c_raw} 様向け {'提案済フォロー商品レビュー' if is_slow_mode else '売れ筋未提案商品のご提案'}",
        "period_label": period_label,
        "sort_by": "qty",
        "kpis": kpis,
        "insights": insights,
        "proposal_points": proposal_points,
        "top_customers": targets[:10],
        "top_skus": primary_df["商品コード"].head(10).tolist() if not primary_df.empty else [],
        "next_actions": [],
        "summary_md": f"### 💡 【{c_raw}】{mode_title}（{period_label}）",
        "summary_rows": [("対象", c_raw), ("参照期間", period_label), ("完全未提案候補", len(prop_df)), ("提案済だが売れてない", len(prop_slow_df)), ("ロット単価登録総数", len(registered_skus))],
        "df": primary_df,
        "tabs": tabs,
        "draft_text": draft_mail,
        "notebook_md": f"# 得意先提案分析：{c_raw}\n\n## 完全未提案おすすめ\n{_df_to_simple_md(prop_df, max_rows=30)}\n\n## 提案済だが売れてない\n{_df_to_simple_md(prop_slow_df, max_rows=30)}",
    }


def execute_new_product_query(
    cust_name, df, s_ym, e_ym, period_label, latest_ym,
    *, target_customers=None, member_cust_sku_map=None, proposal_mode="recommend", norm_comp_fn=None,
    has_slow_kw=True, logi_inv_map=None, yayoi_kakuho_map=None, member_default_min_map=None,
    jan_title_dict=None, top_n=None,
):
    """
    🆕 営業の困った解決④：「〇〇会社で新商品で売れてない商品」／「新商品で提案してるけど売れてない」
    - 複数口座（アマゾンベンダー全口座等）を自動合算し、別口座で1000個売れている品（ASC-001等）を誤って0個・売れてない扱いしない！
    - ロット単価マスタ（member_cust_sku_map）と突合し、「①提案済（ロット登録有）なのに売れてない新商品（0〜30個）」と
      「②完全未提案（ロット未登録＆0個）の売れ筋新商品」「③導入済だが低稼働の新商品（1〜30個）」に厳密分類！
    """
    if df is None or df.empty:
        return {"title": "新商品分析", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    c_raw = str(cust_name or "").strip()
    targets = [str(x).strip() for x in (target_customers or ([c_raw] if c_raw else [])) if str(x).strip()]
    cutoff_ym = _shift_ym_years(latest_ym, -1) if latest_ym else s_ym
    first_ym_map = df.groupby("商品コード")["年月"].min().to_dict()
    new_skus = {sk for sk, fym in first_ym_map.items() if str(fym) >= str(cutoff_ym)}

    if not new_skus:
        return {"title": "新商品分析", "summary_md": f"⚠️ {cutoff_ym} 以降に初登場した新商品が見つかりませんでした。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    scope = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym)]
    new_scope = scope[scope["商品コード"].isin(new_skus)]
    if new_scope.empty:
        new_scope = df[df["商品コード"].isin(new_skus)]

    all_new_p = new_scope.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"),
        全社販売数=("数量", "sum"),
        全社売上=("金額", "sum"),
        全社粗利=("粗利額", "sum"),
        導入社数=("得意先名", "nunique"),
    )
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    min_m = member_default_min_map or {}

    all_new_p["初登場月"] = all_new_p["商品コード"].map(lambda sk: str(first_ym_map.get(sk, "")))
    all_new_p["商品名"] = all_new_p.apply(lambda r: (jan_title_dict or {}).get(r["商品コード"]) or r["商品名"], axis=1)
    all_new_p["平均単価"] = (all_new_p["全社売上"] / all_new_p["全社販売数"].replace(0, 1)).round().astype(int)
    all_new_p["参考基準下代"] = all_new_p.apply(lambda r: int(min_m.get(r["商品コード"], 0) or r["平均単価"]), axis=1)
    all_new_p["粗利率"] = all_new_p.apply(lambda r: f"{(r['全社粗利']/r['全社売上']*100):.1f}%" if r["全社売上"] > 0 else "-", axis=1)
    if logi:
        all_new_p["有効フリー在庫"] = all_new_p["商品コード"].map(
            lambda sk: int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0))
        )
    else:
        all_new_p["有効フリー在庫"] = "-"

    slow_threshold = 30
    if targets:
        target_norms = {_norm_text_for_match(t) for t in targets}
        c_new = new_scope[new_scope["得意先名"].map(lambda x: _norm_text_for_match(x) in target_norms)]
        c_grp = c_new.groupby("商品コード", as_index=False).agg(対象社数量=("数量", "sum"), 対象社売上=("金額", "sum")) if not c_new.empty else pd.DataFrame(columns=["商品コード", "対象社数量", "対象社売上"])
        registered_skus = _collect_registered_skus_for_group(targets, member_cust_sku_map, norm_comp_fn=norm_comp_fn)

        mrg = pd.merge(all_new_p, c_grp, on="商品コード", how="left").fillna({"対象社数量": 0, "対象社売上": 0})
        mrg["対象社数量"] = mrg["対象社数量"].astype(int)
        mrg["対象社売上"] = mrg["対象社売上"].astype(int)
        mrg["登録済ロット単価"] = mrg["商品コード"].map(lambda sk: int(registered_skus.get(sk, 0)))
        mrg["_is_reg"] = mrg["登録済ロット単価"] > 0

        # 1) 🚨 提案済（ロット単価登録有）なのに売れてない新商品（全口座合算で 0〜30個以下！1000個売れた品は完全除外！）
        prop_slow = mrg[mrg["_is_reg"] & (mrg["対象社数量"] <= slow_threshold)].sort_values(["対象社数量", "全社販売数"], ascending=[True, False]).reset_index(drop=True)
        if top_n:
            prop_slow = prop_slow.head(int(top_n)).reset_index(drop=True)
        if not prop_slow.empty:
            prop_slow["判定"] = prop_slow["対象社数量"].map(lambda q: "🚨 提案済・未受注(0個)" if q == 0 else f"🐢 提案済・低稼働({q}個)")
            prop_slow.insert(0, "順位", range(1, len(prop_slow) + 1))
            prop_slow = prop_slow[["順位", "商品コード", "商品名", "初登場月", "登録済ロット単価", "対象社数量", "対象社売上", "全社販売数", "導入社数", "有効フリー在庫", "判定"]]

        # 2) 💡 完全未提案（ロット未登録 AND 全口座0個）の売れ筋新商品
        unproposed = mrg[(~mrg["_is_reg"]) & (mrg["対象社数量"] == 0)].sort_values(["全社販売数", "導入社数"], ascending=[False, False]).reset_index(drop=True)
        if top_n:
            unproposed = unproposed.head(int(top_n)).reset_index(drop=True)
        if not unproposed.empty:
            unproposed["提案ポイント"] = unproposed["初登場月"].map(lambda m: f"🆕 {m}登場・未提案売れ筋")
            unproposed.insert(0, "順位", range(1, len(unproposed) + 1))
            unproposed = unproposed[["順位", "商品コード", "商品名", "初登場月", "導入社数", "全社販売数", "平均単価", "参考基準下代", "粗利率", "有効フリー在庫", "提案ポイント"]]

        # 3) 🐢 導入済だが低稼働の新商品（全口座合算で 1〜30個のみ！31個以上の好調品は完全除外！）
        slow_in_cust = mrg[(mrg["対象社数量"] > 0) & (mrg["対象社数量"] <= slow_threshold)].sort_values(["対象社数量", "全社販売数"], ascending=[True, False]).reset_index(drop=True)
        if top_n:
            slow_in_cust = slow_in_cust.head(int(top_n)).reset_index(drop=True)
        if not slow_in_cust.empty:
            slow_in_cust.insert(0, "順位", range(1, len(slow_in_cust) + 1))
            slow_in_cust = slow_in_cust[["順位", "商品コード", "商品名", "初登場月", "対象社数量", "対象社売上", "全社販売数", "導入社数", "粗利率", "有効フリー在庫"]]

        good_cnt = int((mrg["対象社数量"] > slow_threshold).sum())
        insights = [
            f"**新商品ステータス（{c_raw} ／ {cutoff_ym}以降初登場）**：全社新商品 **{len(all_new_p):,}品番** のうち、対象社で好調（{slow_threshold + 1}個以上販売済）が **{good_cnt:,}品番**（除外済み）。",
            f"**提案済なのに売れてない新商品**：ロット単価登録あり（提案済）なのに **0〜{slow_threshold}個** の新商品が **{len(prop_slow):,}品番**。",
            f"**完全未提案の新商品**：ロット単価未登録 **かつ** 全口座0個の新商品が **{len(unproposed):,}品番**（低稼働1〜{slow_threshold}個は **{len(slow_in_cust):,}品番**）。",
        ]
        kpis = [
            {"label": "提案済・売れてない新商品", "value": f"{len(prop_slow):,} 品番", "sub": f"ロット登録済×0〜{slow_threshold}個"},
            {"label": "完全未提案の新商品", "value": f"{len(unproposed):,} 品番", "sub": "ロット未登録＆全口座0個"},
            {"label": f"低稼働の新商品(1〜{slow_threshold}個)", "value": f"{len(slow_in_cust):,} 品番", "sub": f"好調{good_cnt}品番は自動除外"},
            {"label": "直近1年 新商品総数", "value": f"{len(all_new_p):,} 品番", "sub": f"{cutoff_ym}〜初登場"},
        ]
        t_ps = (f"🚨 提案済（ロット登録済）なのに売れてない新商品（{len(prop_slow):,}品番）", prop_slow)
        t_up = (f"💡 おすすめ提案・完全未提案の新商品（{len(unproposed):,}品番）", unproposed)
        t_sl = (f"🐢 導入済だが低稼働の新商品 1〜{slow_threshold}個（{len(slow_in_cust):,}品番）", slow_in_cust)
        if proposal_mode == "unproposed":
            tabs = [t_up, t_ps, t_sl]
        else:
            tabs = [t_ps, t_sl, t_up] if not prop_slow.empty else [t_sl, t_up, t_ps]
        tabs = [(t, d) for t, d in tabs if not d.empty]
        title_s = f"{c_raw}_新商品売れてない診断"
        pptx_t = f"{c_raw} 様向け 新商品フォロー・未提案のご提案"
        top_custs = targets[:10]
        primary_df = tabs[0][1] if tabs else pd.DataFrame()
        top_skus = primary_df["商品コード"].head(10).tolist() if not primary_df.empty else []
    else:
        out = all_new_p.sort_values("全社販売数", ascending=bool(has_slow_kw)).reset_index(drop=True)
        if top_n:
            out = out.head(int(top_n)).reset_index(drop=True)
        out.insert(0, "順位", range(1, len(out) + 1))
        out = out[["順位", "商品コード", "商品名", "初登場月", "全社販売数", "全社売上", "平均単価", "粗利率", "導入社数", "有効フリー在庫"]]
        insights = [
            f"**新商品初動診断（{cutoff_ym}以降に初登場）**：直近1年の新商品は **{len(out):,}品番**。{'販売数が少ない順（初動苦戦・要販促順）' if has_slow_kw else '売れ数が多い順'}に並べています。"
        ]
        if not out.empty:
            p1 = out.iloc[0]
            insights.append(f"**1位チェック**：**`{p1['商品コード']}` {p1['商品名']}**（{p1['初登場月']}登場 ／ 全社販売数 **{int(p1['全社販売数']):,}個** ／ 導入 {int(p1['導入社数']):,}社）。")
        kpis = [
            {"label": "直近1年 新商品数", "value": f"{len(out):,} 品番", "sub": f"{cutoff_ym}〜初登場"},
            {"label": "新商品 合計販売数", "value": f"{int(out['全社販売数'].sum()):,} 個", "sub": f"合計売上 ¥{int(out['全社売上'].sum()):,}"},
            {"label": "100個以下の苦戦新商品", "value": f"{int((out['全社販売数'] <= 100).sum()):,} 品番", "sub": "販促・提案強化候補"},
            {"label": "抽出基準", "value": "初登場月判定", "sub": "全履歴から自動検出"},
        ]
        tabs = [(f"🆕 商品別・新商品{'苦戦順' if has_slow_kw else '売れ筋順'}（{len(out):,}品番）", out)]
        title_s = "全社_新商品売れてない分析" if has_slow_kw else "全社_新商品売れ筋分析"
        pptx_t = "新商品 初動・販売状況レビュー"
        top_custs = []
        top_skus = out["商品コード"].head(10).tolist() if not out.empty else []
        primary_df = out

    return {
        "title": title_s,
        "pptx_title": pptx_t,
        "period_label": period_label,
        "sort_by": "qty",
        "kpis": kpis,
        "insights": insights,
        "proposal_points": [
            f"直近1年（{cutoff_ym}以降）に登場した最新ラインナップから、他社で導入が進んでいる注目新商品をご案内いたします。",
            "新商品の早期導入により、売り場の鮮度向上・競合との差別化が期待できます。",
        ],
        "top_customers": top_custs,
        "top_skus": top_skus,
        "next_actions": [],
        "summary_md": f"### 🆕 【{c_raw or '全社'}】新商品{'・提案済未稼働＆未提案' if has_slow_kw else '売れ筋'}診断（{period_label}）",
        "summary_rows": [("対象", c_raw or "全社"), ("新商品判定基準", f"{cutoff_ym}以降に初登場"), ("新商品合計品番数", len(all_new_p))],
        "df": primary_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# 新商品分析：{c_raw or '全社'}\n\n{_df_to_simple_md(primary_df, max_rows=40)}",
    }


def execute_low_margin_audit_query(
    staff_name, df, s_ym, e_ym, period_label,
    *, customer_filter="", threshold_pct=35.0, top_n=None, exclude_smilekids=False,
):
    """⚠️ 営業の困った解決③：粗利率35%未満の低粗利商品・得意先を洗い出し、値上げ・原価改善インパクトを可視化"""
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "低粗利・価格防衛診断", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    cur_df = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)]
    if staff_name:
        cur_df = cur_df[cur_df["担当者"] == staff_name]
    if customer_filter:
        c_n = _norm_text_for_match(customer_filter)
        cur_df = cur_df[cur_df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_n)]

    if cur_df.empty:
        return {"title": "低粗利診断", "summary_md": "対象期間のデータがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    p_grp = cur_df.groupby("商品コード", as_index=False).agg(
        商品名=("商品名", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique")
    )
    p_grp["_mgn"] = p_grp.apply(lambda r: (r["粗利額"] / r["販売金額"] * 100.0) if r["販売金額"] > 0 else 100.0, axis=1)
    low_p = p_grp[(p_grp["販売金額"] > 0) & (p_grp["_mgn"] < threshold_pct)].sort_values("販売金額", ascending=False).reset_index(drop=True)
    if not low_p.empty:
        low_p["粗利率"] = low_p["_mgn"].map(lambda x: f"{x:.1f}%")
        low_p["+10%値上げ増収試算"] = (low_p["販売金額"] * 0.10).round().astype(int)
        if top_n:
            low_p = low_p.head(int(top_n)).reset_index(drop=True)
        low_p.insert(0, "順位", range(1, len(low_p) + 1))
        low_p = low_p[["順位", "商品コード", "商品名", "数量", "販売金額", "粗利額", "粗利率", "導入社数", "+10%値上げ増収試算"]]

    c_grp = cur_df.groupby("得意先名", as_index=False).agg(
        担当者=("担当者", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 取扱品目数=("商品コード", "nunique")
    )
    c_grp["_mgn"] = c_grp.apply(lambda r: (r["粗利額"] / r["販売金額"] * 100.0) if r["販売金額"] > 0 else 100.0, axis=1)
    low_c = c_grp[(c_grp["販売金額"] > 0) & (c_grp["_mgn"] < threshold_pct)].sort_values("販売金額", ascending=False).reset_index(drop=True)
    if not low_c.empty:
        low_c["粗利率"] = low_c["_mgn"].map(lambda x: f"{x:.1f}%")
        low_c["+10%値上げ増収試算"] = (low_c["販売金額"] * 0.10).round().astype(int)
        if top_n:
            low_c = low_c.head(int(top_n)).reset_index(drop=True)
        low_c.insert(0, "順位", range(1, len(low_c) + 1))
        low_c = low_c[["順位", "得意先名", "担当者", "数量", "販売金額", "粗利額", "粗利率", "取扱品目数", "+10%値上げ増収試算"]]

    low_p_amt = int(low_p["販売金額"].sum()) if not low_p.empty else 0
    inc_10 = int(low_p["+10%値上げ増収試算"].sum()) if not low_p.empty else 0
    scope_lbl = customer_filter or (f"{staff_name}担当" if staff_name else "全社")
    insights = [
        f"**低粗利アラート**：粗利率 **{threshold_pct:g}%未満** の商品が **{len(low_p):,}品番**（対象売上 **¥{low_p_amt:,}**）、該当得意先が **{len(low_c):,}社** 検出されました。",
        f"**値上げ改善インパクト**：これら低粗利品番を平均 +10% 改定できれば、期間ベースで **+¥{inc_10:,}** の粗利直結インパクトが見込めます。",
    ]
    if not low_c.empty:
        c1 = low_c.iloc[0]
        insights.append(f"**最優先交渉先**：低粗利×売上規模が最大の得意先は **{c1['得意先名']}**（担当：{c1['担当者']} ／ 売上 ¥{int(c1['販売金額']):,} ／ 粗利率 {c1['粗利率']}）。")

    kpis = [
        {"label": f"粗利{threshold_pct:g}%未満 品番数", "value": f"{len(low_p):,} 品番", "sub": f"対象売上 ¥{low_p_amt:,}"},
        {"label": f"粗利{threshold_pct:g}%未満 得意先", "value": f"{len(low_c):,} 社", "sub": "価格交渉優先リスト"},
        {"label": "+10%改定 粗利改善試算", "value": f"+¥{inc_10:,}", "sub": "低粗利品番ベース"},
        {"label": "対象スコープ", "value": scope_lbl[:12], "sub": period_label[:16]},
    ]
    tabs = [
        (f"⚠️ 低粗利・値上げ優先品番（{len(low_p):,}品番）", low_p),
        (f"🏢 低粗利・要交渉得意先（{len(low_c):,}社）", low_c),
    ]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    return {
        "title": f"{scope_lbl}_低粗利価格防衛診断",
        "pptx_title": f"{scope_lbl} 低粗利アラート・価格改定優先リスト",
        "period_label": period_label,
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": low_c["得意先名"].head(10).tolist() if not low_c.empty else [],
        "top_skus": low_p["商品コード"].head(10).tolist() if not low_p.empty else [],
        "next_actions": [
            (f"🏷️ 1位「{str(low_c.iloc[0]['得意先名'])[:10]}」の10%値上げ試算", f"{low_c.iloc[0]['得意先名']} の現状の価格登録データを出して（10%値上げ試算）") if not low_c.empty else ("📦 商品別分析", "今月の売上を商品別で出して"),
        ],
        "summary_md": f"### ⚠️ 【{scope_lbl}】低粗利・価格防衛アラート（粗利率 {threshold_pct:g}% 未満 ／ {period_label}）",
        "summary_rows": [("対象", scope_lbl), ("期間", period_label), ("低粗利品番数", len(low_p)), ("対象売上", low_p_amt), ("+10%改定試算", inc_10)],
        "df": low_p,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# 低粗利・価格防衛診断：{scope_lbl}\n\n## 低粗利品番\n{_df_to_simple_md(low_p, max_rows=40)}\n\n## 低粗利得意先\n{_df_to_simple_md(low_c, max_rows=30)}",
    }


def _eval_op(series, op, val):
    if op == "<=":
        return series <= val
    if op == "<":
        return series < val
    if op == ">=":
        return series >= val
    if op == ">":
        return series > val
    return series == val


def execute_metric_filter_query(
    metric_filters,
    entity_type,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    customer_filter="",
    staff_filter="",
    sort_by="sales",
    top_n=None,
    sku_norm_pairs=None,
    pname_norm_pairs=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    exclude_smilekids=False,
):
    """
    🔍 数値条件フィルタ検索エンジン（例：「今期で売れ数が100個以下の商品」「売上が100万円以上の得意先」「粗利率30%以下の商品」）
    - 商品軸の場合は現在の有効フリー在庫を自動結合し、「売れ数100個以下なのに倉庫在庫が滞留している要注意品」まで診断！
    """
    cond_lbl = " ＆ ".join([f["label"] for f in (metric_filters or [])]) or "条件抽出"
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": f"{cond_lbl}_抽出", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    if customer_filter:
        c_n = _norm_text_for_match(customer_filter)
        base_df = base_df[base_df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_n)]
    if staff_filter:
        base_df = base_df[base_df["担当者"] == staff_filter]
    if exact_skus or prefix_skus or product_keywords:
        base_df = _filter_df_by_skus_and_keywords(
            base_df, exact_skus, prefix_skus, product_keywords,
            sku_norm_pairs=sku_norm_pairs, pname_norm_pairs=pname_norm_pairs,
        )

    cur_df = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)] if not base_df.empty else pd.DataFrame()
    ly_df = base_df[(base_df["年月"] >= ly_s_ym) & (base_df["年月"] <= ly_e_ym)] if not base_df.empty else pd.DataFrame()
    if cur_df.empty:
        return {"title": f"{cond_lbl}_抽出", "summary_md": f"⚠️ 指定条件（{period_label}）に該当する売上データがありませんでした。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    is_upper_bound_qty = any(f["metric"] == "qty" and f["op"] in ("<=", "<") for f in (metric_filters or []))

    if entity_type == "customer":
        grp = cur_df.groupby("得意先名", as_index=False).agg(
            担当者=("担当者", "last"),
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
            取扱品目数=("商品コード", "nunique"),
        )
        if not ly_df.empty:
            ly_g = ly_df.groupby("得意先名", as_index=False).agg(前年売上=("金額", "sum"))
            grp = pd.merge(grp, ly_g, on="得意先名", how="left").fillna({"前年売上": 0})
            grp["前年売上"] = grp["前年売上"].astype(int)
        else:
            grp["前年売上"] = 0
        grp["_mgn_num"] = grp.apply(lambda r: (r["粗利額"] / r["販売金額"] * 100.0) if r["販売金額"] > 0 else 0.0, axis=1)
        grp["_yoy_num"] = grp.apply(lambda r: (r["販売金額"] / r["前年売上"] * 100.0) if r["前年売上"] > 0 else 9999.0, axis=1)
        grp["_unit_num"] = (grp["販売金額"] / grp["数量"].replace(0, 1)).round().astype(int)

        mask = pd.Series(True, index=grp.index)
        for flt in (metric_filters or []):
            m_k, op, val = flt["metric"], flt["op"], flt["value"]
            if m_k == "qty":
                mask = mask & _eval_op(grp["数量"], op, val)
            elif m_k == "sales":
                mask = mask & _eval_op(grp["販売金額"], op, val)
            elif m_k == "margin":
                mask = mask & (grp["販売金額"] > 0) & _eval_op(grp["_mgn_num"], op, val)
            elif m_k == "yoy":
                mask = mask & (grp["前年売上"] > 0) & _eval_op(grp["_yoy_num"], op, val)
            elif m_k == "unit_price":
                mask = mask & _eval_op(grp["_unit_num"], op, val)

        out = grp[mask].copy()
        tot_amt = int(out["販売金額"].sum()) if not out.empty else 0
        tot_qty = int(out["数量"].sum()) if not out.empty else 0
        tot_prof = int(out["粗利額"].sum()) if not out.empty else 0
        mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
        if not out.empty:
            out["増減額"] = out["販売金額"] - out["前年売上"]
            out["粗利率"] = out["_mgn_num"].map(lambda x: f"{x:.1f}%")
            out["前年比"] = out.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "新規", axis=1)
            out = _apply_sort_and_top_n(out, sort_by, top_n=top_n, rank_col="順位")
            out = out[["順位", "得意先名", "担当者", "数量", "販売金額", "粗利額", "粗利率", "取扱品目数", "前年売上", "増減額", "前年比"]]

        kpis = [
            {"label": "条件一致 得意先数", "value": f"{len(out):,} 社", "sub": cond_lbl[:22]},
            {"label": "該当売上合計", "value": f"¥{tot_amt:,}", "sub": f"数量 {tot_qty:,} 個"},
            {"label": "該当粗利額（粗利率）", "value": f"¥{tot_prof:,}", "sub": f"平均粗利率 {mgn_s}"},
            {"label": "抽出期間", "value": period_label.split("（")[0], "sub": "全社マスタから1円単位抽出"},
        ]
        insights = [
            f"**条件抽出結果**：「{cond_lbl}」に一致する得意先は **{len(out):,}社**（合計売上 **¥{tot_amt:,}** ／ 平均粗利率 **{mgn_s}**）。"
        ]
        if not out.empty:
            c1 = out.iloc[0]
            insights.append(f"**筆頭得意先**：1位は **{c1['得意先名']}**（担当：{c1['担当者']} ／ ¥{int(c1['販売金額']):,} ／ 数量 {int(c1['数量']):,}個 ／ 粗利率 {c1['粗利率']}）。")
        tabs = [(f"🏢 会社別・条件一致（{len(out):,}社）", out)] if not out.empty else []
        top_custs = out["得意先名"].head(10).tolist() if not out.empty else []
        top_skus = []
    else:
        grp = cur_df.groupby("商品コード", as_index=False).agg(
            商品名=("商品名", "last"),
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
            導入社数=("得意先名", "nunique"),
        )
        if not ly_df.empty:
            ly_g = ly_df.groupby("商品コード", as_index=False).agg(前年数量=("数量", "sum"), 前年売上=("金額", "sum"))
            grp = pd.merge(grp, ly_g, on="商品コード", how="left").fillna({"前年数量": 0, "前年売上": 0})
            grp["前年数量"] = grp["前年数量"].astype(int)
            grp["前年売上"] = grp["前年売上"].astype(int)
        else:
            grp["前年数量"], grp["前年売上"] = 0, 0
        grp["_mgn_num"] = grp.apply(lambda r: (r["粗利額"] / r["販売金額"] * 100.0) if r["販売金額"] > 0 else 0.0, axis=1)
        grp["_yoy_num"] = grp.apply(lambda r: (r["販売金額"] / r["前年売上"] * 100.0) if r["前年売上"] > 0 else 9999.0, axis=1)
        grp["平均単価"] = (grp["販売金額"] / grp["数量"].replace(0, 1)).round().astype(int)

        mask = pd.Series(True, index=grp.index)
        for flt in (metric_filters or []):
            m_k, op, val = flt["metric"], flt["op"], flt["value"]
            if m_k == "qty":
                mask = mask & _eval_op(grp["数量"], op, val)
            elif m_k == "sales":
                mask = mask & _eval_op(grp["販売金額"], op, val)
            elif m_k == "margin":
                mask = mask & (grp["販売金額"] > 0) & _eval_op(grp["_mgn_num"], op, val)
            elif m_k == "yoy":
                mask = mask & (grp["前年売上"] > 0) & _eval_op(grp["_yoy_num"], op, val)
            elif m_k == "cust_cnt":
                mask = mask & _eval_op(grp["導入社数"], op, val)
            elif m_k == "unit_price":
                mask = mask & _eval_op(grp["平均単価"], op, val)

        out = grp[mask].copy()
        tot_amt = int(out["販売金額"].sum()) if not out.empty else 0
        tot_qty = int(out["数量"].sum()) if not out.empty else 0
        tot_prof = int(out["粗利額"].sum()) if not out.empty else 0
        mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"

        overstock_cnt = 0
        overstock_df = pd.DataFrame()
        if not out.empty:
            out["粗利率"] = out["_mgn_num"].map(lambda x: f"{x:.1f}%")
            out["前年比"] = out.apply(lambda r: f"{(r['販売金額']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else "新規", axis=1)
            if logi:
                out["有効フリー在庫"] = out["商品コード"].map(lambda sk: int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0)))
                out["在庫状態"] = out.apply(lambda r: "🚨 在庫滞留注意" if (is_upper_bound_qty and r["有効フリー在庫"] >= 100) else ("⚠️ 要確認" if r["有効フリー在庫"] < 0 else "✅ 通常"), axis=1)
                overstock_df = out[out["有効フリー在庫"] >= 100].sort_values("有効フリー在庫", ascending=False).reset_index(drop=True) if is_upper_bound_qty else pd.DataFrame()
                overstock_cnt = len(overstock_df)
            else:
                out["有効フリー在庫"] = "-"
                out["在庫状態"] = "-"

            out = _apply_sort_and_top_n(out, sort_by, top_n=top_n, rank_col="順位")
            cols_keep = ["順位", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率", "導入社数", "前年数量", "前年比", "有効フリー在庫", "在庫状態"]
            out = out[[c for c in cols_keep if c in out.columns]]
            if not overstock_df.empty:
                overstock_df.insert(0, "順位", range(1, len(overstock_df) + 1))
                overstock_df = overstock_df[[c for c in cols_keep if c in overstock_df.columns]]

        kpis = [
            {"label": "条件一致 品番数", "value": f"{len(out):,} 品番", "sub": cond_lbl[:24]},
            {"label": "該当売上合計", "value": f"¥{tot_amt:,}", "sub": f"合計数量 {tot_qty:,} 個"},
            {"label": "該当粗利額（粗利率）", "value": f"¥{tot_prof:,}", "sub": f"平均粗利率 {mgn_s}"},
            {"label": "滞留在庫あり（100個以上）" if is_upper_bound_qty else "抽出期間", "value": f"{overstock_cnt:,} 品番" if is_upper_bound_qty else period_label.split("（")[0], "sub": "在庫消化・見直し優先" if is_upper_bound_qty else "1円・1個単位の確定値"},
        ]
        insights = [
            f"**条件抽出結果**：「{cond_lbl}」に該当する商品は **{len(out):,}品番**（期間売上合計 **¥{tot_amt:,}** ／ 数量 **{tot_qty:,}個** ／ 平均粗利率 **{mgn_s}**）。"
        ]
        if is_upper_bound_qty and overstock_cnt > 0:
            w1 = overstock_df.iloc[0]
            insights.append(
                f"**滞留在庫アラート（ヒント）**：動きが鈍い商品のうち、**{overstock_cnt:,}品番** にフリー在庫100個以上の滞留あり。最多は **`{w1['商品コード']}` {w1['商品名']}**（期間販売 {int(w1['数量']):,}個に対し、在庫 **{int(w1['有効フリー在庫']):,}個**）→ セット販売・特価処分・導入社への追加案内を検討推奨！"
            )
        elif not out.empty:
            p1 = out.iloc[0]
            insights.append(f"**筆頭品番**：1位は **`{p1['商品コード']}` {p1['商品名']}**（数量 **{int(p1['数量']):,}個** ／ ¥{int(p1['販売金額']):,} ／ 導入 {int(p1['導入社数']):,}社）。")

        tabs = []
        if not out.empty:
            tabs.append((f"📦 商品別・条件一致（{len(out):,}品番）", out))
        if not overstock_df.empty:
            tabs.append((f"🚨 滞留在庫あり・見直し優先（{len(overstock_df):,}品番）", overstock_df))
        top_custs = []
        top_skus = out["商品コード"].head(10).tolist() if not out.empty else []

    return {
        "title": f"{cond_lbl}_条件抽出",
        "pptx_title": f"条件抽出レポート：{cond_lbl}",
        "period_label": period_label,
        "sort_by": sort_by,
        "kpis": kpis,
        "insights": insights,
        "top_customers": top_custs,
        "top_skus": top_skus,
        "next_actions": [],
        "summary_md": f"### 🔍 条件抽出レポート：【{cond_lbl}】（{period_label}）",
        "summary_rows": [("抽出条件", cond_lbl), ("期間", period_label), ("該当件数", len(out)), ("該当売上合計", tot_amt), ("該当数量合計", tot_qty), ("平均粗利率", mgn_s)],
        "df": out,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# 条件抽出レポート：{cond_lbl}（{period_label}）\n\n{_df_to_simple_md(out, max_rows=60)}",
    }


def execute_trend_mover_query(
    direction, metric, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, target_customers=None, cust_disp="", staff_filter="",
    exact_skus=None, prefix_skus=None, product_keywords=None,
    sku_norm_pairs=None, pname_norm_pairs=None,
    logi_inv_map=None, yayoi_kakuho_map=None, top_n=None, exclude_smilekids=False,
):
    """
    📉📈 エース営業マン機能①：「売れ数が下がってる」「売れ数が上がってる」
    - 商品別・会社別の数量増減＆売上増減を前年同期比でランキング！
    - 下がっている上位商品には「主な減少要因（どの得意先が何個減らしたか）」を自動特定！
    - 上がっている上位商品には「有効フリー在庫（欠品注意）」を自動チェック！
    """
    is_down = (direction == "down")
    is_qty = (metric == "qty")
    dir_ja = "下がってる（減少）" if is_down else "上がってる（急伸）"
    met_ja = "売れ数（数量）" if is_qty else "売上金額"
    scope_parts = [p for p in (cust_disp, f"{staff_filter}担当" if staff_filter else "") if p]
    if product_keywords:
        scope_parts.append("×".join([_format_clause_label(k) for k in product_keywords]))
    scope_lbl = " × ".join(scope_parts) if scope_parts else "全社"

    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": f"{met_ja}{dir_ja}", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    if target_customers:
        t_norms = {_norm_text_for_match(t) for t in target_customers}
        base_df = base_df[base_df["得意先名"].map(lambda x: _norm_text_for_match(x) in t_norms)]
    if staff_filter:
        base_df = base_df[base_df["担当者"] == staff_filter]
    if exact_skus or prefix_skus or product_keywords:
        base_df = _filter_df_by_skus_and_keywords(
            base_df, exact_skus, prefix_skus, product_keywords,
            sku_norm_pairs=sku_norm_pairs, pname_norm_pairs=pname_norm_pairs,
        )

    cur_df = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)] if not base_df.empty else pd.DataFrame()
    ly_df = base_df[(base_df["年月"] >= ly_s_ym) & (base_df["年月"] <= ly_e_ym)] if not base_df.empty else pd.DataFrame()
    if cur_df.empty and ly_df.empty:
        return {"title": f"{scope_lbl}_{met_ja}{dir_ja}", "summary_md": f"⚠️ {scope_lbl}（{period_label}）の比較データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}

    # 1) 商品別 増減ランキング
    p_cur = cur_df.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    p_ly = ly_df.groupby("商品コード", as_index=False).agg(商品名_前年=("商品名", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["商品コード", "商品名_前年", "前年数量", "前年売上"])
    p_mrg = pd.merge(p_cur, p_ly, on="商品コード", how="outer").fillna(0)
    if not p_mrg.empty:
        p_mrg["商品名"] = p_mrg.apply(lambda r: r["商品名"] if r["商品名"] not in (0, "0", "") else str(r.get("商品名_前年", r["商品コード"])), axis=1)
        for ci in ("当年数量", "当年売上", "当年粗利", "前年数量", "前年売上"):
            p_mrg[ci] = p_mrg[ci].astype(int)
        p_mrg["数量増減"] = p_mrg["当年数量"] - p_mrg["前年数量"]
        p_mrg["売上増減"] = p_mrg["当年売上"] - p_mrg["前年売上"]
        p_mrg["数量前年比"] = p_mrg.apply(lambda r: f"{(r['当年数量']/r['前年数量']*100):.0f}%" if r["前年数量"] > 0 else ("新規" if r["当年数量"] > 0 else "-"), axis=1)
        p_mrg["粗利率"] = p_mrg.apply(lambda r: f"{(r['当年粗利']/r['当年売上']*100):.1f}%" if r["当年売上"] > 0 else "-", axis=1)
        diff_col = "数量増減" if is_qty else "売上増減"
        p_mrg = p_mrg[p_mrg[diff_col] < 0] if is_down else p_mrg[p_mrg[diff_col] > 0]
        p_mrg = p_mrg.sort_values(diff_col, ascending=is_down).reset_index(drop=True)
        if top_n:
            p_mrg = p_mrg.head(int(top_n)).reset_index(drop=True)
        else:
            p_mrg = p_mrg.head(50).reset_index(drop=True)

        # 上位25品番に対し「主な減少／伸長要因（どの得意先が何個変えたか）」を自動特定！
        cause_map = {}
        top_skus_25 = p_mrg["商品コード"].head(25).tolist()
        if top_skus_25:
            sub_c = cur_df[cur_df["商品コード"].isin(top_skus_25)].groupby(["商品コード", "得意先名"])["数量"].sum() if not cur_df.empty else pd.Series(dtype=float)
            sub_l = ly_df[ly_df["商品コード"].isin(top_skus_25)].groupby(["商品コード", "得意先名"])["数量"].sum() if not ly_df.empty else pd.Series(dtype=float)
            all_idx = sub_c.index.union(sub_l.index)
            diff_cs = sub_c.reindex(all_idx, fill_value=0) - sub_l.reindex(all_idx, fill_value=0)
            for sk in top_skus_25:
                if sk in diff_cs.index.get_level_values(0):
                    s_sk = diff_cs.loc[sk]
                    s_sk = s_sk[s_sk < 0].sort_values(ascending=True).head(2) if is_down else s_sk[s_sk > 0].sort_values(ascending=False).head(2)
                    cause_map[sk] = " ／ ".join([f"{str(k).replace('株式会社','㈱')[:11]}({int(v):+,}個)" for k, v in s_sk.items()])

        cause_col = "主な減少要因（得意先）" if is_down else "主な伸長要因（得意先）"
        p_mrg[cause_col] = p_mrg["商品コード"].map(lambda sk: cause_map.get(sk, "-"))
        if logi:
            p_mrg["有効フリー在庫"] = p_mrg["商品コード"].map(
                lambda sk: int((logi.get(sk) or {}).get("good_qty", 0)) + int((logi.get(sk) or {}).get("incoming_qty", 0)) - int(yayoi.get(sk, 0))
            )
        else:
            p_mrg["有効フリー在庫"] = "-"
        p_mrg.insert(0, "順位", range(1, len(p_mrg) + 1))
        p_mrg = p_mrg[["順位", "商品コード", "商品名", "当年数量", "前年数量", "数量増減", "数量前年比", "当年売上", "売上増減", "粗利率", "有効フリー在庫", cause_col]]

    # 2) 会社別 増減ランキング
    c_cur = cur_df.groupby("得意先名", as_index=False).agg(担当者=("担当者", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "担当者", "当年数量", "当年売上", "当年粗利"])
    c_ly = ly_df.groupby("得意先名", as_index=False).agg(担当者_前年=("担当者", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["得意先名", "担当者_前年", "前年数量", "前年売上"])
    c_mrg = pd.merge(c_cur, c_ly, on="得意先名", how="outer").fillna(0)
    if not c_mrg.empty:
        c_mrg["担当者"] = c_mrg.apply(lambda r: r["担当者"] if r["担当者"] not in (0, "0", "") else str(r.get("担当者_前年", "")), axis=1)
        for ci in ("当年数量", "当年売上", "当年粗利", "前年数量", "前年売上"):
            c_mrg[ci] = c_mrg[ci].astype(int)
        c_mrg["数量増減"] = c_mrg["当年数量"] - c_mrg["前年数量"]
        c_mrg["売上増減"] = c_mrg["当年売上"] - c_mrg["前年売上"]
        c_mrg["数量前年比"] = c_mrg.apply(lambda r: f"{(r['当年数量']/r['前年数量']*100):.0f}%" if r["前年数量"] > 0 else ("新規" if r["当年数量"] > 0 else "-"), axis=1)
        diff_col = "数量増減" if is_qty else "売上増減"
        c_mrg = c_mrg[c_mrg[diff_col] < 0] if is_down else c_mrg[c_mrg[diff_col] > 0]
        c_mrg = c_mrg.sort_values(diff_col, ascending=is_down).reset_index(drop=True)
        c_mrg = c_mrg.head(int(top_n) if top_n else 50).reset_index(drop=True)
        c_mrg.insert(0, "順位", range(1, len(c_mrg) + 1))
        c_mrg = c_mrg[["順位", "得意先名", "担当者", "当年数量", "前年数量", "数量増減", "数量前年比", "当年売上", "前年売上", "売上増減"]]

    tot_q_diff = int(p_mrg["数量増減"].sum()) if not p_mrg.empty else 0
    tot_a_diff = int(p_mrg["売上増減"].sum()) if not p_mrg.empty else 0
    cause_col = "主な減少要因（得意先）" if is_down else "主な伸長要因（得意先）"

    insights = [
        f"**{met_ja}が{dir_ja}傾向（{scope_lbl}）**：該当商品は **{len(p_mrg):,}品番**（合計数量増減 **{tot_q_diff:+,}個** ／ 売上増減 **{tot_a_diff:+,}円**）。"
    ]
    if not p_mrg.empty:
        p1 = p_mrg.iloc[0]
        insights.append(
            f"**最大{'下落' if is_down else '急伸'}品番**：1位は **`{p1['商品コード']}` {p1['商品名']}**（前年 {int(p1['前年数量']):,}個 → 当年 {int(p1['当年数量']):,}個 ／ **{int(p1['数量増減']):+,}個**）。要因：**{p1[cause_col]}**。"
        )
        if not is_down and logi:
            low_inv_hot = p_mrg[p_mrg["有効フリー在庫"].map(lambda x: isinstance(x, (int, float)) and x < 100)]
            if not low_inv_hot.empty:
                h1 = low_inv_hot.iloc[0]
                insights.append(
                    f"**欠品リスク注意（急伸×在庫少）**：急伸中の **`{h1['商品コード']}` {h1['商品名']}**（{int(h1['数量増減']):+,}個）の有効フリー在庫が **{int(h1['有効フリー在庫']):,}個** しかありません！早めの増産・発注確認を推奨。"
                )
    if not c_mrg.empty:
        c1 = c_mrg.iloc[0]
        insights.append(
            f"**影響最大の得意先**：**{c1['得意先名']}**（担当：{c1['担当者']} ／ 数量 **{int(c1['数量増減']):+,}個** ／ 売上 **{int(c1['売上増減']):+,}円**）。"
        )

    kpis = [
        {"label": f"{'減少' if is_down else '急伸'}品番数", "value": f"{len(p_mrg):,} 品番", "sub": scope_lbl[:18]},
        {"label": "合計 数量増減", "value": f"{tot_q_diff:+,} 個", "sub": f"売上増減 {tot_a_diff:+,}円"},
        {"label": f"1位 {'下落' if is_down else '急伸'}品番", "value": str(p_mrg.iloc[0]["商品コード"]) if not p_mrg.empty else "-", "sub": f"{int(p_mrg.iloc[0]['数量増減']):+,}個" if not p_mrg.empty else "-"},
        {"label": "影響最大 得意先", "value": str(c_mrg.iloc[0]["得意先名"])[:10] if not c_mrg.empty else "-", "sub": f"{int(c_mrg.iloc[0]['数量増減']):+,}個" if not c_mrg.empty else "-"},
    ]
    icon = "📉" if is_down else "📈"
    tabs = [
        (f"{icon} 商品別・{met_ja}{'ダウン' if is_down else 'アップ'}（{len(p_mrg):,}品番）", p_mrg),
        (f"🏢 会社別・{met_ja}{'ダウン' if is_down else 'アップ'}（{len(c_mrg):,}社）", c_mrg),
    ]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    return {
        "title": f"{scope_lbl}_{met_ja}{'ダウン' if is_down else 'アップ'}",
        "pptx_title": f"{scope_lbl} {met_ja}が{dir_ja}商品＆要因分析",
        "period_label": period_label,
        "sort_by": "qty" if is_qty else "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": c_mrg["得意先名"].head(10).tolist() if not c_mrg.empty else [],
        "top_skus": p_mrg["商品コード"].head(10).tolist() if not p_mrg.empty else [],
        "next_actions": [],
        "summary_md": f"### {icon} 【{scope_lbl}】{met_ja}が{dir_ja}ランキング（{period_label}）",
        "summary_rows": [("対象", scope_lbl), ("期間", period_label), ("該当品番数", len(p_mrg)), ("数量増減合計", tot_q_diff), ("売上増減合計", tot_a_diff)],
        "df": p_mrg,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": f"# {met_ja}が{dir_ja}分析：{scope_lbl}（{period_label}）\n\n## 商品別\n{_df_to_simple_md(p_mrg, max_rows=40)}\n\n## 会社別\n{_df_to_simple_md(c_mrg, max_rows=30)}",
    }


def execute_repeat_overdue_query(
    staff_name, df, valid_ym, latest_ym,
    *, top_n=None, exclude_smilekids=False,
):
    """
    🔄 エース営業マン機能②：リピート切れ・御用聞きアラート
    過去12ヶ月で3ヶ月以上コンスタントに購入している常連得意先のうち、直近1〜2ヶ月注文が止まっている得意先を自動検知！
    """
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty:
        return {"title": "リピート切れアラート", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}
    if staff_name:
        base_df = base_df[base_df["担当者"] == staff_name]

    v_ym = sorted([str(x) for x in (valid_ym or base_df["年月"].dropna().unique().tolist())])
    if len(v_ym) < 4:
        return {"title": "リピート切れアラート", "summary_md": "過去月データが不足しています。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    recent_12 = v_ym[-12:]
    recent_2 = set(v_ym[-2:])
    sub12 = base_df[base_df["年月"].isin(recent_12)]
    if sub12.empty:
        return {"title": "リピート切れアラート", "summary_md": "直近12ヶ月のデータがありません。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}

    c_stats = sub12.groupby("得意先名", as_index=False).agg(
        担当者=("担当者", "last"),
        稼働月数=("年月", "nunique"),
        最終購入月=("年月", "max"),
        直近12ヶ月売上=("金額", "sum"),
        直近12ヶ月数量=("数量", "sum"),
    )
    # 3ヶ月以上購入している常連なのに、直近2ヶ月に注文がない得意先＝「リピート切れ予備軍」
    overdue = c_stats[(c_stats["稼働月数"] >= 3) & (~c_stats["最終購入月"].isin(recent_2))].copy()
    if not overdue.empty:
        top_prod = sub12.groupby(["得意先名", "商品コード", "商品名"], as_index=False)["金額"].sum().sort_values("金額", ascending=False).groupby("得意先名", as_index=False).first()
        top_prod["定番リピート商品"] = top_prod["商品コード"].astype(str) + " " + top_prod["商品名"].astype(str).str[:16]
        overdue = pd.merge(overdue, top_prod[["得意先名", "定番リピート商品"]], on="得意先名", how="left")
        overdue["月平均売上"] = (overdue["直近12ヶ月売上"] / overdue["稼働月数"].replace(0, 1)).round().astype(int)
        overdue = overdue.sort_values("月平均売上", ascending=False).reset_index(drop=True)
        if top_n:
            overdue = overdue.head(int(top_n)).reset_index(drop=True)
        overdue.insert(0, "順位", range(1, len(overdue) + 1))
        overdue = overdue[["順位", "得意先名", "担当者", "稼働月数", "最終購入月", "月平均売上", "直近12ヶ月売上", "定番リピート商品"]]

    st_lbl = f"{staff_name} 担当" if staff_name else "全社"
    tot_mo_avg = int(overdue["月平均売上"].sum()) if not overdue.empty else 0
    insights = [
        f"**リピート切れ検知（{st_lbl}）**：過去1年で3ヶ月以上コンスタントに購入している常連先のうち、直近2ヶ月（{', '.join(sorted(recent_2))}）注文が止まっている得意先が **{len(overdue):,}社**（月平均規模合計 **¥{tot_mo_avg:,}**）。",
    ]
    if not overdue.empty:
        o1 = overdue.iloc[0]
        insights.append(f"**最優先の御用聞き先**：**{o1['得意先名']}**（担当：{o1['担当者']} ／ 年{int(o1['稼働月数'])}回稼働・最終 {o1['最終購入月']}・月平均 ¥{int(o1['月平均売上']):,} ／ 定番：{o1['定番リピート商品']}）。")

    first_c = overdue.iloc[0]["得意先名"] if not overdue.empty else "貴社"
    first_p = overdue.iloc[0]["定番リピート商品"] if not overdue.empty else "定番商品"
    draft_mail = (
        f"件名：定番商品の在庫・ご発注タイミングのご案内（スマイルキッズ株式会社）\n\n"
        f"{first_c}\nご担当者様\n\n"
        f"いつも大変お世話になっております。スマイルキッズ株式会社でございます。\n"
        f"日頃ご愛顧いただいております「{first_p}」につきまして、在庫・納期状況のご案内でお連絡いたしました。\n\n"
        f"そろそろ補充のタイミングかと存じますが、現在の在庫状況やご入用の時期はいかがでしょうか？\n"
        f"確保枠のご相談も承っておりますので、お気軽にお申し付けください。"
    )
    kpis = [
        {"label": "リピート切れ常連先", "value": f"{len(overdue):,} 社", "sub": "年3回以上稼働→直近2ヶ月停止"},
        {"label": "取り戻せる月商規模", "value": f"¥{tot_mo_avg:,}", "sub": "月平均売上の合計"},
        {"label": "最優先フォロー1位", "value": str(overdue.iloc[0]["得意先名"])[:10] if not overdue.empty else "-", "sub": f"最終 {overdue.iloc[0]['最終購入月']}" if not overdue.empty else "-"},
        {"label": "判定基準", "value": "直近12ヶ月分析", "sub": f"最新月 {latest_ym}"},
    ]
    tabs = [(f"🔄 リピート切れ・御用聞きリスト（{len(overdue):,}社）", overdue)] if not overdue.empty else []
    return {
        "title": f"{st_lbl}_リピート切れ御用聞き",
        "pptx_title": f"{st_lbl} リピート切れ常連先・御用聞きアクション",
        "period_label": f"直近12ヶ月（〜{latest_ym}）",
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": overdue["得意先名"].head(10).tolist() if not overdue.empty else [],
        "top_skus": [],
        "next_actions": [],
        "summary_md": f"### 🔄 【{st_lbl}】リピート切れ・御用聞きアラート（最新月：{latest_ym}）",
        "summary_rows": [("対象", st_lbl), ("リピート切れ社数", len(overdue)), ("月平均売上規模合計", tot_mo_avg)],
        "df": overdue,
        "tabs": tabs,
        "draft_text": draft_mail,
        "notebook_md": f"# リピート切れ・御用聞きリスト：{st_lbl}\n\n{_df_to_simple_md(overdue, max_rows=40)}",
    }


def execute_morning_briefing_query(
    staff_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, staff_target_master=None, valid_ym=None, latest_ym="",
    logi_inv_map=None, yayoi_kakuho_map=None, hacchu_master_map=None, jan_title_dict=None, exclude_smilekids=False,
):
    """
    🌅 エース営業マン機能③：今日の営業作戦ブリーフィング（朝の1分作戦会議）
    ①目標達成までの残額 ②今日連絡すべき離脱リスク先 ③今売るべき急伸トレンド商品 ④欠品注意の売れ筋 を1画面で総まとめ！
    """
    res_risk = execute_risk_recovery_query(
        staff_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
        staff_target_master=staff_target_master, valid_ym=valid_ym, top_n=15, exclude_smilekids=exclude_smilekids,
    )
    res_hot = execute_trend_mover_query(
        "up", "qty", df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
        staff_filter=staff_name, logi_inv_map=logi_inv_map, yayoi_kakuho_map=yayoi_kakuho_map,
        top_n=15, exclude_smilekids=exclude_smilekids,
    )
    res_inv = execute_inventory_query(
        [], [], logi_inv_map=logi_inv_map, yayoi_kakuho_map=yayoi_kakuho_map,
        hacchu_master_map=hacchu_master_map, jan_title_dict=jan_title_dict,
    )
    inv_df = res_inv["df"].head(15) if isinstance(res_inv.get("df"), pd.DataFrame) else pd.DataFrame()
    risk_df = res_risk["df"] if isinstance(res_risk.get("df"), pd.DataFrame) else pd.DataFrame()
    hot_df = res_hot["df"] if isinstance(res_hot.get("df"), pd.DataFrame) else pd.DataFrame()

    st_lbl = f"{staff_name} 担当" if staff_name else "全社"
    kpis = [
        res_risk["kpis"][2] if len(res_risk.get("kpis") or []) > 2 else {"label": "当期売上", "value": "-", "sub": ""},
        res_risk["kpis"][3] if len(res_risk.get("kpis") or []) > 3 else {"label": "目標残額", "value": "-", "sub": ""},
        {"label": "今日連絡すべき未発注先", "value": f"{len(risk_df):,} 社", "sub": "前年大口のリピート確認"},
        {"label": "急伸トレンド / 在庫注意", "value": f"{len(hot_df)}品 / {len(inv_df)}品", "sub": "今推すべき品＆欠品注意"},
    ]
    insights = []
    if res_risk.get("insights"):
        insights.extend(res_risk["insights"][:2])
    if res_hot.get("insights"):
        insights.extend(res_hot["insights"][:2])
    if res_inv.get("insights"):
        insights.append(res_inv["insights"][0])

    tabs = [
        (f"🚨 今日連絡すべき得意先（{len(risk_df)}社）", risk_df),
        (f"🔥 今売るべき急伸トレンド商品（{len(hot_df)}品番）", hot_df),
        (f"🏭 欠品・確保割れ注意品（{len(inv_df)}品番）", inv_df),
    ]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    return {
        "title": f"{st_lbl}_今日の営業作戦ブリーフィング",
        "pptx_title": f"{st_lbl} 営業作戦ブリーフィング（{period_label}）",
        "period_label": period_label,
        "sort_by": "qty",
        "kpis": kpis,
        "insights": insights,
        "top_customers": res_risk.get("top_customers") or [],
        "top_skus": res_hot.get("top_skus") or [],
        "next_actions": [],
        "summary_md": f"### 🌅 【{st_lbl}】今日の営業作戦ブリーフィング（{period_label}）",
        "summary_rows": [("対象", st_lbl), ("期間", period_label), ("優先フォロー先", len(risk_df)), ("急伸商品数", len(hot_df)), ("在庫アラート", len(inv_df))],
        "df": risk_df,
        "tabs": tabs,
        "draft_text": res_risk.get("draft_text", ""),
        "notebook_md": f"# 今日の営業作戦ブリーフィング：{st_lbl}\n\n## 今日連絡すべき得意先\n{_df_to_simple_md(risk_df, max_rows=15)}\n\n## 今売るべき急伸商品\n{_df_to_simple_md(hot_df, max_rows=15)}",
    }


def _ym_ja_to_dash(ym_str):
    m = re.search(r'(20\d{2})\D+(\d{1,2})', str(ym_str or ""))
    return f"{m.group(1)}-{int(m.group(2)):02d}" if m else ""


def execute_proposal_docs_query(
    proposals_list,
    raw_query,
    *,
    staff_filter="",
    exact_skus=None,
    product_keywords=None,
    s_ym="",
    e_ym="",
    period_explicit=False,
    period_label="",
    top_n=None,
):
    """
    💡 商品提案・進捗管理ダッシュボード連携エンジン：
    提案台帳・社内コメント・添付資料（Excel/PDF/画像）を AI営業から横断検索し、
    表・ポイント集計・原本ファイル一覧を一括で引っ張る純粋関数。
    """
    q_norm = unicodedata.normalize("NFKC", str(raw_query or "")).strip()
    all_props = [dict(p) for p in (proposals_list or []) if isinstance(p, dict)]

    # 1) ステータス指定の抽出
    target_statuses = []
    for st_nm in PROPOSAL_STATUS_LIST:
        if st_nm in q_norm:
            target_statuses.append(st_nm)
    if not target_statuses:
        if any(k in q_norm for k in ("採用", "商品化")):
            target_statuses.extend(["採用・商品化", "ヒット商品化"])
        elif "ヒット" in q_norm:
            target_statuses.append("ヒット商品化")
        elif "見送り" in q_norm:
            target_statuses.append("見送り")
        elif "サンプル" in q_norm:
            target_statuses.append("サンプル確認")
        elif "起案" in q_norm and "一覧" not in q_norm and "資料" not in q_norm:
            target_statuses.append("起案中")
    only_stale = any(k in q_norm for k in ("滞留", "止まって", "放置", "14日"))

    # 2) 年月フィルタ（クエリで「12月」「今月」「先月」「2026年12月」など明示された場合のみ適用）
    s_dash = _ym_ja_to_dash(s_ym) if period_explicit else ""
    e_dash = _ym_ja_to_dash(e_ym) if period_explicit else ""
    m_exp_mo = re.search(r'(?:(20\d{2})\s*[年/\-])?\s*(1[0-2]|0?[1-9])\s*月', q_norm)
    if m_exp_mo and not s_dash:
        yr_v = m_exp_mo.group(1) or str(_now_jst_safe().year)
        mo_v = f"{int(m_exp_mo.group(2)):02d}"
        s_dash = e_dash = f"{yr_v}-{mo_v}"

    # 3) フリーキーワード抽出（提案系ストップワード・担当者・期間語を除去）
    _prop_stop_norms = {
        _norm_search_text(x) for x in (
            "提案商品", "提案品", "提案アイテム", "商品提案", "新商品提案", "提案用紙",
            "提案書", "提案資料", "企画書", "企画資料", "企画提案", "進捗管理", "商品", "提案",
        )
    }
    kw_pool = []
    for sk in (exact_skus or []):
        if sk and sk not in kw_pool:
            kw_pool.append(str(sk))
    for pk in (product_keywords or []):
        if pk and _norm_search_text(pk) not in _prop_stop_norms and pk not in kw_pool:
            kw_pool.append(str(pk))
    if not kw_pool:
        cleaned = q_norm
        if staff_filter:
            cleaned = cleaned.replace(staff_filter, " ")
        for sw in (
            "商品提案・進捗管理ダッシュボード", "商品提案・進捗管理", "商品提案ダッシュボード",
            "進捗管理ダッシュボード", "提案ダッシュボード", "新商品提案用紙", "新商品提案",
            "商品提案", "提案商品", "提案品", "提案アイテム", "提案用紙", "進捗管理", "提案ボード",
            "企画提案", "提案資料", "企画資料", "提案書", "企画書", "提案進捗", "提案一覧",
            "提案履歴", "提案案件", "報奨金ポイント", "報奨ポイント", "資料を引っ張", "引っ張って",
            "引っ張れる", "引っ張る", "見せて", "出して", "教えて", "一覧", "最新", "全部",
            "今年度", "昨年度", "今期", "今月", "先月", "直近12ヶ月", "直近6ヶ月", "滞留",
            "採用・商品化", "ヒット商品化", "サンプル確認", "市場調査中", "上長確認", "営業預かり", "起案中", "見送り",
            "資料", "データ", "進捗", "状況", "ダッシュボード", "について", "関連", "商品", "提案",
            "の", "を", "で", "に", "は", "が", "と", "から", "して", "ください",
        ):
            cleaned = cleaned.replace(sw, " ")
        cleaned = re.sub(r'20\d{2}[年/\-]?\d{0,2}月?|\d{1,2}月', ' ', cleaned)
        for tok in re.findall(r'[A-Za-z0-9\-]{3,}|[一-龠々ァ-ヶー]{2,}', cleaned):
            if _norm_search_text(tok) not in _prop_stop_norms and tok not in kw_pool:
                kw_pool.append(tok)

    # 4) 絞り込み実行（親がヒットしたら配下の子シートも、子がヒットしたら親ファイルも一緒にツリー表示できるよう収集）
    children_by_par_all = {}
    parent_by_id_all = {}
    for p in all_props:
        pid_a = str(p.get("prop_id") or "").strip()
        par_a = str(p.get("parent_id") or "").strip()
        if par_a:
            children_by_par_all.setdefault(par_a, []).append(p)
        elif pid_a:
            parent_by_id_all[pid_a] = p

    filtered = []
    seen_pids = set()

    def _add_prop_unique(obj):
        pid_u = str(obj.get("prop_id") or "").strip()
        if pid_u and pid_u not in seen_pids:
            seen_pids.add(pid_u)
            filtered.append(obj)

    for p in all_props:
        ym_p = _get_proposal_ym(p)
        if s_dash and e_dash:
            if not (s_dash <= ym_p <= e_dash):
                continue
        if staff_filter and str(p.get("staff") or "").strip() != staff_filter:
            continue
        if target_statuses and str(p.get("status") or "起案中") not in target_statuses:
            continue
        if only_stale:
            sd = _get_proposal_stale_days(p)
            if not (sd is not None and sd >= 14):
                continue
        if kw_pool:
            cm_txt = " ".join(str(c.get("text", "")) + " " + str(c.get("author", "")) for c in (p.get("comments") or []))
            hay = _norm_search_text(
                f"{p.get('prop_id','')} {p.get('prod_name','')} {p.get('sheet_name','')} "
                f"{p.get('file_name','')} {p.get('drive_rel_path','')} {p.get('memo','')} {cm_txt}"
            )
            if not any(_norm_search_text(k) in hay for k in kw_pool if _norm_search_text(k)):
                continue
        # 親がドライブ由来のExcelなのに子シートが0件（全削除済み）なら除外
        pid_cur = str(p.get("prop_id") or "").strip()
        par_cur = str(p.get("parent_id") or "").strip()
        d_ext_c = str(p.get("drive_ext", "") or "").upper()
        if (not par_cur) and p.get("from_drive_scan") and d_ext_c in ("XLSX", "XLS") and not children_by_par_all.get(pid_cur):
            continue
        _add_prop_unique(p)
        # 子がヒットした場合はツリー表示用に親も同梱
        if par_cur and par_cur in parent_by_id_all:
            _add_prop_unique(parent_by_id_all[par_cur])

    # 新しい年月・更新日順にソート
    filtered.sort(
        key=lambda x: (str(_get_proposal_ym(x) or ""), str(x.get("updated_at") or ""), str(x.get("prop_id") or "")),
        reverse=True,
    )
    if top_n:
        filtered = filtered[: int(top_n)]

    # 5) 一覧テーブル・担当者集計・コメント一覧の生成
    rows = []
    cm_rows = []
    pt_rows = []
    with_file_cnt = 0
    adopted_cnt = 0
    stale_cnt = 0
    total_pts = 0

    for idx_r, p in enumerate(filtered, 1):
        st_nm = str(p.get("status") or "起案中")
        pt_v = PROPOSAL_POINT_MAP.get(st_nm, 1)
        total_pts += pt_v
        if st_nm in ("採用・商品化", "ヒット商品化"):
            adopted_cnt += 1
        sd = _get_proposal_stale_days(p)
        if sd is not None and sd >= 14:
            stale_cnt += 1
        st_disp = f"⚠️ {st_nm}({sd}日)" if (sd is not None and sd >= 14) else st_nm

        d_ext = str(p.get("drive_ext", "") or "").upper()
        f_tags = []
        if p.get("excel_file") or d_ext in ("XLSX", "XLS"):
            f_tags.append("📊Excel")
        if p.get("pdf_file") or d_ext == "PDF":
            f_tags.append("📄PDF")
        if p.get("img_file") or d_ext in ("PNG", "JPG", "JPEG"):
            f_tags.append("🖼️画像")
        if f_tags or p.get("drive_rel_path"):
            with_file_cnt += 1
        fn_disp = str(p.get("file_name") or p.get("excel_file") or p.get("pdf_file") or p.get("img_file") or "")
        sh_disp = str(p.get("sheet_name") or "")
        file_col = " ".join(f_tags) + (f" {fn_disp[:24]}" if fn_disp else "")
        if sh_disp:
            file_col += f" [{sh_disp[:14]}]"

        cms = p.get("comments") or []
        latest_cm = f"{cms[-1].get('author','')}: {str(cms[-1].get('text',''))[:40]}" if cms and isinstance(cms[-1], dict) else "-"
        likes_n = len(p.get("likes") or [])
        ym_p = _get_proposal_ym(p)
        staff_p = str(p.get("staff") or "未設定")

        rows.append({
            "順位": idx_r,
            "提案ID": str(p.get("prop_id") or ""),
            "提案年月": ym_p,
            "提案商品名": str(p.get("prod_name") or ""),
            "提案者": staff_p,
            "進捗ステータス": st_disp,
            "P": pt_v,
            "👍": f"👍{likes_n}" if likes_n > 0 else "-",
            "関連資料": file_col.strip() or "-",
            "概要・メモ": str(p.get("memo") or "").replace("\n", " ")[:60] or "-",
            "最新コメント": latest_cm,
            "更新日時": str(p.get("updated_at") or "-"),
        })
        pt_rows.append({"提案者": staff_p, "ステータス": st_nm, "ポイント": pt_v})
        for c in cms:
            if isinstance(c, dict):
                cm_rows.append({
                    "提案ID": str(p.get("prop_id") or ""),
                    "提案商品名": str(p.get("prod_name") or "")[:30],
                    "投稿日時": str(c.get("at", c.get("dt", c.get("time", ""))) or ""),
                    "投稿者": str(c.get("author", "") or ""),
                    "最新コメント": str(c.get("text", "") or "").replace("\n", " "),
                })

    list_df = pd.DataFrame(rows)
    if pt_rows:
        pt_df = pd.DataFrame(pt_rows)
        staff_df = pt_df.groupby("提案者", as_index=False).agg(
            提出件数=("ステータス", "count"),
            継続検討=("ポイント", lambda s: int((s == 10).sum())),
            商品化=("ポイント", lambda s: int((s == 25).sum())),
            ヒット=("ポイント", lambda s: int((s == 50).sum())),
            獲得ポイント=("ポイント", "sum"),
        ).sort_values(["獲得ポイント", "提出件数"], ascending=[False, False]).reset_index(drop=True)
        staff_df.insert(0, "順位", range(1, len(staff_df) + 1))
    else:
        staff_df = pd.DataFrame()
    cm_df = pd.DataFrame(cm_rows)

    scope_parts = []
    if s_dash and e_dash:
        scope_parts.append(s_dash if s_dash == e_dash else f"{s_dash}〜{e_dash}")
    if staff_filter:
        scope_parts.append(f"{staff_filter}担当")
    if target_statuses:
        scope_parts.append("/".join(target_statuses[:2]))
    if kw_pool:
        scope_parts.append("・".join(kw_pool[:3]))
    scope_lbl = " × ".join(scope_parts) if scope_parts else "全件（新着順）"

    insights = [
        f"**商品提案ダッシュボード抽出結果（{scope_lbl}）**：該当 **{len(filtered):,}件**（うち原本資料あり **{with_file_cnt:,}件** ／ 採用・ヒット **{adopted_cnt:,}件** ／ 14日以上滞留 **{stale_cnt:,}件**）。",
    ]
    if not staff_df.empty:
        s1 = staff_df.iloc[0]
        insights.append(f"**最多ポイント・提案者**：1位は **{s1['提案者']}**（提出 {int(s1['提出件数'])}件 ／ 獲得 **{int(s1['獲得ポイント'])}P**）。")
    if filtered:
        top_p = filtered[0]
        insights.append(f"**最新案件**：`{top_p.get('prop_id','')}` **{top_p.get('prod_name','')}**（{_get_proposal_ym(top_p)} ／ {top_p.get('staff','未設定')} ／ {top_p.get('status','起案中')}）。下の **「📂 原本資料ビューア＆DL」** からExcel中身やPDF・画像をそのまま開けます！")
    else:
        insights.append("条件に一致する商品提案が見つかりませんでした。「💡 商品提案・進捗管理」画面で **「🔄 最新スキャン＆再読込」** を押すと12月などの新規追加ファイルも自動反映されます。")

    kpis = [
        {"label": "該当 商品提案件数", "value": f"{len(filtered):,} 件", "sub": f"資料ファイルあり {with_file_cnt:,}件"},
        {"label": "採用・ヒット案件", "value": f"{adopted_cnt:,} 件", "sub": f"全{len(all_props):,}件中から抽出"},
        {"label": "滞留アラート(14日+)", "value": f"{stale_cnt:,} 件", "sub": "フォロー・確認候補"},
        {"label": "報奨ポイント合計", "value": f"{total_pts:,} P", "sub": f"報奨金換算 ¥{total_pts * 100:,}"},
    ]
    tabs = []
    if not list_df.empty:
        tabs.append((f"💡 商品提案・資料一覧（{len(list_df):,}件）", list_df))
    if not staff_df.empty:
        tabs.append((f"👤 担当者別 提案実績（{len(staff_df):,}名）", staff_df))
    if not cm_df.empty:
        tabs.append((f"💬 社内コメント履歴（{len(cm_df):,}件）", cm_df))

    nb_md = build_proposals_notebook_markdown(filtered) if filtered else "# 商品提案・資料抽出\n該当なし"
    init_ym = s_dash if (s_dash and s_dash == e_dash) else ""
    init_stat = target_statuses[0] if len(target_statuses) == 1 else "（すべて）"
    init_kw = " ".join(kw_pool) if kw_pool else ""
    return {
        "title": f"商品提案資料_{scope_lbl[:22]}",
        "pptx_title": f"商品提案・進捗管理レポート（{scope_lbl}）",
        "period_label": (s_dash if s_dash == e_dash else f"{s_dash}〜{e_dash}") if s_dash else "全期間（新着順）",
        "sort_by": "sales",
        "kpis": kpis,
        "insights": insights,
        "top_customers": [],
        "top_skus": [],
        "next_actions": [],
        "matched_proposals": filtered[:250],
        "is_proposal_docs": True,
        "proposal_filter_init": {
            "ym": init_ym,
            "staff": staff_filter or "（すべて）",
            "status": init_stat,
            "kw": init_kw,
            "only_stale": only_stale,
        },
        "summary_md": f"### 💡 商品提案・進捗管理 資料レポート（{scope_lbl}）",
        "summary_rows": [("抽出条件", scope_lbl), ("該当件数", len(filtered)), ("資料あり", with_file_cnt), ("採用・ヒット", adopted_cnt), ("合計ポイント", total_pts)],
        "df": list_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_kakuho_inventory_query(
    *,
    raw_query="",
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    customers=None,
    staff=None,
    yayoi_kakuho_df=None,
    yayoi_kakuho_map=None,
    logi_inv_map=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    b2b_rt_summary=None,
    extra_name_map=None,
):
    # Return reserved stock summary, detail rows, and customer totals (Yayoi + Smaregi)
    q_str = str(raw_query or "")
    q_low = q_str.lower()
    logi = logi_inv_map or {}
    yk_map = yayoi_kakuho_map or {}
    hc = hacchu_master_map or {}
    jt = jan_title_dict or {}
    ex_names = extra_name_map or {}

    LBL_SM = "⚡ スマレジ確保"
    LBL_YY = "🔒 弥生確保"
    C_SRC = "区分"
    C_SKU = "商品コード"
    C_NAME = "商品名"
    C_QTY = "確保残数"
    C_CUST = "得意先名"
    C_STF = "担当者"
    C_ODT = "受注日"
    C_ONO = "受注番号"
    C_WH = "倉庫"
    C_DUE = "納入期日"
    C_NOTE = "備考"
    C_TOT = "確保合計"
    C_AVAIL = "ロジ出荷可能"
    C_FREE = "確保後フリー"

    def _c_sku(v):
        return str(v or "").strip().upper()

    def _c_int(v):
        try:
            s = str(v or "").replace(",", "").strip()
            return int(float(s)) if s else 0
        except Exception:
            return 0

    def _classify_src(row_dict):
        blob = " ".join(str(row_dict.get(k, "") or "") for k in (C_SRC, C_NOTE, C_WH, C_ONO)).lower()
        if any(k in blob for k in ("スマレジ", "smaregi", "b2b", "楽楽")):
            return LBL_SM
        return LBL_YY

    def _in_dept(st_s, d_num):
        s = str(st_s or "").strip()
        if not s:
            return False
        if d_num == 1:
            return any(k in s for k in ("小泉", "水原", "西山", "松平", "河端"))
        if d_num == 2:
            if s == "原" or s.startswith("原"):
                return True
            return any(k in s for k in ("壯太", "壮太", "社長", "鈴木", "穴山", "川村", "田中"))
        return False

    records = []
    seen_skus_in_df = set()
    if yayoi_kakuho_df is not None and not yayoi_kakuho_df.empty:
        qty_col = C_QTY if C_QTY in yayoi_kakuho_df.columns else ("数量" if "数量" in yayoi_kakuho_df.columns else None)
        sku_col = C_SKU if C_SKU in yayoi_kakuho_df.columns else ("品番_正規化" if "品番_正規化" in yayoi_kakuho_df.columns else None)
        if qty_col and sku_col:
            for r in yayoi_kakuho_df.to_dict("records"):
                sk = _c_sku(r.get(sku_col))
                qv = _c_int(r.get(qty_col))
                if not sk or qv <= 0:
                    continue
                seen_skus_in_df.add(sk)
                pnm = str(r.get(C_NAME) or jt.get(sk) or (logi.get(sk) or {}).get("name") or ex_names.get(sk) or sk).strip()
                records.append({
                    C_SRC: _classify_src(r),
                    C_SKU: sk,
                    C_NAME: pnm,
                    C_QTY: qv,
                    C_CUST: str(r.get(C_CUST) or "-").strip(),
                    C_STF: str(r.get(C_STF) or r.get("担当者名") or "-").strip(),
                    C_ODT: str(r.get(C_ODT) or "").strip(),
                    C_ONO: str(r.get(C_ONO) or "").strip(),
                    C_WH: str(r.get(C_WH) or r.get("倉庫名") or "").strip(),
                    C_DUE: str(r.get(C_DUE) or "").strip(),
                    C_NOTE: str(r.get(C_NOTE) or "").strip(),
                })

    for raw_sk, raw_q in yk_map.items():
        sk = _c_sku(raw_sk)
        qv = _c_int(raw_q)
        if sk and qv > 0 and sk not in seen_skus_in_df:
            pnm = str(jt.get(sk) or (logi.get(sk) or {}).get("name") or ex_names.get(sk) or sk).strip()
            records.append({
                C_SRC: LBL_YY,
                C_SKU: sk,
                C_NAME: pnm,
                C_QTY: qv,
                C_CUST: "（明細なし）",
                C_STF: "-",
                C_ODT: "",
                C_ONO: "",
                C_WH: "",
                C_DUE: "",
                C_NOTE: "",
            })

    det_df = pd.DataFrame(records)
    filter_tags = []

    want_sm = any(k in q_low for k in ("スマレジ", "smaregi", "b2b", "楽楽"))
    want_yy = ("弥生" in q_str)
    if want_sm and not want_yy:
        filter_tags.append("スマレジ確保のみ")
        if not det_df.empty:
            det_df = det_df[det_df[C_SRC] == LBL_SM]
    elif want_yy and not want_sm:
        filter_tags.append("弥生確保のみ")
        if not det_df.empty:
            det_df = det_df[det_df[C_SRC] == LBL_YY]

    if ("1課" in q_str or "１課" in q_str) and not ("2課" in q_str or "２課" in q_str):
        filter_tags.append("1課")
        if not det_df.empty:
            det_df = det_df[det_df[C_STF].map(lambda x: _in_dept(x, 1))]
    elif ("2課" in q_str or "２課" in q_str) and not ("1課" in q_str or "１課" in q_str):
        filter_tags.append("2課")
        if not det_df.empty:
            det_df = det_df[det_df[C_STF].map(lambda x: _in_dept(x, 2))]

    if staff:
        st_clean = str(staff).strip()
        filter_tags.append(f"担当:{st_clean}")
        if not det_df.empty:
            if st_clean == "原":
                det_df = det_df[det_df[C_STF].map(lambda x: str(x).strip() == "原" or str(x).strip().startswith("原") or "壯太" in str(x) or "壮太" in str(x) or "社長" in str(x))]
            else:
                det_df = det_df[det_df[C_STF].astype(str).str.contains(re.escape(st_clean), na=False)]

    if customers:
        c_list = [str(c).strip() for c in customers if str(c).strip()]
        if c_list:
            filter_tags.append("得意先:" + "/".join(c_list[:3]))
            if not det_df.empty:
                det_df = det_df[det_df[C_CUST].astype(str).map(lambda x: any(c in x for c in c_list))]

    target_skus = [_c_sku(s) for s in (exact_skus or []) if _c_sku(s)]
    for _, hits in (prefix_skus or []):
        for h in hits:
            ch = _c_sku(h)
            if ch and ch not in target_skus:
                target_skus.append(ch)
    if target_skus:
        filter_tags.append("品番:" + "/".join(target_skus[:5]))
        if not det_df.empty:
            det_df = det_df[det_df[C_SKU].isin(target_skus)]
    elif product_keywords:
        kw_strs = []
        for k in product_keywords:
            if isinstance(k, tuple):
                kw_strs.extend([str(x).strip() for x in k if str(x).strip()])
            elif str(k).strip():
                kw_strs.append(str(k).strip())
        _ign = {"確保", "在庫", "確保在庫", "在庫確保", "スマレジ", "弥生", "一覧", "明細", "注文"}
        kw_strs = [k for k in kw_strs if k not in _ign]
        if kw_strs:
            filter_tags.append("商品:" + "/".join(kw_strs[:3]))
            if not det_df.empty:
                det_df = det_df[det_df.apply(lambda r: any(k.lower() in (str(r[C_SKU]) + " " + str(r[C_NAME])).lower() for k in kw_strs), axis=1)]

    hdr_lbl = " ／ ".join(filter_tags) if filter_tags else "全社（弥生＋スマレジ）"

    if det_df.empty:
        empty_df = pd.DataFrame(columns=[C_SRC, C_SKU, C_NAME, C_QTY, C_CUST, C_STF, C_ODT, C_ONO])
        return {
            "title": "確保在庫一覧",
            "pptx_title": f"確保在庫一覧（{hdr_lbl[:20]}）",
            "summary_md": f"### 🔒 確保在庫一覧（対象：{hdr_lbl}）\n\n該当する確保在庫データは現在ありません。",
            "metrics": [
                {"label": "確保品番数", "value": "0 品番", "sub": hdr_lbl},
                {"label": "確保在庫合計", "value": "0 個", "sub": "該当なし"},
            ],
            "insights": [f"条件「{hdr_lbl}」に一致する確保在庫は見つかりませんでした。"],
            "summary_rows": [("対象", hdr_lbl), ("確保品番数", 0), ("確保合計数", 0)],
            "df": empty_df,
            "tabs": [("🔒 確保明細一覧", empty_df)],
            "notebook_md": f"# 確保在庫一覧（{hdr_lbl}）\n\n該当なし",
            "next_actions": [
                ("🔒 全社の確保在庫一覧を見る", "確保在庫出して"),
                ("🏭 確保割れ・要発注アラート", "確保割れ・要発注アラート一覧"),
            ],
        }

    det_df = det_df.sort_values([C_ODT, C_QTY], ascending=[False, False]).reset_index(drop=True)

    tot_qty = int(det_df[C_QTY].sum())
    sm_qty = int(det_df.loc[det_df[C_SRC] == LBL_SM, C_QTY].sum())
    yy_qty = int(det_df.loc[det_df[C_SRC] == LBL_YY, C_QTY].sum())
    sm_cnt = int((det_df[C_SRC] == LBL_SM).sum())
    yy_cnt = int((det_df[C_SRC] == LBL_YY).sum())
    n_skus = int(det_df[C_SKU].nunique())
    n_custs = int(det_df[C_CUST].nunique())
    n_rows = int(len(det_df))

    sku_rows = []
    for sk, grp in det_df.groupby(C_SKU, sort=False):
        q_sum = int(grp[C_QTY].sum())
        q_sm = int(grp.loc[grp[C_SRC] == LBL_SM, C_QTY].sum())
        q_yy = int(grp.loc[grp[C_SRC] == LBL_YY, C_QTY].sum())
        l_inf = logi.get(sk) or {}
        avail_q = _c_int(l_inf.get("avail_qty", l_inf.get("good_qty", 0)))
        uninsp_q = _c_int(l_inf.get("uninspected_qty", 0))
        inc_q = _c_int(l_inf.get("incoming_qty", 0))
        h_inf = hc.get(sk) or {}
        inc_dt = str(h_inf.get("incoming_date") or "").strip() or "-"
        free_after_kk = avail_q - q_sum
        cust_top = " / ".join(list(dict.fromkeys([c for c in grp[C_CUST].tolist() if c and c != "-"]))[:3])
        st_top = " / ".join(list(dict.fromkeys([s for s in grp[C_STF].tolist() if s and s != "-"]))[:3]) or "-"
        sku_rows.append({
            C_SKU: sk,
            C_NAME: str(grp[C_NAME].iloc[0]),
            C_TOT: q_sum,
            "弥生確保": q_yy,
            "スマレジ確保": q_sm,
            "明細件数": int(len(grp)),
            C_AVAIL: avail_q,
            C_FREE: free_after_kk,
            "入荷予定(未検含)": inc_q + uninsp_q,
            "入荷予定日": inc_dt,
            "主な得意先": cust_top or "-",
            C_STF: st_top,
        })
    sku_df = pd.DataFrame(sku_rows).sort_values(C_TOT, ascending=False).reset_index(drop=True)

    cust_rows = []
    for cname, grp in det_df.groupby(C_CUST, sort=False):
        q_sum = int(grp[C_QTY].sum())
        q_sm = int(grp.loc[grp[C_SRC] == LBL_SM, C_QTY].sum())
        q_yy = int(grp.loc[grp[C_SRC] == LBL_YY, C_QTY].sum())
        st_top = " / ".join(list(dict.fromkeys([s for s in grp[C_STF].tolist() if s and s != "-"]))[:3]) or "-"
        last_dt = max([d for d in grp[C_ODT].tolist() if d] or [""]) or "-"
        cust_rows.append({
            C_CUST: cname,
            C_STF: st_top,
            C_TOT: q_sum,
            "弥生確保": q_yy,
            "スマレジ確保": q_sm,
            "品番数": int(grp[C_SKU].nunique()),
            "明細件数": int(len(grp)),
            "最終受注日": last_dt,
        })
    cust_df = pd.DataFrame(cust_rows).sort_values(C_TOT, ascending=False).reset_index(drop=True)

    short_skus = int((sku_df[C_FREE] < 0).sum()) if not sku_df.empty else 0
    insights = [
        f"**確保在庫サマリー**：**{n_skus:,}品番 / {n_rows:,}明細**（合計 **{tot_qty:,}個**：弥生 {yy_qty:,}個[{yy_cnt}件] ＋ スマレジ {sm_qty:,}個[{sm_cnt}件]）。"
    ]
    if not sku_df.empty:
        t1 = sku_df.iloc[0]
        t1_sku = str(t1[C_SKU])
        t1_nm = str(t1[C_NAME])
        t1_tot = int(t1[C_TOT])
        t1_av = int(t1[C_AVAIL])
        t1_fr = int(t1[C_FREE])
        insights.append(
            f"**最大確保品番**：**`{t1_sku}` {t1_nm}** が **{t1_tot:,}個**（ロジ出荷可能 {t1_av:,}個 ／ 確保後フリー {t1_fr:+,}個）。"
        )
    if short_skus > 0:
        insights.append(f"**注意**：確保後フリー在庫がマイナスになっている品番が **{short_skus:,}品番** あります。")

    det_cols = [C_SRC, C_ODT, C_ONO, C_CUST, C_STF, C_SKU, C_NAME, C_QTY, C_WH, C_DUE, C_NOTE]
    det_disp = det_df[[c for c in det_cols if c in det_df.columns]].copy()

    return {
        "title": "確保在庫一覧",
        "pptx_title": f"確保在庫レポート（{hdr_lbl[:20]}）",
        "summary_md": f"### 🔒 確保在庫一覧（対象：{hdr_lbl} ／ **{n_skus:,} 品番 ・ {tot_qty:,} 個**）",
        "metrics": [
            {"label": "確保在庫 合計", "value": f"{tot_qty:,} 個", "sub": f"弥生 {yy_qty:,} ／ スマレジ {sm_qty:,}"},
            {"label": "確保品番数", "value": f"{n_skus:,} 品番", "sub": f"確保後フリー<0：{short_skus:,}品番"},
            {"label": "確保明細件数", "value": f"{n_rows:,} 件", "sub": f"弥生 {yy_cnt:,} ／ スマレジ {sm_cnt:,}"},
            {"label": "対象得意先数", "value": f"{n_custs:,} 社", "sub": hdr_lbl},
        ],
        "insights": insights,
        "summary_rows": [
            ("対象", hdr_lbl),
            ("確保品番数", n_skus),
            ("確保在庫合計", tot_qty),
            ("弥生確保合計", yy_qty),
            ("スマレジ確保合計", sm_qty),
        ],
        "df": sku_df,
        "tabs": [
            (f"🔒 品番別 確保在庫（{len(sku_df)}品番）", sku_df),
            (f"📋 確保明細一覧（{len(det_disp)}件）", det_disp),
            (f"🏢 得意先別 確保集計（{len(cust_df)}社）", cust_df),
        ],
        "notebook_md": f"# 確保在庫一覧（{hdr_lbl}）\n\n{_df_to_simple_md(sku_df, max_rows=50)}\n\n## 確保明細\n\n{_df_to_simple_md(det_disp, max_rows=80)}",
        "next_actions": [
            ("⚡ スマレジの確保在庫だけ見る", "スマレジの確保在庫を出して"),
            ("🔒 弥生の確保在庫だけ見る", "弥生の確保在庫を出して"),
            ("🏭 確保割れ・要発注アラート", "確保割れ・要発注アラート一覧"),
        ],
    }

