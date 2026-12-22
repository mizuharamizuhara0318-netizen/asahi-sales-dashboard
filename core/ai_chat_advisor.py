# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント：自由相談・原因診断・営業メール自動作成エンジン
- 完全無料・社外送信ゼロ・純粋関数設計（Streamlit非依存・ダミーテスト可能）
- 対象：
  1. 原因診断＆対策相談（売上減少・不振の真因を「数量要因 vs 単価要因」「離脱品番／減少得意先」に自動分解＋挽回策3選）
  2. 営業メール自動作成（提案メール／リピートフォローメール／値上げ案内メールを実データから生成・原価/粗利/他社名完全除外）
  3. オープン営業相談（「今月なにを売ればいい？」「どこに営業？」「粗利を上げるには？」「在庫過多は？」等を横断分析）
  4. チャット吹き出し用フォーマッタ（全18既存エンジンの結果もLINE/ChatGPT風に自然な会話文＋クイック返信チップへ整形）
"""
import re
import unicodedata

import pandas as pd

from views.ai_query_parser import _norm_search_text


def _safe_int(val, default=0):
    try:
        if val is None or pd.isna(val):
            return default
        return int(round(float(val)))
    except Exception:
        return default


def _safe_float(val, default=0.0):
    try:
        if val is None or pd.isna(val):
            return default
        return float(val)
    except Exception:
        return default


def _filter_df_period(df, s_ym, e_ym, *, exclude_smilekids=False, staff_filter=""):
    if df is None or df.empty or "年月" not in df.columns:
        return pd.DataFrame()
    ym_s = df["年月"].astype(str)
    mask = (ym_s >= str(s_ym)) & (ym_s <= str(e_ym))
    if exclude_smilekids and "得意先名" in df.columns:
        mask &= ~df["得意先名"].astype(str).str.contains("スマイルキッズ", na=False)
    if staff_filter and "担当者" in df.columns:
        mask &= df["担当者"].astype(str).str.contains(re.escape(str(staff_filter)), na=False)
    return df.loc[mask].copy()


def _filter_df_products(df, exact_skus=None, prefix_skus=None, product_keywords=None):
    if df is None or df.empty:
        return pd.DataFrame()
    exact_set = {str(s).strip().upper() for s in (exact_skus or []) if str(s).strip()}
    pref_set = set()
    for _, hits in (prefix_skus or []):
        for h in (hits or []):
            if str(h).strip():
                pref_set.add(str(h).strip().upper())
    sku_targets = exact_set | pref_set

    mask = pd.Series(True, index=df.index)
    if sku_targets and "商品コード" in df.columns:
        mask &= df["商品コード"].astype(str).str.strip().str.upper().isin(sku_targets)
    if product_keywords and "商品名" in df.columns and not sku_targets:
        pn = df["商品名"].fillna("").astype(str).map(_norm_search_text)
        for cl in product_keywords:
            if isinstance(cl, tuple):
                norms = [_norm_search_text(x) for x in cl if _norm_search_text(x)]
                if norms:
                    sub_m = pd.Series(False, index=df.index)
                    for n in norms:
                        sub_m |= pn.str.contains(re.escape(n), na=False)
                    mask &= sub_m
            else:
                cn = _norm_search_text(cl)
                if cn:
                    mask &= pn.str.contains(re.escape(cn), na=False)
    return df.loc[mask].copy()


def _decompose_qty_and_price_effect(cur_qty, cur_sales, ly_qty, ly_sales):
    """
    前年比売上差を「数量要因」と「単価要因」に分解する純粋関数。
      売上差 = (cur_sales - ly_sales)
      数量要因 = (cur_qty - ly_qty) * ly_unit_price
      単価要因 = cur_qty * (cur_unit_price - ly_unit_price)
    """
    diff_sales = int(round(cur_sales - ly_sales))
    if ly_qty <= 0 or cur_qty <= 0:
        return diff_sales, diff_sales, 0
    ly_up = float(ly_sales) / float(ly_qty)
    cur_up = float(cur_sales) / float(cur_qty)
    qty_eff = int(round((cur_qty - ly_qty) * ly_up))
    price_eff = int(round(cur_qty * (cur_up - ly_up)))
    return diff_sales, qty_eff, price_eff


def _pick_unintroduced_top_skus(
    df_cur_all,
    already_skus,
    *,
    logi_inv_map=None,
    jan_title_dict=None,
    limit=5,
):
    """対象得意先が未導入で、社内でよく売れていて在庫もあるおすすめ品番を抽出"""
    if df_cur_all is None or df_cur_all.empty or "商品コード" not in df_cur_all.columns:
        return []
    sub = df_cur_all[~df_cur_all["商品コード"].astype(str).isin(set(already_skus or ()))]
    if sub.empty:
        return []
    agg = (
        sub.groupby("商品コード", as_index=False)
        .agg(
            商品名=("商品名", "first") if "商品名" in sub.columns else ("商品コード", "first"),
            数量=("数量", "sum"),
            金額=("金額", "sum"),
        )
        .sort_values("金額", ascending=False)
    )
    out = []
    inv_map = logi_inv_map or {}
    t_map = jan_title_dict or {}
    for _, r in agg.head(30).iterrows():
        sk = str(r["商品コード"]).strip()
        if not sk:
            continue
        inv_i = inv_map.get(sk) or {}
        good_q = _safe_int(inv_i.get("good_qty", inv_i.get("free_stock", 0)))
        if inv_map and good_q <= 0:
            continue
        nm = str(t_map.get(sk) or r.get("商品名") or sk).strip()
        out.append({
            "商品コード": sk,
            "商品名": nm,
            "社内売れ数": _safe_int(r["数量"]),
            "社内販売金額": _safe_int(r["金額"]),
            "現在庫": good_q,
        })
        if len(out) >= limit:
            break
    return out


def execute_cause_diagnosis_query(
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    customers=None,
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    staff_filter="",
    logi_inv_map=None,
    jan_title_dict=None,
    exclude_smilekids=False,
):
    """
    「〇〇社の売上が落ちてる理由と対策を教えて」「今月売上が悪い原因は？」「ABO-2830Aが売れてない理由は？」
    に対して、売上・数量・単価要因分解＋減少要因TOP＋具体的な挽回アクション3選を返す純粋関数。
    """
    custs = [str(c).strip() for c in (customers or []) if str(c).strip()]
    has_prod = bool(exact_skus or prefix_skus or product_keywords)

    cur_all = _filter_df_period(df, s_ym, e_ym, exclude_smilekids=exclude_smilekids, staff_filter=staff_filter)
    ly_all = _filter_df_period(df, ly_s_ym, ly_e_ym, exclude_smilekids=exclude_smilekids, staff_filter=staff_filter)

    cur_sub = cur_all
    ly_sub = ly_all
    scope_kind = "company"
    scope_label = f"{staff_filter}担当" if staff_filter else "全社"

    if custs and "得意先名" in cur_all.columns:
        scope_kind = "customer"
        scope_label = custs[0] if len(custs) == 1 else f"{custs[0]} ほか{len(custs)-1}拠点"
        cur_sub = cur_sub[cur_sub["得意先名"].astype(str).isin(custs)]
        ly_sub = ly_sub[ly_sub["得意先名"].astype(str).isin(custs)]
    if has_prod:
        scope_kind = "product" if not custs else "customer_product"
        p_lbl = ", ".join((exact_skus or [])[:3]) or "/".join(
            ("/".join(k[:2]) if isinstance(k, tuple) else str(k)) for k in (product_keywords or [])[:2]
        )
        scope_label = f"{scope_label} × {p_lbl}" if custs else (p_lbl or "対象商品")
        cur_sub = _filter_df_products(cur_sub, exact_skus=exact_skus, prefix_skus=prefix_skus, product_keywords=product_keywords)
        ly_sub = _filter_df_products(ly_sub, exact_skus=exact_skus, prefix_skus=prefix_skus, product_keywords=product_keywords)

    cur_sales = _safe_int(cur_sub["金額"].sum()) if (not cur_sub.empty and "金額" in cur_sub.columns) else 0
    ly_sales = _safe_int(ly_sub["金額"].sum()) if (not ly_sub.empty and "金額" in ly_sub.columns) else 0
    cur_qty = _safe_int(cur_sub["数量"].sum()) if (not cur_sub.empty and "数量" in cur_sub.columns) else 0
    ly_qty = _safe_int(ly_sub["数量"].sum()) if (not ly_sub.empty and "数量" in ly_sub.columns) else 0
    cur_prof = _safe_int(cur_sub["粗利額"].sum()) if (not cur_sub.empty and "粗利額" in cur_sub.columns) else 0

    diff_sales, qty_eff, price_eff = _decompose_qty_and_price_effect(cur_qty, cur_sales, ly_qty, ly_sales)
    yoy_pct = (cur_sales / ly_sales * 100.0) if ly_sales > 0 else 0.0
    mgn_pct = (cur_prof / cur_sales * 100.0) if cur_sales > 0 else 0.0

    # 商品別・得意先別の増減テーブルを構築
    def _build_diff_table(group_col, name_col=None):
        if group_col not in cur_sub.columns and group_col not in ly_sub.columns:
            return pd.DataFrame()
        c_g = (
            cur_sub.groupby(group_col, as_index=False).agg(当期数量=("数量", "sum"), 当期金額=("金額", "sum"))
            if not cur_sub.empty else pd.DataFrame(columns=[group_col, "当期数量", "当期金額"])
        )
        l_g = (
            ly_sub.groupby(group_col, as_index=False).agg(前年数量=("数量", "sum"), 前年金額=("金額", "sum"))
            if not ly_sub.empty else pd.DataFrame(columns=[group_col, "前年数量", "前年金額"])
        )
        m = pd.merge(c_g, l_g, on=group_col, how="outer").fillna(0)
        if m.empty:
            return m
        for nc in ("当期数量", "当期金額", "前年数量", "前年金額"):
            m[nc] = m[nc].round().astype(int)
        m["増減額"] = m["当期金額"] - m["前年金額"]
        m["増減数"] = m["当期数量"] - m["前年数量"]
        m["状態"] = m.apply(
            lambda r: "🚨 離脱(今年ゼロ)" if (r["前年金額"] > 0 and r["当期金額"] == 0)
            else ("📉 大幅減少" if r["増減額"] < 0 else ("📈 伸長" if r["増減額"] > 0 else "横ばい")),
            axis=1,
        )
        if name_col:
            nm_map = {}
            for src_df in (cur_sub, ly_sub):
                if not src_df.empty and group_col in src_df.columns and name_col in src_df.columns:
                    for k, v in src_df.dropna(subset=[group_col, name_col]).drop_duplicates(group_col)[[group_col, name_col]].values:
                        nm_map.setdefault(str(k), str(v))
            if jan_title_dict and group_col == "商品コード":
                for k, v in jan_title_dict.items():
                    if v:
                        nm_map[str(k)] = str(v)
            m.insert(1, name_col, m[group_col].astype(str).map(lambda x: nm_map.get(x, x)))
        return m.sort_values("増減額", ascending=True).reset_index(drop=True)

    prod_diff_df = _build_diff_table("商品コード", name_col="商品名")
    cust_diff_df = _build_diff_table("得意先名") if scope_kind != "customer" else pd.DataFrame()

    # 下落要因と挽回策の自然文を組み立て
    insights = []
    chat_lines = [f"### 🔍 {scope_label}の売上要因診断 ＆ 挽回アクション（{period_label}）"]
    if ly_sales > 0:
        sign_s = "+" if diff_sales >= 0 else ""
        chat_lines.append(
            f"**【結論】** 売上は **¥{cur_sales:,}**（前年 ¥{ly_sales:,} 対比 **{sign_s}¥{diff_sales:,} / 前年比 {yoy_pct:.1f}%**）です。"
        )
        if diff_sales < 0:
            main_driver = "出荷数量の減少" if abs(qty_eff) >= abs(price_eff) else "平均単価の下落"
            driver_txt = (
                f"下落の主因は **{main_driver}** です"
                f"（数量要因: **{qty_eff:+,}円** ／ 単価要因: **{price_eff:+,}円**）。"
            )
            chat_lines.append(driver_txt)
            insights.append(f"要因分解：{driver_txt}")
        else:
            chat_lines.append(
                f"全体としては前年を上回っています（数量要因: **{qty_eff:+,}円** ／ 単価要因: **{price_eff:+,}円**）。"
            )
    else:
        chat_lines.append(f"**【結論】** {period_label}の売上は **¥{cur_sales:,}**（{cur_qty:,}個）です（前年同期の実績なし）。")

    down_prods = prod_diff_df[prod_diff_df["増減額"] < 0].head(5) if not prod_diff_df.empty else pd.DataFrame()
    down_custs = cust_diff_df[cust_diff_df["増減額"] < 0].head(5) if not cust_diff_df.empty else pd.DataFrame()
    up_prods = prod_diff_df[prod_diff_df["増減額"] > 0].sort_values("増減額", ascending=False).head(3) if not prod_diff_df.empty else pd.DataFrame()

    if not down_prods.empty:
        chat_lines.append("\n**📉 落ち込みが大きい商品 TOP3**")
        for i, (_, r) in enumerate(down_prods.head(3).iterrows(), 1):
            st_tag = "【今年注文ゼロ】" if int(r["当期金額"]) == 0 else ""
            ln = f"{i}. **`{r['商品コード']}`** {str(r.get('商品名', ''))[:24]}：{int(r['増減額']):+,}円（{int(r['前年数量']):,}個 → {int(r['当期数量']):,}個）{st_tag}"
            chat_lines.append(f"- {ln}")
            if i <= 2:
                insights.append(f"減少商品{i}位：{ln}")

    if not down_custs.empty:
        chat_lines.append("\n**🏢 落ち込みが大きい得意先 TOP3**")
        for i, (_, r) in enumerate(down_custs.head(3).iterrows(), 1):
            st_tag = "【今年注文ゼロ】" if int(r["当期金額"]) == 0 else ""
            ln = f"{i}. **{r['得意先名']}**：{int(r['増減額']):+,}円（前年 ¥{int(r['前年金額']):,} → 当期 ¥{int(r['当期金額']):,}）{st_tag}"
            chat_lines.append(f"- {ln}")
            if i <= 2:
                insights.append(f"減少得意先{i}位：{ln}")

    # 挽回アクション3選
    already_skus = set(cur_sub["商品コード"].astype(str).unique()) if (not cur_sub.empty and "商品コード" in cur_sub.columns) else set()
    rec_unintro = _pick_unintroduced_top_skus(cur_all, already_skus, logi_inv_map=logi_inv_map, jan_title_dict=jan_title_dict, limit=3)

    actions = []
    if not down_prods.empty:
        top_dp = down_prods.iloc[0]
        actions.append(
            f"**① 離脱・減少品番の即フォロー**：最優先は **`{top_dp['商品コード']}`**（{int(top_dp['増減額']):+,}円減）。「在庫・現行条件のご案内」で再稼働を確認する。"
        )
    if not down_custs.empty:
        top_dc = down_custs.iloc[0]
        actions.append(
            f"**② 優先訪問・架電先**：**{top_dc['得意先名']}**（{int(top_dc['増減額']):+,}円減）へ連絡し、欠品・競合切替・棚落ちの有無を確認する。"
        )
    if rec_unintro and scope_kind in ("customer", "customer_product"):
        rec_lbls = " / ".join(f"`{x['商品コード']}`({x['商品名'][:14]})" for x in rec_unintro[:3])
        actions.append(
            f"**③ 未導入の即納売れ筋を差し込み提案**：他社で好調かつ在庫ありの {rec_lbls} をセット提案して減少分をカバーする。"
        )
    elif not up_prods.empty:
        u0 = up_prods.iloc[0]
        actions.append(
            f"**③ 伸びている商品の横展開**：好調な **`{u0['商品コード']}`**（{int(u0['増減額']):+,}円増）を軸に、関連アイテムのまとめ見積を提案する。"
        )
    if price_eff < -50000:
        actions.append(
            f"**④ 単価下落の歯止め**：単価要因だけで **{price_eff:+,}円** 目減りしているため、次回商談でロット条件・ランク価格の見直しを検討する。"
        )

    if actions:
        chat_lines.append("\n**🎯 今すぐ打つべき挽回アクション**")
        for a in actions[:3]:
            chat_lines.append(f"- {a}")
            insights.append(a)

    # タブ・上位リスト構築
    tabs = []
    if not prod_diff_df.empty:
        tabs.append((f"📉 商品別の増減要因（{len(prod_diff_df)}品番）", prod_diff_df))
    if not cust_diff_df.empty:
        tabs.append((f"🏢 得意先別の増減要因（{len(cust_diff_df)}社）", cust_diff_df))
    if rec_unintro:
        tabs.append((f"💡 挽回用・未導入おすすめ（{len(rec_unintro)}品番）", pd.DataFrame(rec_unintro)))

    top_skus = (
        down_prods["商品コード"].astype(str).tolist()[:5]
        if not down_prods.empty
        else ([x["商品コード"] for x in rec_unintro] if rec_unintro else [])
    )
    top_custs = custs if custs else (down_custs["得意先名"].astype(str).tolist()[:5] if not down_custs.empty else [])

    primary_df = prod_diff_df if not prod_diff_df.empty else cust_diff_df
    kpis = [
        {"label": f"当期売上（{period_label}）", "value": f"¥{cur_sales:,}", "sub": f"前年比 {yoy_pct:.1f}%" if ly_sales > 0 else "前年実績なし", "color": "#dc2626" if diff_sales < 0 else "#16a34a"},
        {"label": "前年差額", "value": f"{diff_sales:+,}円", "sub": f"数量 {qty_eff:+,} / 単価 {price_eff:+,}", "color": "#dc2626" if diff_sales < 0 else "#16a34a"},
        {"label": "当期数量", "value": f"{cur_qty:,} 個", "sub": f"前年 {ly_qty:,} 個 ({cur_qty - ly_qty:+,})", "color": "#2563eb"},
        {"label": "当期粗利率", "value": f"{mgn_pct:.1f}%", "sub": f"粗利額 ¥{cur_prof:,}", "color": "#0f766e"},
    ]

    quick_replies = []
    if top_custs:
        quick_replies.append((f"✉️ {top_custs[0][:10]}向けフォロー・提案メールを作成", f"{top_custs[0]}におすすめの提案メールを作って", True))
    if top_skus:
        quick_replies.append((f"🏭 {top_skus[0]} の在庫を確認", f"{top_skus[0]} の在庫ある？", True))
    if top_custs:
        quick_replies.append((f"🏷️ {top_custs[0][:10]} の現行単価を確認", f"{top_custs[0]} の単価いくら？", True))

    return {
        "title": f"原因診断_{scope_label}",
        "kpis": kpis,
        "insights": insights,
        "summary_md": "\n".join(chat_lines),
        "chat_reply_md": "\n".join(chat_lines),
        "df": primary_df,
        "tabs": tabs,
        "top_customers": top_custs,
        "top_skus": top_skus,
        "quick_replies": quick_replies,
        "draft_text": "",
        "notebook_md": "\n".join(chat_lines),
    }


def execute_sales_mail_draft_query(
    query,
    df,
    s_ym,
    e_ym,
    *,
    customers=None,
    exact_skus=None,
    prefix_skus=None,
    product_keywords=None,
    staff_name="",
    logi_inv_map=None,
    jan_title_dict=None,
    jan_master_dict=None,
    member_cust_sku_map=None,
    member_default_min_map=None,
    norm_comp_fn=None,
):
    """
    「〇〇社におすすめの提案メールを作って」「フォローメール書いて」「値上げ案内メールを作って」
    に対して、実データ（未導入売れ筋・在庫即納・JAN・登録単価）を織り込んだ社外安全メールを自動生成する純粋関数。
    ※原価・粗利額・粗利率・他社名は絶対に本文へ入れない！
    """
    q = unicodedata.normalize("NFKC", str(query or ""))
    cust_name = (customers or [""])[0] if customers else ""
    disp_cust = cust_name or "〇〇株式会社"
    sender = str(staff_name or "営業担当").strip()

    if any(k in q for k in ("値上げ", "価格改定", "単価改定", "改定案内")):
        mail_kind = "price_revision"
        kind_lbl = "価格改定のご案内メール"
    elif any(k in q for k in ("フォロー", "ご無沙汰", "挽回", "リピート", "お礼")):
        mail_kind = "followup"
        kind_lbl = "フォロー・再稼働ご提案メール"
    else:
        mail_kind = "proposal"
        kind_lbl = "おすすめ商品ご提案メール"

    cur_all = _filter_df_period(df, s_ym, e_ym, exclude_smilekids=True)
    target_rows = []
    inv_map = logi_inv_map or {}
    t_map = jan_title_dict or {}
    j_map = jan_master_dict or {}
    lot_map = member_cust_sku_map or {}
    min_map = member_default_min_map or {}

    def _lookup_unit_price(comp, sk):
        if comp and lot_map:
            p = _safe_int(lot_map.get((comp, sk), 0))
            if p > 0:
                return p
            if norm_comp_fn:
                p = _safe_int(lot_map.get((norm_comp_fn(comp), sk), 0))
                if p > 0:
                    return p
        return _safe_int(min_map.get(sk, 0))

    picked_skus = list(exact_skus or [])
    for _, hits in (prefix_skus or []):
        for h in (hits or []):
            if h not in picked_skus:
                picked_skus.append(h)

    if not picked_skus and product_keywords and not cur_all.empty:
        sub_p = _filter_df_products(cur_all, product_keywords=product_keywords)
        if not sub_p.empty and "商品コード" in sub_p.columns:
            picked_skus = (
                sub_p.groupby("商品コード")["金額"].sum().sort_values(ascending=False).head(5).index.astype(str).tolist()
            )

    if not picked_skus:
        already = set()
        if cust_name and not cur_all.empty and "得意先名" in cur_all.columns and "商品コード" in cur_all.columns:
            already = set(cur_all.loc[cur_all["得意先名"].astype(str) == cust_name, "商品コード"].astype(str).unique())
        unintro = _pick_unintroduced_top_skus(cur_all, already, logi_inv_map=inv_map, jan_title_dict=t_map, limit=3)
        picked_skus = [x["商品コード"] for x in unintro]

    for sk in picked_skus[:5]:
        nm = str(t_map.get(sk) or sk).strip()
        jan = re.sub(r"\.0+$", "", str(j_map.get(sk, "") or "").strip())
        inv_i = inv_map.get(sk) or {}
        good_q = _safe_int(inv_i.get("good_qty", inv_i.get("free_stock", 0)))
        up = _lookup_unit_price(cust_name, sk)
        target_rows.append({
            "商品コード": sk,
            "商品名": nm,
            "JANコード": jan or "-",
            "ご案内単価": f"¥{up:,}" if up > 0 else "別途お見積",
            "在庫状況": "即納可" if good_q > 0 else "納期確認中",
        })

    # メール本文組み立て（原価・粗利・他社名は一切記載しない）
    item_lines = []
    for i, r in enumerate(target_rows, 1):
        jan_part = f" / JAN: {r['JANコード']}" if r["JANコード"] != "-" else ""
        price_part = f" / 参考卸単価: {r['ご案内単価']}（税抜）" if r["ご案内単価"] != "別途お見積" else ""
        stock_part = "【即納可】" if r["在庫状況"] == "即納可" else ""
        item_lines.append(f"  {i}. {r['商品名']}（品番: {r['商品コード']}{jan_part}）{price_part} {stock_part}".rstrip())
    items_block = "\n".join(item_lines) if item_lines else "  ・貴社向け厳選おすすめ商品（詳細資料を添付いたします）"

    if mail_kind == "price_revision":
        subject = f"【ご案内】一部商品の価格改定につきまして（スマイルキッズ株式会社）"
        body = (
            f"件名：{subject}\n\n"
            f"{disp_cust}\n"
            f"ご担当者様\n\n"
            f"いつも大変お世話になっております。\n"
            f"スマイルキッズ株式会社の{sender}でございます。\n\n"
            f"平素は弊社商品をご愛顧いただき、誠にありがとうございます。\n"
            f"このたび原材料費および物流費の上昇に伴い、誠に心苦しい限りではございますが、\n"
            f"下記商品の卸価格を改定させていただく運びとなりました。\n\n"
            f"■ 対象商品のご案内\n"
            f"{items_block}\n\n"
            f"改定後単価の詳細および適用開始時期につきましては、別途お見積書にてご案内いたします。\n"
            f"ご不明点やロット条件のご相談等ございましたら、お気軽にお申し付けください。\n\n"
            f"今後とも変わらぬご愛顧のほど、何卒よろしくお願い申し上げます。\n\n"
            f"スマイルキッズ株式会社\n"
            f"担当：{sender}"
        )
    elif mail_kind == "followup":
        subject = f"【ご挨拶】売れ筋商品の在庫状況・ご提案のご案内（スマイルキッズ株式会社）"
        body = (
            f"件名：{subject}\n\n"
            f"{disp_cust}\n"
            f"ご担当者様\n\n"
            f"いつも大変お世話になっております。\n"
            f"スマイルキッズ株式会社の{sender}でございます。\n\n"
            f"その後、お取り扱いいただいております商品の販売状況はいかがでしょうか。\n"
            f"現在、直近で動きの良い定番・人気商品につきまして、即納体制が整っておりますのでご案内申し上げます。\n\n"
            f"■ ご案内商品\n"
            f"{items_block}\n\n"
            f"数量に応じた特別条件のご相談や、サンプル・正式なお見積書のご用意も可能です。\n"
            f"ぜひご検討のほど、よろしくお願いいたします。\n\n"
            f"スマイルキッズ株式会社\n"
            f"担当：{sender}"
        )
    else:
        subject = f"【新ご提案】おすすめ売れ筋商品のご案内（スマイルキッズ株式会社）"
        body = (
            f"件名：{subject}\n\n"
            f"{disp_cust}\n"
            f"ご担当者様\n\n"
            f"いつも大変お世話になっております。\n"
            f"スマイルキッズ株式会社の{sender}でございます。\n\n"
            f"現在、大変ご好評をいただいておりますおすすめ商品をピックアップいたしましたので、\n"
            f"ぜひ貴社の売場・お取り扱い商材としてご検討いただきたくご案内申し上げます。\n\n"
            f"■ おすすめ商品ラインナップ\n"
            f"{items_block}\n\n"
            f"商品画像・JAN入りのご提案資料や、ご希望数量でのお見積書もすぐにご用意いたします。\n"
            f"気になる品番がございましたら、お気軽にご返信ください。\n\n"
            f"引き続き何卒よろしくお願い申し上げます。\n\n"
            f"スマイルキッズ株式会社\n"
            f"担当：{sender}"
        )

    chat_reply = (
        f"### ✉️ {disp_cust} 向け「{kind_lbl}」を作成しました\n"
        f"- 社外提出用に **原価・粗利率・他社名は完全除外** しています。\n"
        f"- 対象商品 **{len(target_rows)}品番** の品番・JAN・在庫即納状況を自動で織り込みました（下の枠からそのままコピーできます）。"
    )
    df_out = pd.DataFrame(target_rows)
    quick_replies = []
    if picked_skus:
        quick_replies.append((f"🏭 {picked_skus[0]} の在庫詳細を確認", f"{picked_skus[0]} の在庫ある？", True))
    if cust_name:
        quick_replies.append((f"🔍 {cust_name[:10]} の売上要因診断", f"{cust_name} の売上が落ちてる理由と対策を教えて", True))

    return {
        "title": f"メール作成_{disp_cust}",
        "kpis": [
            {"label": "宛先", "value": disp_cust[:14], "sub": kind_lbl, "color": "#2563eb"},
            {"label": "掲載品番数", "value": f"{len(target_rows)} 品番", "sub": "社外安全フィルタ済", "color": "#16a34a"},
        ],
        "insights": [
            f"{disp_cust}向けに「{kind_lbl}」を自動生成しました（原価・粗利・他社名は完全除外済み）。",
            "下の「作成メール本文」をそのままコピーして送信できます。数量が決まれば上の「📝 この条件で見積作成」へ1クリック転送可能です。",
        ],
        "summary_md": chat_reply,
        "chat_reply_md": chat_reply,
        "df": df_out,
        "tabs": [(f"✉️ 掲載商品一覧（{len(target_rows)}品番）", df_out)] if not df_out.empty else [],
        "top_customers": [cust_name] if cust_name else [],
        "top_skus": picked_skus[:5],
        "quick_replies": quick_replies,
        "draft_text": body,
        "notebook_md": f"{chat_reply}\n\n```text\n{body}\n```",
    }


def execute_open_sales_consult_query(
    query,
    df,
    s_ym,
    e_ym,
    ly_s_ym,
    ly_e_ym,
    period_label,
    *,
    staff_filter="",
    logi_inv_map=None,
    jan_title_dict=None,
    exclude_smilekids=False,
):
    """
    「今月なにを売ればいい？」「どこに営業かければいい？」「粗利を上げるには？」「在庫が余ってる商品は？」
    などの自由な営業相談に対して、実データを横断分析して優先アクションTOP5を返す純粋関数。
    """
    q = unicodedata.normalize("NFKC", str(query or ""))
    cur_df = _filter_df_period(df, s_ym, e_ym, exclude_smilekids=exclude_smilekids, staff_filter=staff_filter)
    ly_df = _filter_df_period(df, ly_s_ym, ly_e_ym, exclude_smilekids=exclude_smilekids, staff_filter=staff_filter)
    inv_map = logi_inv_map or {}
    t_map = jan_title_dict or {}

    if any(k in q for k in ("粗利", "利益", "儲かる", "利益率")):
        topic = "profit"
        title = "粗利アップ作戦相談"
    elif any(k in q for k in ("在庫余", "在庫が余", "余ってる", "滞留", "処分", "動いてない在庫", "在庫過多")):
        topic = "excess_stock"
        title = "在庫消化・売り込み相談"
    elif any(k in q for k in ("どこに営業", "どの会社", "営業先", "訪問先", "架電先")):
        topic = "target_customers"
        title = "優先営業先のご提案"
    else:
        topic = "what_to_sell"
        title = "今すぐ売るべき重点商品相談"

    rows = []
    chat_lines = [f"### 🧭 {title}（{period_label}）"]
    top_skus = []
    top_custs = []

    if topic == "target_customers" and not ly_df.empty and "得意先名" in ly_df.columns:
        c_g = cur_df.groupby("得意先名", as_index=False)["金額"].sum().rename(columns={"金額": "当期売上"}) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "当期売上"])
        l_g = ly_df.groupby("得意先名", as_index=False)["金額"].sum().rename(columns={"金額": "前年売上"})
        m = pd.merge(c_g, l_g, on="得意先名", how="outer").fillna(0)
        m["増減額"] = (m["当期売上"] - m["前年売上"]).round().astype(int)
        m["当期売上"] = m["当期売上"].round().astype(int)
        m["前年売上"] = m["前年売上"].round().astype(int)
        m = m[m["前年売上"] >= 50000].sort_values("増減額", ascending=True).head(10).reset_index(drop=True)
        chat_lines.append("前年比で減少が大きく、**今すぐフォロー・提案を入れるべき優先得意先** をピックアップしました：")
        for i, (_, r) in enumerate(m.head(5).iterrows(), 1):
            chat_lines.append(f"- **{i}. {r['得意先名']}**：{int(r['増減額']):+,}円（前年 ¥{int(r['前年売上']):,} → 当期 ¥{int(r['当期売上']):,}）")
        out_df = m
        top_custs = m["得意先名"].astype(str).tolist()[:5]
    elif topic == "excess_stock" and inv_map:
        sales_by_sku = cur_df.groupby("商品コード")["数量"].sum().to_dict() if (not cur_df.empty and "商品コード" in cur_df.columns) else {}
        for sk, info in inv_map.items():
            gq = _safe_int((info or {}).get("good_qty", (info or {}).get("free_stock", 0)))
            sq = _safe_int(sales_by_sku.get(sk, 0))
            if gq >= 300:
                rows.append({
                    "商品コード": sk,
                    "商品名": str(t_map.get(sk) or (info or {}).get("name") or sk),
                    "現在良品在庫": gq,
                    "当期売数": sq,
                    "消化目安": "🚨 売り込み優先" if sq < gq * 0.2 else "在庫潤沢",
                })
        out_df = pd.DataFrame(rows).sort_values(["現在良品在庫", "当期売数"], ascending=[False, True]).head(15).reset_index(drop=True) if rows else pd.DataFrame()
        chat_lines.append("在庫が潤沢で **まとめ提案・特価企画で優先消化したい商品** を抽出しました：")
        for i, (_, r) in enumerate(out_df.head(5).iterrows(), 1):
            chat_lines.append(f"- **{i}. `{r['商品コード']}`** {str(r['商品名'])[:22]}：在庫 **{int(r['現在良品在庫']):,}個**（当期売数 {int(r['当期売数']):,}個）")
        top_skus = out_df["商品コード"].astype(str).tolist()[:5] if not out_df.empty else []
    else:
        if not cur_df.empty and "商品コード" in cur_df.columns:
            agg = cur_df.groupby("商品コード", as_index=False).agg(
                商品名=("商品名", "first") if "商品名" in cur_df.columns else ("商品コード", "first"),
                数量=("数量", "sum"),
                売上=("金額", "sum"),
                粗利額=("粗利額", "sum") if "粗利額" in cur_df.columns else ("金額", "sum"),
            )
            agg["粗利率%"] = (agg["粗利額"] / agg["売上"].where(agg["売上"] > 0, 1) * 100.0).round(1)
            agg["現在庫"] = agg["商品コード"].astype(str).map(lambda s: _safe_int((inv_map.get(s) or {}).get("good_qty", 0)))
            if topic == "profit":
                agg = agg[(agg["売上"] >= 30000) & (agg["粗利率%"] >= 35.0)].sort_values("粗利額", ascending=False).head(15)
                chat_lines.append("**粗利率35%以上 かつ 売上実績のある『稼ぎ頭』重点商品** です（これらを軸に提案すると粗利効率が上がります）：")
            else:
                if inv_map:
                    agg = agg[agg["現在庫"] > 0]
                agg = agg.sort_values("粗利額", ascending=False).head(15)
                chat_lines.append("**即納在庫があり、いま売れ筋＋粗利貢献が高い重点おすすめ商品** です：")
            out_df = agg.reset_index(drop=True)
            for i, (_, r) in enumerate(out_df.head(5).iterrows(), 1):
                chat_lines.append(
                    f"- **{i}. `{r['商品コード']}`** {str(r['商品名'])[:22]}：売上 ¥{int(r['売上']):,} ／ 粗利率 **{float(r['粗利率%']):.1f}%** ／ 在庫 {int(r['現在庫']):,}個"
                )
            top_skus = out_df["商品コード"].astype(str).tolist()[:5]
        else:
            out_df = pd.DataFrame()
            chat_lines.append("対象期間の売上データが見つかりませんでした。期間を変えてお試しください。")

    quick_replies = []
    if top_custs:
        quick_replies.append((f"🔍 {top_custs[0][:10]} の減少原因を詳しく", f"{top_custs[0]} の売上が落ちてる理由と対策を教えて", True))
        quick_replies.append((f"✉️ {top_custs[0][:10]} へフォローメール作成", f"{top_custs[0]} にフォローメールを作って", True))
    if top_skus:
        quick_replies.append((f"✉️ {top_skus[0]} のおすすめ提案メール作成", f"{top_skus[0]} のおすすめ提案メールを作って", True))
        quick_replies.append((f"🏭 {top_skus[0]} の在庫を確認", f"{top_skus[0]} の在庫ある？", True))

    return {
        "title": title,
        "kpis": [
            {"label": "抽出件数", "value": f"{len(out_df):,} 件", "sub": period_label, "color": "#2563eb"},
        ],
        "insights": [ln.lstrip("- ") for ln in chat_lines[1:5]],
        "summary_md": "\n".join(chat_lines),
        "chat_reply_md": "\n".join(chat_lines),
        "df": out_df,
        "tabs": [(f"🧭 {title}（{len(out_df)}件）", out_df)] if not out_df.empty else [],
        "top_customers": top_custs,
        "top_skus": top_skus,
        "quick_replies": quick_replies,
        "draft_text": "",
        "notebook_md": "\n".join(chat_lines),
    }


def format_result_for_chat_bubble(query, parsed, result):
    """既存の全エンジンの result 辞書を ChatGPT/LINE 風の吹き出し本文＋クイック返信チップへ整形する純粋関数"""
    res = result or {}
    if res.get("chat_reply_md"):
        reply_md = str(res["chat_reply_md"])
    else:
        title = str(res.get("title") or "分析結果")
        parts = [f"**📊 {title}**"]
        kpis = res.get("kpis") or []
        if kpis:
            kpi_line = " ｜ ".join(
                f"{k.get('label', '')}: **{k.get('value', '')}**"
                for k in kpis[:4] if isinstance(k, dict) and k.get("value")
            )
            if kpi_line:
                parts.append(kpi_line)
        insights = res.get("insights") or []
        if insights:
            for ins in insights[:4]:
                parts.append(f"- {ins}")
        elif res.get("summary_md"):
            parts.append(str(res["summary_md"])[:900])
        else:
            df_r = res.get("df")
            if isinstance(df_r, pd.DataFrame) and not df_r.empty:
                parts.append(f"該当データ **{len(df_r):,}件** を抽出しました（下の表をご確認ください）。")
            else:
                parts.append("条件に一致するデータが見つかりませんでした。別のキーワード・品番・JANコードでもお試しください。")
        reply_md = "\n\n".join(parts)

    chips = list(res.get("quick_replies") or [])
    if not chips:
        p = parsed or {}
        top_c1 = (res.get("top_customers") or (p.get("customers") or [None]))[0]
        top_s1 = (res.get("top_skus") or (p.get("exact_skus") or [None]))[0]
        if top_c1:
            sc = str(top_c1).replace("株式会社", "㈱")[:10]
            chips.append((f"🔍 {sc} の落ちてる理由と対策", f"{top_c1} の売上が落ちてる理由と対策を教えて", True))
            chips.append((f"✉️ {sc} 向け提案メール作成", f"{top_c1} におすすめの提案メールを作って", True))
        if top_s1:
            chips.append((f"🏭 {top_s1} の在庫ある？", f"{top_s1} の在庫ある？", True))
            if not top_c1:
                chips.append((f"🔍 {top_s1} の要因診断", f"{top_s1} の売上が落ちてる理由と対策を教えて", True))
        if not chips:
            chips.append(("🧭 今月なにを売ればいい？", "今月なにを売ればいい？", True))
            chips.append(("🏢 どこに営業かければいい？", "どこに営業かければいい？", True))

    return reply_md, chips[:4]
