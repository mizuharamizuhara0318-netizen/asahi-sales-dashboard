# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント（完全無料・APIキー不要・社外送信ゼロ）
営業スタッフが日本語で指示するだけで、売上30万行・社別登録価格・在庫マスタから
100%正確な確定集計・Excel・値上げ案内下書き・Gemini/NotebookLM用Markdownを即座に生成する。
"""
from datetime import datetime
import io
import re
import unicodedata

import pandas as pd
import streamlit as st

from core.normalizers import (
    _exclude_smilekids_cust,
    _now_jst_safe,
    clean_code_str,
    clean_num,
    normalize_target_staff_name,
)
from exports.excel_export import generate_excel_bytes


AI_ASSISTANT_VIEW_NAME = "🤖 AI営業アシスタント（チャット抽出）"


def _norm_text_for_match(text):
    """検索・会社名照合用の正規化（NFKC・小文字・法人格/空白除去）"""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    s = re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】]+', '', s)
    return s


def _strip_corp_suffix(norm_s):
    """法人格を除いたコア社名（例: 株式会社テスト商事 -> テスト商事）"""
    s = norm_s
    for w in ("株式会社", "有限会社", "合同会社", "合資会社", "合名会社", "一般社団法人", "公益社団法人", "株", "有", "御中", "様"):
        s = s.replace(w, "")
    return s


def _shift_ym_years(ym_str, delta_years):
    if not ym_str or len(ym_str) < 7:
        return ym_str
    return f"{int(ym_str[:4]) + delta_years:04d}年{int(ym_str[5:7]):02d}月"


def _parse_period_from_query(query, valid_ym, latest_ym, fiscal_year, default_mode="fy"):
    """日本語クエリから (s_ym, e_ym, ly_s_ym, ly_e_ym, period_label) を抽出する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    v_ym = sorted([str(x).strip() for x in (valid_ym or []) if str(x).strip()])
    lat = latest_ym or (v_ym[-1] if v_ym else _now_jst_safe().strftime("%Y年%m月"))
    lat_y, lat_m = int(lat[:4]), int(lat[5:7])
    fy = int(fiscal_year) if fiscal_year else (lat_y if lat_m >= 7 else lat_y - 1)

    def _make_ret(s_ym, e_ym, label):
        return s_ym, e_ym, _shift_ym_years(s_ym, -1), _shift_ym_years(e_ym, -1), label

    # 1) 明示的な範囲: 2026年7月〜11月 / 2026年7月から2026年11月
    m_rng = re.search(
        r'(?:(20\d{2})\s*[年/\-])?\s*(1[0-2]|0?[1-9])\s*月?\s*[〜~\-から]+\s*(?:(20\d{2})\s*[年/\-])?\s*(1[0-2]|0?[1-9])\s*月',
        q,
    )
    if m_rng:
        y1 = int(m_rng.group(1)) if m_rng.group(1) else lat_y
        m1 = int(m_rng.group(2))
        y2 = int(m_rng.group(3)) if m_rng.group(3) else y1
        m2 = int(m_rng.group(4))
        if not m_rng.group(1) and m1 > lat_m and m2 <= lat_m:
            y1 = lat_y - 1
            y2 = lat_y
        s_ym = f"{y1:04d}年{m1:02d}月"
        e_ym = f"{y2:04d}年{m2:02d}月"
        if s_ym > e_ym:
            s_ym, e_ym = e_ym, s_ym
        return _make_ret(s_ym, e_ym, f"{s_ym}〜{e_ym}")

    # 2) 明示的な単月: 2026年11月 / 2026/11
    m_ym = re.search(r'(20\d{2})\s*[年/\-]\s*(1[0-2]|0?[1-9])\s*月?', q)
    if m_ym:
        ym = f"{int(m_ym.group(1)):04d}年{int(m_ym.group(2)):02d}月"
        return _make_ret(ym, ym, f"{ym}（単月）")

    # 3) 明示的な年度/年: 2025年度 / 2025年
    m_fy = re.search(r'(20\d{2})\s*年度', q)
    if m_fy:
        yy = int(m_fy.group(1))
        return _make_ret(f"{yy:04d}年07月", f"{yy + 1:04d}年06月", f"{yy}年度（{yy}年07月〜{yy + 1}年06月）")
    m_yr = re.search(r'(20\d{2})\s*年(?!\s*\d)', q)
    if m_yr:
        yy = int(m_yr.group(1))
        return _make_ret(f"{yy:04d}年01月", f"{yy:04d}年12月", f"{yy}年（1〜12月）")

    # 4) 月のみ指定: 11月 / 9月度
    m_only = re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*月(?:度|分)?', q)
    if m_only:
        mm = int(m_only.group(1))
        yy = lat_y if mm <= lat_m else (lat_y - 1)
        ym = f"{yy:04d}年{mm:02d}月"
        return _make_ret(ym, ym, f"{ym}（単月）")

    # 5) 相対キーワード
    if any(k in q for k in ("今月", "当月", "最新月")):
        return _make_ret(lat, lat, f"{lat}（当月）")
    if any(k in q for k in ("先月", "前月")):
        if lat in v_ym and v_ym.index(lat) > 0:
            prev = v_ym[v_ym.index(lat) - 1]
        else:
            py, pm = (lat_y - 1, 12) if lat_m == 1 else (lat_y, lat_m - 1)
            prev = f"{py:04d}年{pm:02d}月"
        return _make_ret(prev, prev, f"{prev}（前月）")
    if any(k in q for k in ("昨年度", "前期", "昨年年度")):
        return _make_ret(f"{fy - 1:04d}年07月", f"{fy:04d}年06月", f"前期（{fy - 1}年07月〜{fy}年06月）")
    if any(k in q for k in ("昨年", "去年")):
        return _make_ret(f"{lat_y - 1:04d}年01月", f"{lat_y - 1:04d}年12月", f"昨年（{lat_y - 1}年1〜12月）")
    if any(k in q for k in ("今年度", "当期", "今期", "期首から")):
        return _make_ret(f"{fy:04d}年07月", lat, f"当期累計（{fy}年07月〜{lat}）")
    if any(k in q for k in ("直近1年", "過去1年", "1年間", "直近12ヶ月", "直近12か月")):
        if lat in v_ym:
            idx_l = v_ym.index(lat)
            s_ym = v_ym[max(0, idx_l - 11)]
        else:
            s_ym = _shift_ym_years(lat, -1)
        return _make_ret(s_ym, lat, f"直近12ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("直近3ヶ月", "直近3か月", "過去3ヶ月")):
        if lat in v_ym:
            idx_l = v_ym.index(lat)
            s_ym = v_ym[max(0, idx_l - 2)]
        else:
            s_ym = lat
        return _make_ret(s_ym, lat, f"直近3ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("全期間", "全データ", "通算", "これまで")):
        s_ym = v_ym[0] if v_ym else lat
        return _make_ret(s_ym, lat, f"全期間（{s_ym}〜{lat}）")

    # 6) デフォルト期間
    if default_mode == "month":
        return _make_ret(lat, lat, f"{lat}（当月）")
    if default_mode == "1y":
        if lat in v_ym:
            idx_l = v_ym.index(lat)
            s_ym = v_ym[max(0, idx_l - 11)]
        else:
            s_ym = _shift_ym_years(lat, -1)
        return _make_ret(s_ym, lat, f"直近12ヶ月（{s_ym}〜{lat}）")
    return _make_ret(f"{fy:04d}年07月", lat, f"当期累計（{fy}年07月〜{lat}）")


def _extract_skus_from_query(query, all_skus):
    """クエリ文から商品コード候補（完全一致／シリーズ前方一致）を抽出する純粋関数"""
    q_up = unicodedata.normalize("NFKC", str(query or "")).upper()
    sku_set = {str(s).strip().upper(): str(s).strip() for s in (all_skus or []) if str(s).strip()}
    # 英字2〜5文字 + ハイフン任意 + 数字1〜5桁 + 末尾英数字
    raw_tokens = re.findall(r'(?<![A-Z0-9])[A-Z]{2,5}[-_]?[0-9]{1,5}[A-Z0-9]{0,5}(?![A-Z0-9])', q_up)
    matched_exact = []
    matched_prefix = []
    seen = set()
    for tok in raw_tokens:
        # 2026 等や単なる日付表現は除外
        if re.match(r'^20\d{2}$', tok):
            continue
        if tok in sku_set and sku_set[tok] not in seen:
            matched_exact.append(sku_set[tok])
            seen.add(sku_set[tok])
        else:
            # ハイフン揺れ対応（例: ABO08 -> ABO-08）
            m_sp = re.match(r'^([A-Z]{2,5})([0-9].*)$', tok)
            alt_tok = f"{m_sp.group(1)}-{m_sp.group(2)}" if m_sp else tok
            if alt_tok in sku_set and sku_set[alt_tok] not in seen:
                matched_exact.append(sku_set[alt_tok])
                seen.add(sku_set[alt_tok])
            else:
                # シリーズ前方一致（例: ABO-08 -> ABO-08PK, ABO-08BL...）
                pref_hits = [orig for up_k, orig in sku_set.items() if up_k.startswith(tok) or up_k.startswith(alt_tok)]
                if pref_hits:
                    matched_prefix.append((alt_tok if alt_tok != tok and any(k.startswith(alt_tok) for k in sku_set) else tok, sorted(pref_hits)))
    return matched_exact, matched_prefix


def _extract_customers_from_query(query, all_customers):
    """クエリ文から取引先名候補を長さ優先・完全一致優先で抽出する純粋関数"""
    q_norm = _norm_text_for_match(query)
    if not q_norm:
        return []
    scored = []
    seen_orig = set()
    for orig in (all_customers or []):
        o_str = str(orig or "").strip()
        if not o_str or o_str in seen_orig:
            continue
        seen_orig.add(o_str)
        c_norm = _norm_text_for_match(o_str)
        c_core = _strip_corp_suffix(c_norm)
        if not c_core or len(c_core) < 2:
            continue
        if c_norm and c_norm in q_norm:
            scored.append((1000 + len(c_norm), o_str))
        elif c_core in q_norm:
            scored.append((500 + len(c_core), o_str))

    # クエリ内の「〇〇社」「〇〇の価格」「〇〇の売上」などの明示名詞から部分一致も補完
    if not scored:
        m_hints = re.findall(r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)(?:株式会社|会社|商事|電機|工業|社|様|御中|の(?:現状|価格|登録|売上|推移|前年|値上げ))', unicodedata.normalize("NFKC", str(query or "")))
        stop_words = {
            "商品", "全体", "今年度", "昨年度", "今月", "先月", "当月", "前月", "現状", "価格", "登録",
            "値上げ", "売上", "販売", "金額", "在庫", "確保", "担当", "自分", "会社", "得意先", "取引先", "前年", "直近",
        }
        for hint in m_hints:
            h_core = _strip_corp_suffix(_norm_text_for_match(hint))
            if len(h_core) < 2 or h_core in stop_words:
                continue
            for orig in seen_orig:
                c_core = _strip_corp_suffix(_norm_text_for_match(orig))
                if h_core in c_core:
                    scored.append((200 + len(h_core) - abs(len(c_core) - len(h_core)) * 0.1, orig))

    scored.sort(key=lambda x: (-x[0], x[1]))
    # 重複除去しつつ上位10社を返す
    out = []
    seen_out = set()
    for _, name in scored:
        if name not in seen_out:
            out.append(name)
            seen_out.add(name)
        if len(out) >= 10:
            break
    return out


def _extract_staff_from_query(query, all_staffs, active_bookmark_staff=""):
    q = unicodedata.normalize("NFKC", str(query or ""))
    if any(k in q for k in ("自分", "私", "マイ担当")) and active_bookmark_staff:
        return active_bookmark_staff
    for st_nm in sorted([str(s).strip() for s in (all_staffs or []) if str(s).strip()], key=len, reverse=True):
        if st_nm in q:
            return st_nm
    return ""


def _extract_raise_pct(query):
    """「10%値上げ」「15％アップ」「1.1倍」などがあれば値上げ率(%)を返す（未指定時は None）"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    m_pct = re.search(r'(\d+(?:\.\d+)?)\s*%', q)
    if m_pct:
        v = float(m_pct.group(1))
        if 0 < v <= 200:
            return v
    m_mul = re.search(r'(1\.\d+)\s*倍', q)
    if m_mul:
        v = round((float(m_mul.group(1)) - 1.0) * 100.0, 1)
        if v > 0:
            return v
    return None


def parse_sales_query(
    query,
    *,
    all_customers,
    all_skus,
    all_staffs,
    valid_ym,
    latest_ym,
    fiscal_year,
    active_bookmark_staff="",
    override_customer="",
    override_sku="",
):
    """営業スタッフの日本語指示を構造化コマンドへ変換する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or "")).strip()
    exact_skus, prefix_skus = _extract_skus_from_query(q, all_skus)
    if override_sku:
        exact_skus = [override_sku] + [s for s in exact_skus if s != override_sku]
    matched_customers = [override_customer] if override_customer else _extract_customers_from_query(q, all_customers)
    staff = _extract_staff_from_query(q, all_staffs, active_bookmark_staff=active_bookmark_staff)
    raise_pct = _extract_raise_pct(q)

    has_price_kw = any(k in q for k in ("値上げ", "価格", "単価", "下代", "ランク", "ロット", "登録データ", "価格表"))
    has_inv_kw = any(k in q for k in ("在庫", "確保", "発注", "欠品", "入荷", "フリー"))
    has_staff_kw = any(k in q for k in ("達成", "目標", "着地", "未出荷", "落ち", "ダウン", "伸び", "アップ"))
    has_prod_kw = any(k in q for k in ("商品", "品番", "機種", "SKU", "sku", "販売金額", "全体", "売れ"))

    # 意図の決定
    if has_price_kw and matched_customers:
        intent = "customer_price"
        def_p = "1y"
    elif has_inv_kw and (exact_skus or prefix_skus):
        intent = "inventory"
        def_p = "month"
    elif exact_skus or prefix_skus:
        intent = "product_sales"
        def_p = "fy"
    elif has_price_kw:
        intent = "customer_price"
        def_p = "1y"
    elif has_inv_kw:
        intent = "inventory"
        def_p = "month"
    elif matched_customers:
        intent = "customer_sales"
        def_p = "fy"
    elif staff or has_staff_kw:
        intent = "staff_summary"
        def_p = "month"
    elif has_prod_kw:
        intent = "company_overview"
        def_p = "fy"
    else:
        intent = "company_overview"
        def_p = "fy"

    s_ym, e_ym, ly_s_ym, ly_e_ym, period_label = _parse_period_from_query(
        q, valid_ym, latest_ym, fiscal_year, default_mode=def_p
    )
    return {
        "raw_query": q,
        "intent": intent,
        "exact_skus": exact_skus,
        "prefix_skus": prefix_skus,
        "customers": matched_customers,
        "staff": staff,
        "raise_pct": raise_pct,
        "s_ym": s_ym,
        "e_ym": e_ym,
        "ly_s_ym": ly_s_ym,
        "ly_e_ym": ly_e_ym,
        "period_label": period_label,
    }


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
):
    """指定会社の現状登録価格（ロット単価＋購入実績品目のランク単価）と直近売上を100%正確に抽出"""
    c_raw = str(cust_name or "").strip()
    c_nosp = re.sub(r'[\s\u3000\xa0]+', '', c_raw)
    c_norm = norm_comp_fn(c_raw) if norm_comp_fn else c_nosp
    key_cands = {k for k in (c_raw, c_nosp, c_norm) if k}

    # 1) 加盟店価格（ロット単価）登録品目を全件抽出
    lot_sku_prices = {}
    for (mc_k, sk_k), pr_v in (member_cust_sku_map or {}).items():
        if mc_k in key_cands and int(clean_num(pr_v)) > 0:
            lot_sku_prices[str(sk_k).strip()] = int(clean_num(pr_v))

    # 会社の加盟店ランク
    cust_rank = ""
    for ck in (c_raw, c_norm):
        if ck and ck in (est_cust_rank_map or {}):
            cust_rank = est_cust_rank_map[ck]
            break

    # 2) 対象期間の売上実績（その会社が実際に買った品番＆金額）
    sales_by_sku = {}
    qty_by_sku = {}
    name_from_df = {}
    if df is not None and not df.empty:
        c_scope = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym)]
        c_sub = c_scope[c_scope["得意先名"].map(lambda x: _norm_text_for_match(x) == _norm_text_for_match(c_raw))]
        if not c_sub.empty:
            grp = c_sub.groupby("商品コード", as_index=False).agg(
                商品名=("商品名", "last"),
                数量=("数量", "sum"),
                金額=("金額", "sum"),
            )
            for _, gr in grp.iterrows():
                sk = str(gr["商品コード"]).strip()
                sales_by_sku[sk] = int(gr["金額"])
                qty_by_sku[sk] = int(gr["数量"])
                name_from_df[sk] = str(gr["商品名"]).strip()

    # 対象SKUプール = ロット登録済みSKU ∪ 直近期間に売上のあるSKU
    all_target_skus = sorted(set(lot_sku_prices.keys()) | set(sales_by_sku.keys()))
    rows = []
    for sk in all_target_skus:
        lot_p = lot_sku_prices.get(sk, 0)
        rk_p = 0
        if cust_rank:
            rk_p = int((rank_price_master_map or {}).get((sk, cust_rank), 0) or 0)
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
        res_df = res_df.sort_values(by=["期間販売金額", "現状登録単価"], ascending=[False, False]).reset_index(drop=True)
        res_df.insert(0, "番号", range(1, len(res_df) + 1))

    tot_sales = int(res_df["期間販売金額"].sum()) if not res_df.empty else 0
    lot_cnt = len(lot_sku_prices)
    active_cnt = len(sales_by_sku)

    raise_note = f"（**+{raise_pct:g}% 値上げ試算付き**）" if raise_pct else ""
    summary_md = (
        f"### 🏷️ 【{c_raw}】の現状登録価格 ＆ 実績データ{raise_note}\n"
        f"- **個別ロット単価 登録品目数**：**{lot_cnt:,} 品目** ／ **加盟店ランク**：`{cust_rank or '未設定'}`\n"
        f"- **参照売上期間（{period_label}）**：稼働 **{active_cnt:,} 品目** ／ 合計売上 **¥{tot_sales:,}**\n"
        f"- **抽出合計**：**{len(res_df):,} 品目**（売上金額が大きい順に並べています）"
    )
    if raise_pct and not res_df.empty and "年間増収試算" in res_df.columns:
        inc_tot = int(res_df["年間増収試算"].sum())
        summary_md += f"\n- **+{raise_pct:g}% 改定時の増収インパクト試算**：**+¥{inc_tot:,}**（直近販売数ベース）"

    # 値上げ案内メール下書き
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
        f"## 登録価格・直近売上一覧\n"
        + _df_to_simple_md(res_df, max_rows=80)
    )
    return {
        "title": f"{c_raw}_現状登録価格一覧",
        "summary_md": summary_md,
        "df": res_df,
        "draft_text": draft_mail,
        "notebook_md": nb_md,
    }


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
    jan_title_dict=None,
    exclude_smilekids=False,
):
    """指定商品（完全一致またはシリーズ一括）の全体販売金額・月別推移・取引先別内訳を100%正確に抽出"""
    target_skus = list(exact_skus or [])
    series_labels = []
    for pref, hits in (prefix_skus or []):
        series_labels.append(f"{pref}*({len(hits)}品番)")
        for h in hits:
            if h not in target_skus:
                target_skus.append(h)

    label_sku = " / ".join(exact_skus + series_labels) if (exact_skus or series_labels) else "対象商品"
    base_df = _exclude_smilekids_cust(df) if (exclude_smilekids and df is not None and not df.empty) else df
    if base_df is None or base_df.empty or not target_skus:
        return {
            "title": f"{label_sku}_売上集計",
            "summary_md": f"⚠️ `{label_sku}` の売上データが見つかりませんでした。",
            "df": pd.DataFrame(),
            "draft_text": "",
            "notebook_md": "",
        }

    sku_set = set(target_skus)
    cur_df = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym) & (base_df["商品コード"].isin(sku_set))]
    ly_df = base_df[(base_df["年月"] >= ly_s_ym) & (base_df["年月"] <= ly_e_ym) & (base_df["商品コード"].isin(sku_set))]

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    n_cust = int(cur_df["得意先名"].nunique()) if not cur_df.empty else 0

    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else ("新規" if tot_amt > 0 else "-")

    # 取引先別内訳
    if not cur_df.empty:
        cust_df = cur_df.groupby(["得意先名", "担当者"], as_index=False).agg(
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
        ).sort_values("販売金額", ascending=False).reset_index(drop=True)
        cust_df["粗利率"] = cust_df.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        cust_df["構成比"] = cust_df["販売金額"].map(lambda x: f"{(x / tot_amt * 100):.1f}%" if tot_amt > 0 else "0.0%")
        cust_df.insert(0, "順位", range(1, len(cust_df) + 1))

        sku_breakdown = cur_df.groupby("商品コード", as_index=False).agg(
            商品名=("商品名", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique")
        ).sort_values("販売金額", ascending=False)
        m_trend = cur_df.groupby("年月", as_index=False).agg(数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum")).sort_values("年月")
    else:
        cust_df = pd.DataFrame()
        sku_breakdown = pd.DataFrame()
        m_trend = pd.DataFrame()

    first_name = (jan_title_dict or {}).get(target_skus[0], "")
    title_disp = f"{label_sku}（{first_name}）" if (len(target_skus) == 1 and first_name) else label_sku
    summary_md = (
        f"### 📦 【{title_disp}】の全体販売実績（{period_label}）\n"
        f"- **全体販売金額**：**¥{tot_amt:,}**（販売数量：**{tot_qty:,} 個** ／ 導入社数：**{n_cust:,} 社**）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）**\n"
        f"- **前年同期比**：**{yoy_s}**（前年 ¥{ly_amt:,} ／ 差額 {tot_amt - ly_amt:+,}円）"
    )
    nb_md = (
        f"# 商品別 確定売上レポート：{title_disp}（{period_label}）\n"
        f"- 全体販売金額: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 粗利: ¥{tot_prof:,}（{mgn_s}） / 前年比: {yoy_s}\n\n"
        f"## 品番内訳\n{_df_to_simple_md(sku_breakdown, max_rows=30)}\n\n"
        f"## 月別推移\n{_df_to_simple_md(m_trend, max_rows=24)}\n\n"
        f"## 取引先別内訳\n{_df_to_simple_md(cust_df, max_rows=50)}"
    )
    return {
        "title": f"{label_sku}_全体売上内訳",
        "summary_md": summary_md,
        "df": cust_df,
        "sub_df": sku_breakdown if len(sku_breakdown) > 1 else m_trend,
        "sub_title": "品番別内訳" if len(sku_breakdown) > 1 else "月別推移",
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_customer_sales_query(cust_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label, *, est_cust_rank_map=None, norm_comp_fn=None):
    """指定得意先の売上サマリー・前年比・購入商品内訳を100%正確に抽出"""
    c_raw = str(cust_name or "").strip()
    if df is None or df.empty:
        return {"title": f"{c_raw}_売上分析", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "draft_text": "", "notebook_md": ""}

    c_norm_t = _norm_text_for_match(c_raw)
    cur_df = df[(df["年月"] >= s_ym) & (df["年月"] <= e_ym) & (df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_norm_t))]
    ly_df = df[(df["年月"] >= ly_s_ym) & (df["年月"] <= ly_e_ym) & (df["得意先名"].map(lambda x: _norm_text_for_match(x) == c_norm_t))]

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_qty = int(cur_df["数量"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else ("新規" if tot_amt > 0 else "-")

    # 商品別の前年比比較
    cur_p = cur_df.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 当年数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    ly_p = ly_df.groupby("商品コード", as_index=False).agg(商品名_前年=("商品名", "last"), 前年数量=("数量", "sum"), 前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["商品コード", "商品名_前年", "前年数量", "前年売上"])
    prod_df = pd.merge(cur_p, ly_p, on="商品コード", how="outer").fillna(0)
    if not prod_df.empty:
        prod_df["商品名"] = prod_df.apply(lambda r: r["商品名"] if r["商品名"] not in (0, "0", "") else str(r.get("商品名_前年", r["商品コード"])), axis=1)
        for ci in ("当年数量", "当年売上", "当年粗利", "前年数量", "前年売上"):
            prod_df[ci] = prod_df[ci].astype(int)
        prod_df["増減額"] = prod_df["当年売上"] - prod_df["前年売上"]
        prod_df["前年比"] = prod_df.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        prod_df = prod_df.sort_values("当年売上", ascending=False).reset_index(drop=True)
        prod_df.insert(0, "順位", range(1, len(prod_df) + 1))
        prod_df = prod_df[["順位", "商品コード", "商品名", "当年数量", "当年売上", "前年売上", "増減額", "前年比", "当年粗利"]]

    c_rk = (est_cust_rank_map or {}).get(c_raw) or ((est_cust_rank_map or {}).get(norm_comp_fn(c_raw)) if norm_comp_fn else "") or "未設定"
    summary_md = (
        f"### 🏢 【{c_raw}】の売上分析（{period_label}）\n"
        f"- **販売金額**：**¥{tot_amt:,}**（数量：**{tot_qty:,} 個** ／ 加盟店ランク：`{c_rk}`）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）**\n"
        f"- **前年同期比**：**{yoy_s}**（前年 ¥{ly_amt:,} ／ 差額 {tot_amt - ly_amt:+,}円）"
    )
    nb_md = (
        f"# 得意先別 確定売上レポート：{c_raw}（{period_label}）\n"
        f"- 販売金額: ¥{tot_amt:,} / 粗利: ¥{tot_prof:,}（{mgn_s}） / 前年比: {yoy_s}（前年差 {tot_amt - ly_amt:+,}円）\n\n"
        f"## 購入商品別 前年比較\n{_df_to_simple_md(prod_df, max_rows=60)}"
    )
    return {
        "title": f"{c_raw}_売上分析",
        "summary_md": summary_md,
        "df": prod_df,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_staff_summary_query(staff_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label, *, staff_target_master=None, valid_ym=None):
    """担当者別（または全社）の達成率・前年比・大幅ダウン/アップ得意先を抽出"""
    base_df = _exclude_smilekids_cust(df) if (df is not None and not df.empty) else pd.DataFrame()
    if base_df.empty:
        return {"title": "担当者サマリー", "summary_md": "売上データがありません。", "df": pd.DataFrame(), "draft_text": "", "notebook_md": ""}

    cur_all = base_df[(base_df["年月"] >= s_ym) & (base_df["年月"] <= e_ym)]
    ly_all = base_df[(base_df["年月"] >= ly_s_ym) & (base_df["年月"] <= ly_e_ym)]
    cur_df = cur_all[cur_all["担当者"] == staff_name] if staff_name else cur_all
    ly_df = ly_all[ly_all["担当者"] == staff_name] if staff_name else ly_all

    tot_amt = int(cur_df["金額"].sum()) if not cur_df.empty else 0
    tot_prof = int(cur_df["粗利額"].sum()) if not cur_df.empty else 0
    mgn_s = f"{(tot_prof / tot_amt * 100):.1f}%" if tot_amt > 0 else "-"
    ly_amt = int(ly_df["金額"].sum()) if not ly_df.empty else 0
    yoy_s = f"{(tot_amt / ly_amt * 100):.1f}%" if ly_amt > 0 else "-"

    # 目標算出
    act_months = [int(ym[5:7]) for ym in (valid_ym or []) if s_ym <= ym <= e_ym] or [int(e_ym[5:7])]
    tgt_master = staff_target_master or {}
    if staff_name:
        t_info = tgt_master.get(normalize_target_staff_name(staff_name), {})
        tgt_amt = int(sum(t_info.get("monthly", {}).get(m, 0) for m in act_months))
    else:
        tgt_amt = int(sum(sum(ti.get("monthly", {}).get(m, 0) for m in act_months) for ti in tgt_master.values()))
    ach_s = f"{(tot_amt / tgt_amt * 100):.1f}%" if tgt_amt > 0 else "-"

    # 得意先別増減
    c_cur = cur_df.groupby("得意先名", as_index=False).agg(当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "当年売上", "当年粗利"])
    c_ly = ly_df.groupby("得意先名", as_index=False).agg(前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["得意先名", "前年売上"])
    diff_df = pd.merge(c_cur, c_ly, on="得意先名", how="outer").fillna(0)
    if not diff_df.empty:
        for ci in ("当年売上", "当年粗利", "前年売上"):
            diff_df[ci] = diff_df[ci].astype(int)
        diff_df["増減額"] = diff_df["当年売上"] - diff_df["前年売上"]
        diff_df["前年比"] = diff_df.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        diff_df = diff_df.sort_values("増減額", ascending=True).reset_index(drop=True)
        diff_df.insert(0, "番号", range(1, len(diff_df) + 1))

    st_lbl = f"{staff_name} 担当" if staff_name else "全社"
    summary_md = (
        f"### 👤 【{st_lbl}】の業績・得意先増減サマリー（{period_label}）\n"
        f"- **確定売上**：**¥{tot_amt:,}** ／ **期間目標**：¥{tgt_amt:,}（達成率：**{ach_s}**）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年比**：**{yoy_s}**（前年差 {tot_amt - ly_amt:+,}円）\n"
        f"- 下の表は **前年より減少が大きい得意先順** に並べています（要注意客先の確認にそのまま使えます）"
    )
    nb_md = (
        f"# 担当者別 業績レポート：{st_lbl}（{period_label}）\n"
        f"- 売上: ¥{tot_amt:,} / 目標: ¥{tgt_amt:,}（{ach_s}） / 前年比: {yoy_s}\n\n"
        f"## 得意先別 前年比増減（減少が大きい順）\n{_df_to_simple_md(diff_df, max_rows=50)}"
    )
    return {
        "title": f"{st_lbl}_業績＆増減得意先",
        "summary_md": summary_md,
        "df": diff_df,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_inventory_query(exact_skus, prefix_skus, *, logi_inv_map, yayoi_kakuho_map, hacchu_master_map, jan_title_dict):
    """指定商品（未指定時は確保割れ・要発注アラート上位）の在庫・確保数・入荷予定を抽出"""
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hc = hacchu_master_map or {}
    jt = jan_title_dict or {}

    target_skus = list(exact_skus or [])
    for _, hits in (prefix_skus or []):
        for h in hits:
            if h not in target_skus:
                target_skus.append(h)

    pool = target_skus if target_skus else sorted(set(logi.keys()) | set(yayoi.keys()) | set(hc.keys()))
    rows = []
    for sk in pool:
        if not sk or sk in ("nan", "None"):
            continue
        li = logi.get(sk, {})
        hi = hc.get(sk, {})
        good_q = int(li.get("good_qty", hi.get("sheet_logi_stock", 0)))
        uninsp_q = int(li.get("uninspected_qty", 0))
        inc_q = int(max(li.get("incoming_qty", 0), hi.get("sheet_incoming", 0)))
        y_res = int(yayoi.get(sk, hi.get("sheet_yayoi_res", 0)))
        ord_pt = int(round(clean_num(hi.get("order_point", 0))))
        free_q = good_q + uninsp_q + inc_q - y_res
        diff_pt = free_q - ord_pt
        if hi.get("discontinued") == "処分品":
            st_lbl = "⏹️ 処分品"
        elif free_q < 0:
            st_lbl = "🚨 確保割れ"
        elif ord_pt > 0 and diff_pt < 0:
            st_lbl = "🚨 要発注"
        else:
            st_lbl = "✅ 適正"
        if (not target_skus) and ("🚨" not in st_lbl):
            continue
        rows.append({
            "判定": st_lbl,
            "商品コード": sk,
            "商品名": jt.get(sk) or li.get("name") or sk,
            "良品在庫": good_q,
            "青山": int(li.get("aoyama_good", 0)),
            "名古屋": int(li.get("nagoya_good", 0)),
            "未検品": uninsp_q,
            "入荷予定": inc_q,
            "弥生確保数": y_res,
            "有効フリー在庫": free_q,
            "発注点": ord_pt,
            "入荷予定日": hi.get("incoming_date", ""),
        })
    res_df = pd.DataFrame(rows)
    if not res_df.empty:
        res_df = res_df.sort_values("有効フリー在庫", ascending=True).reset_index(drop=True)
        res_df.insert(0, "番号", range(1, len(res_df) + 1))

    hdr_lbl = " / ".join(target_skus[:5]) if target_skus else "確保割れ・要発注アラート品目"
    summary_md = f"### 🏭 在庫・確保状況（対象：{hdr_lbl} ／ **{len(res_df):,} 品番**）"
    return {
        "title": "在庫・確保状況抽出",
        "summary_md": summary_md,
        "df": res_df,
        "draft_text": "",
        "notebook_md": f"# 在庫・確保状況レポート\n\n{_df_to_simple_md(res_df, max_rows=50)}",
    }


def render_ai_assistant_view(ctx):
    """🤖 AI営業アシスタント（完全無料・ローカル確定抽出チャット画面）を描画"""
    df = ctx["df"]
    valid_ym = ctx["valid_ym"]
    latest_ym = ctx["latest_ym"]
    fiscal_year = ctx["fiscal_year"]
    cached_staff_list = ctx["cached_staff_list"]
    active_bookmark_staff = ctx["active_bookmark_staff"]
    staff_target_master = ctx["staff_target_master"]
    cost_master_dict = ctx["cost_master_dict"]
    jan_master_dict = ctx["jan_master_dict"]
    jan_title_dict = ctx["jan_title_dict"]
    member_cust_sku_map = ctx["member_cust_sku_map"]
    member_default_min_map = ctx["member_default_min_map"]
    rank_price_master_map = ctx["rank_price_master_map"]
    est_cust_rank_map = ctx["est_cust_rank_map"]
    logi_inv_map = ctx["logi_inv_map"]
    yayoi_kakuho_map = ctx["yayoi_kakuho_map"]
    hacchu_master_map = ctx["hacchu_master_map"]
    _norm_comp_key_strict = ctx["_norm_comp_key_strict"]
    render_universal_table = ctx["render_universal_table"]

    st.markdown(
        """
        <div style="background:linear-gradient(90deg,#0f172a,#1e3a8a); color:#fff; padding:12px 16px; border-radius:10px; margin-bottom:10px;">
            <div style="font-size:18px; font-weight:800;">🤖 AI営業アシスタント（チャットデータ抽出・資料作成）</div>
            <div style="font-size:12px; color:#bfdbfe; margin-top:2px;">
                🆓 完全無料（API課金ゼロ）・🔒 社外データ送信ゼロ ｜ 日本語で指示するだけで、売上30万行・社別登録価格・在庫から1円単位で正確に抽出＆Excel出力します
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 候補マスタ一覧を構築
    all_customers = sorted(
        set(df["得意先名"].dropna().astype(str).unique().tolist() if not df.empty else [])
        | {str(k[0]) for k in (member_cust_sku_map or {}).keys() if k and k[0]}
        | set((est_cust_rank_map or {}).keys())
    )
    all_skus = sorted(
        set(df["商品コード"].dropna().astype(str).unique().tolist() if not df.empty else [])
        | set((jan_title_dict or {}).keys())
        | set((cost_master_dict or {}).keys())
        | set((logi_inv_map or {}).keys())
    )

    if "ai_ast_history" not in st.session_state:
        st.session_state["ai_ast_history"] = []

    # ワンクリック質問テンプレート
    st.caption("💡 下の例を押すか、一番下のチャット欄に日本語で自由に指示してください（例：「`〇〇商事` の現状の価格登録を出して」「`ABO-08` の今年度の販売金額を出して」）")
    qc1, qc2, qc3, qc4, qc5 = st.columns(5)
    quick_trigger = None
    with qc1:
        if st.button("📦 商品全体の売上例", use_container_width=True, key="ai_q_prod"):
            sample_sku = next((s for s in all_skus if s.startswith("ABO-08")), all_skus[0] if all_skus else "ABO-08")
            quick_trigger = f"{sample_sku} の今年度の全体販売金額を出して"
    with qc2:
        if st.button("🏷️ 値上げ用・社別価格", use_container_width=True, key="ai_q_price"):
            sample_c = next((k[0] for k in (member_cust_sku_map or {}).keys() if k and k[0]), all_customers[0] if all_customers else "")
            if sample_c:
                quick_trigger = f"{sample_c} の現状の価格登録データを出して（10%値上げ試算付き）"
    with qc3:
        if st.button("👤 自分の達成＆ダウン先", use_container_width=True, key="ai_q_staff"):
            st_who = active_bookmark_staff or (cached_staff_list[0] if cached_staff_list else "")
            quick_trigger = f"{st_who} の今月の達成率と前年より落ちている得意先を教えて" if st_who else "今月の全社達成率と落ちている得意先を教えて"
    with qc4:
        if st.button("🏭 在庫アラート一覧", use_container_width=True, key="ai_q_inv"):
            quick_trigger = "確保割れ・要発注の在庫アラートを一覧で出して"
    with qc5:
        if st.button("🧹 チャット履歴クリア", use_container_width=True, key="ai_q_clear"):
            st.session_state["ai_ast_history"] = []
            st.rerun()

    # 会社名・品番のプルダウン補助バー（スペルが曖昧な時でも1クリックで正確指定）
    with st.expander("🎯 会社名・品番をプルダウンから選んで一発抽出する（社名が思い出せない時に便利）", expanded=False):
        hc1, hc2, hc3, hc4 = st.columns([2.0, 1.4, 1.2, 1.2])
        with hc1:
            pick_cust = st.selectbox("🏢 取引先を選択", ["（指定なし）"] + all_customers, key="ai_pick_cust")
        with hc2:
            pick_sku = st.selectbox("📦 商品コードを選択", ["（指定なし）"] + all_skus, key="ai_pick_sku")
        with hc3:
            pick_action = st.selectbox(
                "📌 抽出メニュー",
                ["🏷️ 現状登録価格（値上げ用）", "📦 商品全体の販売金額", "🏢 得意先の売上＆前年比", "🏭 在庫・確保状況"],
                key="ai_pick_action",
            )
        with hc4:
            pick_raise = st.number_input("値上げ試算(%)", min_value=0, max_value=100, value=0, step=5, key="ai_pick_raise")
        if st.button("🚀 この条件でチャット抽出を実行", type="primary", key="ai_pick_run_btn"):
            if pick_action.startswith("🏷️") and pick_cust != "（指定なし）":
                r_txt = f"（{pick_raise}%値上げ試算）" if pick_raise > 0 else ""
                quick_trigger = f"{pick_cust} の現状の価格登録データを出して{r_txt}"
                st.session_state["_ai_override_cust"] = pick_cust
            elif pick_action.startswith("📦") and pick_sku != "（指定なし）":
                quick_trigger = f"{pick_sku} の今年度の全体販売金額を出して"
                st.session_state["_ai_override_sku"] = pick_sku
            elif pick_action.startswith("🏢") and pick_cust != "（指定なし）":
                quick_trigger = f"{pick_cust} の今年度売上と前年比を出して"
                st.session_state["_ai_override_cust"] = pick_cust
            elif pick_action.startswith("🏭"):
                quick_trigger = f"{pick_sku} の在庫・確保状況を教えて" if pick_sku != "（指定なし）" else "在庫アラートを一覧で出して"
                if pick_sku != "（指定なし）":
                    st.session_state["_ai_override_sku"] = pick_sku
            else:
                st.warning("抽出メニューに合わせて「取引先」または「商品コード」を選択してください。")

    user_prompt = st.chat_input("日本語で指示してください（例：〇〇商事の現状の価格登録を出して ／ ABO-08の今年度売上を出して）")
    pending_prompt = st.session_state.pop("_ai_pending_prompt", None)
    active_prompt = user_prompt or quick_trigger or pending_prompt

    if active_prompt:
        ov_cust = st.session_state.pop("_ai_override_cust", "")
        ov_sku = st.session_state.pop("_ai_override_sku", "")
        parsed = parse_sales_query(
            active_prompt,
            all_customers=all_customers,
            all_skus=all_skus,
            all_staffs=cached_staff_list,
            valid_ym=valid_ym,
            latest_ym=latest_ym,
            fiscal_year=fiscal_year,
            active_bookmark_staff=active_bookmark_staff,
            override_customer=ov_cust,
            override_sku=ov_sku,
        )

        intent = parsed["intent"]
        cand_customers = parsed["customers"]
        result = None

        if intent == "customer_price":
            if cand_customers:
                result = execute_customer_price_query(
                    cand_customers[0], df, parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                    member_cust_sku_map=member_cust_sku_map,
                    est_cust_rank_map=est_cust_rank_map,
                    rank_price_master_map=rank_price_master_map,
                    member_default_min_map=member_default_min_map,
                    cost_master_dict=cost_master_dict,
                    jan_master_dict=jan_master_dict,
                    jan_title_dict=jan_title_dict,
                    norm_comp_fn=_norm_comp_key_strict,
                    raise_pct=parsed["raise_pct"],
                )
                result["alt_customers"] = cand_customers[1:6]
            else:
                result = {
                    "title": "会社名未特定",
                    "summary_md": "⚠️ 会社名を特定できませんでした。会社名の一部を含めて入力するか、上の **「🎯 会社名・品番をプルダウンから選んで一発抽出」** から選んでみてください！",
                    "df": pd.DataFrame(),
                    "draft_text": "",
                    "notebook_md": "",
                }
        elif intent == "product_sales":
            result = execute_product_sales_query(
                parsed["exact_skus"], parsed["prefix_skus"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                jan_title_dict=jan_title_dict,
            )
        elif intent == "customer_sales":
            result = execute_customer_sales_query(
                cand_customers[0], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                est_cust_rank_map=est_cust_rank_map,
                norm_comp_fn=_norm_comp_key_strict,
            )
            result["alt_customers"] = cand_customers[1:6]
        elif intent == "inventory":
            result = execute_inventory_query(
                parsed["exact_skus"], parsed["prefix_skus"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
            )
        else:
            result = execute_staff_summary_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
            )

        st.session_state["ai_ast_history"].append({
            "query": active_prompt,
            "parsed": parsed,
            "result": result,
            "ts": _now_jst_safe().strftime("%H:%M:%S"),
        })
        # メモリ節約のため直近8件のみ保持
        if len(st.session_state["ai_ast_history"]) > 8:
            st.session_state["ai_ast_history"] = st.session_state["ai_ast_history"][-8:]

    # 会話履歴の描画（最新を上にすると見やすいが、チャット形式らしく時系列表示）
    if not st.session_state["ai_ast_history"]:
        st.info("👆 上のワンクリック例を押すか、下のチャット欄に質問を入力してください。（例：「`ABO-08` の今年度の売上を出して」「`〇〇株式会社` の現状の価格登録を出して」）")
    else:
        for h_idx, item in enumerate(st.session_state["ai_ast_history"]):
            with st.chat_message("user"):
                st.markdown(f"**{item['query']}**  `({item['ts']})`")
            res = item["result"]
            with st.chat_message("assistant"):
                st.markdown(res.get("summary_md", ""))

                # 同名・類似社名のワンクリック切替ボタン
                alt_custs = res.get("alt_customers") or []
                if alt_custs:
                    st.caption("🔍 もし別拠点・関連会社をお探しの場合はクリックで即切替：")
                    ac_cols = st.columns(min(len(alt_custs), 5))
                    for ai, ac_nm in enumerate(alt_custs[:5]):
                        with ac_cols[ai]:
                            if st.button(f"🏢 {ac_nm[:14]}", key=f"ai_alt_{h_idx}_{ai}", use_container_width=True):
                                st.session_state["_ai_override_cust"] = ac_nm
                                st.session_state["_ai_pending_prompt"] = item["query"]
                                st.rerun()

                res_df = res.get("df")
                if isinstance(res_df, pd.DataFrame) and not res_df.empty:
                    b_c1, b_c2 = st.columns([1.4, 3.6])
                    with b_c1:
                        st.download_button(
                            "📥 この抽出結果をExcel保存",
                            data=generate_excel_bytes(res_df, res.get("title", "抽出結果")[:28]),
                            file_name=f"{res.get('title', '抽出結果')}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            use_container_width=True,
                            key=f"ai_dl_xlsx_{h_idx}",
                        )
                    render_universal_table(res_df.head(200), max_h=380)

                sub_df = res.get("sub_df")
                if isinstance(sub_df, pd.DataFrame) and not sub_df.empty:
                    with st.expander(f"📊 {res.get('sub_title', '補足内訳')}（{len(sub_df):,}件）", expanded=False):
                        render_universal_table(sub_df, max_h=280)

                if res.get("draft_text"):
                    with st.expander("✉️ 値上げ案内メール下書き（コピーしてそのまま使用可）", expanded=False):
                        st.code(res["draft_text"], language="text")

                if res.get("notebook_md"):
                    with st.expander("📘 Gemini / NotebookLM 貼付用 確定データ(.md)（スライド・提案書作成用）", expanded=False):
                        st.download_button(
                            "💾 .mdファイルとして保存",
                            data=res["notebook_md"].encode("utf-8"),
                            file_name=f"{res.get('title', 'AIレポート')}_{datetime.now().strftime('%Y%m%d')}.md",
                            mime="text/markdown",
                            key=f"ai_dl_md_{h_idx}",
                        )
                        st.code(res["notebook_md"][:12000], language="markdown")

    st.stop()
