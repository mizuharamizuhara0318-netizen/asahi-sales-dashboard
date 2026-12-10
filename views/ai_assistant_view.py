# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント（完全無料・APIキー不要・社外送信ゼロ）
営業スタッフが日本語で指示するだけで、売上30万行・社別登録価格・在庫マスタから
1円・1個単位で正確な確定集計・多シート実務Excel・値上げ案内下書き・Gemini/NotebookLM用Markdownを即座に生成する。
"""
from datetime import datetime
import io
import numbers
import re
import unicodedata

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

from core.normalizers import (
    _exclude_smilekids_cust,
    _now_jst_safe,
    clean_num,
    normalize_target_staff_name,
)


AI_ASSISTANT_VIEW_NAME = "🤖 AI営業アシスタント（チャット抽出）"


def _norm_search_text(val):
    """app.py の売上分析検索と完全同一の正規化ルール（全角半角・大小文字・法人格・空白統一）"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = unicodedata.normalize("NFKC", str(val)).lower()
    s = s.replace("株式会社", "㈱").replace("(株)", "㈱").replace("有限会社", "㈲").replace("(有)", "㈲")
    s = re.sub(r'[\s\u3000\xa0]+', '', s)
    return s


def _norm_text_for_match(text):
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    s = re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】]+', '', s)
    return s


def _strip_corp_suffix(norm_s):
    s = norm_s
    for w in ("株式会社", "有限会社", "合同会社", "合資会社", "合名会社", "一般社団法人", "公益社団法人", "㈱", "㈲", "株", "有", "御中", "様"):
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

    # 1) 明示的な範囲: 2026年7月〜11月 / 7月から11月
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

    # 3) 明示的な年度/年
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
    """クエリ文から英数字の商品コード候補（完全一致／シリーズ前方一致）を抽出する純粋関数"""
    q_up = unicodedata.normalize("NFKC", str(query or "")).upper()
    sku_set = {str(s).strip().upper(): str(s).strip() for s in (all_skus or []) if str(s).strip()}
    raw_tokens = re.findall(r'(?<![A-Z0-9])[A-Z]{2,5}[-_]?[0-9]{1,5}[A-Z0-9]{0,5}(?![A-Z0-9])', q_up)
    matched_exact = []
    matched_prefix = []
    seen = set()
    for tok in raw_tokens:
        if re.match(r'^20\d{2}$', tok):
            continue
        if tok in sku_set and sku_set[tok] not in seen:
            matched_exact.append(sku_set[tok])
            seen.add(sku_set[tok])
        else:
            m_sp = re.match(r'^([A-Z]{2,5})([0-9].*)$', tok)
            alt_tok = f"{m_sp.group(1)}-{m_sp.group(2)}" if m_sp else tok
            if alt_tok in sku_set and sku_set[alt_tok] not in seen:
                matched_exact.append(sku_set[alt_tok])
                seen.add(sku_set[alt_tok])
            else:
                pref_hits = [orig for up_k, orig in sku_set.items() if up_k.startswith(tok) or up_k.startswith(alt_tok)]
                if pref_hits:
                    label = alt_tok if (alt_tok != tok and any(k.startswith(alt_tok) for k in sku_set)) else tok
                    matched_prefix.append((label, sorted(pref_hits)))
    return matched_exact, matched_prefix


def _extract_customers_from_query(query, all_customers, product_name_norms=None):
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

    if not scored:
        q_nfkc = unicodedata.normalize("NFKC", str(query or ""))
        strong_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)(?:株式会社|会社|商事|電機|工業|産業|社|様|御中|の(?:現状|価格|登録|値上げ))',
            q_nfkc,
        )
        ambig_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)の(?:売上|推移|前年|売れ数|販売)',
            q_nfkc,
        )
        stop_words = {
            "商品", "全体", "今年度", "昨年度", "今月", "先月", "当月", "前月", "現状", "価格", "登録",
            "値上げ", "売上", "販売", "金額", "在庫", "確保", "担当", "自分", "会社", "得意先", "取引先",
            "前年", "直近", "売れ数", "数量", "商品別", "会社別", "得意先別", "月別",
        }
        p_norms = product_name_norms or []
        hint_pairs = [(h, True) for h in strong_hints] + [(h, False) for h in ambig_hints]
        for hint, is_strong in hint_pairs:
            h_core = _strip_corp_suffix(_norm_text_for_match(hint))
            if len(h_core) < 2 or h_core in stop_words:
                continue
            # 「防災の売上」等の曖昧ヒントが商品名にヒットする場合は、商品名優先として会社部分一致を誤爆させない
            if (not is_strong) and p_norms:
                h_search = _norm_search_text(hint)
                if h_search and any(h_search in pn for pn in p_norms):
                    continue
            for orig in seen_orig:
                c_core = _strip_corp_suffix(_norm_text_for_match(orig))
                if h_core in c_core:
                    scored.append((200 + len(h_core) - abs(len(c_core) - len(h_core)) * 0.1, orig))

    scored.sort(key=lambda x: (-x[0], x[1]))
    out = []
    seen_out = set()
    for _, name in scored:
        if name not in seen_out:
            out.append(name)
            seen_out.add(name)
        if len(out) >= 10:
            break
    return out


_QUERY_STOP_PHRASES = sorted([
    "自社拠点", "スマイルキッズ除外", "自社除外", "スマイルキッズ",
    "直近12ヶ月", "直近12か月", "直近3ヶ月", "直近3か月", "直近1年", "過去1年", "過去3ヶ月", "1年間",
    "今年度", "昨年度", "昨年年度", "当期累計", "前期累計", "全期間", "全データ", "期首から", "これまで",
    "今月", "当月", "先月", "前月", "最新月", "昨年", "去年", "当期", "今期", "前期", "通算",
    "現状の価格登録", "価格登録データ", "現状登録価格", "登録価格", "価格登録", "価格改定", "価格表",
    "値上げ試算", "値上げ案内", "値上げ", "ランク価格", "ロット単価", "最低下代", "下代", "単価", "価格",
    "全体販売金額", "販売金額", "売上金額", "売上合計", "売上推移", "売上実績", "売上分析", "売上",
    "売れ数", "売れ筋", "販売数量", "出荷数", "数量", "個数", "粗利額", "粗利率", "粗利", "原価",
    "前年同期比", "前年実績", "前年比", "前年差", "前年", "達成率", "目標", "着地見込", "未出荷",
    "商品別", "品番別", "機種別", "会社別", "得意先別", "取引先別", "客先別", "担当者別", "担当別", "月別", "クロス",
    "ランキング", "サマリー", "一覧", "内訳", "詳細", "推移", "比較", "分析", "状況", "確認", "全体", "全て", "すべて",
    "落ちている", "落ちてる", "下がっている", "下がってる", "伸びている", "伸びてる", "ダウン", "アップ", "減少", "増加", "上位", "トップ",
    "在庫アラート", "確保割れ", "要発注", "フリー在庫", "入荷予定", "確保数", "発注点", "在庫", "確保", "発注", "欠品", "入荷",
    "Excel", "excel", "EXCEL", "エクセル", "データ", "資料", "ファイル", "メール", "下書き", "試算付き", "試算",
    "出して下さい", "出してください", "教えてください", "作って下さい", "作ってください", "まとめてください",
    "出して", "教えて", "作って", "まとめて", "知りたい", "見たい", "ほしい", "欲しい", "お願い", "ください", "下さい",
    "商品", "品番", "機種", "会社", "得意先", "取引先", "客先", "担当", "自分", "私", "マイ担当",
    "売れ順", "売上順", "数量順", "多い順", "高い順", "順",
], key=len, reverse=True)


def _extract_product_keywords_from_query(query, product_name_norms, exact_skus=None, prefix_skus=None, matched_customers=None, staff=""):
    """
    自然文クエリから日本語・英字の商品名キーワード（例: '緊急トイレ', '防災', 'LED', 'ろうそく'）を自動抽出し、
    実際の商品名リストに1件以上ヒットする語だけを返す純粋関数。
    """
    if not query or not product_name_norms:
        return []
    work = unicodedata.normalize("NFKC", str(query))
    # 日付・数値・%・倍率を除去
    work = re.sub(r'20\d{2}\s*[年/\-]\s*\d{1,2}\s*月?', ' ', work)
    work = re.sub(r'20\d{2}\s*年度?', ' ', work)
    work = re.sub(r'(?<!\d)\d{1,2}\s*月(?:度|分)?', ' ', work)
    work = re.sub(r'\d+(?:\.\d+)?\s*(?:%|倍|件|社|品目|円|個)', ' ', work)

    # すでに特定済みの会社名・担当者名・SKUを除去
    for c_nm in (matched_customers or []):
        if c_nm:
            work = work.replace(unicodedata.normalize("NFKC", str(c_nm)), " ")
            core_c = _strip_corp_suffix(_norm_text_for_match(c_nm))
            if core_c and len(core_c) >= 2:
                work = re.sub(re.escape(core_c), " ", work, flags=re.IGNORECASE)
    if staff:
        work = work.replace(staff, " ")
    for sk in (exact_skus or []):
        work = re.sub(re.escape(sk), " ", work, flags=re.IGNORECASE)
    for pref, _ in (prefix_skus or []):
        work = re.sub(re.escape(pref), " ", work, flags=re.IGNORECASE)

    # 定型命令語・業務キーワードを除去
    for sp in _QUERY_STOP_PHRASES:
        work = work.replace(sp, " ")

    # 助詞・句読点で分割（まず前後助詞剥がしで商品名ヒットを優先し、ひらがな商品名「はさみ」「のれん」等の破損を防止）
    raw_chunks = re.split(r'[\s\u3000,、。・/／「」『』（）()【】?!！？]+', work)
    confirmed = []
    seen = set()

    def _try_confirm(cand_str):
        c_clean = str(cand_str or "").strip()
        c_norm = _norm_search_text(c_clean)
        if not c_norm or len(c_norm) < 2 or c_norm in seen:
            return False
        if any(c_norm in pn for pn in product_name_norms):
            confirmed.append(c_clean)
            seen.add(c_norm)
            return True
        return False

    particles = set("のをとがにはでもへや")
    for ch in raw_chunks:
        if not ch:
            continue
        sub_blocks = re.split(r'(?:について|に関して|における|ごとに|から|まで|より|など|って)+', ch)
        for blk in sub_blocks:
            blk = blk.strip()
            if len(blk) < 2:
                continue
            # 最長一致優先で先頭・末尾の助詞を1文字ずつ剥がしながら商品名照合（「はさみ」「のれん」等を保護）
            matched_whole = False
            n_b = len(blk)
            # 先頭・末尾の助詞連続数を数え、長い候補から試す
            l_max = 0
            while l_max < n_b and blk[l_max] in particles:
                l_max += 1
            r_max = 0
            while r_max < n_b and blk[n_b - 1 - r_max] in particles:
                r_max += 1
            cand_slices = []
            for li in range(l_max + 1):
                for ri in range(r_max + 1):
                    end_i = n_b - ri
                    if end_i - li >= 2:
                        cand_slices.append(blk[li:end_i])
            cand_slices.sort(key=len, reverse=True)
            for cs in cand_slices:
                if _try_confirm(cs):
                    matched_whole = True
                    break
            if not matched_whole:
                trimmed = blk[l_max: n_b - r_max] if (n_b - r_max) > l_max else blk
                for pc in re.split(r'[のをとがにはでもへや]+', trimmed):
                    _try_confirm(pc)
    return confirmed


def _extract_staff_from_query(query, all_staffs, active_bookmark_staff=""):
    q = unicodedata.normalize("NFKC", str(query or ""))
    if any(k in q for k in ("自分", "私", "マイ担当")) and active_bookmark_staff:
        return active_bookmark_staff
    for st_nm in sorted([str(s).strip() for s in (all_staffs or []) if str(s).strip()], key=len, reverse=True):
        if st_nm in q:
            return st_nm
    return ""


def _extract_raise_pct(query):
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


def _detect_sort_by_and_axes(query):
    """並び順（数量順／金額順／減少順／増加順）と優先表示軸（商品別・会社別・月別）を判定"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    if any(k in q for k in ("落ち", "ダウン", "減少", "下がっ", "悪化")):
        sort_by = "diff_asc"
    elif any(k in q for k in ("伸び", "アップ", "増加", "好調")):
        sort_by = "diff_desc"
    elif any(k in q for k in ("売れ数", "数量", "個数", "出荷数", "販売数")):
        sort_by = "qty"
    else:
        sort_by = "sales"

    # ユーザーの発話順で優先タブを決定
    axes_pos = []
    for key, kws in [
        ("product", ("商品別", "品番別", "機種別")),
        ("customer", ("会社別", "得意先別", "取引先別", "客先別")),
        ("month", ("月別", "推移")),
        ("cross", ("クロス", "内訳")),
    ]:
        idxs = [q.find(k) for k in kws if q.find(k) >= 0]
        if idxs:
            axes_pos.append((min(idxs), key))
    axes_pos.sort(key=lambda x: x[0])
    axes = [k for _, k in axes_pos]
    return sort_by, axes


def parse_sales_query(
    query,
    *,
    all_customers,
    all_skus,
    all_staffs,
    valid_ym,
    latest_ym,
    fiscal_year,
    product_name_norms=None,
    active_bookmark_staff="",
    override_customer="",
    override_sku="",
):
    """営業スタッフの日本語指示を構造化コマンドへ変換する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or "")).strip()
    exact_skus, prefix_skus = _extract_skus_from_query(q, all_skus)
    if override_sku:
        exact_skus = [override_sku] + [s for s in exact_skus if s != override_sku]
    matched_customers = (
        [override_customer]
        if override_customer
        else _extract_customers_from_query(q, all_customers, product_name_norms=product_name_norms)
    )
    staff = _extract_staff_from_query(q, all_staffs, active_bookmark_staff=active_bookmark_staff)
    raise_pct = _extract_raise_pct(q)
    sort_by, axes = _detect_sort_by_and_axes(q)
    exclude_sk = any(k in q for k in ("スマイルキッズ除外", "自社除外", "スマイルキッズを除"))

    product_keywords = _extract_product_keywords_from_query(
        q,
        product_name_norms or [],
        exact_skus=exact_skus,
        prefix_skus=prefix_skus,
        matched_customers=matched_customers,
        staff=staff,
    )

    has_price_kw = any(k in q for k in ("値上げ", "価格", "単価", "下代", "ランク", "ロット", "登録データ", "価格表"))
    has_inv_kw = any(k in q for k in ("在庫", "確保", "発注", "欠品", "入荷", "フリー"))
    has_staff_kw = any(k in q for k in ("達成", "目標", "着地", "未出荷"))
    has_prod_target = bool(exact_skus or prefix_skus or product_keywords)

    # 意図の決定
    if has_price_kw and matched_customers:
        intent = "customer_price"
        def_p = "1y"
    elif has_inv_kw and has_prod_target:
        intent = "inventory"
        def_p = "month"
    elif has_prod_target:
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
    elif staff or has_staff_kw or sort_by in ("diff_asc", "diff_desc"):
        intent = "staff_summary"
        def_p = "month"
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
        "product_keywords": product_keywords,
        "customers": matched_customers,
        "staff": staff,
        "raise_pct": raise_pct,
        "sort_by": sort_by,
        "axes": axes,
        "exclude_smilekids": exclude_sk,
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


def generate_multisheet_excel_bytes(sheets_dict, summary_rows=None):
    """
    実務配布レベルの見やすい多シートExcel（サマリー＋各集計シート・合計行・罫線・列幅自動調整）を生成する純粋関数。
    sheets_dict: list[tuple[str, pd.DataFrame]] または dict[str, pd.DataFrame]
    """
    wb = openpyxl.Workbook()
    ws0 = wb.active

    font_title = Font(name="Yu Gothic", size=13, bold=True, color="1E3A8A")
    font_hdr = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Yu Gothic", size=10)
    font_bold = Font(name="Yu Gothic", size=10, bold=True)
    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_sub = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    fill_tot = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    thin = Side(style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    first_used = False
    if summary_rows:
        ws0.title = "サマリー"
        first_used = True
        ws0["A1"] = "営業アシスタント 確定抽出レポート"
        ws0["A1"].font = font_title
        for r_i, (k_lbl, v_val) in enumerate(summary_rows, start=3):
            c1 = ws0.cell(row=r_i, column=1, value=str(k_lbl))
            c2 = ws0.cell(row=r_i, column=2, value=v_val)
            c1.font = font_bold; c1.fill = fill_sub; c1.border = border_all
            c2.font = font_body; c2.border = border_all
            if isinstance(v_val, numbers.Real) and not isinstance(v_val, bool):
                c2.value = v_val.item() if hasattr(v_val, "item") else v_val
                c2.number_format = "#,##0"
        ws0.column_dimensions["A"].width = 24
        ws0.column_dimensions["B"].width = 48

    items = sheets_dict.items() if isinstance(sheets_dict, dict) else sheets_dict
    num_sum_keywords = ("数量", "販売数", "販売金額", "金額", "売上", "粗利額", "粗利", "原価合計", "増減額", "数量増減", "年間増収試算")

    for s_name, df_s in items:
        if df_s is None or df_s.empty:
            continue
        safe_name = re.sub(r'[\\/*?:\[\]]', '_', str(s_name))[:31] or "一覧"
        ws = wb.create_sheet(title=safe_name) if first_used else ws0
        if not first_used:
            ws.title = safe_name
            first_used = True

        cols = list(df_s.columns)
        for ci, cn in enumerate(cols, 1):
            hc = ws.cell(row=1, column=ci, value=str(cn))
            hc.font = font_hdr
            hc.fill = fill_hdr
            hc.alignment = Alignment(horizontal="center", vertical="center")
            hc.border = border_all

        for ri, (_, row_v) in enumerate(df_s.iterrows(), start=2):
            for ci, cn in enumerate(cols, 1):
                val = row_v[cn]
                py_val = val.item() if hasattr(val, "item") else val
                cell = ws.cell(row=ri, column=ci, value=py_val)
                cell.font = font_body
                cell.border = border_all
                if isinstance(py_val, numbers.Real) and not isinstance(py_val, bool) and str(cn) not in ("順位", "番号"):
                    cell.number_format = "#,##0"

        # 合計行を自動追加（すでに末尾が「合計」でない場合）
        has_rank_col = bool(cols and str(cols[0]) in ("順位", "番号"))
        label_ci = 2 if (has_rank_col and len(cols) > 1) else 1
        last_lbl_val = str(df_s.iloc[-1, label_ci - 1])
        if last_lbl_val != "合計":
            tot_r = len(df_s) + 2
            for ci, cn in enumerate(cols, 1):
                c_s = str(cn)
                tc = ws.cell(row=tot_r, column=ci)
                tc.font = font_bold
                tc.fill = fill_tot
                tc.border = border_all
                if ci == label_ci:
                    tc.value = "合計"
                elif has_rank_col and ci == 1:
                    tc.value = ""
                elif any(k in c_s for k in num_sum_keywords) and pd.api.types.is_numeric_dtype(df_s[cn]):
                    tc.value = int(df_s[cn].sum())
                    tc.number_format = "#,##0"

        # 列幅自動調整
        for ci, cn in enumerate(cols, 1):
            col_l = openpyxl.utils.get_column_letter(ci)
            max_len = max([len(str(cn))] + [len(str(x)) for x in df_s[cn].head(50).tolist()])
            ws.column_dimensions[col_l].width = min(44, max(10, int(max_len * 1.45) + 3))
        ws.freeze_panes = "A2"

    if not first_used:
        ws0.title = "結果"
        ws0["A1"] = "該当データなし"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _filter_df_by_skus_and_keywords(df_in, exact_skus, prefix_skus, product_keywords, sku_norm_pairs=None, pname_norm_pairs=None):
    """売上分析画面の `_filter_df_by_prod_keywords_fast` と完全一致する基準で商品絞り込みを行う純粋関数"""
    if df_in is None or df_in.empty:
        return pd.DataFrame()
    mask = pd.Series(False, index=df_in.index)

    sku_targets = set(exact_skus or [])
    for _, hits in (prefix_skus or []):
        sku_targets.update(hits)
    if sku_targets:
        mask = mask | df_in["商品コード"].isin(sku_targets)

    if product_keywords:
        kws_norm = [_norm_search_text(k) for k in product_keywords if _norm_search_text(k)]
        if kws_norm:
            if sku_norm_pairs is not None and pname_norm_pairs is not None:
                matched_skus = {sk for sk, blob in sku_norm_pairs if all(k in blob for k in kws_norm)}
                matched_pnames = {pn for pn, npn in pname_norm_pairs if all(k in npn for k in kws_norm)}
                if matched_skus:
                    mask = mask | df_in["商品コード"].isin(matched_skus)
                if matched_pnames:
                    mask = mask | df_in["商品名"].isin(matched_pnames)
            else:
                # フォールバック（ダミーテスト用：商品コード＋商品名の正規化AND検索）
                blob_s = (df_in["商品コード"].astype(str) + " " + df_in["商品名"].astype(str)).map(_norm_search_text)
                kw_m = pd.Series(True, index=df_in.index)
                for k in kws_norm:
                    kw_m = kw_m & blob_s.str.contains(k, regex=False, na=False)
                mask = mask | kw_m

    return df_in[mask]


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

    raise_note = f"（**+{raise_pct:g}% 値上げ試算付き**）" if raise_pct else ""
    summary_md = (
        f"### 🏷️ 【{c_raw}】の現状登録価格 ＆ 実績データ{raise_note}\n"
        f"- **個別ロット単価 登録品目数**：**{lot_cnt:,} 品目** ／ **加盟店ランク**：`{cust_rank or '未設定'}`\n"
        f"- **参照売上期間（{period_label}）**：稼働 **{active_cnt:,} 品目** ／ 合計売上 **¥{tot_sales:,}**\n"
        f"- **抽出合計**：**{len(res_df):,} 品目**（{'売れ数順' if sort_by == 'qty' else '売上金額順'}）"
    )
    summary_rows = [
        ("対象得意先", c_raw),
        ("加盟店ランク", cust_rank or "未設定"),
        ("個別ロット単価登録数", lot_cnt),
        ("参照売上期間", period_label),
        ("期間売上合計(税別)", tot_sales),
        ("抽出対象品目数", len(res_df)),
    ]
    if raise_pct and not res_df.empty and "年間増収試算" in res_df.columns:
        inc_tot = int(res_df["年間増収試算"].sum())
        summary_md += f"\n- **+{raise_pct:g}% 改定時の増収インパクト試算**：**+¥{inc_tot:,}**（直近販売数ベース）"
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
    return {
        "title": f"{c_raw}_現状登録価格一覧",
        "summary_md": summary_md,
        "summary_rows": summary_rows,
        "df": res_df,
        "tabs": [("🏷️ 現状登録価格一覧", res_df)],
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
    product_keywords=None,
    customer_filter="",
    staff_filter="",
    sort_by="sales",
    axes=None,
    jan_title_dict=None,
    sku_norm_pairs=None,
    pname_norm_pairs=None,
    exclude_smilekids=False,
):
    """
    指定商品（品番・シリーズ・日本語キーワード「緊急トイレ」等）の全体売上・売れ数を
    【商品別】【会社別】【会社×商品クロス】【月別推移】の4軸で1円単位で完全一致抽出する。
    """
    label_parts = list(exact_skus or [])
    for pref, hits in (prefix_skus or []):
        label_parts.append(f"{pref}*({len(hits)}品番)")
    for kw in (product_keywords or []):
        label_parts.append(f"「{kw}」")
    label_sku = " / ".join(label_parts) if label_parts else "対象商品"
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

    sort_primary = ["数量", "販売金額"] if sort_by == "qty" else ["販売金額", "数量"]
    sort_lbl = "売れ数（数量）多い順" if sort_by == "qty" else "販売金額高い順"

    if not cur_df.empty:
        # 1) 商品別（品番別）ランキング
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
        prod_df = prod_df.sort_values(sort_primary, ascending=[False, False]).reset_index(drop=True)
        prod_df.insert(0, "順位", range(1, len(prod_df) + 1))
        prod_df = prod_df[["順位", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率", "導入社数", "構成比", "前年数量", "前年売上", "前年比"]]

        # 2) 会社別（得意先別）ランキング（得意先名1社1行で売上分析画面と件数・前年比較を完全一致）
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
        cust_df = cust_df.sort_values(sort_primary, ascending=[False, False]).reset_index(drop=True)
        cust_df.insert(0, "順位", range(1, len(cust_df) + 1))
        cust_df = cust_df[["順位", "得意先名", "担当者", "数量", "販売金額", "粗利額", "粗利率", "取扱品目数", "構成比", "前年数量", "前年売上", "前年比"]]

        # 3) 会社×商品 クロス内訳
        cross_df = cur_df.groupby(["得意先名", "担当者", "商品コード", "商品名"], as_index=False).agg(
            数量=("数量", "sum"),
            販売金額=("金額", "sum"),
            粗利額=("粗利額", "sum"),
        )
        cross_df["平均単価"] = (cross_df["販売金額"] / cross_df["数量"].replace(0, 1)).round().astype(int)
        cross_df["粗利率"] = cross_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        cross_df = cross_df.sort_values(sort_primary, ascending=[False, False]).reset_index(drop=True)
        cross_df.insert(0, "番号", range(1, len(cross_df) + 1))
        cross_df = cross_df[["番号", "得意先名", "担当者", "商品コード", "商品名", "数量", "平均単価", "販売金額", "粗利額", "粗利率"]]

        # 4) 月別推移
        m_trend = cur_df.groupby("年月", as_index=False).agg(
            数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 稼働社数=("得意先名", "nunique"), 品番数=("商品コード", "nunique")
        ).sort_values("年月").reset_index(drop=True)
        m_trend["粗利率"] = m_trend.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
    else:
        prod_df = cust_df = cross_df = m_trend = pd.DataFrame()

    # ユーザー指定順でタブ順を並べる
    tab_pool = {
        "product": (f"📦 商品別（{len(prod_df):,}品番）", prod_df),
        "customer": (f"🏢 会社別（{len(cust_df):,}社）", cust_df),
        "cross": (f"🔀 会社×商品クロス（{len(cross_df):,}組）", cross_df),
        "month": (f"📅 月別推移（{len(m_trend)}ヶ月）", m_trend),
    }
    ordered_keys = []
    for ax in (axes or []):
        if ax in tab_pool and ax not in ordered_keys:
            ordered_keys.append(ax)
    default_order = ["product", "customer", "cross", "month"] if len(prod_df) > 1 else ["customer", "product", "cross", "month"]
    for dk in default_order:
        if dk not in ordered_keys:
            ordered_keys.append(dk)
    tabs = [tab_pool[k] for k in ordered_keys if not tab_pool[k][1].empty]

    first_name = (jan_title_dict or {}).get(exact_skus[0], "") if (exact_skus and len(exact_skus) == 1 and not product_keywords and not prefix_skus) else ""
    title_disp = f"{label_sku}（{first_name}）" if first_name else label_sku
    summary_md = (
        f"### 📦 【{title_disp}】の確定売上・売れ数レポート（{period_label}）\n"
        f"- **販売金額合計**：**¥{tot_amt:,}** ／ **販売数量**：**{tot_qty:,} 個**（**{n_cust:,} 社・{n_skus:,} 品番**）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年同期比**：**{yoy_s}**（前年 ¥{ly_amt:,} / {ly_qty:,}個）\n"
        f"- **並び順**：**{sort_lbl}**（下のタブで商品別・会社別・クロス内訳を切替／Excelは全シート一括出力）"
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
    nb_md = (
        f"# 商品・カテゴリ 確定売上レポート：{title_disp}（{period_label}）\n"
        f"- 販売金額: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 粗利: ¥{tot_prof:,}（{mgn_s}） / 前年比: {yoy_s} / {n_cust:,}社・{n_skus:,}品番\n\n"
        f"## 1. 商品別（{sort_lbl}）\n{_df_to_simple_md(prod_df, max_rows=50)}\n\n"
        f"## 2. 会社別（{sort_lbl}）\n{_df_to_simple_md(cust_df, max_rows=50)}\n\n"
        f"## 3. 会社×商品 クロス内訳\n{_df_to_simple_md(cross_df, max_rows=80)}"
    )
    primary_df = tabs[0][1] if tabs else pd.DataFrame()
    return {
        "title": f"{label_sku}_売上売れ数レポート",
        "summary_md": summary_md,
        "summary_rows": summary_rows,
        "df": primary_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_customer_sales_query(
    cust_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, est_cust_rank_map=None, norm_comp_fn=None, sort_by="sales",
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
        if sort_by == "qty":
            prod_df = prod_df.sort_values(["当年数量", "当年売上"], ascending=[False, False])
        elif sort_by == "diff_asc":
            prod_df = prod_df.sort_values("増減額", ascending=True)
        elif sort_by == "diff_desc":
            prod_df = prod_df.sort_values("増減額", ascending=False)
        else:
            prod_df = prod_df.sort_values(["当年売上", "当年数量"], ascending=[False, False])
        prod_df = prod_df.reset_index(drop=True)
        prod_df.insert(0, "順位", range(1, len(prod_df) + 1))
        prod_df = prod_df[["順位", "商品コード", "商品名", "当年数量", "当年売上", "前年売上", "増減額", "前年比", "当年粗利"]]

    m_trend = cur_df.groupby("年月", as_index=False).agg(数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum")).sort_values("年月").reset_index(drop=True) if not cur_df.empty else pd.DataFrame()
    c_rk = (est_cust_rank_map or {}).get(c_raw) or ((est_cust_rank_map or {}).get(norm_comp_fn(c_raw)) if norm_comp_fn else "") or "未設定"
    summary_md = (
        f"### 🏢 【{c_raw}】の売上分析（{period_label}）\n"
        f"- **販売金額**：**¥{tot_amt:,}**（数量：**{tot_qty:,} 個** ／ 加盟店ランク：`{c_rk}`）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年同期比**：**{yoy_s}**（前年 ¥{ly_amt:,} ／ 差額 {tot_amt - ly_amt:+,}円）"
    )
    tabs = [("📦 購入商品別（売れ順）", prod_df)]
    if not m_trend.empty:
        tabs.append(("📅 月別推移", m_trend))
    nb_md = (
        f"# 得意先別 確定売上レポート：{c_raw}（{period_label}）\n"
        f"- 販売金額: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 粗利: ¥{tot_prof:,}（{mgn_s}） / 前年比: {yoy_s}\n\n"
        f"## 購入商品別 前年比較\n{_df_to_simple_md(prod_df, max_rows=60)}"
    )
    return {
        "title": f"{c_raw}_売上分析",
        "summary_md": summary_md,
        "summary_rows": [("得意先名", c_raw), ("期間", period_label), ("販売金額", tot_amt), ("販売数量", tot_qty), ("粗利額", tot_prof), ("粗利率", mgn_s), ("前年比", yoy_s)],
        "df": prod_df,
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_staff_summary_query(
    staff_name, df, s_ym, e_ym, ly_s_ym, ly_e_ym, period_label,
    *, staff_target_master=None, valid_ym=None, sort_by="sales", axes=None, exclude_smilekids=False,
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

    # 会社別（売れ順 or ダウン順）
    c_cur = cur_df.groupby("得意先名", as_index=False).agg(数量=("数量", "sum"), 当年売上=("金額", "sum"), 当年粗利=("粗利額", "sum")) if not cur_df.empty else pd.DataFrame(columns=["得意先名", "数量", "当年売上", "当年粗利"])
    c_ly = ly_df.groupby("得意先名", as_index=False).agg(前年売上=("金額", "sum")) if not ly_df.empty else pd.DataFrame(columns=["得意先名", "前年売上"])
    cust_df = pd.merge(c_cur, c_ly, on="得意先名", how="outer").fillna(0)
    if not cust_df.empty:
        for ci in ("数量", "当年売上", "当年粗利", "前年売上"):
            cust_df[ci] = cust_df[ci].astype(int)
        cust_df["増減額"] = cust_df["当年売上"] - cust_df["前年売上"]
        cust_df["前年比"] = cust_df.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        if sort_by == "diff_asc":
            cust_df = cust_df.sort_values("増減額", ascending=True)
        elif sort_by == "diff_desc":
            cust_df = cust_df.sort_values("増減額", ascending=False)
        elif sort_by == "qty":
            cust_df = cust_df.sort_values(["数量", "当年売上"], ascending=[False, False])
        else:
            cust_df = cust_df.sort_values(["当年売上", "数量"], ascending=[False, False])
        cust_df = cust_df.reset_index(drop=True)
        cust_df.insert(0, "順位", range(1, len(cust_df) + 1))

    # 商品別（売れ順）
    if not cur_df.empty:
        prod_df = cur_df.groupby("商品コード", as_index=False).agg(商品名=("商品名", "last"), 数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique"))
        prod_df["粗利率"] = prod_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        prod_df = prod_df.sort_values(["数量", "販売金額"] if sort_by == "qty" else ["販売金額", "数量"], ascending=[False, False]).reset_index(drop=True)
        prod_df.insert(0, "順位", range(1, len(prod_df) + 1))
    else:
        prod_df = pd.DataFrame()

    sort_lbl = {"diff_asc": "前年比ダウン大きい順", "diff_desc": "前年比アップ大きい順", "qty": "売れ数（数量）多い順"}.get(sort_by, "売上金額高い順")
    st_lbl = f"{staff_name} 担当" if staff_name else "全社"
    summary_md = (
        f"### 👤 【{st_lbl}】の業績レポート（{period_label}）\n"
        f"- **確定売上**：**¥{tot_amt:,}**（数量：**{tot_qty:,} 個**） ／ **期間目標**：¥{tgt_amt:,}（達成率：**{ach_s}**）\n"
        f"- **粗利額（粗利率）**：**¥{tot_prof:,}（{mgn_s}）** ／ **前年比**：**{yoy_s}**（前年差 {tot_amt - ly_amt:+,}円）\n"
        f"- **並び順**：**{sort_lbl}**"
    )
    tabs = [("📦 商品別", prod_df), ("🏢 会社別", cust_df)] if (axes and axes[0] == "product") else [("🏢 会社別", cust_df), ("📦 商品別", prod_df)]
    tabs = [(t, d) for t, d in tabs if not d.empty]
    nb_md = (
        f"# 業績レポート：{st_lbl}（{period_label}）\n"
        f"- 売上: ¥{tot_amt:,} / 数量: {tot_qty:,}個 / 目標: ¥{tgt_amt:,}（{ach_s}） / 前年比: {yoy_s}\n\n"
        f"## 会社別（{sort_lbl}）\n{_df_to_simple_md(cust_df, max_rows=50)}\n\n"
        f"## 商品別\n{_df_to_simple_md(prod_df, max_rows=50)}"
    )
    return {
        "title": f"{st_lbl}_業績レポート",
        "summary_md": summary_md,
        "summary_rows": [("対象", st_lbl), ("期間", period_label), ("確定売上", tot_amt), ("販売数量", tot_qty), ("期間目標", tgt_amt), ("達成率", ach_s), ("前年比", yoy_s)],
        "df": tabs[0][1] if tabs else pd.DataFrame(),
        "tabs": tabs,
        "draft_text": "",
        "notebook_md": nb_md,
    }


def execute_inventory_query(exact_skus, prefix_skus, *, product_keywords=None, logi_inv_map, yayoi_kakuho_map, hacchu_master_map, jan_title_dict):
    """指定商品（品番・シリーズ・日本語キーワード／未指定時はアラート上位）の在庫・確保数・入荷予定を抽出"""
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hc = hacchu_master_map or {}
    jt = jan_title_dict or {}

    all_keys = sorted(set(logi.keys()) | set(yayoi.keys()) | set(hc.keys()))
    target_skus = list(exact_skus or [])
    for _, hits in (prefix_skus or []):
        for h in hits:
            if h not in target_skus:
                target_skus.append(h)
    if product_keywords:
        kws_n = [_norm_search_text(k) for k in product_keywords if _norm_search_text(k)]
        for sk in all_keys:
            blob = _norm_search_text(f"{sk} {jt.get(sk, '')} {(logi.get(sk) or {}).get('name', '')}")
            if all(k in blob for k in kws_n) and sk not in target_skus:
                target_skus.append(sk)

    pool = target_skus if target_skus else all_keys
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

    hdr_lbl = " / ".join(product_keywords or target_skus[:5]) if (product_keywords or target_skus) else "確保割れ・要発注アラート品目"
    summary_md = f"### 🏭 在庫・確保状況（対象：{hdr_lbl} ／ **{len(res_df):,} 品番**）"
    return {
        "title": "在庫・確保状況抽出",
        "summary_md": summary_md,
        "summary_rows": [("対象", hdr_lbl), ("該当品番数", len(res_df))],
        "df": res_df,
        "tabs": [("🏭 在庫・確保状況", res_df)],
        "draft_text": "",
        "notebook_md": f"# 在庫・確保状況レポート\n\n{_df_to_simple_md(res_df, max_rows=50)}",
    }


@st.cache_data(show_spinner=False, max_entries=1)
def _build_ai_search_index_cached(df_len, jan_len, _df, _jan_title_dict):
    """商品名・品番の正規化検索インデックスを1回だけキャッシュ構築（売上分析画面と完全同一基準）"""
    sku_norm_pairs = []
    pname_norm_pairs = []
    if _df is not None and not _df.empty:
        p_map = _df.dropna(subset=["商品コード"]).groupby("商品コード")["商品名"].apply(
            lambda s: " ".join(s.dropna().astype(str).unique())
        ).to_dict()
        for sk, p_blob in p_map.items():
            jt_nm = str((_jan_title_dict or {}).get(sk, "") or "")
            sku_norm_pairs.append((sk, _norm_search_text(f"{sk} {p_blob} {jt_nm}")))
        for pn in _df["商品名"].dropna().astype(str).unique():
            pname_norm_pairs.append((pn, _norm_search_text(pn)))
    for sk, jt_nm in (_jan_title_dict or {}).items():
        if jt_nm:
            sku_norm_pairs.append((sk, _norm_search_text(f"{sk} {jt_nm}")))
    all_norms = list({b for _, b in sku_norm_pairs} | {b for _, b in pname_norm_pairs})
    return sku_norm_pairs, pname_norm_pairs, all_norms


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
            <div style="font-size:18px; font-weight:800;">🤖 AI営業アシスタント（チャットデータ抽出・実務Excel一括作成）</div>
            <div style="font-size:12px; color:#bfdbfe; margin-top:2px;">
                🆓 完全無料・🔒 社外送信ゼロ ｜ 品番だけでなく <b>「緊急トイレ」「防災ライト」等の商品名検索</b>・<b>商品別＆会社別同時出力</b>・<b>多シート整形Excel</b> に対応（売上分析画面と1円単位で完全一致）
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    sku_norm_pairs, pname_norm_pairs, all_prod_norms = _build_ai_search_index_cached(
        len(df), len(jan_title_dict or {}), df, jan_title_dict
    )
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

    st.caption("💡 日本語で自由に指示できます（例：「`先月の緊急トイレの売れ数を商品別と会社別で出して`」「`〇〇商事の現状の価格登録を出して（10%値上げ試算）`」「`ABO-08の今年度の全体販売金額を出して`」）")
    qc1, qc2, qc3, qc4, qc5 = st.columns(5)
    quick_trigger = None
    with qc1:
        if st.button("🚽 先月の緊急トイレ（商品別＋会社別）", use_container_width=True, key="ai_q_toilet"):
            quick_trigger = "先月の緊急トイレの売れ数を商品別と会社別で出して"
    with qc2:
        if st.button("🏷️ 値上げ用・社別現状価格", use_container_width=True, key="ai_q_price"):
            sample_c = next((k[0] for k in (member_cust_sku_map or {}).keys() if k and k[0]), all_customers[0] if all_customers else "")
            if sample_c:
                quick_trigger = f"{sample_c} の現状の価格登録データを出して（10%値上げ試算付き）"
    with qc3:
        if st.button("👤 自分の達成＆売上ランキング", use_container_width=True, key="ai_q_staff"):
            st_who = active_bookmark_staff or (cached_staff_list[0] if cached_staff_list else "")
            quick_trigger = f"{st_who} の今月の達成率と売上を会社別と商品別で出して" if st_who else "今月の全社売上を会社別と商品別で出して"
    with qc4:
        if st.button("🏭 在庫アラート一覧", use_container_width=True, key="ai_q_inv"):
            quick_trigger = "確保割れ・要発注の在庫アラートを一覧で出して"
    with qc5:
        if st.button("🧹 履歴クリア", use_container_width=True, key="ai_q_clear"):
            st.session_state["ai_ast_history"] = []
            st.rerun()

    with st.expander("🎯 会社名・品番をプルダウンから選んで一発抽出する", expanded=False):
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
                quick_trigger = f"{pick_sku} の今年度の全体販売金額を商品別と会社別で出して"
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

    user_prompt = st.chat_input("日本語で指示してください（例：先月の緊急トイレの売れ数を商品別と会社別で出して）")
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
            product_name_norms=all_prod_norms,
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
                    sort_by=parsed["sort_by"],
                )
                result["alt_customers"] = cand_customers[1:6]
            else:
                result = {
                    "title": "会社名未特定",
                    "summary_md": "⚠️ 会社名を特定できませんでした。会社名の一部を含めて入力するか、上の **「🎯 会社名・品番をプルダウンから選んで一発抽出」** から選んでみてください！",
                    "df": pd.DataFrame(),
                    "tabs": [],
                    "draft_text": "",
                    "notebook_md": "",
                }
        elif intent == "product_sales":
            result = execute_product_sales_query(
                parsed["exact_skus"], parsed["prefix_skus"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                product_keywords=parsed["product_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sort_by=parsed["sort_by"],
                axes=parsed["axes"],
                jan_title_dict=jan_title_dict,
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if cand_customers:
                result["alt_customers"] = cand_customers[1:6]
        elif intent == "customer_sales":
            result = execute_customer_sales_query(
                cand_customers[0], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                est_cust_rank_map=est_cust_rank_map,
                norm_comp_fn=_norm_comp_key_strict,
                sort_by=parsed["sort_by"],
            )
            result["alt_customers"] = cand_customers[1:6]
        elif intent == "inventory":
            result = execute_inventory_query(
                parsed["exact_skus"], parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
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
                sort_by=parsed["sort_by"],
                axes=parsed["axes"],
                exclude_smilekids=parsed["exclude_smilekids"],
            )

        st.session_state["ai_ast_history"].append({
            "query": active_prompt,
            "parsed": parsed,
            "result": result,
            "ts": _now_jst_safe().strftime("%H:%M:%S"),
        })
        if len(st.session_state["ai_ast_history"]) > 8:
            st.session_state["ai_ast_history"] = st.session_state["ai_ast_history"][-8:]

    if not st.session_state["ai_ast_history"]:
        st.info("👆 上の「🚽 先月の緊急トイレ（商品別＋会社別）」などを押すか、下のチャット欄に自由に指示してみてください！")
    else:
        for h_idx, item in enumerate(st.session_state["ai_ast_history"]):
            with st.chat_message("user"):
                st.markdown(f"**{item['query']}**  `({item['ts']})`")
            res = item["result"]
            with st.chat_message("assistant"):
                st.markdown(res.get("summary_md", ""))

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

                tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
                if tabs_data:
                    excel_bytes = generate_multisheet_excel_bytes(
                        [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or f"シート{i+1}", td) for i, (tl, td) in enumerate(tabs_data)],
                        summary_rows=res.get("summary_rows"),
                    )
                    b_c1, b_c2 = st.columns([1.8, 3.2])
                    with b_c1:
                        st.download_button(
                            f"📥 実務用Excel（全{len(tabs_data)}シート＋サマリー）を保存",
                            data=excel_bytes,
                            file_name=f"{res.get('title', '抽出レポート')}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            type="primary",
                            use_container_width=True,
                            key=f"ai_dl_xlsx_{h_idx}",
                        )
                    if len(tabs_data) == 1:
                        render_universal_table(tabs_data[0][1].head(300), max_h=400)
                    else:
                        ui_tabs = st.tabs([tl for tl, _ in tabs_data])
                        for ti, (_, t_df) in enumerate(tabs_data):
                            with ui_tabs[ti]:
                                render_universal_table(t_df.head(300), max_h=400)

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
