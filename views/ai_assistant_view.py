# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント（完全無料・APIキー不要・社外送信ゼロ）
営業スタッフが日本語で指示するだけで、売上30万行・社別登録価格・在庫マスタから
1円・1個単位で正確な確定集計・営業所見＆次の一手・営業会議用PowerPoint(.pptx)・グラフ付き多シートExcelを即座に生成する。
"""
from datetime import datetime
import io
import numbers
import os
import re
import unicodedata

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
try:
    import plotly.graph_objects as go
except Exception:
    go = None
import streamlit as st

from core.chat_datagen import (
    build_bulk_stock_check_df,
    build_price_change_preview_rows,
    fuzzy_match_skus_by_jp_name,
    parse_natural_order_or_price_text,
    to_hiragana_norm,
)
from core.inventory_calc import (
    compute_pseudo_rt_sku_stock,
    evaluate_four_source_freshness,
    record_and_verify_rt_stock_log,
    sanitize_b2b_orders_for_rt_stock,
)
from core.normalizers import (
    _exclude_smilekids_cust,
    _now_jst_safe,
    clean_num,
    normalize_target_staff_name,
)
from exports.assistant_pptx_export import generate_sales_assistant_pptx_bytes
from views.ai_ace_engines import (
    build_customer_ace_dossier,
    execute_cross_sell_basket_query,
    execute_price_dispersion_audit_query,
    execute_seasonal_preview_query,
    execute_trend_both_query,
    render_clickable_ai_table,
    render_customer_ace_dossier_panel,
)
from views.ai_deepdive_panel import (
    build_multi_sku_comparison,
    render_inline_sku_and_cust_inspector,
    render_multi_cust_compare_tab,
    render_multi_sku_compare_tab,
    render_sku_oneclick_tab,
)
from views.stock_chat_card import render_instant_stock_chat_card
from views.proposals_view import (
    PROPOSAL_POINT_MAP,
    PROPOSAL_STATUS_LIST,
    _count_unindexed_local_proposal_files,
    _fetch_proposal_file_from_gdrive,
    _get_proposal_stale_days,
    _get_proposal_ym,
    build_proposals_notebook_markdown,
    find_proposal_attachments_all,
    load_saved_proposals,
    merge_and_save_proposals,
    render_excel_sheet_native_preview,
    render_pdf_inline_preview,
    render_proposal_detail_panel,
    render_proposal_tree_table,
    scan_and_rebuild_proposals_drive_cache,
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


def _shift_ym_months(ym_str, delta_months):
    if not ym_str or len(ym_str) < 7:
        return ym_str
    total = int(ym_str[:4]) * 12 + (int(ym_str[5:7]) - 1) + int(delta_months)
    yy, mm = divmod(total, 12)
    return f"{yy:04d}年{mm + 1:02d}月"


def _has_explicit_period(query):
    """クエリに明示的な期間指定が含まれているか判定（深掘り時の期間引き継ぎ用）"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    if re.search(r'(?:20\d{2}\s*[年/\-]|(?<!\d)(?:1[0-2]|0?[1-9])\s*月)', q):
        return True
    return any(k in q for k in (
        "今月", "当月", "最新月", "先月", "前月", "昨年度", "前期", "昨年", "去年",
        "今年度", "当期", "今期", "期首から", "直近", "過去", "1年間", "ここ1年", "この1年",
        "ここ半年", "この半年", "半年", "ここ3ヶ月", "ここ3か月", "全期間", "全データ", "通算", "これまで",
    ))


def _extract_top_n(query):
    """「上位10」「TOP10」「トップ5」「10社まで」等から表示件数上限を抽出する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    pats = [
        r'(?:上位|TOP|top|Top|トップ|ベスト)\s*(\d{1,3})\s*(?:社|品番|品目|件|商品|個)?',
        r'(\d{1,3})\s*(?:位まで|件まで|社まで|品番まで|品目まで|商品まで)',
    ]
    for pt in pats:
        m = re.search(pt, q)
        if m:
            v = int(m.group(1))
            if 1 <= v <= 100:
                return v
    return None


def _extract_rank_reference(query):
    """「1位の会社」「2位の得意先」「1位の品番」等の順位参照を (target_kind, 0-based index) で抽出"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    m_c = re.search(r'(\d{1,2})\s*位の?\s*(?:会社|得意先|取引先|客先|社)', q)
    if m_c:
        idx = int(m_c.group(1)) - 1
        if 0 <= idx < 20:
            return ("customer", idx)
    m_p = re.search(r'(\d{1,2})\s*位の?\s*(?:商品|品番|機種|アイテム)', q)
    if m_p:
        idx = int(m_p.group(1)) - 1
        if 0 <= idx < 20:
            return ("product", idx)
    return (None, None)


def _parse_period_from_query(query, valid_ym, latest_ym, fiscal_year, default_mode="fy"):
    """日本語クエリから (s_ym, e_ym, ly_s_ym, ly_e_ym, period_label) を抽出する純粋関数"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    v_ym = sorted([str(x).strip() for x in (valid_ym or []) if str(x).strip()])
    lat = latest_ym or (v_ym[-1] if v_ym else _now_jst_safe().strftime("%Y年%m月"))
    lat_y, lat_m = int(lat[:4]), int(lat[5:7])
    fy = int(fiscal_year) if fiscal_year else (lat_y if lat_m >= 7 else lat_y - 1)

    def _make_ret(s_ym, e_ym, label):
        return s_ym, e_ym, _shift_ym_years(s_ym, -1), _shift_ym_years(e_ym, -1), label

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

    m_ym = re.search(r'(20\d{2})\s*[年/\-]\s*(1[0-2]|0?[1-9])\s*月?', q)
    if m_ym:
        ym = f"{int(m_ym.group(1)):04d}年{int(m_ym.group(2)):02d}月"
        return _make_ret(ym, ym, f"{ym}（単月）")

    m_fy = re.search(r'(20\d{2})\s*年度', q)
    if m_fy:
        yy = int(m_fy.group(1))
        return _make_ret(f"{yy:04d}年07月", f"{yy + 1:04d}年06月", f"{yy}年度（{yy}年07月〜{yy + 1}年06月）")
    m_yr = re.search(r'(20\d{2})\s*年(?!\s*\d)', q)
    if m_yr:
        yy = int(m_yr.group(1))
        return _make_ret(f"{yy:04d}年01月", f"{yy:04d}年12月", f"{yy}年（1〜12月）")

    m_only = re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*月(?:度|分)?', q)
    if m_only:
        mm = int(m_only.group(1))
        yy = lat_y if mm <= lat_m else (lat_y - 1)
        ym = f"{yy:04d}年{mm:02d}月"
        return _make_ret(ym, ym, f"{ym}（単月）")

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
    if any(k in q for k in ("直近1年", "過去1年", "1年間", "ここ1年", "この1年", "直近12ヶ月", "直近12か月")):
        s_ym = _shift_ym_months(lat, -11)
        return _make_ret(s_ym, lat, f"直近12ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("直近6ヶ月", "直近6か月", "過去6ヶ月", "ここ半年", "この半年", "半年")):
        s_ym = _shift_ym_months(lat, -5)
        return _make_ret(s_ym, lat, f"直近6ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("直近3ヶ月", "直近3か月", "過去3ヶ月", "ここ3ヶ月", "ここ3か月")):
        s_ym = _shift_ym_months(lat, -2)
        return _make_ret(s_ym, lat, f"直近3ヶ月（{s_ym}〜{lat}）")
    if any(k in q for k in ("全期間", "全データ", "通算", "これまで")):
        s_ym = v_ym[0] if v_ym else lat
        return _make_ret(s_ym, lat, f"全期間（{s_ym}〜{lat}）")

    if default_mode == "month":
        return _make_ret(lat, lat, f"{lat}（当月）")
    if default_mode == "1y":
        s_ym = _shift_ym_months(lat, -11)
        return _make_ret(s_ym, lat, f"直近12ヶ月（{s_ym}〜{lat}）")
    return _make_ret(f"{fy:04d}年07月", lat, f"当期累計（{fy}年07月〜{lat}）")


def _sku_matches_prefix_strict(sku_up, prefix_up):
    """
    SKU前方一致の厳密境界判定：
    例：prefix_up="ADS-001" は ADS-001 / ADS-001BK / ADS-001WH / ADS-001-BK のみ一致。
    直後に数字が続く別品番（ADS-0010 / ABO-28100 等）は絶対に混ぜない！
    """
    if not sku_up or not prefix_up or not sku_up.startswith(prefix_up):
        return False
    p_len = len(prefix_up)
    if len(sku_up) == p_len:
        return True
    nxt = sku_up[p_len]
    if prefix_up[-1].isdigit():
        return (not nxt.isdigit()) and (nxt.isalpha() or nxt in ("-", "_"))
    return True


def _extract_skus_from_query(query, all_skus):
    """クエリ文から英数字の商品コード候補（完全一致／厳密境界シリーズ前方一致）を抽出する純粋関数"""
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
                pref_hits = [
                    orig for up_k, orig in sku_set.items()
                    if _sku_matches_prefix_strict(up_k, tok) or _sku_matches_prefix_strict(up_k, alt_tok)
                ]
                if pref_hits:
                    label = alt_tok if (alt_tok != tok and any(_sku_matches_prefix_strict(k, alt_tok) for k in sku_set)) else tok
                    matched_prefix.append((label, sorted(pref_hits)))
    return matched_exact, matched_prefix


def _is_bounded_customer_match(q_nfkc, token):
    """
    短い会社名（4文字以下）が商品名カタカナ・英数字の途中（例：「ダンボールストッカー」内の「ダン」「カー」等）
    に誤一致して商品名を破壊するのを防ぐ境界チェック。
    """
    if not token:
        return False
    if len(token) >= 5:
        return True
    q_low = unicodedata.normalize("NFKC", str(q_nfkc or "")).lower()
    t_low = unicodedata.normalize("NFKC", str(token)).lower()
    if not t_low:
        return False

    def _char_class(ch):
        if not ch:
            return ""
        if ("\u30A0" <= ch <= "\u30FF") or ch == "ー":
            return "KATA"
        if ("a" <= ch <= "z") or ("0" <= ch <= "9"):
            return "ALNUM"
        return "OTHER"

    first_cls = _char_class(t_low[0])
    last_cls = _char_class(t_low[-1])
    start = 0
    while True:
        idx = q_low.find(t_low, start)
        if idx < 0:
            return False
        prev_ch = q_low[idx - 1] if idx > 0 else ""
        next_ch = q_low[idx + len(t_low)] if (idx + len(t_low)) < len(q_low) else ""
        left_ok = (first_cls == "OTHER") or (_char_class(prev_ch) != first_cls)
        right_ok = (last_cls == "OTHER") or (_char_class(next_ch) != last_cls)
        if left_ok and right_ok:
            return True
        start = idx + 1


def _clean_query_for_fuzzy(raw_query):
    """
    あいまい検索用にストップワード・記号・トークン前後端の助詞だけを安全に除去する。
    ※「はさみ」「まごの手」「ドアのぶ」等の語中ひらがなは絶対に削らない！
    """
    s = unicodedata.normalize("NFKC", str(raw_query or ""))
    for sp in _QUERY_STOP_PHRASES:
        s = s.replace(sp, " ")
    s = re.sub(r'(?:ありますか|ありませんか|あるかな|あるか|ある|ですか|ますか)(?=$|[\s\u3000?!！？、。])', ' ', s)
    chunks = re.split(r'[\s\u3000,、。・/／「」『』（）()【】?!！？]+', s)
    out = []
    for ch in chunks:
        tok = re.sub(r'[のをとがにはでもへや]+$', '', ch.strip())
        # 先頭助詞は直後が漢字・カタカナ・英数字のときのみ剥ぐ（「はさみ」「のれん」等のひらがな語頭は絶対保護！）
        tok = re.sub(r'^[のをとがにはでもへや]+(?=[一-龠々ァ-ヶーA-Za-z0-9])', '', tok)
        if len(tok) >= 2:
            out.append(tok)
    return " ".join(out).strip()


def _extract_customers_from_query(query, all_customers, product_name_norms=None):
    """クエリ文から取引先名候補を長さ優先・完全一致・括弧除去ベース名一致で抽出する純粋関数"""
    q_nfkc_orig = unicodedata.normalize("NFKC", str(query or ""))
    q_norm = _norm_text_for_match(query)
    if not q_norm:
        return []
    base_stop_words = {
        "商品", "全体", "全社", "今年度", "昨年度", "今月", "先月", "当月", "前月", "現状", "価格", "登録",
        "値上げ", "売上", "販売", "金額", "在庫", "確保", "担当", "自分", "会社", "得意先", "取引先",
        "前年", "直近", "売れ数", "数量", "商品別", "会社別", "得意先別", "月別", "防災", "緊急", "新商品", "提案",
        "ダンボール", "段ボール", "ストッカー", "アラーム", "ライト", "トイレ", "ブザー", "チェッカー",
    }
    scored = []
    seen_orig = set()
    for orig in (all_customers or []):
        o_str = str(orig or "").strip()
        if not o_str or o_str in seen_orig:
            continue
        seen_orig.add(o_str)
        c_norm = _norm_text_for_match(o_str)
        c_core = _strip_corp_suffix(c_norm)
        # 括弧付き支店・カテゴリ名（「アマゾンベンダー（アクセサリー）」「和気産業株式会社(東京店)」）のベース名も照合
        o_no_paren = re.sub(r'[（(][^）)]*[）)]', '', unicodedata.normalize("NFKC", o_str))
        c_base = _strip_corp_suffix(_norm_text_for_match(o_no_paren))
        if not c_core or len(c_core) < 2:
            continue
        if c_norm and c_norm in q_norm and (len(c_norm) >= 4 or _is_bounded_customer_match(q_nfkc_orig, c_norm)):
            scored.append((1000 + len(c_norm), o_str))
        elif c_core not in base_stop_words and c_core in q_norm and _is_bounded_customer_match(q_nfkc_orig, c_core):
            scored.append((600 + len(c_core), o_str))
        elif c_base and len(c_base) >= 3 and c_base not in base_stop_words and c_base in q_norm and _is_bounded_customer_match(q_nfkc_orig, c_base):
            scored.append((550 + len(c_base), o_str))

    if not scored:
        q_nfkc = unicodedata.normalize("NFKC", str(query or ""))
        strong_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)(?:株式会社|会社|商事|電機|工業|産業|社|様|御中|の(?:現状|価格|登録|値上げ))',
            q_nfkc,
        )
        # 「アマゾンベンダー で 提案したらいい」「〇〇で新商品」等の助詞「で/に/へ/向け」ヒントも取得
        ctx_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)\s*(?:で|に|へ|向け)\s*(?:提案|未導入|未提案|新商品|売れ|おすすめ|価格|値上げ)',
            q_nfkc,
        )
        ambig_hints = re.findall(
            r'([ァ-ヶー一-龠A-Za-z0-9]{2,14}?)の(?:売上|推移|前年|売れ数|販売)',
            q_nfkc,
        )
        p_norms = product_name_norms or []
        hint_pairs = [(h, True) for h in strong_hints] + [(h, False) for h in ctx_hints] + [(h, False) for h in ambig_hints]
        for hint, is_strong in hint_pairs:
            h_core = _strip_corp_suffix(_norm_text_for_match(hint))
            if len(h_core) < 2 or h_core in base_stop_words:
                continue
            if (not is_strong) and p_norms:
                h_search = _norm_search_text(hint)
                if h_search and (
                    any(h_search in pn for pn in p_norms)
                    or any(m in h_search for m in ("防災", "緊急", "トイレ", "ライト", "ランタン", "ろうそく", "線香"))
                ):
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
    "自社拠点", "スマイルキッズ除外", "自社除外", "スマイルキッズを除", "スマイルキッズ",
    "パワーポイント", "パワポ", "スライド資料", "会議資料", "営業会議資料", "提案資料", "営業資料", "スライド", "レポート", "pptx", "PPTX",
    "直近12ヶ月", "直近12か月", "直近6ヶ月", "直近6か月", "直近3ヶ月", "直近3か月", "直近1年", "過去1年", "過去6ヶ月", "過去3ヶ月", "1年間", "ここ1年", "この1年", "ここ半年", "この半年", "ここ3ヶ月", "ここ3か月", "半年", "直近", "過去",
    "今年度", "昨年度", "昨年年度", "当期累計", "前期累計", "全期間", "全データ", "期首から", "これまで",
    "今月", "当月", "先月", "前月", "最新月", "昨年", "去年", "当期", "今期", "前期", "通算",
    "現状の価格登録", "価格登録データ", "現状登録価格", "登録価格", "価格登録", "価格改定", "価格表",
    "単価バラつき", "単価ばらつき", "単価格差", "価格統制", "安売り", "安く売って", "卸単価が安",
    "一緒に売れる", "ついで買い", "セット売れ", "セット提案", "併売", "クロスセル", "合わせ買い",
    "季節先取り", "ヒット予告", "来月売れる", "再来月売れる", "来月の売れ筋", "季節予告", "先行案内",
    "商談準備", "商談ブリーフ", "1分ブリーフ", "明日の商談", "商談前", "攻略カルテ",
    "値上げ試算", "値上げ案内", "値上げ", "ランク価格", "ロット単価", "最低下代", "下代", "単価", "価格",
    "全体販売金額", "販売金額", "売上金額", "売上合計", "売上推移", "売上実績", "売上分析", "売上",
    "売れ数", "売れ筋", "販売数量", "出荷数", "数量", "個数",
    "粗利率が低い", "粗利率低い", "粗利率が高い", "粗利率高い", "利益率が低い", "利益率が高い",
    "低粗利", "高粗利", "薄利", "粗利率順", "利益率順", "粗利額順", "利益額順", "粗利順", "粗利額", "粗利率", "粗利", "利益率", "利益額", "利益", "原価",
    "前年同期比", "前年実績", "前年比", "前年差", "前年", "達成率", "目標", "着地見込", "未出荷",
    "商品別", "品番別", "機種別", "会社別", "得意先別", "取引先別", "客先別", "担当者別", "担当別", "月別", "クロス",
    "ランキング", "サマリー", "一覧", "内訳", "詳細", "推移", "比較", "分析", "状況", "確認したい", "調べたい", "チェックしたい", "確認して", "チェックして", "調べて", "確認", "全社", "全体", "全て", "すべて", "全部",
    "上がったところ", "下がったところ", "伸びたところ", "落ちたところ", "増えたところ", "減ったところ",
    "落ちている", "落ちてる", "落ちた", "下がっている", "下がってる", "下がった", "伸びている", "伸びてる", "伸びた", "上がっている", "上がってる", "上がった", "増えた", "減った", "急落", "急伸", "爆売れ", "ところ",
    "ダウン", "アップ", "減少", "増加", "上位", "トップ", "ベスト", "TOP",
    "今日の作戦", "営業作戦", "ブリーフィング", "朝会", "御用聞き", "リピート切れ", "注文が止まってる", "止まってる", "買い忘れ", "定期発注",
    "その中で", "この中で", "そのうち", "このうち", "さらに", "続けて", "これの", "それを", "さっきの", "今の", "同じ条件", "追加で",
    "絞り込んで", "絞り込み", "絞って", "除外して", "詳しく", "深掘りして", "深掘り", "掘り下げて", "掘り下げ", "並べ替えて", "並べ替え", "並び替えて", "並び替え",
    "未導入", "横展開", "提案候補", "見比べて", "見比べ", "比べて", "比較して", "比較", "並べて", "カルテ", "提案したらいい", "提案していない", "提案してない", "未提案", "まだ提案",
    "提案してるけど", "提案しているけど", "提案済みなのに", "提案済なのに", "提案したのに", "提案済み", "提案してる", "提案している",
    "導入していない", "導入してない", "買っていない", "買ってない", "未採用", "何を提案", "提案すべき", "提案ネタ", "提案商品", "提案する", "提案",
    "新商品", "新製品", "新作", "新規商品", "売れていない", "売れてない", "動いていない", "動いてない", "売れない", "苦戦", "おすすめ", "オススメ",
    "在庫アラート", "確保割れ", "要発注", "フリー在庫", "入荷予定", "未検品在庫", "在庫状況", "在庫確認", "在庫数", "確保数", "発注点", "未検品", "在庫", "確保", "発注", "欠品", "入荷", "即納", "納期", "いつ入る", "何個ある", "いくつある", "いける", "行ける", "足りる", "出せる",
    "Excel", "excel", "EXCEL", "エクセル", "データ", "資料", "ファイル", "メール", "下書き", "試算付き", "試算",
    "出して下さい", "出してください", "教えてください", "作って下さい", "作ってください", "まとめてください", "見せてください",
    "出して", "教えて", "作って", "まとめて", "見せて", "知りたい", "見たい", "ほしい", "欲しい", "お願い", "ください", "下さい", "したい", "できる",
    "商品", "品番", "機種", "会社", "得意先", "取引先", "客先", "担当", "自分", "私", "マイ担当", "営業",
    "売れ順", "売上順", "数量順", "金額順", "多い順", "高い順", "低い順", "順", "のみ", "だけ", "関連", "シリーズ", "カテゴリ",
    "以下", "未満", "以上", "超え", "より少ない", "より多い", "より低い", "より高い", "下回る", "上回る", "以内",
], key=len, reverse=True)

# 営業現場でよく使われる言い換え・修飾語グループ（例：「防災トイレ」「ダンボールストッカー」「ドアノブレバー」）
_SYNONYM_GROUPS = [
    ("防災", "緊急", "災害", "非常", "非常用", "災害用", "簡易", "携帯", "避難"),
    ("ダンボール", "段ボール", "だんぼーる"),
    ("ドアノブレバー", "ドアレバー", "ドアノブ"),
    ("ろうそく", "ローソク", "ロウソク", "キャンドル"),
    ("線香", "せんこう", "お線香"),
    ("ライト", "ランタン", "懐中電灯", "ランプ"),
    ("電池", "乾電池", "バッテリー"),
    ("ウォーター", "給水", "水のう"),
    ("はさみ", "ハサミ", "鋏"),
    ("しっぷ", "シップ", "湿布"),
    ("まごの手", "孫の手", "まごのて"),
    ("ほこり", "ホコリ", "埃"),
    ("すべり止め", "滑り止め", "スベリ止め"),
    ("マグネット", "磁石", "まぐねっと"),
]


def _get_synonym_group(word):
    wn = _norm_search_text(word)
    for grp in _SYNONYM_GROUPS:
        if any(_norm_search_text(g) == wn for g in grp):
            return grp
    return None


def _split_compound_jp(word):
    """複合語を文字種境界や既知修飾語接頭辞で (mod, core) に分解する（例: '防災トイレ' -> ('防災', 'トイレ')）"""
    w = str(word or "").strip()
    if len(w) < 4:
        return []
    splits = []
    # 1) 既知の修飾語接頭辞（カタカナ複合語「ダンボールストッカー」「ドアノブレバー」等も確実に分解）
    prefixes = (
        "非常用", "災害用", "防災用", "携帯用", "家庭用", "業務用", "防臭", "抗菌", "消臭",
        "ダンボール", "段ボール", "だんぼーる", "ドアノブ", "ドア", "コンセント", "マグネット",
        "スマホ", "タブレット", "キッチン", "トイレ", "テレビ", "エアコン", "冷蔵庫", "洗濯機",
        "防災", "緊急", "災害", "非常", "簡易", "携帯", "避難", "電気", "充電", "乾電池", "ソーラー", "ミニ", "LED", "led",
    )
    for pf in prefixes:
        if w.lower().startswith(pf.lower()) and len(w) - len(pf) >= 2:
            splits.append((w[:len(pf)], w[len(pf):]))
    # 2) 文字種境界（漢字↔カタカナ↔ひらがな↔英数字）
    seg = re.findall(r'[一-龠々]+|[ァ-ヶー]+|[ぁ-ん]+|[A-Za-z0-9]+', w)
    if len(seg) >= 2:
        for i in range(1, len(seg)):
            left = "".join(seg[:i])
            right = "".join(seg[i:])
            if len(left) >= 2 and len(right) >= 2 and (left, right) not in splits:
                splits.append((left, right))
    return splits


def _extract_product_keywords_from_query(query, product_name_norms, exact_skus=None, prefix_skus=None, matched_customers=None, staff="", extra_strip_tokens=None):
    """
    自然文クエリから日本語・英字の商品名キーワードを抽出する純粋関数。
    - 完全一致語だけでなく、「防災トイレ」→「(緊急/災害/防災/非常/簡易/携帯) AND トイレ」の複合語・言い換えを自動解決。
    - どの商品名にも一致しなかった未知語は unresolved として返し、無関係な全社データへの誤フォールバックを完全に防ぐ。
    戻り値: (confirmed_clauses, resolution_notes, unresolved_terms, alt_keyword_suggestions)
      confirmed_clauses の要素は str（単一必須語）または tuple[str, ...]（OR同義語グループ）。全要素をAND検索する。
    """
    if not query or not product_name_norms:
        return [], [], [], []
    work = unicodedata.normalize("NFKC", str(query))

    # ★ 最重要：SKU（ハイフン有無両対応）を裸数字除去より必ず先に消去（「ADS-001」→「ADS- 」破壊バグを根絶！）
    for sk in (exact_skus or []):
        pat_sk = "[-_]?".join(re.escape(p) for p in re.split(r'[-_]', unicodedata.normalize("NFKC", str(sk))))
        work = re.sub(pat_sk, " ", work, flags=re.IGNORECASE)
    for pref, _ in (prefix_skus or []):
        pat_pf = "[-_]?".join(re.escape(p) for p in re.split(r'[-_]', unicodedata.normalize("NFKC", str(pref))))
        work = re.sub(pat_pf, " ", work, flags=re.IGNORECASE)
    for ext_t in (extra_strip_tokens or []):
        if ext_t:
            work = re.sub(re.escape(unicodedata.normalize("NFKC", str(ext_t))), " ", work, flags=re.IGNORECASE)

    work = re.sub(r'20\d{2}\s*[年/\-]\s*\d{1,2}\s*月?', ' ', work)
    work = re.sub(r'20\d{2}\s*年度?', ' ', work)
    work = re.sub(r'(?<!\d)\d{1,2}\s*月(?:度|分)?', ' ', work)
    # TOP10 / 上位10 / 数値条件（100個以下・50万円以上・30%以下等）を先に除去（ただし「10回分」「6L」「7枚入」「1連」「単3」等の仕様表記は残す！）
    work = re.sub(r'(?:上位|TOP|top|Top|トップ|ベスト)\s*\d{1,3}\s*(?:社|品番|品目|件|商品|個)?', ' ', work)
    work = re.sub(r'\d+(?:,\d{3})*(?:\.\d+)?\s*(?:万円|千円|円|個|点|本|枚|社|%|％)\s*(?:以下|未満|以上|超え|超|以内|より少ない|より多い|より低い|より高い|下回る|上回る)', ' ', work)
    work = re.sub(r'\d+(?:,\d{3})*\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース)', ' ', work)
    work = re.sub(r'\d+(?:\.\d+)?\s*(?:%|倍|件まで|社まで|品番まで|品目まで|位まで|件|社|品目|円|位|ヶ月|か月|カ月|年間)', ' ', work)
    work = re.sub(r'(?<![0-9A-Za-z\-_一-龠ァ-ヶぁ-ん])\d{1,4}(?![0-9A-Za-z回枚連LｌWｗ])', ' ', work)

    for c_nm in (matched_customers or []):
        if c_nm:
            work = work.replace(unicodedata.normalize("NFKC", str(c_nm)), " ")
            core_c = _strip_corp_suffix(_norm_text_for_match(c_nm))
            if core_c and len(core_c) >= 2:
                work = re.sub(re.escape(core_c), " ", work, flags=re.IGNORECASE)
    if staff:
        work = work.replace(staff, " ")

    for sp in _QUERY_STOP_PHRASES:
        work = work.replace(sp, " ")
    # 「ドアノブレバーある？」「電池チェッカーありますか？」等の文末語を安全に除去
    work = re.sub(r'(?:ありますか|ありませんか|あるかな|あるか|ある|ですか|ますか)(?=$|[\s\u3000?!！？、。])', ' ', work)

    raw_chunks = re.split(r'[\s\u3000,、。・/／「」『』（）()【】?!！？]+', work)
    confirmed = []
    seen = set()
    resolution_notes = []
    unresolved = []
    alt_suggestions = []

    def _has_hit(clause):
        if isinstance(clause, tuple):
            norms = [_norm_search_text(x) for x in clause if _norm_search_text(x)]
            return any(any(n in pn for n in norms) for pn in product_name_norms)
        cn = _norm_search_text(clause)
        return bool(cn) and any(cn in pn for pn in product_name_norms)

    def _has_and_hit(clauses):
        for pn in product_name_norms:
            ok = True
            for cl in clauses:
                if isinstance(cl, tuple):
                    if not any(_norm_search_text(x) in pn for x in cl):
                        ok = False
                        break
                else:
                    if _norm_search_text(cl) not in pn:
                        ok = False
                        break
            if ok:
                return True
        return False

    def _add_clause(cl):
        key = tuple(_norm_search_text(x) for x in cl) if isinstance(cl, tuple) else _norm_search_text(cl)
        if key and key not in seen:
            confirmed.append(cl)
            seen.add(key)

    def _try_confirm_single(cand_str):
        c_clean = str(cand_str or "").strip()
        c_norm = _norm_search_text(c_clean)
        # 裸の数字やハイフン終わり品番残骸（「ads-」「abo-」等）は絶対に商品キーワードとして採用しない
        if not c_norm or len(c_norm) < 2 or re.fullmatch(r'[\d\.\-_]+', c_norm) or re.fullmatch(r'[a-z0-9\-_]+[-_]', c_norm):
            return False
        if _has_hit(c_clean):
            _add_clause(c_clean)
            return True
        syn = _get_synonym_group(c_clean)
        if syn:
            hit_syns = tuple(s for s in syn if _has_hit(s))
            if hit_syns:
                _add_clause(hit_syns)
                resolution_notes.append(f"「{c_clean}」→ 表記ゆれ（{' / '.join(hit_syns[:4])}）で自動抽出")
                return True
        return False

    def _try_confirm_compound(cand_str):
        """
        複合語（「防災トイレ」等）の分解＋同義語展開。
        重要：「防災」のような広義カテゴリ修飾語を含む場合は、1品番だけ文字一致する狭いAND（「防災」×「トイレ」）で止めず、
        必ず同義語グループ展開（防災/緊急/災害/非常/簡易/携帯 × トイレ）を優先して全関連品番を漏れなく拾う！
        """
        splits = _split_compound_jp(cand_str)
        # 1) 修飾語・コアのいずれかが同義語グループに属する場合は、同義語展開ANDを最優先！
        for left, right in splits:
            l_syn = _get_synonym_group(left)
            r_syn = _get_synonym_group(right)
            if l_syn or r_syn:
                l_cl = tuple(x for x in l_syn if _has_hit(x)) if l_syn else (left if _has_hit(left) else None)
                r_cl = tuple(x for x in r_syn if _has_hit(x)) if r_syn else (right if _has_hit(right) else None)
                if l_cl and r_cl and _has_and_hit([l_cl, r_cl]):
                    _add_clause(l_cl)
                    _add_clause(r_cl)
                    l_disp = "/".join(l_cl[:4]) if isinstance(l_cl, tuple) else l_cl
                    r_disp = "/".join(r_cl[:4]) if isinstance(r_cl, tuple) else r_cl
                    resolution_notes.append(
                        f"「{cand_str}」はカタログ表記ゆれも含めて「{l_disp}」×「{r_disp}」で漏れなく自動抽出しました"
                    )
                    if isinstance(r_cl, str):
                        if _has_hit(f"緊急{r_cl}"):
                            alt_suggestions.append(f"緊急{r_cl}")
                        alt_suggestions.append(r_cl)
                    return True
        # 2) 同義語グループ以外の複合語は、そのまま left AND right
        for left, right in splits:
            if _has_and_hit([left, right]):
                _add_clause(left)
                _add_clause(right)
                resolution_notes.append(f"「{cand_str}」→「{left}」×「{right}」のAND検索で自動抽出")
                return True
        # 3) 右側（名詞コア）だけヒットする場合の最終フォールバック
        for left, right in splits:
            r_syn = _get_synonym_group(right)
            r_cl = tuple(x for x in r_syn if _has_hit(x)) if r_syn else (right if _has_hit(right) else None)
            if r_cl and _has_hit(r_cl):
                _add_clause(r_cl)
                r_disp = "/".join(r_cl[:4]) if isinstance(r_cl, tuple) else r_cl
                resolution_notes.append(f"「{cand_str}」の完全一致がなかったため、関連キーワード「{r_disp}」で自動抽出しました")
                return True
        return False

    particles = set("のをとがにはでもへや")
    ignore_grammar = {"して", "した", "する", "なる", "ある", "ない", "こと", "もの", "ため", "よう", "それ", "これ", "どれ", "など", "から", "まで", "より", "って", "です", "ます", "かな", "かも", "だけ", "ほど", "ぐらい", "くらい", "みたい", "つけて", "付けて", "付け"}

    for ch in raw_chunks:
        if not ch:
            continue
        sub_blocks = re.split(r'(?:について|に関して|における|ごとに|から|まで|より|など|って)+', ch)
        for blk in sub_blocks:
            blk = blk.strip()
            if len(blk) < 2:
                continue
            n_b = len(blk)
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

            matched_whole = False
            for cs in cand_slices:
                if _try_confirm_single(cs):
                    matched_whole = True
                    break
            if not matched_whole:
                # 複合語・言い換え解決は、まず前後助詞を完全に剥がした本体（「防災トイレ」等）から優先チェック
                trimmed_core = blk[l_max: n_b - r_max] if (n_b - r_max) > l_max else blk
                comp_cands = [trimmed_core] + [cs for cs in cand_slices if cs != trimmed_core]
                for cs in comp_cands:
                    if _try_confirm_compound(cs):
                        matched_whole = True
                        break
            if not matched_whole:
                trimmed = blk[l_max: n_b - r_max] if (n_b - r_max) > l_max else blk
                pieces = [p.strip() for p in re.split(r'[のをとがにはでもへや]+', trimmed) if len(p.strip()) >= 2]
                any_piece_hit = False
                for pc in pieces:
                    if _try_confirm_single(pc) or _try_confirm_compound(pc):
                        any_piece_hit = True
                    elif pc not in ignore_grammar and not re.fullmatch(r'[ぁ-ん]{1,3}', pc):
                        if pc not in unresolved:
                            unresolved.append(pc)
                if not pieces and len(trimmed) >= 2 and trimmed not in ignore_grammar and not re.fullmatch(r'[ぁ-ん]{1,3}', trimmed):
                    if trimmed not in unresolved:
                        unresolved.append(trimmed)
                elif any_piece_hit:
                    pass

    return confirmed, resolution_notes, unresolved, list(dict.fromkeys(alt_suggestions))


def _format_clause_label(clause):
    if isinstance(clause, tuple):
        return "/".join(clause[:3]) + ("等" if len(clause) > 3 else "")
    return str(clause)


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
    # 「粗利率30%以下」「前年比80%以下」を値上げ率と誤認しないよう、値上げ文脈のときのみ % を採用
    if any(k in q for k in ("値上げ", "改定", "引上げ", "引き上げ", "試算", "アップ")):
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


def _extract_metric_filters(query):
    """
    自然文クエリから数値条件フィルタを抽出する純粋関数。
    例：「今期で売れ数が100個以下の商品」 -> [{"metric": "qty", "op": "<=", "value": 100, "label": "数量 100個以下"}]
        「売上が50万円以上の会社」 -> [{"metric": "sales", "op": ">=", "value": 500000, "label": "販売金額 50万円以上"}]
        「粗利率が30%以下の商品」 -> [{"metric": "margin", "op": "<=", "value": 30.0, "label": "粗利率 30%以下"}]
        「前年比80%以下の得意先」 -> [{"metric": "yoy", "op": "<=", "value": 80.0, "label": "前年比 80%以下"}]
    """
    q = unicodedata.normalize("NFKC", str(query or ""))
    filters = []
    op_map = {
        "以下": "<=", "以内": "<=",
        "未満": "<", "より少ない": "<", "より低い": "<", "より小さい": "<", "下回る": "<",
        "以上": ">=",
        "超え": ">", "超": ">", "より多い": ">", "より高い": ">", "より大きい": ">", "上回る": ">",
    }
    op_pat = r'(以下|以内|未満|より少ない|より低い|より小さい|下回る|以上|超え|超|より多い|より高い|より大きい|上回る)'
    pat = re.compile(r'([0-9][0-9,]*(?:\.\d+)?)\s*(万円|千円|円|個|点|本|社|%)\s*' + op_pat)

    for m in pat.finditer(q):
        raw_num = float(m.group(1).replace(",", ""))
        unit = m.group(2)
        op_ja = m.group(3)
        op = op_map.get(op_ja, "<=")
        ctx_before = q[max(0, m.start() - 16): m.start()]

        if unit in ("個", "点", "本"):
            metric = "qty"
            val = int(round(raw_num))
            lbl = f"数量 {val:,}{unit}{op_ja}"
        elif unit in ("万円", "千円", "円"):
            mul = 10000 if unit == "万円" else (1000 if unit == "千円" else 1)
            val = int(round(raw_num * mul))
            if any(k in ctx_before for k in ("単価", "下代", "価格")):
                metric = "unit_price"
                lbl = f"平均単価 ¥{val:,}{op_ja}"
            else:
                metric = "sales"
                lbl = f"販売金額 {m.group(1)}{unit}{op_ja}"
        elif unit == "%":
            if any(k in ctx_before for k in ("値上げ", "改定", "引上げ")):
                continue
            val = float(raw_num)
            if any(k in ctx_before for k in ("前年比", "前年")):
                metric = "yoy"
                lbl = f"前年比 {val:g}%{op_ja}"
            else:
                metric = "margin"
                lbl = f"粗利率 {val:g}%{op_ja}"
        elif unit == "社":
            # 「上位10社」等は除外し、「導入社数3社以下」「5社以上に売れている」等を拾う
            if re.search(r'(?:上位|TOP|トップ|ベスト)\s*$', ctx_before, re.IGNORECASE):
                continue
            metric = "cust_cnt"
            val = int(round(raw_num))
            lbl = f"導入社数 {val:,}社{op_ja}"
        else:
            continue

        filters.append({"metric": metric, "op": op, "value": val, "label": lbl})
    return filters


def _detect_filter_entity_type(query, axes):
    """数値条件検索の対象軸（product / customer）を判定"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    if axes and axes[0] in ("product", "customer"):
        return axes[0]
    p_pos = [q.find(k) for k in ("商品", "品番", "機種", "アイテム") if q.find(k) >= 0]
    c_pos = [q.find(k) for k in ("得意先", "取引先", "会社", "客先") if q.find(k) >= 0]
    if p_pos and (not c_pos or max(p_pos) >= max(c_pos)):
        return "product"
    if c_pos:
        return "customer"
    return "product"


def _detect_sort_by_and_axes(query):
    """並び順（数量/金額/粗利額/高粗利率/低粗利率/減少/増加）と明示有無、優先表示軸を判定"""
    q = unicodedata.normalize("NFKC", str(query or ""))
    sort_explicit = True
    if any(k in q for k in ("粗利率が低", "粗利率低", "利益率が低", "低粗利", "薄利", "粗利が低")):
        sort_by = "margin_asc"
    elif any(k in q for k in ("粗利率が高", "粗利率高", "利益率が高", "高粗利", "粗利率順", "利益率順")):
        sort_by = "margin_desc"
    elif any(k in q for k in ("粗利額", "利益額", "粗利順", "儲かっ")):
        sort_by = "profit"
    elif any(k in q for k in ("落ち", "ダウン", "減少", "下がっ", "悪化")):
        sort_by = "diff_asc"
    elif any(k in q for k in ("伸び", "アップ", "増加", "好調", "上が", "急伸", "爆売れ")):
        sort_by = "diff_desc"
    elif any(k in q for k in ("売れ数", "数量", "個数", "出荷数", "販売数")):
        sort_by = "qty"
    elif any(k in q for k in ("販売金額", "売上金額", "金額順", "高い順", "売上順")):
        sort_by = "sales"
    else:
        sort_by = "sales"
        sort_explicit = False

    axes_pos = []
    for key, kws in [
        ("product", ("商品別", "品番別", "機種別")),
        ("customer", ("会社別", "得意先別", "取引先別", "客先別")),
        ("crosssell", ("未導入", "横展開", "提案候補")),
        ("month", ("月別", "推移")),
        ("cross", ("クロス", "内訳")),
    ]:
        idxs = [q.find(k) for k in kws if q.find(k) >= 0]
        if idxs:
            axes_pos.append((min(idxs), key))
    axes_pos.sort(key=lambda x: x[0])
    axes = [k for _, k in axes_pos]
    return sort_by, axes, sort_explicit


def _is_spec_refinement_clause(clause):
    """「10回分」「30回分」「6L」「1連」「単3」等の仕様絞り込み語かどうか判定"""
    if isinstance(clause, tuple):
        return False
    s = unicodedata.normalize("NFKC", str(clause or ""))
    return bool(re.search(r'\d+\s*(?:回分|枚入|連|L|l|W|w|個入|本入)|^単[1-4]$', s))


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
    prev_context=None,
):
    """営業スタッフの日本語指示を構造化コマンドへ変換する純粋関数（マルチターン深掘り引き継ぎ対応）"""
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
    metric_filters = _extract_metric_filters(q)
    top_n = _extract_top_n(q)
    rank_kind, rank_idx = _extract_rank_reference(q)
    sort_by, axes, sort_explicit = _detect_sort_by_and_axes(q)
    filter_entity = _detect_filter_entity_type(q, axes)
    exclude_sk = any(k in q for k in ("スマイルキッズ除外", "自社除外", "スマイルキッズを除"))
    period_explicit = _has_explicit_period(q)

    has_price_kw = any(k in q for k in ("値上げ", "価格", "単価", "下代", "ランク", "ロット", "登録データ", "価格表"))
    has_inv_kw = any(k in q for k in (
        "在庫", "確保", "発注", "欠品", "入荷", "フリー", "即納", "未検品", "納期", "いつ入る",
        "ある？", "ある?", "いける？", "いける?", "行ける？", "行ける?", "足りる？", "足りる?",
        "出せる？", "出せる?", "何個ある", "いくつある",
    ))

    # 外出先5秒即答 在庫チャット向け：希望数量＆うろ覚え部分品番（2830 / 08PK）をキーワード抽出より前に厳密境界で抽出！
    req_qty = 1
    _m_rq = re.search(r'(?:[×xX\*]\s*([0-9,]+)|([0-9,]+)\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース)(?!\s*(?:以下|以上|未満|超|より)))', q)
    if _m_rq:
        _rq_s = (_m_rq.group(1) or _m_rq.group(2) or "").replace(",", "")
        if _rq_s.isdigit() and 1 <= int(_rq_s) <= 1_000_000:
            req_qty = int(_rq_s)
    _partial_strip_tokens = []
    if has_inv_kw and (not exact_skus) and (not prefix_skus):
        _q_no_rq = re.sub(r'20\d{2}\s*[年/\-]\s*\d{1,2}\s*月?', ' ', q.upper())
        _q_no_rq = re.sub(r'20\d{2}\s*年度?', ' ', _q_no_rq)
        _q_no_rq = re.sub(r'(?:[×xX\*]\s*[0-9,]+|[0-9,]+\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース))', ' ', _q_no_rq)
        _partial_toks = re.findall(r'(?<![A-Z0-9])(?:[0-9]{2,4}[A-Z]{1,3}|[0-9]{4,5})(?![A-Z0-9])', _q_no_rq)
        for _pt in _partial_toks:
            # 仕様単位（10L / 500ML / 10CM / 100G 等）や西暦は除外
            if re.fullmatch(r'20\d{2}', _pt) or re.fullmatch(r'\d{1,3}(?:ML|CM|MM|KG|L|W|G)', _pt):
                continue
            _nd = re.sub(r'[-_\s]+', '', _pt)
            if _nd[-1].isdigit():
                _pat_p = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(_nd)}(?:$|[^0-9])')
                _hits_p = [str(s).strip() for s in (all_skus or []) if _pat_p.match(unicodedata.normalize("NFKC", str(s)).strip().upper())]
            else:
                _pat_exact_suf = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(_nd)}$')
                _hits_p = [str(s).strip() for s in (all_skus or []) if _pat_exact_suf.match(unicodedata.normalize("NFKC", str(s)).strip().upper())]
                if not _hits_p:
                    _pat_flex = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(_nd)}(?:[-_A-Z]|$)')
                    _hits_p = [str(s).strip() for s in (all_skus or []) if _pat_flex.match(unicodedata.normalize("NFKC", str(s)).strip().upper())]
            if _hits_p:
                _hits_p.sort(key=len)
                _partial_strip_tokens.append(_pt)
                for _hp in _hits_p[:6]:
                    if _hp not in exact_skus:
                        exact_skus.append(_hp)

    product_keywords, resolution_notes, unresolved_terms, alt_keywords = _extract_product_keywords_from_query(
        q,
        product_name_norms or [],
        exact_skus=exact_skus,
        prefix_skus=prefix_skus,
        matched_customers=matched_customers,
        staff=staff,
        extra_strip_tokens=_partial_strip_tokens,
    )
    has_staff_kw = any(k in q for k in ("達成", "目標", "着地", "未出荷"))
    has_risk_kw = any(k in q for k in ("ヤバい", "やばい", "離脱", "未発注", "ご無沙汰", "挽回", "攻める", "どこを攻め", "危ない", "フォロー先"))
    has_unproposed_kw = any(k in q for k in ("提案してない", "提案していない", "未提案", "まだ提案", "未導入", "導入してない", "導入していない", "買ってない", "買っていない", "未採用"))
    has_proposed_slow_kw = any(k in q for k in ("提案してるけど", "提案しているけど", "提案済みなのに", "提案済なのに", "提案したのに", "提案済みで売れ")) or (
        (not has_unproposed_kw) and any(k in q for k in ("提案してる", "提案している", "提案済", "ロット")) and any(k in q for k in ("売れてない", "売れていない", "動いてない", "動いていない", "売れない", "苦戦"))
    )
    has_proposal_kw = has_unproposed_kw or has_proposed_slow_kw or any(k in q for k in ("何を提案", "提案したらいい", "提案すべき", "提案でき", "提案ネタ", "提案候補", "提案商品", "提案する", "おすすめ", "オススメ", "商談ネタ", "売り込む"))
    has_new_prod_kw = any(k in q for k in ("新商品", "新作", "新製品", "新規商品", "最近出た"))
    has_slow_kw = any(k in q for k in ("売れてない", "売れていない", "動いてない", "動いていない", "苦戦", "伸び悩み", "売れない"))
    has_low_mgn_kw = any(k in q for k in ("赤字", "値上げ対象", "値上げすべき", "粗利改善", "低粗利チェック", "低粗利洗い出し", "薄利洗い出し"))
    has_briefing_kw = any(k in q for k in ("今日の作戦", "営業作戦", "ブリーフィング", "朝会", "今日どうする", "何からやれば", "優先アクション", "今日の営業"))
    has_repeat_kw = any(k in q for k in ("リピート切れ", "そろそろ注文", "注文が止まっ", "買い忘れ", "御用聞き", "定期発注", "止まってる得意先", "途絶え"))
    has_qty_word = any(k in q for k in ("売れ数", "数量", "個数", "出荷数", "販売数"))
    has_down_word = any(k in q for k in ("下が", "落ち", "減", "ダウン", "悪化", "急落"))
    has_up_word = any(k in q for k in ("上が", "伸び", "増", "アップ", "好調", "急伸", "爆売れ"))
    has_both_trend_kw = (has_up_word and has_down_word) or any(k in q for k in ("上がったところと下がったところ", "伸びたところと落ちたところ", "上がった社と下がった社"))
    has_trend_mover_kw = (
        has_both_trend_kw
        or (has_qty_word and (has_down_word or has_up_word))
        or any(k in q for k in ("急落", "急伸", "爆売れ", "売上が上が", "売上が下が", "売上が伸び", "売上が落ち", "売上上が", "売上下が"))
    ) and not has_staff_kw
    has_meeting_prep_kw = any(k in q for k in ("商談準備", "商談ブリーフ", "1分ブリーフ", "明日の商談", "商談前", "攻略カルテ"))
    has_price_disp_kw = any(k in q for k in ("単価バラつき", "単価ばらつき", "単価格差", "価格統制", "安売り", "安く売って", "卸単価が安"))
    has_cross_sell_kw = any(k in q for k in ("一緒に売れる", "ついで買い", "セット売れ", "セット提案", "併売", "クロスセル", "合わせ買い"))
    has_seasonal_kw = any(k in q for k in ("季節先取り", "ヒット予告", "来月売れる", "再来月売れる", "来月の売れ筋", "季節予告", "先行案内"))
    trend_direction = "both" if has_both_trend_kw else ("down" if has_down_word else "up")
    trend_metric = "qty" if has_qty_word else "sales"
    proposal_mode = "proposed_but_slow" if has_proposed_slow_kw else ("unproposed" if has_unproposed_kw else "recommend")

    # ==========================================================
    # マルチターン深掘り（前の分析コンテキストの自動引き継ぎ）
    # ==========================================================
    inherited_note = ""
    prev_p = (prev_context or {}).get("parsed") if isinstance(prev_context, dict) else None
    prev_top_custs = (prev_context or {}).get("top_customers") or []
    prev_top_skus = (prev_context or {}).get("top_skus") or []
    explicit_reset = any(k in q for k in ("リセット", "別件", "最初から", "新しく"))

    # 順位参照（「1位の会社」「2位の品番」等）を前の結果から即解決
    if prev_p and (not explicit_reset) and rank_kind == "customer" and rank_idx is not None and rank_idx < len(prev_top_custs):
        picked_c = prev_top_custs[rank_idx]
        if picked_c not in matched_customers:
            matched_customers = [picked_c] + matched_customers
    elif prev_p and (not explicit_reset) and rank_kind == "product" and rank_idx is not None and rank_idx < len(prev_top_skus):
        picked_s = prev_top_skus[rank_idx]
        if picked_s not in exact_skus:
            exact_skus = [picked_s] + exact_skus

    has_new_prod = bool(exact_skus or prefix_skus or product_keywords)
    all_new_are_spec = bool(product_keywords) and all(_is_spec_refinement_clause(k) for k in product_keywords) and not (exact_skus or prefix_skus)
    has_followup_cue = any(k in q for k in (
        "その中で", "この中で", "そのうち", "このうち", "さらに", "続けて", "これの", "それを", "さっきの", "今の",
        "同じ条件", "追加で", "絞り", "絞って", "だけ", "のみ", "除外", "詳しく", "深掘り", "掘り下げ", "並べ替え", "並び替え",
    ))
    prev_had_prod = bool(prev_p and (prev_p.get("exact_skus") or prev_p.get("prefix_skus") or prev_p.get("product_keywords")))
    prev_had_cust = bool(prev_p and prev_p.get("customers"))

    is_followup = False
    if prev_p and (not explicit_reset) and prev_p.get("intent") != "not_found":
        if has_followup_cue or (rank_kind is not None) or all_new_are_spec:
            is_followup = True
        elif (not has_new_prod) and (not unresolved_terms) and (
            top_n is not None or bool(metric_filters) or sort_explicit or bool(axes) or exclude_sk
            or has_inv_kw or has_price_kw or has_trend_mover_kw or has_price_disp_kw or has_cross_sell_kw
            or (period_explicit and (prev_had_prod or prev_had_cust))
        ):
            # ただし「今期で売れ数が100個以下の商品」のように新規の期間＋数値条件＋対象エンティティが揃っている場合は独立検索として扱う
            if bool(metric_filters) and period_explicit and not has_followup_cue:
                is_followup = False
            elif has_seasonal_kw or has_briefing_kw or has_repeat_kw:
                is_followup = False
            else:
                is_followup = True

    if is_followup:
        # 1) 商品条件の引き継ぎ・追加絞り込み
        # 重要：ユーザーが具体的な品番（例：「ABO-2830Aだけ深掘り」）を明示した場合は、前のカテゴリ語を残さずその品番のみに絞る！
        if prev_had_prod and not has_price_kw:
            if exact_skus or prefix_skus:
                pass  # 明示品番を優先し、前の広い product_keywords は引き継がない（期間・並び順だけ引き継ぐ）
            elif not has_new_prod:
                exact_skus = list(prev_p.get("exact_skus") or [])
                prefix_skus = list(prev_p.get("prefix_skus") or [])
                product_keywords = list(prev_p.get("product_keywords") or [])
                if not resolution_notes:
                    resolution_notes = list(prev_p.get("resolution_notes") or [])
            elif all_new_are_spec or has_followup_cue:
                # 前の商品条件に「10回分」等の絞り込み条件をAND追加！
                merged_kws = list(prev_p.get("product_keywords") or [])
                for nk in product_keywords:
                    if nk not in merged_kws:
                        merged_kws.append(nk)
                product_keywords = merged_kws
                if not exact_skus:
                    exact_skus = list(prev_p.get("exact_skus") or [])
                if not prefix_skus:
                    prefix_skus = list(prev_p.get("prefix_skus") or [])
        # 2) 在庫深掘り（「これの在庫は？」）で商品条件が無ければ前の上位品番を引き継ぐ
        if has_inv_kw and not (exact_skus or prefix_skus or product_keywords) and prev_top_skus:
            exact_skus = list(prev_top_skus[:10])
        # 3) 得意先・担当者・スマイルキッズ除外の引き継ぎ
        if (not matched_customers) and prev_had_cust and not has_new_prod:
            matched_customers = list(prev_p.get("customers") or [])
        if (not staff) and prev_p.get("staff") and not matched_customers:
            staff = prev_p.get("staff")
        if (not exclude_sk) and prev_p.get("exclude_smilekids"):
            exclude_sk = True
        # 4) 並び順・軸の引き継ぎ
        if (not sort_explicit) and prev_p.get("sort_by"):
            sort_by = prev_p["sort_by"]
        if (not axes) and prev_p.get("axes"):
            axes = list(prev_p["axes"])
        inherited_note = "前の分析条件を引き継いで深掘りしました"

    has_prop_board_explicit_kw = any(k in q for k in (
        "商品提案", "進捗管理", "提案ダッシュボード", "提案ボード", "企画提案",
        "提案書", "提案資料", "企画書", "企画資料", "起案", "提案進捗",
        "提案一覧", "提案履歴", "提案案件", "新商品提案", "提案用紙",
        "報奨金ポイント", "報奨ポイント",
        "採用・商品化", "サンプル確認", "市場調査中", "上長確認", "営業預かり",
    ))
    has_prop_item_kw = any(k in q for k in ("提案商品", "提案品", "提案アイテム"))
    # 「12月の提案商品」「提案品を出して」など得意先名なし → 商品提案・進捗管理ダッシュボード検索
    # 「アマゾンベンダーに提案商品」など得意先名あり → 従来通り得意先向け未導入提案ネタ（customer_proposal）
    has_prop_board_kw = has_prop_board_explicit_kw or (has_prop_item_kw and not matched_customers and not has_unproposed_kw and not has_proposed_slow_kw)
    has_prod_target = bool(exact_skus or prefix_skus or product_keywords)
    has_compare_kw = any(k in q for k in ("比較", "見比べ", "比べ", "並べ", "vs", "VS"))

    # 意図の決定（商品提案資料・4大必殺機能・複数品番比較・ブリーフィング・リピート切れ・増減同時/急落急伸・新商品・提案/未提案・数値条件を優先）
    if has_prop_board_kw and not has_price_kw and not has_price_disp_kw:
        intent = "proposal_docs"
        def_p = "month"
    elif has_meeting_prep_kw and matched_customers:
        intent = "meeting_prep"
        def_p = "1y"
    elif has_price_disp_kw:
        intent = "price_dispersion"
        def_p = "1y"
    elif has_cross_sell_kw:
        intent = "cross_sell"
        def_p = "1y"
    elif has_seasonal_kw:
        intent = "seasonal_preview"
        def_p = "month"
    elif len(exact_skus) >= 2 and (has_compare_kw or not has_inv_kw):
        intent = "sku_compare"
        def_p = "fy"
    elif has_briefing_kw:
        intent = "morning_briefing"
        def_p = "month"
    elif has_repeat_kw:
        intent = "repeat_overdue"
        def_p = "month"
    elif has_new_prod_kw:
        intent = "new_product_analysis"
        def_p = "1y"
    elif has_both_trend_kw and not metric_filters and not has_price_kw:
        intent = "trend_both"
        def_p = "1y"
    elif has_trend_mover_kw and not metric_filters and not has_price_kw:
        intent = "trend_mover"
        def_p = "fy"
    elif (has_proposal_kw or has_slow_kw) and matched_customers and not has_prod_target and not metric_filters:
        intent = "customer_proposal"
        def_p = "1y"
    elif has_risk_kw and not has_prod_target and not metric_filters:
        intent = "risk_recovery"
        def_p = "month"
    elif has_low_mgn_kw and not has_prod_target and not metric_filters:
        intent = "low_margin_audit"
        def_p = "fy"
    elif has_inv_kw and has_prod_target:
        intent = "inventory"
        def_p = "month"
    elif has_price_kw and matched_customers and not metric_filters:
        intent = "customer_price"
        def_p = "1y"
    elif metric_filters:
        intent = "metric_filter"
        def_p = "fy"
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
    elif unresolved_terms:
        intent = "not_found"
        def_p = "month"
    else:
        intent = "company_overview"
        def_p = "fy"

    if is_followup and (not period_explicit) and prev_p and prev_p.get("s_ym") and prev_p.get("e_ym"):
        s_ym, e_ym = prev_p["s_ym"], prev_p["e_ym"]
        ly_s_ym, ly_e_ym = prev_p["ly_s_ym"], prev_p["ly_e_ym"]
        period_label = prev_p["period_label"]
    else:
        s_ym, e_ym, ly_s_ym, ly_e_ym, period_label = _parse_period_from_query(
            q, valid_ym, latest_ym, fiscal_year, default_mode=def_p
        )
    return {
        "raw_query": q,
        "intent": intent,
        "is_followup": is_followup,
        "inherited_note": inherited_note,
        "exact_skus": exact_skus,
        "prefix_skus": prefix_skus,
        "product_keywords": product_keywords,
        "resolution_notes": resolution_notes,
        "unresolved_terms": unresolved_terms,
        "alt_keywords": alt_keywords,
        "customers": matched_customers,
        "staff": staff,
        "raise_pct": raise_pct,
        "proposal_mode": proposal_mode,
        "has_slow_kw": has_slow_kw,
        "trend_direction": trend_direction,
        "trend_metric": trend_metric,
        "metric_filters": metric_filters,
        "filter_entity": filter_entity,
        "top_n": top_n,
        "sort_by": sort_by,
        "axes": axes,
        "exclude_smilekids": exclude_sk,
        "s_ym": s_ym,
        "e_ym": e_ym,
        "ly_s_ym": ly_s_ym,
        "ly_e_ym": ly_e_ym,
        "period_label": period_label,
        "period_explicit": period_explicit,
        "req_qty": req_qty,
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


def generate_multisheet_excel_bytes(sheets_dict, summary_rows=None, insights=None, sort_by="sales"):
    """
    実務配布レベルの見やすい多シートExcel（サマリー＋所見＋各集計シート・合計行・ネイティブ棒グラフ・罫線・列幅自動調整）を生成する純粋関数。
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
    if summary_rows or insights:
        ws0.title = "サマリー"
        first_used = True
        ws0["A1"] = "AI営業アシスタント 確定抽出レポート"
        ws0["A1"].font = font_title
        cur_r = 3
        for k_lbl, v_val in (summary_rows or []):
            c1 = ws0.cell(row=cur_r, column=1, value=str(k_lbl))
            c2 = ws0.cell(row=cur_r, column=2, value=v_val)
            c1.font = font_bold; c1.fill = fill_sub; c1.border = border_all
            c2.font = font_body; c2.border = border_all
            if isinstance(v_val, numbers.Real) and not isinstance(v_val, bool):
                c2.value = v_val.item() if hasattr(v_val, "item") else v_val
                c2.number_format = "#,##0"
            cur_r += 1
        if insights:
            cur_r += 1
            ih = ws0.cell(row=cur_r, column=1, value="💡 営業アシスタント分析所見")
            ih.font = font_bold; ih.fill = fill_tot; ih.border = border_all
            ws0.cell(row=cur_r, column=2, value="").fill = fill_tot
            ws0.cell(row=cur_r, column=2).border = border_all
            cur_r += 1
            for ins in insights:
                clean_ins = re.sub(r'\*\*(.+?)\*\*', r'\1', str(ins)).replace("`", "")
                ic = ws0.cell(row=cur_r, column=1, value="ポイント")
                iv = ws0.cell(row=cur_r, column=2, value=clean_ins)
                ic.font = font_bold; ic.fill = fill_sub; ic.border = border_all
                iv.font = font_body; iv.border = border_all
                cur_r += 1
        ws0.column_dimensions["A"].width = 24
        ws0.column_dimensions["B"].width = 72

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

        # 合計行を自動追加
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

        for ci, cn in enumerate(cols, 1):
            col_l = openpyxl.utils.get_column_letter(ci)
            max_len = max([len(str(cn))] + [len(str(x)) for x in df_s[cn].head(50).tolist()])
            ws.column_dimensions[col_l].width = min(44, max(10, int(max_len * 1.45) + 3))
        ws.freeze_panes = "A2"

        # 商品別・会社別シートには右側にTOP10ネイティブ棒グラフを自動配置
        if ("商品別" in safe_name or "会社別" in safe_name) and "クロス" not in safe_name and len(df_s) >= 2:
            cat_col_nm = "商品名" if "商品名" in cols else ("得意先名" if "得意先名" in cols else None)
            val_col_nm = "数量" if (sort_by == "qty" and "数量" in cols) else (
                "販売金額" if "販売金額" in cols else ("当年売上" if "当年売上" in cols else None)
            )
            if cat_col_nm and val_col_nm:
                cat_ci = cols.index(cat_col_nm) + 1
                val_ci = cols.index(val_col_nm) + 1
                top_n = min(10, len(df_s))
                chart = BarChart()
                chart.type = "bar"
                chart.style = 10
                chart.title = f"{safe_name} TOP{top_n}（{val_col_nm}）"
                chart.legend = None
                chart.width = 16
                chart.height = 11
                data_ref = Reference(ws, min_col=val_ci, min_row=1, max_row=1 + top_n)
                cats_ref = Reference(ws, min_col=cat_ci, min_row=2, max_row=1 + top_n)
                chart.add_data(data_ref, titles_from_data=True)
                chart.set_categories(cats_ref)
                anchor_col = openpyxl.utils.get_column_letter(len(cols) + 2)
                ws.add_chart(chart, f"{anchor_col}2")

    if not first_used:
        ws0.title = "結果"
        ws0["A1"] = "該当データなし"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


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


def _render_proposal_docs_attachment_viewer(
    matched_props,
    prop_ctx,
    act_idx,
    current_user="水原",
    all_proposals_list=None,
    filter_init=None,
):
    """
    💡 AI営業内で「商品提案・進捗管理ダッシュボード」とまったく同じ形
      ・📅 提案年月 / 👤 提案者 / 🚦 進捗ステータス / 🔍 キーワード検索バー
      ・ツリーテーブル（親Excelコード配下に各提案品シート展開）
      ・クリックで詳細資料パネル（原本Excel1ページPDF・商品写真・原本DL・いいね・コメント）
    をそのまま描画する！
    """
    if not prop_ctx:
        return
    base_props = list(all_proposals_list) if all_proposals_list else list(matched_props or [])
    if not base_props:
        st.info("商品提案データが見つかりませんでした。")
        return

    stale_threshold_days = 14
    f_init = filter_init or {}

    # 1) 商品提案・進捗管理ダッシュボードと同一の「📅 提案年月」ほか絞り込みバー
    all_prop_yms = sorted(
        {_get_proposal_ym(p) for p in base_props if _get_proposal_ym(p) and _get_proposal_ym(p) != "年月不明"},
        reverse=True,
    )
    recent_2_yms = set(all_prop_yms[:2])
    ym_options = (["⚡ 直近2ヶ月（高速表示）"] if len(all_prop_yms) >= 2 else []) + all_prop_yms + ["（すべて表示・全件）"]
    staff_opts = ["（すべて）"] + sorted({str(p.get("staff") or "未設定") for p in base_props if str(p.get("staff") or "").strip()})
    stat_opts = ["（すべて）"] + list(PROPOSAL_STATUS_LIST)

    k_ym = f"ai_prop_ym_{act_idx}"
    k_stf = f"ai_prop_stf_{act_idx}"
    k_stt = f"ai_prop_stt_{act_idx}"
    k_kw = f"ai_prop_kw_{act_idx}"
    k_stl = f"ai_prop_stl_{act_idx}"

    if k_ym not in st.session_state:
        init_ym = str(f_init.get("ym") or "")
        if init_ym in ym_options:
            st.session_state[k_ym] = init_ym
        elif f_init.get("kw") or f_init.get("staff", "（すべて）") != "（すべて）" or f_init.get("status", "（すべて）") != "（すべて）":
            st.session_state[k_ym] = "（すべて表示・全件）"
        else:
            st.session_state[k_ym] = ym_options[0]
    if k_stf not in st.session_state:
        init_stf = str(f_init.get("staff") or "（すべて）")
        st.session_state[k_stf] = init_stf if init_stf in staff_opts else "（すべて）"
    if k_stt not in st.session_state:
        init_stt = str(f_init.get("status") or "（すべて）")
        st.session_state[k_stt] = init_stt if init_stt in stat_opts else "（すべて）"
    if k_kw not in st.session_state:
        st.session_state[k_kw] = str(f_init.get("kw") or "")
    if k_stl not in st.session_state:
        st.session_state[k_stl] = bool(f_init.get("only_stale", False))

    with st.container(border=True):
        st.markdown("**💡 商品提案・進捗管理（提案年月切替・ツリー一覧 ＆ 原本資料プレビュー）**")
        pf0, pf1, pf2, pf3, pf4 = st.columns([1.3, 1.0, 1.1, 1.5, 0.95])
        with pf0:
            f_pym = st.selectbox("📅 提案年月", ym_options, key=k_ym)
        with pf1:
            f_pstaff = st.selectbox("👤 提案者", staff_opts, key=k_stf)
        with pf2:
            f_pstat = st.selectbox("🚦 進捗ステータス", stat_opts, key=k_stt)
        with pf3:
            f_pkw = st.text_input("🔍 商品名・ID・メモ検索", placeholder="キーワード...", key=k_kw)
        with pf4:
            st.write("")
            only_stale_chk = st.checkbox(f"⚠️ 滞留({stale_threshold_days}日+)", key=k_stl)

        children_by_parent = {}
        parent_items = []
        for p in base_props:
            par_id = str(p.get("parent_id", "") or "").strip()
            if par_id:
                children_by_parent.setdefault(par_id, []).append(p)
            else:
                parent_items.append(p)
        parent_items.sort(
            key=lambda x: (str(_get_proposal_ym(x) or ""), str(x.get("updated_at") or ""), str(x.get("prop_id") or "")),
            reverse=True,
        )
        for par_k in children_by_parent:
            children_by_parent[par_k].sort(key=lambda x: str(x.get("prop_id", "")))

        collapsed_key = f"_ai_prop_collapsed_{act_idx}"
        sel_pid_key = f"_ai_prop_sel_pid_{act_idx}"
        collapsed_parents = st.session_state.setdefault(collapsed_key, set())
        expanded_parents = {pid for pid in children_by_parent.keys() if pid not in collapsed_parents}

        def _match_filter(obj):
            if f_pym == "⚡ 直近2ヶ月（高速表示）":
                if not f_pkw.strip() and _get_proposal_ym(obj) not in recent_2_yms:
                    return False
            elif f_pym not in ("（すべて表示・全件）", "（すべて）"):
                if _get_proposal_ym(obj) != f_pym:
                    return False
            if f_pstaff != "（すべて）" and str(obj.get("staff") or "未設定") != f_pstaff:
                return False
            if f_pstat != "（すべて）" and obj.get("status") != f_pstat:
                return False
            if f_pkw.strip():
                kw_low = f_pkw.strip().lower()
                cm_txt = " ".join(str(c.get("text", "")) + " " + str(c.get("author", "")) for c in (obj.get("comments") or []))
                hay = f"{obj.get('prop_id','')} {obj.get('prod_name','')} {obj.get('staff','')} {obj.get('status','')} {obj.get('memo','')} {obj.get('target_date','')} {cm_txt}".lower()
                if kw_low not in hay:
                    return False
            if only_stale_chk:
                sd = _get_proposal_stale_days(obj)
                if not (sd is not None and sd >= stale_threshold_days):
                    return False
            return True

        def _build_tree_row(p_obj, is_child=False, is_excel_parent=False):
            s_days = _get_proposal_stale_days(p_obj)
            is_stale = (s_days is not None and s_days >= stale_threshold_days)
            d_ext = str(p_obj.get("drive_ext", "")).upper()
            has_pdf = "📄" if (p_obj.get("pdf_file") or d_ext == "PDF") else "-"
            has_img = "🖼️" if (p_obj.get("img_file") or d_ext in ("PNG", "JPG", "JPEG")) else "-"
            has_xls = "📊" if (p_obj.get("excel_file") or d_ext in ("XLSX", "XLS")) else "-"
            st_label = p_obj.get("status", "起案中")
            if is_stale:
                st_label = f"⚠️ {st_label} ({s_days}日滞留)"
            likes_cnt = len(p_obj.get("likes", []) or [])
            cm_list = p_obj.get("comments", []) or []
            latest_memo = cm_list[-1]["text"] if cm_list else p_obj.get("memo", "")
            if cm_list:
                latest_memo = f"💬({len(cm_list)}) {cm_list[-1].get('author','')}: {latest_memo}"
            return {
                "_is_child": is_child,
                "_is_excel_parent": is_excel_parent,
                "_raw_status": p_obj.get("status", "起案中"),
                "商品コード": str(p_obj.get("prop_id", "")),
                "提案商品名": p_obj.get("prod_name", ""),
                "提案者": p_obj.get("staff", ""),
                "進捗ステータス": st_label,
                "👍": f"👍{likes_cnt}" if likes_cnt > 0 else "-",
                "P": PROPOSAL_POINT_MAP.get(p_obj.get("status", "起案中"), 1),
                "資料": f"{has_pdf} / {has_img} / {has_xls}",
                "目標時期": p_obj.get("target_date", ""),
                "進捗メモ": latest_memo,
                "更新日時": p_obj.get("updated_at", ""),
            }

        has_active_filter = (
            f_pym not in ("（すべて表示・全件）", "（すべて）")
            or f_pstaff != "（すべて）"
            or f_pstat != "（すべて）"
            or bool(f_pkw.strip())
            or only_stale_chk
        )
        tree_rows = []
        filtered_ids = []
        for p in parent_items:
            pid_str = str(p.get("prop_id", ""))
            my_children = children_by_parent.get(pid_str, [])
            matched_children = [ch for ch in my_children if _match_filter(ch)]
            if not _match_filter(p) and not matched_children:
                continue
            d_ext = str(p.get("drive_ext", "")).upper()
            is_excel_par = bool(p.get("excel_file")) or d_ext in ("XLSX", "XLS") or bool(my_children)
            if is_excel_par and p.get("from_drive_scan") and not my_children:
                continue
            tree_rows.append(_build_tree_row(p, is_child=False, is_excel_parent=is_excel_par))
            if not is_excel_par:
                filtered_ids.append(pid_str)
            if pid_str in expanded_parents:
                show_chs = matched_children if has_active_filter else my_children
                for ch in show_chs:
                    tree_rows.append(_build_tree_row(ch, is_child=True, is_excel_parent=False))
                    filtered_ids.append(str(ch.get("prop_id", "")))

        if not tree_rows:
            st.info("選択中の提案年月・条件に一致する商品提案がありません。上の「📅 提案年月」を切り替えてご確認ください。")
            return

        # 初期表示から1件目の提案品（子シート優先）を自動選択してすぐ下に資料プレビューを出す！
        if filtered_ids and (sel_pid_key not in st.session_state or st.session_state.get(sel_pid_key) not in filtered_ids):
            st.session_state[sel_pid_key] = filtered_ids[0]

        st.caption(f"💡 該当 **{len(filtered_ids):,} 件**（提案商品名をクリックすると下に原本Excelそのままの1ページ資料が表示されます）")

        if prop_ctx.get("_clickable_prod_table_func"):
            clicked_prop = render_proposal_tree_table(
                prop_ctx,
                tree_rows,
                expanded_ids=expanded_parents,
                selected_pid=st.session_state.get(sel_pid_key, ""),
                comp_key=f"ai_proposal_tree_tbl_{act_idx}",
                max_h=340,
            )
            if clicked_prop and isinstance(clicked_prop, dict):
                last_ts_key = f"_ai_last_prop_click_ts_{act_idx}"
                cur_pr_ts = clicked_prop.get("ts", 0)
                if cur_pr_ts != st.session_state.get(last_ts_key, 0):
                    st.session_state[last_ts_key] = cur_pr_ts
                    if clicked_prop.get("action") == "status":
                        t_pid = str(clicked_prop.get("pid", ""))
                        new_st = str(clicked_prop.get("status", ""))
                        if t_pid and new_st in PROPOSAL_STATUS_LIST and prop_ctx.get("_atomic_write_json"):
                            merge_and_save_proposals(prop_ctx, status_update=(t_pid, new_st, _now_jst_safe().strftime("%Y/%m/%d %H:%M")))
                            st.rerun()
                    elif clicked_prop.get("sku"):
                        clicked_sku = str(clicked_prop["sku"])
                        if clicked_sku.startswith("TOGGLE::"):
                            t_pid = clicked_sku.replace("TOGGLE::", "", 1)
                            if t_pid in collapsed_parents:
                                collapsed_parents.remove(t_pid)
                            else:
                                collapsed_parents.add(t_pid)
                        else:
                            st.session_state[sel_pid_key] = clicked_sku
                            st.session_state["selected_prop_id"] = clicked_sku
                        st.rerun()
        else:
            sel_fallback = st.selectbox("📄 提案品を選択", filtered_ids, key=sel_pid_key) if filtered_ids else ""
            if sel_fallback:
                st.session_state["selected_prop_id"] = sel_fallback

        sel_pid = st.session_state.get(sel_pid_key) or (filtered_ids[0] if filtered_ids else "")
        if sel_pid:
            if st.session_state.get("selected_prop_id") in filtered_ids and st.session_state.get("selected_prop_id") != sel_pid:
                sel_pid = st.session_state["selected_prop_id"]
                st.session_state[sel_pid_key] = sel_pid
            else:
                st.session_state["selected_prop_id"] = sel_pid
            st.divider()
            render_proposal_detail_panel(
                prop_ctx,
                sel_pid,
                filtered_ids=filtered_ids,
                current_user=current_user or "水原",
                stale_threshold=stale_threshold_days,
                proposals_override=base_props,
            )


def build_sales_document_kit(res, query_text=""):
    """📝 資料作成フォロー：会議報告用30秒サマリー・商談トーク台本・営業メールを一括生成する純粋関数"""
    title = str(res.get("pptx_title") or res.get("title") or "営業レポート")
    period = str(res.get("period_label") or "")
    kpis = res.get("kpis") or []
    insights = [re.sub(r'\*\*(.+?)\*\*', r'\1', str(x)).replace("`", "") for x in (res.get("insights") or [])]

    kpi_lines = "\n".join([f"・{k.get('label', '')}：{k.get('value', '')}（{k.get('sub', '')}）" for k in kpis[:4]])
    ins_lines = "\n".join([f"・{x}" for x in insights[:4]])
    meeting_brief = (
        f"【営業会議・日報 共有サマリー】{title}（{period}）\n"
        f"{kpi_lines}\n\n"
        f"■ 主なポイント・ネクストアクション\n"
        f"{ins_lines or '・確定実績ベースで集計完了。詳細表およびPowerPoint参照。'}"
    )

    top_c = (res.get("top_customers") or ["お取引先"])[0]
    top_s = (res.get("top_skus") or ["主力品番"])[0]
    talk_script = (
        f"【商談トーク台本（3ステップ）】\n"
        f"① 導入（ファクト提示）：\n"
        f"  「{period}の最新実績データを確認したところ、{insights[0] if insights else title + 'について顕著な動きが出ております。'}」\n\n"
        f"② 提案の切り口：\n"
        f"  「特に {top_s} を中心に動きが活発なため、{top_c} 様の売り場・定番構成に合わせた追加導入／在庫確保をご提案したくお持ちしました。」\n\n"
        f"③ クロージング：\n"
        f"  「添付の提案スライド・お見積りをご確認いただき、まずは初回ロット・サンプル手配から進めさせていただけますでしょうか？」"
    )
    mail_text = res.get("draft_text") or (
        f"件名：{title}のご案内（スマイルキッズ株式会社）\n\n"
        f"ご担当者様\n\n"
        f"いつも大変お世話になっております。スマイルキッズ株式会社でございます。\n"
        f"最新の売れ筋・ご提案資料を取りまとめましたのでお送りいたします。\n\n"
        f"{ins_lines}\n\n"
        f"詳細は添付の資料をご確認いただき、ご不明点やお見積りのご要望がございましたらお気軽にご連絡ください。"
    )
    return {
        "meeting_brief": meeting_brief,
        "talk_script": talk_script,
        "mail_text": mail_text,
    }


def _suggest_similar_product_terms(unresolved_terms, df):
    """見つからなかった語に対して、実データから頻出の近い商品名キーワード候補を最大5件提案"""
    if df is None or df.empty or "商品名" not in df.columns:
        return []
    top_names = df["商品名"].dropna().astype(str).value_counts().head(200).index.tolist()
    tokens = []
    seen = set()
    for nm in top_names:
        for seg in re.findall(r'[一-龠々ァ-ヶー]{3,8}', unicodedata.normalize("NFKC", nm)):
            if seg not in seen and seg not in ("スマイル", "キッズ", "セット", "タイプ", "カラー"):
                seen.add(seg)
                tokens.append(seg)
    scored = []
    for tok in tokens:
        sc = 0
        for u in (unresolved_terms or []):
            common_chars = len(set(tok) & set(str(u)))
            sc = max(sc, common_chars)
        if sc > 0:
            scored.append((sc, tok))
    scored.sort(key=lambda x: (-x[0], len(x[1])))
    return [t for _, t in scored[:5]]


@st.cache_data(show_spinner=False, max_entries=1)
def _build_ai_search_index_cached(df_len, jan_len, logi_len, _df, _jan_title_dict, _logi_inv_map):
    """商品名・品番の正規化検索インデックスを1回だけキャッシュ構築（売上＋JAN＋ロジザード在庫を横断）"""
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
    for sk, l_inf in (_logi_inv_map or {}).items():
        l_nm = str((l_inf or {}).get("name", "") or "").strip()
        if l_nm:
            sku_norm_pairs.append((sk, _norm_search_text(f"{sk} {l_nm}")))
    all_norms = list({b for _, b in sku_norm_pairs} | {b for _, b in pname_norm_pairs})
    return sku_norm_pairs, pname_norm_pairs, all_norms


def _render_cockpit_charts(res):
    """現在の分析結果からPlotlyのインタラクティブ棒グラフ／推移グラフを最大2枚横並び描画する"""
    if go is None:
        return
    tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
    if not tabs_data:
        return
    sort_by = res.get("sort_by", "sales")
    charts = []

    for tl, td in tabs_data:
        clean_l = re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', str(tl)).strip()
        # 月別推移（2ヶ月以上）
        if "月別推移" in clean_l and len(td) >= 2 and "年月" in td.columns:
            v_col = "数量" if (sort_by == "qty" and "数量" in td.columns) else "販売金額"
            if v_col in td.columns:
                sub = td.tail(12)
                fig = go.Figure(go.Bar(
                    x=sub["年月"].astype(str), y=sub[v_col],
                    marker_color="#2563eb",
                    text=sub[v_col].map(lambda v: f"{int(v):,}"),
                    textposition="outside",
                ))
                fig.update_layout(
                    title=dict(text=f"📅 月別 {v_col} 推移", font=dict(size=14)),
                    height=300, margin=dict(l=16, r=16, t=40, b=24),
                    plot_bgcolor="#ffffff", paper_bgcolor="#ffffff",
                    yaxis=dict(gridcolor="#e2e8f0"),
                )
                charts.append(fig)
        # 横棒グラフ（商品別・会社別・離脱リスク・おすすめ提案・低粗利・リピート切れ・急伸トレンド）
        elif any(k in clean_l for k in ("商品別", "会社別", "離脱リスク", "おすすめ提案", "低粗利", "リピート切れ", "急伸トレンド", "連絡すべき")) and "クロス" not in clean_l:
            lbl_col = "商品名" if "商品名" in td.columns else ("得意先名" if "得意先名" in td.columns else None)
            if "ダウン" in clean_l or "アップ" in clean_l or "急伸" in clean_l:
                cand_vals = ["数量増減", "売上増減", "数量", "販売金額"]
            elif "リピート切れ" in clean_l:
                cand_vals = ["月平均売上", "直近12ヶ月売上"]
            else:
                cand_vals = (["数量", "全社販売数", "当年数量", "販売金額", "当年売上", "前年売上"] if sort_by == "qty"
                             else ["販売金額", "当年売上", "前年売上", "全社売上", "数量"])
            v_col = next((c for c in cand_vals if c in td.columns), None)
            if lbl_col and v_col and len(td) >= 2:
                sub = td.head(8).iloc[::-1]
                labels = [
                    (f"{r['商品コード']} {str(r[lbl_col])[:12]}" if ("商品コード" in sub.columns and lbl_col == "商品名") else str(r[lbl_col]).replace("株式会社", "㈱")[:16])
                    for _, r in sub.iterrows()
                ]
                color_bar = "#dc2626" if any(k in clean_l for k in ("ダウン", "離脱", "低粗利", "リピート切れ", "連絡すべき")) else (
                    "#059669" if any(k in clean_l for k in ("アップ", "急伸", "おすすめ")) else ("#0d9488" if "会社別" in clean_l else "#2563eb")
                )
                fig = go.Figure(go.Bar(
                    x=sub[v_col], y=labels, orientation="h",
                    marker_color=color_bar,
                    text=sub[v_col].map(lambda v: (f"{int(v):+,}" if "増減" in v_col else (f"¥{int(v):,}" if any(k in v_col for k in ("金額", "売上")) else f"{int(v):,}"))),
                    textposition="outside",
                ))
                fig.update_layout(
                    title=dict(text=f"📊 {clean_l.split('（')[0]} TOP{len(sub)}（{v_col}）", font=dict(size=14)),
                    height=300, margin=dict(l=10, r=50, t=40, b=20),
                    plot_bgcolor="#ffffff", paper_bgcolor="#ffffff",
                    xaxis=dict(gridcolor="#e2e8f0"),
                )
                charts.append(fig)
        if len(charts) >= 2:
            break

    if len(charts) == 1:
        st.plotly_chart(charts[0], use_container_width=True, config={"displayModeBar": False})
    elif len(charts) >= 2:
        g1, g2 = st.columns(2)
        with g1:
            st.plotly_chart(charts[0], use_container_width=True, config={"displayModeBar": False})
        with g2:
            st.plotly_chart(charts[1], use_container_width=True, config={"displayModeBar": False})


def _render_kpi_cards_html(kpis):
    """4つのKPIカードを描画（Markdownコードブロック誤認識を防ぐため先頭インデントなしの1行HTMLで構築）"""
    if not kpis:
        return
    colors = ["#2563eb", "#0d9488", "#d97706", "#1e3a8a"]
    cards_html = []
    for idx, kp in enumerate(kpis[:4]):
        ac = colors[idx % len(colors)]
        lbl = str(kp.get("label", ""))
        val = str(kp.get("value", "-"))
        sub = str(kp.get("sub", ""))
        cards_html.append(
            f'<div style="flex:1; min-width:170px; background:#ffffff; border:1px solid #cbd5e1; border-left:5px solid {ac}; border-radius:10px; padding:12px 14px; box-shadow:0 1px 3px rgba(15,23,42,0.06);">'
            f'<div style="font-size:11.5px; font-weight:700; color:#64748b;">{lbl}</div>'
            f'<div style="font-size:21px; font-weight:800; color:#0f172a; margin-top:3px;">{val}</div>'
            f'<div style="font-size:11.5px; font-weight:600; color:{ac}; margin-top:2px;">{sub}</div>'
            f'</div>'
        )
    st.markdown(
        '<div style="display:flex; flex-wrap:wrap; gap:10px; margin:6px 0 12px 0;">' + "".join(cards_html) + "</div>",
        unsafe_allow_html=True,
    )


def render_ai_assistant_view(ctx):
    """🤖 AI営業参謀（1画面コックピット・選択式深掘り・問題解決・資料作成フォロー）を描画"""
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
    yayoi_kakuho_df = ctx.get("yayoi_kakuho_df")
    hacchu_master_map = ctx["hacchu_master_map"]
    inv_files_meta = ctx.get("inv_files_meta") or {}
    b2b_cache_dict = ctx.get("b2b_cache_dict") or {}
    is_mobile_view = bool(ctx.get("is_mobile_view", False))
    _norm_comp_key_strict = ctx["_norm_comp_key_strict"]
    render_universal_table = ctx["render_universal_table"]

    # 4ソース鮮度ガード ＆ 疑似RT用B2Bキャッシュ集計（数ms・API非実行）
    freshness_info = evaluate_four_source_freshness(
        aoyama_ts=inv_files_meta.get("aoyama_ts"),
        nagoya_ts=inv_files_meta.get("nagoya_ts"),
        b2b_updated_at=b2b_cache_dict.get("updated_at"),
        kakuho_ts=inv_files_meta.get("kakuho_ts"),
        hacchu_ts=inv_files_meta.get("hacchu_ts"),
    )
    b2b_rt_summary = sanitize_b2b_orders_for_rt_stock(
        b2b_cache_dict.get("orders_map") or {},
        anchor_dt=freshness_info.get("anchor_dt"),
    )

    # 商品提案・進捗管理ダッシュボード連携用コンテキスト＆データ読込（未反映の12月追加・削除も初回自動同期）
    prop_ctx = None
    all_proposals_list = []
    if ctx.get("BASE_DIR") and ctx.get("GDRIVE_SYNC_DIR") and ctx.get("_load_newest_json_from_paths"):
        prop_ctx = {
            "BASE_DIR": ctx.get("BASE_DIR", ""),
            "BASE_SHARE": ctx.get("BASE_SHARE", ""),
            "OTHER_DATA_DIR": ctx.get("OTHER_DATA_DIR", ""),
            "GDRIVE_SYNC_DIR": ctx.get("GDRIVE_SYNC_DIR", ""),
            "_atomic_write_json": ctx.get("_atomic_write_json"),
            "_mirror_json_to_sync_cache": ctx.get("_mirror_json_to_sync_cache"),
            "_load_newest_json_from_paths": ctx.get("_load_newest_json_from_paths"),
            "_fetch_latest_json_from_gdrive": ctx.get("_fetch_latest_json_from_gdrive"),
            "get_gdrive_service_and_folder": ctx.get("get_gdrive_service_and_folder"),
            "upload_file_to_gdrive": ctx.get("upload_file_to_gdrive"),
            "_clickable_prod_table_func": ctx.get("_clickable_prod_table_func"),
        }
        try:
            if not st.session_state.get("_prop_auto_scan_checked"):
                st.session_state["_prop_auto_scan_checked"] = True
                if _count_unindexed_local_proposal_files(prop_ctx) > 0:
                    scan_and_rebuild_proposals_drive_cache(prop_ctx)
            all_proposals_list = load_saved_proposals(prop_ctx) or []
        except Exception:
            all_proposals_list = []

    st.markdown(
        """
        <div style="background:linear-gradient(90deg,#0f172a,#1e3a8a,#0369a1); color:#fff; padding:14px 18px; border-radius:12px; margin-bottom:10px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
            <div>
                <div style="font-size:19px; font-weight:800;">🤖 AI営業参謀コックピット（会話深掘り・クリック攻略カルテ・資料自動作成）</div>
                <div style="font-size:12px; color:#e0f2fe; margin-top:3px;">
                    🆓 完全無料・🔒 社外送信ゼロ ｜ <b>連続会話分析・表クリック360°攻略カルテ・商談1分ブリーフ・単価統制・ついで買い発掘・季節先取り・商品提案連動</b>を1画面で完結
                </div>
            </div>
            <div style="background:rgba(255,255,255,0.18); border:1px solid rgba(255,255,255,0.35); border-radius:999px; padding:4px 12px; font-size:11.5px; font-weight:700; color:#f0f9ff;">
                🏆 v3.0 エース完全体
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    sku_norm_pairs, pname_norm_pairs, all_prod_norms = _build_ai_search_index_cached(
        len(df), len(jan_title_dict or {}), len(logi_inv_map or {}), df, jan_title_dict, logi_inv_map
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
    if "ai_ast_active_idx" not in st.session_state:
        st.session_state["ai_ast_active_idx"] = -1

    hist = st.session_state["ai_ast_history"]
    if hist:
        if st.session_state["ai_ast_active_idx"] < 0 or st.session_state["ai_ast_active_idx"] >= len(hist):
            st.session_state["ai_ast_active_idx"] = len(hist) - 1

    active_item_pre = hist[st.session_state["ai_ast_active_idx"]] if hist else None
    prev_ctx_obj = None
    if active_item_pre and (active_item_pre.get("parsed") or {}).get("intent") not in (None, "not_found"):
        prev_ctx_obj = {
            "parsed": active_item_pre["parsed"],
            "top_customers": (active_item_pre.get("result") or {}).get("top_customers") or [],
            "top_skus": (active_item_pre.get("result") or {}).get("top_skus") or [],
        }

    # スマホ直通 `?view=stock&mobile=1` またはクイック在庫チャットモード表示
    is_stock_quick_mode = bool(st.session_state.get("_ai_stock_quick_mode")) or is_mobile_view
    if is_stock_quick_mode:
        sq1, sq2 = st.columns([3.5, 1.1])
        with sq1:
            st.markdown(
                f"<div style='background:#ecfdf5; border:1px solid #6ee7b7; border-radius:10px; padding:8px 12px; font-size:12.5px; color:#065f46; margin-bottom:8px;'>"
                f"📱 <b>外出先5秒即答 在庫チャットモード</b>（うろ覚え品番・大口数量OK：例 <code>2830 500個いける？</code> / <code>08PKある？</code>）<br>"
                f"<span style='font-size:11px;'>📡 {freshness_info.get('summary_line', '')}</span>"
                f"</div>",
                unsafe_allow_html=True,
            )
        with sq2:
            if st.button("🖥️ 通常AI表示へ", key="ai_exit_stock_quick_btn", use_container_width=True):
                st.session_state["_ai_stock_quick_mode"] = False
                st.rerun()

    # ==========================================================
    # 上部コマンドバー（下に溜まらない！常に画面最上段から即指示）
    # ==========================================================
    quick_trigger = None
    force_fresh_query = False
    with st.form("ai_cockpit_cmd_form", clear_on_submit=True):
        fc1, fc2, fc3 = st.columns([4.4, 1.35, 1.15])
        with fc1:
            typed_q = st.text_input(
                "質問・指示",
                placeholder="例：電池チェッカー → 続けて「ここ1年で売上が上がったところと下がったところを確認したい」 ／ 和気産業の商談準備 ／ 単価バラつき ／ 来月売れる商品",
                label_visibility="collapsed",
            )
        with fc2:
            keep_ctx_chk = st.checkbox(
                "🔗 今の結果を深掘り",
                value=bool(prev_ctx_obj),
                disabled=not bool(prev_ctx_obj),
                help="ONにすると、現在表示中の分析条件を引き継いで絞り込み・並べ替えします。別テーマを調べる時はOFFにしてください。",
            )
        with fc3:
            submitted_q = st.form_submit_button("🚀 分析・作成", type="primary", use_container_width=True)
        if submitted_q and typed_q and typed_q.strip():
            quick_trigger = typed_q.strip()
            force_fresh_query = not keep_ctx_chk

    # 7つの「エース営業マン・一発解決」シナリオボタン（スマホ／クイック在庫チャットモード時は折りたたんで即答カードをファーストビューに！）
    st_who = active_bookmark_staff or (cached_staff_list[0] if cached_staff_list else "")
    _btn_ctx = st.expander("⚡ 営業クイック分析ボタン（作戦・売れ数増減・提案・単価チェック）", expanded=False) if is_stock_quick_mode else st.container()
    with _btn_ctx:
        qc1, qc2, qc3, qc4, qc5, qc6, qc7 = st.columns(7)
        with qc1:
            if st.button("🌅 今日の営業作戦", use_container_width=True, key="ai_q_brief"):
                quick_trigger = f"{st_who}の今日の営業作戦ブリーフィングを出して" if st_who else "今日の営業作戦ブリーフィングを出して"
                force_fresh_query = True
        with qc2:
            if st.button("📉 売れ数ダウン", use_container_width=True, key="ai_q_down"):
                quick_trigger = "今期で売れ数が下がってる商品と原因を出して"
                force_fresh_query = True
        with qc3:
            if st.button("📈 売れ数アップ", use_container_width=True, key="ai_q_up"):
                quick_trigger = "今期で売れ数が上がってる商品を出して"
                force_fresh_query = True
        with qc4:
            if st.button("🔄 リピート切れ", use_container_width=True, key="ai_q_rep"):
                quick_trigger = f"{st_who}のリピート切れの常連得意先を教えて" if st_who else "リピート切れの常連得意先を教えて"
                force_fresh_query = True
        with qc5:
            if st.button("💡 商品提案資料", use_container_width=True, key="ai_q_props"):
                quick_trigger = "商品提案ダッシュボードの資料と進捗を一覧で出して"
                force_fresh_query = True
        with qc6:
            if st.button("⚠️ 低粗利・値上げ", use_container_width=True, key="ai_q_lowmgn"):
                quick_trigger = "今年度の低粗利チェックをして値上げ対象を洗い出して"
                force_fresh_query = True
        with qc7:
            if st.button("🏭 在庫・確保割れ", use_container_width=True, key="ai_q_inv"):
                quick_trigger = "確保割れ・要発注の在庫アラートを一覧で出して"
                force_fresh_query = True

        # 2段目：AI営業ならではの4大必殺ボタン（季節先取り・単価バラつき・ついで買い・増減同時比較）
        q2c1, q2c2, q2c3, q2c4 = st.columns(4)
        with q2c1:
            if st.button("📅 来月・再来月の季節先取り予告", use_container_width=True, key="ai_q_season"):
                quick_trigger = f"{st_who}の来月・再来月の季節先取りヒット予告を出して" if st_who else "来月・再来月の季節先取りヒット予告を出して"
                force_fresh_query = True
        with q2c2:
            if st.button("💰 単価バラつき・安売りチェック", use_container_width=True, key="ai_q_pdisp"):
                quick_trigger = "ここ1年の単価バラつき・安売りしてる得意先をチェックして"
                force_fresh_query = True
        with q2c3:
            if st.button("🔗 一緒に売れる商品（ついで買い）", use_container_width=True, key="ai_q_xsell"):
                quick_trigger = "ここ1年で一緒に売れる商品（ついで買い・セット提案）を発掘して"
                force_fresh_query = False
        with q2c4:
            if st.button("📈📉 ここ1年で上がった・下がった同時比較", use_container_width=True, key="ai_q_both"):
                quick_trigger = "ここ1年で売上が上がったところと下がったところを確認したい"
                force_fresh_query = False

    # 3段目（折りたたみ）：📋 メール／LINE丸ごとコピペ → 一括在庫チェック／見積・価格変更CSV・特価リストへ1タップ作成
    with st.expander("📋 メール／LINE「丸ごとコピペ」＆データ作成（一括在庫チェック・見積転送・価格変更CSV・処分品特価・バイヤー提案Excel）", expanded=False):
        ai_cp_txt = st.text_area(
            "メール・LINEの依頼文を丸ごと貼り付け（会社名・品番・数量・単価を自動分解）",
            key="ai_copilot_paste_txt",
            height=84,
            placeholder=(
                "例：株式会社ナスコム様\n"
                "ABO-2830A 100個\n"
                "ABO-2710A × 50\n"
                "（価格変更なら「株式会社ナスコム ABO-2830Aを1200円に変更」等もOK）"
            ),
            label_visibility="collapsed",
        )
        cp_b1, cp_b2, cp_b3, cp_b4 = st.columns(4)
        with cp_b1:
            btn_ai_stk = st.button("📦 この場で一括在庫チェック", type="primary", use_container_width=True, key="ai_cp_stk_btn")
        with cp_b2:
            btn_ai_q = st.button("📝 見積画面へ1タップ転送", use_container_width=True, key="ai_cp_quote_btn")
        with cp_b3:
            btn_ai_lot = st.button("🏷️ 価格変更CSV(n/u判定)へ転送", use_container_width=True, key="ai_cp_lot_btn")
        with cp_b4:
            btn_ai_sp = st.button("🔥 処分品特価・バイヤー提案Excelを開く", use_container_width=True, key="ai_cp_special_btn")

        _est_cands = ctx.get("est_cust_options") or all_customers
        _grp_cands = list((ctx.get("member_group_master_dict") or {}).keys()) or _est_cands

        if btn_ai_sp:
            st.session_state["_ai_transfer_to_quote"] = {"tab": "special"}
            st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
            st.rerun()
        elif btn_ai_stk or btn_ai_q or btn_ai_lot:
            p_mode_ai = "price" if btn_ai_lot else "quote"
            p_out = parse_natural_order_or_price_text(
                ai_cp_txt,
                all_skus=all_skus,
                company_candidates=_grp_cands if btn_ai_lot else _est_cands,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=("ABA-40", "ABA-507"),
                norm_comp_fn=_norm_comp_key_strict,
                mode=p_mode_ai,
            )
            if not p_out["items"] and not p_out.get("variant_choices"):
                st.warning("品番または商品名を読み取れませんでした。品番（例：`ABO-2830A 50個` や `ABO-08 50個`）を含めて貼り付けてください。")
            elif btn_ai_stk:
                stk_items_ai = list(p_out["items"])
                for _vc_ai in (p_out.get("variant_choices") or []):
                    for _vc_sk in _vc_ai["candidates"]:
                        stk_items_ai.append({"sku": _vc_sk, "qty": _vc_ai["qty"]})
                stk_df_ai, rep_ai = build_bulk_stock_check_df(
                    stk_items_ai,
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    hacchu_master_map=hacchu_master_map,
                    jan_title_dict=jan_title_dict,
                    b2b_rt_summary=b2b_rt_summary,
                    freshness_info=freshness_info,
                )
                st.session_state["_ai_cp_stock_result"] = {"df": stk_df_ai, "reply": rep_ai, "unresolved": p_out["unresolved_lines"]}
            elif btn_ai_q:
                st.session_state["_ai_transfer_to_quote"] = {
                    "tab": "quote",
                    "company": p_out["company"],
                    "items": p_out["items"],
                    "variant_choices": p_out.get("variant_choices") or [],
                    "raw_text": ai_cp_txt,
                }
                st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
                st.rerun()
            elif btn_ai_lot:
                from views.quotation_view import EST_RANK_MULTIPLIERS, resolve_lot_price_for_comp_sku, resolve_sku_details
                tgt_c_ai = p_out["company"] or ""
                _norm_rk_fn = ctx.get("_normalize_cust_rank_label")
                def _ai_resolve_sku_det(sk_a, rk_a="AUTO", comp_a=""):
                    return resolve_sku_details(
                        sk_a,
                        rank_selection=rk_a,
                        cust_comp_name=comp_a,
                        jan_title_dict=jan_title_dict,
                        code_to_name_map=jan_title_dict,
                        jan_master_dict=jan_master_dict,
                        cost_master_dict=cost_master_dict,
                        member_default_min_map=member_default_min_map,
                        member_cust_sku_map=member_cust_sku_map,
                        est_cust_rank_map=est_cust_rank_map,
                        rank_price_master_map=rank_price_master_map,
                        rank_multipliers=dict(ctx.get("EST_RANK_MULTIPLIERS") or EST_RANK_MULTIPLIERS),
                        norm_comp_fn=_norm_comp_key_strict,
                        normalize_rank_fn=_norm_rk_fn or (lambda x: str(x or "").strip()),
                    )
                _, lot_recs_ai, _ = build_price_change_preview_rows(
                    tgt_c_ai,
                    p_out["items"],
                    member_cust_sku_map=member_cust_sku_map,
                    cost_master_dict=cost_master_dict,
                    member_default_min_map=member_default_min_map,
                    jan_title_dict=jan_title_dict,
                    resolve_lot_price_fn=lambda c_a, s_a: resolve_lot_price_for_comp_sku(c_a, s_a, member_cust_sku_map, _norm_comp_key_strict),
                    resolve_sku_details_fn=_ai_resolve_sku_det,
                    norm_comp_fn=_norm_comp_key_strict,
                )
                st.session_state["_ai_transfer_to_quote"] = {
                    "tab": "lot",
                    "company": tgt_c_ai,
                    "lot_records": lot_recs_ai,
                    "items": p_out["items"],
                    "variant_choices": p_out.get("variant_choices") or [],
                    "raw_text": ai_cp_txt,
                }
                st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
                st.rerun()

        _ai_stk_res = st.session_state.get("_ai_cp_stock_result")
        if _ai_stk_res and isinstance(_ai_stk_res.get("df"), pd.DataFrame) and not _ai_stk_res["df"].empty:
            render_universal_table(_ai_stk_res["df"], max_h=280)
            st.code(_ai_stk_res["reply"], language="text")
            if _ai_stk_res.get("unresolved"):
                st.warning("⚠️ 読み取れなかった行：" + " / ".join(_ai_stk_res["unresolved"][:5]))

    # ==========================================================
    # クエリ実行＆履歴追加（追加後は最新をアクティブ表示）
    # ==========================================================
    pending_prompt = st.session_state.pop("_ai_pending_prompt", None)
    pending_fresh = st.session_state.pop("_ai_pending_fresh", False)
    active_prompt = quick_trigger or pending_prompt

    if active_prompt:
        ov_cust = st.session_state.pop("_ai_override_cust", "")
        ov_sku = st.session_state.pop("_ai_override_sku", "")
        use_prev_ctx = None if (force_fresh_query or pending_fresh or ov_cust or ov_sku) else prev_ctx_obj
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
            prev_context=use_prev_ctx,
        )

        intent = parsed["intent"]
        # ★ 日本語商品名のあいまい検索救済（品番未指定かつ通常一致0件の時のみ発動：ダンボールストッカー・ぶざー・といれ等の表記ゆれで0件を防ぐ！）
        _no_prod_hit = (not parsed.get("exact_skus")) and (not parsed.get("prefix_skus")) and (not parsed.get("product_keywords"))
        _unres_terms = parsed.get("unresolved_terms") or []
        if _no_prod_hit and _unres_terms and intent in ("not_found", "inventory"):
            _sku_title_pool = {}
            for _sk_f in all_skus:
                _nm_f = str((jan_title_dict or {}).get(_sk_f) or (logi_inv_map or {}).get(_sk_f, {}).get("name") or "").strip()
                if _nm_f:
                    _sku_title_pool[_sk_f] = _nm_f
            if df is not None and not df.empty and "商品コード" in df.columns and "商品名" in df.columns:
                for _sk_d, _nm_d in df.dropna(subset=["商品コード", "商品名"]).drop_duplicates("商品コード")[["商品コード", "商品名"]].values:
                    if str(_sk_d) not in _sku_title_pool:
                        _sku_title_pool[str(_sk_d)] = str(_nm_d)
            _fz_hits = fuzzy_match_skus_by_jp_name(_unres_terms, _sku_title_pool, min_score=0.52, max_results=10)
            if _fz_hits:
                parsed["exact_skus"] = [_sk_h for _sk_h, _ in _fz_hits]
                parsed["resolution_notes"] = list(parsed.get("resolution_notes") or []) + [
                    f"💡 商品名のあいまい検索で「{' / '.join(_unres_terms)}」から {len(_fz_hits)}品番を自動抽出しました"
                ]
                _has_inv_hint = any(k in active_prompt for k in ("在庫", "確保", "発注", "欠品", "入荷", "フリー", "即納", "未検品", "納期", "ある？", "ある?", "いける", "行ける", "足りる", "出せる"))
                intent = "inventory" if (intent == "inventory" or _has_inv_hint or is_stock_quick_mode) else "product_sales"
                parsed["intent"] = intent

        # 外出先在庫チャットモード中は、商品名だけ入力（「ダンボールストッカー」「ドアノブレバー」等）でも在庫照会へ直行！
        if is_stock_quick_mode and intent == "product_sales" and not any(k in active_prompt for k in ("売上", "販売金額", "売れ数", "ランキング", "推移", "前年")):
            intent = "inventory"
            parsed["intent"] = "inventory"
        cand_customers = parsed["customers"]
        result = None

        if intent == "not_found":
            unres = parsed.get("unresolved_terms") or []
            sugg = _suggest_similar_product_terms(unres, df)
            result = {
                "title": "該当商品未一致",
                "summary_md": (
                    f"### ⚠️ 「{' / '.join(unres)}」に一致する商品が見つかりませんでした\n"
                    f"- 無関係な商品が混ざるのを防ぐため、全社データへの自動切替は行っていません。\n"
                    f"- 下のキーワード候補から選ぶか、品番・別の言い方で再検索してください。"
                ),
                "df": pd.DataFrame(),
                "tabs": [],
                "alt_keywords": sugg,
                "draft_text": "",
                "notebook_md": "",
            }
        elif intent == "meeting_prep":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = build_customer_ace_dossier(
                grp_targets, grp_disp, df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                est_cust_rank_map=est_cust_rank_map,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                norm_comp_fn=_norm_comp_key_strict,
            ) or {"title": "商談準備", "summary_md": "対象得意先のデータが見つかりませんでした。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "price_dispersion":
            result = execute_price_dispersion_audit_query(
                df, parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                member_default_min_map=member_default_min_map,
                cost_master_dict=cost_master_dict,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "cross_sell":
            result = execute_cross_sell_basket_query(
                df, parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "seasonal_preview":
            result = execute_seasonal_preview_query(
                df, latest_ym,
                staff_filter=parsed["staff"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "trend_both":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = execute_trend_both_query(
                parsed.get("trend_metric", "sales"), df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                target_customers=grp_targets,
                cust_disp=grp_disp,
                staff_filter=parsed["staff"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "proposal_docs":
            result = execute_proposal_docs_query(
                all_proposals_list,
                active_prompt,
                staff_filter=parsed["staff"],
                exact_skus=parsed["exact_skus"],
                product_keywords=parsed["product_keywords"],
                s_ym=parsed["s_ym"],
                e_ym=parsed["e_ym"],
                period_explicit=bool(parsed.get("period_explicit")),
                period_label=parsed["period_label"],
                top_n=parsed.get("top_n"),
            )
        elif intent == "sku_compare":
            result = build_multi_sku_comparison(
                parsed["exact_skus"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                member_default_min_map=member_default_min_map,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
            )
        elif intent == "morning_briefing":
            result = execute_morning_briefing_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
                latest_ym=latest_ym,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "repeat_overdue":
            result = execute_repeat_overdue_query(
                parsed["staff"], df, valid_ym, latest_ym,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "trend_mover":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = execute_trend_mover_query(
                parsed.get("trend_direction", "down"), parsed.get("trend_metric", "qty"), df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                target_customers=grp_targets,
                cust_disp=grp_disp,
                staff_filter=parsed["staff"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "metric_filter":
            result = execute_metric_filter_query(
                parsed["metric_filters"], parsed["filter_entity"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "risk_recovery":
            result = execute_risk_recovery_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "new_product_analysis":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = execute_new_product_query(
                grp_disp, df,
                parsed["s_ym"], parsed["e_ym"], parsed["period_label"], latest_ym,
                target_customers=grp_targets,
                member_cust_sku_map=member_cust_sku_map,
                proposal_mode=parsed.get("proposal_mode", "recommend"),
                norm_comp_fn=_norm_comp_key_strict,
                has_slow_kw=parsed.get("has_slow_kw", True),
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                member_default_min_map=member_default_min_map,
                jan_title_dict=jan_title_dict,
                top_n=parsed.get("top_n"),
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "customer_proposal":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            if grp_targets:
                result = execute_customer_proposal_query(
                    grp_disp, df,
                    parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                    target_customers=grp_targets,
                    member_cust_sku_map=member_cust_sku_map,
                    proposal_mode=parsed.get("proposal_mode", "recommend"),
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    member_default_min_map=member_default_min_map,
                    cost_master_dict=cost_master_dict,
                    jan_title_dict=jan_title_dict,
                    est_cust_rank_map=est_cust_rank_map,
                    norm_comp_fn=_norm_comp_key_strict,
                    top_n=parsed.get("top_n"),
                )
                result["alt_customers"] = grp_alts
            else:
                result = {
                    "title": "提案先未特定",
                    "summary_md": "⚠️ 提案先の会社名を特定できませんでした。下の **「🎛️ 選択式・深掘りスタジオ」** から会社を選んで「💡 未導入提案ネタ」を押してください！",
                    "df": pd.DataFrame(),
                    "tabs": [],
                    "draft_text": "",
                    "notebook_md": "",
                }
        elif intent == "low_margin_audit":
            result = execute_low_margin_audit_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                customer_filter=cand_customers[0] if cand_customers else "",
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "customer_price":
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
                    "summary_md": "⚠️ 会社名を特定できませんでした。下の深掘りスタジオから会社を選んで「🏷️ 現状価格」を押してください！",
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
                resolution_notes=parsed["resolution_notes"],
                alt_keywords=parsed["alt_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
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
                top_n=parsed.get("top_n"),
            )
            result["alt_customers"] = cand_customers[1:6]
        elif intent == "inventory":
            _q_for_fz = _clean_query_for_fuzzy(active_prompt)
            _is_alert_query = (
                any(k in str(active_prompt or "") for k in ("アラート", "確保割れ", "要発注", "一覧", "全部", "全て", "在庫状況"))
                or (not _q_for_fz and not parsed.get("exact_skus") and not parsed.get("prefix_skus") and not parsed.get("product_keywords"))
            )
            _df_name_map = {}
            if df is not None and not df.empty and "商品コード" in df.columns and "商品名" in df.columns:
                _df_name_map = (
                    df.dropna(subset=["商品コード", "商品名"])
                    .drop_duplicates("商品コード")
                    .set_index("商品コード")["商品名"]
                    .astype(str)
                    .to_dict()
                )
            result = execute_inventory_query(
                parsed["exact_skus"], parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                b2b_rt_summary=b2b_rt_summary,
                freshness_info=freshness_info,
                req_qty=int(parsed.get("req_qty") or 1),
                allow_alert_fallback=_is_alert_query,
                extra_name_map=_df_name_map,
            )
            # ★ 商品名指定の在庫検索で0件だった場合：日本語あいまい検索で自動救済（ダンボールストッカー・ドアノブレバー・はさみ等）
            if (
                isinstance(result.get("df"), pd.DataFrame)
                and result["df"].empty
                and not parsed.get("exact_skus")
                and not parsed.get("prefix_skus")
                and not _is_alert_query
                and len(_q_for_fz) >= 2
            ):
                _inv_title_pool = {}
                for _sk_i in set(list((logi_inv_map or {}).keys()) + list((jan_title_dict or {}).keys()) + list((hacchu_master_map or {}).keys()) + list(_df_name_map.keys())):
                    _nm_i = str((jan_title_dict or {}).get(_sk_i) or (logi_inv_map or {}).get(_sk_i, {}).get("name") or _df_name_map.get(_sk_i) or "").strip()
                    if _nm_i:
                        _inv_title_pool[_sk_i] = _nm_i
                _fz_inv_hits = fuzzy_match_skus_by_jp_name(_q_for_fz, _inv_title_pool, min_score=0.50, max_results=10)
                if _fz_inv_hits:
                    parsed["exact_skus"] = [_sh for _sh, _ in _fz_inv_hits]
                    parsed["resolution_notes"] = list(parsed.get("resolution_notes") or []) + [
                        f"💡 商品名のあいまい検索で「{_q_for_fz}」から {len(_fz_inv_hits)}品番を抽出しました"
                    ]
                    result = execute_inventory_query(
                        parsed["exact_skus"], [],
                        product_keywords=[],
                        logi_inv_map=logi_inv_map,
                        yayoi_kakuho_map=yayoi_kakuho_map,
                        hacchu_master_map=hacchu_master_map,
                        jan_title_dict=jan_title_dict,
                        b2b_rt_summary=b2b_rt_summary,
                        freshness_info=freshness_info,
                        req_qty=int(parsed.get("req_qty") or 1),
                        allow_alert_fallback=False,
                        extra_name_map=_df_name_map,
                    )
        else:
            result = execute_staff_summary_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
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
        st.session_state["ai_ast_active_idx"] = len(st.session_state["ai_ast_history"]) - 1
        hist = st.session_state["ai_ast_history"]

    # ==========================================================
    # 初期ウェルカム画面（履歴が空のとき：選択スタートもすぐできる）
    # ==========================================================
    if not hist:
        st.markdown(
            """
            <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:12px; padding:16px 20px; margin-top:8px;">
                <div style="font-size:15px; font-weight:800; color:#0f172a; margin-bottom:8px;">✨ 営業の「困った！」を1画面で解決できます</div>
                <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(220px, 1fr)); gap:10px; font-size:12.5px; color:#334155;">
                    <div style="background:#fff; border:1px solid #e2e8f0; border-radius:8px; padding:10px;"><b>🚨 売上挽回・離脱防止</b><br>「今月ヤバい得意先は？」「目標達成するにはどこを攻める？」</div>
                    <div style="background:#fff; border:1px solid #e2e8f0; border-radius:8px; padding:10px;"><b>💡 商談の提案ネタ発掘</b><br>「〇〇社に何を提案すればいい？」→ 在庫あり×未導入の売れ筋を即提案</div>
                    <div style="background:#fff; border:1px solid #e2e8f0; border-radius:8px; padding:10px;"><b>📊 会議資料・提案書を1クリック</b><br>「先月の防災トイレの売れ数」→ グラフ付きPPTX・Excel・トーク台本を即作成</div>
                    <div style="background:#fff; border:1px solid #e2e8f0; border-radius:8px; padding:10px;"><b>🏷️ 値上げ・粗利防衛</b><br>「〇〇社に10%値上げ試算」「低粗利チェック」→ 根拠資料と案内メール一括出力</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        # 初期状態でも会社・品番をプルダウン選択＆複数品番比較してすぐ開始できるパネル
        with st.container(border=True):
            st.markdown("**🎯 会社名・品番を選んで一発スタート（複数品番の見比べもここから即OK！）**")
            sc1, sc2, sc3, sc4 = st.columns([2.2, 1.5, 1.4, 1.0])
            with sc1:
                init_c = st.selectbox("🏢 得意先を選択", ["（選択してください）"] + all_customers, key="ai_init_c")
            with sc2:
                init_s = st.selectbox("📦 品番を選択", ["（選択してください）"] + all_skus, key="ai_init_s")
            with sc3:
                init_m = st.selectbox("📌 やりたいこと", ["🔥 商談前1分ブリーフ（攻略カルテ）", "💡 未導入おすすめ提案ネタ", "🏷️ 現状価格＆10%値上げ試算", "🏢 得意先の売上＆前年比", "📦 商品全体の売れ筋分析", "🔗 一緒に売れる商品（ついで買い）", "🏭 在庫・確保確認"], key="ai_init_m")
            with sc4:
                st.write("")
                if st.button("🚀 実行", type="primary", use_container_width=True, key="ai_init_go"):
                    if init_m.startswith("🔥") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} の商談準備（1分ブリーフ）を作って"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("💡") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} に何を提案すればいい？"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🏷️") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} の現状の価格登録データを出して（10%値上げ試算）"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🏢") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} の今年度の売上と前年比を出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("📦") and init_s != "（選択してください）":
                        st.session_state["_ai_override_sku"] = init_s
                        st.session_state["_ai_pending_prompt"] = f"{init_s} の今年度の全体販売金額を商品別と会社別で出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🔗") and init_s != "（選択してください）":
                        st.session_state["_ai_override_sku"] = init_s
                        st.session_state["_ai_pending_prompt"] = f"{init_s} と一緒に売れる商品（ついで買い）を発掘して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🏭"):
                        if init_s != "（選択してください）":
                            st.session_state["_ai_override_sku"] = init_s
                            st.session_state["_ai_pending_prompt"] = f"{init_s} の在庫と確保数を教えて"
                        else:
                            st.session_state["_ai_pending_prompt"] = "確保割れ・要発注の在庫アラートを一覧で出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    else:
                        st.warning("メニューに合わせて得意先または品番を選択してください。")
            mc1, mc2, mc3, mc4 = st.columns([2.6, 1.0, 1.0, 1.05])
            with mc1:
                init_cmp = st.multiselect(
                    "⚖️ 複数品番を選んで今すぐ徹底比較（例：ABO-2830A, ABO-2710A, ABO-20050）",
                    all_skus[:600],
                    format_func=lambda sk: f"{sk} ｜ {(jan_title_dict or {}).get(sk, '')[:20]}",
                    max_selections=8,
                    key="ai_init_cmp_skus",
                )
            with mc2:
                st.write("")
                if st.button("⚖️ 選択品番を比較", use_container_width=True, key="ai_init_cmp_go", disabled=len(init_cmp) < 2):
                    st.session_state["_ai_pending_prompt"] = f"{'と'.join(init_cmp)}を比較して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
            with mc3:
                st.write("")
                if st.button("🚽 先月の防災トイレ", use_container_width=True, key="ai_init_toilet_go"):
                    st.session_state["_ai_pending_prompt"] = "先月の防災トイレの売れ数を商品別と会社別で出して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
            with mc4:
                st.write("")
                if st.button("💡 12月の商品提案資料", use_container_width=True, key="ai_init_prop12_go"):
                    st.session_state["_ai_pending_prompt"] = "商品提案の12月の資料と進捗を出して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
        st.stop()

    # ==========================================================
    # 🧭 パンくず履歴バー（横に並んで1クリック切替・下に溜まらない！）
    # ==========================================================
    act_idx = st.session_state["ai_ast_active_idx"]
    bc_cols = st.columns([1.0] * len(hist) + [0.75])
    for hi, h_it in enumerate(hist):
        h_title = str((h_it.get("result") or {}).get("title") or h_it["query"])
        short_t = h_title.split("_")[0][:11]
        is_cur = (hi == act_idx)
        with bc_cols[hi]:
            if st.button(
                f"{'▶ ' if is_cur else ''}{hi + 1}. {short_t}",
                key=f"ai_bc_{hi}",
                type="primary" if is_cur else "secondary",
                use_container_width=True,
                help=f"質問: {h_it['query']} ({h_it['ts']})",
            ):
                st.session_state["ai_ast_active_idx"] = hi
                st.rerun()
    with bc_cols[-1]:
        if st.button("🧹 クリア", key="ai_bc_clear", use_container_width=True):
            st.session_state["ai_ast_history"] = []
            st.session_state["ai_ast_active_idx"] = -1
            st.rerun()

    # ==========================================================
    # メインステージ（選択中の1件のみを集中表示！）
    # ==========================================================
    cur_item = hist[act_idx]
    cur_parsed = cur_item.get("parsed") or {}
    res = cur_item.get("result") or {}
    today_s = _now_jst_safe().strftime("%Y/%m/%d")
    today_fn = _now_jst_safe().strftime("%Y%m%d")

    st.markdown(f"#### 🎯 分析テーマ：`{cur_item['query']}`　`({cur_item['ts']})`")
    if cur_parsed.get("inherited_note"):
        st.caption(f"🔗 {cur_parsed['inherited_note']}（期間：{cur_parsed.get('period_label', '')}）")

    # ★ 外出先5秒即答 専用在庫チャットカード（intent == "inventory" かつ該当品番あり時はスクロールゼロで最上部即答！）
    if cur_parsed.get("intent") == "inventory":
        _stk_targets = list(cur_parsed.get("exact_skus") or [])
        for _, _phits in (cur_parsed.get("prefix_skus") or []):
            for _ph in _phits:
                if _ph not in _stk_targets:
                    _stk_targets.append(_ph)
        if not _stk_targets and isinstance(res.get("df"), pd.DataFrame) and not res["df"].empty and "商品コード" in res["df"].columns:
            _stk_targets = res["df"]["商品コード"].dropna().astype(str).head(10).tolist()
        if _stk_targets:
            for _rn_inv in (cur_parsed.get("resolution_notes") or []):
                st.caption(f"💡 {_rn_inv}")
            _stk_cust = (cur_parsed.get("customers") or [""])[0]
            render_instant_stock_chat_card(
                _stk_targets,
                req_qty=int(cur_parsed.get("req_qty") or 1),
                customer_name=_stk_cust,
                staff_name=active_bookmark_staff or "",
                act_idx=act_idx,
                all_skus=all_skus,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                yayoi_kakuho_df=yayoi_kakuho_df,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                jan_master_dict=jan_master_dict,
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                est_cust_rank_map=est_cust_rank_map,
                rank_price_master_map=rank_price_master_map,
                rank_multipliers=ctx.get("EST_RANK_MULTIPLIERS"),
                norm_comp_fn=_norm_comp_key_strict,
                normalize_rank_fn=ctx.get("_normalize_cust_rank_label"),
                b2b_rt_summary=b2b_rt_summary,
                freshness_info=freshness_info,
                render_universal_table_fn=render_universal_table,
                is_mobile_view=is_mobile_view,
            )
            # 翌朝8:30自動答え合わせログ（翌朝のロジザード実 avail_qty と同一基準：avail_qty - b2b_net_deduct を予測保存）
            _rt_log_dir = ctx.get("GDRIVE_SYNC_DIR") or ctx.get("BASE_DIR") or ""
            if _rt_log_dir and logi_inv_map:
                try:
                    _pred_map = {}
                    for _psk in _stk_targets[:20]:
                        _inf_p = compute_pseudo_rt_sku_stock(
                            _psk,
                            logi_inv_map=logi_inv_map,
                            yayoi_kakuho_map=yayoi_kakuho_map,
                            hacchu_master_map=hacchu_master_map,
                            b2b_rt_summary=b2b_rt_summary,
                            freshness_info=freshness_info,
                        )
                        _pred_map[_psk] = max(0, int(_inf_p["avail_qty"]) - int(_inf_p["b2b_net_deduct"]))
                    record_and_verify_rt_stock_log(
                        os.path.join(_rt_log_dir, "_rt_stock_verify_log.json"),
                        anchor_date_str=b2b_rt_summary.get("anchor_date_str", ""),
                        sku_predictions=_pred_map,
                        actual_logi_map=logi_inv_map,
                    )
                except Exception:
                    pass
            # ヒット品番の在庫・発注検討一覧表は初期状態で開いて表示！
            if isinstance(res.get("df"), pd.DataFrame) and not res["df"].empty:
                with st.expander(f"📋 ヒット品番の在庫・発注検討一覧表（{len(res['df']):,}件）", expanded=True):
                    render_universal_table(res["df"].head(200), max_h=340)
            st.stop()

    # ★ 在庫照会で1件もヒットしなかった場合：原因診断を必ず表示（無言で何も出ない状態をなくす）
    if cur_parsed.get("intent") == "inventory":
        _inv_df_chk = res.get("df")
        if not (isinstance(_inv_df_chk, pd.DataFrame) and not _inv_df_chk.empty):
            _kw_lbl = " / ".join(_format_clause_label(k) for k in (cur_parsed.get("product_keywords") or [])) or "（なし）"
            st.error("🔎 該当する在庫品番が見つかりませんでした。")
            st.markdown(
                f"- 解釈した検索条件：`{_kw_lbl}` ／ 品番：`{', '.join(cur_parsed.get('exact_skus') or []) or '（なし）'}`\n"
                f"- 照合対象：ロジザード登録 **{len(logi_inv_map or {}):,}品番** ／ 商品名マスタ **{len(jan_title_dict or {}):,}品番**\n"
                f"- 商品名の一部（例：`ストッカー`）や、品番（例：`ADS-001`）でもお試しください。"
            )
            _pool_dbg = {}
            for _sk_d in set(list((logi_inv_map or {}).keys()) + list((jan_title_dict or {}).keys())):
                _nm_d = str((jan_title_dict or {}).get(_sk_d) or (logi_inv_map or {}).get(_sk_d, {}).get("name") or "").strip()
                if _nm_d:
                    _pool_dbg[_sk_d] = _nm_d
            _q_dbg = _clean_query_for_fuzzy(cur_item["query"])
            _near = fuzzy_match_skus_by_jp_name(_q_dbg, _pool_dbg, min_score=0.35, max_results=8)
            if _near:
                st.caption("💡 近い商品候補（クリックで在庫確認）：")
                _nc = st.columns(min(len(_near), 4))
                for _ni, (_nsk, _nsc) in enumerate(_near[:8]):
                    with _nc[_ni % len(_nc)]:
                        if st.button(f"{_nsk} {_pool_dbg.get(_nsk, '')[:14]}", key=f"ai_inv_near_{act_idx}_{_ni}", use_container_width=True):
                            st.session_state["_ai_override_sku"] = _nsk
                            st.session_state["_ai_pending_prompt"] = f"{_nsk} の在庫数"
                            st.session_state["_ai_pending_fresh"] = True
                            st.rerun()
            st.stop()

    # 1) 4つのKPIカード
    _render_kpi_cards_html(res.get("kpis") or [])

    # 関連拠点・別カテゴリ口座の1クリック切替（例：「アマゾンベンダー（アクセサリー）」⇔ 別口座、「和気産業(東京店)」⇔ 豊岡営業所）
    alt_custs = res.get("alt_customers") or []
    if alt_custs:
        ac_cols = st.columns([1.4] + [1.25] * min(len(alt_custs), 4))
        with ac_cols[0]:
            st.caption("🏢 関連拠点・別口座へ切替：")
        for ai, ac_nm in enumerate(alt_custs[:4]):
            with ac_cols[ai + 1]:
                if st.button(f"🏢 {ac_nm[:15]}", key=f"ai_alt_cur_{act_idx}_{ai}", use_container_width=True):
                    st.session_state["_ai_override_cust"] = ac_nm
                    st.session_state["_ai_pending_prompt"] = cur_item["query"]
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()

    # 言い換え通知＆キーワード切替
    for rn in (res.get("resolution_notes") or []):
        st.info(f"💡 {rn}")
    alt_kws = res.get("alt_keywords") or []
    if alt_kws:
        ak_cols = st.columns([1.4] + [1.2] * min(len(alt_kws), 4))
        with ak_cols[0]:
            st.caption("🔍 検索ワードを切り替え：")
        for aki, akw in enumerate(alt_kws[:4]):
            with ak_cols[aki + 1]:
                if st.button(f"🔎 「{akw}」のみ", key=f"ai_akw_cur_{act_idx}_{aki}", use_container_width=True):
                    p_str = (cur_parsed.get("period_label") or "").split("（")[0]
                    st.session_state["_ai_pending_prompt"] = f"{p_str}の{akw}の売れ数を商品別と会社別で出して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()

    # 2) 営業参謀の診断・所見カード
    insights = res.get("insights") or []
    if insights:
        ins_items = []
        for x in insights:
            html_x = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', str(x)).replace('`', '')
            ins_items.append(f"<li style='margin-bottom:4px;'>{html_x}</li>")
        st.markdown(
            f"""
            <div style="background:#fffbeb; border:1px solid #f59e0b; border-left:5px solid #d97706; border-radius:10px; padding:11px 16px; margin:4px 0 12px 0;">
                <div style="font-weight:800; color:#92400e; font-size:13.5px; margin-bottom:5px;">💡 営業参謀の診断・会議共有ポイント</div>
                <ul style="margin:0; padding-left:18px; font-size:13px; color:#1e293b; line-height:1.58;">{''.join(ins_items)}</ul>
            </div>
            """,
            unsafe_allow_html=True,
        )
    elif res.get("summary_md"):
        st.markdown(res["summary_md"])

    # 2.2) 💬 会話を広げる「次の2手目」ワンクリック提案バー（打たずに分析をどんどん展開！）
    if not res.get("is_proposal_docs") and (cur_parsed.get("intent") != "not_found"):
        next_chips = []
        has_p_ctx = bool(cur_parsed.get("exact_skus") or cur_parsed.get("prefix_skus") or cur_parsed.get("product_keywords"))
        top_c1 = (res.get("top_customers") or [None])[0]
        top_s1 = (res.get("top_skus") or [None])[0]
        if has_p_ctx:
            next_chips.append(("📈📉 ここ1年で上がった・下がった社を見る", "ここ1年で売上が上がったところと下がったところを確認したい", False))
            next_chips.append(("💰 単価バラつき・安売りチェック", "ここ1年の単価バラつき・安売りしてる得意先をチェックして", False))
            next_chips.append(("🔗 一緒に売れる商品（ついで買い）", "ここ1年で一緒に売れる商品（ついで買い・セット提案）を発掘して", False))
            next_chips.append(("🏭 在庫・確保数を確認", "在庫と確保数を教えて", False))
        elif top_c1:
            short_c1 = str(top_c1).replace("株式会社", "㈱")[:10]
            next_chips.append((f"🔥 {short_c1} の商談1分ブリーフ", f"{top_c1} の商談準備（1分ブリーフ）を作って", True))
            next_chips.append((f"📈📉 {short_c1} のここ1年の増減商品", f"{top_c1} のここ1年で売上が上がったところと下がったところを確認したい", True))
            next_chips.append((f"💰 {short_c1} の単価バラつきチェック", f"{top_c1} のここ1年の単価バラつき・安売りチェックをして", True))
            next_chips.append((f"💡 {short_c1} に提案してない商品", f"{top_c1} で提案してない商品を出して", True))
        elif top_s1:
            next_chips.append(("📈📉 ここ1年で上がった・下がった同時比較", "ここ1年で売上が上がったところと下がったところを確認したい", False))
            next_chips.append((f"🔗 {top_s1} と一緒に売れる商品", f"{top_s1} と一緒に売れる商品（ついで買い）を発掘して", True))
            next_chips.append(("💰 単価バラつき・安売りチェック", "ここ1年の単価バラつき・安売りしてる得意先をチェックして", True))
            next_chips.append(("📅 来月・再来月の季節先取り予告", "来月・再来月の季節先取りヒット予告を出して", True))
        if next_chips:
            nc_cols = st.columns([1.05] + [1.2] * len(next_chips))
            with nc_cols[0]:
                st.caption("💬 会話を広げる（次の2手目）：")
            for nci, (nlbl, nprompt, nfresh) in enumerate(next_chips):
                with nc_cols[nci + 1]:
                    if st.button(nlbl, key=f"ai_next_chip_{act_idx}_{nci}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = nprompt
                        st.session_state["_ai_pending_fresh"] = nfresh
                        st.rerun()

    # 2.5) 💡 商品提案・進捗管理ダッシュボードと完全同一の「提案年月切替＋ツリー一覧＆詳細資料パネル」！
    if res.get("is_proposal_docs"):
        _render_proposal_docs_attachment_viewer(
            res.get("matched_proposals") or [],
            prop_ctx,
            act_idx,
            current_user=active_bookmark_staff or "水原",
            all_proposals_list=all_proposals_list,
            filter_init=res.get("proposal_filter_init") or {},
        )
        tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
        if tabs_data:
            with st.expander("📊 会議資料出力（PowerPoint / Excel / Notebook用.md）＆ 担当者別ポイント集計表", expanded=False):
                pptx_meeting = generate_sales_assistant_pptx_bytes(res, query_text=cur_item["query"], created_date=today_s, mode="meeting")
                excel_bytes = generate_multisheet_excel_bytes(
                    [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or f"シート{i+1}", td) for i, (tl, td) in enumerate(tabs_data)],
                    summary_rows=res.get("summary_rows"),
                    insights=insights,
                    sort_by="sales",
                )
                safe_fn = re.sub(r'[\\/*?:"<>|]', '_', str(res.get("title", "商品提案資料")))[:55]
                pdl1, pdl2, pdl3 = st.columns(3)
                with pdl1:
                    st.download_button("📊 会議用 PowerPoint (.pptx)", data=pptx_meeting, file_name=f"{safe_fn}_{today_fn}.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True, key=f"ai_pdoc_pptx_{act_idx}")
                with pdl2:
                    st.download_button(f"📥 Excel（全{len(tabs_data)}シート）", data=excel_bytes, file_name=f"{safe_fn}_{today_fn}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key=f"ai_pdoc_xlsx_{act_idx}")
                with pdl3:
                    nb_txt_p = res.get("notebook_md") or ""
                    st.download_button("📘 Notebook用 (.md)", data=nb_txt_p.encode("utf-8"), file_name=f"{safe_fn}_{today_fn}.md", mime="text/markdown", use_container_width=True, key=f"ai_pdoc_md_{act_idx}")
                if len(tabs_data) > 1:
                    pt_tabs = st.tabs([tl for tl, _ in tabs_data])
                    for pti, (_, ptd) in enumerate(tabs_data):
                        with pt_tabs[pti]:
                            render_universal_table(ptd.head(300), max_h=340)
        st.stop()

    # 3) 🔬 エース深掘り ＆ 見比べスタジオ（KPI直下に統合！1クリック360°カルテ＋複数比較＋単体アクション＋条件切替）
    tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
    res_custs = []
    res_skus = []
    parent_cust_df = pd.DataFrame()
    for tl, td in tabs_data:
        if "得意先名" in td.columns:
            if parent_cust_df.empty and ("会社別" in str(tl) or "得意先" in str(tl)):
                parent_cust_df = td
            for c_v in td["得意先名"].dropna().astype(str).tolist():
                if c_v not in res_custs:
                    res_custs.append(c_v)
        if "商品コード" in td.columns:
            for s_v in td["商品コード"].dropna().astype(str).tolist():
                if s_v not in res_skus:
                    res_skus.append(s_v)
    sku_pool_all = res_skus + [s for s in all_skus if s not in res_skus]
    cust_pool_all = res_custs + [c for c in all_customers if c not in res_custs]
    s_ym_cur = cur_parsed.get("s_ym", "")
    e_ym_cur = cur_parsed.get("e_ym", "")
    ly_s_ym_cur = cur_parsed.get("ly_s_ym", "")
    ly_e_ym_cur = cur_parsed.get("ly_e_ym", "")
    period_label_cur = cur_parsed.get("period_label", "")

    with st.container(border=True):
        st.markdown("**🔬 エース深掘り ＆ 見比べスタジオ（親の分析結果を消さずに 1クリック切替・複数徹底比較・単体深掘り）**")
        st_t1, st_t2, st_t3, st_t4, st_t5 = st.tabs([
            "⚡ 品番1クリック深掘り（360°カルテ）",
            "⚖️ 複数品番を並べて徹底比較",
            "🏢 複数会社を並べて徹底比較",
            "🎯 会社・商品の単体アクション",
            "🎚️ 期間・並び順・条件切替",
        ])

        # タブ1：親リストを消さずに ABO-2830A / ABO-2710A / ABO-20050 を1クリック切替！
        with st_t1:
            render_sku_oneclick_tab(
                act_idx=act_idx,
                res_skus=res_skus,
                sku_pool=sku_pool_all,
                parent_cust_df=parent_cust_df,
                df=df,
                s_ym=s_ym_cur,
                e_ym=e_ym_cur,
                ly_s_ym=ly_s_ym_cur,
                ly_e_ym=ly_e_ym_cur,
                period_label=period_label_cur,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                jan_master_dict=jan_master_dict,
                member_default_min_map=member_default_min_map,
                member_cust_sku_map=member_cust_sku_map,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                norm_comp_fn=_norm_comp_key_strict,
                render_universal_table=render_universal_table,
                generate_multisheet_excel_bytes_fn=generate_multisheet_excel_bytes,
                proposals_list=all_proposals_list,
                prop_ctx=prop_ctx,
            )

        # タブ2：複数品番を並べて徹底比較（比較表＋12ヶ月重ね合わせ＋得意先×品番導入マトリクス＋PPTX/Excel）
        with st_t2:
            render_multi_sku_compare_tab(
                act_idx=act_idx,
                res_skus=res_skus,
                sku_pool=sku_pool_all,
                df=df,
                s_ym=s_ym_cur,
                e_ym=e_ym_cur,
                ly_s_ym=ly_s_ym_cur,
                ly_e_ym=ly_e_ym_cur,
                period_label=period_label_cur,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                member_default_min_map=member_default_min_map,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                render_universal_table=render_universal_table,
                generate_multisheet_excel_bytes_fn=generate_multisheet_excel_bytes,
            )

        # タブ3：複数会社を並べて徹底比較
        with st_t3:
            render_multi_cust_compare_tab(
                act_idx=act_idx,
                res_custs=res_custs,
                cust_pool=cust_pool_all,
                df=df,
                s_ym=s_ym_cur,
                e_ym=e_ym_cur,
                ly_s_ym=ly_s_ym_cur,
                ly_e_ym=ly_e_ym_cur,
                period_label=period_label_cur,
                render_universal_table=render_universal_table,
            )

        # タブ4：会社・商品の単体アクション（提案/値上げ/新商品/売れ数増減/100個以下）
        with st_t4:
            act_l, act_r = st.columns(2)
            with act_l:
                st.markdown("**🏢 得意先を選んで単体アクション（今回の結果が上位）**")
                cs1, cs2, cs3 = st.columns([2.2, 1.1, 1.0])
                with cs1:
                    solo_cust = st.selectbox(
                        "得意先を選択",
                        cust_pool_all[:600],
                        key=f"ai_solo_cust_{act_idx}",
                        label_visibility="collapsed",
                    ) if cust_pool_all else ""
                with cs2:
                    solo_c_period = st.selectbox("期間", ["今年度", "先月", "今月", "直近12ヶ月", "昨年度"], key=f"ai_solo_cp_{act_idx}", label_visibility="collapsed")
                with cs3:
                    solo_raise = st.number_input("値上%", min_value=0, max_value=50, value=10, step=5, key=f"ai_solo_rp_{act_idx}", label_visibility="collapsed")
                cb_a, cb_b, cb_c = st.columns(3)
                with cb_a:
                    if st.button("🏢 売上＆前年比", type="primary", key=f"ai_solo_c_go_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_c_period}の{solo_cust}の売上と前年比を出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with cb_b:
                    if st.button("🚨 提案済売れてない", key=f"ai_solo_c_ps_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} で提案してるけど売れてない商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with cb_c:
                    if st.button("📋 完全未提案", key=f"ai_solo_c_unp_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} で提案してない商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                cb_d, cb_e = st.columns(2)
                with cb_d:
                    if st.button("🆕 新商品で売れてない", key=f"ai_solo_c_new_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} で新商品で売れてない商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with cb_e:
                    if st.button("🏷️ 価格登録＆値上げ試算", key=f"ai_solo_c_pr_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        r_txt = f"（{solo_raise}%値上げ試算）" if solo_raise > 0 else ""
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} の現状の価格登録データを出して{r_txt}"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

            with act_r:
                st.markdown("**📦 商品を選んで単体アクション＆全体異常チェック**")
                ps1, ps2 = st.columns([2.4, 1.1])
                with ps1:
                    solo_sku = st.selectbox(
                        "品番を選択",
                        sku_pool_all[:600],
                        format_func=lambda sk: f"{sk} ｜ {(jan_title_dict or {}).get(sk, '')[:20]}",
                        key=f"ai_solo_sku_{act_idx}",
                        label_visibility="collapsed",
                    ) if sku_pool_all else ""
                with ps2:
                    solo_p_period = st.selectbox("期間", ["今年度", "先月", "今月", "直近12ヶ月", "昨年度"], key=f"ai_solo_pp_{act_idx}", label_visibility="collapsed")
                pb_a, pb_b, pb_c = st.columns(3)
                with pb_a:
                    if st.button("📦 この商品だけ分析", type="primary", key=f"ai_solo_p_go_{act_idx}", use_container_width=True, disabled=not solo_sku):
                        st.session_state["_ai_override_sku"] = solo_sku
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}の{solo_sku}の売れ数を商品別と会社別で出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_b:
                    if st.button("🏭 在庫・確保確認", key=f"ai_solo_inv_{act_idx}", use_container_width=True, disabled=not solo_sku):
                        st.session_state["_ai_override_sku"] = solo_sku
                        st.session_state["_ai_pending_prompt"] = f"{solo_sku} の在庫と確保数を教えて"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_c:
                    if st.button("🐢 売れ数100個以下", key=f"ai_solo_q100_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で売れ数が100個以下の商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                pb_d, pb_e, pb_f = st.columns(3)
                with pb_d:
                    if st.button("📉 売れ数ダウン商品", key=f"ai_solo_qdn_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で売れ数が下がってる商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_e:
                    if st.button("📈 売れ数アップ商品", key=f"ai_solo_qup_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で売れ数が上がってる商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_f:
                    if st.button("⚠️ 粗利率35%以下", key=f"ai_solo_m35_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で粗利率が35%以下の商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

        # タブ5：切り口その場切替（期間・並び順・TOP件数・自社除外）
        with st_t5:
            f1, f2, f3, f4, f5 = st.columns([1.3, 1.4, 1.0, 1.1, 1.1])
            with f1:
                dd_period = st.selectbox("期間切替", ["（現在のまま）", "今月", "先月", "今年度", "直近6ヶ月", "直近12ヶ月", "昨年度"], key=f"ai_dd_p_{act_idx}")
            with f2:
                dd_sort = st.selectbox("並び順切替", ["（現在のまま）", "売れ数（数量）順", "販売金額順", "粗利額順", "粗利率低い順", "粗利率高い順", "前年比ダウン順"], key=f"ai_dd_so_{act_idx}")
            with f3:
                dd_topn = st.selectbox("件数制限", ["全件", "上位10件", "上位20件", "上位30件"], key=f"ai_dd_tn_{act_idx}")
            with f4:
                dd_exsk = st.checkbox("自社除外", value=bool(cur_parsed.get("exclude_smilekids")), key=f"ai_dd_sk_{act_idx}")
            with f5:
                st.write("")
                if st.button("⚡ 条件を再反映", type="primary", key=f"ai_dd_apply_{act_idx}", use_container_width=True):
                    parts = ["同じ条件で"]
                    if dd_period != "（現在のまま）":
                        parts.append(dd_period)
                    if dd_sort != "（現在のまま）":
                        parts.append(dd_sort)
                    if dd_topn != "全件":
                        parts.append(dd_topn)
                    if dd_exsk:
                        parts.append("スマイルキッズ除外")
                    st.session_state["_ai_pending_prompt"] = " ".join(parts) + "にして"
                    st.rerun()

    # 4) 📑 資料作成フォローセンター（PPTX・Excelはセッションキャッシュで2回目以降0ms高速化！）
    if tabs_data:
        _dl_sig = f"{cur_item['query']}|{cur_item['ts']}|{len(tabs_data)}"
        _dl_cache = st.session_state.setdefault("_ai_dl_bytes_cache", {})
        if _dl_cache.get("sig") != _dl_sig:
            _dl_cache["sig"] = _dl_sig
            _dl_cache["pptx_m"] = generate_sales_assistant_pptx_bytes(res, query_text=cur_item["query"], created_date=today_s, mode="meeting")
            _dl_cache["pptx_p"] = generate_sales_assistant_pptx_bytes(res, query_text=cur_item["query"], created_date=today_s, mode="proposal")
            _dl_cache["xlsx"] = generate_multisheet_excel_bytes(
                [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or f"シート{i+1}", td) for i, (tl, td) in enumerate(tabs_data)],
                summary_rows=res.get("summary_rows"),
                insights=insights,
                sort_by=res.get("sort_by", "sales"),
            )
        pptx_meeting = _dl_cache["pptx_m"]
        pptx_proposal = _dl_cache["pptx_p"]
        excel_bytes = _dl_cache["xlsx"]
        safe_fn = re.sub(r'[\\/*?:"<>|]', '_', str(res.get("title", "営業資料")))[:55]

        dl1, dl2, dl3 = st.columns(3)
        with dl1:
            st.download_button(
                "📊 営業会議用 PowerPoint (.pptx)",
                data=pptx_meeting,
                file_name=f"{safe_fn}_会議資料_{today_fn}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
                key=f"ai_dl_pptx_m_{act_idx}",
                help="社内会議向け：KPIカード・編集可能グラフ・粗利・得意先シェア・所見つき",
            )
        with dl2:
            st.download_button(
                "🤝 商談・提案書 PowerPoint (.pptx)",
                data=pptx_proposal,
                file_name=f"{safe_fn}_ご提案資料_{today_fn}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                use_container_width=True,
                key=f"ai_dl_pptx_p_{act_idx}",
                help="お客様提出向け：粗利・原価・他社名を自動非表示にした安全な提案スライド",
            )
        with dl3:
            st.download_button(
                f"📥 グラフ付Excel（全{len(tabs_data)}シート）",
                data=excel_bytes,
                file_name=f"{safe_fn}_{today_fn}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"ai_dl_xlsx_{act_idx}",
            )

        doc_kit = build_sales_document_kit(res, query_text=cur_item["query"])
        with st.expander("📝 資料作成フォロー（会議報告文・商談トーク台本・営業メール・AI/Notebook用.md を即コピー）", expanded=False):
            dt1, dt2, dt3, dt4 = st.tabs(["📋 会議・日報30秒報告", "🗣️ 商談トーク台本", "✉️ 営業メール文面", "📘 AI/Notebook用(.md)"])
            with dt1:
                st.code(doc_kit["meeting_brief"], language="text")
            with dt2:
                st.code(doc_kit["talk_script"], language="text")
            with dt3:
                st.code(doc_kit["mail_text"], language="text")
            with dt4:
                nb_txt = res.get("notebook_md") or ""
                if nb_txt:
                    st.download_button(
                        "💾 .mdファイル保存",
                        data=nb_txt.encode("utf-8"),
                        file_name=f"{safe_fn}_{today_fn}.md",
                        mime="text/markdown",
                        key=f"ai_dl_md_{act_idx}",
                    )
                    st.code(nb_txt[:12000], language="markdown")

        # 5) 📈 ビジュアル分析チャート（Plotly）
        _render_cockpit_charts(res)

        # 6) 📋 クリック対応 詳細データテーブル（🏢 得意先名クリック → 360°攻略カルテ ／ 📦 商品コードクリック → 360°商品カルテ即切替！）
        _click_fn = ctx.get("_clickable_prod_table_func")

        def _render_ai_result_table(t_df_in, tab_i):
            has_click_cols = _click_fn is not None and ("得意先名" in t_df_in.columns or "商品コード" in t_df_in.columns)
            if has_click_cols:
                st.caption("👆 表内の **🏢 得意先名** をクリックすると下に『360°得意先攻略カルテ』、**📦 商品コード** をクリックすると上の『360°商品カルテ』が即開きます！")
                ev = render_clickable_ai_table(t_df_in.head(250), _click_fn, comp_key=f"ai_res_clk_{act_idx}_{tab_i}", max_h=420)
                if ev and isinstance(ev, dict) and ev.get("sku"):
                    ts_k = f"_ai_tbl_clk_ts_{act_idx}_{tab_i}"
                    if ev.get("ts", 0) != st.session_state.get(ts_k, 0):
                        st.session_state[ts_k] = ev.get("ts", 0)
                        raw_tok = str(ev["sku"])
                        if raw_tok.startswith("CUST::"):
                            st.session_state[f"_ai_clicked_cust_{act_idx}"] = raw_tok[6:]
                            st.rerun()
                        elif raw_tok.startswith("SKU::"):
                            picked_sk_c = raw_tok[5:]
                            st.session_state[f"_ai_pending_inline_sku_{act_idx}"] = picked_sk_c
                            st.toast(f"📦 「{picked_sk_c}」を上の『⚡ 品番1クリック深掘り（360°カルテ）』へセットしました！")
                            st.rerun()
            else:
                render_universal_table(t_df_in.head(300), max_h=420)

        if len(tabs_data) == 1:
            _render_ai_result_table(tabs_data[0][1], 0)
        else:
            ui_tabs = st.tabs([tl for tl, _ in tabs_data])
            for ti, (_, t_df) in enumerate(tabs_data):
                with ui_tabs[ti]:
                    _render_ai_result_table(t_df, ti)

        # 6.5) 🏢 表からクリックされた得意先の『360°攻略カルテ』をその場で展開！
        clicked_cust_nm = st.session_state.get(f"_ai_clicked_cust_{act_idx}", "")
        if clicked_cust_nm:
            c_dos = build_customer_ace_dossier(
                [clicked_cust_nm], clicked_cust_nm, df,
                s_ym_cur, e_ym_cur, ly_s_ym_cur, ly_e_ym_cur, period_label_cur,
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                est_cust_rank_map=est_cust_rank_map,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                norm_comp_fn=_norm_comp_key_strict,
            )
            render_customer_ace_dossier_panel(
                c_dos,
                act_idx=act_idx,
                render_universal_table=render_universal_table,
                generate_multisheet_excel_bytes_fn=generate_multisheet_excel_bytes,
            )

    st.stop()
