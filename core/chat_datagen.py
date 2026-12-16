# -*- coding: utf-8 -*-
"""
チャット（言葉・メール/LINE丸ごとコピペ）によるデータ作成コアエンジン
- 完全無料・社外送信ゼロ・純粋関数設計（Streamlit非依存・ダミーテスト可能）
- 対象：
  1. メール/LINE丸ごとコピペ・話し言葉パーサー（会社名・品番・数量・単価）
  2. 一括在庫チェック（即納・未検品・確保・次回入荷日＆個数・社外秘マスク返信文）
  3. 見積未登録(¥99,999)行の過去見積単価＆過去売上単価ガイド
  4. 価格変更CSV（item_class_lotmember.csv）新規(n)/更新(u)自動判定＆原価割れ/±30%桁ミス警告
  5. 処分品＆3ヶ月以上不動在庫（新商品除く）特価リスト算出＆社外配布用Excel生成
  6. バイヤー提出用「商品提案リストExcel（原価・粗利完全自動カット）」生成
"""
from difflib import SequenceMatcher
import io
import math
import re
import unicodedata

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd

from core.inventory_calc import compute_pseudo_rt_sku_stock
from core.normalizers import clean_code_str, clean_num, clean_product_name


_CORP_SUFFIXES = (
    "株式会社", "有限会社", "合同会社", "合資会社", "合名会社",
    "一般社団法人", "公益社団法人", "㈱", "㈲", "(株)", "（株）", "(有)", "（有）",
    "御中", "様", "殿", "宛",
)

_SKU_FULL_RE = re.compile(r'(?<![A-Z0-9])[A-Z]{2,5}[-_]?[0-9]{1,5}[A-Z0-9]{0,6}(?![A-Z0-9])')
_SKU_PARTIAL_RE = re.compile(r'(?<![A-Z0-9])(?:[0-9]{2,4}[A-Z]{1,3}|[0-9]{4,5})(?![A-Z0-9])')
_JAN_13_RE = re.compile(r'(?<!\d)(4[59]\d{11})(?!\d)')
_PRICE_RE = re.compile(r'(?:[@＠¥￥]\s*(\d[\d,]*)(?!\.\d)|(\d[\d,]*)(?!\.\d)\s*円)')
_QTY_EXPLICIT_RE = re.compile(
    r'(?:[×xX\*]\s*(\d[\d,]*)|(\d[\d,]*)\s*(?:個|ヶ|ケ|コ|点|本|枚|組|セット|台|箱|ケース|入|袋|足|巻|缶|冊|パック|(?:cs|CS|P)(?![A-Za-z])))'
)
_DATE_OR_TEL_RE = re.compile(
    r'(?:[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}'
    r'|20\d{2}[/\-年]\d{1,2}[/\-月]?\d{0,2}日?'
    r'|(?<!\d)(?:1[0-2]|0?[1-9])[/月](?:3[01]|[12]\d|0?[1-9])日?(?!\d)'
    r'|0\d{1,4}-\d{1,4}-\d{3,4}|〒\s*\d{3}-?\d{4})'
)


def _norm_loose(text):
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    s = re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】、,。.:：/／]+', '', s)
    return s


def to_hiragana_norm(text):
    """カタカナをひらがなへ統一し、記号・空白を除去したあいまい検索用正規化文字列を返す"""
    if text is None:
        return ""
    s = unicodedata.normalize("NFKC", str(text)).strip().lower()
    out = []
    for ch in s:
        cp = ord(ch)
        if 0x30A1 <= cp <= 0x30F6:
            out.append(chr(cp - 0x60))
        else:
            out.append(ch)
    h = "".join(out)
    h = re.sub(r'[\s\u3000\xa0・･\-‐ー（）()「」『』【】、,。.:：/／?!！？]+', '', h)
    return h


def fuzzy_match_skus_by_jp_name(query_terms, sku_name_map, *, min_score=0.52, max_results=12):
    """
    日本語の商品名あいまい検索（純粋関数）：
    - 例：「ダンボールストッカー」→「段ボールストッカー」、「ドアノブレバー」→「簡単取付 ドアレバー」、
      「ぶざー」→「防犯ブザー」、「といれ」→「緊急トイレ」等をカタカナ/ひらがな統一＋連続一致＋類似度で救済。
    - 品番指定クエリでは呼ばず、日本語商品名が通常一致0件だった時のみ使用する安全設計。
    Returns: [(sku, score), ...] 降順
    """
    if not query_terms or not sku_name_map:
        return []
    raw_q = " ".join(str(t).strip() for t in (query_terms if isinstance(query_terms, (list, tuple)) else [query_terms]) if str(t).strip())
    q_h = to_hiragana_norm(raw_q)
    if len(q_h) < 2:
        return []

    # 2文字バイグラム集合（日本語あいまい一致に強い）
    def _bigrams(s):
        return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) >= 2 else ({s} if s else set())

    q_bg = _bigrams(q_h)
    scored = []
    for sk, nm in sku_name_map.items():
        nm_s = str(nm or "").strip()
        if not nm_s:
            continue
        nm_h = to_hiragana_norm(nm_s)
        if len(nm_h) < 2:
            continue

        # 1) ひらがな統一の完全包含（最優先：例「ぶざー」∈「ぼうはんぶざー」、「だんぼーるすとっかー」等）
        if q_h in nm_h:
            score = 0.95 + min(0.04, len(q_h) / max(len(nm_h), 1) * 0.04)
            scored.append((sk, score))
            continue

        # 2) 最長共通部分列（LCS）＆ バイグラム再現率（例：「だんぼーるすとっかー」vs「段ぼーるすとっかー」→「ぼーるすとっかー」が8文字一致！）
        sm = SequenceMatcher(None, q_h, nm_h)
        longest_blk = max((b.size for b in sm.get_matching_blocks()), default=0)
        lcs_cov = longest_blk / max(len(q_h), 1)
        nm_bg = _bigrams(nm_h)
        bg_recall = (len(q_bg & nm_bg) / max(len(q_bg), 1)) if q_bg else 0.0
        # 全一致ブロックの合計文字数カバー率（例：「どあのぶればー」vs「かんたんとりつけどあればー」→「どあ」+「ればー」=5/7文字一致！）
        total_match_chars = sum(b.size for b in sm.get_matching_blocks() if b.size >= 2)
        char_cov = total_match_chars / max(len(q_h), 1)

        score = max(lcs_cov * 0.92, char_cov * 0.85, bg_recall * 0.88, sm.ratio() * 0.90)
        if longest_blk >= 4 and lcs_cov >= 0.50:
            score = max(score, 0.72 + lcs_cov * 0.2)
        if score >= float(min_score):
            scored.append((sk, round(score, 4)))

    if not scored:
        return []
    scored.sort(key=lambda x: x[1], reverse=True)
    top_sc = scored[0][1]
    # トップ候補から大きく離れた無関係品は切り捨て（例：「段ボールストッカー」0.88 vs 「ダンボールクリップ」0.45）
    cutoff = max(float(min_score), top_sc - 0.14)
    filtered = [(sk, sc) for sk, sc in scored if sc >= cutoff]
    return filtered[:max_results]


def _strip_corp(text):
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    for w in _CORP_SUFFIXES:
        s = s.replace(w, "")
    return re.sub(r'[\s\u3000\xa0]+', '', s).lower()


def resolve_company_from_text(text, company_candidates, norm_comp_fn=None):
    """
    自由文・メール冒頭から取引先会社名を特定する純粋関数。
    優先順：
      1) 正規化完全一致
      2) 法人格除去した社名がテキスト内に登場（最長一致優先）
      3) 冒頭行/「〇〇様」「〇〇に」「〇〇へ」からの部分一致
    """
    raw = unicodedata.normalize("NFKC", str(text or "")).strip()
    if not raw or not company_candidates:
        return ""

    cands = [
        str(c).strip() for c in company_candidates
        if str(c).strip() and str(c).strip() not in ("（手動入力）", "（すべて）", "nan", "None")
    ]
    if not cands:
        return ""

    raw_nosp = re.sub(r'[\s\u3000\xa0]+', '', raw).lower()
    raw_norm = norm_comp_fn(raw) if norm_comp_fn else _strip_corp(raw)

    # 1) フル社名または法人格除去社名の最長包含一致
    scored = []
    for c in cands:
        c_nosp = re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", c)).lower()
        c_core = _strip_corp(c)
        if c_nosp and c_nosp in raw_nosp:
            scored.append((3, len(c_nosp), c))
        elif c_core and len(c_core) >= 2 and c_core in raw_nosp:
            scored.append((2, len(c_core), c))
        elif norm_comp_fn:
            cn = norm_comp_fn(c)
            if cn and len(cn) >= 2 and cn in raw_norm:
                scored.append((1, len(cn), c))
    if scored:
        scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
        return scored[0][2]

    # 2) 「〇〇様」「〇〇御中」「〇〇に」「〇〇へ」からトークン抽出して候補逆検索
    m_hint = re.search(
        r'([一-龠ァ-ヶぁ-んA-Za-z0-9ー・＆&]{2,20}?)(?:様|御中|株式会社|㈱|への|に|へ|の(?:見積|価格|単価|提案))',
        raw,
    )
    if m_hint:
        tok = _strip_corp(m_hint.group(1))
        if len(tok) >= 2:
            hits = [c for c in cands if tok in _strip_corp(c)]
            if hits:
                hits.sort(key=lambda x: len(_strip_corp(x)))
                return hits[0]
    return ""


def _build_sku_lookup_index(all_skus, jan_master_dict=None, jan_title_dict=None, excluded_skus=None):
    ex = set(excluded_skus or ())
    exact_up = {}
    nodash_up = {}
    sku_list = []
    for s in (all_skus or []):
        ss = str(s).strip()
        if not ss or ss in ex or ss in ("nan", "None"):
            continue
        up = unicodedata.normalize("NFKC", ss).upper()
        exact_up[up] = ss
        nodash_up.setdefault(re.sub(r'[-_\s]+', '', up), []).append(ss)
        sku_list.append(ss)

    jan_to_sku = {}
    for sk, jv in (jan_master_dict or {}).items():
        sk_s = str(sk).strip()
        j_s = re.sub(r'\D+', '', str(jv or ""))
        if sk_s and sk_s not in ex and len(j_s) == 13:
            jan_to_sku[j_s] = sk_s

    name_pairs = []
    for sk in sku_list:
        nm = str((jan_title_dict or {}).get(sk, "") or "").strip()
        if nm:
            name_pairs.append((sk, _norm_loose(nm)))

    return exact_up, nodash_up, sku_list, jan_to_sku, name_pairs


def _strict_prefix_match(sku_up, pref_up):
    if not sku_up or not pref_up or not sku_up.startswith(pref_up):
        return False
    p_len = len(pref_up)
    if len(sku_up) == p_len:
        return True
    nxt = sku_up[p_len]
    if pref_up[-1].isdigit():
        return (not nxt.isdigit()) and (nxt.isalpha() or nxt in ("-", "_"))
    return True


def _resolve_sku_candidates_for_token(tok_up, exact_up, nodash_up, sku_list, jan_master_dict=None):
    """
    1つの品番トークンから (確定1品番, カラー/仕様バリエーション候補リスト) を返す。
    重要：
      - "ABO-08" や "ADS-001" 自体が JANなしの親コードとしてマスタに存在する場合でも、
        子カラー（ABO-08PK/BL/YE、ADS-001BK/WH 等）が2つ以上あれば単一確定せず
        必ずカラー選択候補リストとして返す！
    """
    jmap = jan_master_dict or {}
    m_sp = re.match(r'^([A-Z]{2,5})([0-9].*)$', tok_up)
    alt_tok = f"{m_sp.group(1)}-{m_sp.group(2)}" if m_sp else tok_up

    def _find_real_children(base_up, self_sku=""):
        return sorted({
            s for s in sku_list
            if s != self_sku and (
                _strict_prefix_match(unicodedata.normalize("NFKC", s).upper(), base_up)
                or _strict_prefix_match(unicodedata.normalize("NFKC", s).upper(), alt_tok)
            )
        })

    # 1) 完全一致チェック（ただし JANなしの親品番で子カラーが2色以上あればカラー選択へ！）
    exact_hit = ""
    if tok_up in exact_up:
        exact_hit = exact_up[tok_up]
    elif alt_tok in exact_up:
        exact_hit = exact_up[alt_tok]
    else:
        nd = re.sub(r'[-_\s]+', '', tok_up)
        if nd in nodash_up:
            exact_hit = sorted(nodash_up[nd], key=len)[0]

    if exact_hit:
        has_jan = bool(str(jmap.get(exact_hit, "") or "").strip())
        children = _find_real_children(unicodedata.normalize("NFKC", exact_hit).upper(), self_sku=exact_hit)
        if (not has_jan) and len(children) >= 2:
            return "", children
        if (not has_jan) and len(children) == 1:
            return children[0], []
        return exact_hit, []

    # 2) 厳密境界での前方一致（ABO-08 → ABO-08PK/BL/YE。ABO-080 は絶対に混ぜない！）
    pref = _find_real_children(tok_up)
    if len(pref) == 1:
        return pref[0], []
    if len(pref) >= 2:
        return "", pref

    # 3) 後方・部分一致（例：08PK → ABO-08PK、2830 → ABO-2830A / ABO-2830N）
    nd = re.sub(r'[-_\s]+', '', tok_up)
    if len(nd) >= 4:
        if nd[-1].isdigit():
            pat_n = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(nd)}(?:$|[^0-9])')
            hits_n = sorted({s for s in sku_list if pat_n.match(unicodedata.normalize("NFKC", s).upper())})
            if len(hits_n) == 1:
                return hits_n[0], []
            if len(hits_n) >= 2:
                return "", hits_n
        else:
            pat_s = re.compile(rf'^[A-Z]{{2,5}}[-_]?{re.escape(nd)}$')
            hits_s = sorted({s for s in sku_list if pat_s.match(unicodedata.normalize("NFKC", s).upper())})
            if len(hits_s) == 1:
                return hits_s[0], []
            if len(hits_s) >= 2:
                return "", hits_s
    return "", []


def _resolve_single_sku_token(tok_up, exact_up, nodash_up, sku_list, jan_master_dict=None):
    sk, _ = _resolve_sku_candidates_for_token(tok_up, exact_up, nodash_up, sku_list, jan_master_dict=jan_master_dict)
    return sk


def _parse_segment_qty_and_price(seg_text, mode="quote", matched_sku=""):
    """品番トークン周辺のテキストから (qty, price) を抽出する"""
    s = unicodedata.normalize("NFKC", str(seg_text or ""))
    # 電話・日付・JAN・品番そのものを除去して誤抽出を防止
    s = _DATE_OR_TEL_RE.sub(" ", s)
    s = _JAN_13_RE.sub(" ", s)
    if matched_sku:
        s = re.sub(re.escape(unicodedata.normalize("NFKC", matched_sku)), " ", s, flags=re.IGNORECASE)
    s = _SKU_FULL_RE.sub(" ", s)

    price = None
    qty = None

    price_matches = list(_PRICE_RE.finditer(s))
    if price_matches:
        # priceモードで「1200円から1000円に変更」「1200円→1000円」とある場合は末尾（変更後）を採用！
        chosen_mp = price_matches[-1] if mode == "price" else price_matches[0]
        p_raw = (chosen_mp.group(1) or chosen_mp.group(2) or "").replace(",", "")
        if p_raw.isdigit():
            pv = int(p_raw)
            if 1 <= pv <= 10_000_000:
                price = pv
        for mp_rm in reversed(price_matches):
            s = s[:mp_rm.start()] + " " + s[mp_rm.end():]

    m_q = _QTY_EXPLICIT_RE.search(s)
    if m_q:
        q_raw = (m_q.group(1) or m_q.group(2) or "").replace(",", "")
        if q_raw.isdigit():
            qv = int(q_raw)
            if 1 <= qv <= 10_000_000:
                qty = qv
        s = s[:m_q.start()] + " " + s[m_q.end():]

    # 小数（120.5等）は整数部分だけ誤抽出しないよう先に除外
    s = re.sub(r'\d+\.\d+', ' ', s)
    # 単位なしの裸数字（タブ区切り・スペース区切り貼り付け等）
    bare_nums = [int(n.replace(",", "")) for n in re.findall(r'(?<![A-Za-z0-9])(\d{1,3}(?:,\d{3})+|\d{1,6})(?![A-Za-z0-9])', s)]
    bare_nums = [n for n in bare_nums if 1 <= n <= 10_000_000]
    if bare_nums:
        if mode == "price":
            if price is None:
                price = bare_nums[-1]
        else:
            if qty is None:
                qty = bare_nums[0]
            if price is None and len(bare_nums) >= 2:
                price = bare_nums[1]

    return qty, price


def parse_natural_order_or_price_text(
    raw_text,
    *,
    all_skus,
    company_candidates=None,
    jan_master_dict=None,
    jan_title_dict=None,
    excluded_skus=None,
    norm_comp_fn=None,
    mode="quote",
):
    """
    メール／LINEの丸ごとコピペや自然な日本語指示を分解して構造化する純粋関数。
    Returns:
      {
        "company": 特定した会社名 (str),
        "items": [{"sku": str, "qty": int, "price": Optional[int], "raw_line": str, "match_type": str}, ...],
        "unresolved_lines": [str, ...],
      }
    """
    text = unicodedata.normalize("NFKC", str(raw_text or "")).strip()
    if not text:
        return {"company": "", "items": [], "variant_choices": [], "unresolved_lines": []}

    company = resolve_company_from_text(text, company_candidates or [], norm_comp_fn=norm_comp_fn)
    exact_up, nodash_up, sku_list, jan_to_sku, name_pairs = _build_sku_lookup_index(
        all_skus, jan_master_dict=jan_master_dict, jan_title_dict=jan_title_dict, excluded_skus=excluded_skus
    )
    sku_title_map = {sk: str((jan_title_dict or {}).get(sk, "") or "") for sk in sku_list if (jan_title_dict or {}).get(sk)}

    # 1行の中に「、」「,」「と」で複数品番が入っている場合も分割して処理
    raw_lines = [ln.strip() for ln in re.split(r'[\r\n]+', text) if ln.strip()]
    items = []
    variant_choices = []
    unresolved_lines = []

    for ln in raw_lines:
        # 明らかに挨拶・署名・会社名のみの行はスキップ（数字付き省略品番「・08PK」を削らないよう厳密化）
        ln_clean = re.sub(r'^(?:[・･\-*●◆■□▶▷①-⑳]+|\d+[.)．、])\s*', '', ln).strip()
        if not ln_clean:
            continue

        # 1行内に複数の品番トークンがあるかチェック（例：「ABO-2830Aを50個とABO-08を30個」）
        ln_up = ln_clean.upper()
        found_spans = []  # (start, end, sku_or_base, match_type, variant_list)

        # JAN13桁
        for m in _JAN_13_RE.finditer(ln_clean):
            sk_j = jan_to_sku.get(m.group(1), "")
            if sk_j:
                found_spans.append((m.start(), m.end(), sk_j, "JAN一致", []))

        # 英数字品番（単一確定 OR カラー/仕様バリエーション候補）
        for m in _SKU_FULL_RE.finditer(ln_up):
            if any(not (m.end() <= s0 or m.start() >= e0) for s0, e0, _, _, _ in found_spans):
                continue
            sk_f, v_cands = _resolve_sku_candidates_for_token(m.group(0), exact_up, nodash_up, sku_list, jan_master_dict=jan_master_dict)
            if sk_f:
                found_spans.append((m.start(), m.end(), sk_f, "品番一致", []))
            elif v_cands:
                found_spans.append((m.start(), m.end(), m.group(0), "カラー選択", v_cands))

        # 省略・うろ覚え品番（例：08PK、2830）※フル品番や価格・数量と重ならない部分のみ（文字長保持でスライスズレを完全防止！）
        if not found_spans:
            _mask_fn = lambda m: " " * len(m.group(0))
            ln_no_price_qty = _DATE_OR_TEL_RE.sub(_mask_fn, ln_up)
            ln_no_price_qty = _PRICE_RE.sub(_mask_fn, ln_no_price_qty)
            ln_no_price_qty = _QTY_EXPLICIT_RE.sub(_mask_fn, ln_no_price_qty)
            for m in _SKU_PARTIAL_RE.finditer(ln_no_price_qty):
                tok = m.group(0)
                if tok.isdigit() and len(tok) < 4:
                    continue
                sk_p, v_cands_p = _resolve_sku_candidates_for_token(tok, exact_up, nodash_up, sku_list, jan_master_dict=jan_master_dict)
                if sk_p:
                    found_spans.append((m.start(), m.end(), sk_p, "部分品番一致", []))
                elif v_cands_p:
                    found_spans.append((m.start(), m.end(), tok, "カラー選択", v_cands_p))

        found_spans.sort(key=lambda x: x[0])

        if found_spans:
            for i_sp, (st_i, en_i, sk_hit, m_kind, v_cands) in enumerate(found_spans):
                next_st = found_spans[i_sp + 1][0] if i_sp + 1 < len(found_spans) else len(ln_clean)
                seg = ln_clean[en_i:next_st]
                qty_v, price_v = _parse_segment_qty_and_price(seg, mode=mode, matched_sku=sk_hit)
                if (qty_v is None or price_v is None) and st_i > 0:
                    prev_en = found_spans[i_sp - 1][1] if i_sp > 0 else 0
                    pq_v, pp_v = _parse_segment_qty_and_price(ln_clean[prev_en:st_i], mode=mode, matched_sku=sk_hit)
                    if qty_v is None and pq_v is not None:
                        qty_v = pq_v
                    if price_v is None and pp_v is not None:
                        price_v = pp_v
                if v_cands:
                    variant_choices.append({
                        "base_code": sk_hit,
                        "candidates": list(v_cands),
                        "qty": max(1, int(qty_v)) if qty_v is not None else 1,
                        "price": int(price_v) if price_v is not None else None,
                        "raw_line": ln,
                    })
                else:
                    items.append({
                        "sku": sk_hit,
                        "qty": max(1, int(qty_v)) if qty_v is not None else 1,
                        "price": int(price_v) if price_v is not None else None,
                        "raw_line": ln,
                        "match_type": m_kind,
                    })
            continue

        # 品番が見つからない行：商品名キーワード一致（＋あいまい検索救済）を試みる
        qty_v, price_v = _parse_segment_qty_and_price(ln_clean, mode=mode)
        if qty_v is not None or price_v is not None:
            rem = _PRICE_RE.sub(" ", ln_clean)
            rem = _QTY_EXPLICIT_RE.sub(" ", rem)
            if company:
                rem = rem.replace(company, " ")
                c_core = _strip_corp(company)
                if len(c_core) >= 2:
                    rem = re.sub(re.escape(c_core), " ", rem, flags=re.IGNORECASE)
            rem_clean = re.sub(r'(?:見積|価格|単価|変更|お願い|します|ください|に|を|へ|の|で|と|株式会社|様|御中|\d+)', '', rem).strip()
            rem_norm = _norm_loose(rem_clean)
            hit_skus_nm = []
            if len(rem_norm) >= 3:
                hits_nm = [(sk, nm_n) for sk, nm_n in name_pairs if rem_norm in nm_n]
                if hits_nm:
                    hits_nm.sort(key=lambda x: len(x[1]))
                    min_len = len(hits_nm[0][1])
                    hit_skus_nm = [sk for sk, nm_n in hits_nm if len(nm_n) <= min_len + 4][:8]
                else:
                    fz = fuzzy_match_skus_by_jp_name(rem_clean, sku_title_map, min_score=0.58, max_results=6)
                    hit_skus_nm = [sk for sk, _ in fz]
            if len(hit_skus_nm) == 1:
                items.append({
                    "sku": hit_skus_nm[0],
                    "qty": max(1, int(qty_v)) if qty_v is not None else 1,
                    "price": int(price_v) if price_v is not None else None,
                    "raw_line": ln,
                    "match_type": "商品名一致",
                })
            elif len(hit_skus_nm) >= 2:
                variant_choices.append({
                    "base_code": rem_clean[:16] or "候補選択",
                    "candidates": hit_skus_nm,
                    "qty": max(1, int(qty_v)) if qty_v is not None else 1,
                    "price": int(price_v) if price_v is not None else None,
                    "raw_line": ln,
                })
            else:
                unresolved_lines.append(ln)
        else:
            if _SKU_FULL_RE.search(ln_up):
                unresolved_lines.append(ln)

    # 同一SKUが重複行にある場合：quoteモードは数量合算、priceモードは後勝ち
    merged = []
    idx_by_sku = {}
    for it in items:
        sk = it["sku"]
        if sk in idx_by_sku:
            prev = merged[idx_by_sku[sk]]
            if mode == "price":
                if it["price"] is not None:
                    prev["price"] = it["price"]
            else:
                prev["qty"] = int(prev["qty"]) + int(it["qty"])
                if it["price"] is not None:
                    prev["price"] = it["price"]
        else:
            idx_by_sku[sk] = len(merged)
            merged.append(dict(it))

    return {"company": company, "items": merged, "variant_choices": variant_choices, "unresolved_lines": unresolved_lines}


def build_bulk_stock_check_df(
    parsed_items,
    *,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    b2b_rt_summary=None,
    freshness_info=None,
):
    """
    コピペ解析した複数品番×希望数量に対し、一括在庫チェック表と社外秘マスク済み回答テキストを返す純粋関数。
    即答カードと完全同一の compute_pseudo_rt_sku_stock を使用して画面間の数値ズレをゼロにする。
    """
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hacchu = hacchu_master_map or {}
    titles = jan_title_dict or {}
    cols_bulk = [
        "No.", "判定", "商品コード", "商品名", "希望数量", "即納可能数",
        "青山出荷可能", "名古屋出荷可能", "未検品", "弥生確保", "B2B差引",
        "入荷予定", "次回入荷日", "有効フリー在庫", "備考",
    ]

    rows = []
    reply_lines = ["在庫状況を確認いたしました。以下の通りです。", ""]
    row_no = 0
    for it in (parsed_items or []):
        sk = clean_code_str(it.get("sku", ""))
        if not sk or sk in ("nan", "None"):
            continue
        row_no += 1
        req_qty = max(1, int(clean_num(it.get("qty", 1))))
        info = compute_pseudo_rt_sku_stock(
            sk,
            req_qty=req_qty,
            logi_inv_map=logi,
            yayoi_kakuho_map=yayoi,
            hacchu_master_map=hacchu,
            jan_title_dict=titles,
            b2b_rt_summary=b2b_rt_summary,
            freshness_info=freshness_info,
        )
        imm_free = int(info["rt_imm_free"])
        ao_q = int(info["aoyama_avail"])
        ng_q = int(info["nagoya_avail"])
        uninsp_q = int(info["uninspected_qty"])
        y_res = int(info["yayoi_res"])
        b2b_d = int(info["b2b_net_deduct"])
        inc_q = int(info["incoming_qty"])
        after_inc = int(info["after_inc"])
        inc_date = str(info["incoming_date"] or "").strip()
        pname = info["name"]
        st_cd = info["status_code"]

        if st_cd == "OK":
            judge = "🟢 即納OK"
            reply_st = f"即納可能（ご希望 {req_qty:,}個）"
        elif st_cd == "WARN_STALE":
            judge = "🟡 要確認（鮮度C）"
            reply_st = f"在庫確認のうえ回答いたします（現在即納目安 {max(0, imm_free):,}個）"
        elif st_cd == "UNINSPECTED":
            judge = "🟡 要検品確認"
            reply_st = f"在庫ございますが検品確認後の出荷となります（即納可能 {max(0, imm_free):,}個）"
        elif st_cd == "INCOMING":
            judge = "🟠 入荷待ち・分納"
            eta_s = f"（次回入荷予定：{inc_date}）" if inc_date else "（次回入荷予定あり）"
            reply_st = f"即納分 {max(0, imm_free):,}個、残数は次回入荷後のお届けとなります{eta_s}"
        else:
            judge = "🔴 在庫不足"
            eta_s = f"・次回入荷予定：{inc_date}（{inc_q:,}個）" if inc_date else ""
            reply_st = f"現在在庫不足のため納期調整が必要です（現在ご案内可能数：{max(0, imm_free):,}個{eta_s}）"

        memo_s = "処分品" if info["is_discontinued"] else (str(info.get("decision_memo") or "")[:24])
        rows.append({
            "No.": row_no,
            "判定": judge,
            "商品コード": sk,
            "商品名": pname,
            "希望数量": req_qty,
            "即納可能数": imm_free,
            "青山出荷可能": ao_q,
            "名古屋出荷可能": ng_q,
            "未検品": uninsp_q,
            "弥生確保": y_res,
            "B2B差引": b2b_d,
            "入荷予定": inc_q,
            "次回入荷日": inc_date or "-",
            "有効フリー在庫": after_inc,
            "備考": memo_s or "-",
        })
        reply_lines.append(f"・{sk} {pname}：{reply_st}")

    reply_lines.append("")
    reply_lines.append("※在庫は日々変動いたしますため、ご注文確定時点での確保となります。")
    return (pd.DataFrame(rows) if rows else pd.DataFrame(columns=cols_bulk)), "\n".join(reply_lines)


def lookup_historical_price_guides(
    target_comp,
    unreg_skus,
    *,
    saved_estimates=None,
    df=None,
    cost_master_dict=None,
    member_default_min_map=None,
    norm_comp_fn=None,
    unregistered_price=99999,
):
    """
    見積で『登録無し (¥99,999)』になった品番について、
    ①同社への過去見積単価（saved_estimates）
    ②同社への過去売上単価（df）
    ③他社含む過去見積・全社平均単価・参考最低下代
    を一括検索して参考ガイドを返す純粋関数。
    """
    skus = list(dict.fromkeys(str(s).strip() for s in (unreg_skus or []) if str(s).strip()))
    if not skus:
        return []

    comp_norm = norm_comp_fn(target_comp) if (norm_comp_fn and target_comp) else _strip_corp(target_comp)
    cost_map = cost_master_dict or {}
    min_map = member_default_min_map or {}

    # 1) saved_estimates 走査（新しい順）
    est_same = {}   # sku -> (price, q_date, q_no)
    est_other = {}  # sku -> (price, q_date, cust)
    sku_set = set(skus)
    for est in sorted(saved_estimates or [], key=lambda e: str(e.get("created_at") or e.get("q_date") or ""), reverse=True):
        e_comp = str(est.get("cust_comp", "") or "").strip()
        e_norm = norm_comp_fn(e_comp) if norm_comp_fn else _strip_corp(e_comp)
        is_same = bool(
            comp_norm and e_norm and (
                comp_norm == e_norm
                or (min(len(comp_norm), len(e_norm)) >= 4 and (comp_norm in e_norm or e_norm in comp_norm))
            )
        )
        q_dt = str(est.get("q_date") or est.get("created_at") or "")[:10]
        q_no = str(est.get("q_no") or "")
        for it in (est.get("items") or []):
            sk = str(it.get("商品コード", "") or "").strip()
            if sk not in sku_set:
                continue
            pr = int(clean_num(it.get("見積単価", 0)))
            if pr <= 0 or pr == int(unregistered_price):
                continue
            if is_same and sk not in est_same:
                est_same[sk] = (pr, q_dt, q_no)
            elif not is_same and sk not in est_other:
                est_other[sk] = (pr, q_dt, e_comp)

    # 2) 確定売上 df から同社過去単価＆全社平均単価
    sales_same = {}
    sales_all = {}
    if df is not None and not df.empty and "商品コード" in df.columns:
        sub_df = df[df["商品コード"].isin(sku_set)]
        if not sub_df.empty:
            for sk, g in sub_df.groupby("商品コード"):
                g_pos = g[(g["数量"] > 0) & (g["金額"] > 0)]
                if g_pos.empty:
                    continue
                tot_q = float(g_pos["数量"].sum())
                tot_a = float(g_pos["金額"].sum())
                if tot_q > 0:
                    sales_all[sk] = int(round(tot_a / tot_q))
                if comp_norm and "得意先名" in g_pos.columns:
                    if norm_comp_fn:
                        m_same = g_pos["得意先名"].map(lambda x: norm_comp_fn(x) == comp_norm)
                    else:
                        m_same = g_pos["得意先名"].map(lambda x: _strip_corp(x) == comp_norm)
                    gs = g_pos[m_same]
                    if not gs.empty:
                        if "日付_dt" in gs.columns:
                            gs_s = gs.sort_values("日付_dt")
                        elif "年月" in gs.columns:
                            gs_s = gs.sort_values("年月")
                        else:
                            gs_s = gs
                        last_row = gs_s.iloc[-1]
                        lq = float(last_row["数量"])
                        la = float(last_row["金額"])
                        if lq > 0:
                            sales_same[sk] = (int(round(la / lq)), str(last_row.get("年月", "")))

    guides = []
    for sk in skus:
        c_val = int(round(clean_num(cost_map.get(sk, 0))))
        min_v = int(round(clean_num(min_map.get(sk, 0))))
        es = est_same.get(sk)
        eo = est_other.get(sk)
        ss = sales_same.get(sk)
        sa = sales_all.get(sk, 0)

        # 推奨参考単価の優先順：同社過去見積 ＞ 同社過去売上 ＞ 他社過去見積 ＞ 全社平均単価 ＞ 最低下代
        if es:
            rec_p, rec_src = es[0], f"同社過去見積（{es[1]} / {es[2]}）"
        elif ss:
            rec_p, rec_src = ss[0], f"同社過去売上（{ss[1]}実績）"
        elif eo:
            rec_p, rec_src = eo[0], f"他社過去見積（{eo[1]} / {eo[2][:10]}）"
        elif sa > 0:
            rec_p, rec_src = sa, "全社過去平均単価"
        elif min_v > 0:
            rec_p, rec_src = min_v, "参考最低下代"
        else:
            rec_p, rec_src = 0, "過去履歴なし（手動入力）"

        guides.append({
            "商品コード": sk,
            "単価原価": c_val,
            "最低下代": min_v,
            "同社過去見積": f"¥{es[0]:,} ({es[1]})" if es else "-",
            "同社過去売上": f"¥{ss[0]:,} ({ss[1]})" if ss else "-",
            "全社平均単価": f"¥{sa:,}" if sa > 0 else "-",
            "推奨参考単価": rec_p,
            "採用根拠": rec_src,
        })
    return guides


def build_price_change_preview_rows(
    target_comp,
    parsed_items,
    *,
    member_cust_sku_map=None,
    cost_master_dict=None,
    member_default_min_map=None,
    jan_title_dict=None,
    resolve_lot_price_fn=None,
    resolve_sku_details_fn=None,
    norm_comp_fn=None,
    unregistered_price=99999,
):
    """
    価格変更CSV（item_class_lotmember.csv）向けの
    ・新規(n) / 更新(u) 自動判定（現在のロット単価登録有無で自動決定）
    ・現行適用単価（ロット単価 ＞ 得意先ランク価格 ＞ どこにも登録なしは 99999 で明示！）
    ・新旧単価ビフォーアフター比較 ＆ 原価割れ / ±30%超（桁ミス疑い） / 最低下代割れ警告
    を一括算出する純粋関数。
    """
    c_map = cost_master_dict or {}
    m_map = member_default_min_map or {}
    t_map = jan_title_dict or {}
    lot_map = member_cust_sku_map or {}

    preview_rows = []
    lot_records = []
    warn_count = 0

    for it in (parsed_items or []):
        sk = str(it.get("sku", "")).strip()
        if not sk:
            continue
        if resolve_lot_price_fn:
            cur_lot = int(clean_num(resolve_lot_price_fn(target_comp, sk)))
        else:
            cur_lot = int(clean_num(lot_map.get((target_comp, sk), 0)))
            if cur_lot <= 0 and target_comp:
                c_nosp = re.sub(r'[\s\u3000\xa0]+', '', str(target_comp).strip())
                cur_lot = int(clean_num(lot_map.get((c_nosp, sk), 0)))
            if cur_lot <= 0 and norm_comp_fn and target_comp:
                cur_lot = int(clean_num(lot_map.get((norm_comp_fn(target_comp), sk), 0)))

        # 現行適用単価の解決：ロット単価 ＞ 得意先ランク価格 ＞ どこにも登録なしは 99999
        cur_applied = cur_lot
        cur_basis = "ロット単価" if cur_lot > 0 else "登録無し(99999)"
        if cur_applied <= 0 and resolve_sku_details_fn:
            try:
                _, _, det_p, _, _, det_rk = resolve_sku_details_fn(sk, "AUTO", target_comp)
                det_p_i = int(clean_num(det_p))
                if det_p_i > 0 and det_p_i != int(unregistered_price):
                    cur_applied = det_p_i
                    cur_basis = f"ランク({det_rk})" if det_rk else "ランク価格"
            except Exception:
                pass
        has_valid_cur = (cur_applied > 0 and cur_applied != int(unregistered_price))
        disp_cur_price = cur_applied if has_valid_cur else int(unregistered_price)

        price_specified = (it.get("price") is not None)
        if price_specified:
            new_p = int(it["price"])
        else:
            new_p = cur_applied if has_valid_cur else int(unregistered_price)

        cost_v = int(round(clean_num(c_map.get(sk, 0))))
        min_v = int(round(clean_num(m_map.get(sk, 0))))
        pname = str(t_map.get(sk) or sk)

        # CSVの登録区分(n/u)は item_class_lotmember の既存ロット登録有無で厳密判定
        reg_type = "更新 (u)" if cur_lot > 0 else "新規 (n)"
        diff_v = (new_p - cur_applied) if (has_valid_cur and new_p > 0 and new_p != int(unregistered_price)) else 0
        diff_pct = ((new_p - cur_applied) / cur_applied * 100.0) if (has_valid_cur and new_p > 0 and new_p != int(unregistered_price)) else 0.0

        warns = []
        if not price_specified:
            warns.append("⚠️ 新単価未指定（現行維持）" if has_valid_cur else "⚠️ 単価未指定")
        elif new_p <= 0 or new_p == int(unregistered_price):
            warns.append("⚠️ 単価未指定")
        else:
            if cost_v > 0 and new_p < cost_v:
                warns.append("🚨 原価割れ")
            if has_valid_cur and abs(diff_pct) >= 30.0:
                warns.append(f"⚠️ 桁ミス/大幅変動({diff_pct:+.0f}%)")
            if min_v > 0 and new_p < min_v:
                warns.append("⚠️ 最低下代割れ")
        if warns:
            warn_count += 1
        warn_str = " / ".join(warns) if warns else "✅ 正常"

        u_prof = (new_p - cost_v) if (new_p > 0 and new_p != int(unregistered_price)) else 0
        mgn_s = f"{(u_prof / new_p * 100):.1f}%" if (new_p > 0 and new_p != int(unregistered_price)) else "-"

        preview_rows.append({
            "安全チェック": warn_str,
            "自動判定": reg_type,
            "商品コード": sk,
            "商品名": pname,
            "現行根拠": cur_basis,
            "現行単価": disp_cur_price,
            "変更後単価": new_p,
            "差額": diff_v,
            "変動率": f"{diff_pct:+.1f}%" if (has_valid_cur and new_p > 0 and new_p != int(unregistered_price)) else "新規(未登録)",
            "単価原価": cost_v,
            "粗利額": u_prof,
            "粗利率": mgn_s,
        })
        lot_records.append({
            "選択": False,
            "登録区分": reg_type,
            "商品コード": sk,
            "商品名": pname,
            "最低下代": min_v,
            "適用ランク": "手動入力" if (new_p > 0 and new_p != int(unregistered_price)) else "登録無し",
            "登録単価": new_p,
            "単価原価": cost_v,
            "粗利額": u_prof,
            "粗利率": mgn_s,
        })

    return pd.DataFrame(preview_rows), lot_records, warn_count


def build_clearance_special_price_df(
    df,
    *,
    max_date,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    cost_master_dict=None,
    jan_master_dict=None,
    jan_title_dict=None,
    jan_std_price_dict=None,
    member_default_min_map=None,
    pricing_mode="margin",
    target_margin_pct=15.0,
    discount_pct=20.0,
    stagnant_days=90,
    new_prod_guard_days=180,
    include_never_sold=False,
    include_discontinued=True,
    include_stagnant=True,
):
    """
    🏷️ 処分品 ＆ 3ヶ月以上不動在庫（新商品除く）の特価リストを算出する純粋関数。
    在庫原価金額が大きい順に並び替え、特価・原価割れ判定・回収キャッシュ・過去購入先を付与。
    """
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hacchu = hacchu_master_map or {}
    costs = cost_master_dict or {}
    jans = jan_master_dict or {}
    titles = jan_title_dict or {}
    stds = jan_std_price_dict or {}
    mins = member_default_min_map or {}

    ts_max = pd.Timestamp(max_date) if max_date is not None else pd.Timestamp.now()
    dt_stag = ts_max - pd.Timedelta(days=int(stagnant_days))
    dt_new = ts_max - pd.Timedelta(days=int(new_prod_guard_days))

    recent_qty_map = {}
    first_seen_map = {}
    last_seen_map = {}
    past_buyers_map = {}

    if df is not None and not df.empty and "商品コード" in df.columns:
        has_dt = "日付_dt" in df.columns
        if has_dt:
            recent_qty_map = df[df["日付_dt"] >= dt_stag].groupby("商品コード")["数量"].sum().to_dict()
            first_seen_map = df.groupby("商品コード")["日付_dt"].min().to_dict()
            last_seen_map = df.groupby("商品コード")["日付_dt"].max().to_dict()
        else:
            recent_qty_map = {}
        if "得意先名" in df.columns and "金額" in df.columns:
            top_b = (
                df.groupby(["商品コード", "得意先名"], as_index=False)["金額"]
                .sum()
                .sort_values(["商品コード", "金額"], ascending=[True, False])
            )
            for sk_b, gb in top_b.groupby("商品コード"):
                past_buyers_map[sk_b] = " / ".join(
                    str(c).replace("株式会社", "㈱")[:12] for c in gb["得意先名"].head(3).tolist()
                )

    is_logi_loaded = bool(logi)
    all_skus = sorted(set(list(logi.keys()) + list(hacchu.keys())))
    rows = []
    for sk in all_skus:
        if not sk or sk in ("nan", "None"):
            continue
        l_inf = logi.get(sk, {})
        h_inf = hacchu.get(sk, {})
        if sk in logi:
            if l_inf.get("has_avail_col") or ("avail_qty" in l_inf and l_inf.get("avail_qty") is not None):
                base_q = int(clean_num(l_inf.get("avail_qty", 0)))
            else:
                base_q = int(clean_num(l_inf.get("good_qty", 0)))
            uninsp_q = int(clean_num(l_inf.get("uninspected_qty", 0)))
        elif is_logi_loaded:
            base_q, uninsp_q = 0, 0
        else:
            base_q = int(clean_num(h_inf.get("sheet_logi_stock", 0)))
            uninsp_q = 0
        y_res = int(clean_num(yayoi.get(sk, h_inf.get("sheet_yayoi_res", 0))))
        free_q = max(0, (base_q + uninsp_q) - y_res)
        if free_q <= 0:
            continue

        is_disc = (str(h_inf.get("discontinued", "") or "").strip() == "処分品")
        q_recent = int(clean_num(recent_qty_map.get(sk, 0)))
        f_dt = first_seen_map.get(sk)
        l_dt = last_seen_map.get(sk)

        # 新商品ガード：初登場が new_prod_guard_days 以内なら不動在庫から除外（処分品フラグ優先）
        is_new_prod = (f_dt is not None and pd.notna(f_dt) and pd.Timestamp(f_dt) >= dt_new)
        is_never_sold = (f_dt is None or pd.isna(f_dt))
        is_stag = (not is_disc) and (q_recent <= 0) and (not is_new_prod) and (include_never_sold or not is_never_sold)

        if is_disc and not include_discontinued:
            continue
        if (not is_disc) and (not is_stag or not include_stagnant):
            continue

        cat_lbl = "🔴 処分品" if is_disc else "🟠 3ヶ月不動在庫"
        cost_v = int(round(clean_num(costs.get(sk, 0))))
        min_v = int(round(clean_num(mins.get(sk, 0))))
        std_v = int(round(clean_num(stds.get(sk, 0))))

        if pricing_mode == "margin":
            m_ratio = max(0.0, min(80.0, float(target_margin_pct))) / 100.0
            if cost_v > 0:
                sp_price = int(math.ceil(cost_v / max(0.05, 1.0 - m_ratio)))
            else:
                sp_price = min_v
        elif pricing_mode == "min_wholesale":
            sp_price = min_v if min_v > 0 else (int(math.ceil(cost_v * 1.10)) if cost_v > 0 else 0)
        elif pricing_mode == "breakeven":
            sp_price = cost_v if cost_v > 0 else min_v
        elif pricing_mode == "discount_pct":
            base_p = min_v if min_v > 0 else (int(math.ceil(cost_v * 1.30)) if cost_v > 0 else 0)
            sp_price = int(round(base_p * max(0.10, 1.0 - float(discount_pct) / 100.0)))
        else:
            sp_price = min_v

        inv_cost_amt = free_q * cost_v
        recover_amt = free_q * sp_price
        tot_profit = recover_amt - inv_cost_amt
        mgn_pct = (tot_profit / recover_amt * 100.0) if recover_amt > 0 else 0.0
        alert_s = "🚨 原価割れ" if (cost_v > 0 and sp_price < cost_v) else ("⚠️ 原価トントン" if (cost_v > 0 and sp_price == cost_v) else "✅ 利益確保")

        rows.append({
            "採用": True,
            "対象区分": cat_lbl,
            "商品コード": sk,
            "商品名": str(titles.get(sk) or clean_product_name(l_inf.get("name", sk)) or sk),
            "JANコード": str(jans.get(sk, "") or ""),
            "参考上代": std_v,
            "最低下代": min_v,
            "有効在庫数": free_q,
            "単価原価": cost_v,
            "在庫原価金額": inv_cost_amt,
            "特価単価": sp_price,
            "回収見込額": recover_amt,
            "見込粗利額": tot_profit,
            "見込粗利率": f"{mgn_pct:.1f}%" if recover_amt > 0 else "-",
            "原価判定": alert_s,
            "最終売上日": pd.Timestamp(l_dt).strftime("%Y/%m/%d") if (l_dt is not None and pd.notna(l_dt)) else "履歴なし",
            "過去購入先（提案候補）": past_buyers_map.get(sk, "-"),
        })

    if not rows:
        return pd.DataFrame()
    out_df = pd.DataFrame(rows).sort_values(["在庫原価金額", "有効在庫数"], ascending=[False, False]).reset_index(drop=True)
    return out_df


def generate_clearance_excel_bytes(df_selected, *, title_text="特価セールのご案内", customer_name="", include_std_price=True):
    """
    社外配布用『特価セールご案内Excel』を生成する純粋関数。
    ※自社原価・粗利・在庫原価金額・他社（過去購入先）情報は完全自動カット！
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "特価セールのご案内"

    f_title = Font(name="Yu Gothic", size=16, bold=True, color="1E3A8A")
    f_sub = Font(name="Yu Gothic", size=10, color="475569")
    f_head = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
    f_cell = Font(name="Yu Gothic", size=10)
    f_price = Font(name="Yu Gothic", size=10, bold=True, color="DC2626")

    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_h = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_alt = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    headers = ["No.", "商品コード", "商品名", "JANコード"]
    if include_std_price:
        headers.append("参考上代(税抜)")
    headers.extend(["特別ご提供単価(税抜)", "ご案内可能数", "備考"])

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = f"{customer_name} 様　{title_text}" if customer_name else title_text
    ws["A1"].font = f_title
    ws["A2"] = "※在庫限り・先着順でのご案内となります。すべて税抜単価です。"
    ws["A2"].font = f_sub

    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=ci, value=h)
        c.font = f_head
        c.fill = fill_h
        c.border = bdr
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24

    r_cur = 5
    for idx_r, (_, row) in enumerate((df_selected if df_selected is not None else pd.DataFrame()).iterrows(), 1):
        vals = [
            idx_r,
            str(row.get("商品コード", "")),
            str(row.get("商品名", "")),
            str(row.get("JANコード", "")),
        ]
        if include_std_price:
            sv = int(clean_num(row.get("参考上代", 0)))
            vals.append(sv if sv > 0 else "-")
        sp = int(clean_num(row.get("特価単価", 0)))
        qty = int(clean_num(row.get("有効在庫数", 0)))
        note = "在庫限り特価" if "処分品" in str(row.get("対象区分", "")) else "数量限定特価"
        vals.extend([sp if sp > 0 else "要お見積り", qty, note])

        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=r_cur, column=ci, value=v)
            c.border = bdr
            if idx_r % 2 == 0:
                c.fill = fill_alt
            h_nm = headers[ci - 1]
            if h_nm == "特別ご提供単価(税抜)":
                c.font = f_price
                c.number_format = "¥#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif h_nm in ("参考上代(税抜)", "ご案内可能数") and isinstance(v, (int, float)):
                c.font = f_cell
                c.number_format = "¥#,##0" if "上代" in h_nm else "#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif h_nm in ("No.", "JANコード", "備考"):
                c.font = f_cell
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.font = f_cell
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_cur].height = 20
        r_cur += 1

    col_widths = {"No.": 6, "商品コード": 16, "商品名": 42, "JANコード": 16, "参考上代(税抜)": 15, "特別ご提供単価(税抜)": 20, "ご案内可能数": 14, "備考": 18}
    for ci, h in enumerate(headers, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = col_widths.get(h, 14)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# 双方向の表記ゆれ同義語グループ（どちらで検索しても相互にヒットさせる）
_BUYER_PROPOSAL_SYNONYM_GROUPS = (
    ("ダンボール", "段ボール", "だんぼーる"),
    ("ドアノブレバー", "ドアレバー", "ドアノブ"),
    ("ろうそく", "ローソク", "ロウソク", "キャンドル"),
    ("線香", "せんこう", "お線香"),
    ("はさみ", "ハサミ", "鋏"),
    ("しっぷ", "シップ", "湿布"),
    ("まごの手", "孫の手", "まごのて"),
    ("ほこり", "ホコリ", "埃"),
    ("すべり止め", "滑り止め", "スベリ止め"),
    ("マグネット", "磁石", "まぐねっと"),
)

# 親カテゴリ名 → 傘下キーワード展開マップ（片方向：カテゴリ名入力時に商品名へその2文字が無くても関連品を漏れなく抽出）
_BUYER_PROPOSAL_CATEGORY_MAP = {
    "防災": ("防災", "緊急", "災害", "非常", "非常用", "災害用", "避難", "停電", "地震", "断水", "給水", "水のう", "救難"),
    "災害": ("防災", "緊急", "災害", "非常", "非常用", "災害用", "避難", "断水", "給水", "水のう", "救難"),
    "非常用": ("防災", "緊急", "災害", "非常", "非常用", "災害用", "避難"),
    "防犯": ("防犯", "ダミーカメラ", "警報", "アラーム", "空き巣", "ひったくり", "センサーライト", "チャイム"),
    "トイレ": ("トイレ", "便座", "汚物", "凝固剤"),
    "仏具": ("仏具", "神仏", "お墓", "墓参", "ろうそく", "ローソク", "ロウソク", "燭台", "線香", "お線香", "りん", "数珠", "念珠"),
    "神仏": ("仏具", "神仏", "神棚", "お墓", "墓参", "ろうそく", "ローソク", "ロウソク", "燭台", "線香", "お線香", "りん", "数珠", "念珠"),
    "介護": ("介護", "シニア", "福祉", "杖", "ステッキ", "軟膏", "しっぷ", "シップ", "湿布", "点眼", "目薬", "おくすり", "服薬", "靴べら", "ソックスエイド", "まごの手", "孫の手", "拡声器", "集音"),
    "シニア": ("介護", "シニア", "福祉", "杖", "ステッキ", "軟膏", "しっぷ", "シップ", "湿布", "点眼", "目薬", "おくすり", "服薬", "靴べら", "ソックスエイド", "まごの手", "孫の手", "拡声器", "集音"),
    "照明": ("照明", "ライト", "ランタン", "懐中電灯", "ランプ", "常夜灯"),
    "ライト": ("ライト", "ランタン", "懐中電灯", "ランプ"),
    "電池": ("電池", "乾電池", "バッテリー"),
    "キッチン": ("キッチン", "台所", "調理", "レンジ", "冷蔵庫"),
    "収納": ("収納", "ストッカー", "ハンガー", "フック", "ラック", "ホルダー"),
    "キッズ": ("キッズ", "ベビー", "子供", "こども", "子ども", "赤ちゃん", "幼児", "ランドセル"),
    "子供": ("キッズ", "ベビー", "子供", "こども", "子ども", "赤ちゃん", "幼児", "ランドセル"),
    "ペット": ("ペット", "犬", "猫", "わん", "にゃん"),
}


def _expand_proposal_term_variants(word, *, for_compound_modifier=False):
    """単語の表記ゆれ同義語およびカテゴリ傘下語を正規化ペア (norm_loose, hira_norm) のリストで返す"""
    w = str(word or "").strip()
    if not w:
        return []
    wn = _norm_loose(w)
    wh = to_hiragana_norm(w)
    raw_terms = [w]

    for grp in _BUYER_PROPOSAL_SYNONYM_GROUPS:
        if any(_norm_loose(g) == wn or to_hiragana_norm(g) == wh for g in grp):
            raw_terms.extend(grp)

    for cat_k, cat_vals in _BUYER_PROPOSAL_CATEGORY_MAP.items():
        if _norm_loose(cat_k) == wn or to_hiragana_norm(cat_k) == wh:
            raw_terms.extend(cat_vals)
            if for_compound_modifier and cat_k in ("防災", "災害", "非常用"):
                raw_terms.extend(("簡易", "携帯"))

    out = []
    seen = set()
    for t in raw_terms:
        tn = _norm_loose(t)
        th = to_hiragana_norm(t)
        if tn and (tn, th) not in seen:
            seen.add((tn, th))
            out.append((tn, th))
    return out


def _split_proposal_compound_jp(word):
    """複合商品名（例: 'ダンボールストッカー'・'防災トイレ'・'ドアノブレバー'）を (左語, 右語) 候補へ分解"""
    w = str(word or "").strip()
    if len(w) < 4:
        return []
    splits = []
    prefixes = (
        "非常用", "災害用", "防災用", "携帯用", "家庭用", "業務用", "防臭", "抗菌", "消臭",
        "ダンボール", "段ボール", "だんぼーる", "ドアノブ", "ドア", "コンセント", "マグネット",
        "スマホ", "タブレット", "キッチン", "トイレ", "テレビ", "エアコン", "冷蔵庫", "洗濯機",
        "防災", "緊急", "災害", "非常", "簡易", "携帯", "避難", "防犯", "介護", "仏具",
        "電気", "充電", "乾電池", "電池", "ソーラー", "センサー", "ミニ", "LED", "led",
    )
    for pf in prefixes:
        if w.lower().startswith(pf.lower()) and len(w) - len(pf) >= 2:
            pair = (w[:len(pf)], w[len(pf):])
            if pair not in splits:
                splits.append(pair)
    seg = re.findall(r'[一-龠々]+|[ァ-ヶー]+|[ぁ-ん]+|[A-Za-z0-9]+', w)
    if len(seg) >= 2:
        for i in range(1, len(seg)):
            left = "".join(seg[:i])
            right = "".join(seg[i:])
            if len(left) >= 2 and len(right) >= 2 and (left, right) not in splits:
                splits.append((left, right))
    return splits


def search_skus_for_buyer_proposal(
    raw_query,
    *,
    all_skus,
    jan_title_dict=None,
    code_to_name_map=None,
    raw_prod_title_map=None,
    jan_master_dict=None,
    hacchu_master_map=None,
    logi_inv_map=None,
    excluded_skus=None,
    combine_mode="or",
    max_results=150,
):
    """
    📊 バイヤー提出用「商品提案リストExcel」向けのマルチカテゴリ・あいまい検索エンジン（純粋関数）。
    - 「防災　防犯　トイレ」のようにスペース/読点/カンマ/スラッシュ区切りで複数カテゴリ・商品名・品番を
      入力した際、各キーワードの一致商品をすべてまとめて一括抽出（combine_mode='or'）または絞り込み（'and'）。
    - 「ダンボールストッカー」→「段ボールストッカー」、「どあのぶればー」→「簡単取付 ドアレバー」等の
      表記ゆれ・複合語分解・ひらがな統一・あいまい検索（fuzzy_match_skus_by_jp_name）に標準対応。
    - マスタ生タイトルの【防災】【防犯】タグや発注検討表の商品区分も横断検索し、JAN無しの架空親品番は自動除外。
    """
    q_clean = unicodedata.normalize("NFKC", str(raw_query or "")).strip()
    if not q_clean or not all_skus:
        return {"skus": [], "token_hits": [], "unresolved_tokens": []}

    titles = jan_title_dict or {}
    c2n = code_to_name_map or {}
    raw_titles = raw_prod_title_map or {}
    jans = jan_master_dict or {}
    hacchu = hacchu_master_map or {}
    logi = logi_inv_map or {}
    ex_set = set(excluded_skus or ())

    exact_up, nodash_up, sku_list, jan_to_sku, _ = _build_sku_lookup_index(
        all_skus, jan_master_dict=jans, jan_title_dict=titles, excluded_skus=ex_set
    )

    # JAN無しの親コード（例: ADS-001, ABO-08）で子カラー品番が存在するものは検索結果から除外して子品番へ統一
    parent_only_skus = set()
    if jans:
        upper_pairs = [(sk, unicodedata.normalize("NFKC", sk).upper()) for sk in sku_list]
        for sk, sk_up in upper_pairs:
            if str(jans.get(sk, "") or "").strip():
                continue
            if any(o_sk != sk and _strict_prefix_match(o_up, sk_up) for o_sk, o_up in upper_pairs):
                parent_only_skus.add(sk)

    searchable_skus = [sk for sk in sku_list if sk not in parent_only_skus]
    sku_disp_name = {}
    sku_norm_blob = {}
    sku_hira_blob = {}
    sku_has_stock = {}

    for sk in searchable_skus:
        l_inf = logi.get(sk, {})
        h_inf = hacchu.get(sk, {})
        disp = (
            str(titles.get(sk, "") or "").strip()
            or str(c2n.get(sk, "") or "").strip()
            or clean_product_name(str(l_inf.get("name", "") or "")).strip()
            or str(h_inf.get("category", "") or "").strip()
        )
        if disp and disp != sk:
            sku_disp_name[sk] = disp
        blob_parts = [
            sk,
            disp,
            str(raw_titles.get(sk, "") or ""),
            str(c2n.get(sk, "") or ""),
            str(h_inf.get("category", "") or ""),
            str(h_inf.get("color", "") or ""),
        ]
        full_blob = " ".join(p for p in blob_parts if p)
        sku_norm_blob[sk] = _norm_loose(full_blob)
        sku_hira_blob[sk] = to_hiragana_norm(full_blob)
        av_q = l_inf.get("avail_qty") if (l_inf.get("has_avail_col") or l_inf.get("avail_qty") is not None) else l_inf.get("good_qty", 0)
        sku_has_stock[sk] = 1 if int(clean_num(av_q)) > 0 else 0

    raw_tokens = [t.strip() for t in re.split(r'[\s\u3000,、/／\r\n]+', q_clean) if t.strip()]
    if not raw_tokens:
        return {"skus": [], "token_hits": [], "unresolved_tokens": []}

    def _blob_has_pair(sk, tn, th):
        if tn and tn in sku_norm_blob[sk]:
            return True
        if th and len(th) >= 2 and th in sku_hira_blob[sk]:
            return True
        return False

    def _match_single_token(tok):
        scores = {}
        tok_up = tok.upper()

        # 1) JAN 13桁・英数字品番（親コード指定時は自動で全カラー候補へ展開）
        m_jan = _JAN_13_RE.fullmatch(tok)
        if m_jan and m_jan.group(1) in jan_to_sku:
            sk_j = jan_to_sku[m_jan.group(1)]
            if sk_j not in ex_set and sk_j not in parent_only_skus:
                scores[sk_j] = 1.0
                return scores

        if _SKU_FULL_RE.fullmatch(tok_up) or (_SKU_PARTIAL_RE.fullmatch(tok_up) and (not tok_up.isdigit() or len(tok_up) >= 4)):
            sk_one, v_cands = _resolve_sku_candidates_for_token(tok_up, exact_up, nodash_up, sku_list, jan_master_dict=jans)
            if sk_one and sk_one not in parent_only_skus:
                scores[sk_one] = 1.0
            for vc in (v_cands or []):
                if vc not in parent_only_skus:
                    scores[vc] = 1.0
            if scores:
                return scores

        # 2) 直接部分一致 ＋ カテゴリ展開・表記ゆれ同義語一致（両方合算し直接一致を上位スコア化）
        tn_direct = _norm_loose(tok)
        th_direct = to_hiragana_norm(tok)
        variants = _expand_proposal_term_variants(tok, for_compound_modifier=False)
        for sk in searchable_skus:
            if _blob_has_pair(sk, tn_direct, th_direct):
                scores[sk] = 1.0
            elif len(variants) > 1 and any(_blob_has_pair(sk, vn, vh) for vn, vh in variants[1:]):
                scores[sk] = 0.92

        # 3) 複合語分解＋同義語展開（例: 「ダンボールストッカー」→「段ボール」×「ストッカー」、「防災トイレ」→「緊急/簡易」×「トイレ」も漏れなく合算）
        if len(tok) >= 4:
            for left, right in _split_proposal_compound_jp(tok):
                l_vars = _expand_proposal_term_variants(left, for_compound_modifier=True)
                r_vars = _expand_proposal_term_variants(right, for_compound_modifier=False)
                if not l_vars or not r_vars:
                    continue
                hit_comp = False
                for sk in searchable_skus:
                    if any(_blob_has_pair(sk, ln, lh) for ln, lh in l_vars) and any(_blob_has_pair(sk, rn, rh) for rn, rh in r_vars):
                        scores[sk] = max(scores.get(sk, 0.0), 0.96)
                        hit_comp = True
                if hit_comp:
                    break

        # 4) 日本語あいまい検索（ひらがな統一・連続一致・バイグラム類似度で表記ゆれ・うろ覚えを救済）
        if not scores and len(th_direct) >= 2:
            fz_hits = fuzzy_match_skus_by_jp_name(tok, sku_disp_name, min_score=0.54, max_results=24)
            for sk_f, sc_f in fz_hits:
                if sk_f not in parent_only_skus:
                    scores[sk_f] = float(sc_f)

        return scores

    token_hits = []
    token_score_maps = []
    unresolved_tokens = []

    for tok in raw_tokens:
        sc_map = _match_single_token(tok)
        if sc_map:
            ordered_t = sorted(
                sc_map.keys(),
                key=lambda s: (-sc_map[s], -sku_has_stock.get(s, 0), s),
            )
            token_hits.append((tok, ordered_t))
            token_score_maps.append(sc_map)
        else:
            unresolved_tokens.append(tok)

    if not token_score_maps:
        return {"skus": [], "token_hits": [], "unresolved_tokens": unresolved_tokens}

    mode_low = str(combine_mode or "or").strip().lower()
    if mode_low == "and" and len(token_score_maps) >= 2:
        # 入力トークンすべて（未解決語がある場合はAND不成立のため0件）を同時に満たすSKUのみ抽出
        if unresolved_tokens:
            return {"skus": [], "token_hits": token_hits, "unresolved_tokens": unresolved_tokens}
        common_skus = set(token_score_maps[0].keys())
        for sm in token_score_maps[1:]:
            common_skus &= set(sm.keys())
        ranked_and = sorted(
            common_skus,
            key=lambda s: (
                -sum(sm[s] for sm in token_score_maps),
                -sku_has_stock.get(s, 0),
                s,
            ),
        )
        return {
            "skus": ranked_and[: int(max_results)],
            "token_hits": token_hits,
            "unresolved_tokens": unresolved_tokens,
        }

    # デフォルト OR 統合：複数カテゴリ（防災 防犯 トイレ等）をすべて漏れなく集め、
    # ①複数キーワード同時一致品 → ②各キーワード順（カテゴリごとにまとまる）× スコア順 × 在庫あり優先 で整列
    sku_hit_cnt = {}
    sku_first_tok = {}
    sku_best_sc = {}
    for t_idx, sm in enumerate(token_score_maps):
        for sk, sc in sm.items():
            sku_hit_cnt[sk] = sku_hit_cnt.get(sk, 0) + 1
            if sk not in sku_first_tok:
                sku_first_tok[sk] = t_idx
            if sc > sku_best_sc.get(sk, 0.0):
                sku_best_sc[sk] = sc

    all_hit_skus = list(sku_hit_cnt.keys())
    # 上限超過時に先頭カテゴリだけで枠が埋まらないよう、各トークンから均等枠を先に確保してから残りを追加
    if len(all_hit_skus) > int(max_results) and len(token_hits) >= 2:
        per_quota = max(10, int(max_results) // len(token_hits))
        guaranteed = set()
        for _, t_skus in token_hits:
            for s in t_skus[:per_quota]:
                guaranteed.add(s)
        rest = [s for s in all_hit_skus if s not in guaranteed]
        rest.sort(key=lambda s: (-sku_hit_cnt[s], -sku_best_sc[s], -sku_has_stock.get(s, 0), sku_first_tok[s], s))
        pool = list(guaranteed) + rest[: max(0, int(max_results) - len(guaranteed))]
    else:
        pool = all_hit_skus

    ranked_or = sorted(
        pool,
        key=lambda s: (
            -sku_hit_cnt[s],
            sku_first_tok[s],
            -sku_best_sc[s],
            -sku_has_stock.get(s, 0),
            s,
        ),
    )
    return {
        "skus": ranked_or[: int(max_results)],
        "token_hits": token_hits,
        "unresolved_tokens": unresolved_tokens,
    }


def build_buyer_proposal_list_df(
    target_comp,
    target_skus,
    *,
    resolve_sku_details_fn,
    jan_std_price_dict=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    unregistered_price=99999,
):
    """
    📊 バイヤー提出用「商品提案リスト」の社内確認DF＆社外提出DFを構築する純粋関数。
    社内確認DFには原価・粗利率を含め、社外提出DFからは原価・粗利を完全自動カットする。
    """
    stds = jan_std_price_dict or {}
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hacchu = hacchu_master_map or {}

    internal_rows = []
    external_rows = []
    seen = set()
    for sk_raw in (target_skus or []):
        sk = str(sk_raw).strip()
        if not sk or sk in seen:
            continue
        seen.add(sk)
        p_name, p_jan, p_price, p_cost, p_min, p_rank = resolve_sku_details_fn(sk, "AUTO", target_comp)
        std_v = int(clean_num(stds.get(sk, 0)))

        stk_inf = compute_pseudo_rt_sku_stock(
            sk,
            req_qty=1,
            logi_inv_map=logi,
            yayoi_kakuho_map=yayoi,
            hacchu_master_map=hacchu,
            jan_title_dict={sk: p_name},
        )
        imm_free = int(stk_inf["rt_imm_free"])
        after_uninsp = int(stk_inf["after_uninsp"])
        after_inc = int(stk_inf["after_inc"])
        inc_date = str(stk_inf["incoming_date"] or "").strip()

        if imm_free > 0:
            stock_status = "🟢 即納可"
        elif after_uninsp > 0:
            stock_status = "🟡 要確認（検品中）"
        elif after_inc > 0:
            stock_status = f"🟠 入荷予定（{inc_date}）" if inc_date else "🟠 次回入荷予定"
        else:
            stock_status = "🔴 納期要相談"

        is_unreg = (int(p_price) == int(unregistered_price) or int(p_price) <= 0)
        ext_price_val = "要お見積り" if is_unreg else int(p_price)
        mgn_s = f"{((int(p_price) - int(p_cost)) / int(p_price) * 100):.1f}%" if (not is_unreg and int(p_price) > 0) else "-"

        internal_rows.append({
            "採用": True,
            "商品コード": sk,
            "商品名": p_name,
            "JANコード": str(p_jan or ""),
            "参考上代": std_v,
            "適用区分": p_rank,
            "御社ご提供単価": int(p_price) if not is_unreg else 0,
            "単価原価": int(p_cost),
            "粗利率": mgn_s,
            "即納可能数": imm_free,
            "即納可否": stock_status,
        })
        external_rows.append({
            "商品コード": sk,
            "商品名": p_name,
            "JANコード": str(p_jan or ""),
            "参考上代(税抜)": std_v if std_v > 0 else "-",
            "御社ご提供単価(税抜)": ext_price_val,
            "即納可否": stock_status,
            "備考": "",
        })

    return pd.DataFrame(internal_rows), pd.DataFrame(external_rows)


def generate_buyer_proposal_excel_bytes(df_external, *, customer_name="", title_text="商品ご提案リスト"):
    """
    バイヤー提出用『商品提案リストExcel（自社原価・粗利完全カット）』を生成する純粋関数。
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "商品ご提案リスト"

    f_title = Font(name="Yu Gothic", size=15, bold=True, color="0F172A")
    f_sub = Font(name="Yu Gothic", size=9, color="475569")
    f_head = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
    f_cell = Font(name="Yu Gothic", size=10)
    f_bold = Font(name="Yu Gothic", size=10, bold=True, color="1E3A8A")

    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_h = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
    fill_alt = PatternFill(start_color="F0FDFA", end_color="F0FDFA", fill_type="solid")

    ws.merge_cells("A1:H1")
    ws["A1"] = f"{customer_name} 様　{title_text}" if customer_name else title_text
    ws["A1"].font = f_title
    ws["A2"] = "スマイルキッズ株式会社 ／ 記載単価はすべて税抜です。在庫状況は作成時点の目安となります。"
    ws["A2"].font = f_sub

    # 社外秘列（原価・粗利等）が万一混入しても強制除外
    safe_cols = ["商品コード", "商品名", "JANコード", "参考上代(税抜)", "御社ご提供単価(税抜)", "即納可否", "備考"]
    headers = ["No."] + safe_cols
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=ci, value=h)
        c.font = f_head
        c.fill = fill_h
        c.border = bdr
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 24

    r_cur = 5
    for idx_r, (_, row) in enumerate((df_external if df_external is not None else pd.DataFrame()).iterrows(), 1):
        vals = [idx_r] + [row.get(col, "") for col in safe_cols]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=r_cur, column=ci, value=v)
            c.border = bdr
            if idx_r % 2 == 0:
                c.fill = fill_alt
            h_nm = headers[ci - 1]
            if h_nm == "御社ご提供単価(税抜)" and isinstance(v, (int, float)):
                c.font = f_bold
                c.number_format = "¥#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif h_nm == "参考上代(税抜)" and isinstance(v, (int, float)):
                c.font = f_cell
                c.number_format = "¥#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")
            elif h_nm in ("No.", "JANコード", "即納可否"):
                c.font = f_cell
                c.alignment = Alignment(horizontal="center", vertical="center")
            else:
                c.font = f_cell
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_cur].height = 20
        r_cur += 1

    widths = {"No.": 6, "商品コード": 16, "商品名": 42, "JANコード": 16, "参考上代(税抜)": 16, "御社ご提供単価(税抜)": 20, "即納可否": 18, "備考": 20}
    for ci, h in enumerate(headers, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = widths.get(h, 14)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
