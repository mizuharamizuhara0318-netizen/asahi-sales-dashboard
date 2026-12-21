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
_JAN_13_RE = re.compile(r'(?<!\d)(\d{13}|\d{8}|4[59]\d{4,5}[\s\-]\d{6,7})(?!\d)')
_JAN_TAIL_RE = re.compile(r'(?<!\d)(\d{6,12})(?!\d)')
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


def _strip_corp_base(text):
    """法人格・敬称・空白に加えて『｜拠点名』や括弧内の口座/支店表記（例：『（NB口座）』『(東京店)』）・末尾コード（例：『-6636』）も除去したベース社名を返す"""
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    if "｜" in s:
        s = s.split("｜", 1)[0].strip()
    elif "|" in s:
        s = s.split("|", 1)[0].strip()
    s = re.sub(r'[（(][^）)]*[）)]', '', s)
    s = re.sub(r'[-_]\d{2,8}$', '', s).strip()
    return _strip_corp(s)


def _norm_comp_search_token(text):
    """社名部分一致用の正規化（NFKC・小文字化・法人格/敬称除去・空白/区切り記号除去）"""
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    for w in _CORP_SUFFIXES:
        s = s.replace(w, " ")
    s = s.lower()
    s = re.sub(r'[\s\u3000\xa0・･\-‐ー_＿（）()\[\]「」『』【】｜|/／、,。.:：]+', '', s)
    return s


def _split_company_and_inline_branch(raw_comp_name):
    """
    会社名文字列の中に含まれる拠点・口座表記を (会社名本体, 拠点名) に分離する純粋関数。
    例:
      'アスクル株式会社（NB口座）' -> ('アスクル株式会社', 'NB口座')
      '和気産業株式会社(中部店）' -> ('和気産業株式会社', '中部店')
      '和気産業株式会社　大阪本館配送' -> ('和気産業株式会社', '大阪本館配送')
      '株式会社 丸藤 九州営業グループ' -> ('株式会社 丸藤', '九州営業グループ')
      '和気産業株式会社結城カインズ倉庫' -> ('和気産業株式会社', '結城カインズ倉庫')
      '株式会社ナスコム' -> ('株式会社ナスコム', '')
    """
    s = str(raw_comp_name or "").strip()
    if not s:
        return "", ""
    if "｜" in s:
        p0, p1 = s.split("｜", 1)
        return p0.strip(), p1.strip()

    # 1) 末尾の括弧表記（半角/全角混在括弧にも対応）
    m_par = re.match(r'^(.+?)\s*[（(]([^）)]+)[）)]\s*$', s)
    if m_par:
        cand_base = m_par.group(1).strip()
        cand_br = m_par.group(2).strip()
        if cand_br not in ("株", "有", "同", "資", "名") and len(_strip_corp(cand_base)) >= 2:
            return cand_base, cand_br

    # 2) 後株（〇〇株式会社 〇〇支店 / 〇〇株式会社〇〇倉庫）
    m_post = re.match(r'^(.+?(?:株式会社|有限会社|合同会社|合資会社|合名会社|（株）|\(株\)|㈱|（有）|\(有\)|㈲))[\s\u3000]*(.+)$', s)
    if m_post:
        b_comp = m_post.group(1).strip()
        b_rest = re.sub(r'^[-_－ー\s\u3000]+', '', m_post.group(2).strip())
        if b_rest and not b_rest.isdigit() and len(_strip_corp(b_comp)) >= 2:
            return b_comp, b_rest

    # 3) 前株（株式会社 丸藤 九州営業グループ / 株式会社　丸藤　東日本）
    m_pre = re.match(r'^((?:株式会社|有限会社|合同会社|（株）|\(株\)|㈱|（有）|\(有\)|㈲)[\s\u3000]*[^\s\u3000]+)[\s\u3000]+(.+)$', s)
    if m_pre:
        b_comp = m_pre.group(1).strip()
        b_rest = m_pre.group(2).strip()
        if b_rest and len(_strip_corp(b_comp)) >= 2:
            return b_comp, b_rest

    return s, ""


def extract_short_address(pref="", addr1="", addr2=""):
    """都道府県＋住所１から番地手前の市区町村・町名レベルの識別しやすい短縮住所を返す純粋関数"""
    p = str(pref or "").strip()
    a1 = str(addr1 or "").strip()
    if p.lower() == "nan":
        p = ""
    if a1.lower() == "nan":
        a1 = ""
    if not p and not a1:
        return ""
    full = a1 if (p and a1.startswith(p)) else f"{p}{a1}"
    full_nfkc = unicodedata.normalize("NFKC", full).strip()
    # 番地（数字＋丁目/番/号/ハイフン）の手前までを切り出す
    m_cut = re.match(r'^([^\d]{2,18}?)(?:\d|$)', full_nfkc)
    if m_cut:
        short = m_cut.group(1).strip()
        if len(short) >= 3:
            return short
    return full_nfkc[:14].strip()


def build_customer_master_entries(
    raw_df_or_rows,
    *,
    norm_comp_fn=None,
    normalize_rank_fn=None,
    extra_valid_ranks=None,
):
    """
    得意先マスタ（注文者会社名シート等）から複数拠点・別コードを潰さずに選択肢と検索辞書を構築する純粋関数。
    - 重複列名（例：0列目『加盟店名』と20列目『加盟店名』）は左側の先頭列を優先し上書き汚染を防止。
    - 同一会社名でも拠点名（支店・営業所・部署・口座区分）・住所・得意先コードが異なる行は重複排除せず全件保持。
    - 単一行のみの既存社名は従来と完全同一のキー文字列を維持（100%後方互換）。
    """
    res = {
        "cust_options": ["（手動入力）"],
        "cust_lookup": {},
        "cust_lookup_norm": {},
        "cust_rank_map": {},
    }
    if raw_df_or_rows is None:
        return res

    def _cs(val):
        if val is None or (isinstance(val, float) and math.isnan(val)):
            return ""
        s = str(val).replace("_x000D_", "").strip()
        return "" if s.lower() in ("nan", "none") else s

    records = []
    cols = []
    if isinstance(raw_df_or_rows, pd.DataFrame):
        if raw_df_or_rows.empty:
            return res
        seen_c_cnt = {}
        for c in raw_df_or_rows.columns:
            c_clean = str(c or "").strip()
            cnt = seen_c_cnt.get(c_clean, 0)
            seen_c_cnt[c_clean] = cnt + 1
            cols.append(c_clean if cnt == 0 else f"{c_clean}__dup{cnt}")
        for row_tup in raw_df_or_rows.itertuples(index=False, name=None):
            records.append(dict(zip(cols, row_tup)))
    elif isinstance(raw_df_or_rows, (list, tuple)):
        records = [dict(r) for r in raw_df_or_rows if isinstance(r, dict)]
        if records:
            seen_k = set()
            for r in records:
                for k in r.keys():
                    ks = str(k)
                    if ks not in seen_k:
                        seen_k.add(ks)
                        cols.append(ks)
    if not records:
        return res

    c_name_col = next((c for c in ("加盟店名", "注文者会社名", "会社名", "得意先名") if c in cols), cols[0])
    branch_col_cands = [
        c for c in ("拠点名", "支店名", "営業所名", "部署名", "店舗名", "口座名", "口座区分", "部門名", "送付先名", "事業所名")
        if c in cols
    ]
    code_col_cands = [
        c for c in ("加盟店コード", "得意先コード", "取引先コード", "加盟店ID", "顧客ID", "コード")
        if c in cols
    ]
    rank_col = next((c for c in cols if "加盟店ランク" in str(c) and "__dup" not in str(c)), None)
    if rank_col is None:
        rank_col = next((c for c in cols if "ランク" in str(c) and "__dup" not in str(c)), None)

    norm_fn = norm_comp_fn or (lambda x: re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", str(x or "")).strip()))

    parsed_rows = []
    exact_row_sigs = set()
    for r_orig in records:
        cn = _cs(r_orig.get(c_name_col, ""))
        if not cn:
            continue
        ext_br = ""
        for bc in branch_col_cands:
            bv = _cs(r_orig.get(bc, ""))
            if bv:
                ext_br = bv
                break
        code_val = ""
        for cc in code_col_cands:
            cv = clean_code_str(r_orig.get(cc, ""))
            if cv and cv not in ("-1", "0"):
                code_val = cv
                break
        pref_v = _cs(r_orig.get("都道府県", r_orig.get("注文者都道府県", "")))
        addr1_v = _cs(r_orig.get("住所１", r_orig.get("住所1", r_orig.get("注文者住所1", r_orig.get("住所", "")))))
        addr2_v = _cs(r_orig.get("住所２", r_orig.get("住所2", r_orig.get("注文者住所2", ""))))
        short_addr = extract_short_address(pref_v, addr1_v, addr2_v)

        # 完全同一行（全識別項目が同じ重複行）のみスキップし、拠点・コード・住所が1つでも違えば残す
        row_sig = (cn, ext_br, code_val, pref_v, addr1_v, addr2_v)
        if row_sig in exact_row_sigs:
            continue
        exact_row_sigs.add(row_sig)

        base_cn, inline_br = _split_company_and_inline_branch(cn)
        effective_br = ext_br or inline_br

        # 第1候補キー：別列に拠点名があり会社名に未包含なら「会社名｜拠点名」、それ以外は元の会社名
        if ext_br and ext_br not in cn:
            cand1 = f"{cn}｜{ext_br}"
        else:
            cand1 = cn

        parsed_rows.append({
            "row": dict(r_orig),
            "cn": cn,
            "base_cn": base_cn,
            "ext_br": ext_br,
            "effective_br": effective_br,
            "code_val": code_val,
            "short_addr": short_addr,
            "cand1": cand1,
        })

    from collections import Counter
    cand1_counts = Counter(p["cand1"] for p in parsed_rows)
    used_opt_keys = set()

    for p in parsed_rows:
        r_dict = p["row"]
        cn = p["cn"]
        cand1 = p["cand1"]
        if cand1_counts[cand1] == 1 and cand1 not in used_opt_keys:
            opt_key = cand1
        else:
            # 同一会社名（または同一会社名｜拠点名）が複数行ある場合は住所・コードで一意化
            disamb_parts = []
            if p["effective_br"] and p["effective_br"] not in cand1:
                disamb_parts.append(p["effective_br"])
            if p["short_addr"]:
                disamb_parts.append(p["short_addr"])
            if p["code_val"]:
                disamb_parts.append(f"コード:{p['code_val']}")
            if disamb_parts:
                if "｜" not in cand1 and p["effective_br"] and p["effective_br"] == disamb_parts[0]:
                    rest_p = disamb_parts[1:]
                    opt_key = f"{cand1}｜{disamb_parts[0]}" + (f"（{'／'.join(rest_p)}）" if rest_p else "")
                else:
                    opt_key = f"{cand1}（{'／'.join(disamb_parts)}）"
            else:
                opt_key = cand1
            if opt_key in used_opt_keys:
                seq_i = 2
                while f"{opt_key} #{seq_i}" in used_opt_keys:
                    seq_i += 1
                opt_key = f"{opt_key} #{seq_i}"

        used_opt_keys.add(opt_key)
        r_dict["_raw_comp_name"] = cn
        r_dict["_base_comp_name"] = p["base_cn"]
        r_dict["_branch_name"] = p["effective_br"]
        r_dict["_ext_branch_name"] = p["ext_br"]
        r_dict["_cust_code"] = p["code_val"]
        r_dict["_short_addr"] = p["short_addr"]
        r_dict["_opt_key"] = opt_key

        res["cust_options"].append(opt_key)
        res["cust_lookup"][opt_key] = r_dict
        # 元会社名での既存参照（保存済見積・単価解決等）も後方互換維持
        if cn not in res["cust_lookup"]:
            res["cust_lookup"][cn] = r_dict

        norm_opt = norm_fn(opt_key)
        norm_cn = norm_fn(cn)
        if norm_opt and norm_opt not in res["cust_lookup_norm"]:
            res["cust_lookup_norm"][norm_opt] = r_dict
        if norm_cn and norm_cn not in res["cust_lookup_norm"]:
            res["cust_lookup_norm"][norm_cn] = r_dict

        if rank_col is not None and normalize_rank_fn is not None:
            try:
                rk_norm = normalize_rank_fn(r_dict.get(rank_col), extra_valid_ranks=extra_valid_ranks)
            except TypeError:
                rk_norm = normalize_rank_fn(r_dict.get(rank_col))
            if rk_norm:
                res["cust_rank_map"][opt_key] = rk_norm
                if norm_opt:
                    res["cust_rank_map"][norm_opt] = rk_norm
                res["cust_rank_map"].setdefault(cn, rk_norm)
                if norm_cn:
                    res["cust_rank_map"].setdefault(norm_cn, rk_norm)

    return res


def format_customer_candidate_label(opt_key, cust_lookup=None):
    """
    複数得意先候補POP（st.dialog）用の識別ラベルを生成する純粋関数。
    例: 『和気産業株式会社｜福岡店（福岡県糟屋郡粕屋町 ／ コード:128340 ／ ランク:1.1倍）』
        『アスクル株式会社｜NB口座（東京都江東区豊洲 ／ コード:1210 ／ ランク:1.2倍）』
    """
    key_s = str(opt_key or "").strip()
    if not key_s:
        return ""
    rc = (cust_lookup or {}).get(key_s)
    if not isinstance(rc, (dict, pd.Series)):
        base_c, in_br = _split_company_and_inline_branch(key_s)
        return f"{base_c}｜{in_br}" if in_br else key_s

    def _g(col_nm):
        v = rc.get(col_nm, "")
        if v is None or (isinstance(v, float) and math.isnan(v)):
            return ""
        s = str(v).strip()
        return "" if s.lower() in ("nan", "none") else s

    raw_cn = _g("_raw_comp_name") or key_s
    base_cn = _g("_base_comp_name")
    br_nm = _g("_branch_name")
    if not base_cn and not br_nm:
        base_cn, br_nm = _split_company_and_inline_branch(raw_cn)
    if not base_cn:
        base_cn = raw_cn

    if br_nm and br_nm != base_cn:
        head_lbl = f"{base_cn}｜{br_nm}"
    else:
        head_lbl = raw_cn

    short_addr = _g("_short_addr")
    if not short_addr:
        short_addr = extract_short_address(
            _g("都道府県") or _g("注文者都道府県"),
            _g("住所１") or _g("住所1") or _g("注文者住所1") or _g("住所"),
            _g("住所２") or _g("住所2") or _g("注文者住所2"),
        )

    code_s = _g("_cust_code")
    if not code_s:
        for cc in ("加盟店コード", "得意先コード", "取引先コード", "加盟店ID", "顧客ID", "コード"):
            cv = clean_code_str(_g(cc))
            if cv and cv not in ("-1", "0"):
                code_s = cv
                break

    rk_s = _g("加盟店ランク") or _g("ランク")
    extras = []
    if short_addr:
        extras.append(short_addr)
    if code_s:
        extras.append(f"コード:{code_s}")
    if rk_s and rk_s not in ("-", "—", "なし", "無し", "未設定", "登録なし", "登録無し"):
        extras.append(f"ランク:{rk_s}")

    return f"{head_lbl}（{' ／ '.join(extras)}）" if extras else head_lbl


_COMP_HINT_STOP = frozenset({
    "見積", "お見積", "お見積り", "見積り", "見積書", "在庫", "在庫確認", "価格", "価格変更",
    "単価", "単価変更", "注文", "発注", "お願い", "お願いします", "お願い致します", "ください",
    "いつも", "お世話", "お世話になっております", "お疲れ様", "お疲れ様です", "以下", "下記",
    "よろしく", "よろしくお願い", "ご確認", "確認", "至急", "急ぎ", "納品", "納期", "出荷",
    "送料", "税抜", "税込", "合計", "明細", "担当", "営業", "変更", "追加", "新規", "更新",
    "登録", "提案", "商品", "品番", "数量", "個数", "挨拶", "連絡", "相談", "依頼",
})

# 一般組織語・拠点語・地名単体のみでの大量誤爆を防ぐガード語彙
_COMP_GENERIC_ONLY_STOP = _COMP_HINT_STOP | frozenset({
    "本社", "本店", "支店", "営業所", "出張所", "倉庫", "配送", "物流", "センター", "物流センター",
    "配送センター", "グループ", "事業部", "営業部", "購買部", "店舗", "口座", "nb口座", "pb口座",
    "商事", "産業", "工業", "販売", "物産", "商会", "商店", "電機", "化成", "製作所", "金属",
    "コーポレーション", "ジャパン", "システム", "サービス", "ホールディングス",
    "東日本", "西日本", "北海道", "東北", "関東", "中部", "関西", "近畿", "中国", "四国", "九州",
    "東京", "大阪", "名古屋", "福岡", "神戸", "千葉", "埼玉", "茨城", "滋賀", "群馬", "京都", "横浜",
})


def _is_valid_company_query_token(tok_norm):
    """短すぎる語・一般語・英数字2文字等による社名部分一致の誤爆を防ぐ判定関数"""
    if not tok_norm or len(tok_norm) < 2:
        return False
    if tok_norm in _COMP_GENERIC_ONLY_STOP:
        return False
    if re.fullmatch(r'[\d\W_]+', tok_norm):
        return False
    if len(tok_norm) == 2:
        # 2文字の場合は漢字を含む社名（例：丸藤・山善）またはカタカナ社名のみ許可し、英数字2文字・ひらがな2文字は誤爆防止で除外
        has_kanji_or_kata = any(
            (0x4E00 <= ord(ch) <= 0x9FFF) or (0x30A1 <= ord(ch) <= 0x30FA) or (0x30A1 <= ord(ch) + 0x60 <= 0x30FA and False)
            for ch in tok_norm
        )
        # _norm_comp_search_token は小文字化のみでカタカナは維持される
        if not has_kanji_or_kata:
            return False
    return True


def resolve_company_candidates_from_text(text, company_candidates, norm_comp_fn=None, cust_lookup=None):
    """
    自由文・メール冒頭から取引先マスタ候補リストと0件時の仮宛先名を返す純粋関数。
    - 法人格（株式会社/(株)/（株）/有限会社等）・全角/半角・空白・括弧内表記を吸収した正規化＋部分一致。
    - 同一会社名の複数拠点（支店・営業所・倉庫・口座区分・コード違い）を優先度打ち切りで潰さず全件返す。
    Returns:
      (matched_companies: list[str], company_hint: str)
        - 1件一致: ([社名キー], "")
        - 複数件一致: ([社名キー1, 社名キー2, ...], "")
        - 0件一致: ([], 仮社名ヒント or "")
    """
    raw = unicodedata.normalize("NFKC", str(text or "")).strip()
    if not raw:
        return [], ""

    cands = []
    seen_c = set()
    for c in (company_candidates or []):
        cs = str(c or "").strip()
        if cs and cs not in ("（手動入力）", "（すべて）", "nan", "None") and cs not in seen_c:
            seen_c.add(cs)
            cands.append(cs)

    # 品番・JAN・価格・数量・日付/電話をマスクした社名探索用テキストを作成（品番トークンの誤マッチ防止）
    def _mask_non_comp(s_in):
        t = _DATE_OR_TEL_RE.sub(" ", s_in)
        t = _JAN_13_RE.sub(" ", t)
        t = _PRICE_RE.sub(" ", t)
        t = _QTY_EXPLICIT_RE.sub(" ", t)
        # 英数字品番をマスク
        t = re.sub(r'(?<![A-Za-z0-9])[A-Za-z]{2,5}[-_]?[0-9]{1,5}[A-Za-z0-9]{0,6}(?![A-Za-z0-9])', ' ', t)
        t = re.sub(r'(?<![A-Za-z0-9])(?:[0-9]{2,4}[A-Za-z]{1,3}|[0-9]{1,6})(?![A-Za-z0-9])', ' ', t)
        return t

    raw_masked = _mask_non_comp(raw)
    raw_nosp = re.sub(r'[\s\u3000\xa0]+', '', raw).lower()
    raw_search_norm = _norm_comp_search_token(raw_masked)

    # マスタ各候補の検索用インデックス構築
    cand_meta = []
    for c in cands:
        rc = (cust_lookup or {}).get(c) if isinstance(cust_lookup, dict) else None
        raw_cn = str(rc.get("_raw_comp_name") or c).strip() if isinstance(rc, dict) else c
        ext_br = str(rc.get("_ext_branch_name") or "").strip() if isinstance(rc, dict) else ""
        c_nosp = re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", c)).lower()
        full_src = f"{raw_cn} {ext_br}" if (ext_br and ext_br not in c) else c
        c_full_norm = _norm_comp_search_token(full_src)
        c_comp_norm = _norm_comp_search_token(raw_cn)
        c_base_norm = _norm_comp_search_token(_strip_corp_base(raw_cn))
        cand_meta.append({
            "opt": c,
            "c_nosp": c_nosp,
            "full_norm": c_full_norm,
            "comp_norm": c_comp_norm,
            "base_norm": c_base_norm,
        })

    # 1) 入力文中にマスタの社名（または拠点付きフル名）が直接含まれているケース
    if cand_meta:
        exact_raw_hits = [m for m in cand_meta if m["c_nosp"] and m["c_nosp"] in raw_nosp]
        if len(exact_raw_hits) == 1:
            hit0 = exact_raw_hits[0]
            # 重要：『株式会社 丸藤』のように拠点無し本社名（full_norm == base_norm）だけが一致した場合でも、
            # 他に『株式会社 丸藤 東日本』等の別拠点が存在し、かつ入力にその別拠点名や「本社/本店」指定が無ければ全拠点を候補に出す！
            is_hq_base_only = bool(hit0["base_norm"]) and (hit0["full_norm"] == hit0["base_norm"])
            if is_hq_base_only and not any(w in raw for w in ("本社", "本店")):
                siblings = [
                    m for m in cand_meta
                    if m["base_norm"] == hit0["base_norm"] or (len(hit0["base_norm"]) >= 2 and hit0["base_norm"] in m["full_norm"])
                ]
                has_specific_branch_in_input = any(
                    m["opt"] != hit0["opt"] and m["full_norm"] and m["full_norm"] in raw_search_norm
                    for m in siblings
                )
                if len(siblings) >= 2 and not has_specific_branch_in_input:
                    return list(dict.fromkeys(m["opt"] for m in siblings)), ""
                if has_specific_branch_in_input:
                    spec_hits = [
                        m["opt"] for m in siblings
                        if m["opt"] != hit0["opt"] and m["full_norm"] and m["full_norm"] in raw_search_norm
                    ]
                    if spec_hits:
                        return list(dict.fromkeys(spec_hits)), ""
            return [hit0["opt"]], ""
        elif len(exact_raw_hits) >= 2:
            max_l = max(len(m["c_nosp"]) for m in exact_raw_hits)
            # より長い拠点指定（例：『株式会社 丸藤 東日本』が『株式会社 丸藤』を包含）が入力されていればそちらを採用
            longest_hits = [m["opt"] for m in exact_raw_hits if len(m["c_nosp"]) == max_l]
            return list(dict.fromkeys(longest_hits)), ""

        # 正規化フル名（例：『丸藤東日本』『アスクルpb口座』『和気産業福岡店』）での拠点特定チェック
        full_norm_hits = [
            m for m in cand_meta
            if m["full_norm"] and _is_valid_company_query_token(m["full_norm"]) and m["full_norm"] in raw_search_norm
        ]
        if full_norm_hits:
            max_fn_len = max(len(m["full_norm"]) for m in full_norm_hits)
            top_fn = [m for m in full_norm_hits if len(m["full_norm"]) == max_fn_len]
            # ヒットした正規化名を部分に含む別拠点（例：『丸藤』に対する『丸藤東日本』『丸藤九州営業グループ』、
            # 『アスクル』に対する『アスクルnb口座』『アスクルpb口座』）も漏れなく拾う！
            expanded = []
            has_hq_word = any(w in raw for w in ("本社", "本店"))
            for hm in top_fn:
                h_tok = hm["full_norm"]
                sibs = [
                    m["opt"] for m in cand_meta
                    if h_tok in m["full_norm"] or (hm["base_norm"] and len(hm["base_norm"]) >= 2 and hm["base_norm"] == m["base_norm"] and h_tok == hm["base_norm"])
                ]
                if len(sibs) >= 2 and not has_hq_word:
                    expanded.extend(sibs)
                else:
                    expanded.append(hm["opt"])
            expanded = list(dict.fromkeys(expanded))
            if expanded:
                return expanded, ""

    # 2) 入力テキストから社名クエリトークン（明示宛先＋各行の社名部分）を抽出して正規化＋部分一致検索
    explicit_hints = []
    # 後株・敬称パターン（「〇〇株式会社」「〇〇様」「〇〇御中」「〇〇への見積」等）
    for m_h in re.finditer(
        r'([一-龠ァ-ヶぁ-んA-Za-z0-9ー・＆&]{2,24}?)(?:株式会社|有限会社|合同会社|（株）|\(株\)|㈱|（有）|\(有\)|㈲|様|御中|殿|宛|への|に|へ|の(?:見積|お見積|価格|単価|提案))',
        raw_masked,
    ):
        raw_h = m_h.group(0).strip()
        core_h = _norm_comp_search_token(m_h.group(1))
        if _is_valid_company_query_token(core_h):
            disp_h = re.sub(r'(?:様|御中|殿|宛|への|に|へ|の(?:見積|お見積|価格|単価|提案))$', '', raw_h).strip()
            explicit_hints.append((core_h, disp_h or m_h.group(1).strip()))

    # 前株パターン（「株式会社〇〇」「(株)〇〇」）
    for m_pre_h in re.finditer(
        r'(?:株式会社|有限会社|合同会社|（株）|\(株\)|㈱|（有）|\(有\)|㈲)[\s\u3000]*([一-龠ァ-ヶぁ-んA-Za-z0-9ー・＆&]{2,24})',
        raw_masked,
    ):
        raw_h = re.sub(r'(?:様|御中|殿|宛)$', '', m_pre_h.group(0).strip()).strip()
        core_h = _norm_comp_search_token(m_pre_h.group(1))
        if _is_valid_company_query_token(core_h):
            explicit_hints.append((core_h, raw_h))

    # 冒頭行（独立社名行、または「和気産業 ABO-08 5個」のような同一行の先頭社名トークン）を抽出
    line_hints = []
    raw_lines = [ln.strip() for ln in re.split(r'[\r\n]+', raw) if ln.strip()][:3]
    for idx_ln, fl in enumerate(raw_lines):
        fl_c = re.sub(r'^(?:[・･\-*●◆■□▶▷①-⑳]+|\d+[.)．、])\s*', '', fl).strip()
        if not fl_c:
            continue
        # 品番・数量・価格より前にある社名パートを切り出す（独立行なら行全体、混在行なら最初の品番手前）
        m_first_item = _SKU_FULL_RE.search(fl_c.upper()) or _JAN_13_RE.search(fl_c)
        if m_first_item:
            if idx_ln > 0 or m_first_item.start() == 0:
                continue
            cand_part = fl_c[:m_first_item.start()].strip()
        else:
            if _PRICE_RE.search(fl_c) or _QTY_EXPLICIT_RE.search(fl_c):
                continue
            cand_part = fl_c

        if not cand_part:
            continue
        segs = [p for p in re.split(r'[\s\u3000、,／/]+', cand_part) if p]
        # 行全体（拠点込み指定、例：「丸藤 東日本」）→ 個別先頭トークンの順で評価
        eval_targets = ([cand_part] + segs) if len(segs) >= 2 else segs
        for seg in eval_targets:
            seg_clean = re.sub(r'(?:様|御中|殿|宛|見積.*|お見積.*|お願い.*)$', '', seg).strip()
            core_s = _norm_comp_search_token(seg_clean)
            if not (2 <= len(core_s) <= 22 and _is_valid_company_query_token(core_s)):
                continue
            sub_parts = [p for p in re.split(r'[\s\u3000、,／/]+', seg_clean) if p]
            if len(sub_parts) >= 2 and not any(
                _is_valid_company_query_token(_norm_comp_search_token(p)) for p in sub_parts
            ):
                continue
            line_hints.append((core_s, seg_clean))

    # 抽出したクエリトークンで全マスタ候補に対して正規化＋部分一致検索（複数拠点・口座を一切潰さない！）
    if cand_meta:
        for tok_norm, _ in (explicit_hints + line_hints):
            hits = [
                m["opt"] for m in cand_meta
                if tok_norm in m["full_norm"] or tok_norm in m["comp_norm"] or tok_norm in m["base_norm"]
            ]
            if hits:
                return list(dict.fromkeys(hits)), ""

    # 3) 0件一致：明示宛先または独立社名行ヒントがあれば未一致案内用として返却
    if explicit_hints:
        return [], explicit_hints[0][1]
    if line_hints:
        # 商品名のみ（例：『ダンボールストッカー』等）を社名と誤認しないよう1行目のみ・または品番が別行にある場合を採用
        return [], line_hints[0][1]
    return [], ""


def resolve_company_from_text(text, company_candidates, norm_comp_fn=None):
    """
    自由文・メール冒頭から取引先会社名を1社特定する純粋関数（既存互換ラッパー）。
    """
    matches, _ = resolve_company_candidates_from_text(text, company_candidates, norm_comp_fn=norm_comp_fn)
    return matches[0] if matches else ""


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
        j_raw = re.sub(r'\.0+$', '', str(jv or "").strip())
        j_s = re.sub(r'\D+', '', j_raw)
        if sk_s and sk_s not in ex and len(j_s) in (8, 12, 13):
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
    cust_lookup=None,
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
        return {"company": "", "company_matches": [], "company_hint": "", "items": [], "variant_choices": [], "unresolved_lines": []}

    company_matches, company_hint = resolve_company_candidates_from_text(
        text, company_candidates or [], norm_comp_fn=norm_comp_fn, cust_lookup=cust_lookup
    )
    company = company_matches[0] if len(company_matches) == 1 else ""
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

        # JANコード（13桁 / 8桁 / ハイフン付きを完全一致）
        for m in _JAN_13_RE.finditer(ln_clean):
            j_dig = re.sub(r'\D+', '', m.group(1))
            sk_j = jan_to_sku.get(j_dig, "")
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
        # JAN末尾6～12桁の部分検索（例：942107）
        if not found_spans and jan_to_sku:
            _mask_fn_j = lambda m: " " * len(m.group(0))
            _ln_j_clean = _DATE_OR_TEL_RE.sub(_mask_fn_j, ln_clean)
            _ln_j_clean = _PRICE_RE.sub(_mask_fn_j, _ln_j_clean)
            _ln_j_clean = _QTY_EXPLICIT_RE.sub(_mask_fn_j, _ln_j_clean)
            for m in _JAN_TAIL_RE.finditer(_ln_j_clean):
                tok_j = m.group(1)
                hits_j = list(dict.fromkeys(sk_v for j_k, sk_v in jan_to_sku.items() if j_k.endswith(tok_j)))
                if len(hits_j) == 1:
                    found_spans.append((m.start(), m.end(), hits_j[0], "JAN部分一致", []))
                elif 2 <= len(hits_j) <= 12:
                    found_spans.append((m.start(), m.end(), tok_j, "カラー選択", hits_j))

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
            for _c_rm in ([company] if company else (company_matches[:3] + ([company_hint] if company_hint else []))):
                if not _c_rm:
                    continue
                rem = rem.replace(_c_rm, " ")
                c_core = _strip_corp_base(_c_rm)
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

    return {
        "company": company,
        "company_matches": company_matches,
        "company_hint": company_hint,
        "items": merged,
        "variant_choices": variant_choices,
        "unresolved_lines": unresolved_lines,
    }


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
    jan_master_dict=None,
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

        _jm_g = jan_master_dict or {}
        _jan_g = re.sub(r"\.0+$", "", str(_jm_g.get(sk) or _jm_g.get(str(sk).upper()) or "").strip()) or "-"
        guides.append({
            "商品コード": sk,
            "JANコード": _jan_g,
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
    jan_master_dict=None,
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

        _jm_b = jan_master_dict or {}
        jan_v = re.sub(r"\.0+$", "", str(_jm_b.get(sk) or _jm_b.get(str(sk).upper()) or "").strip())
        preview_rows.append({
            "安全チェック": warn_str,
            "自動判定": reg_type,
            "商品コード": sk,
            "商品名": pname,
            "JANコード": jan_v or "-",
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
            "JANコード": jan_v,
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


def evaluate_quote_stock_shortage(
    quote_ctx,
    *,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    b2b_rt_summary=None,
    freshness_info=None,
):
    """
    🧮 見積シミュレーターの現在明細と既存在庫データ（ロジザード・弥生確保・B2B・発注表）を
    Python側で厳密に突合する純粋関数（AIの推測を一切使わない確定計算）。
    - 同一商品コードが明細に複数行ある場合は、品番単位で合計数量を合算して過不足判定する。
    - 在庫データ（ロジザード・発注マスタ・弥生確保）に存在しない品番は
      「🔴 不足」ではなく「🟡 要確認（在庫データなし）」として区別する。
    """
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hacchu = hacchu_master_map or {}
    titles = jan_title_dict or {}
    fresh = freshness_info or {}

    raw_items = (quote_ctx or {}).get("items") or []
    agg_order = []
    agg_map = {}
    total_lines = 0

    for it in raw_items:
        sk = clean_code_str(it.get("商品コード", it.get("sku", "")))
        if not sk or sk in ("nan", "None"):
            continue
        qty_v = max(1, int(clean_num(it.get("数量", it.get("qty", 1)))))
        nm_v = str(it.get("商品名", "") or "").strip()
        total_lines += 1
        if sk not in agg_map:
            agg_order.append(sk)
            agg_map[sk] = {"sku": sk, "qty": qty_v, "line_count": 1, "name": nm_v}
        else:
            agg_map[sk]["qty"] += qty_v
            agg_map[sk]["line_count"] += 1
            if not agg_map[sk]["name"] and nm_v:
                agg_map[sk]["name"] = nm_v

    cols_out = [
        "No.", "過不足判定", "商品コード", "商品名", "明細行数", "見積数量",
        "現在庫(即納)", "過不足数", "青山出荷可能", "名古屋出荷可能",
        "未検品", "弥生確保", "B2B差引", "入荷予定", "次回入荷日", "備考",
    ]

    rows_df = []
    rows_meta = []
    notice_lines = []
    ok_cnt = 0
    check_cnt = 0
    no_data_cnt = 0
    shortage_cnt = 0
    merged_skus = []

    for idx_i, sk in enumerate(agg_order, 1):
        rec = agg_map[sk]
        req_qty = int(rec["qty"])
        line_cnt = int(rec["line_count"])
        if line_cnt >= 2:
            merged_skus.append(f"{sk}（{line_cnt}行合算→計{req_qty:,}個）")

        in_stock_master = (sk in logi) or (sk in hacchu) or (sk in yayoi)
        if not in_stock_master:
            no_data_cnt += 1
            check_cnt += 1
            pname = str(titles.get(sk) or rec["name"] or sk)
            judge_lbl = "🟡 要確認（在庫データなし）"
            memo_s = "在庫マスタ未登録のため出荷可否要確認"
            rows_df.append({
                "No.": idx_i,
                "過不足判定": judge_lbl,
                "商品コード": sk,
                "商品名": pname,
                "明細行数": line_cnt,
                "見積数量": req_qty,
                "現在庫(即納)": "データなし",
                "過不足数": "要確認",
                "青山出荷可能": "-",
                "名古屋出荷可能": "-",
                "未検品": "-",
                "弥生確保": "-",
                "B2B差引": "-",
                "入荷予定": "-",
                "次回入荷日": "-",
                "備考": memo_s,
            })
            rows_meta.append({
                "sku": sk,
                "name": pname,
                "line_count": line_cnt,
                "req_qty": req_qty,
                "imm_free": None,
                "diff_qty": None,
                "judge_group": "check",
                "status_code": "NO_DATA",
                "judge_label": judge_lbl,
                "incoming_qty": 0,
                "incoming_date": "",
                "uninspected_qty": 0,
            })
            notice_lines.append(f"・{sk} {pname}（{req_qty:,}個）：在庫・納期確認のうえ改めてご案内いたします")
            continue

        info = compute_pseudo_rt_sku_stock(
            sk,
            req_qty=req_qty,
            logi_inv_map=logi,
            yayoi_kakuho_map=yayoi,
            hacchu_master_map=hacchu,
            jan_title_dict={**titles, **({sk: rec["name"]} if rec["name"] and sk not in titles else {})},
            b2b_rt_summary=b2b_rt_summary,
            freshness_info=fresh,
        )
        imm_free = int(info["rt_imm_free"])
        diff_qty = imm_free - req_qty
        ao_q = int(info["aoyama_avail"])
        ng_q = int(info["nagoya_avail"])
        uninsp_q = int(info["uninspected_qty"])
        y_res = int(info["yayoi_res"])
        b2b_d = int(info["b2b_net_deduct"])
        inc_q = int(info["incoming_qty"])
        inc_date = str(info["incoming_date"] or "").strip()
        pname = str(info["name"] or rec["name"] or sk)
        st_cd = info["status_code"]

        if st_cd == "OK":
            ok_cnt += 1
            judge_group = "ok"
            judge_lbl = "🟢 充足"
            notice_s = f"即納可能（ご希望 {req_qty:,}個）"
        elif st_cd == "WARN_STALE":
            check_cnt += 1
            judge_group = "check"
            judge_lbl = "🟡 要確認（鮮度C）"
            notice_s = f"在庫確認のうえご案内いたします（現在目安 {max(0, imm_free):,}個）"
        elif st_cd == "UNINSPECTED":
            check_cnt += 1
            judge_group = "check"
            judge_lbl = "🟡 要確認（未検品込で充足）"
            notice_s = f"在庫ございますが検品確認後の出荷となります（即納可能 {max(0, imm_free):,}個）"
        elif st_cd == "INCOMING":
            shortage_cnt += 1
            judge_group = "shortage"
            judge_lbl = "🔴 不足（入荷待ち・分納可）"
            eta_s = f"（次回入荷予定：{inc_date}）" if inc_date else "（次回入荷予定あり）"
            notice_s = f"即納分 {max(0, imm_free):,}個、残数は次回入荷後のお届けとなります{eta_s}"
        else:
            shortage_cnt += 1
            judge_group = "shortage"
            judge_lbl = "🔴 不足"
            eta_s = f"・次回入荷予定：{inc_date}" if inc_date else ""
            notice_s = f"現在在庫不足のため納期調整が必要です（ご案内可能数：{max(0, imm_free):,}個{eta_s}）"

        memo_parts = []
        if line_cnt >= 2:
            memo_parts.append(f"{line_cnt}行合算")
        if info.get("is_discontinued"):
            memo_parts.append("処分品")
        elif info.get("decision_memo"):
            memo_parts.append(str(info["decision_memo"])[:20])

        rows_df.append({
            "No.": idx_i,
            "過不足判定": judge_lbl,
            "商品コード": sk,
            "商品名": pname,
            "明細行数": line_cnt,
            "見積数量": req_qty,
            "現在庫(即納)": imm_free,
            "過不足数": diff_qty,
            "青山出荷可能": ao_q,
            "名古屋出荷可能": ng_q,
            "未検品": uninsp_q,
            "弥生確保": y_res,
            "B2B差引": b2b_d,
            "入荷予定": inc_q,
            "次回入荷日": inc_date or "-",
            "備考": " / ".join(memo_parts) if memo_parts else "-",
        })
        rows_meta.append({
            "sku": sk,
            "name": pname,
            "line_count": line_cnt,
            "req_qty": req_qty,
            "imm_free": imm_free,
            "diff_qty": diff_qty,
            "judge_group": judge_group,
            "status_code": st_cd,
            "judge_label": judge_lbl,
            "incoming_qty": inc_q,
            "incoming_date": inc_date,
            "uninspected_qty": uninsp_q,
        })
        notice_lines.append(f"・{sk} {pname}（{req_qty:,}個）：{notice_s}")

    df_out = pd.DataFrame(rows_df) if rows_df else pd.DataFrame(columns=cols_out)
    customer_notice_text = "\n".join(notice_lines) if notice_lines else ""
    return {
        "df": df_out,
        "rows": rows_meta,
        "merged_skus": merged_skus,
        "summary": {
            "total_skus": len(agg_order),
            "total_lines": total_lines,
            "ok_count": ok_cnt,
            "check_count": check_cnt,
            "no_data_count": no_data_cnt,
            "shortage_count": shortage_cnt,
            "freshness_grade": str(fresh.get("grade", "") or ""),
            "freshness_line": str(fresh.get("summary_line", "") or ""),
        },
        "customer_notice_text": customer_notice_text,
    }


def build_quote_copilot_response(
    action_type,
    quote_ctx,
    *,
    stock_eval=None,
    unregistered_price=99999,
    target_margin_pct=35.0,
):
    """
    🧮 見積シミュレーター連動・4つの定型チャットアクション結果を構築する純粋関数。
    action_type:
      - "stock_check"    : 📦 在庫・欠品チェック（Python確定突合結果）
      - "quote_mail"     : ✉️ 見積案内メール作成（原価・粗利完全非表示＋在庫突合反映）
      - "margin_improve" : 💰 粗利アップ改善案（¥99,999・原価未登録は警告抽出し試算集計から除外）
      - "sales_talk"     : 🗣️ 商談トーク・想定Q&A
    """
    ctx = quote_ctx or {}
    items = [it for it in (ctx.get("items") or []) if clean_code_str(it.get("商品コード", ""))]
    if not items:
        return {
            "is_empty": True,
            "title": "見積明細未入力",
            "summary_md": "先に見積明細を入力してください（「🧮 簡易見積＆利益シミュレーター」で明細を入力すると自動連携されます）。",
            "kpis": [],
            "insights": ["先に見積明細を入力してください。"],
            "tabs": [],
            "df": pd.DataFrame(),
            "draft_text": "",
            "notebook_md": "",
            "top_customers": [],
            "top_skus": [],
        }

    cust_comp = str(ctx.get("cust_comp", "") or "").strip()
    cust_disp = cust_comp or "貴社（宛先未指定）"
    cust_person = str(ctx.get("cust_person", "") or "").strip()
    q_no = str(ctx.get("q_no", "") or "").strip()
    q_date = str(ctx.get("q_date", "") or "").strip()
    q_exp_date = str(ctx.get("q_exp_date", "") or "").strip()
    q_payment = str(ctx.get("q_payment", "") or "").strip()
    shipping_fee = int(clean_num(ctx.get("shipping_fee", 0)))
    staff_name = str(ctx.get("staff", "") or "").strip()

    totals = ctx.get("totals") or {}
    tot_qty = int(clean_num(totals.get("tot_qty", sum(max(1, int(clean_num(x.get("数量", 1)))) for x in items))))
    tot_sales = int(clean_num(totals.get("tot_sales", sum(int(clean_num(x.get("合計金額", 0))) for x in items))))
    tot_profit = int(clean_num(totals.get("tot_profit", sum(int(clean_num(x.get("粗利額", 0))) for x in items))))
    tot_margin = float(totals.get("tot_margin", (tot_profit / tot_sales * 100.0) if tot_sales > 0 else 0.0))
    tax_amt = int(clean_num(totals.get("tax", int(round((tot_sales + shipping_fee) * 0.10)))))
    grand_total = int(clean_num(totals.get("grand_total", tot_sales + shipping_fee + tax_amt)))

    se = stock_eval or {"df": pd.DataFrame(), "rows": [], "merged_skus": [], "summary": {}, "customer_notice_text": ""}
    se_sum = se.get("summary") or {}
    se_rows = se.get("rows") or []
    se_df = se.get("df") if isinstance(se.get("df"), pd.DataFrame) else pd.DataFrame()
    top_skus = list(dict.fromkeys(clean_code_str(x.get("商品コード", "")) for x in items))[:10]
    top_custs = [cust_comp] if cust_comp else []

    if action_type == "stock_check":
        n_sku = int(se_sum.get("total_skus", len(se_rows)))
        n_ok = int(se_sum.get("ok_count", 0))
        n_chk = int(se_sum.get("check_count", 0))
        n_nod = int(se_sum.get("no_data_count", 0))
        n_sht = int(se_sum.get("shortage_count", 0))

        insights = [
            f"**見積明細の在庫突合結果（{cust_disp} ／ 全 {n_sku}品番・合計 {tot_qty:,}個）**：🟢 充足 **{n_ok}品番** ／ 🟡 要確認 **{n_chk}品番**（うち在庫データなし {n_nod}品番） ／ 🔴 不足 **{n_sht}品番**。",
        ]
        if se.get("merged_skus"):
            insights.append("**同一品番の数量合算を適用**：" + " ／ ".join(se["merged_skus"][:6]))
        if n_sht > 0:
            sh_list = [f"`{r['sku']}`（見積{r['req_qty']:,}個 / 即納{r['imm_free']:,}個 / 差{r['diff_qty']:+,}個）" for r in se_rows if r["judge_group"] == "shortage"][:5]
            insights.append("**🔴 不足品番の要対応**：" + "、".join(sh_list))
        if n_nod > 0:
            nd_list = [f"`{r['sku']}`" for r in se_rows if r["status_code"] == "NO_DATA"][:5]
            insights.append(f"**🟡 在庫データなし（マスタ未登録）**：{', '.join(nd_list)} は欠品断定せず要確認扱いとしています。")
        if se_sum.get("freshness_line"):
            insights.append(f"**データ鮮度**：{se_sum['freshness_line']}")

        draft_lines = [
            f"{cust_comp + ' ' if cust_comp else ''}{cust_person or 'ご担当者様'}",
            "",
            "お世話になっております。スマイルキッズ株式会社でございます。",
            "ご依頼いただきましたお見積り商品の現在の在庫状況を確認いたしました。",
            "",
            se.get("customer_notice_text") or "（該当品番なし）",
            "",
            "※在庫数は日々変動いたしますため、ご注文確定時点での確保となります。",
            "ご確認のほどよろしくお願い申し上げます。",
        ]
        draft_txt = "\n".join(draft_lines)
        kpis = [
            {"label": "突合対象品番数", "value": f"{n_sku:,} 品番", "sub": f"見積明細 {se_sum.get('total_lines', len(items))}行 / 計{tot_qty:,}個"},
            {"label": "🟢 即納充足", "value": f"{n_ok:,} 品番", "sub": "希望数量を出荷可能"},
            {"label": "🟡 要確認", "value": f"{n_chk:,} 品番", "sub": f"未登録{n_nod} / 検品・鮮度確認"},
            {"label": "🔴 在庫不足", "value": f"{n_sht:,} 品番", "sub": "分納・納期調整が必要"},
        ]
        return {
            "is_empty": False,
            "title": f"見積在庫チェック_{cust_comp or '作成中'}",
            "pptx_title": f"{cust_disp} お見積り 在庫・欠品チェック結果",
            "period_label": "見積シミュレーター連動",
            "sort_by": "qty",
            "kpis": kpis,
            "insights": insights,
            "tabs": [(f"📦 見積明細×現在庫 過不足判定表（{n_sku}品番）", se_df)],
            "df": se_df,
            "draft_text": draft_txt,
            "draft_label": "✉️ お客様への在庫・納期回答文（社外秘マスク済み・コピー用）",
            "summary_md": f"### 📦 【{cust_disp}】見積明細 在庫・欠品チェック（Python確定突合）",
            "summary_rows": [("得意先", cust_disp), ("対象品番数", n_sku), ("充足", n_ok), ("要確認", n_chk), ("不足", n_sht)],
            "notebook_md": f"# 見積在庫チェック：{cust_disp}\n\n{draft_txt}",
            "top_customers": top_custs,
            "top_skus": top_skus,
        }

    if action_type == "quote_mail":
        unreg_in_mail = [
            clean_code_str(it.get("商品コード", ""))
            for it in items
            if str(it.get("適用ランク", "")).strip() == "登録無し"
            or int(clean_num(it.get("見積単価", 0))) == int(unregistered_price)
            or int(clean_num(it.get("見積単価", 0))) <= 0
        ]
        ext_rows = []
        mail_item_lines = []
        for idx_m, it in enumerate(items, 1):
            sk = clean_code_str(it.get("商品コード", ""))
            nm = str(it.get("商品名", "") or sk)
            qv = max(1, int(clean_num(it.get("数量", 1))))
            pv = int(clean_num(it.get("見積単価", 0)))
            is_unreg = (str(it.get("適用ランク", "")).strip() == "登録無し" or pv == int(unregistered_price) or pv <= 0)
            p_disp = "別途お見積り（確認中）" if is_unreg else f"¥{pv:,}"
            sub_disp = "要確認" if is_unreg else f"¥{qv * pv:,}"
            _jan_m_raw = it.get("JANコード") or it.get("jan") or (ctx.get("jan_master_dict") or {}).get(sk) or (locals().get("jan_master_dict") or {}).get(sk) or ""
            _jan_m = re.sub(r"\.0+$", "", str(_jan_m_raw or "").strip())
            _jan_txt = f"（JAN：{_jan_m}）" if _jan_m else ""
            ext_rows.append({
                "No.": idx_m,
                "商品コード": sk,
                "商品名": nm,
                "JANコード": _jan_m or "-",
                "数量": qv,
                "ご提示単価(税抜)": p_disp,
                "小計(税抜)": sub_disp,
            })
            mail_item_lines.append(f"  {idx_m}. {sk} {nm}{_jan_txt}　数量：{qv:,}個 ／ 単価：{p_disp} ／ 小計：{sub_disp}")

        n_ok = int(se_sum.get("ok_count", 0))
        n_sht = int(se_sum.get("shortage_count", 0))
        n_chk = int(se_sum.get("check_count", 0))
        if se_rows:
            if n_sht == 0 and n_chk == 0:
                stock_summary_mail = "■ 在庫・納期状況\n  記載の全品目につきまして、現在即納可能な在庫がございます。"
            else:
                stock_summary_mail = "■ 在庫・納期状況（作成時点の確認結果）\n" + (se.get("customer_notice_text") or "")
        else:
            stock_summary_mail = "■ 在庫・納期状況\n  在庫状況はご注文確定時点での確保となります。"

        subj = f"【お見積書のご送付】{cust_comp + '様 ' if cust_comp else ''}{'見積番号:' + q_no if q_no else 'お見積りのご案内'}（スマイルキッズ株式会社）"
        head_to = f"{cust_comp}\n{cust_person or 'ご担当者様'}" if cust_comp else (cust_person or "ご担当者様")
        meta_lines = []
        if q_no:
            meta_lines.append(f"・見積番号　：{q_no}")
        if q_date:
            meta_lines.append(f"・お見積日　：{q_date}")
        if q_exp_date:
            meta_lines.append(f"・有効期限　：{q_exp_date}")
        if q_payment:
            meta_lines.append(f"・お支払条件：{q_payment}")
        if not unreg_in_mail:
            ship_txt = f"（うち送料税抜 ¥{shipping_fee:,}）" if shipping_fee > 0 else "（送料別途なし）"
            meta_lines.append(f"・お見積金額：¥{grand_total:,}（税込）{ship_txt} ／ 税抜商品計 ¥{tot_sales:,}")
        else:
            meta_lines.append("・お見積金額：単価確認中品目の確定後に最終金額をご案内いたします")

        mail_body = "\n".join([
            f"件名：{subj}",
            "-" * 56,
            head_to,
            "",
            "いつも大変お世話になっております。",
            f"スマイルキッズ株式会社{('の' + staff_name) if staff_name else ''}でございます。",
            "",
            "ご依頼いただきましたお見積書を作成いたしましたので、ご案内申し上げます。",
            "詳細は添付のお見積書PDF/Excelもあわせてご確認ください。",
            "",
            "■ お見積り概要",
            *meta_lines,
            "",
            "■ ご提案明細（すべて税抜）",
            *mail_item_lines,
            "",
            stock_summary_mail,
            "",
            "※在庫は日々変動いたしますため、ご注文確定時点での確保となります。",
            "ご不明点や数量・納期のご相談がございましたら、お気軽にお申し付けください。",
            "ご検討のほど、何卒よろしくお願い申し上げます。",
        ])

        insights = [
            f"**送信準備完了（{cust_disp}）**：見積明細 {len(items)}品目（数量計 {tot_qty:,}個）とPython突合済みの在庫・納期案内をメール文面へ自動反映しました。",
            "**社外秘保護**：自社原価・粗利・最低下代・弥生確保の社内情報はメール文面およびプレビュー表から完全除外しています。",
        ]
        if unreg_in_mail:
            insights.append(f"**⚠️ 単価未登録（¥99,999）が {len(unreg_in_mail)} 品目あります**：`{', '.join(unreg_in_mail[:5])}` — 送信前に見積画面で単価確定してください（メール内では安全のため「別途お見積り」に置換済み）。")

        ext_df = pd.DataFrame(ext_rows)
        kpis = [
            {"label": "提出先", "value": (cust_comp[:10] if cust_comp else "未指定"), "sub": cust_person or "ご担当者様"},
            {"label": "見積品目・数量", "value": f"{len(items)} 品目", "sub": f"合計 {tot_qty:,}個"},
            {"label": "税込見積合計", "value": f"¥{grand_total:,}" if not unreg_in_mail else "単価確認中", "sub": f"税抜商品計 ¥{tot_sales:,}"},
            {"label": "在庫突合ステータス", "value": f"充足{n_ok} / 不足{n_sht}", "sub": f"要確認 {n_chk}品番"},
        ]
        tabs_out = [(f"✉️ 見積明細プレビュー・社外用（{len(ext_df)}品目）", ext_df)]
        if not se_df.empty:
            tabs_out.append((f"📦 根拠：在庫突合結果（{len(se_df)}品番）", se_df))
        return {
            "is_empty": False,
            "title": f"見積案内メール_{cust_comp or '作成中'}",
            "pptx_title": f"{cust_disp} お見積りご案内",
            "period_label": "見積シミュレーター連動",
            "sort_by": "sales",
            "kpis": kpis,
            "insights": insights,
            "tabs": tabs_out,
            "df": ext_df,
            "draft_text": mail_body,
            "draft_label": "✉️ そのまま送れる見積案内メール（社外秘カット済・在庫状況反映）",
            "summary_md": f"### ✉️ 【{cust_disp}】見積案内メール作成",
            "summary_rows": [("提出先", cust_disp), ("品目数", len(items)), ("数量計", tot_qty), ("税込合計", grand_total)],
            "notebook_md": f"# 見積案内メール：{cust_disp}\n\n{mail_body}",
            "top_customers": top_custs,
            "top_skus": top_skus,
        }

    if action_type == "margin_improve":
        valid_rows = []
        excluded_rows = []
        v_sales = 0
        v_cost_tot = 0
        v_profit = 0
        v_add_5 = 0
        v_add_10 = 0
        v_add_tgt = 0
        tgt_r = max(5.0, min(80.0, float(target_margin_pct))) / 100.0

        for idx_g, it in enumerate(items, 1):
            sk = clean_code_str(it.get("商品コード", ""))
            nm = str(it.get("商品名", "") or sk)
            qv = max(1, int(clean_num(it.get("数量", 1))))
            pv = int(clean_num(it.get("見積単価", 0)))
            cv = int(clean_num(it.get("単価原価", 0)))
            min_v = int(clean_num(it.get("最低下代", 0)))
            rk = str(it.get("適用ランク", "") or "")

            excl_reasons = []
            if rk == "登録無し" or pv == int(unregistered_price) or pv <= 0:
                excl_reasons.append("価格未登録(¥99,999等)")
            if cv <= 0:
                excl_reasons.append("原価未登録(¥0)")

            if excl_reasons:
                excluded_rows.append({
                    "No.": idx_g,
                    "商品コード": sk,
                    "商品名": nm,
                    "数量": qv,
                    "見積単価": pv,
                    "単価原価": cv,
                    "適用ランク": rk or "-",
                    "除外・警告理由": " ／ ".join(excl_reasons),
                })
                continue

            line_sales = qv * pv
            line_cost = qv * cv
            line_prof = line_sales - line_cost
            mgn_pct = (line_prof / line_sales * 100.0) if line_sales > 0 else 0.0

            p_plus5 = int(math.ceil(pv * 1.05))
            p_plus10 = int(math.ceil(pv * 1.10))
            p_tgt_raw = int(math.ceil(cv / max(0.05, 1.0 - tgt_r)))
            p_tgt = max(pv, p_tgt_raw)

            add5 = (p_plus5 - pv) * qv
            add10 = (p_plus10 - pv) * qv
            add_tgt = (p_tgt - pv) * qv

            v_sales += line_sales
            v_cost_tot += line_cost
            v_profit += line_prof
            v_add_5 += add5
            v_add_10 += add10
            v_add_tgt += add_tgt

            if pv < cv:
                prio = "🚨 原価割れ（最優先修正）"
                prio_ord = 0
            elif min_v > 0 and pv < min_v:
                prio = "⚠️ 最低下代割れ"
                prio_ord = 1
            elif mgn_pct < 30.0:
                prio = "⚠️ 低粗利（30%未満）"
                prio_ord = 2
            elif mgn_pct < float(target_margin_pct):
                prio = f"🟡 改善余地（{target_margin_pct:g}%未満）"
                prio_ord = 3
            else:
                prio = "✅ 良好"
                prio_ord = 4

            valid_rows.append({
                "_ord": prio_ord,
                "優先度": prio,
                "商品コード": sk,
                "商品名": nm,
                "数量": qv,
                "単価原価": cv,
                "最低下代": min_v,
                "現行単価": pv,
                "現行粗利額": line_prof,
                "現行粗利率": f"{mgn_pct:.1f}%",
                "+5%改定単価": p_plus5,
                "+5%増益額": add5,
                "+10%改定単価": p_plus10,
                "+10%増益額": add10,
                f"目標{target_margin_pct:g}%単価": p_tgt,
                f"目標{target_margin_pct:g}%増益額": add_tgt,
            })

        valid_rows.sort(key=lambda r: (r["_ord"], -r[f"目標{target_margin_pct:g}%増益額"], -r["+10%増益額"]))
        valid_df = pd.DataFrame([{k: v for k, v in r.items() if k != "_ord"} for r in valid_rows]) if valid_rows else pd.DataFrame()
        excl_df = pd.DataFrame(excluded_rows) if excluded_rows else pd.DataFrame()

        v_mgn_pct = (v_profit / v_sales * 100.0) if v_sales > 0 else 0.0
        new_mgn_5 = ((v_profit + v_add_5) / (v_sales + v_add_5) * 100.0) if (v_sales + v_add_5) > 0 else 0.0
        new_mgn_tgt = ((v_profit + v_add_tgt) / (v_sales + v_add_tgt) * 100.0) if (v_sales + v_add_tgt) > 0 else 0.0

        insights = []
        if valid_rows:
            insights.append(
                f"**有効 {len(valid_rows)} 品目の現行粗利**：売上 **¥{v_sales:,}** ／ 粗利額 **¥{v_profit:,}**（粗利率 **{v_mgn_pct:.1f}%**）。"
            )
            insights.append(
                f"**改善インパクト試算**：全体+5%改定で **+¥{v_add_5:,}**（粗利率 {new_mgn_5:.1f}%）、低粗利品のみ目標{target_margin_pct:g}%へ引き上げると **+¥{v_add_tgt:,}**（粗利率 {new_mgn_tgt:.1f}%）改善します。"
            )
            low_hits = [r for r in valid_rows if r["_ord"] <= 3]
            if low_hits:
                top_fix = low_hits[0]
                insights.append(
                    f"**最優先の見直し品番**：`{top_fix['商品コード']}` {top_fix['商品名']}（{top_fix['優先度']} ／ 現行 ¥{top_fix['現行単価']:,} [{top_fix['現行粗利率']}] → 目標単価 ¥{top_fix[f'目標{target_margin_pct:g}%単価']:,} で **+¥{top_fix[f'目標{target_margin_pct:g}%増益額']:,}**）。"
                )
        else:
            insights.append("**有効な試算対象行がありません**：すべての明細が価格未登録（¥99,999）または原価未登録のため、単価・原価を確定してから再実行してください。")

        if excluded_rows:
            ex_skus = ", ".join(f"`{r['商品コード']}`({r['除外・警告理由']})" for r in excluded_rows[:6])
            insights.append(
                f"**⚠️ 試算除外・要確認（{len(excluded_rows)}行）**：{ex_skus} — 異常値防止のため粗利集計・改善試算から自動除外しています。"
            )

        memo_lines = [
            f"【粗利改善アクションメモ：{cust_disp}】",
            f"・試算対象：{len(valid_rows)}行（除外：{len(excluded_rows)}行）",
            f"・現行粗利：¥{v_profit:,}（粗利率 {v_mgn_pct:.1f}%）",
            f"・案A（全体+5%）：粗利 +¥{v_add_5:,}（改定後粗利率 {new_mgn_5:.1f}%）",
            f"・案B（全体+10%）：粗利 +¥{v_add_10:,}",
            f"・案C（目標{target_margin_pct:g}%未満のみ調整）：粗利 +¥{v_add_tgt:,}（改定後粗利率 {new_mgn_tgt:.1f}%）",
        ]
        if excluded_rows:
            memo_lines.append("")
            memo_lines.append("⚠️ 要確認（集計除外）：")
            for er in excluded_rows:
                memo_lines.append(f"  - {er['商品コード']} {er['商品名']}：{er['除外・警告理由']}")

        kpis = [
            {"label": "試算対象の現行粗利", "value": f"¥{v_profit:,}", "sub": f"粗利率 {v_mgn_pct:.1f}%（有効{len(valid_rows)}行）"},
            {"label": "全体 +5% 改善増益", "value": f"+¥{v_add_5:,}", "sub": f"改定後粗利率 {new_mgn_5:.1f}%"},
            {"label": f"目標{target_margin_pct:g}%調整 増益", "value": f"+¥{v_add_tgt:,}", "sub": f"改定後粗利率 {new_mgn_tgt:.1f}%"},
            {"label": "⚠️ 警告・集計除外", "value": f"{len(excluded_rows):,} 行", "sub": "¥99,999 / 原価未登録を除外"},
        ]
        tabs_m = []
        if not valid_df.empty:
            tabs_m.append((f"💰 粗利改善シミュレーション（有効{len(valid_df)}行）", valid_df))
        if not excl_df.empty:
            tabs_m.append((f"⚠️ 試算除外・要確認（価格/原価未登録 {len(excl_df)}行）", excl_df))

        return {
            "is_empty": False,
            "title": f"粗利アップ改善案_{cust_comp or '作成中'}",
            "pptx_title": f"{cust_disp} 見積粗利アップ改善シミュレーション",
            "period_label": "見積シミュレーター連動",
            "sort_by": "profit",
            "kpis": kpis,
            "insights": insights,
            "tabs": tabs_m,
            "df": valid_df if not valid_df.empty else excl_df,
            "draft_text": "\n".join(memo_lines),
            "draft_label": "📝 社内確認用・粗利改善サマリーメモ",
            "summary_md": f"### 💰 【{cust_disp}】見積粗利アップ改善案（異常値除外済）",
            "summary_rows": [("提出先", cust_disp), ("有効試算行数", len(valid_rows)), ("集計除外行数", len(excluded_rows)), ("現行粗利", v_profit), ("+5%増益", v_add_5)],
            "notebook_md": f"# 粗利アップ改善案：{cust_disp}\n\n" + "\n".join(memo_lines),
            "top_customers": top_custs,
            "top_skus": top_skus,
            "excluded_warning_rows": excluded_rows,
            "valid_summary": {
                "valid_count": len(valid_rows),
                "excluded_count": len(excluded_rows),
                "sales": v_sales,
                "cost": v_cost_tot,
                "profit": v_profit,
                "margin_pct": round(v_mgn_pct, 2),
                "add_5": v_add_5,
                "add_10": v_add_10,
                "add_target": v_add_tgt,
            },
        }

    # 4) 🗣️ 商談トーク・想定Q&A
    n_ok = int(se_sum.get("ok_count", 0))
    n_sht = int(se_sum.get("shortage_count", 0))
    n_chk = int(se_sum.get("check_count", 0))
    main_items = sorted(items, key=lambda x: int(clean_num(x.get("合計金額", 0))), reverse=True)[:3]
    main_str = "・".join(f"{clean_code_str(x.get('商品コード', ''))}（{str(x.get('商品名', ''))[:16]} / {int(clean_num(x.get('数量', 1))):,}個）" for x in main_items)

    ok_skus = [r["sku"] for r in se_rows if r["judge_group"] == "ok"]
    sht_rows = [r for r in se_rows if r["judge_group"] == "shortage"]
    chk_rows = [r for r in se_rows if r["judge_group"] == "check"]

    if n_sht == 0 and n_chk == 0 and se_rows:
        stock_pitch = f"今回ご提示の全 {len(se_rows)} 品番は現在すべて即納在庫を確保できておりますので、ご発注確定後スピーディな出荷が可能です。"
    elif ok_skus:
        stock_pitch = (
            f"主力品を含む {len(ok_skus)} 品番（{', '.join(ok_skus[:4])}等）は即納可能です。"
            + (f"一部不足・確認品（{len(sht_rows) + len(chk_rows)}品番）は分納や次回入荷枠の優先確保で調整いたします。" if (sht_rows or chk_rows) else "")
        )
    else:
        stock_pitch = "各品目の最新在庫・次回入荷予定を確認のうえ、最短納期をご案内いたします。"

    qa_lines = [
        f"【🗣️ 商談トーク台本 ＆ 想定Q&A：{cust_disp} 様】",
        f"対象見積：{len(items)}品目 ／ 数量計 {tot_qty:,}個 ／ 税抜商品計 ¥{tot_sales:,}（税込 ¥{grand_total:,}）",
        "",
        "■ 1. 商談冒頭の提案トーク（30秒）",
        f"「{cust_comp or '貴社'}様のご要望に合わせ、{main_str} を中心に全{len(items)}品目（計{tot_qty:,}個）でお見積りを作成いたしました。",
        f" {stock_pitch}」",
        "",
        "■ 2. バイヤーからの想定Q&A（切り返し例）",
        "Q1. もう少し単価を下げてもらえないか？",
        "A1. 今回は貴社向けの登録基準単価（ロット／ランク条件）ベースでギリギリの価格をご提示しております。",
        "    もし数量のまとめ発注やケース単位へのご調整が可能でしたら、対象品番を絞って再検討いたします。",
        "",
        "Q2. 納期はいつになる？在庫は本当に足りる？",
        "A2. " + (
            "本日時点の在庫突合で全品目とも即納可能を確認しております（ご注文確定時点での確保となります）。"
            if (n_sht == 0 and n_chk == 0 and se_rows)
            else "即納可能分を先行出荷し、不足・確認分は次回入荷予定に合わせて分納でお届けする段取りが可能です。\n    "
                 + (se.get("customer_notice_text") or "").replace("\n", "\n    ")
        ),
        "",
        "Q3. まずは少量からテスト導入してもよいか？",
        "A3. もちろんです。まずは回転の速い主力品から先行導入いただき、動きを見ながら追加・横展開いただく進め方も多くご好評いただいております。",
        "",
        "Q4. もし一部が欠品・入荷待ちになった場合の代替案は？",
        "A4. 同シリーズの色違いや即納可能な近接スペック品への切替案もすぐにご提示できますので、売場欠品を防ぎながら導入いただけます。",
    ]

    insights_t = [
        f"**商談の核となる主力品**：{main_str}",
        f"**在庫面の訴求ポイント**：{stock_pitch}",
        "**交渉の防波堤**：一律値引きではなく「まとめ数量・対象品番限定・即納先行出荷」の条件交換で粗利を守る想定回答を用意しました。",
    ]
    kpis_t = [
        {"label": "商談対象", "value": (cust_comp[:10] if cust_comp else "作成中"), "sub": f"{len(items)}品目 / {tot_qty:,}個"},
        {"label": "提案規模（税込）", "value": f"¥{grand_total:,}", "sub": f"税抜商品計 ¥{tot_sales:,}"},
        {"label": "即納アピール可能", "value": f"{n_ok} 品番", "sub": f"不足{n_sht} / 要確認{n_chk}"},
        {"label": "社内粗利率目安", "value": f"{tot_margin:.1f}%", "sub": f"粗利額 ¥{tot_profit:,}（社外秘）"},
    ]
    talk_tabs = []
    if not se_df.empty:
        talk_tabs.append((f"📦 商談根拠：在庫・納期一覧（{len(se_df)}品番）", se_df))
    return {
        "is_empty": False,
        "title": f"商談トークQA_{cust_comp or '作成中'}",
        "pptx_title": f"{cust_disp} 商談トーク・想定Q&A",
        "period_label": "見積シミュレーター連動",
        "sort_by": "sales",
        "kpis": kpis_t,
        "insights": insights_t,
        "tabs": talk_tabs,
        "df": se_df,
        "draft_text": "\n".join(qa_lines),
        "draft_label": "🗣️ 商談トーク台本 ＆ バイヤー想定Q&A（コピー用）",
        "summary_md": f"### 🗣️ 【{cust_disp}】商談トーク ＆ 想定Q&A",
        "summary_rows": [("提出先", cust_disp), ("品目数", len(items)), ("税込合計", grand_total), ("即納可能品番", n_ok)],
        "notebook_md": "\n".join(qa_lines),
        "top_customers": top_custs,
        "top_skus": top_skus,
    }
