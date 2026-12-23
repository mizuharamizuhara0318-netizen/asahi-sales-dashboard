# -*- coding: utf-8 -*-
"""
📥 万能Excel/CSV見積インポート・コアエンジン
- 完全無料・社外送信ゼロ・純粋関数設計（Streamlit非依存・ダミーテスト可能）
- 得意先ごとに列順・見出し名・ヘッダー位置・表紙シートがバラバラなExcel(.xlsx/.xls)やCSVを
  加工なしで読み込み、見出し＋セル中身スコアリングで JAN／品番／商品名／数量／希望単価列を自動判定する。
- 会社別プリセット（列割り当て記憶）による100%再現インポートにも対応。
"""
import csv
import io
import math
import re
import unicodedata

import openpyxl
import pandas as pd

from core.chat_datagen import (
    _build_sku_lookup_index,
    _resolve_sku_candidates_for_token,
    fuzzy_match_skus_by_jp_name,
    resolve_company_candidates_from_text,
)
from core.normalizers import clean_num


_JAN_HEADER_KWS = ("jan", "ｊａｎ", "バーコード", "カタログid", "gtin", "ean", "共通商品コード", "pos")
_SKU_HEADER_KWS = ("品番", "商品番号", "商品コード", "型番", "型式", "sku", "メーカー品番", "メーカ品番", "製品番号", "管理番号", "コード")
_NAME_HEADER_KWS = ("商品名", "品名", "製品名", "アイテム", "品目", "名称", "仕様", "規格")
_QTY_HEADER_KWS = ("数量", "個数", "発注数", "注文数", "希望数", "予定数", "見積数", "必要数", "発注予定", "qty", "数量計", "ケース数")
_PRICE_HEADER_KWS = (
    "登録単価", "新単価", "変更後単価", "改定単価", "改定後単価", "新下代", "改定下代",
    "新仕切", "新価格", "決定単価", "ロット単価", "加盟店価格", "提供単価", "ご提供単価",
    "希望単価", "見積単価", "卸単価", "卸価格", "仕切", "下代", "納入単価", "特価",
    "単価", "価格", "原価", "売価",
)
_PRICE_PRIORITY_KWS = (
    "登録単価", "新単価", "変更後単価", "改定単価", "改定後単価", "新下代", "改定下代",
    "新仕切", "新価格", "決定単価", "ロット単価", "加盟店価格", "提供単価", "ご提供単価",
    "希望単価", "見積単価", "卸単価", "卸価格", "納入単価", "特価",
)
_PRICE_DEMOTE_KWS = ("旧単価", "現行単価", "現単価", "変更前", "改定前", "旧下代", "参考上代", "上代", "定価", "原価", "仕入原価")


def col_index_to_excel_letter(idx):
    """0-based列番号を Excel 列記号（A, B, ..., Z, AA）へ変換"""
    if idx is None or idx < 0:
        return ""
    n = int(idx) + 1
    out = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def _cell_to_clean_str(val):
    if val is None:
        return ""
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return ""
        if abs(val) >= 1e11 and abs(val - round(val)) < 1e-6:
            return str(int(round(val)))
        if val.is_integer():
            return str(int(val))
        return str(val).strip()
    s = str(val).strip()
    if s.lower() in ("nan", "none", "#n/a", "#ref!", "#value!"):
        return ""
    return re.sub(r'\.0+$', '', s) if re.fullmatch(r'\d+\.0+', s) else s


def _parse_int_qty(val):
    """数量セルから整数値を抽出（空欄・文字列のみ・0以下は None または 0 を返す）"""
    if val is None:
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return None
        iv = int(round(val))
        return iv if 0 <= iv <= 1_000_000 else None
    s = unicodedata.normalize("NFKC", str(val)).strip()
    if not s or s.lower() in ("nan", "none", "-", "ー", "―", "—"):
        return None
    # 日付・JANコード（8桁以上）は数量と誤認しない
    if re.search(r'20\d{2}[/\-年]', s) or re.fullmatch(r'\d{8,}', re.sub(r'\D+', '', s)):
        return None
    m = re.search(r'([0-9][0-9,]*(?:\.\d+)?)', s)
    if not m:
        return None
    try:
        fv = float(m.group(1).replace(",", ""))
        iv = int(round(fv))
        return iv if 0 <= iv <= 1_000_000 else None
    except Exception:
        return None


def _parse_int_price(val):
    """単価セルから正の整数金額を抽出（¥450 / 450円(税抜) / @450 等にも対応・日付や8桁以上JANは除外）"""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return None
        iv = int(round(val))
        return iv if 1 <= iv <= 10_000_000 else None
    s = unicodedata.normalize("NFKC", str(val)).strip()
    if not s or s.lower() in ("nan", "none", "-", "ー", "―", "—"):
        return None
    if re.search(r'20\d{2}[/\-年]', s) or re.fullmatch(r'\d{8,}', re.sub(r'\D+', '', s)):
        return None
    cleaned = re.sub(r'(?:\(|（)?(?:税抜|税別|税込|送料別|送料込み?)(?:\)|）)?', '', s)
    cleaned = re.sub(r'[¥￥円,、@＠\s]', '', cleaned)
    try:
        fv = float(cleaned)
        iv = int(round(fv))
        return iv if 1 <= iv <= 10_000_000 else None
    except Exception:
        return None


def _extract_jan_digits(val):
    s = unicodedata.normalize("NFKC", _cell_to_clean_str(val))
    if not s:
        return ""
    dig = re.sub(r'\D+', '', s)
    if len(dig) in (8, 12, 13):
        return dig
    m = re.search(r'(?<!\d)(\d{13}|\d{12}|\d{8})(?!\d)', s)
    return m.group(1) if m else ""


def read_uploaded_spreadsheet_sheets(file_bytes, filename="", *, max_rows=2000, max_cols=40):
    """
    アップロードされた Excel(.xlsx/.xlsm/.xls) または CSV のバイト列から
    {sheet_name: list[list[Any]]} を返す純粋関数。
    """
    if not file_bytes:
        return {}
    fn_low = str(filename or "").strip().lower()
    raw = bytes(file_bytes)

    if fn_low.endswith(".csv"):
        text = None
        for enc in ("utf-8-sig", "cp932", "shift_jis", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except Exception:
                continue
        if text is None:
            text = raw.decode("utf-8", errors="ignore")
        rows = []
        try:
            reader = csv.reader(io.StringIO(text))
            for ri, r in enumerate(reader):
                if ri >= max_rows:
                    break
                rows.append(list(r[:max_cols]))
        except Exception:
            for ri, ln in enumerate(text.splitlines()[:max_rows]):
                rows.append(ln.split(",")[:max_cols])
        return {"CSV": rows} if rows else {}

    # 1) python-calamine（高速・.xlsx/.xlsm/.xls両対応）
    try:
        from python_calamine import CalamineWorkbook
        wb_c = CalamineWorkbook.from_filelike(io.BytesIO(raw))
        sheets = {}
        for sn in wb_c.sheet_names:
            try:
                all_r = wb_c.get_sheet_by_name(sn).to_python()
                trimmed = [list(r[:max_cols]) for r in (all_r or [])[:max_rows]]
                if any(any(_cell_to_clean_str(c) for c in r) for r in trimmed):
                    sheets[str(sn)] = trimmed
            except Exception:
                continue
        if sheets:
            return sheets
    except Exception:
        pass

    # 2) openpyxl（.xlsx / .xlsm）
    if not fn_low.endswith(".xls"):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
            sheets = {}
            try:
                for sn in wb.sheetnames:
                    ws = wb[sn]
                    s_rows = []
                    for ri, r in enumerate(ws.iter_rows(values_only=True)):
                        if ri >= max_rows:
                            break
                        s_rows.append(list(r[:max_cols]))
                    if any(any(_cell_to_clean_str(c) for c in r) for r in s_rows):
                        sheets[str(sn)] = s_rows
            finally:
                try:
                    wb.close()
                except Exception:
                    pass
            if sheets:
                return sheets
        except Exception:
            pass

    # 3) pandas ExcelFile フォールバック（.xls / xlrd 等）
    try:
        with pd.ExcelFile(io.BytesIO(raw)) as xls:
            sheets = {}
            for sn in xls.sheet_names:
                df_s = pd.read_excel(xls, sheet_name=sn, header=None, nrows=max_rows)
                if df_s is not None and not df_s.empty:
                    trimmed = [
                        [None if pd.isna(v) else v for v in r[:max_cols]]
                        for r in df_s.itertuples(index=False, name=None)
                    ]
                    if any(any(_cell_to_clean_str(c) for c in r) for r in trimmed):
                        sheets[str(sn)] = trimmed
            return sheets
    except Exception:
        return {}


def _score_header_text(text, keywords):
    t = unicodedata.normalize("NFKC", str(text or "")).strip().lower()
    t = re.sub(r'[\s\u3000()（）\[\]【】]+', '', t)
    if not t:
        return 0
    for kw in keywords:
        if t == kw:
            return 12
    for kw in keywords:
        if kw in t:
            return 7
    return 0


def _detect_columns_for_rows(rows, exact_up, nodash_up, jan_to_sku, *, prefer_price_over_qty=False):
    """1シートの行リストからヘッダー行と各列（JAN/品番/商品名/数量/単価）を自動推定する"""
    if not rows:
        return {"header_row": 0, "jan_col": None, "sku_col": None, "name_col": None, "qty_col": None, "price_col": None, "score": 0}

    max_c = max((len(r) for r in rows[:200]), default=0)
    if max_c == 0:
        return {"header_row": 0, "jan_col": None, "sku_col": None, "name_col": None, "qty_col": None, "price_col": None, "score": 0}

    # 1) ヘッダー行候補（0〜24行目）を見出しキーワード密度でスコアリング
    best_hdr = -1
    best_hdr_score = 0
    scan_hdr_lim = min(len(rows), 25)
    for ri in range(scan_hdr_lim):
        r = rows[ri]
        row_sc = 0
        matched_roles = set()
        for ci, val in enumerate(r):
            s = _cell_to_clean_str(val)
            if not s or len(s) > 24:
                continue
            for role, kws in (
                ("jan", _JAN_HEADER_KWS),
                ("sku", _SKU_HEADER_KWS),
                ("name", _NAME_HEADER_KWS),
                ("qty", _QTY_HEADER_KWS),
                ("price", _PRICE_HEADER_KWS),
            ):
                sc = _score_header_text(s, kws)
                if sc > 0:
                    row_sc += sc
                    matched_roles.add(role)
        # 複数種類の見出し語が揃っている行を強く優遇
        total_sc = row_sc + len(matched_roles) * 8
        if len(matched_roles) >= 2 and total_sc > best_hdr_score:
            best_hdr_score = total_sc
            best_hdr = ri
        elif len(matched_roles) == 1 and best_hdr < 0 and total_sc >= 12:
            best_hdr_score = total_sc
            best_hdr = ri

    data_start = (best_hdr + 1) if best_hdr >= 0 else 0
    sample_rows = rows[data_start: data_start + 150]
    hdr_row_vals = rows[best_hdr] if best_hdr >= 0 else []

    # 2) 各列を「見出しスコア ＋ 実データ照合スコア」で採点
    jan_scores = {}
    sku_scores = {}
    name_scores = {}
    qty_scores = {}
    price_scores = {}

    for ci in range(max_c):
        h_txt = _cell_to_clean_str(hdr_row_vals[ci]) if ci < len(hdr_row_vals) else ""
        j_h = _score_header_text(h_txt, _JAN_HEADER_KWS)
        s_h = _score_header_text(h_txt, _SKU_HEADER_KWS)
        n_h = _score_header_text(h_txt, _NAME_HEADER_KWS)
        q_h = _score_header_text(h_txt, _QTY_HEADER_KWS)
        p_h = _score_header_text(h_txt, _PRICE_HEADER_KWS)

        jan_master_hits = 0
        jan_shape_hits = 0
        sku_master_hits = 0
        jp_text_hits = 0
        qty_num_hits = 0
        price_num_hits = 0
        non_empty = 0

        for r in sample_rows:
            if ci >= len(r):
                continue
            raw_v = r[ci]
            s_v = _cell_to_clean_str(raw_v)
            if not s_v:
                continue
            non_empty += 1

            jd = _extract_jan_digits(raw_v)
            if jd:
                jan_shape_hits += 1
                if jd in jan_to_sku:
                    jan_master_hits += 1

            up = unicodedata.normalize("NFKC", s_v).upper()
            nd = re.sub(r'[-_\s]+', '', up)
            if up in exact_up or nd in nodash_up:
                sku_master_hits += 1

            if len(s_v) >= 4 and re.search(r'[一-龠ァ-ヶぁ-ん]', s_v):
                jp_text_hits += 1

            qv = _parse_int_qty(raw_v)
            if qv is not None and 1 <= qv <= 50000:
                qty_num_hits += 1

            pv = _parse_int_price(raw_v)
            if pv is not None and 30 <= pv <= 500000:
                price_num_hits += 1

        if j_h > 0 or jan_master_hits > 0 or jan_shape_hits >= 2:
            jan_scores[ci] = j_h * 3 + jan_master_hits * 15 + jan_shape_hits * 4
        if s_h > 0 or sku_master_hits > 0:
            sku_scores[ci] = s_h * 3 + sku_master_hits * 14
        if n_h > 0 or jp_text_hits >= 2:
            name_scores[ci] = n_h * 3 + jp_text_hits * 2
        if q_h > 0 or (qty_num_hits >= 1 and non_empty > 0 and qty_num_hits == non_empty and jan_shape_hits == 0 and sku_master_hits == 0) or (qty_num_hits >= 2 and jan_shape_hits == 0 and sku_master_hits == 0):
            pure_qty_bonus = 5 if (non_empty >= 1 and qty_num_hits == non_empty and jan_shape_hits == 0 and sku_master_hits == 0) else 0
            qty_scores[ci] = q_h * 5 + (qty_num_hits * 2 if q_h > 0 else qty_num_hits * 2 + pure_qty_bonus)
        if p_h > 0:
            p_prio = _score_header_text(h_txt, _PRICE_PRIORITY_KWS)
            p_demote = _score_header_text(h_txt, _PRICE_DEMOTE_KWS)
            p_sc = p_h * 5 + price_num_hits * 2 + (p_prio * 3 if p_prio > 0 else 0) - (p_demote * 3 if p_demote > 0 else 0)
            price_scores[ci] = max(10, p_sc)
        elif prefer_price_over_qty and q_h == 0 and jan_shape_hits == 0 and sku_master_hits == 0 and (
            (price_num_hits >= 1 and non_empty > 0 and price_num_hits == non_empty) or price_num_hits >= 2
        ):
            pure_price_bonus = 8 if (non_empty >= 1 and price_num_hits == non_empty) else 0
            price_scores[ci] = 10 + price_num_hits * 2 + pure_price_bonus

    def _pick_best(sc_dict, exclude=set(), min_sc=6):
        cands = [(sc, ci) for ci, sc in sc_dict.items() if ci not in exclude and sc >= min_sc]
        if not cands:
            return None
        cands.sort(key=lambda x: (-x[0], x[1]))
        return cands[0][1]

    used = set()
    jan_col = _pick_best(jan_scores, used, min_sc=8)
    if jan_col is not None:
        used.add(jan_col)
    sku_col = _pick_best(sku_scores, used, min_sc=8)
    if sku_col is not None:
        used.add(sku_col)
    if prefer_price_over_qty:
        price_col = _pick_best(price_scores, used, min_sc=10)
        if price_col is not None:
            used.add(price_col)
        qty_col = _pick_best(qty_scores, used, min_sc=6)
        if qty_col is not None:
            used.add(qty_col)
    else:
        qty_col = _pick_best(qty_scores, used, min_sc=6)
        if qty_col is not None:
            used.add(qty_col)
        price_col = _pick_best(price_scores, used, min_sc=10)
        if price_col is not None:
            used.add(price_col)
    name_col = _pick_best(name_scores, used, min_sc=6)

    sheet_score = (
        (jan_scores.get(jan_col, 0) if jan_col is not None else 0)
        + (sku_scores.get(sku_col, 0) if sku_col is not None else 0)
        + (price_scores.get(price_col, 0) // 2 if (prefer_price_over_qty and price_col is not None) else 0)
        + (qty_scores.get(qty_col, 0) if qty_col is not None else 0) // 2
        + best_hdr_score
    )
    return {
        "header_row": best_hdr,
        "jan_col": jan_col,
        "sku_col": sku_col,
        "name_col": name_col,
        "qty_col": qty_col,
        "price_col": price_col,
        "score": int(sheet_score),
    }


def detect_sheet_and_columns(
    sheets_dict,
    *,
    filename="",
    all_skus=None,
    jan_master_dict=None,
    jan_title_dict=None,
    excluded_skus=None,
    company_candidates=None,
    cust_lookup=None,
    norm_comp_fn=None,
    prefer_price_over_qty=False,
):
    """
    複数シートから最も見積明細らしいシートと列構成を自動判定し、
    ファイル名・シート上部から得意先候補も自動推定する純粋関数。
    """
    if not sheets_dict:
        return {
            "best_sheet": "",
            "sheets_meta": {},
            "company": "",
            "company_matches": [],
            "company_hint": "",
        }
    exact_up, nodash_up, _, jan_to_sku, _ = _build_sku_lookup_index(
        all_skus or [], jan_master_dict=jan_master_dict, jan_title_dict=jan_title_dict, excluded_skus=excluded_skus
    )
    sheets_meta = {}
    best_sn = ""
    best_sc = -1
    for sn, rows in sheets_dict.items():
        meta = _detect_columns_for_rows(
            rows, exact_up, nodash_up, jan_to_sku, prefer_price_over_qty=prefer_price_over_qty
        )
        sheets_meta[sn] = meta
        if meta["score"] > best_sc:
            best_sc = meta["score"]
            best_sn = sn

    # ファイル名＋選定シートの上部テキストから得意先を推定
    comp_probe_lines = []
    if filename:
        fn_stem = re.sub(r'\.[^.]+$', '', str(filename))
        fn_stem = re.sub(r'[_\-\s]+', ' ', fn_stem).strip()
        if fn_stem:
            comp_probe_lines.append(fn_stem)
    best_rows = sheets_dict.get(best_sn) or []
    hdr_r = max(0, int((sheets_meta.get(best_sn) or {}).get("header_row", 0)))
    for r in best_rows[:max(hdr_r, 8)]:
        ln_s = " ".join(_cell_to_clean_str(c) for c in r[:12] if _cell_to_clean_str(c))
        if ln_s:
            comp_probe_lines.append(ln_s)

    comp_matches, comp_hint = resolve_company_candidates_from_text(
        "\n".join(comp_probe_lines),
        company_candidates or [],
        norm_comp_fn=norm_comp_fn,
        cust_lookup=cust_lookup,
    )
    return {
        "best_sheet": best_sn,
        "sheets_meta": sheets_meta,
        "company": comp_matches[0] if len(comp_matches) == 1 else "",
        "company_matches": comp_matches,
        "company_hint": comp_hint,
    }


def build_column_select_options(rows, header_row):
    """画面上の列補正プルダウン用に [(None, '（指定なし）'), (0, 'A列：JANコード'), ...] を返す"""
    max_c = max((len(r) for r in (rows or [])[:100]), default=0)
    hdr_vals = rows[header_row] if (rows and header_row is not None and 0 <= header_row < len(rows)) else []
    opts = [(None, "（指定なし）")]
    for ci in range(max_c):
        col_let = col_index_to_excel_letter(ci)
        h_s = _cell_to_clean_str(hdr_vals[ci]) if ci < len(hdr_vals) else ""
        # 見出しが空なら先頭データ行からサンプルを1つ添える
        if not h_s and rows:
            st_r = (header_row + 1) if (header_row is not None and header_row >= 0) else 0
            for r in rows[st_r: st_r + 8]:
                if ci < len(r) and _cell_to_clean_str(r[ci]):
                    h_s = f"例:{_cell_to_clean_str(r[ci])[:14]}"
                    break
        lbl = f"{col_let}列：{h_s[:20]}" if h_s else f"{col_let}列"
        opts.append((ci, lbl))
    return opts


def extract_quote_items_from_sheet(
    rows,
    *,
    header_row=-1,
    jan_col=None,
    sku_col=None,
    name_col=None,
    qty_col=None,
    price_col=None,
    skip_zero_qty=True,
    use_excel_price=False,
    skip_empty_price=False,
    all_skus=None,
    jan_master_dict=None,
    jan_title_dict=None,
    excluded_skus=None,
):
    """
    指定したシート行と列割り当てから見積明細（items / variant_choices / skipped_zero_count / skipped_zero_price_count / unresolved_rows）を抽出する純粋関数。
    解決優先順：① JAN列 → ② 品番列 → ③ 商品名列（あいまい検索救済）
    """
    exact_up, nodash_up, sku_list, jan_to_sku, _ = _build_sku_lookup_index(
        all_skus or [], jan_master_dict=jan_master_dict, jan_title_dict=jan_title_dict, excluded_skus=excluded_skus
    )
    sku_title_map = {sk: str((jan_title_dict or {}).get(sk, "") or "") for sk in sku_list if (jan_title_dict or {}).get(sk)}
    ex = set(excluded_skus or ())

    start_idx = (int(header_row) + 1) if (header_row is not None and int(header_row) >= 0) else 0
    items = []
    variant_choices = []
    unresolved_rows = []
    skipped_zero_count = 0
    skipped_zero_price_count = 0

    for ri in range(start_idx, len(rows or [])):
        r = rows[ri]
        if not any(_cell_to_clean_str(c) for c in r):
            continue

        raw_jan = r[jan_col] if (jan_col is not None and jan_col < len(r)) else None
        raw_sku = r[sku_col] if (sku_col is not None and sku_col < len(r)) else None
        raw_name = r[name_col] if (name_col is not None and name_col < len(r)) else None
        raw_qty = r[qty_col] if (qty_col is not None and qty_col < len(r)) else None
        raw_price = r[price_col] if (price_col is not None and price_col < len(r)) else None

        s_jan = _cell_to_clean_str(raw_jan)
        s_sku = _cell_to_clean_str(raw_sku)
        s_name = _cell_to_clean_str(raw_name)
        if not (s_jan or s_sku or s_name):
            continue

        # 合計行・小計行はスキップ
        joined_lbl = f"{s_sku} {s_name}".strip()
        if re.search(r'^(?:合計|小計|総計|税込合計|税抜合計|送料|消費税)$', joined_lbl):
            continue

        # 数量チェック（数量列が指定されていて skip_zero_qty=True なら空欄・0行をスキップ）
        qty_val = _parse_int_qty(raw_qty) if qty_col is not None else 1
        if qty_col is not None:
            if qty_val is None or qty_val <= 0:
                if skip_zero_qty:
                    skipped_zero_count += 1
                    continue
                qty_val = 1
        else:
            qty_val = 1

        parsed_price = _parse_int_price(raw_price) if price_col is not None else None
        if skip_empty_price and price_col is not None and (parsed_price is None or parsed_price <= 0):
            skipped_zero_price_count += 1
            continue
        price_val = parsed_price if (use_excel_price and price_col is not None) else None

        # 商品解決：① JAN列 → ② 品番列 → ③ 商品名列
        resolved_sku = ""
        v_cands = []
        match_type = ""

        # ① JAN一致（13/12/8桁・末尾一致）
        if s_jan:
            jd = _extract_jan_digits(raw_jan)
            if jd and jd in jan_to_sku:
                resolved_sku = jan_to_sku[jd]
                match_type = "JAN一致"
            else:
                dig_tail = re.sub(r'\D+', '', unicodedata.normalize("NFKC", s_jan))
                if 6 <= len(dig_tail) <= 12:
                    hits_t = list(dict.fromkeys(sv for jk, sv in jan_to_sku.items() if jk.endswith(dig_tail)))
                    if len(hits_t) == 1:
                        resolved_sku = hits_t[0]
                        match_type = "JAN末尾一致"

        # ② 品番一致（または親品番カラー選択候補）
        if not resolved_sku and s_sku:
            tok_up = unicodedata.normalize("NFKC", s_sku).strip().upper()
            sk_f, vc_f = _resolve_sku_candidates_for_token(
                tok_up, exact_up, nodash_up, sku_list, jan_master_dict=jan_master_dict
            )
            if sk_f and sk_f not in ex:
                resolved_sku = sk_f
                match_type = "品番一致"
            elif vc_f:
                v_cands = [c for c in vc_f if c not in ex]
                match_type = "カラー選択"

        # ③ 商品名あいまい検索救済（JAN・品番で決まらなかった場合のみ）
        if not resolved_sku and not v_cands and s_name and len(s_name) >= 3 and sku_title_map:
            fz = fuzzy_match_skus_by_jp_name(s_name, sku_title_map, min_score=0.68, max_results=4)
            if len(fz) == 1:
                resolved_sku = fz[0][0]
                match_type = "商品名一致"
            elif len(fz) >= 2 and fz[0][1] >= 0.85 and (fz[0][1] - fz[1][1]) >= 0.12:
                resolved_sku = fz[0][0]
                match_type = "商品名一致"

        row_no_1 = ri + 1
        if resolved_sku:
            items.append({
                "sku": resolved_sku,
                "qty": int(qty_val),
                "price": price_val,
                "match_type": match_type,
                "source_row": row_no_1,
                "raw_line": f"{row_no_1}行目: {s_sku or s_jan or s_name} × {qty_val}",
            })
        elif v_cands:
            variant_choices.append({
                "base_code": s_sku or s_name[:16],
                "candidates": v_cands,
                "qty": int(qty_val),
                "price": price_val,
                "raw_line": f"{row_no_1}行目: {s_sku} × {qty_val}",
            })
        else:
            unresolved_rows.append(f"{row_no_1}行目: {s_jan or s_sku or s_name[:20]} (数量:{qty_val})")

    # 同一SKUが複数行にある場合は数量合算
    merged_items = []
    idx_by_sku = {}
    for it in items:
        sk = it["sku"]
        if sk in idx_by_sku:
            prev = merged_items[idx_by_sku[sk]]
            prev["qty"] = int(prev["qty"]) + int(it["qty"])
            if it["price"] is not None:
                prev["price"] = it["price"]
        else:
            idx_by_sku[sk] = len(merged_items)
            merged_items.append(dict(it))

    return {
        "items": merged_items,
        "variant_choices": variant_choices,
        "skipped_zero_count": skipped_zero_count,
        "skipped_zero_price_count": skipped_zero_price_count,
        "unresolved_rows": unresolved_rows,
    }
