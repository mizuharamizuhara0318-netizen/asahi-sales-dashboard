# -*- coding: utf-8 -*-
"""
Phase 1（社内10名展開 UI仕上げ＆軽量ログ基盤）向け Streamlit非依存の純粋関数群。

- 商談モード（client_safe_mode）のデータマスク・KPIマスク・対象画面判定
- 軽量ログ3種（画面アクセス集計 / 0件検索語ログ / 1行要望・不具合メモ）
- 0件ヒット時の類似候補検索（品番・商品名＋得意先カナ/部分一致）
- テーブルの条件付きハイライト・Excel風データバー・1クリックコピー判定
- PC売上フィルター詳細条件の適用件数カウント
"""
from __future__ import annotations

import difflib
import math
import numbers
import re
import unicodedata
import uuid
from typing import Any, Dict, Iterable, List, Optional, Tuple

import pandas as pd


# =============================================================================
# 1. 商談モード（client_safe_mode）ヘルパー
# =============================================================================
CLIENT_SAFE_SENSITIVE_COLS = {
    "原価合計",
    "単価原価",
    "仕入原価",
    "原価",
    "標準原価",
    "粗利額",
    "粗利率",
    "前年粗利額",
    "粗利増減",
    "実効粗利率",
    "利益率",
    "利益額",
    "純利益",
    "広告純利益",
    "V純利益",
    "S純利益",
    "1個利益",
    "1個あたり利益",
    "総粗利",
    "当年粗利",
}

CLIENT_SAFE_CUSTOMER_COLS = {"得意先名", "客先名", "取引先名"}

CLIENT_SAFE_SUPPORTED_VIEWS = {
    "🤖 AI営業アシスタント（チャット抽出）",
    "🏢 得意先別ランキング",
    "📦 商品別売上ランキング",
    "👤 担当者別 売上＆目標達成分析",
    "✨ 新商品売上分析（直近1年）",
    "📈 商品別 前年実績比較",
    "📊 得意先別 前年実績比較",
    "📦 発注検討表",
    "🏭 在庫・確保数＆発注検討アラート",
}


def is_client_safe_supported_view(view_name: str) -> bool:
    """商談モード（外出先3画面：チャット・売上・発注）の対象画面かを判定する。"""
    vn = str(view_name or "").strip()
    if vn in CLIENT_SAFE_SUPPORTED_VIEWS:
        return True
    return any(k in vn for k in ("AI営業アシスタント", "売上ランキング", "発注検討"))


def mask_df_for_client_safe_mode(
    df: Optional[pd.DataFrame],
    *,
    mask_other_customers: bool = False,
    allowed_customer: str = "",
) -> pd.DataFrame:
    """商談モード用に原価・粗利列を除外し、必要に応じて他社名をマスクしたコピーを返す。"""
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return df.copy() if isinstance(df, pd.DataFrame) else pd.DataFrame()
    keep_cols = [c for c in df.columns if str(c).strip() not in CLIENT_SAFE_SENSITIVE_COLS]
    out = df[keep_cols].copy()
    if mask_other_customers:
        allow_norm = _norm_compact_jp(allowed_customer)
        for cc in out.columns:
            if str(cc).strip() in CLIENT_SAFE_CUSTOMER_COLS:
                def _mask_c(v):
                    s = str(v or "").strip()
                    if not s or s in ("合計", "【合計】", "-"):
                        return s
                    if allow_norm and allow_norm in _norm_compact_jp(s):
                        return s
                    return "他社（商談モード非表示）"
                out[cc] = out[cc].map(_mask_c)
    return out


def mask_kpis_for_client_safe_mode(kpis: Optional[List[dict]]) -> List[dict]:
    """KPIカード配列から原価・粗利・利益率など社外秘指標を除外する。"""
    if not kpis or not isinstance(kpis, list):
        return []
    ng_words = ("粗利", "原価", "利益率", "利益額", "純利益")
    out = []
    for item in kpis:
        if not isinstance(item, dict):
            continue
        lbl = str(item.get("label") or "")
        if any(w in lbl for w in ng_words):
            continue
        out.append(dict(item))
    return out


# =============================================================================
# 2. 軽量ログ3種（画面アクセス集計 / 0件検索語 / 1行要望メモ）
# =============================================================================
_PHONE_RE = re.compile(r"(?:^|\D)0\d{1,4}[-\s‐‑–—ー]\d{1,4}[-\s‐‑–—ー]\d{3,4}(?:\D|$)")
_PHONE_PLAIN_RE = re.compile(r"^0\d{9,10}$")
_ZIP_RE = re.compile(r"(?:〒\s*)?\d{3}[-\s‐‑–—ー]\d{4}(?:\D|$)")


def should_record_zero_hit_query(query: str) -> bool:
    """0件検索語ログへ保存してよいクエリか判定（30文字超・電話/郵便番号は自動除外）。"""
    q = unicodedata.normalize("NFKC", str(query or "")).strip()
    if not q or len(q) > 30:
        return False
    compact = re.sub(r"[\s　]+", "", q)
    if _PHONE_PLAIN_RE.match(compact):
        return False
    if _PHONE_RE.search(q):
        return False
    if _ZIP_RE.search(q):
        return False
    return True


def record_page_view_to_usage_dict(
    data: Optional[dict],
    view_name: str,
    date_str: str,
    *,
    is_mobile: bool = False,
) -> dict:
    """画面アクセス集計（日別＋累計＋PC/スマホ区分）を非破壊更新して返す。"""
    base = dict(data) if isinstance(data, dict) else {}
    vn = str(view_name or "").strip()
    ds = str(date_str or "").strip()
    if not vn or not ds:
        return base

    daily = dict(base.get("daily") or {})
    day_bucket = dict(daily.get(ds) or {})
    day_bucket[vn] = int(day_bucket.get(vn, 0) or 0) + 1
    daily[ds] = day_bucket

    # 直近180日分のみ保持してファイル肥大化を防ぐ
    if len(daily) > 180:
        for old_k in sorted(daily.keys())[:-180]:
            daily.pop(old_k, None)

    totals = dict(base.get("totals") or {})
    totals[vn] = int(totals.get(vn, 0) or 0) + 1

    dev_key = "mobile_totals" if is_mobile else "pc_totals"
    dev_totals = dict(base.get(dev_key) or {})
    dev_totals[vn] = int(dev_totals.get(vn, 0) or 0) + 1

    base["daily"] = daily
    base["totals"] = totals
    base[dev_key] = dev_totals
    base["updated_at"] = ds
    return base


def append_zero_hit_query_to_usage_dict(
    data: Optional[dict],
    query: str,
    ts_str: str,
    *,
    is_mobile: bool = False,
    max_items: int = 80,
) -> Tuple[dict, bool]:
    """0件検索語ログへ1件追記する（除外ルール違反時は (元dict, False) を返す）。"""
    base = dict(data) if isinstance(data, dict) else {}
    q_clean = unicodedata.normalize("NFKC", str(query or "")).strip()
    if not should_record_zero_hit_query(q_clean):
        return base, False

    items = [dict(x) for x in (base.get("zero_hit_queries") or []) if isinstance(x, dict)]
    # 直前と完全同一クエリの連続重複はまとめる
    if items and str(items[0].get("query") or "") == q_clean and str(items[0].get("device") or "") == ("mobile" if is_mobile else "pc"):
        items[0]["ts"] = str(ts_str or "")
        items[0]["count"] = int(items[0].get("count", 1) or 1) + 1
    else:
        items.insert(0, {
            "query": q_clean,
            "ts": str(ts_str or ""),
            "device": "mobile" if is_mobile else "pc",
            "count": 1,
        })
    base["zero_hit_queries"] = items[:max(1, int(max_items))]
    return base, True


def append_feedback_entry(
    items: Optional[List[dict]],
    text: str,
    *,
    staff: str = "",
    view_name: str = "",
    ts_str: str = "",
    is_mobile: bool = False,
    max_items: int = 200,
) -> List[dict]:
    """1行要望・不具合メモを先頭に追加する。空文字時は変更なし。"""
    body = str(text or "").strip()
    cur = [dict(x) for x in (items or []) if isinstance(x, dict)]
    if not body:
        return cur
    entry = {
        "id": uuid.uuid4().hex[:10],
        "ts": str(ts_str or ""),
        "staff": str(staff or "未指定").strip() or "未指定",
        "view": str(view_name or "").strip(),
        "device": "mobile" if is_mobile else "pc",
        "text": body[:300],
        "status": "open",
    }
    cur.insert(0, entry)
    return cur[:max(1, int(max_items))]


def toggle_feedback_status(items: Optional[List[dict]], entry_id: str) -> List[dict]:
    """要望メモのステータスを open ⇔ done で切り替える。"""
    target_id = str(entry_id or "").strip()
    out = []
    for x in (items or []):
        if not isinstance(x, dict):
            continue
        rec = dict(x)
        if str(rec.get("id") or "").strip() == target_id:
            rec["status"] = "done" if str(rec.get("status") or "open") != "done" else "open"
        out.append(rec)
    return out


# =============================================================================
# 3. 0件ヒット時の類似候補（品番・商品名＋得意先カナ・部分一致）
# =============================================================================
def _kata_to_hira(text: str) -> str:
    res = []
    for ch in text:
        code = ord(ch)
        if 0x30A1 <= code <= 0x30F6:
            res.append(chr(code - 0x60))
        else:
            res.append(ch)
    return "".join(res)


def _norm_compact_jp(text: str) -> str:
    s = unicodedata.normalize("NFKC", str(text or "")).lower().strip()
    s = _kata_to_hira(s)
    s = re.sub(r"[\s　\-‐‑–—ー_・/()（）「」【】、。,.\?!？！]+", "", s)
    return s


def _strip_query_noise_for_recovery(query: str) -> str:
    q = unicodedata.normalize("NFKC", str(query or "")).strip()
    for w in (
        "の在庫数", "の在庫", "在庫数", "在庫", "確保数", "確保", "ある？", "ある?",
        "いける？", "いける?", "教えて", "確認したい", "確認", "売上", "前年比",
        "商談準備", "単価", "いくら", "発注状況", "発注",
    ):
        q = q.replace(w, " ")
    q = re.sub(r"\d+\s*(?:個|本|箱|ケース|セット|枚|台)", " ", q)
    return q.strip()


def find_zero_hit_recovery_candidates(
    query: str,
    *,
    all_customers: Optional[Iterable[str]] = None,
    cust_kana_alias_map: Optional[Dict[str, str]] = None,
    sku_title_map: Optional[Dict[str, str]] = None,
    max_items: int = 3,
    is_inventory_context: bool = False,
) -> List[Dict[str, Any]]:
    """0件ヒット時に、品番・商品名＋得意先（カナ・部分一致）から最大3件の1タップ復旧候補を返す。"""
    cleaned = _strip_query_noise_for_recovery(query)
    q_norm = _norm_compact_jp(cleaned or query)
    if not q_norm or len(q_norm) < 2:
        return []

    scored: List[Tuple[float, Dict[str, Any]]] = []
    seen_keys = set()

    # 1) 得意先（正式名・カナ別名マップ）
    cust_list = [str(c).strip() for c in (all_customers or []) if str(c or "").strip()]
    kana_by_cust: Dict[str, List[str]] = {}
    for alias, canonical in (cust_kana_alias_map or {}).items():
        cn = str(canonical or "").strip()
        al = str(alias or "").strip()
        if cn and al:
            kana_by_cust.setdefault(cn, []).append(al)

    for cname in cust_list:
        c_short = cname.replace("株式会社", "").replace("有限会社", "").replace("㈱", "").strip()
        cand_forms = [_norm_compact_jp(cname), _norm_compact_jp(c_short)]
        for al in kana_by_cust.get(cname, []):
            cand_forms.append(_norm_compact_jp(al))
        best_sc = 0.0
        for cf in cand_forms:
            if not cf:
                continue
            if q_norm in cf or cf in q_norm:
                ratio = min(len(q_norm), len(cf)) / max(len(q_norm), len(cf), 1)
                sc = 0.72 + 0.25 * ratio
            else:
                sc = difflib.SequenceMatcher(None, q_norm, cf).ratio()
            if sc > best_sc:
                best_sc = sc
        if best_sc >= 0.45:
            # 在庫文脈でないときは得意先を少し優遇、在庫文脈でもカナ一致が強ければ出す
            adj_sc = best_sc if not is_inventory_context else best_sc * 0.92
            key = ("customer", cname)
            if key not in seen_keys:
                seen_keys.add(key)
                disp_c = cname.replace("株式会社", "㈱")
                scored.append((adj_sc, {
                    "kind": "customer",
                    "value": cname,
                    "label": f"🏢 {disp_c[:14]}",
                    "note": "得意先",
                    "prompt": f"{cname} の今年度の売上と前年比を出して",
                }))

    # 2) 品番・商品名
    for sku, title in (sku_title_map or {}).items():
        sk_s = str(sku or "").strip()
        nm_s = str(title or "").strip()
        if not sk_s:
            continue
        sk_norm = _norm_compact_jp(sk_s)
        nm_norm = _norm_compact_jp(nm_s)
        best_sc = 0.0
        if sk_norm and (q_norm in sk_norm or sk_norm in q_norm):
            ratio = min(len(q_norm), len(sk_norm)) / max(len(q_norm), len(sk_norm), 1)
            best_sc = max(best_sc, 0.78 + 0.20 * ratio)
        elif sk_norm:
            best_sc = max(best_sc, difflib.SequenceMatcher(None, q_norm, sk_norm).ratio())
        if nm_norm:
            if q_norm in nm_norm:
                best_sc = max(best_sc, 0.76 + 0.15 * (len(q_norm) / max(len(nm_norm), 1)))
            else:
                best_sc = max(best_sc, difflib.SequenceMatcher(None, q_norm, nm_norm).ratio())
        if best_sc >= 0.44:
            key = ("sku", sk_s)
            if key not in seen_keys:
                seen_keys.add(key)
                short_nm = nm_s[:10] + ("…" if len(nm_s) > 10 else "") if nm_s else ""
                note_txt = short_nm or "品番"
                scored.append((best_sc, {
                    "kind": "sku",
                    "value": sk_s,
                    "label": f"📦 {sk_s}" + (f"（{short_nm}）" if short_nm else ""),
                    "note": note_txt,
                    "prompt": f"{sk_s} の在庫数" if is_inventory_context else f"{sk_s} の在庫と売上を教えて",
                }))

    scored.sort(key=lambda x: (-x[0], x[1]["kind"], x[1]["value"]))
    return [item for _, item in scored[:max(1, int(max_items))]]


# =============================================================================
# 4. 表の視認性・操作性向上（条件付きハイライト・データバー・1クリックコピー）
# =============================================================================
COPYABLE_CODE_COLS = {"商品コード", "SKU", "品番", "JAN", "JANコード"}

DATA_BAR_MONEY_COLS = {"販売金額", "当年売上", "売上合計金額", "売上金額"}
DATA_BAR_PROFIT_COLS = {"粗利額", "当年粗利"}
DATA_BAR_RATE_COLS = {"目標達成率", "通期進捗率", "見込達成率(残含)"}

YOY_HIGHLIGHT_COLS = {"前年比", "売上前年比", "数量前年比"}
MARGIN_HIGHLIGHT_COLS = {"粗利率", "実効粗利率", "利益率"}
STOCK_MONTH_COLS = {"在庫月数", "残月数", "在庫残月数"}
STOCK_DAYS_COLS = {"在庫残日数", "消化日数目安", "残日数"}


def parse_percent_value(val: Any, val_str: str) -> Optional[float]:
    """'68.5%' や数値からパーセント値（float）を取り出す。該当しなければ None。"""
    s = str(val_str or "").strip()
    if "%" in s:
        m = re.search(r"([+\-▲△]?\d+(?:\.\d+)?)\s*%", s)
        if m:
            tok = m.group(1)
            neg = tok.startswith(("▲", "△", "-"))
            num = float(tok.lstrip("+-▲△"))
            return -num if neg else num
    if isinstance(val, numbers.Real) and not isinstance(val, bool) and pd.notna(val) and math.isfinite(float(val)):
        return float(val)
    return None


def _parse_first_number(val: Any, val_str: str) -> Optional[float]:
    if isinstance(val, numbers.Real) and not isinstance(val, bool) and pd.notna(val) and math.isfinite(float(val)):
        return float(val)
    m = re.search(r"([+\-]?\d+(?:\.\d+)?)", str(val_str or "").replace(",", ""))
    if m:
        try:
            return float(m.group(1))
        except Exception:
            return None
    return None


def evaluate_table_cell_visuals(
    col_name: str,
    val: Any,
    val_str: str,
    *,
    max_val_in_col: float = 0.0,
    is_total_row: bool = False,
) -> Dict[str, Any]:
    """テーブルセルの条件付きハイライト・Excel風データバー・コピー対象値を算出する。"""
    col = str(col_name or "").strip()
    vs = str(val_str or "").strip()
    bg_css = ""
    bar_pct: Optional[float] = None
    bar_color = ""
    copy_value: Optional[str] = None

    # 1) 1クリックコピー対象（品番・JAN）
    if (not is_total_row) and (col in COPYABLE_CODE_COLS):
        if vs and vs not in ("-", "ー", "合計", "【合計】", "nan", "None"):
            copy_value = vs

    if is_total_row:
        return {"bg_css": bg_css, "bar_pct": bar_pct, "bar_color": bar_color, "copy_value": copy_value}

    # 2) 条件付きハイライト（前年比70%未満・粗利率基準割れ・在庫1ヶ月未満）
    if col in YOY_HIGHLIGHT_COLS:
        pct = parse_percent_value(val, vs)
        if pct is not None and pct < 70.0:
            bg_css = "background-color: #fee2e2;"
    elif col in MARGIN_HIGHLIGHT_COLS:
        pct = parse_percent_value(val, vs)
        if pct is not None:
            if pct < 10.0:
                bg_css = "background-color: #fee2e2;"
            elif pct < 20.0:
                bg_css = "background-color: #ffedd5;"
    elif col in STOCK_MONTH_COLS:
        num = _parse_first_number(val, vs)
        if num is not None and num < 1.0:
            bg_css = "background-color: #fee2e2;"
    elif col in STOCK_DAYS_COLS:
        num = _parse_first_number(val, vs)
        if num is not None:
            if num < 14.0:
                bg_css = "background-color: #fee2e2;"
            elif num < 30.0:
                bg_css = "background-color: #ffedd5;"
    elif col == "判定" and any(k in vs for k in ("確保割れ", "要発注", "取引消滅", "赤字")):
        bg_css = "background-color: #fee2e2;"

    # 3) Excel風データバー（金額・達成率）
    if not bg_css:
        if col in DATA_BAR_MONEY_COLS or col in DATA_BAR_PROFIT_COLS:
            if (
                isinstance(val, numbers.Real)
                and not isinstance(val, bool)
                and pd.notna(val)
                and math.isfinite(float(val))
                and float(val) > 0
                and max_val_in_col > 0
            ):
                bar_pct = max(2.0, min(100.0, (float(val) / float(max_val_in_col)) * 100.0))
                bar_color = "rgba(22, 163, 74, 0.13)" if col in DATA_BAR_PROFIT_COLS else "rgba(37, 99, 235, 0.11)"
        elif col in DATA_BAR_RATE_COLS:
            pct = parse_percent_value(val, vs)
            if pct is not None and pct > 0:
                bar_pct = max(2.0, min(100.0, pct))
                bar_color = "rgba(22, 163, 74, 0.16)" if pct >= 100.0 else "rgba(37, 99, 235, 0.13)"

    if bar_pct is not None and bar_color:
        bg_css = (
            f"background-image: linear-gradient(90deg, {bar_color} 0%, {bar_color} {bar_pct:.1f}%, "
            f"transparent {bar_pct:.1f}%, transparent 100%);"
        )

    return {
        "bg_css": bg_css,
        "bar_pct": bar_pct,
        "bar_color": bar_color,
        "copy_value": copy_value,
    }


def compute_column_max_positive(df_data: Optional[pd.DataFrame]) -> Dict[str, float]:
    """データバー対象列の最大正値マップを算出する。"""
    if df_data is None or df_data.empty:
        return {}
    out: Dict[str, float] = {}
    target_cols = DATA_BAR_MONEY_COLS | DATA_BAR_PROFIT_COLS
    for c in df_data.columns:
        if str(c).strip() not in target_cols:
            continue
        vals = pd.to_numeric(df_data[c], errors="coerce").dropna()
        vals = vals[vals > 0]
        if not vals.empty:
            out[c] = float(vals.max())
    return out


# =============================================================================
# 5. PC売上フィルター詳細条件バッジ集計
# =============================================================================
def count_active_sales_detail_filters(
    *,
    search_cust: str = "",
    search_prod: str = "",
    limit_val: Any = 50,
    exclude_smilekids: bool = False,
) -> int:
    """PC売上フィルター折りたたみ内の詳細条件が何件適用中かを数える。"""
    cnt = 0
    if str(search_cust or "").strip():
        cnt += 1
    if str(search_prod or "").strip():
        cnt += 1
    if limit_val not in (50, "50", None):
        cnt += 1
    if bool(exclude_smilekids):
        cnt += 1
    return cnt


def format_sales_detail_expander_label(active_cnt: int) -> str:
    """PC売上フィルターの折りたたみ見出し文字列を返す。"""
    n = max(0, int(active_cnt or 0))
    if n > 0:
        return f"🔍 詳細条件（{n}件適用中）"
    return "🔍 詳細条件（AND検索・表示件数・自社拠点除外・AI用.md出力）"
