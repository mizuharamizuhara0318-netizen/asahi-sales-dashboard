# -*- coding: utf-8 -*-
"""
完全無料コンシェルジュ（🧭 3秒ナビ＆AI相談）純粋Pythonコアエンジン
====================================================================
設計鉄則（Round 1〜5 確定版）：
  1. `import streamlit` 厳禁（完全純粋Python・0.1秒以内インポート・副作用ゼロ）。
  2. 外部アプリやデータ照会・試算関数はすべて `tool_registry` でDI注入（循環import物理防止）。
  3. 辞書は `Path(__file__).resolve().parent / "synonym_map.json"` で相対解決。
  4. 柱①（85%・0円0.2秒ローカル頭脳）：8段階逐次マスキング抽出・概念＋2-gram曖昧検索・
     P1〜P4横断お節介警告（最大2件＆当日スヌーズ）・2〜3往復構造化ドリルダウン。
  5. 柱②（15%・無料Gemini Web往復ブリッジ）：nda_strict物理ロック・社外秘NG語ブロック・
     `{{CLIENT_A}}` 仮名置換→`rehydrate_text()`自動復元・3段寛容パーサー（例外ゼロ）。
  6. 社外④（partner_portal_app.py）からのimportを禁止し、社内①〜③専用とする。
"""
from __future__ import annotations

import calendar
import copy
import functools
import json
import re
import unicodedata
import uuid
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Callable

# =========================================================================
# 1. 統一データ契約（ConciergeResponse ＆ ConciergeApplyBundle）
# =========================================================================
@dataclass
class FactCard:
    title: str
    metrics: list[tuple[str, str]]
    tone: str = "neutral"  # "neutral" | "ok" | "warn" | "danger" | "info"
    footnote: str = ""


@dataclass
class CandidateItem:
    slot: str  # "sku" | "customer" | "proposal"
    item_id: str
    label: str
    sub_label: str
    thumb_b64: str = ""
    meta: dict[str, Any] = field(default_factory=dict)


@dataclass
class NextChip:
    label: str
    action_id: str
    params: dict[str, Any] = field(default_factory=dict)


@dataclass
class DraftAction:
    draft_id: str
    action_type: str  # "reserve_stock" | "add_deadline" | "add_tip" | "log_lost" | "update_bom" | "check_evidence" | "save_my_idea" | "set_recommend_reason"
    target_app: str   # "ops_counter" | "oem_studio" | "dashboard"
    title: str
    fields: dict[str, Any] = field(default_factory=dict)
    missing_fields: list[str] = field(default_factory=list)
    alt_choices: dict[str, list[Any]] = field(default_factory=dict)
    checked_default: bool = True
    note: str = ""


@dataclass
class DeepLink:
    label: str
    app_key: str  # "dashboard" | "ops_counter" | "oem_studio"
    query_params: dict[str, str] = field(default_factory=dict)


@dataclass
class BridgeSeed:
    mode: str  # "ideation" | "client_email" | "copywriting"
    masked_prompt: str
    mask_map: dict[str, dict[str, Any]] = field(default_factory=dict)
    blocked_reasons: list[str] = field(default_factory=list)
    title: str = ""


@dataclass
class WarningItem:
    warning_id: str
    warning_type: str
    target_id: str
    priority: int  # 1..4
    tone: str      # "danger" | "warn" | "info" | "neutral"
    message: str


@dataclass
class ConciergeResponse:
    intent_id: str
    handled_by: str
    confidence: str  # "high" | "medium" | "low"
    answer_md: str
    fact_cards: list[FactCard] = field(default_factory=list)
    warnings: list[WarningItem] = field(default_factory=list)
    overflow_warnings: list[WarningItem] = field(default_factory=list)
    disambiguation: list[CandidateItem] = field(default_factory=list)
    next_chips: list[NextChip] = field(default_factory=list)
    draft_actions: list[DraftAction] = field(default_factory=list)
    deep_links: list[DeepLink] = field(default_factory=list)
    nda_blocked: bool = False
    bridge_seed: BridgeSeed | None = None


@dataclass
class ConciergeApplyItem:
    draft_id: str
    action_type: str
    target_app: str
    fields: dict[str, Any] = field(default_factory=dict)
    expected_rev: int | None = None


@dataclass
class ConciergeApplyBundle:
    bundle_id: str
    screen_key: str
    created_at: str
    items: list[ConciergeApplyItem] = field(default_factory=list)


@dataclass
class ApplyFailedItem:
    item: ConciergeApplyItem
    error_reason: str


@dataclass
class ApplyReport:
    bundle_id: str
    applied_items: list[ConciergeApplyItem] = field(default_factory=list)
    failed_items: list[ApplyFailedItem] = field(default_factory=list)
    skipped_duplicate: bool = False


# =========================================================================
# 2. 同義語辞書＆3段階曖昧検索（Path(__file__)相対解決・0円・数MB）
# =========================================================================
_SYNONYM_PATH = Path(__file__).resolve().parent / "synonym_map.json"
_STOP_PARTICLES_RE = re.compile(r"(?:の|を|に|へ|が|は|で|と|や|も|やつ|もの|これ|それ|あれ|こないだ|ください|下さい|お願い|します|して|しといて)")


@functools.lru_cache(maxsize=1)
def load_synonym_map() -> list[dict[str, Any]]:
    """core/synonym_map.json を Path(__file__) 基準で読み込む。"""
    if _SYNONYM_PATH.exists():
        try:
            data = json.loads(_SYNONYM_PATH.read_text(encoding="utf-8"))
            groups = data.get("groups", [])
            if isinstance(groups, list):
                return groups
        except Exception:
            pass
    return []


def _norm(text: str) -> str:
    return unicodedata.normalize("NFKC", str(text or "")).strip().lower()


def _extract_concepts(text: str, groups: list[dict[str, Any]] | None = None) -> set[str]:
    nt = _norm(text)
    if not nt:
        return set()
    grps = groups if groups is not None else load_synonym_map()
    matched: set[str] = set()
    for g in grps:
        words = list(g.get("canonical", [])) + list(g.get("colloquial", []))
        for w in words:
            nw = _norm(w)
            if nw and nw in nt:
                matched.add(str(g["concept"]))
                break
    return matched


def _bigrams(text: str) -> set[str]:
    cleaned = _STOP_PARTICLES_RE.sub("", _norm(text))
    cleaned = re.sub(r"[\s　・、。,.!！?？()（）【】\[\]「」\-_/]+", "", cleaned)
    if len(cleaned) < 2:
        return {cleaned} if cleaned else set()
    return {cleaned[i : i + 2] for i in range(len(cleaned) - 1)}


def fuzzy_search_catalog(
    query: str,
    catalog_items: list[dict[str, Any]],
    spec_hints: list[str] | None = None,
    max_results: int = 4,
    unmatched_logger: Callable[[str], None] | None = None,
) -> list[tuple[dict[str, Any], float]]:
    """
    3段階スコアリングによる日本語あいまい商品検索：
      1. 完全／前方／部分一致（+100点）
      2. 概念グループ一致（+35点 × 一致グループ数）
      3. 助詞除外2-gram一致率（+0〜25点）＋ spec_hints ボーナス（+20点）
    """
    nq = _norm(query)
    if not nq and not spec_hints:
        return []
    groups = load_synonym_map()
    q_concepts = _extract_concepts(nq, groups)
    q_bg = _bigrams(nq)
    hints_norm = [_norm(h) for h in (spec_hints or []) if _norm(h)]

    scored: list[tuple[dict[str, Any], float]] = []
    for item in catalog_items:
        sku = _norm(item.get("sku", ""))
        name = _norm(item.get("name") or item.get("public_name") or "")
        cat = _norm(item.get("cat", ""))
        feat = _norm(item.get("short_feature") or item.get("feature") or item.get("alt_note") or "")
        blob = f"{sku} {name} {cat} {feat}"

        score = 0.0
        if nq:
            if sku and (nq == sku or sku in nq):
                score += 120.0
            elif name and (nq in name or (len(nq) >= 3 and name in nq)):
                score += 100.0

        # 概念グループ一致
        item_concepts = _extract_concepts(blob, groups)
        common_c = q_concepts & item_concepts
        if common_c:
            score += 35.0 * len(common_c)

        # 2-gram 一致率
        if q_bg:
            i_bg = _bigrams(blob)
            if i_bg:
                overlap = len(q_bg & i_bg) / max(1, len(q_bg))
                score += 25.0 * overlap

        # スペック語ヒント（例：50回・10回・10年・6L）
        for hn in hints_norm:
            if hn in blob:
                score += 20.0

        if score >= 18.0:
            scored.append((item, round(score, 2)))

    scored.sort(key=lambda x: x[1], reverse=True)
    if not scored and unmatched_logger and nq:
        # 機密混入を防ぐため数字・英数品番を除去した一般語のみログ通知
        safe_q = re.sub(r"[A-Za-z0-9\-_]+", "", nq).strip()
        if len(safe_q) >= 2:
            try:
                unmatched_logger(safe_q[:24])
            except Exception:
                pass
    return scored[:max_results]


# =========================================================================
# 3. 8段階逐次マスキング抽出パイプライン（雑メモ・LINE丸投げ 8割自動先入れ）
# =========================================================================
_SKU_RE = re.compile(r"(?<![A-Z0-9])[A-Z]{2,4}-\d{2,5}[A-Z]?(?![A-Z0-9])")
_SPEC_RE = re.compile(
    r"(?:\d+回分?|\d+年(?:保存|保証)?|\d+(?:\.\d+)?(?:ml|ML|L|l|g|kg|cm|mm|m|pt|W|V|時間|日分|人用)|単[1-4](?:電池)?|[AB][3-6](?:サイズ)?)"
)
_PRICE_RE = re.compile(r"(?:[¥￥]\s*(\d{2,7})|(\d{2,7})\s*円)")
_QTY_RE = re.compile(r"(\d{1,6})\s*(ケース|c/s|cs|個|セット|台|本|箱|点|枚|袋|ヶ)", re.IGNORECASE)
_DOW_MAP = {"月": 0, "火": 1, "水": 2, "木": 3, "金": 4, "土": 5, "日": 6}
_NEGATION_RE = re.compile(r"(?:不要|いらない|要らない|なし|無し|キャンセル|見送り不要|不要です)")
_UNCERTAIN_RE = re.compile(r"(?:かも|確認|予定|検討|未定|たぶん|おそらく|\?|？)")
_REJECT_PRICE_RE = re.compile(r"(?:高い|高すぎ|NG|無理|断られ|オーバー|厳しい|届かず|超え)")
_TARGET_PRICE_RE = re.compile(r"(?:なら|希望|目標|予算|いけそう|以内|まで|くらい|ぐらい|狙い|でOK|でオッケー)")


def _shift_weekend_to_prev_friday(d: date) -> date:
    if d.weekday() == 5:
        return d - timedelta(days=1)
    if d.weekday() == 6:
        return d - timedelta(days=2)
    return d


def _first_business_day_next_month(base: date) -> date:
    if base.month == 12:
        d = date(base.year + 1, 1, 1)
    else:
        d = date(base.year, base.month + 1, 1)
    while d.weekday() >= 5:
        d += timedelta(days=1)
    return d


def _last_business_day_of_month(base: date) -> date:
    last_day = calendar.monthrange(base.year, base.month)[1]
    d = date(base.year, base.month, last_day)
    while d.weekday() >= 5:
        d -= timedelta(days=1)
    return d


def _extract_dates_sequential(text: str, base_date: date) -> tuple[str, list[dict[str, Any]]]:
    """
    相対日付・絶対日付を抽出＆マスクする。
    ・週基準は月曜始まり翌週（今週月曜 + 7日 + 曜日オフセット）で統一。
    ・M/D で基準日より過去になる場合は翌年へ自動繰上。
    ・締切用途のため土日該当日は前金曜シフト値（shifted_iso）も同時保持。
    """
    found: list[dict[str, Any]] = []
    cur = text

    def _record(raw: str, dt: date, is_deadline_shift: bool = True) -> str:
        eff = _shift_weekend_to_prev_friday(dt) if is_deadline_shift else dt
        found.append({
            "raw": raw,
            "iso": eff.isoformat(),
            "orig_iso": dt.isoformat(),
            "shifted": (eff != dt),
        })
        return " " * len(raw)

    # 1) YYYY/M/D or YYYY-M-D
    def _sub_ymd(m: re.Match) -> str:
        try:
            dt = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            return _record(m.group(0), dt)
        except ValueError:
            return m.group(0)
    cur = re.sub(r"(20\d{2})[/\-年](\d{1,2})[/\-月](\d{1,2})日?", _sub_ymd, cur)

    # 2) M/D or M月D日（基準日より過去なら翌年繰上）
    def _sub_md(m: re.Match) -> str:
        try:
            mo, dy = int(m.group(1)), int(m.group(2))
            dt = date(base_date.year, mo, dy)
            if dt < base_date:
                dt = date(base_date.year + 1, mo, dy)
            return _record(m.group(0), dt)
        except ValueError:
            return m.group(0)
    cur = re.sub(r"(?<!\d)(\d{1,2})[/月](\d{1,2})日?(?!\d)", _sub_md, cur)

    # 3) 来週<曜> / 今週<曜>（月曜始まり基準）
    this_monday = base_date - timedelta(days=base_date.weekday())
    def _sub_rel_wk(m: re.Match) -> str:
        prefix, dow_ch = m.group(1), m.group(2)
        off = _DOW_MAP[dow_ch]
        dt = (this_monday + timedelta(days=7 + off)) if prefix == "来週" else (this_monday + timedelta(days=off))
        if prefix == "今週" and dt < base_date:
            dt += timedelta(days=7)
        return _record(m.group(0), dt)
    cur = re.sub(r"(来週|今週)(?:の)?([月火水木金土日])(?:曜(?:日)?)?", _sub_rel_wk, cur)

    # 4) 固定相対表現（明日 / 明後日 / 週明け / 来月頭 / 月末）
    rel_patterns: list[tuple[str, Callable[[], date]]] = [
        (r"明後日|あさって", lambda: base_date + timedelta(days=2)),
        (r"明日|あした", lambda: base_date + timedelta(days=1)),
        (r"週明け", lambda: this_monday + timedelta(days=7)),
        (r"来月頭|来月初旬|来月はじめ", lambda: _first_business_day_next_month(base_date)),
        (r"今月末|月末", lambda: _last_business_day_of_month(base_date)),
    ]
    for pat, fn in rel_patterns:
        def _sub_fixed(m: re.Match, _fn: Callable[[], date] = fn) -> str:
            return _record(m.group(0), _fn())
        cur = re.sub(pat, _sub_fixed, cur)

    return cur, found


def _strip_corp_suffix(name: str) -> str:
    return re.sub(r"(?:株式会社|有限会社|合同会社|\(株\)|（株）|様|御中|殿)", "", str(name or "")).strip()


def parse_free_memo_slots(
    raw_text: str,
    catalog_items: list[dict[str, Any]],
    customer_names: list[str] | None = None,
    base_date: date | None = None,
    unmatched_logger: Callable[[str], None] | None = None,
) -> dict[str, Any]:
    """
    Round 2 確定：8段階逐次マスキング抽出パイプライン。
    誤認しやすいトークンから順に抜き、元テキストからマスクしてから次を抜く。
    """
    today = base_date or date.today()
    # Step 1: NFKC正規化＋数値内カンマ除去
    norm_full = unicodedata.normalize("NFKC", str(raw_text or "")).strip()
    work = re.sub(r"(\d),(\d)", r"\1\2", norm_full)

    # Step 2: 品番の先行抽出＆マスク
    exact_skus: list[str] = []
    def _sub_sku(m: re.Match) -> str:
        s = m.group(0).upper()
        if s not in exact_skus:
            exact_skus.append(s)
        return " " * len(m.group(0))
    work = _SKU_RE.sub(_sub_sku, work)

    # Step 3: 仕様数値（スペック語：50回・10年・500ml・単3等）の先行退避＆マスク
    spec_hints: list[str] = []
    def _sub_spec(m: re.Match) -> str:
        spec_hints.append(m.group(0))
        return " " * len(m.group(0))
    work = _SPEC_RE.sub(_sub_spec, work)

    # Step 4: 日付の抽出＆マスク
    work, dates = _extract_dates_sequential(work, today)

    # Step 5: 金額の抽出＆マスク（前後10〜14文字で target / rejected 役割スコアリング）
    prices: list[dict[str, Any]] = []
    def _sub_price(m: re.Match) -> str:
        val = int(m.group(1) or m.group(2))
        s_idx = max(0, m.start() - 12)
        e_idx = min(len(work), m.end() + 14)
        ctx = work[s_idx:e_idx]
        role = "neutral"
        if _REJECT_PRICE_RE.search(ctx):
            role = "rejected"
        elif _TARGET_PRICE_RE.search(ctx):
            role = "target"
        prices.append({"value": val, "role": role, "raw": m.group(0)})
        return " " * len(m.group(0))
    work = _PRICE_RE.sub(_sub_price, work)

    # Step 6: 単位付き数量のみ抽出＆マスク（裸の数字は絶対に数量にしない！）
    qty_info: dict[str, Any] = {"qty_raw": "", "qty_num": None, "qty_unit": "", "converted_pcs": None}
    m_qty = _QTY_RE.search(work)
    if m_qty:
        q_num = int(m_qty.group(1))
        u_raw = m_qty.group(2).lower()
        u_type = "case" if u_raw in ("ケース", "c/s", "cs") else "pcs"
        qty_info = {"qty_raw": m_qty.group(0), "qty_num": q_num, "qty_unit": u_type, "converted_pcs": (q_num if u_type == "pcs" else None)}
        work = work[: m_qty.start()] + (" " * (m_qty.end() - m_qty.start())) + work[m_qty.end() :]

    # Step 7: 得意先の最長一致抽出
    customer_hit = ""
    cands_cust: list[tuple[str, str]] = []
    for cname in (customer_names or []):
        stripped = _strip_corp_suffix(cname)
        if stripped:
            cands_cust.append((cname, stripped))
    # 文字数の長い順で照合（関西生協 に 生協 が先に当たる誤爆防止）
    cands_cust.sort(key=lambda x: len(x[1]), reverse=True)
    for full_c, short_c in cands_cust:
        if short_c in work:
            customer_hit = full_c
            work = work.replace(short_c, " " * len(short_c), 1)
            break
    # マスタ未登録でも「〇〇自治体 / 〇〇生協 / 〇〇ホームセンター / 〇〇株式会社 / 〇〇商事」等を拾う（マスク済workから先頭助詞を除外）
    if not customer_hit:
        m_cust_fb = re.search(
            r"(?:^|[\s、。,\nにへをはがで])([^\s、。,\nにへをはがで]{2,14}(?:自治体|生協|ホームセンター|商事|株式会社|サービス|病院|学校|管理組合|ドラッグストア))",
            work,
        )
        if m_cust_fb:
            customer_hit = m_cust_fb.group(1)

    # Step 8: 残余テキストの句読点節分割 → 曖昧SKU検索 ＋ 節単位の意図・否定・推測判定
    clauses = [c.strip() for c in re.split(r"[。、\n]+", norm_full) if c.strip()]
    intents: dict[str, dict[str, Any]] = {}

    intent_rules = [
        ("reserve_stock", r"(?:確保|取り置き|押さえ|とってお|発送|出荷)"),
        ("add_deadline", r"(?:までに|締切|期限|提出|サンプル)"),
        ("check_evidence", r"(?:試験書|試験成績書|抗菌試験|消臭試験|エビデンス|仕様書)"),
        ("add_tip", r"(?:なら|白無地|帯|いけそう|ワザ|工夫|安く|円引|下げ)"),
        ("log_lost", r"(?:高い|高すぎ|見送り|失注|断られ|価格NG|負け)"),
    ]
    for cl in clauses:
        is_neg = bool(_NEGATION_RE.search(cl))
        is_unc = bool(_UNCERTAIN_RE.search(cl))
        for ikey, ipat in intent_rules:
            if re.search(ipat, cl):
                if is_neg:
                    intents.pop(ikey, None)
                    continue
                prev = intents.get(ikey)
                intents[ikey] = {
                    "clause": cl,
                    "checked_default": (False if is_unc else (prev["checked_default"] if prev else True)),
                    "uncertain": is_unc,
                }

    # 品番確定 or 曖昧候補（disambiguation）
    cat_by_sku = {str(x.get("sku", "")).upper(): x for x in catalog_items}
    matched_sku_item: dict[str, Any] | None = None
    disamb_candidates: list[CandidateItem] = []

    if exact_skus and exact_skus[0] in cat_by_sku:
        matched_sku_item = cat_by_sku[exact_skus[0]]
    else:
        # 残余テキスト＋スペックヒントで3段階曖昧検索
        fuzzy_q = re.sub(r"\s+", " ", work).strip()
        fuzzy_hits = fuzzy_search_catalog(fuzzy_q, catalog_items, spec_hints=spec_hints, max_results=4, unmatched_logger=unmatched_logger)
        if len(fuzzy_hits) == 1 and fuzzy_hits[0][1] >= 80.0:
            matched_sku_item = fuzzy_hits[0][0]
        elif fuzzy_hits:
            for item, _sc in fuzzy_hits:
                disamb_candidates.append(
                    CandidateItem(
                        slot="sku",
                        item_id=str(item.get("sku", "")),
                        label=str(item.get("name") or item.get("public_name") or item.get("sku", "")),
                        sub_label=str(item.get("short_feature") or item.get("alt_note") or item.get("cat", ""))[:42],
                        thumb_b64=str(item.get("thumb_b64", "")),
                        meta={"case_qty": int(item.get("case_qty", 0) or 0)},
                    )
                )

    # SKU1件確定＋ケース単位のときのみ自動個数換算
    if matched_sku_item and qty_info["qty_unit"] == "case" and qty_info["qty_num"]:
        cq = int(matched_sku_item.get("case_qty", 0) or 0)
        if cq > 0:
            qty_info["converted_pcs"] = int(qty_info["qty_num"]) * cq
            qty_info["case_qty"] = cq

    # 価格スロット確定（target優先・alt_choicesに全候補保持）
    target_price = next((p["value"] for p in prices if p["role"] == "target"), None)
    rejected_price = next((p["value"] for p in prices if p["role"] == "rejected"), None)
    if target_price is None and prices:
        neutrals = [p["value"] for p in prices if p["role"] == "neutral"]
        target_price = neutrals[0] if neutrals else None
    all_price_vals = list(dict.fromkeys(([target_price] if target_price else []) + [p["value"] for p in prices]))

    # 仮登録カード（DraftAction）を最大4枚生成
    drafts: list[DraftAction] = []
    first_date = dates[0] if dates else None
    sku_val = str(matched_sku_item.get("sku", "")) if matched_sku_item else (exact_skus[0] if exact_skus else "")
    sku_name = str(matched_sku_item.get("name", sku_val)) if matched_sku_item else sku_val

    # 1) 確保予約カード
    if "reserve_stock" in intents:
        miss = []
        if not customer_hit:
            miss.append("customer")
        if not sku_val:
            miss.append("sku")
        if qty_info["converted_pcs"] is None:
            miss.append("qty")
        if not first_date:
            miss.append("ship_date")
        drafts.append(
            DraftAction(
                draft_id=f"drf_rsv_{uuid.uuid4().hex[:6]}",
                action_type="reserve_stock",
                target_app="ops_counter",
                title="📦 確保予約・発送予定の仮登録",
                fields={
                    "customer": customer_hit,
                    "sku": sku_val,
                    "item_name": sku_name,
                    "qty": qty_info["converted_pcs"],
                    "qty_raw": qty_info["qty_raw"],
                    "qty_unit": qty_info["qty_unit"],
                    "qty_num": qty_info["qty_num"],
                    "ship_date": first_date["iso"] if first_date else "",
                    "date_note": f"※『{first_date['raw']}』から自動解釈" if first_date else "",
                    "memo": norm_full[:60],
                },
                missing_fields=miss,
                checked_default=intents["reserve_stock"]["checked_default"],
                note="確認要（推測表現あり）" if intents["reserve_stock"]["uncertain"] else "",
            )
        )

    # 2) 提出締切カード
    if "add_deadline" in intents:
        miss = []
        if not first_date:
            miss.append("due_date")
        if qty_info["converted_pcs"] is None and not exact_skus:
            miss.append("qty")
        drafts.append(
            DraftAction(
                draft_id=f"drf_due_{uuid.uuid4().hex[:6]}",
                action_type="add_deadline",
                target_app="oem_studio",
                title="⭐ 提出締切・タスクの仮登録",
                fields={
                    "customer": customer_hit,
                    "due_date": first_date["iso"] if first_date else "",
                    "date_note": f"※『{first_date['raw']}』から自動解釈" if first_date else "",
                    "note": intents["add_deadline"]["clause"][:50],
                    "qty": qty_info["converted_pcs"],
                    "target_price": target_price,
                    "rejected_price": rejected_price,
                },
                missing_fields=miss,
                alt_choices=({"target_price": all_price_vals} if len(all_price_vals) >= 2 else {}),
                checked_default=intents["add_deadline"]["checked_default"],
                note="確認要（推測表現あり）" if intents["add_deadline"]["uncertain"] else "",
            )
        )

    # 3) 3秒ワザ候補カード
    if "add_tip" in intents:
        drafts.append(
            DraftAction(
                draft_id=f"drf_tip_{uuid.uuid4().hex[:6]}",
                action_type="add_tip",
                target_app="oem_studio",
                title="💡 社内3秒ワザ候補（原価・提案の知恵）",
                fields={
                    "customer": customer_hit,
                    "tip_text": intents["add_tip"]["clause"][:80],
                    "target_price": target_price,
                    "rejected_price": rejected_price,
                    "spec_hints": spec_hints,
                },
                missing_fields=(["qty"] if qty_info["converted_pcs"] is None else []),
                alt_choices=({"target_price": all_price_vals} if len(all_price_vals) >= 2 else {}),
                checked_default=intents["add_tip"]["checked_default"],
            )
        )

    # 4) 試験書確認カード
    if "check_evidence" in intents:
        drafts.append(
            DraftAction(
                draft_id=f"drf_ev_{uuid.uuid4().hex[:6]}",
                action_type="check_evidence",
                target_app="oem_studio",
                title="📄 試験成績書・仕様書の有無確認",
                fields={
                    "sku": sku_val,
                    "query_clause": intents["check_evidence"]["clause"][:60],
                },
                missing_fields=[],
                checked_default=intents["check_evidence"]["checked_default"],
                note="確認要（『かも』等の推測表現）" if intents["check_evidence"]["uncertain"] else "",
            )
        )

    # 5) 見送り理由メモ（枠に空きがある場合）
    if "log_lost" in intents and len(drafts) < 4 and "add_tip" not in intents:
        drafts.append(
            DraftAction(
                draft_id=f"drf_lost_{uuid.uuid4().hex[:6]}",
                action_type="log_lost",
                target_app="oem_studio",
                title="📦 価格NG・見送り理由メモ",
                fields={
                    "customer": customer_hit,
                    "reasons": ["価格NG"],
                    "memo": intents["log_lost"]["clause"][:70],
                    "rejected_price": rejected_price,
                },
                missing_fields=[],
                checked_default=intents["log_lost"]["checked_default"],
            )
        )

    return {
        "exact_skus": exact_skus,
        "spec_hints": spec_hints,
        "dates": dates,
        "prices": prices,
        "target_price": target_price,
        "rejected_price": rejected_price,
        "alt_price_choices": all_price_vals,
        "qty_info": qty_info,
        "customer": customer_hit,
        "intents": intents,
        "matched_sku_item": matched_sku_item,
        "disambiguation": disamb_candidates,
        "draft_actions": drafts[:4],
    }


def apply_candidate_sku_to_drafts(
    drafts: list[DraftAction],
    sku: str,
    item_name: str,
    case_qty: int = 0,
) -> list[DraftAction]:
    """曖昧候補からSKUが1タップ確定された瞬間に、仮カードのSKUとケース自動換算を完了させる。"""
    updated: list[DraftAction] = []
    for d in drafts:
        dc = copy.deepcopy(d)
        dc.fields["sku"] = sku
        dc.fields["item_name"] = item_name
        if "sku" in dc.missing_fields:
            dc.missing_fields.remove("sku")
        if dc.fields.get("qty_unit") == "case" and dc.fields.get("qty_num") and case_qty > 0:
            dc.fields["qty"] = int(dc.fields["qty_num"]) * int(case_qty)
            dc.fields["case_qty"] = int(case_qty)
            dc.fields["qty_conv_note"] = f"{dc.fields['qty_num']}ケース（＝{dc.fields['qty']}個／{case_qty}入）"
            if "qty" in dc.missing_fields:
                dc.missing_fields.remove("qty")
        updated.append(dc)
    return updated


# =========================================================================
# 4. アプリ横断お節介警告（P1〜P4 厳格しきい値・最大2件・当日スヌーズ）
# =========================================================================
def evaluate_cross_warnings(
    screen_key: str,
    cross_signals: dict[str, Any],
    dismissed_keys: set[tuple[str, str]] | None = None,
    max_visible: int = 2,
) -> tuple[list[WarningItem], list[WarningItem]]:
    """
    オオカミ少年防止の厳格ルール（P1→P4優先度順・最大2件キャップ・スヌーズ除外）。
    cross_signals には各アプリ側が抽出した軽量辞書リストのみを渡す。
    """
    dismissed = dismissed_keys or set()
    raw_items: list[WarningItem] = []

    # P1: 欠品危機（残<=14日 かつ 直近出荷/確保あり）
    for s in cross_signals.get("stockout_risks", []):
        days_left = int(s.get("days_left", 999))
        has_demand = bool(s.get("has_recent_or_reserved", True))
        if days_left <= 14 and has_demand:
            tid = str(s.get("sku", ""))
            raw_items.append(WarningItem(
                warning_id=f"p1_stockout_{tid}", warning_type="stockout", target_id=tid, priority=1, tone="danger",
                message=f"🔴 欠品危機：{s.get('name') or tid} は予測残 {days_left}日（フリー{s.get('free_stock', 0):,}個／確保中{s.get('reserved_qty', 0):,}個）",
            ))

    # P1: 期限超過（発注リミット < 今日 または 確保発送期限 < 今日）
    for ov in cross_signals.get("overdue_items", []):
        tid = str(ov.get("id", ""))
        raw_items.append(WarningItem(
            warning_id=f"p1_overdue_{tid}", warning_type="overdue", target_id=tid, priority=1, tone="danger",
            message=f"🔴 期限超過：{ov.get('label', tid)}（期限 {ov.get('due_date', '')} を超過中）",
        ))

    # P2: ゾンビ特値（目標比 -3.0pt超悪化 または 15%未満）
    if screen_key in ("dashboard", "ops_counter", "oem_parts", "oem_set", "inventory_rescue"):
        for zb in cross_signals.get("zombie_prices", []):
            drop_pt = float(zb.get("margin_drop_pt", 0.0))
            cur_m = float(zb.get("cur_margin_pct", 100.0))
            if drop_pt >= 3.0 or cur_m < 15.0:
                tid = str(zb.get("id") or zb.get("sku", ""))
                raw_items.append(WarningItem(
                    warning_id=f"p2_zombie_{tid}", warning_type="zombie_price", target_id=tid, priority=2, tone="warn",
                    message=f"🟠 ゾンビ特値：{zb.get('customer', '')}×{zb.get('sku', '')} 粗利率 {cur_m:.1f}%（-{drop_pt:.1f}pt悪化）",
                ))

        # P2: 過去18ヶ月以内の見送りヒット
        for lp in cross_signals.get("past_lost_hits", []):
            if int(lp.get("months_ago", 99)) <= 18:
                tid = str(lp.get("proposal_id", ""))
                rs = "・".join(lp.get("lost_reasons", []))
                raw_items.append(WarningItem(
                    warning_id=f"p2_lost_{tid}", warning_type="past_lost", target_id=tid, priority=2, tone="warn",
                    message=f"🟠 過去見送りあり：{lp.get('customer', '')}（理由：{rs or '要確認'}／{lp.get('lost_memo', '')[:26]}）",
                ))

        # P2: 黒塗り未登録
        for ev in cross_signals.get("unmasked_evidences", []):
            tid = str(ev.get("evidence_id", ""))
            raw_items.append(WarningItem(
                warning_id=f"p2_mask_{tid}", warning_type="unmasked_evidence", target_id=tid, priority=2, tone="warn",
                message=f"🟠 黒塗り版未登録：{ev.get('title', tid)}（社外ZIPから自動除外中）",
            ))

    # P3: 滞留在庫レスキュー（滞留90日超 or 在庫月数6ヶ月超 かつ 原価マイナス <= -10円）
    if screen_key in ("dashboard", "oem_parts", "oem_set", "inventory_rescue"):
        for stg in cross_signals.get("stagnant_matches", []):
            idle_d = int(stg.get("idle_days", 0))
            inv_m = float(stg.get("stock_months", 0.0))
            cost_delta = float(stg.get("cost_delta", 0.0))
            if (idle_d >= 90 or inv_m >= 6.0) and cost_delta <= -10.0:
                tid = str(stg.get("sku", ""))
                raw_items.append(WarningItem(
                    warning_id=f"p3_stag_{tid}", warning_type="stagnant_swap", target_id=tid, priority=3, tone="info",
                    message=f"💡 滞留在庫レスキュー：同区分の『{stg.get('name', tid)}』（滞留{idle_d}日）へ差替で原価 {int(cost_delta):+d}円＆現金化",
                ))

        # P3: サイレント離脱（平均周期1.6倍超 かつ 45日以上未発注）
        for ch in cross_signals.get("silent_churns", []):
            ratio = float(ch.get("delay_ratio", 0.0))
            elapsed = int(ch.get("elapsed_days", 0))
            if ratio >= 1.6 and elapsed >= 45:
                tid = str(ch.get("sku", ""))
                raw_items.append(WarningItem(
                    warning_id=f"p3_churn_{tid}", warning_type="silent_churn", target_id=tid, priority=3, tone="info",
                    message=f"💡 サイレント離脱予兆：{ch.get('customer', '')} の {tid} が {elapsed}日無注文（平均周期の{ratio:.1f}倍）",
                ))

    # P4: 季節ピーク仕込み（3〜5ヶ月前・緊急画面では出さない）
    if screen_key in ("dashboard", "proposal_catalog"):
        for sp in cross_signals.get("seasonal_peaks", []):
            m_ahead = int(sp.get("months_ahead", 0))
            if 3 <= m_ahead <= 5:
                tid = str(sp.get("id", ""))
                raw_items.append(WarningItem(
                    warning_id=f"p4_season_{tid}", warning_type="seasonal_peak", target_id=tid, priority=4, tone="neutral",
                    message=f"🌸 仕込み時期：{sp.get('label', tid)} はピーク {m_ahead}ヶ月前です",
                ))

    # スヌーズ除外＆優先度昇順ソート
    filtered = [w for w in raw_items if (w.warning_type, w.target_id) not in dismissed]
    filtered.sort(key=lambda w: (w.priority, w.warning_id))
    return filtered[:max_visible], filtered[max_visible:]


# =========================================================================
# 5. 無料Gemini Web往復ブリッジ：社外秘物理遮断・仮名置換・復元・3段寛容パーサー
# =========================================================================
_BRIDGE_NG_PATTERNS = [
    (r"原価", "原価"),
    (r"仕入(?:先|価格|値)?", "仕入"),
    (r"粗利(?:率)?", "粗利"),
    (r"マージン", "マージン"),
    (r"掛率", "掛率"),
    (r"下代", "下代"),
    (r"特値", "特値"),
    (r"工場", "工場"),
    (r"\bMOQ\b", "MOQ"),
    (r"買切", "買切"),
    (r"0\d{1,4}-\d{1,4}-\d{3,4}", "電話番号"),
    (r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", "メールアドレス"),
    (r"(?:株式会社|有限会社|合同会社)[^\s、。]{1,12}", "実社名(法人格)"),
    (r"[^\s、。]{2,10}(?:株式会社|様|御中)", "実社名/敬称"),
]


def _split_base_and_honorific(name: str) -> tuple[str, str]:
    s = str(name or "").strip()
    for h in ("御中", "様", "殿", "さま"):
        if s.endswith(h):
            return s[: -len(h)].strip(), h
    return s, ""


def _abstract_price_band(price: float | int | None) -> str:
    if not price or float(price) <= 0:
        return "標準価格帯"
    p = int(round(float(price) / 500.0) * 500)
    return f"売価¥{max(500, p):,}帯"


def _abstract_qty_scale(qty: int | None) -> str:
    if not qty or int(qty) <= 0:
        return "中ロット規模"
    q = int(qty)
    if q < 300:
        return "小ロット（100〜300個規模）"
    if q < 1500:
        return "中ロット（500〜1,000個規模）"
    return "大ロット（3,000個以上規模）"


def scan_bridge_ng_words(user_note: str) -> list[str]:
    """無料Gemini Webへ外出しする前に、自由入力欄の社外秘・個人情報・実社名を厳格検閲する。"""
    txt = unicodedata.normalize("NFKC", str(user_note or ""))
    hits: list[str] = []
    for pat, label in _BRIDGE_NG_PATTERNS:
        if re.search(pat, txt, re.IGNORECASE):
            if label not in hits:
                hits.append(label)
    return hits


def build_gemini_bridge_seed(
    mode: str,
    context_packet: dict[str, Any],
    user_extra_note: str = "",
) -> tuple[bool, BridgeSeed | None]:
    """
    無料Gemini Web用の安全プロンプト＋仮名置換マップを生成する。
    ・nda_strict=True の場合は (True, None) を返し、UIでボタン自体を物理非表示にする。
    ・実品番・実原価・粗利・掛率・仕入先・実売上は1文字も載せずレンジ抽象化する。
    ・自由入力欄にNG語がある場合は blocked_reasons を埋めてコピーボタンを物理ロックする。
    """
    if bool(context_packet.get("nda_strict", False)):
        return True, None

    mask_map: dict[str, dict[str, Any]] = {}
    client_raw = str(context_packet.get("customer_name", "")).strip()
    staff_raw = str(context_packet.get("staff", "")).strip()
    item_raw = str(context_packet.get("item_category_label") or context_packet.get("title") or "防災用品").strip()
    # 実品番パターンが混じっていたら汎用名へ置換
    item_clean = _SKU_RE.sub("防災アイテム", item_raw)

    if client_raw:
        c_base, c_hon = _split_base_and_honorific(client_raw)
        mask_map["CLIENT_A"] = {"base": c_base, "honorific": c_hon or "様", "is_client": True}
    if staff_raw:
        s_base, _ = _split_base_and_honorific(staff_raw)
        mask_map["STAFF_A"] = {"base": s_base, "honorific": "", "is_client": False}
    mask_map["ITEM_A"] = {"base": item_clean, "honorific": "", "is_client": False}

    # 自由入力欄に既知の社名・担当者名が入っていた場合は先に自動仮名置換してからNG検閲
    safe_extra = unicodedata.normalize("NFKC", str(user_extra_note or "")).strip()
    for tok, meta in sorted(mask_map.items(), key=lambda kv: len(kv[1]["base"]), reverse=True):
        b = meta["base"]
        if b and len(b) >= 2:
            safe_extra = safe_extra.replace(f"{b}様", f"{{{{{tok}}}}}様").replace(f"{b}御中", f"{{{{{tok}}}}}御中").replace(b, f"{{{{{tok}}}}}")
    # 実品番も安全マスク
    safe_extra = _SKU_RE.sub("{{ITEM_A}}", safe_extra)

    blocked = scan_bridge_ng_words(safe_extra)

    price_band = _abstract_price_band(context_packet.get("target_sell_price"))
    qty_scale = _abstract_qty_scale(context_packet.get("target_sets"))
    issue_tags = "・".join(context_packet.get("issue_tags", [])) or "提案力強化"
    channel = str(context_packet.get("channel_hint") or "法人・生協向け")

    header_rule = "※ {{CLIENT_A}} {{STAFF_A}} {{ITEM_A}} 等の記号は変更せずそのまま出力してください。\n"
    ctx_block = (
        f"【前提条件（抽象化済）】\n"
        f"- 商材カテゴリ：{{{{ITEM_A}}}}\n"
        f"- 想定販路：{channel} ／ 規模：{qty_scale} ／ 目安：{price_band}\n"
        f"- 今回のテーマ・課題：{issue_tags}\n"
        + (f"- 追加メモ：{safe_extra}\n" if safe_extra else "")
    )

    if mode == "ideation":
        prompt = (
            f"{header_rule}\n{ctx_block}\n"
            "以下の形式をそのまま使って、売れる新企画・販路アレンジを3案出力してください（余計な前置き不要）：\n"
            "===案1===\n"
            "タイトル: （25字以内）\n"
            "想定販路: （生協 / 法人 / 量販 / EC）\n"
            "狙い: （2行以内）\n"
            "仕様の工夫:\n"
            "- 工夫1\n"
            "- 工夫2\n"
            "- 工夫3\n"
            "キャッチコピー: （1行）\n"
            "===案2===\n"
            "（同様）\n"
            "===案3===\n"
            "（同様）\n"
        )
        title = "💡 新企画・販路アレンジ3案（無料Gemini往復）"
    elif mode == "copywriting":
        prompt = (
            f"{header_rule}\n{ctx_block}\n"
            "以下の形式でバイヤー・カタログ向けのキャッチコピー＆訴求案を出力してください：\n"
            "===コピー一覧===\n"
            "1. （王道・安心訴求）\n"
            "2. （コスパ・導入しやすさ訴求）\n"
            "3. （現場メリット訴求）\n"
            "===推しポイント===\n"
            "- ポイント1\n"
            "- ポイント2\n"
            "- ポイント3\n"
        )
        title = "🏷️ キャッチコピー＆訴求案（無料Gemini往復）"
    else:
        prompt = (
            f"{header_rule}\n{ctx_block}\n"
            "以下の形式で、角が立たず丁寧でそのまま送れる営業メールを1通作成してください：\n"
            "===メール===\n"
            "件名: （1行）\n"
            "本文:\n"
            "{{CLIENT_A}}様\n"
            "（挨拶から結びまで。署名に {{STAFF_A}} を使用）\n"
            "===END===\n"
        )
        title = "✉️ 柔らか商談・フォローメール作成（無料Gemini往復）"

    return False, BridgeSeed(
        mode=mode,
        masked_prompt=prompt,
        mask_map=mask_map,
        blocked_reasons=blocked,
        title=title,
    )


def rehydrate_text(text: str, mask_map: dict[str, dict[str, Any]]) -> str:
    """
    Round 3 確定：Gemini返答内の {{CLIENT_A}} 等を安全復元する。
    ・長いトークン順（CLIENT_10 → CLIENT_1）で部分一致事故を防止。
    ・括弧揺れ（{{}} / {} / 【】 / [] / 「」 / （） / 裸）を全吸収。
    ・敬称重複（様様・御中様・様 さま）を100%除去。
    """
    out = str(text or "")
    for token in sorted(mask_map.keys(), key=len, reverse=True):
        meta = mask_map[token]
        base = str(meta.get("base", ""))
        hon = str(meta.get("honorific", ""))
        is_client = bool(meta.get("is_client", False))
        pat = re.compile(
            r"(?:\{\{?|[【\[「（(])?\s*"
            r"(?<![A-Z0-9_])" + re.escape(token) + r"(?![A-Z0-9_])"
            r"\s*(?:\}\}?|[】\]」）)])?"
            + (r"(?:\s*(様|御中|殿|さま))?" if is_client else "")
        )

        def _repl(m: re.Match, _b: str = base, _h: str = hon, _ic: bool = is_client) -> str:
            if _ic and m.lastindex and m.group(1):
                return f"{_b}{_h or m.group(1)}"
            return _b

        out = pat.sub(_repl, out)
    out = re.sub(r"(様|御中|殿)[\s　]*(?:様|御中|殿|さま)+", r"\1", out)
    return out


def parse_gemini_response(
    raw_text: str,
    mode: str,
    mask_map: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """
    Round 3 確定：厳密JSON禁止・返答丸ごと貼り付けOKの3段寛容パーサー（例外ゼロ保証）。
    Stage 1: 固定タグ（===案1=== / ===メール=== / ===コピー一覧===）
    Stage 2: Markdown見出し・件名行・箇条書きフォールバック
    Stage 3: 全文安全レスキュー（1枚のメモカードへ格納）
    """
    txt = str(raw_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    # コードフェンス剥離
    txt = re.sub(r"^```[a-zA-Z0-9_-]*\n", "", txt)
    txt = re.sub(r"\n```$", "", txt).strip()
    restored = rehydrate_text(txt, mask_map)
    if not restored:
        return {"parse_stage": 3, "mode": mode, "items": []}

    if mode == "client_email":
        # Stage 1: ===メール===
        m_blk = re.search(r"[=＝]{2,}\s*メール\s*[=＝]{2,}\s*([\s\S]*?)(?:[=＝]{2,}\s*END\s*[=＝]{2,}|$)", restored)
        chunk = m_blk.group(1).strip() if m_blk else restored
        m_subj = re.search(r"件名[:：]\s*(.+)", chunk)
        if m_blk and m_subj:
            subj = m_subj.group(1).strip()
            body = re.sub(r"^.*?件名[:：].*\n?", "", chunk, count=1, flags=re.DOTALL)
            body = re.sub(r"^\s*本文[:：]\s*\n?", "", body).strip()
            return {"parse_stage": 1, "mode": mode, "items": [{"subject": subj, "body": body or chunk}]}
        # Stage 2: Markdown / 件名行あり
        if m_subj:
            subj = m_subj.group(1).strip()
            body = chunk[m_subj.end() :].strip()
            body = re.sub(r"^\s*本文[:：]\s*\n?", "", body).strip()
            return {"parse_stage": 2, "mode": mode, "items": [{"subject": subj, "body": body or restored}]}
        # Stage 3: 全文レスキュー
        return {"parse_stage": 3, "mode": mode, "items": [{"subject": "ご提案のご案内", "body": restored}]}

    if mode == "copywriting":
        # Stage 1: ===コピー一覧===
        m_cp = re.search(r"[=＝]{2,}\s*コピー一覧\s*[=＝]{2,}\s*([\s\S]*?)(?:[=＝]{2,}|$)", restored)
        if m_cp:
            lines = [re.sub(r"^[\d]+[.\)．、]\s*|^[-・*]\s*", "", ln).strip() for ln in m_cp.group(1).splitlines() if ln.strip()]
            lines = [x for x in lines if x]
            if lines:
                return {"parse_stage": 1, "mode": mode, "items": [{"copy": x} for x in lines[:6]]}
        # Stage 2: 箇条書き／番号付き行
        bullets = [
            re.sub(r"^(?:[\d]+[.\)．、]|[-・*•])\s*", "", ln).strip()
            for ln in restored.splitlines()
            if re.match(r"^\s*(?:[\d]+[.\)．、]|[-・*•])\s+\S", ln)
        ]
        if bullets:
            return {"parse_stage": 2, "mode": mode, "items": [{"copy": x} for x in bullets[:6]]}
        # Stage 3: 全文レスキュー
        return {"parse_stage": 3, "mode": mode, "items": [{"copy": restored[:120], "body": restored}]}

    # mode == "ideation"
    # Stage 1: ===案1===
    parts = re.split(r"(?m)^[=＝]{2,}\s*案\d+\s*[=＝]{2,}\s*$", restored)
    if len(parts) >= 2:
        ideas = []
        for p in parts[1:]:
            blk = p.strip()
            if not blk:
                continue
            m_t = re.search(r"タイトル[:：]\s*(.+)", blk)
            m_c = re.search(r"想定販路[:：]\s*(.+)", blk)
            m_cp = re.search(r"キャッチコピー[:：]\s*(.+)", blk)
            ideas.append({
                "title": (m_t.group(1).strip() if m_t else blk.splitlines()[0][:28]),
                "channel": (m_c.group(1).strip() if m_c else "法人・生協"),
                "catch": (m_cp.group(1).strip() if m_cp else ""),
                "body": blk,
            })
        if ideas:
            return {"parse_stage": 1, "mode": mode, "items": ideas[:4]}

    # Stage 2: Markdown 見出し（## / ### / **案1**）
    md_blocks = re.split(r"(?m)^(?:#{1,3}\s+|\*\*(?:案\d+|アイデア\d+).*?\*\*)", restored)
    md_heads = re.findall(r"(?m)^(?:#{1,3}\s+(.+)|\*\*(.+?)\*\*)", restored)
    if len(md_blocks) >= 2 and md_heads:
        ideas = []
        for hd_tuple, body_blk in zip(md_heads, md_blocks[1:]):
            title = (hd_tuple[0] or hd_tuple[1] or "AI提案").strip()
            if body_blk.strip():
                ideas.append({"title": title[:30], "channel": "要確認", "catch": "", "body": f"{title}\n{body_blk.strip()}"})
        if ideas:
            return {"parse_stage": 2, "mode": mode, "items": ideas[:4]}

    # Stage 3: 全文安全レスキュー
    return {"parse_stage": 3, "mode": mode, "items": [{"title": "AI相談メモ（自動取込）", "channel": "メモ", "catch": "", "body": restored}]}


# =========================================================================
# 6. コンシェルジュ統合ルーター（柱① 0円ローカル対話 ＋ 柱② ブリッジ）
# =========================================================================
def route_concierge_turn(
    screen_key: str,
    user_text: str,
    context_packet: dict[str, Any],
    tool_registry: dict[str, Callable[..., Any]] | None = None,
    chip_action_id: str = "",
    chip_params: dict[str, Any] | None = None,
    dismissed_warnings: set[tuple[str, str]] | None = None,
    base_date: date | None = None,
    unmatched_logger: Callable[[str], None] | None = None,
) -> ConciergeResponse:
    """
    完全無料（0円）コンシェルジュの中核ルーター（副作用ゼロ・DI注入）。
    ・確定チップ（chip_action_id）がある場合は自然言語を再パースせず params で100%確定実行。
    ・自由文は 8段階逐次マスキング → 確定ツール（在庫/OEM/締切/雑メモ）→ 汎用ラッパー の順で処理。
    """
    tools = tool_registry or {}
    params = chip_params or {}
    today = base_date or date.today()
    cross_signals = context_packet.get("cross_signals", {})
    vis_warns, ov_warns = evaluate_cross_warnings(screen_key, cross_signals, dismissed_keys=dismissed_warnings)

    # --- A) 構造化チップの確定ディスパッチ（2〜3往復目も誤爆ゼロ！） ---
    if chip_action_id in ("open_bridge_ideation", "open_bridge_email", "open_bridge_copy"):
        b_mode = {"open_bridge_ideation": "ideation", "open_bridge_email": "client_email", "open_bridge_copy": "copywriting"}[chip_action_id]
        nda_blk, b_seed = build_gemini_bridge_seed(b_mode, context_packet, user_extra_note=str(params.get("extra_note", user_text)))
        if nda_blk:
            return ConciergeResponse(
                intent_id="bridge_nda_blocked", handled_by="bridge_guard", confidence="high",
                answer_md="🔒 この案件・企画は **NDA／社内秘厳格フラグ** が設定されているため、無料Gemini Web連携は物理ロックされています。",
                warnings=vis_warns, overflow_warnings=ov_warns, nda_blocked=True, bridge_seed=None,
            )
        return ConciergeResponse(
            intent_id=f"bridge_{b_mode}", handled_by="gemini_web_bridge", confidence="high",
            answer_md="✨ 社外秘を自動マスク＆抽象化した安全プロンプトを作成しました。**①コピー → ②Geminiを開く → 返答を貼り戻す**と社名等を自動復元します。",
            warnings=vis_warns, overflow_warnings=ov_warns, bridge_seed=b_seed,
        )

    if chip_action_id == "oem_improve_cost_lt" and "oem_diagnose" in tools:
        res = tools["oem_diagnose"](context_packet)
        return ConciergeResponse(
            intent_id="oem_improve_cost_lt", handled_by="oem_diagnose_tool", confidence="high",
            answer_md=res["answer_md"],
            fact_cards=res.get("fact_cards", []),
            warnings=vis_warns, overflow_warnings=ov_warns,
            next_chips=res.get("next_chips", [])[:3],
            draft_actions=res.get("draft_actions", [])[:4],
        )

    if chip_action_id == "sim_oem_swap" and "oem_sim_swap" in tools:
        res = tools["oem_sim_swap"](context_packet, params)
        return ConciergeResponse(
            intent_id="sim_oem_swap", handled_by="oem_sim_swap_tool", confidence="high",
            answer_md=res["answer_md"],
            fact_cards=res.get("fact_cards", []),
            warnings=vis_warns, overflow_warnings=ov_warns,
            next_chips=res.get("next_chips", [])[:3],
            draft_actions=res.get("draft_actions", [])[:4],
        )

    if chip_action_id == "buyer_pushback_3" and "buyer_pushback" in tools:
        res = tools["buyer_pushback"](context_packet)
        return ConciergeResponse(
            intent_id="buyer_pushback_3", handled_by="buyer_pushback_tool", confidence="high",
            answer_md=res["answer_md"],
            fact_cards=res.get("fact_cards", []),
            warnings=vis_warns, overflow_warnings=ov_warns,
            next_chips=res.get("next_chips", [])[:3],
        )

    if chip_action_id == "lookup_stock_sku" and "lookup_stock" in tools:
        sku = str(params.get("sku", ""))
        res = tools["lookup_stock"](sku)
        return ConciergeResponse(
            intent_id="stock_lookup", handled_by="lookup_stock_tool", confidence="high",
            answer_md=res["answer_md"],
            fact_cards=res.get("fact_cards", []),
            warnings=vis_warns, overflow_warnings=ov_warns,
            disambiguation=res.get("disambiguation", []),
            next_chips=res.get("next_chips", [])[:3],
            draft_actions=res.get("draft_actions", [])[:4],
            deep_links=res.get("deep_links", []),
        )

    if chip_action_id == "create_reserve_draft":
        sku = str(params.get("sku", ""))
        name = str(params.get("item_name", sku))
        miss = [k for k in ("customer", "qty", "ship_date") if not params.get(k)]
        if not sku:
            miss.insert(0, "sku")
        return ConciergeResponse(
            intent_id="create_reserve_draft", handled_by="memo_intake", confidence="high",
            answer_md=f"📦 **{name}** の確保予約カードを作成しました。不足項目を入力して反映ボタンを押すとカレンダーへ登録されます。",
            warnings=vis_warns, overflow_warnings=ov_warns,
            draft_actions=[
                DraftAction(
                    draft_id=f"drf_rsv_{uuid.uuid4().hex[:6]}",
                    action_type="reserve_stock",
                    target_app="ops_counter",
                    title="📦 確保予約・発送予定の仮登録",
                    fields={
                        "customer": str(params.get("customer", "")),
                        "sku": sku,
                        "item_name": name,
                        "qty": params.get("qty"),
                        "ship_date": str(params.get("ship_date") or (today + timedelta(days=3)).isoformat()),
                        "memo": str(params.get("memo", "")),
                    },
                    missing_fields=miss,
                    checked_default=True,
                )
            ],
        )

    if chip_action_id == "memo_intake_prompt":
        return ConciergeResponse(
            intent_id="memo_intake_prompt", handled_by="memo_guide", confidence="high",
            answer_md="📝 下の入力欄へLINE文や商談後の雑メモをそのまま貼って送信してください。\n例：`来週金曜に〇〇生協へABO-3410を50個確保しといて、抗菌試験書いるかも`",
            warnings=vis_warns, overflow_warnings=ov_warns,
        )

    # --- B) 自由入力文の解析＆確定ツールルーティング ---
    q = str(user_text or "").strip()
    catalog_items = list(context_packet.get("catalog_items", []))
    customer_names = list(context_packet.get("customer_names", []))
    parsed = parse_free_memo_slots(q, catalog_items, customer_names=customer_names, base_date=today, unmatched_logger=unmatched_logger)

    # 1) 在庫・確保の純粋照会（予約/締切/ワザ等の書込意図がなく、品番＋在庫/確保キーワードあり）
    is_pure_stock_q = (
        bool(parsed["exact_skus"] or parsed["matched_sku_item"])
        and bool(re.search(r"(?:在庫|いくつ|入庫|確保|代替|違い|試験)", q))
        and not bool(re.search(r"(?:確保しといて|押さえて|予約|登録|までに|高い|いけそう)", q))
    )
    if is_pure_stock_q and "lookup_stock" in tools:
        target_sku = parsed["exact_skus"][0] if parsed["exact_skus"] else str(parsed["matched_sku_item"]["sku"])
        res = tools["lookup_stock"](target_sku)
        return ConciergeResponse(
            intent_id="stock_lookup", handled_by="lookup_stock_tool", confidence="high",
            answer_md=res["answer_md"],
            fact_cards=res.get("fact_cards", []),
            warnings=vis_warns, overflow_warnings=ov_warns,
            disambiguation=res.get("disambiguation", []),
            next_chips=res.get("next_chips", [])[:3],
            draft_actions=res.get("draft_actions", [])[:4],
            deep_links=res.get("deep_links", []),
        )

    # 2) 雑メモ・LINE丸投げ（1件以上の仮登録カード または 曖昧候補あり）
    if parsed["draft_actions"] or parsed["disambiguation"]:
        sku_label = parsed["matched_sku_item"]["name"] if parsed["matched_sku_item"] else (parsed["exact_skus"][0] if parsed["exact_skus"] else "（候補から選択）")
        lines_md = ["📝 入力メモから以下を8割自動抽出しました。チェックと不足項目を確認して反映してください。"]
        if parsed["customer"]:
            lines_md.append(f"- 得意先：**{parsed['customer']}**")
        if parsed["matched_sku_item"] or parsed["exact_skus"]:
            lines_md.append(f"- 商品：**{sku_label}**")
        if parsed["dates"]:
            d0 = parsed["dates"][0]
            lines_md.append(f"- 日付：**{d0['iso']}**（`{d0['raw']}` から自動解釈）")
        if parsed["target_price"] or parsed["rejected_price"]:
            lines_md.append(f"- 価格：目標 `¥{parsed['target_price'] or '-'}` ／ 却下 `¥{parsed['rejected_price'] or '-'}`")

        next_ch = []
        if not parsed["draft_actions"] and parsed["disambiguation"]:
            lines_md = ["🔍 複数の商品候補が見つかりました。下の写真カードから該当する商品を1タップで選んでください。"]
        else:
            next_ch.append(NextChip("✉️ 確認・お礼メールを作る(AI)", "open_bridge_email", {"extra_note": q}))

        return ConciergeResponse(
            intent_id="memo_intake", handled_by="memo_8stage_pipeline", confidence="high" if parsed["draft_actions"] else "medium",
            answer_md="\n".join(lines_md),
            warnings=vis_warns, overflow_warnings=ov_warns,
            disambiguation=parsed["disambiguation"],
            draft_actions=parsed["draft_actions"],
            next_chips=next_ch[:3],
        )

    # 3) 既存18本汎用ラッパー（DI注入されていれば呼ぶ）
    if "legacy_18_wrapper" in tools and q:
        leg_text = str(tools["legacy_18_wrapper"](q) or "").strip()
        if leg_text:
            return ConciergeResponse(
                intent_id="legacy_18_wrap", handled_by="legacy_18_wrapper", confidence="medium",
                answer_md=leg_text,
                warnings=vis_warns, overflow_warnings=ov_warns,
                next_chips=[NextChip("✨ 無料Geminiで文章・企画相談(AI)", "open_bridge_ideation", {"extra_note": q})],
            )

    # 4) 創造・自由相談フォールバック（柱②安全ブリッジへ誘導）
    nda_blk, b_seed = build_gemini_bridge_seed("ideation", context_packet, user_extra_note=q)
    return ConciergeResponse(
        intent_id="open_consult_bridge", handled_by="gemini_web_bridge", confidence="medium",
        answer_md="💡 確定データ照会に一致しなかったため、**無料Gemini Webへ安全に相談できるプロンプト**を用意しました（社外秘自動マスク済）。",
        warnings=vis_warns, overflow_warnings=ov_warns,
        nda_blocked=nda_blk, bridge_seed=b_seed,
    )


# =========================================================================
# 7. 非破壊 Apply 実行エンジン（部分失敗分離＆bundle_id 冪等ガード）
# =========================================================================
def execute_apply_bundle(
    bundle: ConciergeApplyBundle,
    handlers: dict[str, Callable[[ConciergeApplyItem], None]],
    applied_bundle_ids: list[str],
    applied_draft_ids: set[str] | None = None,
) -> ApplyReport:
    """
    Round 4 確定：3段部分失敗防御＆冪等性ガード。
    ・同じ bundle_id の2重適用を物理ブロック。
    ・各 DraftAction を独立 try/except で実行し、成功分と失敗分を明確に分離。
    ・部分失敗時は成功分のみ applied_draft_ids へ記録し、再挑戦時に2重登録させない。
    """
    if bundle.bundle_id in applied_bundle_ids:
        return ApplyReport(bundle_id=bundle.bundle_id, skipped_duplicate=True)

    done_drafts = applied_draft_ids if applied_draft_ids is not None else set()
    report = ApplyReport(bundle_id=bundle.bundle_id)

    for item in bundle.items:
        if item.draft_id in done_drafts:
            continue
        fn = handlers.get(item.action_type)
        if fn is None:
            report.failed_items.append(ApplyFailedItem(item=item, error_reason=f"未対応の反映アクション({item.action_type})"))
            continue
        try:
            fn(item)
            report.applied_items.append(item)
            done_drafts.add(item.draft_id)
        except Exception as exc:
            report.failed_items.append(ApplyFailedItem(item=item, error_reason=str(exc)))

    # 全件成功したときのみ bundle_id 完了リストへ記録（上限20件ローテーション）
    if not report.failed_items:
        applied_bundle_ids.append(bundle.bundle_id)
        if len(applied_bundle_ids) > 20:
            del applied_bundle_ids[:-20]

    return report
