# -*- coding: utf-8 -*-
"""
企画提案書 Excel / PDF 抽出・4ステップ社外秘サンドイッチ検閲・テストレポート生成エンジン
====================================================================================
・実データ・認証情報へは直接依存しない純粋関数群（テスト・バッチ・将来UI共用）
・Excelの5大落とし穴対策：
    1) 図形・テキストボックス内文字（xl/drawings/drawing*.xml の <a:t>）抽出
    2) 裏の原価/計算シート回避（可視シート＆社外秘シート名除外＆画像あり優先）
    3) 結合セル境界解決（ws.merged_cells.ranges）＋ 4ステップ社外秘マスク（横優先・安全見出し保護）
    4) 画像3候補抽出（EMF/WMF回避・アスペクト比0.28〜3.5・80px以上・透過PNG白合成）
    5) NFC正規化相対パスによる不変ID（PROP-XXXXXXXXXX）＋ source_hash 移動検知
"""
from __future__ import annotations

import base64
import csv
import hashlib
import html as _html
import io
import json
import os
import re
import time
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from typing import Any

from PIL import Image

# =========================================================================
# 1. 定数・社外秘／安全見出し辞書
# =========================================================================
INTERNAL_SECRET_PATTERNS = [
    "原価", "原価率", "仕入", "仕入先", "仕切", "仕切り", "下代", "下代率",
    "卸値", "納価", "粗利", "利益率", "コスト", "掛率",
    "工場", "中国工場", "メーカー", "発注先", "見積単価",
    "FOB", "CIF", "EXW", "USD", "RMB", "CNY",
    "社内", "稟議", "歩留", "不良率", "金型代",
]

FOREIGN_CURRENCY_RE = re.compile(r"(?:\b(?:USD|RMB|CNY|FOB|CIF|EXW)\b|[\$＄]\s*\d|\d+\s*元)", re.IGNORECASE)

SECRET_SHEET_KEYWORDS = ["原価", "試算", "計算", "社内", "利益", "見積計算", "仕入", "コスト"]

# 安全見出しホワイトリスト（隣接セルがこれに該当する場合は絶対にマスクしない）
SAFE_LABEL_WHITELIST = [
    "参考上代", "希望小売", "上代", "サイズ", "寸法", "重量", "JAN", "材質", "素材",
    "入数", "カートン", "保存", "賞味", "特長", "特徴", "カラー", "色",
    "品番", "型番", "商品名", "品名", "電源", "電池", "原産国", "パッケージ", "規格", "用途",
]

CATEGORY_KEYWORDS = [
    ("防災トイレ", ["トイレ", "凝固剤", "防臭", "排泄"]),
    ("防災ライト", ["ライト", "ランタン", "LED", "停電", "懐中電灯", "ソーラー"]),
    ("防災セット", ["防災セット", "避難", "非常持出", "備蓄", "防災缶", "ブランケット"]),
    ("防犯・安全", ["防犯", "ホイッスル", "ブザー", "安全", "反射"]),
    ("介護・安全", ["介護", "シニア", "高齢者", "補助", "見守り", "ドアノブ"]),
    ("収納雑貨", ["ストッカー", "収納", "段ボール", "ダンボール", "ラック", "整理"]),
    ("季節家電", ["扇風機", "加湿", "冷却", "カイロ", "温冷", "ひんやり"]),
    ("キッチン雑貨", ["キッチン", "冷蔵", "鮮度", "抗菌", "料理", "調理"]),
]

# 裸の数字・金額・％の強調（extract_test_report.html の漏れチェック黄色ハイライト用）
NAKED_NUMBER_RE = re.compile(r"(?:[¥￥\$＄]\s*[0-9,]+|[0-9,]+(?:\.[0-9]+)?\s*(?:円|%|％|元|ドル))")


# =========================================================================
# 2. 不変ID（NFC正規化相対パス）＆ ファイルハッシュ
# =========================================================================
def make_proposal_id(rel_path: str, sheet_name: str | None = None, existing_id: str | None = None) -> str:
    """
    順番ズレ・OS間濁点ズレに強い不変ID（PROP-XXXXXXXXXX）を生成する。
    ・既存 saved_proposals.json に固有IDがある場合はそれを最優先継承
    ・NFC正規化 ＋ '/' 統一 ＋ 先頭 './' 除去 ＋ 小文字化 → SHA-1先頭10文字
    """
    if existing_id and str(existing_id).strip():
        return str(existing_id).strip()
    norm = unicodedata.normalize("NFC", str(rel_path or "")).replace("\\", "/").strip()
    norm = re.sub(r"^\./+", "", norm).lstrip("/").lower()
    if sheet_name:
        norm_sheet = unicodedata.normalize("NFC", str(sheet_name)).strip().lower()
        norm = f"{norm}::{norm_sheet}"
    digest = hashlib.sha1(norm.encode("utf-8")).hexdigest()[:10].upper()
    return f"PROP-{digest}"


def compute_source_hash(file_bytes: bytes) -> str:
    """原本ファイル内容のMD5ハッシュ（差分スキップ＆フォルダ移動検知用）。"""
    return hashlib.md5(file_bytes).hexdigest()


def detect_moved_record_by_hash(
    existing_catalog: dict[str, dict[str, Any]],
    new_prop_id: str,
    source_hash: str,
) -> str | None:
    """新規IDだが source_hash が既存レコードと完全一致する場合、旧IDを返す（移動・リネーム検知）。"""
    if new_prop_id in existing_catalog:
        return None
    for old_id, rec in existing_catalog.items():
        if rec.get("source_hash") == source_hash:
            return old_id
    return None


def merge_ai_and_manual_fields(record: dict[str, Any]) -> dict[str, Any]:
    """表示時の安全マージ：{**ai_fields, **manual_overrides} で手動修正を常に最優先する。"""
    ai_f = dict(record.get("ai_fields") or {})
    man_f = dict(record.get("manual_overrides") or {})
    return {**ai_f, **man_f}


# =========================================================================
# 3. 社外秘検閲ヘルパー（4ステップ結合セル判定＋サンドイッチ後検閲）
# =========================================================================
def _has_secret_keyword(text: str) -> str | None:
    s = str(text or "").strip()
    if not s:
        return None
    low = s.lower()
    for pat in INTERNAL_SECRET_PATTERNS:
        if pat.lower() in low:
            return pat
    m = FOREIGN_CURRENCY_RE.search(s)
    if m:
        return m.group(0)
    return None


def _is_safe_label(text: str) -> str | None:
    s = str(text or "").strip()
    if not s:
        return None
    # 社外秘ワードが同居しているセルは安全扱いしない（例：「上代・下代」は社外秘優先）
    if _has_secret_keyword(s):
        return None
    for kw in SAFE_LABEL_WHITELIST:
        if kw.lower() in s.lower():
            return kw
    return None


def _looks_like_inline_value(text: str) -> bool:
    """パターンA：『仕入原価：380円』『粗利 45%』のようにラベルセル自体に値が同居しているか。"""
    s = str(text or "").strip()
    if re.search(r"[：:]\s*\S+", s):
        return True
    if re.search(r"\d", s):
        return True
    return False


def _looks_like_value_cell(text: str) -> bool:
    """隣接セルが『値らしい（数値・金額・率・20文字以下の短文）』か判定する。"""
    s = str(text or "").strip()
    if not s:
        return False
    if len(s) >= 30:
        return False
    if re.search(r"[\d¥￥%％\$＄]", s):
        return True
    return len(s) <= 20


def post_redact_scan_ai_output(ai_fields: dict[str, Any]) -> list[str]:
    """
    サンドイッチ後検閲：AIが返したJSON全体を文字列化し、社外秘ワード・外貨が1件でも残っていないか再スキャン。
    """
    hits: list[str] = []
    blob = json.dumps(ai_fields, ensure_ascii=False)
    low = blob.lower()
    for pat in INTERNAL_SECRET_PATTERNS:
        if pat.lower() in low:
            hits.append(f"社外秘ワード検出: {pat}")
    for m in FOREIGN_CURRENCY_RE.finditer(blob):
        hits.append(f"外貨・貿易表記検出: {m.group(0)}")
    return sorted(set(hits))


# =========================================================================
# 4. 画像変換（透過PNG白キャンバス合成＋JPEG圧縮＋アスペクト比ガード）
# =========================================================================
def convert_image_to_clean_jpeg_b64(
    img_bytes: bytes,
    max_width: int = 1200,
    quality: int = 82,
) -> tuple[str, int, int, int]:
    """
    透過PNGを白キャンバスへ合成してからJPEG圧縮＋Base64化。
    戻り値: (base64_str, jpeg_bytes_len, out_w, out_h)
    """
    im = Image.open(io.BytesIO(img_bytes))
    if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
        bg = Image.new("RGB", im.size, (255, 255, 255))
        im_rgba = im.convert("RGBA")
        bg.paste(im_rgba, mask=im_rgba.split()[3])
        im = bg
    else:
        im = im.convert("RGB")
    if im.width > max_width:
        new_h = max(1, int(round(im.height * (max_width / im.width))))
        im = im.resize((max_width, new_h), Image.Resampling.LANCZOS)
    out = io.BytesIO()
    im.save(out, format="JPEG", quality=quality, optimize=True)
    raw = out.getvalue()
    return base64.b64encode(raw).decode("ascii"), len(raw), im.width, im.height


# =========================================================================
# 5. Excel (.xlsx) 高度抽出エンジン（5大落とし穴フル対策）
# =========================================================================
def _extract_drawing_textboxes_from_xlsx(file_bytes: bytes) -> list[str]:
    """
    落とし穴①対策：.xlsx 内の xl/drawings/drawing*.xml から図形・テキストボックス内の <a:t> を抽出する。
    """
    texts: list[str] = []
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
            drawing_files = sorted(
                name for name in zf.namelist()
                if name.startswith("xl/drawings/drawing") and name.endswith(".xml")
            )
            for dname in drawing_files:
                try:
                    root = ET.fromstring(zf.read(dname))
                    # 段落 (<a:p>) 単位で <a:t> を連結して自然な文章を復元
                    for p_el in root.iter():
                        if p_el.tag.endswith("}p") or p_el.tag == "p":
                            parts = [
                                (t_el.text or "")
                                for t_el in p_el.iter()
                                if t_el.tag.endswith("}t") or t_el.tag == "t"
                            ]
                            joined = re.sub(r"\s+", " ", "".join(parts)).strip()
                            if len(joined) >= 2 and joined not in texts:
                                texts.append(joined)
                except Exception:
                    continue
    except Exception:
        pass
    return texts


def _select_best_excel_sheet(wb: Any) -> tuple[Any, list[str]]:
    """
    落とし穴②対策：裏の原価シートを避け、可視シート＆社外秘シート名除外＆画像あり優先で選定する。
    """
    logs: list[str] = []
    candidates: list[tuple[int, int, Any, str]] = []
    for idx, ws in enumerate(wb.worksheets):
        title = str(ws.title)
        if getattr(ws, "sheet_state", "visible") != "visible":
            logs.append(f"スキップ: {title} (非表示シート)")
            continue
        hit_sec = next((kw for kw in SECRET_SHEET_KEYWORDS if kw in title), None)
        if hit_sec:
            logs.append(f"スキップ: {title} (社外秘シート名: {hit_sec})")
            continue
        img_cnt = len(getattr(ws, "_images", []))
        # 画像ありシートを最優先（＋先頭に近いほど高スコア）
        score = (100 if img_cnt > 0 else 0) + (20 if "提案" in title or "企画" in title else 0) - idx
        candidates.append((score, img_cnt, ws, title))

    if candidates:
        candidates.sort(key=lambda x: x[0], reverse=True)
        _, best_imgs, best_ws, best_title = candidates[0]
        logs.insert(0, f"採用: {best_title} (画像{best_imgs}枚)")
        return best_ws, logs

    # すべて除外された場合の最終フォールバック（要手動確認扱いへ）
    fallback_ws = wb.worksheets[0]
    logs.insert(0, f"フォールバック採用(要注意): {fallback_ws.title}")
    return fallback_ws, logs


def extract_excel_proposal_for_batch(
    rel_path: str,
    file_bytes: bytes,
    existing_id: str | None = None,
    proposer: str = "",
) -> dict[str, Any]:
    """
    企画書Excel（.xlsx）から、社外秘4ステップ検閲済みクリーンテキスト・テキストボックス・画像候補3枚・
    各種ログ（赤マスク・青保護・黄チェック・要確認フラグ）を一括抽出する。
    """
    import openpyxl

    t0 = time.perf_counter()
    prop_id = make_proposal_id(rel_path, existing_id=existing_id)
    src_hash = compute_source_hash(file_bytes)

    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws, sheet_logs = _select_best_excel_sheet(wb)

    # 結合セル境界マップを構築: (r, c) -> (min_r, min_c, max_r, max_c)
    merged_map: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for rng in ws.merged_cells.ranges:
        bounds = (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, rng.max_col + 1):
                merged_map[(rr, cc)] = bounds

    max_r = min(100, ws.max_row or 1)
    max_c = min(40, ws.max_column or 1)

    # 全セルテキストをキャッシュ（結合セルは左上代表セルへ集約）
    cell_texts: dict[tuple[int, int], str] = {}
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            b = merged_map.get((r, c))
            if b and (r != b[0] or c != b[1]):
                continue
            val = ws.cell(r, c).value
            if val is not None:
                s = re.sub(r"\s+", " ", str(val)).strip()
                if s:
                    cell_texts[(r, c)] = s

    def _resolve_anchor(r: int, c: int) -> tuple[int, int]:
        b = merged_map.get((r, c))
        return (b[0], b[1]) if b else (r, c)

    def _right_neighbor(r: int, c: int) -> tuple[int, int] | None:
        b = merged_map.get((r, c))
        next_c = (b[3] + 1) if b else (c + 1)
        if next_c > max_c:
            return None
        return _resolve_anchor(r, next_c)

    def _down_neighbor(r: int, c: int) -> tuple[int, int] | None:
        b = merged_map.get((r, c))
        next_r = (b[2] + 1) if b else (r + 1)
        if next_r > max_r:
            return None
        return _resolve_anchor(next_r, c)

    # 4ステップ社外秘マスク判定
    masked_cells: dict[tuple[int, int], str] = {}
    protected_logs: list[str] = []
    needs_review_logs: list[str] = []

    for (r, c), text in list(cell_texts.items()):
        hit_kw = _has_secret_keyword(text)
        if not hit_kw:
            continue
        masked_cells[(r, c)] = f"R{r}C{c} [社外秘:{hit_kw}]: {text[:36]}"

        # パターンA：セル内に値が同居している場合はそのセルだけマスク（隣接は触らない）
        if _looks_like_inline_value(text):
            continue

        # パターンB：横並び優先（右隣チェック）
        rn = _right_neighbor(r, c)
        right_masked = False
        right_text = cell_texts.get(rn, "") if rn else ""
        if rn and right_text:
            safe_r = _is_safe_label(right_text)
            if safe_r:
                protected_logs.append(f"R{rn[0]}C{rn[1]} [安全保護:{safe_r}]: {right_text[:30]}")
            elif len(right_text) >= 30:
                needs_review_logs.append(f"R{rn[0]}C{rn[1]} [長文のため未マスク要確認]: {right_text[:36]}")
            elif _looks_like_value_cell(right_text):
                masked_cells[rn] = f"R{rn[0]}C{rn[1]} [{hit_kw}の右隣]: {right_text[:36]}"
                right_masked = True

        # パターンC：右隣がマスクされず、空欄または別見出しのときのみ縦テーブルとみなして真下チェック
        if not right_masked:
            dn = _down_neighbor(r, c)
            down_text = cell_texts.get(dn, "") if dn else ""
            if dn and down_text:
                safe_d = _is_safe_label(down_text)
                if safe_d:
                    protected_logs.append(f"R{dn[0]}C{dn[1]} [安全保護:{safe_d}]: {down_text[:30]}")
                elif len(down_text) >= 30:
                    needs_review_logs.append(f"R{dn[0]}C{dn[1]} [長文のため未マスク要確認]: {down_text[:36]}")
                elif _looks_like_value_cell(down_text):
                    masked_cells[dn] = f"R{dn[0]}C{dn[1]} [{hit_kw}の真下]: {down_text[:36]}"

    # クリーン行の再構成（行・列の位置関係を保ったMarkdown/TSV風テキスト）
    clean_rows_text: list[str] = []
    for r in range(1, max_r + 1):
        row_parts: list[str] = []
        seen_anchors: set[tuple[int, int]] = set()
        for c in range(1, max_c + 1):
            anc = _resolve_anchor(r, c)
            if anc in seen_anchors or anc[0] != r:
                continue
            seen_anchors.add(anc)
            if anc in masked_cells:
                continue
            t = cell_texts.get(anc, "")
            if t:
                row_parts.append(t)
        if row_parts:
            clean_rows_text.append(" | ".join(row_parts))

    # 図形・テキストボックス内の文字抽出（こちらも必ず前検閲を通す）
    raw_textboxes = _extract_drawing_textboxes_from_xlsx(file_bytes)
    clean_textboxes: list[str] = []
    for tb in raw_textboxes:
        hit_tb = _has_secret_keyword(tb)
        if hit_tb:
            masked_cells[(-1, len(masked_cells))] = f"テキストボックス [社外秘:{hit_tb}]: {tb[:36]}"
        else:
            clean_textboxes.append(tb)

    # 画像候補3枚抽出（EMF/WMF回避・最小80px・アスペクト比0.28〜3.5・白合成JPEG）
    img_candidates: list[dict[str, Any]] = []
    img_skip_logs: list[str] = []
    for i, img_obj in enumerate(getattr(ws, "_images", [])):
        try:
            raw_b = img_obj._data()
            pil_im = Image.open(io.BytesIO(raw_b))
            w, h = pil_im.width, pil_im.height
            ratio = w / max(1, h)
            if w < 80 or h < 80:
                img_skip_logs.append(f"画像#{i+1} 除外(極小 {w}x{h})")
                continue
            if not (0.28 <= ratio <= 3.5):
                img_skip_logs.append(f"画像#{i+1} 除外(細長枠/バナー比 {ratio:.2f})")
                continue
            b64_thumb, jpg_len, out_w, out_h = convert_image_to_clean_jpeg_b64(raw_b, max_width=480, quality=80)
            img_candidates.append(
                {
                    "index": i + 1,
                    "orig_w": w,
                    "orig_h": h,
                    "area": w * h,
                    "aspect_ratio": round(ratio, 2),
                    "thumb_b64": b64_thumb,
                    "thumb_bytes": jpg_len,
                    "adopted": False,
                }
            )
        except Exception as exc:
            img_skip_logs.append(f"画像#{i+1} 読込スキップ({type(exc).__name__})")

    img_candidates.sort(key=lambda x: x["area"], reverse=True)
    top3_imgs = img_candidates[:3]
    if top3_imgs:
        top3_imgs[0]["adopted"] = True

    # AI送信直前のクリーンテキストを確定
    ai_input_lines = list(clean_rows_text)
    if clean_textboxes:
        ai_input_lines.append("--- 図形・テキストボックス抽出 ---")
        ai_input_lines.extend(clean_textboxes)
    ai_prompt_clean_text = "\n".join(ai_input_lines)

    # ルールベースのデフォルト構造化（--mode dryrun でもそのまま確認可能）
    ai_fields = _rule_based_structure_from_clean_text(rel_path, clean_rows_text, clean_textboxes)
    post_hits = post_redact_scan_ai_output(ai_fields)

    manual_reasons: list[str] = []
    if not top3_imgs:
        manual_reasons.append("画像候補なし")
    if not ai_fields.get("title"):
        manual_reasons.append("タイトル抽出不足")
    if any("フォールバック採用" in lg for lg in sheet_logs):
        manual_reasons.append("可視安全シートなし(要シート確認)")
    if post_hits:
        manual_reasons.extend(post_hits)
    if needs_review_logs:
        manual_reasons.append(f"長文未マスク要確認({len(needs_review_logs)}件)")

    elapsed_ms = int(round((time.perf_counter() - t0) * 1000))
    return {
        "proposal_id": prop_id,
        "source_file": rel_path,
        "source_hash": src_hash,
        "proposer": proposer,
        "sheet_logs": sheet_logs,
        "masked_logs": list(masked_cells.values()),
        "protected_logs": protected_logs,
        "needs_review_logs": needs_review_logs,
        "img_candidates": top3_imgs,
        "img_skip_logs": img_skip_logs,
        "textbox_count": len(clean_textboxes),
        "ai_prompt_clean_text": ai_prompt_clean_text,
        "ai_fields": ai_fields,
        "manual_overrides": {},
        "lock_all": False,
        "post_redact_hits": post_hits,
        "manual_check_reasons": manual_reasons,
        "status": "要手動確認" if manual_reasons else "自動OK",
        "elapsed_ms": elapsed_ms,
    }


def _rule_based_structure_from_clean_text(
    rel_path: str, clean_rows: list[str], clean_textboxes: list[str]
) -> dict[str, Any]:
    """dryrun 用のクリーンテキスト構造化（3販路キャッチひな形付き）。"""
    all_lines = clean_rows + clean_textboxes
    base = os.path.splitext(os.path.basename(rel_path))[0]
    base = re.sub(r"^(商品提案[_\-\s]*|提案書[_\-\s]*|\d{4,8}[_\-\s]*)", "", base).strip()

    title = ""
    msrp: int | None = None
    for ln in all_lines:
        m_msrp = re.search(r"(?:参考上代|希望小売価格|希望小売|上代)[^0-9]{0,8}([0-9,]{3,6})", ln)
        if m_msrp and msrp is None:
            try:
                v = int(m_msrp.group(1).replace(",", ""))
                if 100 <= v <= 100_000:
                    msrp = v
            except Exception:
                pass
        m_t = re.search(r"(?:商品名|企画名|品名)\s*[|｜:：]\s*([^|｜]+)", ln)
        if m_t and not title:
            title = m_t.group(1).strip()[:36]

    if not title:
        title = base or "無題企画"

    joined = f"{title} {' '.join(all_lines)}"
    category = "生活便利"
    for cat, kws in CATEGORY_KEYWORDS:
        if any(k in joined for k in kws):
            category = cat
            break

    channels: list[str] = []
    if any(k in joined for k in ["生協", "コープ", "シニア", "介護", "キッチン", "防災"]):
        channels.append("生協")
    if any(k in joined for k in ["Amazon", "EC", "通販", "コンパクト", "防災"]):
        channels.append("Amazon・EC")
    if any(k in joined for k in ["量販", "ホームセンター", "ドラッグ", "売場"]):
        channels.append("量販")
    if any(k in joined for k in ["法人", "備蓄", "防災", "オフィス"]):
        channels.append("法人・防災")
    if not channels:
        channels = ["生協", "量販"]

    feats = [t[:28] for t in clean_textboxes[:3]]
    if len(feats) < 3:
        for ln in clean_rows:
            if len(feats) >= 3:
                break
            if any(k in ln for k in ["特長", "特徴", "・", "●"]):
                feats.append(re.sub(r"^(?:特長|特徴)\s*[|｜:：]\s*", "", ln)[:32])
    if not feats:
        feats = [f"{category}ジャンルの注目企画", "仕様・パッケージ調整可", "サンプル確認対応"]

    return {
        "title": title,
        "category": category,
        "msrp": msrp,
        "catch_default": feats[0] if feats else f"{category}の注目企画",
        "catch_by_channel": {
            "生協": f"暮らしの安心・便利を叶える『{title[:18]}』",
            "Amazon・EC": f"コンパクト＆高実用！検索急伸の『{title[:18]}』",
            "法人・防災": f"省スペース備蓄・配布に最適な『{title[:18]}』",
        },
        "features": feats[:3],
        "channels": channels,
    }


# =========================================================================
# 6. Gemini API 構造化呼び出し（--mode gemini 時のみ実行・サンドイッチ後検閲付き）
# =========================================================================
def enrich_with_gemini_api(
    clean_text: str,
    model_name: str = "gemini-2.5-flash-lite",
    api_key: str | None = None,
) -> tuple[dict[str, Any] | None, str]:
    """
    クリーンテキストのみを Gemini API Structured Outputs へ送り、3販路キャッチ等を構造化生成する。
    APIキー未設定やSDK未導入時は安全にエラーメッセージを返し、バッチ全体を止めない。
    """
    key = api_key or os.environ.get("GEMINI_API_KEY", "").strip()
    if not key:
        return None, "GEMINI_API_KEY 未設定のためスキップ"
    try:
        from google import genai
        from google.genai import types
        from pydantic import BaseModel

        class ChannelCatch(BaseModel):
            coop: str
            ec: str
            b2b: str

        class ProposalCleanSchema(BaseModel):
            title: str
            category: str
            msrp: int | None
            catch_default: str
            catch_by_channel: ChannelCatch
            features: list[str]
            channels: list[str]

        prompt = (
            "あなたは日本の日用品・防災用品メーカーの優秀な企画編集者です。\n"
            "以下の企画書クリーンテキストから、お客様向けカタログ用のJSONを生成してください。\n"
            "【絶対遵守ルール】\n"
            "1. 入力文中に『参考上代』『希望小売価格』『上代』と明記された金額以外の数値（円・ドル・元・％・掛率）は"
            "原価や仕切価格の可能性があるため絶対に出力禁止。明記がなければ msrp は null にする。\n"
            "2. 仕入先・製造工場・取引先企業名・社内担当者名と推測される固有名詞はすべて除外し、商品の仕様・用途・ベネフィットのみを記述する。\n"
            "3. catch_by_channel は 生協向け(coop:暮らし安心・シニア配慮) / EC向け(ec:検索語・時短・コンパクト) / 法人向け(b2b:備蓄・ノベルティ) の3通りを作る。\n"
            "4. features は簡潔なアピールポイントを最大3点。\n\n"
            f"--- 入力テキスト ---\n{clean_text[:5000]}"
        )
        client = genai.Client(api_key=key)
        resp = client.models.generate_content(
            model=model_name,
            contents=prompt,
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=ProposalCleanSchema,
                temperature=0.2,
            ),
        )
        parsed = json.loads(resp.text)
        mapped = {
            "title": parsed.get("title", ""),
            "category": parsed.get("category", "生活便利"),
            "msrp": parsed.get("msrp"),
            "catch_default": parsed.get("catch_default", ""),
            "catch_by_channel": {
                "生協": parsed.get("catch_by_channel", {}).get("coop", ""),
                "Amazon・EC": parsed.get("catch_by_channel", {}).get("ec", ""),
                "法人・防災": parsed.get("catch_by_channel", {}).get("b2b", ""),
            },
            "features": list(parsed.get("features") or [])[:3],
            "channels": list(parsed.get("channels") or []),
        }
        return mapped, "OK"
    except Exception as exc:
        return None, f"Gemini呼出エラー: {type(exc).__name__}: {exc}"


# =========================================================================
# 7. 1分一発判定 HTMLレポート ＆ CSV / JSON 出力
# =========================================================================
def _highlight_naked_numbers_html(text: str) -> str:
    """残存クリーンテキスト中の『裸の数字・¥・%』を黄色ハイライトしてマスク漏れを0.5秒で可視化。"""
    escaped = _html.escape(str(text or ""))
    return NAKED_NUMBER_RE.sub(lambda m: f"<mark class='num-warn'>{m.group(0)}</mark>", escaped)


def build_extract_test_report_html(
    results: list[dict[str, Any]],
    mode: str,
    model_name: str,
    total_sec: float,
) -> str:
    """会社PCで5〜10件の抽出精度を1分で目視判定できる1ファイルHTMLレポートを生成する。"""
    esc = _html.escape
    total = len(results)
    ok_cnt = sum(1 for r in results if r["status"] == "自動OK")
    warn_cnt = total - ok_cnt
    total_masked = sum(len(r.get("masked_logs", [])) for r in results)

    cards: list[str] = []
    for idx, r in enumerate(results, 1):
        st_cls = "ok" if r["status"] == "自動OK" else "warn"
        img_blocks = []
        for ic in r.get("img_candidates", []):
            adopt_badge = "<span class='adopt'>★採用</span>" if ic.get("adopted") else "<span class='cand'>候補</span>"
            img_blocks.append(
                f"""
                <div class="img-box">
                  <div class="checker"><img src="data:image/jpeg;base64,{ic['thumb_b64']}" /></div>
                  <div class="img-meta">{adopt_badge} {ic['orig_w']}×{ic['orig_h']} (比 {ic['aspect_ratio']})</div>
                </div>
                """
            )
        if not img_blocks:
            img_blocks.append("<div class='no-img'>画像候補なし（要確認）</div>")

        red_li = "".join(f"<li>{esc(x)}</li>" for x in r.get("masked_logs", [])) or "<li>なし</li>"
        blue_li = "".join(f"<li>{esc(x)}</li>" for x in r.get("protected_logs", [])) or "<li>なし</li>"
        reasons_html = (
            f"<div class='warn-box'>⚠️ 要手動確認理由：{' ／ '.join(esc(x) for x in r['manual_check_reasons'])}</div>"
            if r.get("manual_check_reasons")
            else ""
        )
        ai_f = r.get("ai_fields", {})
        c_map = ai_f.get("catch_by_channel", {})
        clean_highlighted = _highlight_naked_numbers_html(r.get("ai_prompt_clean_text", ""))

        cards.append(
            f"""
            <article class="card">
              <div class="c-head">
                <div>
                  <span class="st {st_cls}">{esc(r['status'])}</span>
                  <span class="pid">{esc(r['proposal_id'])}</span>
                  <strong>#{idx} {esc(r['source_file'])}</strong>
                </div>
                <div class="meta-r">{r.get('elapsed_ms', 0)}ms ｜ テキストボックス {r.get('textbox_count', 0)}件 ｜ hash:{esc(r['source_hash'][:8])}</div>
              </div>
              <div class="sheet-log">📑 シート判定：{" ／ ".join(esc(x) for x in r.get('sheet_logs', []))}</div>
              {reasons_html}
              <div class="img-row">{"".join(img_blocks)}</div>
              <div class="grid-2">
                <div>
                  <h4>🛡️ 検閲ログ（赤＝マスク済 ／ 青＝安全保護）</h4>
                  <ul class="red-list">{red_li}</ul>
                  <ul class="blue-list">{blue_li}</ul>
                  <h4>✨ 構造化結果（3販路キャッチ）</h4>
                  <div class="ai-box">
                    <div><b>タイトル：</b>{esc(str(ai_f.get('title', '')))}　<b>上代：</b>{esc(str(ai_f.get('msrp')))}</div>
                    <div><b>🛒 生協：</b>{esc(str(c_map.get('生協', '')))}</div>
                    <div><b>📦 EC：</b>{esc(str(c_map.get('Amazon・EC', '')))}</div>
                    <div><b>🏢 法人：</b>{esc(str(c_map.get('法人・防災', '')))}</div>
                  </div>
                </div>
                <div>
                  <h4>🟡 AI送信前クリーンテキスト（裸の数字・¥・%を黄色強調）</h4>
                  <pre class="clean-pre">{clean_highlighted}</pre>
                </div>
              </div>
            </article>
            """
        )

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<title>企画書抽出テストレポート（{mode}）</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; background: #f1f5f9; color: #0f172a; margin: 0; padding: 20px; }}
  .wrap {{ max-width: 1280px; margin: 0 auto; }}
  .summary {{ background: #0f172a; color: #fff; border-radius: 12px; padding: 18px 24px; margin-bottom: 20px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 12px; }}
  .summary h1 {{ margin: 0; font-size: 1.3rem; }}
  .kpis {{ display: flex; gap: 14px; font-size: 0.92rem; font-weight: 700; }}
  .kpi {{ background: rgba(255,255,255,0.12); padding: 6px 12px; border-radius: 8px; }}
  .card {{ background: #fff; border-radius: 12px; padding: 18px 20px; margin-bottom: 18px; border: 1px solid #cbd5e1; }}
  .c-head {{ display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: 8px; }}
  .st {{ padding: 2px 10px; border-radius: 999px; font-size: 0.78rem; font-weight: 800; margin-right: 6px; }}
  .st.ok {{ background: #dcfce7; color: #166534; }}
  .st.warn {{ background: #fee2e2; color: #991b1b; }}
  .pid {{ background: #e2e8f0; padding: 2px 8px; border-radius: 6px; font-size: 0.78rem; font-family: monospace; margin-right: 6px; }}
  .meta-r {{ font-size: 0.8rem; color: #64748b; }}
  .sheet-log {{ font-size: 0.84rem; color: #334155; background: #f8fafc; padding: 6px 10px; border-radius: 6px; margin-bottom: 10px; }}
  .warn-box {{ background: #fef2f2; border-left: 4px solid #dc2626; color: #991b1b; padding: 8px 12px; font-size: 0.86rem; font-weight: 700; margin-bottom: 10px; }}
  .img-row {{ display: flex; gap: 12px; flex-wrap: wrap; margin-bottom: 12px; }}
  .img-box {{ width: 220px; border: 1px solid #cbd5e1; border-radius: 8px; overflow: hidden; background: #fff; }}
  .checker {{ height: 140px; display: flex; align-items: center; justify-content: center; background-image: linear-gradient(45deg, #e2e8f0 25%, transparent 25%), linear-gradient(-45deg, #e2e8f0 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #e2e8f0 75%), linear-gradient(-45deg, transparent 75%, #e2e8f0 75%); background-size: 16px 16px; background-position: 0 0, 0 8px, 8px -8px, -8px 0px; }}
  .checker img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .img-meta {{ font-size: 0.74rem; padding: 5px 8px; background: #f8fafc; color: #334155; }}
  .adopt {{ background: #059669; color: #fff; padding: 1px 6px; border-radius: 4px; font-weight: 800; }}
  .cand {{ background: #94a3b8; color: #fff; padding: 1px 6px; border-radius: 4px; }}
  .no-img {{ padding: 16px; background: #fffbeb; color: #92400e; border-radius: 8px; font-size: 0.86rem; }}
  .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }}
  h4 {{ margin: 8px 0 6px 0; font-size: 0.88rem; color: #334155; }}
  .red-list {{ background: #fef2f2; border: 1px solid #fecaca; border-radius: 6px; padding: 8px 12px 8px 26px; font-size: 0.8rem; color: #991b1b; margin: 0 0 8px 0; }}
  .blue-list {{ background: #eff6ff; border: 1px solid #bfdbfe; border-radius: 6px; padding: 8px 12px 8px 26px; font-size: 0.8rem; color: #1e40af; margin: 0 0 10px 0; }}
  .ai-box {{ background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: 6px; padding: 10px; font-size: 0.82rem; line-height: 1.65; }}
  .clean-pre {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 10px; font-size: 0.8rem; line-height: 1.55; white-space: pre-wrap; max-height: 290px; overflow-y: auto; margin: 0; }}
  mark.num-warn {{ background: #fef08a; color: #854d0e; padding: 0 3px; border-radius: 3px; font-weight: 800; }}
</style>
</head>
<body>
  <div class="wrap">
    <div class="summary">
      <h1>🧪 企画書抽出 ＆ サンドイッチ検閲 テストレポート（mode: {esc(mode)} / model: {esc(model_name)}）</h1>
      <div class="kpis">
        <span class="kpi">対象: {total}件</span>
        <span class="kpi">自動OK: {ok_cnt}件</span>
        <span class="kpi">要手動確認: {warn_cnt}件</span>
        <span class="kpi">社外秘マスク計: {total_masked}箇所</span>
        <span class="kpi">所要: {total_sec:.2f}秒</span>
      </div>
    </div>
    {"".join(cards)}
  </div>
</body>
</html>
"""


def write_manual_check_csv(results: list[dict[str, Any]], csv_path: str) -> int:
    """要手動確認レコードのみを manual_check_list.csv（UTF-8 BOM付）へ出力する。"""
    flagged = [r for r in results if r.get("manual_check_reasons")]
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["proposal_id", "source_file", "status", "reasons", "masked_count", "textbox_count"])
        for r in flagged:
            writer.writerow(
                [
                    r["proposal_id"],
                    r["source_file"],
                    r["status"],
                    " / ".join(r.get("manual_check_reasons", [])),
                    len(r.get("masked_logs", [])),
                    r.get("textbox_count", 0),
                ]
            )
    return len(flagged)
