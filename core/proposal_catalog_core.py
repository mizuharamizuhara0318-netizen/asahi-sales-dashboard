# -*- coding: utf-8 -*-
"""
企画＆OEM提案カタログスタジオ 共通コアモジュール（柱①・柱②・抽出バッチ共用）
========================================================================
- シート単位の不変キー生成（NFC正規化 drive_rel_path + "::" + sheet_name）
- 透過PNG白背景合成JPEG変換（一覧420px / 出力1200px）＆1.8MB自動再圧縮ガード
- 22バイト有効空ZIP生成 ＆ modifiedTimeハッシュ付き /tmp 衝突ゼロ展開（is_zipfileガード）
- 結合セル境界解決・安全見出し保護・横優先社外秘マスク・図形<a:t>抽出・サンドイッチ後検閲
- 完全無料（--mode local）ルールベース整形
- 9段階進捗 ⇄ 動き4種「見送り」双方向自動同期
- アトミック書込 ＆ Read-Merge-Write（saved_proposals / rep_catalogs / catalog_sent_history）
- 2段階フォールバック Left Join（既存親/子レコードを壊さず1対1結合）
- ホワイトリスト物理クリーン変換 ＆ 双方向HTML（縦スクロール⇄scroll-snapスライド）＆フリップブック
"""
from __future__ import annotations

import base64
import hashlib
import html as _html
import io
import json
import os
import random
import re
import shutil
import tempfile
import threading
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional
from urllib.parse import quote as _url_quote

from PIL import Image, ImageDraw, ImageFont

# =========================================================================
# 1. 共通定数（既存 views/proposals_view.py と完全一致）
# =========================================================================
DEPT_OPTIONS = ["共通", "1課", "2課"]
CHANNEL_OPTIONS = ["Amazon・EC", "生協", "量販", "法人・防災"]

PROGRESS_OPTIONS = [
    "起案中",
    "市場調査中",
    "原価・仕様検討",
    "サンプル確認",
    "営業預かり",
    "上長確認",
    "採用・商品化",
    "ヒット商品化",
    "見送り",
]

PROPOSAL_POINT_MAP = {
    "起案中": 1,
    "見送り": 1,
    "市場調査中": 10,
    "原価・仕様検討": 10,
    "サンプル確認": 10,
    "営業預かり": 10,
    "上長確認": 10,
    "採用・商品化": 25,
    "ヒット商品化": 50,
}

ACTION_OPTIONS = [
    "🔥 優先提案",
    "🔧 改良・原価見直し",
    "⏸️ 季節待ち",
    "🗃️ 見送り",
]

PRICE_MODES = {
    "retail_only": "参考上代のみ表示",
    "with_wholesale": "参考上代＋御社ご提案下代",
    "hide_price": "価格非表示（企画先行確認）",
}

INTERNAL_SECRET_PATTERNS = [
    "原価", "原価率", "仕入", "仕入先", "粗利", "利益率",
    "工場", "中国工場", "メーカー名", "発注先",
    "見積単価", "下代", "下代率", "仕切", "仕切り", "卸値", "納価", "掛率",
    "コスト", "金型代", "歩留", "不良率",
    "FOB", "CIF", "EXW", "USD", "RMB", "CNY", "社内", "稟議",
]

SAFE_HEADER_WHITELIST = [
    "参考上代", "希望小売", "上代", "サイズ", "寸法", "重量", "JAN",
    "材質", "素材", "入数", "カートン", "保存", "賞味", "特長", "特徴",
    "カラー", "色", "品番", "型番", "商品名", "品名", "電源", "電池",
    "原産国", "容量", "個装", "化粧箱", "パッケージ",
]

SECRET_SHEET_KEYWORDS = [
    "原価", "試算", "計算", "社内", "利益", "コスト", "仕入", "見積計算", "採算",
    "売上数量", "売上実績", "昨対表", "売上推移", "出荷実績", "集計表",
]


def is_valid_proposal_source(rel_path: str, file_name: str = "") -> bool:
    """
    既存 views/proposals_view.py の _is_valid_proposal_drive_item と100%同一の厳密抽出ルール：
      1) 拡張子が .xlsx / .xls / .pdf であること
      2) 没・ボツフォルダ（没 / botu / ボツ）配下でないこと
      3) ファイル名に「商品提案」または親フォルダ（相対パス）に「新商品の提案資料は」を含むこと
    """
    norm_p = unicodedata.normalize("NFC", str(rel_path or "")).replace("\\", "/").strip("/")
    fn = unicodedata.normalize("NFC", str(file_name or (norm_p.rsplit("/", 1)[-1] if norm_p else ""))).strip()
    if not fn or fn.startswith("~$") or fn.startswith("."):
        return False
    ext = os.path.splitext(fn or norm_p)[1].lower()
    if ext not in (".xlsx", ".xls", ".pdf"):
        return False
    dir_parts = [seg.strip().lower() for seg in norm_p.split("/")[:-1] if seg.strip()]
    if any(seg in ("没", "botu", "ボツ") for seg in dir_parts):
        return False
    return ("商品提案" in fn) or ("新商品の提案資料は" in norm_p)


def is_non_proposal_sheet_or_title(text: str) -> bool:
    """売上実績昨対表・売上数量・6桁年月のみ等の非企画書シートを除外判定する。"""
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    if not s:
        return False
    if re.fullmatch(r"20\d{4}", s):
        return True
    return any(kw in s for kw in ("売上数量", "売上実績", "昨対表", "売上推移", "出荷実績"))

CATEGORY_KEYWORDS = [
    ("防災トイレ", ["トイレ", "凝固剤", "排泄", "汚物袋", "防臭袋", "非常用トイレ"]),
    ("防災ライト", ["ライト", "ランタン", "懐中電灯", "ヘッドランプ", "LED", "ソーラー", "投光器"]),
    ("防災セット", ["防災セット", "リュック", "非常持出", "備蓄", "帰宅困難", "車載防災", "ペット防災"]),
    ("防犯・安全", ["防犯", "ブザー", "警報", "ハンマー", "ホイッスル", "安全", "ロック", "火災"]),
    ("介護・安全", ["介護", "シニア", "集音器", "耳かけ", "しっぷ", "貼", "手もとスピーカー", "老眼鏡"]),
    ("季節家電", ["冷却", "カイロ", "ファン", "ヒーター", "温冷", "サーキュレーター", "加湿"]),
    ("キッチン雑貨", ["キッチン", "調理", "保存", "水切り", "野菜", "保冷", "ボトル", "マグ"]),
    ("収納雑貨", ["収納", "ラック", "スタンド", "ケース", "ボックス", "フック", "整理"]),
]

FONT_BOLD_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
    r"C:\Windows\Fonts\YuGothB.ttc",
    r"C:\Windows\Fonts\meiryob.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
]

FONT_REG_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    r"C:\Windows\Fonts\YuGothM.ttc",
    r"C:\Windows\Fonts\meiryo.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
]


def load_jp_font(size: int, bold: bool = False):
    for p in (FONT_BOLD_CANDIDATES if bold else FONT_REG_CANDIDATES):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def get_proposal_points(status: str) -> int:
    return int(PROPOSAL_POINT_MAP.get(str(status or "").strip(), 1))


# =========================================================================
# 2. 不変キー＆ID生成（シート単位・Mac/Win/Drive濁点ズレ吸収）
# =========================================================================
def normalize_rel_path(rel_path: str) -> str:
    s = unicodedata.normalize("NFC", str(rel_path or "")).strip()
    s = s.replace("\\", "/")
    while s.startswith("./"):
        s = s[2:]
    s = re.sub(r"/+", "/", s).lstrip("/")
    return s.lower()


def normalize_sheet_name(sheet_name: str) -> str:
    return unicodedata.normalize("NFC", str(sheet_name or "")).strip()


def make_sheet_join_key(drive_rel_path: str, sheet_name: str = "") -> str:
    norm_p = normalize_rel_path(drive_rel_path)
    norm_s = normalize_sheet_name(sheet_name).lower()
    return f"{norm_p}::{norm_s}" if norm_s else norm_p


def make_proposal_sheet_key(drive_rel_path: str, sheet_name: str = "") -> str:
    """シート単位の不変ID（PROP-XXXXXXXXXX）を生成する。"""
    seed = make_sheet_join_key(drive_rel_path, sheet_name)
    digest = hashlib.sha1(seed.encode("utf-8")).hexdigest()[:10].upper()
    return f"PROP-{digest}"


def calc_bytes_md5(data: bytes) -> str:
    return hashlib.md5(data).hexdigest()


# =========================================================================
# 3. 透過PNG白背景合成JPEG変換 ＆ 1.8MB自動圧縮ガード
# =========================================================================
def convert_image_to_clean_jpeg(
    img_bytes: bytes,
    max_width: int = 1200,
    quality: int = 82,
) -> tuple[bytes, int, int]:
    """RGBA/LA/P透過画像を白背景(255,255,255)合成してJPEGへ安全変換する。"""
    im = Image.open(io.BytesIO(img_bytes))
    orig_w, orig_h = im.size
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
    return out.getvalue(), orig_w, orig_h


def encode_jpeg_b64_with_budget(
    jpeg_list: list[bytes],
    total_budget_bytes: int = 1_800_000,
) -> list[str]:
    """HTML添付画像合計が予算超過しそうな場合に自動で1段圧縮（幅900px・品質72）する。"""
    raw_total = sum(len(b) for b in jpeg_list)
    if raw_total <= total_budget_bytes:
        return [base64.b64encode(b).decode("ascii") for b in jpeg_list]

    compressed: list[bytes] = []
    for b in jpeg_list:
        try:
            cb, _, _ = convert_image_to_clean_jpeg(b, max_width=900, quality=72)
            compressed.append(cb)
        except Exception:
            compressed.append(b)
    return [base64.b64encode(b).decode("ascii") for b in compressed]


# =========================================================================
# 4. 有効な22バイト空ZIP生成 ＆ modifiedTimeハッシュ付き /tmp 安全解凍
# =========================================================================
def build_empty_valid_zip_bytes() -> bytes:
    """zipfile.BadZipFile を起こさない最小の有効ZIPアーカイブ（22バイト）を返す。"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED):
        pass
    return buf.getvalue()


def write_empty_drive_init_files(out_dir: str | Path, include_ai_idea_files: bool = False) -> dict[str, str]:
    """
    Googleドライブ事前配置用の空ファイル5本（AI発想JSON含む場合は7本）を出力する：
      - rep_catalogs.json ({})
      - catalog_sent_history.json ([])
      - proposal_ai_catalog.json ({})
      - proposal_thumbs_list.zip (22バイト有効空ZIP)
      - proposal_thumbs_out.zip (22バイト有効空ZIP)
      - [任意] ai_generated_ideas.json ([]) / company_bestsellers_top50.json ([])
    """
    base = Path(out_dir)
    base.mkdir(parents=True, exist_ok=True)
    files_map = {
        "rep_catalogs.json": b"{}\n",
        "catalog_sent_history.json": b"[]\n",
        "proposal_ai_catalog.json": b"{}\n",
        "proposal_thumbs_list.zip": build_empty_valid_zip_bytes(),
        "proposal_thumbs_out.zip": build_empty_valid_zip_bytes(),
    }
    if include_ai_idea_files:
        files_map["ai_generated_ideas.json"] = b"[]\n"
        files_map["rep_ai_ideas.json"] = b"{}\n"
        files_map["company_bestsellers_top50.json"] = b"[]\n"
    created: dict[str, str] = {}
    for fname, raw in files_map.items():
        p = base / fname
        p.write_bytes(raw)
        created[fname] = str(p)
    return created


def extract_zip_to_versioned_tempdir(
    zip_path: str | Path,
    kind: str = "list",
    mtime_token: str = "",
) -> Path:
    """
    ZIPを tempfile.gettempdir() 配下の modifiedTime ハッシュ付きディレクトリへ安全解凍する。
    - 同時アクセス時の上書き衝突をゼロ化
    - 展開完了後に同じ kind の旧バージョンフォルダ（asahi_prop_thumbs_{kind}_*）を自動掃除
    - 0バイト・破損ZIP・非ZIPでも zipfile.is_zipfile() ガードで絶対に落とさず空ディレクトリを返す
    """
    zp = Path(zip_path) if zip_path else None
    if not mtime_token:
        if zp and zp.is_file():
            try:
                st_inf = zp.stat()
                mtime_token = f"{int(st_inf.st_mtime)}_{st_inf.st_size}"
            except OSError:
                mtime_token = "missing"
        else:
            mtime_token = "empty"

    tmp_root = Path(tempfile.gettempdir())
    ver_hash = hashlib.sha1(f"{kind}:{mtime_token}".encode("utf-8")).hexdigest()[:10]
    target_dir = tmp_root / f"asahi_prop_thumbs_{kind}_{ver_hash}"
    done_marker = target_dir / ".extracted_ok"

    def _cleanup_old_dirs() -> None:
        prefix = f"asahi_prop_thumbs_{kind}_"
        try:
            for cand in tmp_root.glob(f"{prefix}*"):
                if cand.is_dir() and cand.name != target_dir.name:
                    shutil.rmtree(cand, ignore_errors=True)
        except Exception:
            pass

    if done_marker.is_file():
        _cleanup_old_dirs()
        return target_dir

    target_dir.mkdir(parents=True, exist_ok=True)
    if not zp or not zp.is_file():
        _cleanup_old_dirs()
        return target_dir

    try:
        if zp.stat().st_size < 22 or not zipfile.is_zipfile(zp):
            _cleanup_old_dirs()
            return target_dir
        with zipfile.ZipFile(zp, "r") as zf:
            for member in zf.infolist():
                if member.is_dir():
                    continue
                # パストラバーサル防止：basenameのみ採用
                safe_nm = os.path.basename(member.filename.replace("\\", "/"))
                if not safe_nm or safe_nm.startswith("."):
                    continue
                dst = target_dir / safe_nm
                if not dst.exists():
                    dst.write_bytes(zf.read(member.filename))
        done_marker.write_text(mtime_token, encoding="utf-8")
    except Exception:
        pass
    _cleanup_old_dirs()
    return target_dir


# =========================================================================
# 5. 結合セル境界解決・社外秘マスク・図形<a:t>抽出・サンドイッチ検閲
# =========================================================================
def find_secret_hits(text: str) -> list[str]:
    if not text:
        return []
    hits: list[str] = []
    upper_t = text.upper()
    for kw in INTERNAL_SECRET_PATTERNS:
        if kw.upper() in upper_t:
            hits.append(kw)
    if re.search(r"(\$|＄|\bUSD\b|\bRMB\b|\bCNY\b|[0-9]+(?:\.[0-9]+)?元)", text, re.IGNORECASE):
        hits.append("外貨表記")
    return sorted(set(hits))


def is_safe_header_text(text: str) -> bool:
    t = str(text or "").strip()
    if not t:
        return False
    low = t.lower()
    return any(w.lower() in low for w in SAFE_HEADER_WHITELIST)


def _looks_like_secret_value(text: str) -> bool:
    t = str(text or "").strip()
    if not t or len(t) > 30:
        return False
    if re.search(r"[0-9０-９¥￥$€元％%]", t):
        return True
    return len(t) <= 14


def build_merged_cell_map(ws) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    mmap: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for rng in getattr(ws, "merged_cells", []).ranges:
        bounds = (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                mmap[(r, c)] = bounds
    return mmap


def iter_target_proposal_sheets(wb) -> tuple[list[Any], list[str]]:
    """非表示シート・社外秘シート名・売上集計シート名を除外した処理対象シート一覧を返す。"""
    targets: list[Any] = []
    skipped: list[str] = []
    for ws in wb.worksheets:
        if getattr(ws, "sheet_state", "visible") != "visible":
            skipped.append(f"{ws.title} (非表示シート)")
            continue
        title_s = str(ws.title or "")
        if any(kw in title_s for kw in SECRET_SHEET_KEYWORDS) or is_non_proposal_sheet_or_title(title_s):
            skipped.append(f"{title_s} (除外シート名)")
            continue
        targets.append(ws)
    return targets, skipped


def extract_drawing_texts_from_xlsx(xlsx_bytes: bytes) -> tuple[list[str], list[str]]:
    """Excel図形・テキストボックス内の <a:t> テキストを抽出し、社外秘行を隔離する。"""
    clean_tb: list[str] = []
    masked_tb: list[str] = []
    try:
        with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as zf:
            for name in zf.namelist():
                if name.startswith("xl/drawings/drawing") and name.endswith(".xml"):
                    root = ET.fromstring(zf.read(name))
                    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
                    for p in root.findall(".//a:p", ns):
                        line = "".join(t.text or "" for t in p.findall(".//a:t", ns)).strip()
                        if not line:
                            continue
                        hits = find_secret_hits(line)
                        if hits:
                            masked_tb.append(f"[図形:{','.join(hits)}] {line[:50]}")
                        else:
                            clean_tb.append(line)
    except Exception:
        pass
    return clean_tb, masked_tb


def extract_and_mask_worksheet(ws, max_row: int = 100, max_col: int = 40) -> dict[str, Any]:
    """結合セル境界解決・安全見出しホワイトリスト保護・横並び優先/縦フォールバックの社外秘マスク。"""
    mmap = build_merged_cell_map(ws)
    grid: dict[tuple[int, int], str] = {}
    actual_max_r = min(int(getattr(ws, "max_row", 1) or 1), max_row)
    actual_max_c = min(int(getattr(ws, "max_column", 1) or 1), max_col)

    for r in range(1, actual_max_r + 1):
        for c in range(1, actual_max_c + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None and str(v).strip():
                grid[(r, c)] = str(v).strip()

    masked_coords: set[tuple[int, int]] = set()
    masked_logs: list[str] = []
    protected_logs: list[str] = []
    needs_review_logs: list[str] = []

    for (r, c), text in sorted(grid.items()):
        hits = find_secret_hits(text)
        if not hits:
            continue
        # 安全見出し（例：「参考上代」「JAN」）で、かつ原価・仕入・粗利等の強社外秘を含まない場合は保護
        if is_safe_header_text(text) and not any(
            k in text for k in ("原価", "仕入", "粗利", "下代", "仕切", "工場", "利益率")
        ):
            protected_logs.append(f"R{r}C{c} [安全見出し保護]: {text[:40]}")
            continue

        masked_coords.add((r, c))
        masked_logs.append(f"R{r}C{c} [{','.join(hits)}]: {text[:45]}")

        # パターンA：同セル内に値が同居（例「仕入原価：380円」）なら隣接セルは触らない
        if re.search(r"[:：]\s*\S+|[0-9０-９]+[円¥￥%％]", text):
            continue

        min_r, min_c, max_r, max_c = mmap.get((r, c), (r, c, r, c))
        right_coord = (min_r, max_c + 1)
        below_coord = (max_r + 1, min_c)

        right_val = grid.get(right_coord, "")
        below_val = grid.get(below_coord, "")

        # パターンB：横並び優先
        if right_val:
            if is_safe_header_text(right_val):
                protected_logs.append(f"R{right_coord[0]}C{right_coord[1]} [右隣・安全見出し保護]: {right_val[:40]}")
            elif _looks_like_secret_value(right_val):
                masked_coords.add(right_coord)
                masked_logs.append(f"R{right_coord[0]}C{right_coord[1]} [右隣マスク]: {right_val[:45]}")
                continue
            else:
                needs_review_logs.append(f"R{right_coord[0]}C{right_coord[1]} [右隣長文・要確認]: {right_val[:45]}")

        # パターンC：右隣が空 or 安全見出しの場合のみ真下を判定
        if below_val:
            if is_safe_header_text(below_val):
                protected_logs.append(f"R{below_coord[0]}C{below_coord[1]} [真下・安全見出し保護]: {below_val[:40]}")
            elif _looks_like_secret_value(below_val):
                masked_coords.add(below_coord)
                masked_logs.append(f"R{below_coord[0]}C{below_coord[1]} [真下マスク]: {below_val[:45]}")
            else:
                needs_review_logs.append(f"R{below_coord[0]}C{below_coord[1]} [真下長文・要確認]: {below_val[:45]}")

    clean_lines: list[str] = []
    for r in range(1, actual_max_r + 1):
        row_vals = []
        for c in range(1, actual_max_c + 1):
            if (r, c) in grid and (r, c) not in masked_coords:
                val = grid[(r, c)]
                row_vals.append(val)
        if row_vals:
            line = " / ".join(row_vals)
            clean_lines.append(line)
            if re.search(r"[¥￥$]|(?<!\d)\d{2,6}円|\d+[%％]", line) and not is_safe_header_text(line):
                needs_review_logs.append(f"R{r} [残存数値要確認]: {line[:55]}")

    return {
        "clean_text": "\n".join(clean_lines),
        "clean_lines": clean_lines,
        "masked_logs": masked_logs,
        "protected_logs": protected_logs,
        "needs_review_logs": sorted(set(needs_review_logs)),
    }


def _parse_market_num(val: Any) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = unicodedata.normalize("NFKC", str(val)).replace(",", "").replace("¥", "").replace("￥", "").replace("円", "").replace("個", "").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return 0.0
    try:
        return float(m.group(0))
    except ValueError:
        return 0.0


def extract_sellersprite_market_data(ws, max_row: int = 120, max_col: int = 85) -> dict[str, Any]:
    """
    企画書Excel内（例：C52〜C58）に貼られたセラースプライトの月別販売データ表
    （「月 / 販売数 / 販売額(￥)」形式・1シート複数競合並列にも対応）を自動抽出・集計する。
    """
    actual_r = min(int(getattr(ws, "max_row", 1) or 1), max_row)
    actual_c = min(int(getattr(ws, "max_column", 1) or 1), max_col)

    def _cval(r: int, c: int) -> str:
        if r < 1 or c < 1 or r > actual_r or c > actual_c:
            return ""
        v = ws.cell(row=r, column=c).value
        return "" if v is None else str(v).strip()

    tables: list[dict[str, Any]] = []
    used_headers: set[tuple[int, int]] = set()

    for r in range(1, actual_r + 1):
        for c in range(1, actual_c):
            if (r, c) in used_headers:
                continue
            h1 = unicodedata.normalize("NFKC", _cval(r, c)).replace(" ", "")
            h2 = unicodedata.normalize("NFKC", _cval(r, c + 1)).replace(" ", "")
            if h1 not in ("月", "年月", "対象月", "時期") or not any(k in h2 for k in ("販売数", "販売個数", "売れ数", "売上数")):
                continue
            h3 = unicodedata.normalize("NFKC", _cval(r, c + 2)).replace(" ", "") if c + 2 <= actual_c else ""
            has_sales_col = any(k in h3 for k in ("販売額", "売上", "金額", "￥", "¥"))
            used_headers.add((r, c))

            # 1行上に競合ブランド名・商品名ラベルがあれば取得
            brand_lbl = _cval(r - 1, c) if r > 1 else ""
            if not brand_lbl and r > 1:
                brand_lbl = _cval(r - 1, c + 1)
            if not brand_lbl or len(brand_lbl) > 36:
                brand_lbl = f"Amazon競合 #{len(tables) + 1}"

            monthly_rows: list[dict[str, Any]] = []
            empty_streak = 0
            for rr in range(r + 1, actual_r + 1):
                ym_raw = unicodedata.normalize("NFKC", _cval(rr, c))
                m_ym = re.search(r"(20\d{2})[-/年](\d{1,2})", ym_raw)
                if not m_ym:
                    if not ym_raw:
                        empty_streak += 1
                        if empty_streak >= 3:
                            break
                    continue
                empty_streak = 0
                ym_norm = f"{m_ym.group(1)}-{int(m_ym.group(2)):02d}"
                qty_raw = ws.cell(row=rr, column=c + 1).value
                if qty_raw is None or str(qty_raw).strip() == "":
                    continue
                qty = int(round(_parse_market_num(qty_raw)))
                sales = int(round(_parse_market_num(ws.cell(row=rr, column=c + 2).value))) if has_sales_col else 0
                if qty >= 0:
                    monthly_rows.append({"ym": ym_norm, "qty": qty, "sales": sales})

            if not monthly_rows:
                continue

            # 年月降順（最新月先頭）に重複除去して整列
            seen_ym: set[str] = set()
            dedup_rows: list[dict[str, Any]] = []
            for mr in sorted(monthly_rows, key=lambda x: x["ym"], reverse=True):
                if mr["ym"] not in seen_ym:
                    seen_ym.add(mr["ym"])
                    dedup_rows.append(mr)

            last12 = dedup_rows[:12]
            m_cnt = len(last12)
            sum_qty_12 = sum(x["qty"] for x in last12)
            sum_sales_12 = sum(x["sales"] for x in last12)
            avg_m_qty = int(round(sum_qty_12 / max(1, m_cnt)))
            est_annual_qty = sum_qty_12 if m_cnt >= 12 else int(round(avg_m_qty * 12))
            est_annual_sales = sum_sales_12 if m_cnt >= 12 else int(round((sum_sales_12 / max(1, m_cnt)) * 12))
            avg_price = int(round(sum_sales_12 / sum_qty_12)) if (sum_qty_12 > 0 and sum_sales_12 > 0) else 0

            tables.append({
                "label": brand_lbl,
                "latest_ym": last12[0]["ym"],
                "latest_qty": last12[0]["qty"],
                "avg_monthly_qty": avg_m_qty,
                "annual_qty": est_annual_qty,
                "actual_months": m_cnt,
                "actual_sum_qty": sum_qty_12,
                "annual_sales": est_annual_sales,
                "avg_unit_price": avg_price,
                "monthly_rows": last12,
            })

    if not tables:
        return {}

    # 複数競合がある場合は最も月平均販売数が多い代表テーブルをサマリー指標へ採用
    best = max(tables, key=lambda t: (t["avg_monthly_qty"], t["annual_qty"]))
    return {
        "has_data": True,
        "table_count": len(tables),
        "primary_label": best["label"],
        "latest_ym": best["latest_ym"],
        "latest_qty": best["latest_qty"],
        "avg_monthly_qty": best["avg_monthly_qty"],
        "annual_qty": best["annual_qty"],
        "actual_months": best["actual_months"],
        "annual_sales": best["annual_sales"],
        "avg_unit_price": best["avg_unit_price"],
        "tables": tables,
    }


def post_redact_ai_output(ai_dict: dict[str, Any]) -> list[str]:
    """サンドイッチ後検閲：社外出力用フィールドに社外秘ワード・外貨が混入していないか検査。"""
    safe_copy = {k: v for k, v in (ai_dict or {}).items() if k != "buyer_qa_memo"}
    serialized = json.dumps(safe_copy, ensure_ascii=False)
    return find_secret_hits(serialized)


# =========================================================================
# 6. 完全無料（--mode local）ルールベース整形エンジン
# =========================================================================
PROPOSAL_FORM_NOISE_PATTERNS = [
    "新商品企画用紙", "新商品企画・改善提案", "創り事用紙", "改善提案・創り事",
    "商品企画用紙", "報奨金", "旭電機化成", "改訂",
    "●タイトル", "●商品図", "●商品説明", "●商品予想実売", "●類似商品",
    "販売個数（分かれば）", "課題の影響している人数", "分かる範囲の情報を記載",
]

PROPOSAL_FORM_EXACT_NOISE = {
    "タイトル", "企画書", "提案書", "商品企画書", "新商品企画", "改善提案",
    "商品名", "品名", "商品説明", "商品図", "類似商品", "参考", "備考", "メモ",
    "提案者", "提出日", "日付", "部署", "担当", "担当者", "営業1課", "営業2課",
}

KNOWN_STAFF_SURNAMES = (
    "小泉", "河端", "安部", "原", "西山", "萩原", "田中", "水原",
    "川村", "穴山", "鈴木", "松平", "佐藤", "高橋", "伊藤", "渡辺", "山本", "中村", "小林",
)

OFFICE_BRANCH_WORDS = ("横浜", "大阪", "東京", "本社", "営業所", "営業部", "1課", "2課", "１課", "２課", "開発", "企画部")

_BRACKET_EXCLUSIVE_RE = re.compile(
    r"[（(\[［【][^）)\]］】]*(?:専用|様専用|様向け)[）)\]］】]"
)

# 機能説明として残す完全一致リスト（「山田防災専用」等は一致しないので除去される）
_FUNCTIONAL_EXACT_RE = re.compile(
    r"^(?:屋内|屋外|室内|車載|車内|電池|乾電池|単[1-4]電池|USB|AC|DC|防水|防滴|"
    r"壁掛(?:け)?|卓上|携帯|男性|女性|子供|子ども|キッズ|シニア|介護|ペット|"
    r"防災|緊急|非常|業務|家庭|左手|右手|片手|冷|温|夏|冬|スマホ|PC|玄関|風呂|浴室|キッチン)専用$"
)

REP_AI_IDEA_GEMINI_MAX_CHARS = 6000


def strip_client_exclusive_tag(name: str) -> str:
    """
    商品名から取引先名っぽい『（こもり専用）』『（山田防災専用）』等を除去する。
    機能説明の完全一致（『（屋内専用）』『（乾電池専用）』『（防災専用）』等）のみ保持する。
    """
    def _repl(m: re.Match) -> str:
        raw = m.group(0)
        inner = unicodedata.normalize("NFKC", raw[1:-1]).strip()
        if "様" not in inner and _FUNCTIONAL_EXACT_RE.match(inner):
            return raw
        return ""

    cleaned = _BRACKET_EXCLUSIVE_RE.sub(_repl, str(name or ""))
    return re.sub(r"[\s　]{2,}", " ", cleaned).strip()


def format_customer_honorific(name: str, suffix: str = "様") -> str:
    """敬称の二重付与（例：『ご提案先企業様様』『ご担当者様 様』）を防止する共通ヘルパー。"""
    s = str(name or "").strip()
    if not s:
        return ""
    if s.endswith(("様", "御中", "殿", "さん", "先生")):
        return s
    return f"{s} {suffix}" if suffix == "様" else f"{s}{suffix}"


def is_proposal_form_noise_text(text: str) -> bool:
    """帳票ヘッダ（新商品企画用紙・タイトル・拠点＋担当者名等）をノイズとして判定する。"""
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    if not s:
        return True
    s_clean = re.sub(r"^[・●◆■\-\*\s]+", "", s).strip()
    if not s_clean or s_clean in PROPOSAL_FORM_EXACT_NOISE:
        return True
    if any(p in s_clean for p in PROPOSAL_FORM_NOISE_PATTERNS):
        return True
    # 拠点＋担当者名（例：「横浜 鈴木一弘」「大阪 水原」）や短い氏名行を除外
    if len(s_clean) <= 18:
        has_branch = any(b in s_clean for b in OFFICE_BRANCH_WORDS)
        has_staff = any(nm in s_clean for nm in KNOWN_STAFF_SURNAMES)
        if has_branch and has_staff:
            return True
        if has_staff and re.fullmatch(r"[\u4e00-\u9fff\u3040-\u309f\u30a0-\u30ff\s　・／/]{2,10}", s_clean):
            # 短い漢字/カナ文字列が苗字で始まり、商品語彙を含まない場合は氏名ヘッダとみなす
            if any(s_clean.startswith(nm) for nm in KNOWN_STAFF_SURNAMES):
                return True
    # 「2025/12/01」「2025年12月」「No.1」だけのヘッダ行
    if re.fullmatch(r"(?:20\d{2}[/\-年]\d{1,2}(?:[/\-月]\d{1,2}日?)?|No\.?\s*\d+|Ver\.?\s*[\d.]+)", s_clean, re.IGNORECASE):
        return True
    return False


def sanitize_text_for_ai_prompt(text: str, max_len: int = 800) -> str:
    """
    AI相談プロンプト・種ファイル出力用の二重検閲サニタイザ：
      1) 帳票ヘッダノイズ行を除外
      2) 社外秘ワード（原価・仕入先・粗利・外貨等）を含むセグメントを完全除外
      3) 社員名＋拠点表記をマスク（個人名を一切出さない）
    """
    if not text:
        return ""
    clean_parts: list[str] = []
    for raw_line in str(text).splitlines():
        segs = [x.strip() for x in raw_line.split("/") if x.strip()]
        kept_segs: list[str] = []
        for seg in segs:
            if is_proposal_form_noise_text(seg):
                continue
            if find_secret_hits(seg):
                continue
            # 文中の拠点＋氏名表記を念のため除去
            s_out = seg
            for br in OFFICE_BRANCH_WORDS:
                for nm in KNOWN_STAFF_SURNAMES:
                    s_out = re.sub(rf"{re.escape(br)}[\s　]*{re.escape(nm)}[\u4e00-\u9fff]{{0,3}}", "", s_out)
            for nm in KNOWN_STAFF_SURNAMES:
                s_out = re.sub(rf"(?:提案者|担当|作成)[：:\s]*{re.escape(nm)}[\u4e00-\u9fff]{{0,3}}", "", s_out)
            s_out = s_out.strip(" /・　")
            if s_out and not is_proposal_form_noise_text(s_out) and not find_secret_hits(s_out):
                kept_segs.append(s_out)
        if kept_segs:
            line_joined = " / ".join(kept_segs)
            if line_joined not in clean_parts:
                clean_parts.append(line_joined)
    joined = "\n".join(clean_parts).strip()
    return joined[:max_len]


def classify_product_category(text: str) -> str:
    """商品名・企画テキストからカテゴリを推定する純粋関数。"""
    s = str(text or "").lower()
    for cat_nm, kws in CATEGORY_KEYWORDS:
        if any(k.lower() in s for k in kws):
            return cat_nm
    return "生活便利"


def analyze_market_seasonality(
    market_data: Optional[dict[str, Any]],
    now_month: Optional[int] = None,
) -> dict[str, Any]:
    """
    セラースプライト月別推移データから最大ピーク月と『今仕込み時（現在月の3〜5ヶ月後ピーク）』を判定する。
    """
    md = market_data if isinstance(market_data, dict) else {}
    tables = md.get("tables") or []
    month_totals: dict[int, int] = {}
    for tb in tables:
        if not isinstance(tb, dict):
            continue
        for row in (tb.get("monthly_rows") or []):
            if not isinstance(row, dict):
                continue
            ym = str(row.get("ym") or "").strip()
            m_match = re.search(r"-(\d{1,2})$", ym)
            if not m_match:
                continue
            mo = int(m_match.group(1))
            if 1 <= mo <= 12:
                month_totals[mo] = month_totals.get(mo, 0) + max(0, int(row.get("qty") or 0))

    if not month_totals or max(month_totals.values()) <= 0:
        return {
            "peak_month": None,
            "peak_qty": 0,
            "months_until_peak": None,
            "is_prep_season": False,
            "badge_label": "",
        }

    peak_month = max(month_totals.items(), key=lambda kv: (kv[1], -kv[0]))[0]
    peak_qty = int(month_totals[peak_month])
    cur_m = int(now_month) if now_month is not None else datetime.now().month
    diff = (peak_month - cur_m) % 12
    months_until = 12 if diff == 0 else diff
    is_prep = 3 <= months_until <= 5
    badge_label = f"📈 {peak_month}月ピーク（仕込み時）" if is_prep else ""
    return {
        "peak_month": peak_month,
        "peak_qty": peak_qty,
        "months_until_peak": months_until,
        "is_prep_season": is_prep,
        "badge_label": badge_label,
    }


def is_treasure_proposal(
    item: dict[str, Any],
    *,
    min_monthly_qty: int = 300,
    min_annual_qty: int = 3000,
    stale_days_threshold: int = 60,
) -> bool:
    """
    💎 お宝発掘（市場大×未商品化）判定：
      - セラースプライトで月販300個以上（または年販3,000個以上）の市場規模があり、
      - かつ進捗が『起案中』『見送り』または滞留60日超（採用・商品化／ヒット商品化は除く）
    """
    status = str(item.get("status") or "").strip()
    if status in ("採用・商品化", "ヒット商品化"):
        return False
    m_mo = int(item.get("market_monthly_qty") or 0)
    m_yr = int(item.get("market_annual_qty") or 0)
    if m_mo < min_monthly_qty and m_yr < min_annual_qty:
        return False
    stale = int(item.get("stale_days") or 0)
    action_tag = str(item.get("action_tag") or "")
    return (status in ("起案中", "見送り")) or (action_tag == "🗃️ 見送り") or (stale >= stale_days_threshold)


def build_company_bestsellers_top50_from_df(
    df: Any,
    *,
    top_n: int = 50,
    months: int = 12,
) -> list[dict[str, Any]]:
    """
    既存売上DFから『直近12ヶ月（満たない場合は全期間）』の販売数量ベースTOP50を抽出する純粋関数。
    【ホワイトリスト厳守】rank / sku / name / category の4項目のみ出力し、
    原価・粗利・販売金額・単価・取引先名・担当者名は一切参照・出力しない。
    """
    if df is None or getattr(df, "empty", True):
        return []
    cols = set(getattr(df, "columns", []))
    if "商品名" not in cols or "数量" not in cols:
        return []

    sub = df
    try:
        import pandas as _pd
        if "日付_dt" in cols:
            dt_s = _pd.to_datetime(sub["日付_dt"], errors="coerce")
            max_dt = dt_s.max()
            if _pd.notna(max_dt):
                cutoff = max_dt - _pd.DateOffset(months=max(1, int(months)))
                recent = sub[dt_s >= cutoff]
                if not recent.empty:
                    sub = recent
        elif "年月" in cols:
            ym_vals = sorted({str(x).strip() for x in sub["年月"].dropna().unique() if re.match(r"^20\d{2}[-/]\d{1,2}$", str(x).strip())})
            if len(ym_vals) > months:
                keep_yms = set(ym_vals[-months:])
                recent = sub[sub["年月"].astype(str).str.strip().isin(keep_yms)]
                if not recent.empty:
                    sub = recent

        need_cols = ["商品名", "数量"] + (["商品コード"] if "商品コード" in cols else [])
        work = sub[need_cols].copy()
        work["数量"] = _pd.to_numeric(work["数量"], errors="coerce").fillna(0)
        work["商品名"] = work["商品名"].fillna("").astype(str).map(strip_client_exclusive_tag)
        work = work[(work["商品名"] != "") & (work["数量"] > 0)]
        if work.empty:
            return []

        if "商品コード" in work.columns:
            work["商品コード"] = work["商品コード"].fillna("").astype(str).str.strip()
            # ベース名（〇〇専用除去後）で合算し、取引先別バリエーションのTOP50偏りを防止
            agg = (
                work.groupby("商品名", as_index=False)
                .agg(数量=("数量", "sum"), 商品コード=("商品コード", "first"))
                .sort_values("数量", ascending=False)
                .head(max(1, int(top_n)))
            )
            rows = agg.to_dict("records")
        else:
            agg = (
                work.groupby("商品名", as_index=False)["数量"]
                .sum()
                .sort_values("数量", ascending=False)
                .head(max(1, int(top_n)))
            )
            rows = [{"商品コード": "", "商品名": r["商品名"], "数量": r["数量"]} for r in agg.to_dict("records")]
    except Exception:
        return []

    out: list[dict[str, Any]] = []
    for idx_r, r in enumerate(rows, 1):
        nm = strip_client_exclusive_tag(str(r.get("商品名") or ""))
        sku = str(r.get("商品コード") or "").strip()
        if not nm or find_secret_hits(nm):
            continue
        out.append({
            "rank": idx_r,
            "sku": sku,
            "name": nm,
            "category": classify_product_category(nm),
        })
    return out


def _format_market_summary_for_prompt(item: dict[str, Any]) -> str:
    """AI相談プロンプト埋め込み用の安全な市場データ要約（原価・社外秘ゼロ）。"""
    m_mo = int(item.get("market_monthly_qty") or 0)
    m_yr = int(item.get("market_annual_qty") or 0)
    md = item.get("market_data") or {}
    tables = md.get("tables") or []
    avg_price = 0
    if tables and isinstance(tables[0], dict):
        avg_price = int(tables[0].get("avg_unit_price") or 0)
    seas = analyze_market_seasonality(md)
    parts: list[str] = []
    if m_mo > 0:
        parts.append(f"月平均販売数 約{m_mo:,}個")
    if m_yr > 0:
        parts.append(f"年間販売数 約{m_yr:,}個")
    if avg_price > 0:
        parts.append(f"市場平均実売単価 約¥{avg_price:,}")
    if seas.get("peak_month"):
        peak_note = f"最大ピーク {seas['peak_month']}月"
        if seas.get("is_prep_season"):
            peak_note += "（★今が3〜5ヶ月前の仕込み適期）"
        parts.append(peak_note)
    return " ／ ".join(parts) if parts else "（市場実売データ未登録）"


def build_idea_lab_prompts(item: dict[str, Any]) -> dict[str, str]:
    """
    詳細モーダル『🧪 新商品発想・改良ラボ』用の3種ワンクリックコピー相談文を生成（完全無料・社外秘＆個人名ゼロ）。
    """
    title = sanitize_text_for_ai_prompt(str(item.get("title") or "新規商品企画"), max_len=60) or "新規商品企画"
    cat = str(item.get("category") or "生活便利")
    chs = "・".join(item.get("channels") or ["生協", "Amazon・EC", "量販"])
    feats = sanitize_text_for_ai_prompt(str(item.get("features_text") or ""), max_len=240)
    clean_excerpt = sanitize_text_for_ai_prompt(str(item.get("clean_text") or ""), max_len=360)
    mkt_line = _format_market_summary_for_prompt(item)
    memo_safe = sanitize_text_for_ai_prompt(str(item.get("memo") or ""), max_len=160)
    status = str(item.get("status") or "起案中")

    common_ctx = (
        f"【対象企画】{title}\n"
        f"【カテゴリ】{cat} ／ 【想定販路】{chs}\n"
        f"【特長・仕様メモ】{feats or '（記載なし）'}\n"
        f"【Amazon市場実売データ（参考）】{mkt_line}\n"
        + (f"【補足仕様（抜粋）】{clean_excerpt}\n" if clean_excerpt else "")
    )

    improve = (
        "あなたは生活雑貨・防災・シニア向け商品のヒットメーカー開発担当です。\n"
        "以下の企画をもとに、競合商品に勝てる【改良・派生の新商品アイデアを3案】提案してください。\n\n"
        f"{common_ctx}\n"
        "【出力してほしい項目（各案ごと）】\n"
        "1. 新商品名案（キャッチーに）\n"
        "2. 競合レビューの不満を潰す『1点突破の改良ポイント』\n"
        "3. ターゲットをずらした新しい売り方（シニア／子育て／車載／法人備蓄など）\n"
        "4. 売場・ECで選ばれる決め手（1行キャッチ）"
    )

    revive = (
        "あなたは眠っているボツ企画をヒット商品へ再生させる商品開発コンサルタントです。\n"
        "以下の企画は現在『" + status + "』で止まっています。"
        "見送り・停滞の壁を突破する【敗者復活リニューアル案を3案】提案してください。\n\n"
        f"{common_ctx}"
        + (f"【停滞・検討メモ（抜粋）】{memo_safe}\n" if memo_safe else "")
        + "\n【出力してほしい項目（各案ごと）】\n"
        "1. 復活コンセプト（なぜ今なら売れるのか）\n"
        "2. 販路チェンジ提案（例：量販→生協カタログ／ECセット／法人防災ノベルティ）\n"
        "3. 仕様・セット内容の引き算または足し算アイデア\n"
        "4. 次の企画会議で通すための『ひとこと推し理由』"
    )

    arm = (
        "あなたは生協・量販・ECバイヤーの心理を熟知したトップ営業企画担当です。\n"
        "以下の企画をバイヤー・企画会議へ通すための【提案書・商談の武装セット】を作成してください。\n\n"
        f"{common_ctx}\n"
        "【出力してほしい項目】\n"
        "1. 市場実売データから逆算した『狙うべき実売価格帯の目安』とその根拠\n"
        "2. 企画書にそのまま貼れる『企画の狙い・差別化 3行サマリー』\n"
        "3. バイヤーから飛んでくる厳しい想定ツッコミ3問と、データに基づく切り返しトーク"
    )

    return {"improve": improve, "revive": revive, "arm": arm}


def build_tray_mashup_prompt(items: list[dict[str, Any]], customer_name: str = "") -> str:
    """左トレイで選択中の企画（2〜5件）を掛け合わせた新商品・セット案発想プロンプト（社外秘＆個人名ゼロ）。"""
    picked = list(items or [])[:5]
    lines: list[str] = []
    for idx_i, it in enumerate(picked, 1):
        t = sanitize_text_for_ai_prompt(str(it.get("title") or ""), max_len=50) or f"企画{idx_i}"
        c = str(it.get("category") or "生活便利")
        f = sanitize_text_for_ai_prompt(str(it.get("features_text") or ""), max_len=120)
        mkt = _format_market_summary_for_prompt(it)
        lines.append(f"{idx_i}. {t}（{c}）｜ 特長：{f or '—'} ｜ 市場：{mkt}")

    cust_hint = f"【想定提案先】{format_customer_honorific(customer_name)}\n" if str(customer_name or "").strip() and "ご提案先企業" not in str(customer_name) else ""
    return (
        "あなたは生活雑貨・防災メーカーの新商品企画ディレクターです。\n"
        "以下の選択中企画を掛け合わせて、【新しいセット企画 または 機能融合の新商品アイデアを3案】考えてください。\n\n"
        f"{cust_hint}"
        "【掛け合わせる企画リスト】\n"
        + "\n".join(lines)
        + "\n\n【出力してほしい項目（各案ごと）】\n"
        "1. 新セット／新商品名案\n"
        "2. 組み合わせることで生まれる新しい利用シーン（単品では買わない人が欲しくなる理由）\n"
        "3. おすすめ販路（生協／Amazon・EC／量販／法人ギフト）と売場POPコピー\n"
        "4. パッケージ・同梱の工夫アイデア"
    )


IDEA_SHUFFLE_ANGLES: list[tuple[str, str]] = [
    ("🎁 ギフト・敬老の日／母の日向け化", "自分用ではなく『親や家族に贈りたくなる』安心・高見え設計へ転換する"),
    ("🎒 フェーズフリー（普段使い＋防災）", "しまい込まず毎日リビングや玄関で使えて、停電・災害時もそのまま役立つ仕様にする"),
    ("👵 シニアのワンタッチ・迷わない操作", "小さな文字・複雑な操作・固いフタを撤廃し、片手・大ボタン・ひと目で分かる設計にする"),
    ("🛠️ 競合レビューの不満1点潰し", "既存ヒット商品の『あとここが惜しい（重い・洗いにくい・すぐ壊れる・場所を取る）』を1点徹底改善する"),
    ("📐 省スペース・隙間／マグネット収納化", "玄関・冷蔵庫・デスク脇・車のドアポケットにスッキリ収まる薄型・吊り下げ形状にする"),
    ("🚗 車載・アウトドア・通勤バッグ兼用", "家の中だけでなく車中泊・ドライブ・持ち歩きでも使える振動・防水・軽量対応にする"),
    ("🐾 ペット・小さな子ども安心設計", "誤飲・ケガ・転倒・におい対策など、家族とペットに優しい安全機能を前面に出す"),
    ("🔁 消耗品リピート型（本体＋替えパック）", "初回導入しやすく、後から替えパック・補充用が継続購入されるリピート構造を作る"),
    ("🏢 法人ノベルティ・オフィス備蓄向け", "A4ファイルサイズや名入れ対応など、企業・自治体がまとめて導入しやすい規格に合わせる"),
    ("🌤️ 季節ピーク特化（夏猛暑／冬停電対策）", "猛暑・台風・冬の寒波など季節の困りごとピーク3ヶ月前にドンピシャで刺さる提案にする"),
]


def _strip_leading_emoji(text: str) -> str:
    return re.sub(r"^[^\w\u3040-\u30ff\u4e00-\u9fff「『【]+", "", str(text or "")).strip()


def build_topic_and_prompt_from_selection(
    picked_bs: dict[str, Any],
    picked_prop: dict[str, Any],
    angle_title: str,
    angle_desc: str = "",
) -> dict[str, Any]:
    """
    選択またはシャッフルされた『①自社売れ筋 × ②過去企画 × ③発想の切り口』から、
    表示カード情報・3要素が一目で分かる初期アイデア名・Gemini相談プロンプトを生成する純粋関数。
    """
    bs_name = sanitize_text_for_ai_prompt(strip_client_exclusive_tag(str(picked_bs.get("name") or "")), max_len=60) or "自社主力商品"
    bs_cat = str(picked_bs.get("category") or classify_product_category(bs_name))
    bs_rank = int(picked_bs.get("rank") or 1)
    p_title = sanitize_text_for_ai_prompt(strip_client_exclusive_tag(str(picked_prop.get("title") or "")), max_len=60) or "新規商品企画"
    p_cat = str(picked_prop.get("category") or "生活便利")
    p_feat = sanitize_text_for_ai_prompt(str(picked_prop.get("features_text") or ""), max_len=160)
    p_mkt = _format_market_summary_for_prompt(picked_prop)

    ag_title_clean = sanitize_text_for_ai_prompt(str(angle_title or "").strip(), max_len=50) or "新しい価値の掛け合わせ"
    ag_desc_clean = sanitize_text_for_ai_prompt(str(angle_desc or "").strip(), max_len=120) or "既存顧客の困りごとを1点突破で解決する独自設計"
    ag_short = _strip_leading_emoji(ag_title_clean) or ag_title_clean
    default_idea_title = f"{bs_name[:16]} × {p_title[:16]} × {ag_short[:18]}"

    prompt = (
        "あなたは生活雑貨・防災・介護便利グッズメーカーの新商品開発プロデューサーです。\n"
        "以下の『自社売れ筋』×『過去企画』×『切り口』を掛け合わせて、"
        "自社だからこそ売れる【オリジナル新商品アイデアを3案】提案してください。\n\n"
        f"■ ① 自社で実際に売れている主力品（直近1年・販売数 {bs_rank}位）\n"
        f"  ・商品名：{bs_name}（カテゴリ：{bs_cat}）\n\n"
        f"■ ② 過去の自社企画・市場のタネ\n"
        f"  ・企画名：{p_title}（カテゴリ：{p_cat}）\n"
        f"  ・特長メモ：{p_feat or '—'}\n"
        f"  ・市場データ：{p_mkt}\n\n"
        f"■ ③ 今回の発想切り口\n"
        f"  ・{ag_title_clean}：{ag_desc_clean}\n\n"
        "【出力してほしい項目（各案ごと）】\n"
        "1. オリジナル新商品名案（思わず買いたくなる名前）\n"
        "2. 既存売れ筋の強みをどう活かすか（なぜ自社で売れるか）\n"
        "3. 具体的な商品仕様・パッケージの工夫（3点）\n"
        "4. 最も売れそうな販路（生協／Amazon・EC／量販／法人）と1行キャッチコピー"
    )
    return {
        "bestseller": {"rank": bs_rank, "name": bs_name, "category": bs_cat, "sku": str(picked_bs.get("sku") or "")},
        "proposal": {"prop_id": str(picked_prop.get("prop_id") or ""), "title": p_title, "category": p_cat, "market_summary": p_mkt},
        "angle": {"title": ag_title_clean, "short": ag_short, "desc": ag_desc_clean},
        "default_idea_title": default_idea_title,
        "prompt": prompt,
    }


def build_shuffle_topic_and_prompt(
    bestsellers: list[dict[str, Any]],
    items: list[dict[str, Any]],
    *,
    seed: Optional[int] = None,
) -> dict[str, Any]:
    """
    🎲 お題シャッフル（自社売れ筋1品 × 過去企画1件 × 切り口1種）＋1クリックGemini相談文を生成。
    原価・金額・取引先名・個人名は一切含めない。
    """
    rng = random.Random(seed)
    bs_pool = [b for b in (bestsellers or []) if isinstance(b, dict) and b.get("name")]
    if not bs_pool:
        bs_pool = [
            {"rank": 1, "sku": "", "name": "リュック防災セット", "category": "防災セット"},
            {"rank": 2, "sku": "", "name": "災害時の緊急トイレ（防臭・抗菌）", "category": "防災トイレ"},
            {"rank": 3, "sku": "", "name": "防雨LEDセンサーライト", "category": "防災ライト"},
            {"rank": 4, "sku": "", "name": "しっぷ貼りひとりでペッタンコ", "category": "介護・安全"},
            {"rank": 5, "sku": "", "name": "耳かけ集音器", "category": "介護・安全"},
        ]

    # 過去企画プール：市場売れ数あり・お宝・ボツ/見送りを優先しつつ全企画から抽選
    priority_items = [
        it for it in (items or [])
        if is_treasure_proposal(it) or int(it.get("market_monthly_qty") or 0) > 0 or it.get("status") == "見送り"
    ]
    prop_pool = priority_items if priority_items else list(items or [])

    picked_bs = rng.choice(bs_pool[:30])
    picked_prop = rng.choice(prop_pool) if prop_pool else {
        "prop_id": "SAMPLE",
        "title": "省スペース生活便利アイテム企画",
        "category": "生活便利",
        "features_text": "日常のちょっとした不便を解消するアイデア雑貨",
        "market_monthly_qty": 0,
        "market_annual_qty": 0,
        "status": "起案中",
    }
    angle_title, angle_desc = rng.choice(IDEA_SHUFFLE_ANGLES)
    return build_topic_and_prompt_from_selection(picked_bs, picked_prop, angle_title, angle_desc)


def merge_and_save_ai_ideas(
    load_fn: Callable[[], list[dict[str, Any]]],
    save_fn: Callable[[list[dict[str, Any]]], None],
    idea_id: str,
    *,
    toggle_like_user: Optional[str] = None,
    append_comment: Optional[dict[str, Any]] = None,
) -> Optional[dict[str, Any]]:
    """ai_generated_ideas.json への『👍 面白い！』『社内コメント』を同時競合ゼロでマージ保存する。"""
    latest = list(load_fn() or [])
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    target: Optional[dict[str, Any]] = None
    for rec in latest:
        if isinstance(rec, dict) and str(rec.get("idea_id")) == str(idea_id):
            target = rec
            break
    if target is None:
        return None

    if toggle_like_user:
        likes = list(target.get("likes") or [])
        if toggle_like_user in likes:
            likes.remove(toggle_like_user)
        else:
            likes.append(toggle_like_user)
        target["likes"] = likes

    if append_comment:
        comments = list(target.get("comments") or [])
        c_obj = {
            "user": str(append_comment.get("user") or "担当"),
            "text": str(append_comment.get("text") or "").strip(),
            "at": str(append_comment.get("at") or now_str),
        }
        if c_obj["text"]:
            sig = (c_obj["user"], c_obj["text"], c_obj["at"])
            existing = {(c.get("user"), c.get("text"), c.get("at")) for c in comments if isinstance(c, dict)}
            if sig not in existing:
                comments.append(c_obj)
            target["comments"] = comments

    target["updated_at"] = now_str
    save_fn(latest)
    return target


def make_rep_my_idea_id(staff_name: str, title: str, salt: str = "") -> str:
    now_tag = datetime.now().strftime("%Y%m%d")
    seed = f"{staff_name}|{title}|{salt}|{datetime.now().isoformat()}"
    h6 = hashlib.sha1(seed.encode("utf-8")).hexdigest()[:6]
    return f"MIA-{now_tag}-{h6}"


def merge_and_save_rep_ai_ideas(
    load_fn: Callable[[], dict[str, list[dict[str, Any]]]],
    save_fn: Callable[[dict[str, list[dict[str, Any]]]], None],
    staff_name: str,
    *,
    add_entry: Optional[dict[str, Any]] = None,
    delete_my_idea_id: Optional[str] = None,
    promote_update: Optional[tuple[str, str]] = None,
    max_gemini_chars: int = REP_AI_IDEA_GEMINI_MAX_CHARS,
) -> dict[str, Any]:
    """
    rep_ai_ideas.json（{"水原": [...], "鈴木": [...]}）の営業キー単位安全マージ保存。
      - 他営業のキーは一切触らず上書き競合を防止
      - gemini_answer は最大 max_gemini_chars（既定6,000文字）でトリム
      - ai_clip は同一営業キー内で ref_idea_id 重複保存を防止
    戻り値: {"saved_entry": dict|None, "duplicate": bool, "trimmed": bool, "deleted": bool}
    """
    raw_loaded = load_fn()
    latest: dict[str, list[dict[str, Any]]] = dict(raw_loaded) if isinstance(raw_loaded, dict) else {}
    key = str(staff_name or "").strip() or "未設定"
    cur_list = [dict(x) for x in (latest.get(key) or []) if isinstance(x, dict)]
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    result: dict[str, Any] = {"saved_entry": None, "duplicate": False, "trimmed": False, "deleted": False}

    if add_entry is not None:
        src_type = str(add_entry.get("source_type") or "shuffle_gemini").strip()
        ref_id = str(add_entry.get("ref_idea_id") or "").strip()
        if src_type == "ai_clip" and ref_id:
            dup = next((x for x in cur_list if str(x.get("source_type")) == "ai_clip" and str(x.get("ref_idea_id")) == ref_id), None)
            if dup is not None:
                result["saved_entry"] = dup
                result["duplicate"] = True
                return result

        raw_ans = str(add_entry.get("gemini_answer") or "")
        trimmed_flag = len(raw_ans) > max_gemini_chars
        ans_clean = raw_ans[:max_gemini_chars]
        title_clean = strip_client_exclusive_tag(str(add_entry.get("title") or "").strip()) or "無題のAIアイデア"
        mid = str(add_entry.get("my_idea_id") or "").strip() or make_rep_my_idea_id(key, title_clean, ref_id)

        entry_obj = {
            "my_idea_id": mid,
            "source_type": src_type,
            "ref_idea_id": ref_id,
            "title": title_clean,
            "concept_snapshot": str(add_entry.get("concept_snapshot") or "").strip()[:400],
            "memo": str(add_entry.get("memo") or "").strip()[:1000],
            "topic_snapshot": dict(add_entry.get("topic_snapshot") or {}),
            "gemini_answer": ans_clean,
            "promoted_prop_id": str(add_entry.get("promoted_prop_id") or "").strip(),
            "created_at": str(add_entry.get("created_at") or now_str),
            "updated_at": now_str,
        }
        cur_list.insert(0, entry_obj)
        latest[key] = cur_list
        save_fn(latest)
        result["saved_entry"] = entry_obj
        result["trimmed"] = trimmed_flag
        return result

    if delete_my_idea_id:
        before_n = len(cur_list)
        cur_list = [x for x in cur_list if str(x.get("my_idea_id")) != str(delete_my_idea_id)]
        if len(cur_list) != before_n:
            latest[key] = cur_list
            save_fn(latest)
            result["deleted"] = True
        return result

    if promote_update:
        target_mid, prop_id_val = promote_update
        for x in cur_list:
            if str(x.get("my_idea_id")) == str(target_mid):
                x["promoted_prop_id"] = str(prop_id_val)
                x["updated_at"] = now_str
                result["saved_entry"] = x
                break
        latest[key] = cur_list
        save_fn(latest)
        return result

    return result


def find_similar_proposal_titles(items: list[dict[str, Any]], candidate_title: str) -> list[dict[str, Any]]:
    """既存企画一覧から正規化タイトルが一致・近接する候補を返す（重複起案警告用）。"""
    def _norm(s: str) -> str:
        t = unicodedata.normalize("NFKC", strip_client_exclusive_tag(str(s or ""))).lower()
        return re.sub(r"[\s　・\-_/【】\[\]()（）「」『』]+", "", t)

    c_norm = _norm(candidate_title)
    if len(c_norm) < 3:
        return []
    hits: list[dict[str, Any]] = []
    for it in (items or []):
        t_norm = _norm(str(it.get("title") or it.get("prod_name") or ""))
        if not t_norm:
            continue
        if t_norm == c_norm or (len(c_norm) >= 6 and (c_norm in t_norm or t_norm in c_norm)):
            hits.append(it)
    return hits[:5]


def promote_my_idea_to_saved_proposals_idempotent(
    *,
    saved_load_fn: Callable[[], list[dict[str, Any]] | dict[str, Any]],
    saved_save_fn: Callable[[Any], None],
    my_idea_id: str,
    title: str,
    staff: str,
    dept: str,
    memo: str = "",
    push_point: str = "",
    channels: Optional[list[str]] = None,
) -> dict[str, Any]:
    """
    マイ案を saved_proposals.json（起案中 1pt）へ冪等に昇格させる第1段階関数。
    - すでに同じ origin_my_idea_id が存在（非削除）すれば新規追加せず既存 prop_id を返す（1pt二重計上ゼロ）。
    - views/proposals_view.py が参照する必須フィールド名と100%互換の辞書を生成。
    """
    latest = saved_load_fn()
    if latest is None:
        latest = []
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cur_ym = datetime.now().strftime("%Y-%m")

    records_iter = list(latest.values()) if isinstance(latest, dict) else (latest if isinstance(latest, list) else [])
    for rec in records_iter:
        if isinstance(rec, dict) and not rec.get("_deleted") and str(rec.get("origin_my_idea_id") or "") == str(my_idea_id):
            return {"prop_id": str(rec.get("prop_id") or ""), "created": False, "record": rec}

    clean_title = strip_client_exclusive_tag(str(title or "").strip()) or "AI発想新商品案"
    h4 = hashlib.sha1(f"{my_idea_id}|{clean_title}".encode("utf-8")).hexdigest()[:4].upper()
    new_pid = f"AI-{datetime.now().strftime('%y%m%d')}-{h4}"

    # 万一ID衝突時は連番付与
    existing_ids = {str(r.get("prop_id") or "") for r in records_iter if isinstance(r, dict)}
    seq = 1
    while new_pid in existing_ids:
        new_pid = f"AI-{datetime.now().strftime('%y%m%d')}-{h4}{seq}"
        seq += 1

    new_rec: dict[str, Any] = {
        "prop_id": new_pid,
        "prod_name": clean_title,
        "custom_title": clean_title,
        "staff": str(staff or "未設定").strip() or "未設定",
        "dept": str(dept or "共通").strip() or "共通",
        "status": "起案中",
        "action_tag": "🔥 優先提案",
        "target_date": cur_ym,
        "memo": str(memo or "").strip()[:1500],
        "push_point": str(push_point or "").strip()[:80],
        "channels": list(channels or ["生協", "Amazon・EC"]),
        "comments": [],
        "likes": [],
        "origin_my_idea_id": str(my_idea_id),
        "updated_at": now_str,
    }

    if isinstance(latest, dict):
        latest[new_pid] = new_rec
    else:
        latest.insert(0, new_rec)
    saved_save_fn(latest)
    return {"prop_id": new_pid, "created": True, "record": new_rec}


def rule_based_polish_fields(
    source_file: str,
    sheet_name: str,
    clean_lines: list[str],
) -> tuple[dict[str, Any], list[str]]:
    """
    Gemini API を使わず（完全無料）に、マスク済みテキストからカタログ用フィールドを自動整形する。
    """
    bn = os.path.splitext(os.path.basename(str(source_file or "").replace("\\", "/")))[0]
    bn_clean = re.sub(r"^(商品提案[_\-\s]*|提案書[_\-\s]*|\d{6,8}[_\-\s]*)", "", bn).strip()
    sh_clean = str(sheet_name or "").strip()

    detected_title = ""
    detected_msrp = ""
    feature_pool: list[str] = []

    for ln in clean_lines:
        s = re.sub(r"\s+", " ", str(ln or "")).strip()
        if not s or find_secret_hits(s):
            continue
        # 参考上代（明記されている場合のみ抽出）
        if not detected_msrp:
            m_ret = re.search(r"(?:参考上代|希望小売価格?|上代)[^0-9０-９]{0,8}([0-9０-９,]{3,7})", s)
            if m_ret:
                num_s = unicodedata.normalize("NFKC", m_ret.group(1)).replace(",", "")
                try:
                    v = int(num_s)
                    if 100 <= v <= 200_000:
                        detected_msrp = f"¥{v:,}"
                except ValueError:
                    pass
        # 商品名・企画名ラベル
        if not detected_title:
            m_t = re.search(r"(?:商品名|企画名|品名|タイトル)[：:\s/]+([^/]{3,34})", s)
            if m_t:
                cand_t = m_t.group(1).strip()
                if not find_secret_hits(cand_t) and not is_proposal_form_noise_text(cand_t):
                    detected_title = cand_t
                    continue
        for seg in [x.strip() for x in s.split("/") if x.strip()]:
            if len(seg) < 4 or len(seg) > 48:
                continue
            if re.match(r"^[\d¥￥,.\-\s円個%％]+$", seg):
                continue
            if is_proposal_form_noise_text(seg):
                continue
            if find_secret_hits(seg):
                continue
            if seg not in feature_pool:
                feature_pool.append(seg)

    if not detected_title:
        is_generic_sheet = bool(re.match(r"^(Sheet\d*|シート\d*|提案書?|提案\s*\d+|企画\s*\d+|案\s*\d+|商品\s*\d+|No\.?\s*\d+|表紙)$", sh_clean, re.IGNORECASE))
        if sh_clean and not is_generic_sheet:
            detected_title = sh_clean[:32]
        elif feature_pool:
            detected_title = feature_pool[0][:32]
        elif bn_clean:
            detected_title = bn_clean[:32]
        else:
            detected_title = sh_clean or "新規商品企画"

    joined = f"{detected_title} {' '.join(feature_pool[:12])}"
    category = "生活便利"
    for cat_nm, kws in CATEGORY_KEYWORDS:
        if any(k.lower() in joined.lower() for k in kws):
            category = cat_nm
            break

    channels: list[str] = []
    if any(k in joined for k in ("生協", "コープ", "シニア", "介護", "キッチン", "防災", "トイレ")):
        channels.append("生協")
    if any(k in joined for k in ("Amazon", "EC", "通販", "USB", "充電", "軽量", "コンパクト", "防災")):
        channels.append("Amazon・EC")
    if any(k in joined for k in ("量販", "ホームセンター", "ドラッグ", "売場", "防災", "収納")):
        channels.append("量販")
    if any(k in joined for k in ("法人", "オフィス", "備蓄", "防災", "トイレ", "自治体", "セット")):
        channels.append("法人・防災")
    if not channels:
        channels = ["生協", "量販"]

    feats_3 = [
        re.sub(r"^[・●◆■\-\d\.\)\s]+", "", f)[:38]
        for f in feature_pool
        if f != detected_title
    ][:3]
    if not feats_3:
        feats_3 = [f"{category}ニーズに対応した注目企画", "仕様・パッケージの調整ご相談可能", "サンプル確認対応可能"]

    catch_def = (feats_3[0][:34] if feats_3 else f"{category}売場におすすめの先行企画。")
    ai_fields = {
        "title": detected_title,
        "category": category,
        "msrp": detected_msrp,
        "catch_default": catch_def,
        "catch_by_channel": {
            "coop": f"暮らしの困りごとを解決する、{detected_title[:16]}の安心設計。",
            "ec": f"省スペース＆実用性で選ばれる、{category}注目アイテム。",
            "b2b": f"法人備蓄・売場差別化に最適な{detected_title[:16]}提案。",
        },
        "features": feats_3,
        "channels": channels[:3],
    }
    post_hits = post_redact_ai_output(ai_fields)
    return ai_fields, post_hits


# =========================================================================
# 7. 進捗⇄動き「見送り」双方向自動同期 ＆ アトミック＆マージ保存
# =========================================================================
def sync_miokuri_fields(record: dict[str, Any], changed_field: str) -> dict[str, Any]:
    """9段階進捗『見送り』と動き4種『🗃️ 見送り』の矛盾を自動解消する。"""
    if changed_field == "status":
        if record.get("status") == "見送り":
            record["action_tag"] = "🗃️ 見送り"
        elif record.get("action_tag") == "🗃️ 見送り":
            record["action_tag"] = "🔥 優先提案"
    elif changed_field == "action_tag":
        if record.get("action_tag") == "🗃️ 見送り":
            record["status"] = "見送り"
        elif record.get("status") == "見送り":
            record["status"] = "起案中"
    return record


def atomic_write_json(path: str | Path, payload: Any) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_name, target)
    except Exception:
        if os.path.exists(tmp_name):
            try:
                os.remove(tmp_name)
            except OSError:
                pass
        raise


def merge_and_save_saved_proposals(
    load_fn: Callable[[], list[dict[str, Any]] | dict[str, Any]],
    save_fn: Callable[[Any], None],
    prop_id: str,
    field_updates: Optional[dict[str, Any]] = None,
    append_comment: Optional[dict[str, Any]] = None,
    toggle_like_user: Optional[str] = None,
    upsert_new_record: Optional[dict[str, Any]] = None,
) -> Optional[dict[str, Any]]:
    """
    保存直前に最新 saved_proposals.json を再読込し、
    該当 prop_id の指定フィールドだけをマージして書き戻す（同時更新保護・list/dict両対応）。
    """
    latest = load_fn()
    if latest is None:
        latest = []
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    target_rec: Optional[dict[str, Any]] = None

    if isinstance(latest, dict):
        target_rec = latest.get(str(prop_id))
        if target_rec is None and upsert_new_record is not None:
            target_rec = dict(upsert_new_record)
            latest[str(prop_id)] = target_rec
    elif isinstance(latest, list):
        for rec in latest:
            if isinstance(rec, dict) and str(rec.get("prop_id")) == str(prop_id):
                target_rec = rec
                break
        if target_rec is None and upsert_new_record is not None:
            target_rec = dict(upsert_new_record)
            latest.append(target_rec)

    if target_rec is None:
        return None

    if field_updates:
        upd = dict(field_updates)
        # action → action_tag 互換吸収
        if "action" in upd and "action_tag" not in upd:
            upd["action_tag"] = upd.pop("action")
        for k, v in upd.items():
            target_rec[k] = v
        if "status" in upd and "action_tag" not in upd:
            sync_miokuri_fields(target_rec, "status")
        elif "action_tag" in upd and "status" not in upd:
            sync_miokuri_fields(target_rec, "action_tag")
        elif "status" in upd and "action_tag" in upd:
            if upd["status"] == "見送り":
                target_rec["action_tag"] = "🗃️ 見送り"
            elif upd["action_tag"] == "🗃️ 見送り":
                target_rec["status"] = "見送り"

    if append_comment:
        comments = list(target_rec.get("comments") or [])
        c_obj = {
            "user": str(append_comment.get("user") or "担当"),
            "text": str(append_comment.get("text") or "").strip(),
            "at": str(append_comment.get("at") or now_str),
        }
        if c_obj["text"]:
            sig = (c_obj["user"], c_obj["text"], c_obj["at"])
            existing = {(c.get("user"), c.get("text"), c.get("at")) for c in comments if isinstance(c, dict)}
            if sig not in existing:
                comments.append(c_obj)
            target_rec["comments"] = comments

    if toggle_like_user:
        likes = list(target_rec.get("likes") or [])
        if toggle_like_user in likes:
            likes.remove(toggle_like_user)
        else:
            likes.append(toggle_like_user)
        target_rec["likes"] = likes

    target_rec["updated_at"] = now_str
    save_fn(latest)
    return target_rec


def merge_and_save_rep_catalog(
    load_fn: Callable[[], dict[str, Any]],
    save_fn: Callable[[dict[str, Any]], None],
    staff_name: str,
    item_ids: list[str],
) -> dict[str, Any]:
    """営業10名が同時編集しても自分のキー（staff_name）だけ差し替えて保存する。"""
    latest = dict(load_fn() or {})
    latest[str(staff_name)] = {
        "items": list(dict.fromkeys(str(x) for x in item_ids if x)),
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    save_fn(latest)
    return latest


def append_sent_history(
    load_fn: Callable[[], list[dict[str, Any]]],
    save_fn: Callable[[list[dict[str, Any]]], None],
    entry: dict[str, Any],
) -> list[dict[str, Any]]:
    """送付履歴を重複ガード付きで追記保存する。"""
    latest = list(load_fn() or [])
    sig = (
        entry.get("date"),
        entry.get("staff"),
        entry.get("customer"),
        tuple(entry.get("proposal_ids") or []),
    )
    existing = {
        (h.get("date"), h.get("staff"), h.get("customer"), tuple(h.get("proposal_ids") or []))
        for h in latest
        if isinstance(h, dict)
    }
    if sig not in existing:
        latest.append(entry)
    save_fn(latest)
    return latest


def mark_proposals_deleted(
    load_fn: Callable[[], list[dict[str, Any]] | dict[str, Any]],
    save_fn: Callable[[Any], None],
    prop_ids: list[str],
    fallback_items_map: Optional[dict[str, dict[str, Any]]] = None,
) -> int:
    """
    指定 prop_id 群を既存 views/proposals_view.py 互換の `_deleted: True` として安全削除する。
    原本Excelは一切削除せず、再抽出・再同期後も復活しない。
    """
    del_set = {str(x).strip() for x in (prop_ids or []) if str(x).strip()}
    if not del_set:
        return 0
    latest = load_fn()
    if latest is None:
        latest = []
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    marked = 0
    found_ids: set[str] = set()

    if isinstance(latest, dict):
        for pid in del_set:
            if pid in latest and isinstance(latest[pid], dict):
                latest[pid]["_deleted"] = True
                latest[pid]["deleted_at"] = now_str
                found_ids.add(pid)
                marked += 1
        for pid in (del_set - found_ids):
            fb = (fallback_items_map or {}).get(pid) or {}
            latest[pid] = {
                "prop_id": pid,
                "drive_rel_path": str(fb.get("drive_rel_path") or ""),
                "sheet_name": str(fb.get("sheet_name") or ""),
                "prod_name": str(fb.get("title") or fb.get("prod_name") or pid),
                "_deleted": True,
                "deleted_at": now_str,
            }
            marked += 1
    elif isinstance(latest, list):
        for rec in latest:
            if not isinstance(rec, dict):
                continue
            pid = str(rec.get("prop_id") or "").strip()
            if pid in del_set:
                rec["_deleted"] = True
                rec["deleted_at"] = now_str
                found_ids.add(pid)
                marked += 1
        for pid in (del_set - found_ids):
            fb = (fallback_items_map or {}).get(pid) or {}
            latest.append({
                "prop_id": pid,
                "drive_rel_path": str(fb.get("drive_rel_path") or ""),
                "sheet_name": str(fb.get("sheet_name") or ""),
                "prod_name": str(fb.get("title") or fb.get("prod_name") or pid),
                "_deleted": True,
                "deleted_at": now_str,
            })
            marked += 1

    save_fn(latest)
    return marked


def restore_deleted_proposals(
    load_fn: Callable[[], list[dict[str, Any]] | dict[str, Any]],
    save_fn: Callable[[Any], None],
    prop_ids: list[str],
) -> int:
    """`_deleted: True` の企画を元へ復元する。"""
    res_set = {str(x).strip() for x in (prop_ids or []) if str(x).strip()}
    if not res_set:
        return 0
    latest = load_fn()
    restored = 0
    records = latest.values() if isinstance(latest, dict) else (latest if isinstance(latest, list) else [])
    for rec in records:
        if isinstance(rec, dict) and str(rec.get("prop_id") or "").strip() in res_set and rec.get("_deleted"):
            rec.pop("_deleted", None)
            rec.pop("deleted_at", None)
            restored += 1
    if restored > 0:
        save_fn(latest)
    return restored


def detect_duplicate_proposals(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """
    同一タイトル（NFKC正規化・空白除去）または同一(相対パス+シート名)で2重になっている企画グループを検出する。
    各グループは更新日時が新しい順（画像あり優先）で並べ、2件目以降を重複削除候補として返す。
    """
    groups: dict[str, list[dict[str, Any]]] = {}
    for it in items or []:
        t_raw = unicodedata.normalize("NFKC", str(it.get("title") or "")).strip().lower()
        t_key = re.sub(r"[\s\u3000_\-・/／（）()【】\[\]]+", "", t_raw)
        if not t_key or len(t_key) < 2:
            continue
        groups.setdefault(t_key, []).append(it)

    dup_groups: list[dict[str, Any]] = []
    for key_s, grp in groups.items():
        if len(grp) < 2:
            continue
        grp_sorted = sorted(
            grp,
            key=lambda x: (
                0 if x.get("primary_img") else 1,
                -int(x.get("points") or 0),
                -len(x.get("comments") or []),
                str(x.get("updated_at") or ""),
            ),
        )
        dup_groups.append({
            "norm_key": key_s,
            "label": grp_sorted[0].get("title", key_s),
            "keep": grp_sorted[0],
            "duplicates": grp_sorted[1:],
            "all": grp_sorted,
        })
    dup_groups.sort(key=lambda g: (-len(g["all"]), g["label"]))
    return dup_groups


def merge_and_save_catalog_overrides(
    load_fn: Callable[[], dict[str, Any]],
    save_fn: Callable[[dict[str, Any]], None],
    catalog_id: str,
    overrides_patch: dict[str, Any],
    lock_all: Optional[bool] = None,
) -> Optional[dict[str, Any]]:
    """proposal_ai_catalog.json に対して manual_overrides / lock_all のみ安全マージ保存する。"""
    latest = dict(load_fn() or {})
    rec = latest.get(catalog_id)
    if not isinstance(rec, dict):
        return None
    cur_ov = dict(rec.get("manual_overrides") or {})
    cur_ov.update({k: v for k, v in overrides_patch.items() if v is not None})
    rec["manual_overrides"] = cur_ov
    if lock_all is not None:
        rec["lock_all"] = bool(lock_all)
    latest[catalog_id] = rec
    save_fn(latest)
    return rec


def run_locked_read_merge_write(
    lock: threading.Lock,
    local_path: str | Path,
    default_factory: Callable[[], Any],
    merge_op: Callable[[Callable[[], Any], Callable[[Any], None]], Any],
    pull_remote_fn: Optional[Callable[[str], Any]] = None,
    post_write_fn: Optional[Callable[[Path], None]] = None,
) -> Any:
    """
    P0-1 同時編集ガード：
      1) プロセス共通 threading.Lock で排他保護
      2) pull_remote_fn（Googleドライブ最新直接Pull）が成功すれば最新を採用、失敗/ローカル時は local_path 読込
      3) merge_op(load_fn, save_fn) で差分マージ → atomic_write_json
      4) post_write_fn(local_path) でローカルミラー＆ upload_file_to_gdrive（既存file_id上書き専用）を実行
    """
    target_p = Path(local_path)

    def _load_latest() -> Any:
        if callable(pull_remote_fn):
            try:
                remote_val = pull_remote_fn(target_p.name)
                if remote_val is not None:
                    return remote_val
            except Exception:
                pass
        if target_p.is_file():
            try:
                return json.loads(target_p.read_text(encoding="utf-8"))
            except Exception:
                pass
        return default_factory()

    def _save_atomic(updated_payload: Any) -> None:
        atomic_write_json(target_p, updated_payload)
        if callable(post_write_fn):
            post_write_fn(target_p)

    with lock:
        return merge_op(_load_latest, _save_atomic)


def resolve_gallery_page(
    current_page: int,
    total_items: int,
    per_page: int,
    filter_signature: tuple,
    prev_signature: Optional[tuple],
) -> tuple[int, int]:
    """
    P1-2 フィルタ・検索変更時の自動1ページ目リセット＋範囲クランプ（純粋関数）。
    戻り値: (決定ページ番号, 総ページ数)
    """
    total_pages = max(1, (max(0, int(total_items)) + max(1, int(per_page)) - 1) // max(1, int(per_page)))
    if prev_signature is not None and filter_signature != prev_signature:
        return 1, total_pages
    clamped = max(1, min(total_pages, int(current_page or 1)))
    return clamped, total_pages


DEFAULT_GALLERY_FILTER_VALUES: dict[str, Any] = {
    "gal_kw_prod": "",
    "gal_ym_prod": "すべての年月",
    "gal_dept_prod": "全部署",
    "gal_ch_prod": "全販路",
    "gal_hot_prod": False,
    "gal_arch_prod": False,
    "gal_stale_prod": False,
    "gal_mine_prod": False,
    "gal_img_only_prod": False,
    "gal_mkt_only_prod": False,
    "gal_treasure_prod": False,
    "gal_sort_prod": "📅 新着・更新順",
}

DETAIL_FILTER_KEYS: tuple[str, ...] = (
    "gal_ym_prod",
    "gal_dept_prod",
    "gal_hot_prod",
    "gal_arch_prod",
    "gal_stale_prod",
    "gal_mine_prod",
    "gal_img_only_prod",
    "gal_mkt_only_prod",
    "gal_treasure_prod",
)


def count_active_detail_filters(
    *,
    f_ym: str = "すべての年月",
    f_dept: str = "全部署",
    only_hot: bool = False,
    show_archived: bool = False,
    only_stale30: bool = False,
    only_mine: bool = False,
    only_with_img: bool = False,
    only_with_mkt: bool = False,
    only_treasure: bool = False,
) -> int:
    """st.popover『⚙️ 詳細絞り込み』内でONになっている条件数を返す純粋関数。"""
    cnt = 0
    if str(f_ym or "すべての年月") != "すべての年月":
        cnt += 1
    if str(f_dept or "全部署") != "全部署":
        cnt += 1
    if bool(only_hot):
        cnt += 1
    if bool(show_archived):
        cnt += 1
    if bool(only_stale30):
        cnt += 1
    if bool(only_mine):
        cnt += 1
    if bool(only_with_img):
        cnt += 1
    if bool(only_with_mkt):
        cnt += 1
    if bool(only_treasure):
        cnt += 1
    return cnt


def reset_gallery_filters_in_state(
    state: dict[str, Any],
    *,
    detail_only: bool = False,
) -> dict[str, Any]:
    """
    ギャラリーの絞り込み条件を初期化し、ページ番号を必ず 1 へ戻す純粋関数。
    detail_only=True のときは詳細絞り込み8項目のみ初期化し、検索語・販路・並び順は維持する。
    """
    keys = DETAIL_FILTER_KEYS if detail_only else tuple(DEFAULT_GALLERY_FILTER_VALUES.keys())
    for k in keys:
        state[k] = DEFAULT_GALLERY_FILTER_VALUES[k]
    state["pcs_page"] = 1
    state["_pcs_gal_filter_sig"] = None
    return state


def compute_modal_nav_state(
    item_ids: list[str],
    current_id: str,
) -> dict[str, Any]:
    """
    詳細モーダルの『◀ 前の企画 / 次の企画 ▶』ナビゲーション状態を境界安全に計算する純粋関数。
    戻り値: {"index", "total", "prev_id", "next_id", "pos_label"}
    """
    ids = [str(x) for x in (item_ids or []) if str(x)]
    total = len(ids)
    if total == 0:
        return {
            "index": -1,
            "total": 0,
            "prev_id": None,
            "next_id": None,
            "pos_label": "0 / 0",
        }
    cur_s = str(current_id or "")
    try:
        idx = ids.index(cur_s)
    except ValueError:
        idx = 0
    prev_id = ids[idx - 1] if idx > 0 else None
    next_id = ids[idx + 1] if idx < total - 1 else None
    return {
        "index": idx,
        "total": total,
        "prev_id": prev_id,
        "next_id": next_id,
        "pos_label": f"{idx + 1} / {total}",
    }


def build_safe_mailto_payload(
    to: str,
    subject: str,
    items: list[dict[str, Any]],
    full_body: str,
    *,
    customer_name: str = "",
    buyer_name: str = "",
    sales_rep: str = "",
    catalog_title: str = "",
    max_url_len: int = 1800,
) -> dict[str, Any]:
    """
    P0-2 mailto: エンコード後URL長 <= max_url_len（既定1,800文字）を厳密保証するビルダー。
    日本語UTF-8の9倍URL膨張を考慮し、超過時は：
      第1段階：先頭から収まる件数（3→2→1件）＋「ほか〇件（詳細は添付カタログをご確認ください）」
      第2段階：短縮定型文のみ
      第3段階：本文空・件名のみ（件名超過時は件名も安全短縮）
    """
    to_enc = _url_quote(str(to or "").strip(), safe="@._+-")

    def _make_url(subj_s: str, body_s: str) -> str:
        s_enc = _url_quote(subj_s, safe="")
        if body_s:
            b_crlf = body_s.replace("\r\n", "\n").replace("\n", "\r\n")
            b_enc = _url_quote(b_crlf, safe="")
            return f"mailto:{to_enc}?subject={s_enc}&body={b_enc}"
        return f"mailto:{to_enc}?subject={s_enc}"

    subj_clean = str(subject or "").strip()
    full_clean = str(full_body or "")

    # まず全文で収まるか判定
    u_full = _make_url(subj_clean, full_clean)
    if len(u_full) <= max_url_len:
        return {"mailto_url": u_full, "was_truncated": False, "full_body": full_clean, "subject": subj_clean}

    # 第1段階：先頭から収まる件数（最大3件→2件→1件）＋「ほか〇件」へ自動短縮
    total_n = len(items or [])
    for keep_n in (3, 2, 1):
        if total_n <= 0:
            break
        take_n = min(keep_n, total_n)
        rest_n = max(0, total_n - take_n)
        head_lines = []
        for idx_i, p in enumerate(items[:take_n], 1):
            nm = str(p.get("企画名") or p.get("title") or p.get("prop_id") or "")[:24]
            head_lines.append(f"{idx_i}. {nm}")
        if rest_n > 0:
            head_lines.append(f"ほか{rest_n}件（詳細は添付カタログをご確認ください）")
        short_body = (
            f"{format_customer_honorific(customer_name)} {format_customer_honorific(buyer_name)}\n\n"
            f"ご提案カタログをお送りします。\n"
            + "\n".join(head_lines)
            + (f"\n\n担当：{sales_rep}" if sales_rep else "")
        ).strip()
        u_try = _make_url(subj_clean, short_body)
        if len(u_try) <= max_url_len:
            return {"mailto_url": u_try, "was_truncated": True, "full_body": full_clean, "subject": subj_clean}

    # 第2段階：短縮定型文のみ
    tiny_body = "ご提案企画カタログを添付いたします。詳細は添付ファイルをご確認ください。"
    u_tiny = _make_url(subj_clean, tiny_body)
    if len(u_tiny) <= max_url_len:
        return {"mailto_url": u_tiny, "was_truncated": True, "full_body": full_clean, "subject": subj_clean}

    # 第3段階：本文空・件名のみ（件名も安全長へトリミング）
    subj_cut = subj_clean
    u_empty = _make_url(subj_cut, "")
    while len(u_empty) > max_url_len and len(subj_cut) > 4:
        subj_cut = subj_cut[:-2]
        u_empty = _make_url(subj_cut, "")
    return {"mailto_url": u_empty, "was_truncated": True, "full_body": full_clean, "subject": subj_clean}


# =========================================================================
# 8. 2段階フォールバック Left Join（saved_proposals 正 × catalog 従）
# =========================================================================
def _calc_stale_days_from_str(updated_at: str) -> int:
    s = str(updated_at or "").strip()
    if not s:
        return 0
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d"):
        try:
            dt = datetime.strptime(s[:len(fmt) + 2].strip(), fmt)
            return max(0, (datetime.now() - dt).days)
        except Exception:
            continue
    return 0


def _extract_ym_str(rec: dict[str, Any]) -> str:
    for fld in ("target_date", "updated_at", "processed_at"):
        m = re.search(r"(20\d{2})[-/年](\d{1,2})", str(rec.get(fld) or ""))
        if m:
            return f"{m.group(1)}-{int(m.group(2)):02d}"
    return "年月不明"


def _parse_msrp_int(val: Any) -> int:
    if isinstance(val, (int, float)):
        return int(val)
    s = unicodedata.normalize("NFKC", str(val or ""))
    m = re.search(r"([0-9,]{3,7})", s)
    if not m:
        return 0
    try:
        return int(m.group(1).replace(",", ""))
    except ValueError:
        return 0


def left_join_saved_and_catalog(
    saved_proposals: list[dict[str, Any]] | dict[str, Any],
    catalog_dict: dict[str, dict[str, Any]],
    strict_proposal_filter: bool = True,
) -> list[dict[str, Any]]:
    """
    確定2段階フォールバック Left Join：
      1) saved_proposals.json（正マスター）が基準。
      2) 子レコード（sheet_name != ""）が存在する親Excelは重複防止のため親を非表示にし、
         各子レコードを (normalize_rel_path(drive_rel_path), sheet_name) で1対1結合。
      3) 未展開（親レコード sheet_name == "" のみ存在）のExcel：
         - 単一シートExcel：唯一の可視シートを自動フォールバック結合
         - 複数シートExcel：画像あり先頭シートを代表サムネに採用＋ extra_sheets へ他シート一覧保持
      4) saved_proposals が空（初回テスト等）の場合は catalog_dict をそのまま表示用レコード化。
    """
    saved_list: list[dict[str, Any]]
    if isinstance(saved_proposals, dict):
        saved_list = [v for v in saved_proposals.values() if isinstance(v, dict)]
    elif isinstance(saved_proposals, list):
        saved_list = [x for x in saved_proposals if isinstance(x, dict)]
    else:
        saved_list = []

    # catalog 側の高速ルックアップ構築
    cat_by_exact: dict[str, dict[str, Any]] = {}
    cat_by_file: dict[str, list[dict[str, Any]]] = {}
    for cid, crec in (catalog_dict or {}).items():
        if not isinstance(crec, dict):
            continue
        c_copy = dict(crec)
        c_copy.setdefault("proposal_id", cid)
        src = str(c_copy.get("source_file") or "")
        sh = normalize_sheet_name(c_copy.get("sheet_name") or "")
        exact_k = make_sheet_join_key(src, sh)
        cat_by_exact[exact_k] = c_copy
        norm_p = normalize_rel_path(src)
        if norm_p:
            cat_by_file.setdefault(norm_p, []).append(c_copy)

    def _pick_representative(sheet_recs: list[dict[str, Any]]) -> dict[str, Any]:
        for sr in sheet_recs:
            if sr.get("img_candidates"):
                return sr
        return sheet_recs[0]

    def _build_unified_item(
        base_saved: dict[str, Any],
        cat_rec: Optional[dict[str, Any]],
        extra_sheets: list[dict[str, Any]],
    ) -> dict[str, Any]:
        ai_f = dict((cat_rec or {}).get("ai_fields") or {})
        ov_f = dict((cat_rec or {}).get("manual_overrides") or {})
        merged_ai = {**ai_f, **ov_f}

        prop_id = str(base_saved.get("prop_id") or (cat_rec or {}).get("proposal_id") or "")
        rel_p = str(base_saved.get("drive_rel_path") or (cat_rec or {}).get("source_file") or "")
        sh_nm = normalize_sheet_name(base_saved.get("sheet_name") or (cat_rec or {}).get("sheet_name") or "")
        status = str(base_saved.get("status") or "起案中")
        action_tag = str(base_saved.get("action_tag") or ("🗃️ 見送り" if status == "見送り" else "🔥 優先提案"))
        if status == "見送り":
            action_tag = "🗃️ 見送り"

        saved_custom_title = str(base_saved.get("custom_title") or "").strip()
        saved_prod_nm = str(base_saved.get("prod_name") or "").strip()
        override_title = str(ov_f.get("title") or "").strip()
        ai_title = str(ai_f.get("title") or "").strip()
        title = (
            override_title
            or saved_custom_title
            or ai_title
            or saved_prod_nm
            or (sh_nm if sh_nm else os.path.splitext(os.path.basename(rel_p.replace("\\", "/")))[0])
            or prop_id
        )
        feats_raw = merged_ai.get("features") or []
        if isinstance(feats_raw, list):
            feats_clean = [str(x).strip() for x in feats_raw if str(x).strip() and not is_proposal_form_noise_text(str(x))]
        else:
            feats_clean = [x.strip() for x in str(feats_raw).split("／") if x.strip() and not is_proposal_form_noise_text(x)]
        feats_str = "／".join(feats_clean)
        catch_raw = str(merged_ai.get("catch_default") or "").strip()
        if is_proposal_form_noise_text(catch_raw):
            catch_raw = feats_clean[0][:34] if feats_clean else f"{title}のご提案企画"
        channels_raw = base_saved.get("channels") or merged_ai.get("channels") or ["生協", "量販"]
        if isinstance(channels_raw, str):
            channels_list = [x.strip() for x in channels_raw.split(",") if x.strip()]
        else:
            channels_list = [str(x) for x in channels_raw if x]

        imgs = list((cat_rec or {}).get("img_candidates") or [])
        adopted = next((c for c in imgs if c.get("adopted")), None) or (imgs[0] if imgs else None)
        mkt_dict = dict((cat_rec or {}).get("market_data") or {})
        seas_info = analyze_market_seasonality(mkt_dict)

        return {
            "prop_id": prop_id,
            "catalog_id": str((cat_rec or {}).get("proposal_id") or ""),
            "parent_id": str(base_saved.get("parent_id") or ""),
            "drive_rel_path": rel_p,
            "sheet_name": sh_nm,
            "title": title,
            "category": str(merged_ai.get("category") or "生活便利"),
            "msrp_text": str(merged_ai.get("msrp") or ""),
            "msrp_int": _parse_msrp_int(merged_ai.get("msrp")),
            "catch_default": catch_raw or f"{title}のご提案企画",
            "catch_by_channel": dict(merged_ai.get("catch_by_channel") or {}),
            "features_list": feats_clean,
            "features_text": feats_str or "仕様・パッケージ調整相談可",
            "channels": channels_list or ["生協", "量販"],
            "dept": str(base_saved.get("dept") or "共通"),
            "staff": str(base_saved.get("staff") or (cat_rec or {}).get("proposer") or "未設定"),
            "status": status,
            "points": get_proposal_points(status),
            "action_tag": action_tag,
            "push_point": str(base_saved.get("push_point") or base_saved.get("memo") or "")[:80],
            "memo": str(base_saved.get("memo") or ""),
            "comments": list(base_saved.get("comments") or []),
            "likes": list(base_saved.get("likes") or []),
            "pickup_count": int(base_saved.get("pickup_count") or 0),
            "target_ym": _extract_ym_str(base_saved if base_saved.get("target_date") or base_saved.get("updated_at") else (cat_rec or {})),
            "updated_at": str(base_saved.get("updated_at") or (cat_rec or {}).get("processed_at") or ""),
            "stale_days": _calc_stale_days_from_str(base_saved.get("updated_at") or ""),
            "ext_raw_ok": bool(base_saved.get("ext_raw_ok", False)),
            "moq_text": str(base_saved.get("moq_text") or "応相談（サンプル可）"),
            "catalog_status": str((cat_rec or {}).get("status") or ("未抽出" if cat_rec is None else "自動OK")),
            "clean_text": str((cat_rec or {}).get("ai_prompt_clean_text") or ""),
            "masked_logs": list((cat_rec or {}).get("masked_logs") or []),
            "needs_review_logs": list((cat_rec or {}).get("needs_review_logs") or []),
            "manual_check_reasons": list((cat_rec or {}).get("manual_check_reasons") or []),
            "img_candidates": imgs,
            "primary_img": adopted,
            "extra_sheets": extra_sheets,
            "has_saved_record": bool(base_saved.get("prop_id")),
            "manual_overrides": ov_f,
            "lock_all": bool((cat_rec or {}).get("lock_all", False)),
            "market_data": mkt_dict,
            "market_monthly_qty": int(mkt_dict.get("avg_monthly_qty") or 0),
            "market_annual_qty": int(mkt_dict.get("annual_qty") or 0),
            "market_annual_sales": int(mkt_dict.get("annual_sales") or 0),
            "market_peak_month": seas_info.get("peak_month"),
            "market_is_prep_season": bool(seas_info.get("is_prep_season")),
            "market_peak_badge": str(seas_info.get("badge_label") or ""),
        }

    # 削除済みトゥームストーン（_deleted: True）および非企画書（売上数量・売上実績昨対表等）を完全除外
    active_saved_list: list[dict[str, Any]] = []
    deleted_ids: set[str] = set()
    for rec in saved_list:
        pid_chk = str(rec.get("prop_id") or "").strip()
        if rec.get("_deleted"):
            if pid_chk:
                deleted_ids.add(pid_chk)
            continue
        if strict_proposal_filter:
            rel_chk = str(rec.get("drive_rel_path") or "").strip()
            fn_chk = str(rec.get("file_name") or "").strip()
            if rel_chk and not is_valid_proposal_source(rel_chk, fn_chk):
                continue
            if is_non_proposal_sheet_or_title(rec.get("sheet_name") or "") or is_non_proposal_sheet_or_title(rec.get("prod_name") or ""):
                continue
        active_saved_list.append(rec)

    # saved_proposals が空の場合：catalog_dict から直接一覧生成（10件テスト直後でも即動く）
    if not active_saved_list and not deleted_ids:
        out_only_cat = []
        for cid, crec in (catalog_dict or {}).items():
            if not isinstance(crec, dict):
                continue
            src_c = str(crec.get("source_file") or "")
            sh_c = normalize_sheet_name(crec.get("sheet_name") or "")
            if strict_proposal_filter:
                if src_c and not is_valid_proposal_source(src_c):
                    continue
                if is_non_proposal_sheet_or_title(sh_c):
                    continue
            synth_saved = {
                "prop_id": str(crec.get("proposal_id") or cid),
                "drive_rel_path": src_c,
                "sheet_name": sh_c,
                "prod_name": "",
                "staff": str(crec.get("proposer") or "未設定"),
                "status": "起案中",
                "updated_at": str(crec.get("processed_at") or ""),
            }
            out_only_cat.append(_build_unified_item(synth_saved, crec, []))
        return out_only_cat

    # 子レコードを持つ親の drive_rel_path / parent_id を特定
    files_with_children: set[str] = set()
    parent_ids_with_children: set[str] = set()
    for rec in active_saved_list:
        pid_parent = str(rec.get("parent_id") or "").strip()
        sh_n = normalize_sheet_name(rec.get("sheet_name") or "")
        rel_n = normalize_rel_path(rec.get("drive_rel_path") or "")
        if sh_n or pid_parent:
            if rel_n:
                files_with_children.add(rel_n)
            if pid_parent:
                parent_ids_with_children.add(pid_parent)

    joined: list[dict[str, Any]] = []
    for rec in active_saved_list:
        pid = str(rec.get("prop_id") or "").strip()
        if pid in deleted_ids:
            continue
        parent_id = str(rec.get("parent_id") or "").strip()
        rel_raw = str(rec.get("drive_rel_path") or "").strip()
        rel_norm = normalize_rel_path(rel_raw)
        sh_raw = normalize_sheet_name(rec.get("sheet_name") or "")

        is_parent_only = (not parent_id) and (not sh_raw)
        # すでに子レコードが存在する親レコードはギャラリー重複防止のためスキップ
        if is_parent_only and (pid in parent_ids_with_children or (rel_norm and rel_norm in files_with_children)):
            continue

        matched_cat: Optional[dict[str, Any]] = None
        extra_sheets: list[dict[str, Any]] = []

        if sh_raw and rel_norm:
            # パターン1：子レコード → (rel_path, sheet_name) で1対1完全結合
            matched_cat = cat_by_exact.get(make_sheet_join_key(rel_raw, sh_raw))
            if matched_cat is None:
                cands = cat_by_file.get(rel_norm) or []
                if len(cands) == 1:
                    matched_cat = cands[0]
        elif rel_norm:
            # パターン2：未展開の親レコード → ファイル配下の可視シート群でフォールバック結合
            cands = cat_by_file.get(rel_norm) or []
            if len(cands) == 1:
                matched_cat = cands[0]
            elif len(cands) > 1:
                rep = _pick_representative(cands)
                matched_cat = rep
                extra_sheets = [x for x in cands if x is not rep]

        joined.append(_build_unified_item(rec, matched_cat, extra_sheets))

    return joined


# =========================================================================
# 9. 画像欠損時プレースホルダ生成 ＆ ホワイトリスト物理クリーンお客様出力
# =========================================================================
def build_proposal_placeholder_png(
    title: str,
    category: str = "企画",
    catch: str = "",
    width: int = 420,
    height: int = 262,
) -> bytes:
    """ZIPが空・画像欠損時でも絶対に落とさず洗練されたカード画像を生成する。"""
    img = Image.new("RGB", (width, height), "#f0fdf4")
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, width, 10], fill="#0f766e")
    draw.rectangle([10, 18, width - 10, height - 10], fill="#ffffff", outline="#cbd5e1", width=2)

    f_cat = load_jp_font(max(12, width // 30), bold=True)
    f_ttl = load_jp_font(max(16, width // 20), bold=True)
    f_sub = load_jp_font(max(12, width // 32), bold=False)

    draw.rounded_rectangle([24, 30, 24 + min(180, width - 48), 58], radius=12, fill="#ecfdf5", outline="#6ee7b7")
    draw.text((36, 36), str(category or "商品企画")[:14], font=f_cat, fill="#065f46")

    t_str = str(title or "商品企画")
    y_cur = 74
    step_c = max(12, width // 28)
    for i in range(0, min(len(t_str), step_c * 2), step_c):
        draw.text((24, y_cur), t_str[i : i + step_c], font=f_ttl, fill="#0f172a")
        y_cur += max(22, width // 16)

    if catch:
        draw.text((24, y_cur + 8), str(catch)[:26], font=f_sub, fill="#475569")

    draw.text((24, height - 34), "画像未登録（原本またはバッチ抽出後に反映）", font=f_sub, fill="#94a3b8")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def resolve_item_image_bytes(
    item: dict[str, Any],
    thumbs_dir: Optional[Path] = None,
    prefer_hd: bool = False,
) -> bytes:
    """
    解凍済みの /tmp サムネフォルダ（またはローカルフォルダ）から安全に画像バイトを取得。
    欠損・破損時は必ずプレースホルダPNGを返し、絶対に例外で落とさない。
    """
    p_img = item.get("primary_img") if isinstance(item.get("primary_img"), dict) else None
    if p_img:
        rel_key = "out_jpg_rel" if prefer_hd else "list_jpg_rel"
        alt_key = "list_jpg_rel" if prefer_hd else "out_jpg_rel"
        for k in (rel_key, alt_key):
            rel_v = str(p_img.get(k) or "").strip()
            if not rel_v:
                continue
            fname = os.path.basename(rel_v.replace("\\", "/"))
            if thumbs_dir is not None:
                cand = Path(thumbs_dir) / fname
                if cand.is_file() and cand.stat().st_size > 0:
                    try:
                        return cand.read_bytes()
                    except OSError:
                        pass
            if os.path.isfile(rel_v):
                try:
                    return Path(rel_v).read_bytes()
                except OSError:
                    pass
        # 旧形式 thumb_b64 フォールバック（テスト互換）
        b64_v = str(p_img.get("thumb_b64") or "").strip()
        if b64_v:
            try:
                return base64.b64decode(b64_v.split(",", 1)[-1])
            except Exception:
                pass

    return build_proposal_placeholder_png(
        title=item.get("title", ""),
        category=item.get("category", ""),
        catch=item.get("catch_default", ""),
        width=960 if prefer_hd else 420,
        height=600 if prefer_hd else 262,
    )


def build_clean_hybrid_catalog_payload(
    items: list[dict[str, Any]],
    selected_prop_ids: list[str],
    prop_comments: dict[str, str],
    oem_sets: Optional[list[dict[str, Any]]] = None,
    selected_oem_ids: Optional[list[str]] = None,
    price_mode: str = "retail_only",
    customer_channel_hint: str = "",
) -> dict[str, list[dict[str, Any]]]:
    """
    お客様へ渡すカタログ専用の【ホワイトリスト物理クリーン変換】。
    原価・粗利・仕入先・社内メモ・社内推しポイント・提案者・進捗・部署・動き・コメント・buyer_qa_memo を一切通さない。
    """
    item_map = {str(it.get("prop_id")): it for it in items}
    clean_props: list[dict[str, Any]] = []

    ch_map = {"生協": "coop", "Amazon・EC": "ec", "法人・防災": "b2b", "量販": "b2b"}
    ch_key = ch_map.get(customer_channel_hint, "")

    for pid in selected_prop_ids:
        it = item_map.get(str(pid))
        if not it:
            continue
        by_ch = it.get("catch_by_channel") or {}
        catch_txt = str(by_ch.get(ch_key) or it.get("catch_default") or "").strip()
        # 念のため出力直前にも社外秘ワードが混ざっていないか検閲
        if find_secret_hits(catch_txt):
            catch_txt = f"{it.get('category', 'おすすめ')}ジャンルの注目企画"
        feats_txt = str(it.get("features_text") or "").strip()
        if find_secret_hits(feats_txt):
            feats_txt = "仕様・パッケージ詳細はお気軽にお問い合わせください"

        row: dict[str, Any] = {
            "企画ID": str(it.get("prop_id") or ""),
            "企画名": str(it.get("title") or ""),
            "カテゴリ": str(it.get("category") or "生活便利"),
            "MOQ目安": str(it.get("moq_text") or "応相談"),
            "キャッチ": catch_txt,
            "特長": feats_txt,
            "営業コメント": str(prop_comments.get(str(pid), "")).strip(),
            "_src_item": it,  # 画像解決用（HTMLへは文字列出力しない）
        }
        if price_mode in ("retail_only", "with_wholesale") and int(it.get("msrp_int") or 0) > 0:
            row["想定上代"] = int(it["msrp_int"])
        clean_props.append(row)

    clean_oems: list[dict[str, Any]] = []
    if oem_sets and selected_oem_ids:
        oem_map = {str(s.get("id") or s.get("セットID")): s for s in oem_sets}
        for sid in selected_oem_ids:
            s = oem_map.get(str(sid))
            if not s:
                continue
            o_row: dict[str, Any] = {
                "セットID": str(s.get("id") or s.get("セットID") or ""),
                "セット名": str(s.get("name") or s.get("セット名") or "オリジナルセット"),
                "コンセプト": str(s.get("memo") or s.get("コンセプト") or "ご要望に合わせたオリジナル構成案"),
                "セット数量目安": int(s.get("order_qty") or s.get("セット数量目安") or 100),
                "構成リスト": list(s.get("構成リスト") or []),
            }
            if price_mode in ("retail_only", "with_wholesale") and s.get("sell_price"):
                o_row["一式ご提案価格"] = int(s["sell_price"])
            clean_oems.append(o_row)

    return {"proposals": clean_props, "oem_sets": clean_oems}


def build_hybrid_catalog_html(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_payload: dict[str, list[dict[str, Any]]],
    thumbs_dir: Optional[Path] = None,
    reply_email: str = "sales@example.co.jp",
    size_limit_bytes: int = 1_800_000,
) -> tuple[str, int]:
    """
    お客様送付用1ファイル完結HTMLカタログ：
    - デフォルト縦スクロール（メール簡易ビューア互換）＋ Safari/Chrome 向け 📱スライド切替（scroll-snap + 100dvh + safe-area）
    - @media print 時は縦スクロールへ自動復帰
    - 下部固定バー（mailto: \r\n 改行対応 ＋ クリップボードコピー）
    - 1.8MB超過時は自動で1段圧縮（幅900px・品質72）
    """
    esc = _html.escape
    today = datetime.now().strftime("%Y年%m月%d日")
    clean_props = clean_payload.get("proposals", [])
    clean_oems = clean_payload.get("oem_sets", [])

    raw_jpegs: list[bytes] = []
    for item in clean_props:
        src_it = item.get("_src_item") or {}
        raw_img = resolve_item_image_bytes(src_it, thumbs_dir=thumbs_dir, prefer_hd=True)
        try:
            jpg_b, _, _ = convert_image_to_clean_jpeg(raw_img, max_width=1200, quality=82)
            raw_jpegs.append(jpg_b)
        except Exception:
            raw_jpegs.append(raw_img)

    b64_list = encode_jpeg_b64_with_budget(raw_jpegs, total_budget_bytes=size_limit_bytes)

    slides_html: list[str] = []
    msg_block = f'<div class="msg">{esc(greeting)}</div>' if str(greeting or "").strip() else ""
    slides_html.append(
        f"""
        <section class="slide-page">
          <header class="cover">
            <div class="eyebrow">SPECIAL PROPOSAL BOOK ｜ 発行日：{today} ｜ 担当：{esc(sales_rep)}</div>
            <h1>{esc(catalog_title)}</h1>
            <div class="to">{esc(customer_name)}　{esc(buyer_name)} 様</div>
            {msg_block}
            <div class="cover-toc">
              収録内容：おすすめ企画 {len(clean_props)}点{" ／ オリジナルセット案 " + str(len(clean_oems)) + "案" if clean_oems else ""}
            </div>
          </header>
        </section>
        """
    )

    for idx, (item, b64_jpg) in enumerate(zip(clean_props, b64_list), 1):
        if "想定上代" in item:
            p_html = f"<div class='price'>参考上代イメージ：<strong>¥{int(item['想定上代']):,}</strong>（税別）</div>"
        else:
            p_html = "<div class='price'>価格：ご要望ロットに応じて個別お見積りいたします</div>"
        note_html = (
            f"<div class='rep-note'>💬 担当より：{esc(item['営業コメント'])}</div>"
            if item.get("営業コメント")
            else ""
        )
        chk_val = esc(f"[{item['企画ID']}] {item['企画名']}")
        slides_html.append(
            f"""
            <section class="slide-page">
              <article class="card">
                <div class="ch-head">CHAPTER 01 ｜ おすすめ企画ピックアップ</div>
                <div class="card-meta">
                  <span class="num">No.{idx:02d}</span>
                  <span class="pill">{esc(item['カテゴリ'])}</span>
                  <span class="pill soft">{esc(item['MOQ目安'])}</span>
                  <span class="code">#{esc(item['企画ID'])}</span>
                </div>
                <h3>{esc(item['企画名'])}</h3>
                <div class="grid-2">
                  <img class="sheet-img" src="data:image/jpeg;base64,{b64_jpg}" alt="{esc(item['企画名'])}" />
                  <div class="info">
                    <p class="catch">「{esc(item['キャッチ'])}」</p>
                    <p class="feats"><strong>主な特長：</strong>{esc(item['特長'])}</p>
                    {note_html}
                    {p_html}
                    <label class="reply-pick">
                      <input type="checkbox" class="pick-chk" value="{chk_val}" onchange="updateReplyBar()" />
                      <span>気になる・サンプル／お見積を相談したい</span>
                    </label>
                  </div>
                </div>
              </article>
            </section>
            """
        )

    for o in clean_oems:
        items_li = "".join(f"<li>{esc(x)}</li>" for x in o.get("構成リスト", []))
        op_html = (
            f"<div class='price'>一式ご提供目安：<strong>¥{int(o['一式ご提案価格']):,}</strong>（税別）</div>"
            if "一式ご提案価格" in o
            else "<div class='price'>一式価格：ご希望セット数に合わせて個別お見積り</div>"
        )
        chk_val = esc(f"[{o['セットID']}] {o['セット名']}")
        slides_html.append(
            f"""
            <section class="slide-page">
              <article class="oem-card">
                <div class="ch-head">CHAPTER 02 ｜ 御社専用 オリジナルセットご提案</div>
                <div class="card-meta">
                  <span class="num green">{esc(o['セットID'])}</span>
                  <span class="code">想定ロット：{int(o['セット数量目安'])}セット〜</span>
                </div>
                <h3>{esc(o['セット名'])}</h3>
                <p class="catch">{esc(o['コンセプト'])}</p>
                <ul class="oem-list">{items_li}</ul>
                {op_html}
                <label class="reply-pick">
                  <input type="checkbox" class="pick-chk" value="{chk_val}" onchange="updateReplyBar()" />
                  <span>このセット案で相談・カスタマイズしたい</span>
                </label>
              </article>
            </section>
            """
        )

    js_cfg = json.dumps(
        {
            "email": reply_email,
            "customer": customer_name,
            "buyer": buyer_name,
            "salesRep": sales_rep,
            "title": catalog_title,
        },
        ensure_ascii=False,
    )
    total_pages = len(slides_html)
    html_doc = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{esc(catalog_title)} - {esc(customer_name)}様</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic UI", "Meiryo", "Hiragino Kaku Gothic ProN", sans-serif; background: #f8fafc; color: #0f172a; margin: 0; padding: 66px 14px calc(108px + env(safe-area-inset-bottom, 0px)) 14px; }}
  .mode-bar {{ position: fixed; top: 0; left: 0; right: 0; height: 52px; background: rgba(255,255,255,0.95); backdrop-filter: blur(8px); border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between; align-items: center; padding: 0 14px; z-index: 98; }}
  .mode-brand {{ font-size: 0.84rem; font-weight: 900; color: #065f46; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 48%; }}
  .mode-btns {{ display: flex; align-items: center; gap: 6px; }}
  .mbtn {{ border: 1.5px solid #cbd5e1; background: #fff; color: #334155; border-radius: 999px; padding: 6px 12px; font-size: 0.8rem; font-weight: 800; cursor: pointer; }}
  .mbtn.active {{ background: #065f46; color: #fff; border-color: #065f46; }}
  .slide-nav {{ display: none; align-items: center; gap: 6px; }}
  .page-pill {{ font-size: 0.82rem; font-weight: 800; color: #0f172a; min-width: 48px; text-align: center; }}
  .deck {{ max-width: 960px; margin: 0 auto; }}
  .slide-page {{ margin-bottom: 18px; page-break-inside: avoid; }}
  body.slide-mode {{ padding: 52px 0 calc(84px + env(safe-area-inset-bottom, 0px)) 0; overflow: hidden; height: 100dvh; }}
  body.slide-mode .slide-nav {{ display: flex; }}
  body.slide-mode .deck {{ max-width: none; width: 100vw; height: calc(100dvh - 136px - env(safe-area-inset-bottom, 0px)); display: flex; flex-direction: row; overflow-x: auto; overflow-y: hidden; scroll-snap-type: x mandatory; scroll-behavior: smooth; -webkit-overflow-scrolling: touch; }}
  body.slide-mode .slide-page {{ flex: 0 0 100vw; width: 100vw; height: 100%; overflow-y: auto; scroll-snap-align: start; scroll-snap-stop: always; margin: 0; padding: 14px 16px 24px 16px; display: flex; justify-content: center; align-items: flex-start; }}
  body.slide-mode .slide-page > * {{ width: 100%; max-width: 900px; }}
  .cover {{ background: linear-gradient(125deg, #065f46 0%, #0f766e 60%, #115e59 100%); color: #fff; border-radius: 16px; padding: 28px 30px; }}
  .cover .eyebrow {{ font-size: 0.82rem; letter-spacing: 0.1em; color: #a7f3d0; font-weight: 700; margin-bottom: 8px; }}
  .cover h1 {{ margin: 0 0 10px 0; font-size: 1.7rem; line-height: 1.3; }}
  .cover .to {{ font-size: 1.08rem; font-weight: 700; margin-bottom: 12px; color: #ecfdf5; }}
  .cover .msg {{ background: rgba(255,255,255,0.12); padding: 14px 16px; border-radius: 10px; line-height: 1.65; white-space: pre-wrap; font-size: 0.94rem; }}
  .cover-toc {{ margin-top: 14px; font-size: 0.86rem; color: #d1fae5; font-weight: 700; }}
  .ch-head {{ font-size: 0.74rem; font-weight: 900; letter-spacing: 0.12em; color: #047857; margin-bottom: 8px; }}
  .card, .oem-card {{ background: #fff; border-radius: 14px; padding: 18px 20px; border: 1px solid #e2e8f0; }}
  .oem-card {{ border: 1.5px solid #a7f3d0; }}
  .card-meta {{ display: flex; gap: 6px; align-items: center; flex-wrap: wrap; margin-bottom: 6px; }}
  .num {{ background: #0f172a; color: #fff; font-size: 0.76rem; font-weight: 800; padding: 2px 10px; border-radius: 999px; }}
  .num.green {{ background: #047857; }}
  .pill {{ background: #ecfdf5; color: #047857; font-size: 0.76rem; font-weight: 700; padding: 2px 10px; border-radius: 999px; }}
  .pill.soft {{ background: #f1f5f9; color: #334155; }}
  .code {{ color: #64748b; font-size: 0.78rem; font-weight: 600; }}
  h3 {{ margin: 4px 0 10px 0; font-size: 1.18rem; }}
  .grid-2 {{ display: grid; grid-template-columns: 1.25fr 1fr; gap: 16px; align-items: start; }}
  .sheet-img {{ width: 100%; border-radius: 10px; border: 1px solid #e2e8f0; display: block; }}
  .catch {{ color: #065f46; font-weight: 700; margin: 0 0 8px 0; line-height: 1.5; }}
  .feats {{ font-size: 0.88rem; color: #334155; line-height: 1.6; margin: 0 0 10px 0; }}
  .rep-note {{ background: #f0fdf4; border-left: 4px solid #10b981; padding: 8px 12px; font-size: 0.86rem; color: #065f46; margin-bottom: 10px; border-radius: 4px; }}
  .price {{ background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 8px; padding: 9px 12px; font-size: 0.92rem; color: #92400e; margin-bottom: 10px; }}
  .oem-list {{ margin: 8px 0 10px 0; padding-left: 20px; line-height: 1.6; font-size: 0.9rem; color: #1e293b; }}
  .reply-pick {{ display: flex; align-items: center; gap: 8px; background: #f8fafc; border: 1.5px solid #cbd5e1; border-radius: 8px; padding: 10px 12px; cursor: pointer; font-weight: 700; font-size: 0.88rem; color: #0f172a; }}
  .reply-bar {{ position: fixed; left: 0; right: 0; bottom: 0; background: #0f172a; color: #fff; padding: 12px 16px calc(12px + env(safe-area-inset-bottom, 0px)) 16px; display: flex; justify-content: center; align-items: center; gap: 10px; flex-wrap: wrap; z-index: 99; }}
  .reply-btn {{ background: #10b981; color: #fff; border: none; border-radius: 999px; padding: 10px 18px; font-size: 0.9rem; font-weight: 800; cursor: pointer; text-decoration: none; }}
  .copy-btn {{ background: #334155; color: #fff; border: 1px solid #64748b; border-radius: 999px; padding: 9px 14px; font-size: 0.84rem; font-weight: 700; cursor: pointer; }}
  @media (max-width: 720px) {{ .grid-2 {{ grid-template-columns: 1fr; }} .cover h1 {{ font-size: 1.4rem; }} }}
  @media print {{
    body, body.slide-mode {{ background: #fff; padding: 0; overflow: visible; height: auto; }}
    body.slide-mode .deck {{ display: block; width: auto; height: auto; overflow: visible; scroll-snap-type: none; }}
    body.slide-mode .slide-page {{ display: block; width: auto; height: auto; padding: 0; margin-bottom: 16px; }}
    .mode-bar, .reply-bar, .reply-pick {{ display: none !important; }}
  }}
</style>
</head>
<body>
  <div class="mode-bar">
    <div class="mode-brand">✦ {esc(customer_name)} 様</div>
    <div class="mode-btns">
      <div class="slide-nav">
        <button class="mbtn" type="button" onclick="stepSlide(-1)">◀</button>
        <span id="pageIndicator" class="page-pill">1 / {total_pages}</span>
        <button class="mbtn" type="button" onclick="stepSlide(1)">▶</button>
      </div>
      <button id="btnScroll" class="mbtn active" type="button" onclick="setViewMode(false)">📖 縦一覧</button>
      <button id="btnSlide" class="mbtn" type="button" onclick="setViewMode(true)">📱 スライド</button>
    </div>
  </div>
  <main id="deck" class="deck">{"".join(slides_html)}</main>
  <div class="reply-bar">
    <span id="pickCount" style="font-size:0.84rem;">チェックして1タップ返信（選択中：0件）</span>
    <a id="mailtoLink" class="reply-btn" href="mailto:{esc(reply_email)}">✉️ 担当へ返信</a>
    <button class="copy-btn" type="button" onclick="copyReplyText()">📋 コピー</button>
  </div>
  <script>
    const CFG = {js_cfg};
    const TOTAL_PAGES = {total_pages};
    const deckEl = document.getElementById("deck");
    function setViewMode(isSlide) {{
      document.body.classList.toggle("slide-mode", isSlide);
      document.getElementById("btnSlide").classList.toggle("active", isSlide);
      document.getElementById("btnScroll").classList.toggle("active", !isSlide);
      if (isSlide) updatePageIndicator();
    }}
    function updatePageIndicator() {{
      const w = Math.max(1, deckEl.clientWidth);
      const cur = Math.min(TOTAL_PAGES, Math.max(1, Math.round(deckEl.scrollLeft / w) + 1));
      document.getElementById("pageIndicator").textContent = cur + " / " + TOTAL_PAGES;
    }}
    function stepSlide(delta) {{ deckEl.scrollBy({{ left: delta * Math.max(1, deckEl.clientWidth), behavior: "smooth" }}); }}
    deckEl.addEventListener("scroll", () => {{ if (document.body.classList.contains("slide-mode")) updatePageIndicator(); }}, {{ passive: true }});
    function buildBody(items) {{
      const NL = "\\r\\n";
      const lines = items.length ? items.map((x, i) => (i + 1) + ". " + x).join(NL) : "（全般的にお話を聞きたいです）";
      return CFG.salesRep + " 様" + NL + NL + "ご提案カタログ『" + CFG.title + "』を拝見しました。" + NL + "以下の企画についてご相談希望です。" + NL + NL + lines + NL + NL + "よろしくお願いいたします。" + NL + CFG.customer + " " + CFG.buyer;
    }}
    function updateReplyBar() {{
      const checked = Array.from(document.querySelectorAll(".pick-chk:checked")).map(el => el.value);
      document.getElementById("pickCount").textContent = "選択中：" + checked.length + "件";
      const subj = "【ご返信・サンプル/見積相談】" + CFG.title + "（" + checked.length + "件希望）";
      document.getElementById("mailtoLink").href = "mailto:" + encodeURIComponent(CFG.email) + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(buildBody(checked));
    }}
    function copyReplyText() {{
      const checked = Array.from(document.querySelectorAll(".pick-chk:checked")).map(el => el.value);
      if (navigator.clipboard) navigator.clipboard.writeText(buildBody(checked)).then(() => alert("返信文をコピーしました！"));
    }}
    updateReplyBar();
  </script>
</body>
</html>"""
    return html_doc, len(html_doc.encode("utf-8"))


def build_flipbook_catalog_html(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_payload: dict[str, list[dict[str, Any]]],
    thumbs_dir: Optional[Path] = None,
    reply_email: str = "sales@example.co.jp",
) -> str:
    """全画面フリップブック商談HTML（原価・社内情報物理遮断・スワイプ＆♡ピックアップまとめ付）。"""
    esc = _html.escape
    today = datetime.now().strftime("%Y.%m.%d")
    clean_props = clean_payload.get("proposals", [])
    clean_oems = clean_payload.get("oem_sets", [])

    pages: list[str] = []
    fb_msg_block = f'<p class="c-msg">{esc(greeting)}</p>' if str(greeting or "").strip() else ""
    pages.append(
        f"""
        <div class="page cover-page">
          <div class="cover-inner">
            <div class="c-eyebrow">SPECIAL CATALOG ｜ {today}</div>
            <div class="c-to">{esc(customer_name)} 様</div>
            <h1 class="c-title">{esc(catalog_title)}</h1>
            {fb_msg_block}
            <div class="c-toc">厳選企画 {len(clean_props)}点{" ／ オリジナルセット " + str(len(clean_oems)) + "案" if clean_oems else ""}</div>
            <div class="c-swipe-hint">👈 左へスワイプ、または下の ▶ でページをめくる</div>
          </div>
        </div>
        """
    )

    for idx, item in enumerate(clean_props, 1):
        src_it = item.get("_src_item") or {}
        raw_img = resolve_item_image_bytes(src_it, thumbs_dir=thumbs_dir, prefer_hd=True)
        try:
            jpg_b, _, _ = convert_image_to_clean_jpeg(raw_img, max_width=1000, quality=80)
        except Exception:
            jpg_b = raw_img
        b64_jpg = base64.b64encode(jpg_b).decode("ascii")
        p_chip = (
            f"<div class='p-price'>参考上代 <strong>¥{int(item['想定上代']):,}</strong><span>（税別）</span></div>"
            if "想定上代" in item
            else "<div class='p-price soft'>ロットに応じて個別お見積り</div>"
        )
        heart_label = esc(f"[{item['企画ID']}] {item['企画名']}")
        note_line = f"<div class='p-note'>💬 {esc(item['営業コメント'])}</div>" if item.get("営業コメント") else ""
        pages.append(
            f"""
            <div class="page item-page">
              <div class="p-top">
                <div class="p-badges">
                  <span class="b-num">{idx:02d}</span>
                  <span class="b-cat">{esc(item['カテゴリ'])}</span>
                  <span class="b-moq">{esc(item['MOQ目安'])}</span>
                </div>
                <button type="button" class="heart-btn" data-label="{heart_label}" onclick="toggleHeart(this)" aria-label="気になる">♡</button>
              </div>
              <div class="p-body-grid">
                <div class="p-visual"><img src="data:image/jpeg;base64,{b64_jpg}" alt="{esc(item['企画名'])}" draggable="false" /></div>
                <div class="p-info">
                  <h2 class="p-name">{esc(item['企画名'])}</h2>
                  <p class="p-catch">「{esc(item['キャッチ'])}」</p>
                  <div class="p-feats-pc"><strong>主な特長：</strong>{esc(item['特長'])}</div>
                  {note_line}
                  {p_chip}
                </div>
              </div>
            </div>
            """
        )

    for o in clean_oems:
        items_li = "".join(f"<li>{esc(x)}</li>" for x in o.get("構成リスト", []))
        op_chip = (
            f"<div class='p-price'>一式目安 <strong>¥{int(o['一式ご提案価格']):,}</strong><span>（税別）</span></div>"
            if "一式ご提案価格" in o
            else "<div class='p-price soft'>ご希望セット数で個別お見積り</div>"
        )
        heart_label = esc(f"[{o['セットID']}] {o['セット名']}")
        pages.append(
            f"""
            <div class="page item-page oem-theme">
              <div class="p-top">
                <div class="p-badges"><span class="b-num green">{esc(o['セットID'])}</span><span class="b-cat">オリジナルセット案</span></div>
                <button type="button" class="heart-btn" data-label="{heart_label}" onclick="toggleHeart(this)">♡</button>
              </div>
              <div class="oem-body">
                <h2 class="p-name">{esc(o['セット名'])}</h2>
                <p class="p-catch">{esc(o['コンセプト'])}</p>
                <ul class="oem-ul">{items_li}</ul>
              </div>
              <div class="p-info">{op_chip}</div>
            </div>
            """
        )

    pages.append(
        f"""
        <div class="page summary-page">
          <div class="sum-inner">
            <div class="b-cat" style="margin-bottom:8px; display:inline-block;">PICKUP SUMMARY</div>
            <h2 class="p-name" style="margin-bottom:10px;">❤️ 気になった企画まとめ</h2>
            <p class="p-catch" id="sumEmpty">前のページで右上の「♡」をタップした企画がここに自動で並びます。</p>
            <ul id="sumList" class="sum-ul"></ul>
            <div class="sum-actions">
              <a id="fbMailto" class="sum-btn primary" href="mailto:{esc(reply_email)}">✉️ この内容で担当へ返信</a>
              <button type="button" class="sum-btn" onclick="copyFbText()">📋 リストをコピー</button>
            </div>
            <div class="sum-foot">担当：{esc(sales_rep)}</div>
          </div>
        </div>
        """
    )

    total = len(pages)
    dots_html = "".join(
        f"<button type='button' class='dot{' active' if i == 0 else ''}' onclick='goTo({i})'></button>"
        for i in range(total)
    )
    js_cfg = json.dumps(
        {"email": reply_email, "customer": customer_name, "buyer": buyer_name, "salesRep": sales_rep, "title": catalog_title, "total": total},
        ensure_ascii=False,
    )
    slots_html = "".join(f"<div class='slide-slot'>{p}</div>" for p in pages)
    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<style>
  * {{ box-sizing: border-box; -webkit-tap-highlight-color: transparent; }}
  html, body {{ margin: 0; padding: 0; width: 100%; height: 100%; background: #0f172a; font-family: "Yu Gothic UI", "Meiryo", sans-serif; overflow: hidden; user-select: none; }}
  .stage {{ width: 100%; height: calc(100% - 62px); display: flex; padding: 8px 10px 4px 10px; overflow: hidden; }}
  .track {{ display: flex; width: 100%; height: 100%; transition: transform 0.32s cubic-bezier(0.22, 1, 0.36, 1); }}
  .slide-slot {{ flex: 0 0 100%; width: 100%; height: 100%; display: flex; justify-content: center; padding: 0 4px; }}
  .page {{ width: 100%; max-width: 520px; height: 100%; background: #fff; border-radius: 16px; display: flex; flex-direction: column; overflow-y: auto; }}
  .cover-page {{ background: linear-gradient(145deg, #064e3b 0%, #0f766e 60%, #115e59 100%); color: #fff; padding: 24px 22px; }}
  .cover-inner, .sum-inner {{ margin: auto 0; width: 100%; }}
  .p-body-grid {{ flex: 1 1 0; min-height: 0; display: flex; flex-direction: column; gap: 8px; overflow: hidden; }}
  .p-feats-pc {{ display: none; font-size: 1rem; color: #334155; line-height: 1.65; margin-bottom: 12px; }}
  @media (min-width: 860px) {{
    .page {{ width: 96vw; max-width: 1520px; padding: 22px 32px !important; overflow: hidden !important; }}
    .p-body-grid {{ display: grid !important; grid-template-columns: 1.5fr 1fr; gap: 30px; align-items: center; }}
    .p-feats-pc {{ display: block !important; }}
    .p-name {{ font-size: 1.65rem !important; }}
  }}
  .c-eyebrow {{ font-size: 0.78rem; letter-spacing: 0.14em; color: #a7f3d0; font-weight: 800; margin-bottom: 10px; }}
  .c-to {{ font-size: 1.05rem; font-weight: 700; color: #d1fae5; margin-bottom: 8px; }}
  .c-title {{ font-size: 1.6rem; font-weight: 900; margin: 0 0 14px 0; }}
  .c-msg {{ background: rgba(255,255,255,0.12); padding: 14px; border-radius: 12px; font-size: 0.92rem; line-height: 1.6; }}
  .c-toc {{ font-size: 0.86rem; font-weight: 700; color: #ecfdf5; margin: 16px 0; }}
  .c-swipe-hint {{ display: inline-block; background: rgba(255,255,255,0.18); padding: 8px 14px; border-radius: 999px; font-size: 0.82rem; font-weight: 700; }}
  .item-page {{ padding: 12px 14px; justify-content: space-between; }}
  .oem-theme {{ border-top: 6px solid #059669; }}
  .p-top {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px; }}
  .p-badges {{ display: flex; gap: 5px; flex-wrap: wrap; }}
  .b-num {{ background: #0f172a; color: #fff; font-size: 0.72rem; font-weight: 900; padding: 2px 9px; border-radius: 999px; }}
  .b-num.green {{ background: #047857; }}
  .b-cat {{ background: #ecfdf5; color: #047857; font-size: 0.72rem; font-weight: 800; padding: 2px 9px; border-radius: 999px; }}
  .b-moq {{ background: #f1f5f9; color: #475569; font-size: 0.7rem; font-weight: 700; padding: 2px 8px; border-radius: 999px; }}
  .heart-btn {{ width: 38px; height: 38px; border-radius: 50%; border: 1.5px solid #cbd5e1; background: #fff; font-size: 1.25rem; cursor: pointer; }}
  .heart-btn.on {{ background: #fef2f2; border-color: #ef4444; color: #ef4444; }}
  .p-visual {{ flex: 1 1 0; min-height: 120px; display: flex; align-items: center; justify-content: center; background: #f8fafc; border-radius: 12px; border: 1px solid #e2e8f0; overflow: hidden; }}
  .p-visual img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .p-name {{ margin: 0 0 4px 0; font-size: 1.05rem; font-weight: 900; color: #0f172a; }}
  .p-catch {{ margin: 0 0 6px 0; font-size: 0.86rem; color: #065f46; font-weight: 700; }}
  .p-note {{ background: #f0fdf4; border-left: 3px solid #10b981; padding: 6px 9px; font-size: 0.8rem; color: #065f46; margin-bottom: 6px; }}
  .p-price {{ background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 10px; padding: 8px 10px; font-size: 0.9rem; color: #92400e; text-align: center; }}
  .p-price.soft {{ background: #f8fafc; border-color: #cbd5e1; color: #475569; }}
  .oem-body {{ flex: 1 1 auto; overflow-y: auto; }}
  .oem-ul {{ padding-left: 20px; line-height: 1.6; font-size: 0.9rem; }}
  .summary-page {{ padding: 20px 18px; }}
  .sum-ul {{ padding-left: 20px; margin: 10px 0 14px 0; line-height: 1.7; font-size: 0.9rem; }}
  .sum-actions {{ display: flex; flex-direction: column; gap: 8px; }}
  .sum-btn {{ display: block; width: 100%; text-align: center; padding: 12px; border-radius: 12px; border: 1.5px solid #cbd5e1; background: #fff; color: #0f172a; font-weight: 800; text-decoration: none; cursor: pointer; }}
  .sum-btn.primary {{ background: #059669; border-color: #059669; color: #fff; }}
  .sum-foot {{ text-align: center; font-size: 0.78rem; color: #64748b; margin-top: 12px; }}
  .nav-bar {{ height: 62px; display: flex; align-items: center; justify-content: center; gap: 14px; padding: 0 14px; }}
  .nav-btn {{ width: 44px; height: 40px; border-radius: 999px; border: none; background: rgba(255,255,255,0.16); color: #fff; font-size: 1.1rem; font-weight: 800; cursor: pointer; }}
  .dots {{ display: flex; gap: 6px; align-items: center; max-width: 55vw; overflow-x: auto; }}
  .dot {{ width: 8px; height: 8px; border-radius: 50%; border: none; background: rgba(255,255,255,0.3); cursor: pointer; padding: 0; }}
  .dot.active {{ width: 22px; border-radius: 999px; background: #10b981; }}
  .pg-txt {{ color: #cbd5e1; font-size: 0.82rem; font-weight: 700; min-width: 44px; text-align: center; }}
</style>
</head>
<body>
  <div class="stage" id="stage"><div class="track" id="track">{slots_html}</div></div>
  <div class="nav-bar">
    <button class="nav-btn" type="button" onclick="step(-1)">◀</button>
    <div class="dots" id="dots">{dots_html}</div>
    <span class="pg-txt" id="pgTxt">1 / {total}</span>
    <button class="nav-btn" type="button" onclick="step(1)">▶</button>
  </div>
  <script>
    const CFG = {js_cfg};
    let idx = 0;
    const hearts = new Set();
    const track = document.getElementById("track");
    const dots = Array.from(document.querySelectorAll(".dot"));
    function goTo(n) {{
      idx = Math.max(0, Math.min(CFG.total - 1, n));
      track.style.transform = "translateX(" + (-idx * 100) + "%)";
      dots.forEach((d, i) => d.classList.toggle("active", i === idx));
      document.getElementById("pgTxt").textContent = (idx + 1) + " / " + CFG.total;
    }}
    function step(d) {{ goTo(idx + d); }}
    function toggleHeart(btn) {{
      const lbl = btn.getAttribute("data-label");
      if (hearts.has(lbl)) {{ hearts.delete(lbl); btn.classList.remove("on"); btn.textContent = "♡"; }}
      else {{ hearts.add(lbl); btn.classList.add("on"); btn.textContent = "❤️"; }}
      renderSummary();
    }}
    function buildFbBody() {{
      const NL = "\\r\\n";
      const arr = Array.from(hearts);
      const lines = arr.length ? arr.map((x, i) => (i + 1) + ". " + x).join(NL) : "（全般的にお話を聞きたいです）";
      return CFG.salesRep + " 様" + NL + NL + "商談で拝見したカタログ『" + CFG.title + "』について、以下の詳細・サンプルをご相談希望です。" + NL + NL + lines + NL + NL + CFG.customer + " " + CFG.buyer;
    }}
    function renderSummary() {{
      const arr = Array.from(hearts);
      document.getElementById("sumEmpty").style.display = arr.length ? "none" : "block";
      document.getElementById("sumList").innerHTML = arr.map(x => "<li>" + x + "</li>").join("");
      const subj = "【ご商談お礼・ご相談】" + CFG.title + "（" + arr.length + "件）";
      document.getElementById("fbMailto").href = "mailto:" + encodeURIComponent(CFG.email) + "?subject=" + encodeURIComponent(subj) + "&body=" + encodeURIComponent(buildFbBody());
    }}
    function copyFbText() {{ if (navigator.clipboard) navigator.clipboard.writeText(buildFbBody()).then(() => alert("リストをコピーしました！")); }}
    let startX = 0, startY = 0;
    const stage = document.getElementById("stage");
    stage.addEventListener("touchstart", e => {{ startX = e.touches[0].clientX; startY = e.touches[0].clientY; }}, {{ passive: true }});
    stage.addEventListener("touchend", e => {{
      const dx = e.changedTouches[0].clientX - startX;
      const dy = e.changedTouches[0].clientY - startY;
      if (Math.abs(dx) > 45 && Math.abs(dx) > Math.abs(dy) * 1.2) step(dx < 0 ? 1 : -1);
    }}, {{ passive: true }});
    document.addEventListener("keydown", e => {{ if (e.key === "ArrowRight") step(1); if (e.key === "ArrowLeft") step(-1); }});
    renderSummary();
  </script>
</body>
</html>"""


def build_digest_summary_png(
    customer_name: str,
    catalog_title: str,
    clean_payload: dict[str, list[dict[str, Any]]],
    thumbs_dir: Optional[Path] = None,
) -> bytes:
    """メール本文貼付用のまとめPNG（Linux NotoSansCJK / Windows 日本語フォント対応）。"""
    props = clean_payload.get("proposals", [])[:6]
    oems = clean_payload.get("oem_sets", [])
    W = 960
    rows_n = max(1, (len(props) + 2) // 3)
    H = 140 + rows_n * 240 + (95 if oems else 0) + 55
    img = Image.new("RGB", (W, H), "#f8fafc")
    draw = ImageDraw.Draw(img)

    f_title = load_jp_font(26, bold=True)
    f_sub = load_jp_font(16, bold=False)
    f_card = load_jp_font(15, bold=True)
    f_sm = load_jp_font(13, bold=False)

    draw.rectangle([0, 0, W, 112], fill="#065f46")
    draw.text((28, 22), f"{format_customer_honorific(customer_name)}向け ご提案ダイジェスト", font=f_sub, fill="#a7f3d0")
    draw.text((28, 52), str(catalog_title)[:32], font=f_title, fill="#ffffff")

    y0 = 132
    card_w, card_h = 292, 222
    for idx, p in enumerate(props):
        r_i, c_i = divmod(idx, 3)
        x = 28 + c_i * (card_w + 14)
        y = y0 + r_i * (card_h + 14)
        draw.rounded_rectangle([x, y, x + card_w, y + card_h], radius=12, fill="#ffffff", outline="#cbd5e1", width=2)
        src_it = p.get("_src_item") or {}
        raw_b = resolve_item_image_bytes(src_it, thumbs_dir=thumbs_dir, prefer_hd=False)
        try:
            thumb = Image.open(io.BytesIO(raw_b)).convert("RGB")
            thumb.thumbnail((card_w - 20, 128), Image.Resampling.LANCZOS)
            tx = x + (card_w - thumb.width) // 2
            ty = y + 10 + (128 - thumb.height) // 2
            img.paste(thumb, (tx, ty))
        except Exception:
            pass
        draw.text((x + 12, y + 146), f"{idx + 1}. {str(p['企画名'])[:15]}", font=f_card, fill="#0f172a")
        draw.text((x + 12, y + 172), str(p["キャッチ"])[:20], font=f_sm, fill="#065f46")
        if "想定上代" in p:
            draw.text((x + 12, y + 194), f"参考上代 ¥{int(p['想定上代']):,}", font=f_sm, fill="#92400e")

    if oems:
        oy = y0 + rows_n * 236 + 10
        draw.rounded_rectangle([28, oy, W - 28, oy + 78], radius=10, fill="#ecfdf5", outline="#10b981", width=2)
        draw.text((44, oy + 14), f"＋ 御社専用 オリジナルセット案（{len(oems)}案同梱）", font=f_card, fill="#065f46")
        names = " ／ ".join(str(o["セット名"])[:18] for o in oems[:3])
        draw.text((44, oy + 42), names, font=f_sm, fill="#334155")

    draw.text((28, H - 36), "詳細は添付のHTMLカタログをご覧ください（1タップ返信ボタン付き）。", font=f_sm, fill="#475569")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_sales_email_draft(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_payload: dict[str, list[dict[str, Any]]],
) -> tuple[str, str]:
    props = clean_payload.get("proposals", [])
    oems = clean_payload.get("oem_sets", [])
    total_cnt = len(props) + len(oems)
    subject = f"【ご提案カタログ】{catalog_title}（全{total_cnt}案のご案内）"

    lines: list[str] = []
    if props:
        lines.append("■ おすすめ企画ピックアップ")
        for idx, p in enumerate(props, 1):
            ps = f" ／ 参考上代 ¥{int(p['想定上代']):,}" if "想定上代" in p else ""
            lines.append(f"  {idx}. [{p['企画ID']}] {p['企画名']}{ps}")
    if oems:
        lines.append("\n■ 御社専用 オリジナルセット案")
        for o in oems:
            os_s = f" ／ 一式目安 ¥{int(o['一式ご提案価格']):,}" if "一式ご提案価格" in o else ""
            lines.append(f"  ・[{o['セットID']}] {o['セット名']}{os_s}")

    greet_part = f"{str(greeting).strip()}\n\n" if str(greeting or "").strip() else ""
    body = (
        f"{format_customer_honorific(customer_name)}\n"
        f"{format_customer_honorific(buyer_name)}\n\n"
        f"いつも大変お世話になっております。{sales_rep}でございます。\n\n"
        f"{greet_part}"
        f"ご提案企画カタログ（HTMLファイル）をお送りいたします。\n"
        f"気になる企画がございましたら、ファイル内からそのままご返信いただけます。\n\n"
        + "\n".join(lines)
        + "\n\nサンプル手配・詳細お見積りとも迅速にご対応いたします。よろしくお願いいたします。\n\n"
        f"担当：{sales_rep}"
    )
    return subject, body
