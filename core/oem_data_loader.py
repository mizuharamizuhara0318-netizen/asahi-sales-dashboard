# -*- coding: utf-8 -*-
"""
社内OEM・防災セット組みパズル 読み取り専用データ読込アダプター
- 会社PCのローカル/Googleドライブ共有フォルダ（G:\\マイドライブ\\売上ダッシュボード 等）にある
  既存マスター（order_r（マスター）.xlsx）・ロジザード在庫CSV（青山/名古屋）・在庫確保.xlsx・
  b2b_orders_cache.json を「読み取り専用」で読み込み、OEMパズル用の商品・在庫・会社単価データを構築する。
- 実ファイルが存在しない環境（自宅PC・自動テスト等）では自動的に100%ダミーデータへフォールバックする。
- 本番ダッシュボード（app.py）とは完全独立（UI依存なし・純粋関数設計）。
"""
from __future__ import annotations

from datetime import datetime
import glob
import hmac
import io
import json
import math
import os
import pickle
import re
import shutil
import tempfile
import threading
import unicodedata
import zipfile

import openpyxl
import pandas as pd

from core.inventory_calc import is_smaregi_kakuho_order
from core.inventory_logic import aggregate_inventory, read_inventory_csv
from core.normalizers import clean_code_str, clean_num


# ==========================================================
# 1. カテゴリ・共通定数・ダミーマスタ定義
# ==========================================================
DISASTER_CATEGORIES = [
    ("light", "💡 明かり", "#fef3c7", "#92400e", "#fcd34d"),
    ("hygiene", "🚽 衛生", "#e0f2fe", "#075985", "#7dd3fc"),
    ("warmth", "🛏️ 防寒・就寝", "#f3e8ff", "#6b21a8", "#d8b4fe"),
    ("security", "🚨 防犯・連絡", "#fee2e2", "#991b1b", "#fca5a5"),
    ("food", "🍙 食料", "#dcfce7", "#166534", "#86efac"),
]

CATEGORIES = DISASTER_CATEGORIES + [
    ("other", "📦 その他・自社品", "#f1f5f9", "#334155", "#cbd5e1"),
]
CAT_META = {k: (lbl, bg, tx, bd) for k, lbl, bg, tx, bd in CATEGORIES}

RANK_MULTIPLIERS = {
    "0.9倍": 0.90,
    "1.05倍": 1.05,
    "1.07倍": 1.07,
    "1.1倍": 1.10,
    "1.15倍": 1.15,
    "1.2倍": 1.20,
    "1.25倍": 1.25,
    "1.3倍": 1.30,
    "1.35倍": 1.35,
    "1.4倍": 1.40,
    "1.45倍": 1.45,
    "1.5倍": 1.50,
}

PACKAGING_PRESETS = [
    ("不織布防災巾着袋", 150),
    ("A4ファイル型 備蓄BOX", 280),
    ("撥水防災リュック（反射板付）", 580),
    ("車載用ハードケース", 450),
]

USAGE_TAGS_ALL = ["オフィス用", "在宅用", "車載用", "女性向け", "ノベルティ"]

DUMMY_CATALOG = [
    # 💡 明かり
    {"sku": "DMY-LT01", "name": "スリムLEDペンライト（電池付）", "cat": "light", "cost": 260, "std_price": 480, "stock": 620, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "胸ポケット収納・防滴仕様", "is_core_oem": True},
    {"sku": "DMY-LT02", "name": "高輝度アルミLED懐中電灯", "cat": "light", "cost": 520, "std_price": 950, "stock": 340, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "200ルーメン・ズーム機能付", "is_core_oem": True},
    {"sku": "DMY-LT03", "name": "ソーラー＆手回し充電ランタン", "cat": "light", "cost": 980, "std_price": 1750, "stock": 140, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "スマホ充電対応・停電の主役", "is_core_oem": True},
    {"sku": "DMY-LT04", "name": "両手が空くLEDヘッドライト", "cat": "light", "cost": 430, "std_price": 780, "stock": 210, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "夜間避難・作業に最適", "is_core_oem": True},
    # 🚽 衛生
    {"sku": "DMY-HY01", "name": "非常用簡易トイレ（10回分）", "cat": "hygiene", "cost": 420, "std_price": 750, "stock": 850, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "note": "凝固剤10年保存・防臭袋付", "is_core_oem": True},
    {"sku": "DMY-HY02", "name": "非常用簡易トイレ（30回分）", "cat": "hygiene", "cost": 1050, "std_price": 1850, "stock": 290, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "note": "家族3日分・凝固剤10年保存", "is_core_oem": True},
    {"sku": "DMY-HY03", "name": "超大判ウェットボディシート（20枚）", "cat": "hygiene", "cost": 180, "std_price": 340, "stock": 540, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 10, "note": "断水時の入浴代わり・5年保存", "is_core_oem": True},
    {"sku": "DMY-HY04", "name": "携帯マスク＆口腔ケアシートセット", "cat": "hygiene", "cost": 150, "std_price": 290, "stock": 700, "has_expiry": True, "shelf_life_months": 36, "tax_rate": 10, "note": "避難所の感染症・乾燥対策", "is_core_oem": True},
    # 🛏️ 防寒・就寝
    {"sku": "DMY-WM01", "name": "静音アルミ防寒ブランケット", "cat": "warmth", "cost": 190, "std_price": 360, "stock": 920, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "カサカサ音軽減・体温保持", "is_core_oem": True},
    {"sku": "DMY-WM02", "name": "コンパクト防災エアマット", "cat": "warmth", "cost": 680, "std_price": 1200, "stock": 180, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "避難所の硬い床・底冷え対策", "is_core_oem": True},
    {"sku": "DMY-WM03", "name": "携帯エアー枕＆アイマスク耳栓", "cat": "warmth", "cost": 220, "std_price": 420, "stock": 410, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "避難所・車中泊の睡眠改善", "is_core_oem": True},
    {"sku": "DMY-WM04", "name": "目隠し兼用フード付レインポンチョ", "cat": "warmth", "cost": 240, "std_price": 450, "stock": 480, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "着替え・トイレ時の目隠しにも", "is_core_oem": True},
    # 🚨 防犯・連絡
    {"sku": "DMY-SC01", "name": "大音量90dB 防犯ブザー（LED付）", "cat": "security", "cost": 310, "std_price": 580, "stock": 430, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "女性・避難時の防犯＆救助要請", "is_core_oem": True},
    {"sku": "DMY-SC02", "name": "高音防災ホイッスル（IDカード付）", "cat": "security", "cost": 110, "std_price": 220, "stock": 1200, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "軽い息で遠くまで届く救助笛", "is_core_oem": True},
    {"sku": "DMY-SC03", "name": "長期保存アルカリ乾電池（単3×4本）", "cat": "security", "cost": 160, "std_price": 300, "stock": 960, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "note": "10年保存・ライト用予備電源", "is_core_oem": True},
    # 🍙 食料
    {"sku": "DMY-FD01", "name": "5年保存水 500ml（2本セット）", "cat": "food", "cost": 190, "std_price": 350, "stock": 500, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "note": "軟水・5年長期保存（食品8%）", "is_core_oem": True},
    {"sku": "DMY-FD02", "name": "5年保存 アルファ米（五目ごはん）", "cat": "food", "cost": 240, "std_price": 440, "stock": 380, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "note": "水でも戻せるスプーン付（食品8%）", "is_core_oem": True},
    {"sku": "DMY-FD03", "name": "5年保存 えいようかん（5本入）", "cat": "food", "cost": 310, "std_price": 560, "stock": 320, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "note": "水なしで食べられる補給食（食品8%）", "is_core_oem": True},
]

DUMMY_COMPANIES = [
    {
        "id": "STD",
        "name": "（標準卸・会社未指定）",
        "client_label": "（指定なし）",
        "rank": "標準",
        "rank_key": "",
        "rate": 1.00,
        "memo": "標準卸単価（100%）で計算",
        "special_prices": {},
    },
    {
        "id": "COMP-A",
        "name": "ダミー物産株式会社",
        "client_label": "ダミー物産株式会社",
        "rank": "Aランク（主要卸）",
        "rank_key": "",
        "rate": 0.90,
        "memo": "標準90%掛 ＋ 定番ライト・簡易トイレ・エアマットに特値設定あり",
        "special_prices": {
            "DMY-LT02": 800,
            "DMY-HY01": 620,
            "DMY-WM02": 1020,
            "DMY-FD01": 300,
        },
    },
    {
        "id": "COMP-B",
        "name": "モック商事株式会社",
        "client_label": "モック商事株式会社",
        "rank": "Bランク（中堅卸）",
        "rank_key": "",
        "rate": 0.95,
        "memo": "標準95%掛 ＋ ブランケット・ペンライトに特値あり",
        "special_prices": {
            "DMY-LT01": 420,
            "DMY-WM01": 310,
            "DMY-SC02": 190,
        },
    },
    {
        "id": "COMP-C",
        "name": "サンプル防災サービス株式会社",
        "client_label": "サンプル防災サービス株式会社",
        "rank": "Sランク（大口OEM）",
        "rank_key": "",
        "rate": 0.82,
        "memo": "標準82%掛（薄利大口）＋ 防災主力品に特値あり（粗利注意）",
        "special_prices": {
            "DMY-LT02": 720,
            "DMY-HY01": 580,
            "DMY-WM01": 270,
            "DMY-WM02": 950,
            "DMY-FD01": 270,
            "DMY-FD02": 340,
        },
    },
    {
        "id": "COMP-D",
        "name": "テスト法人外商・ギフト株式会社",
        "client_label": "テスト法人外商・ギフト株式会社",
        "rank": "外商・直販",
        "rank_key": "",
        "rate": 1.08,
        "memo": "標準108%掛（高粗利・ノベルティ案件向け）",
        "special_prices": {
            "DMY-SC01": 680,
            "DMY-LT03": 1980,
        },
    },
]

DEFAULT_PRESET_SETS = [
    {
        "id": "SET-3000",
        "name": "防災 3,000円 在宅・基本セット",
        "tags": ["在宅用", "ノベルティ"],
        "price": 3000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "不織布防災巾着袋",
        "pack_cost": 150,
        "labor_cost": 120,
        "ship_cost": 350,
        "memo": "初めての備蓄・法人配布に最適なエントリー構成",
        "items": [
            {"sku": "DMY-LT01", "qty": 1},
            {"sku": "DMY-HY01", "qty": 1},
            {"sku": "DMY-WM01", "qty": 1},
            {"sku": "DMY-SC02", "qty": 1},
            {"sku": "DMY-FD01", "qty": 1},
        ],
    },
    {
        "id": "SET-4000",
        "name": "防災 4,000円 オフィス標準セット",
        "tags": ["オフィス用", "在宅用"],
        "price": 4000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "A4ファイル型 備蓄BOX",
        "pack_cost": 280,
        "labor_cost": 150,
        "ship_cost": 400,
        "memo": "デスク引き出し・書棚にそのまま収まる定番OEM企画",
        "items": [
            {"sku": "DMY-LT02", "qty": 1},
            {"sku": "DMY-HY01", "qty": 1},
            {"sku": "DMY-HY03", "qty": 1},
            {"sku": "DMY-WM01", "qty": 1},
            {"sku": "DMY-SC02", "qty": 1},
            {"sku": "DMY-FD01", "qty": 1},
            {"sku": "DMY-FD02", "qty": 1},
        ],
    },
    {
        "id": "SET-5000",
        "name": "防災 5,000円 充実リュック・車載セット",
        "tags": ["車載用", "女性向け", "在宅用"],
        "price": 5000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "撥水防災リュック（反射板付）",
        "pack_cost": 580,
        "labor_cost": 200,
        "ship_cost": 500,
        "memo": "エアマット・防犯ブザー・食料までフル装備の上位モデル",
        "items": [
            {"sku": "DMY-LT02", "qty": 1},
            {"sku": "DMY-HY01", "qty": 1},
            {"sku": "DMY-WM01", "qty": 1},
            {"sku": "DMY-WM02", "qty": 1},
            {"sku": "DMY-WM04", "qty": 1},
            {"sku": "DMY-SC01", "qty": 1},
            {"sku": "DMY-FD01", "qty": 1},
            {"sku": "DMY-FD03", "qty": 1},
        ],
    },
]


# ==========================================================
# 2. 正規化・自動カテゴリ判定・安全ガード
# ==========================================================
_CORE_SKU_PREFIXES = ("ABO-", "KBO-", "ASL-", "AMB-", "KDH-", "AKN-", "ABA-", "ABT-", "AJO-")

_CAT_RULES = [
    ("hygiene", ("トイレ", "凝固", "消臭", "防臭", "ウェット", "ウエット", "マスク", "口腔", "歯ブラシ", "除菌", "衛生", "ティッシュ", "ボディシート", "汗ふき", "給水", "水のう", "水タンク", "ポリ袋", "処理袋")),
    ("light", ("ライト", "ランタン", "懐中電灯", "照明", "led", "ＬＥＤ", "ヘッドランプ", "常夜灯", "センサー灯", "フラッシュ")),
    ("warmth", ("ブランケット", "アルミシート", "エアマット", "エアーマット", "マット", "ポンチョ", "レイン", "寝袋", "シュラフ", "枕", "アイマスク", "耳栓", "カイロ", "防寒", "毛布", "スリッパ", "テント")),
    ("security", ("防犯", "ブザー", "ホイッスル", "笛", "電池", "バッテリー", "充電", "ラジオ", "ハンマー", "脱出", "セーフティ", "警報", "軍手", "ロープ", "防災", "非常", "緊急", "リュック", "バッグ", "救急")),
    ("food", ("保存水", "非常食", "アルファ米", "ようかん", "カンパン", "保存パン", "飲料水", "食料", "クッキー", "ビスケット", "レトルト")),
]


def _clean_s(val) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none", "#n/a") else s


def _norm_comp_key(val) -> str:
    s = _clean_s(val)
    if not s:
        return ""
    return re.sub(r"[\s\u3000\xa0]+", "", unicodedata.normalize("NFKC", s))


def normalize_rank_label(raw_val, extra_valid_ranks=None) -> str:
    s = _clean_s(raw_val)
    if not s:
        return ""
    s = unicodedata.normalize("NFKC", s)
    if s in ("-", "—", "なし", "無し", "未設定", "登録なし", "通常", "一般", "標準", "ロット単価", "0"):
        return ""
    if ":" in s:
        s = s.rsplit(":", 1)[-1].strip()
    if s in RANK_MULTIPLIERS or (extra_valid_ranks and s in extra_valid_ranks):
        return s
    m = re.search(r"(\d+\.\d+|\d+\s*倍)", s)
    if m:
        num_s = re.sub(r"[^\d.]", "", m.group(1))
        try:
            cand = f"{float(num_s):g}倍"
            if cand in RANK_MULTIPLIERS or (extra_valid_ranks and cand in extra_valid_ranks):
                return cand
        except Exception:
            pass
    return ""


def _extract_jan_13(val) -> str:
    s = _clean_s(val)
    if not s:
        return ""
    try:
        f_val = float(s)
        if f_val >= 1e11:
            i_str = str(int(round(f_val)))
            if len(i_str) in (12, 13):
                return i_str
    except Exception:
        pass
    m = re.search(r"(?<!\d)(\d{13}|\d{12})(?!\d)", s)
    return m.group(1) if m else ""


def classify_item_category(sku: str, name: str) -> str:
    hay = f"{sku} {name}".lower()
    for cat_key, keywords in _CAT_RULES:
        for kw in keywords:
            if kw.lower() in hay:
                return cat_key
    return "other"


def is_core_oem_candidate(sku: str, name: str, cat: str, custom_tags=None) -> bool:
    tags = custom_tags or {}
    if sku in tags:
        if "core" in tags[sku] or "oem" in tags[sku]:
            return True
        if "exclude" in tags[sku]:
            return False
    sku_u = str(sku or "").upper()
    if sku_u.startswith(_CORE_SKU_PREFIXES):
        return True
    if cat in ("light", "hygiene", "warmth", "security", "food"):
        return True
    return False


def _estimate_shelf_life_months(name: str):
    s = str(name or "")
    m_yr = re.search(r"(\d+)\s*年\s*(?:保存|長期|備蓄)", s)
    if m_yr:
        yr = int(m_yr.group(1))
        if 1 <= yr <= 20:
            return True, yr * 12
    if "トイレ" in s and ("凝固" in s or "緊急" in s or "非常" in s or "災害" in s):
        return True, 120
    if "保存水" in s or "非常食" in s or "アルファ米" in s:
        return True, 60
    if "乾電池" in s or "アルカリ電池" in s:
        return True, 120
    return False, None


# ==========================================================
# 3. ローカル既存ファイル検出（読み取り専用）
# ==========================================================
def get_default_search_dirs(extra_dirs=None):
    dirs = []
    env_dir = os.environ.get("ASAHI_DATA_DIR", "").strip()
    if env_dir:
        dirs.append(env_dir)
    for d in (
        r"G:\マイドライブ\売上ダッシュボード",
        os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "gdrive_sync"),
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    ):
        if d and d not in dirs:
            dirs.append(d)
    if extra_dirs:
        for d in extra_dirs:
            if d and d not in dirs:
                dirs.append(d)
    return dirs


def _find_latest_matching(pattern: str, search_dirs):
    best_path = None
    best_mtime = -1.0
    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        for p in glob.glob(os.path.join(d, pattern)):
            bn = os.path.basename(p)
            if bn.startswith("~$") or bn.startswith("."):
                continue
            try:
                mt = os.path.getmtime(p)
            except OSError:
                mt = 0.0
            if mt > best_mtime:
                best_mtime = mt
                best_path = p
    return best_path


def find_local_master_files(search_dirs=None) -> dict:
    dirs = list(search_dirs) if search_dirs is not None else get_default_search_dirs()
    order_r = (
        _find_latest_matching("*order_r*マスター*.xls*", dirs)
        or _find_latest_matching("*order_r*.xls*", dirs)
    )
    logi_ao = _find_latest_matching("*ロジザード在庫*青山*.csv", dirs)
    logi_ng = _find_latest_matching("*ロジザード在庫*名古屋*.csv", dirs)
    kakuho = _find_latest_matching("*在庫確保*.xls*", dirs)
    b2b_cache = _find_latest_matching("b2b_orders_cache.json", dirs)
    return {
        "order_r": order_r,
        "logi_aoyama": logi_ao,
        "logi_nagoya": logi_ng,
        "kakuho": kakuho,
        "b2b_cache": b2b_cache,
        "search_dirs": dirs,
    }


# ==========================================================
# 4. order_r（マスター）.xlsx 読み取り専用パーサー
# ==========================================================
def _iter_sheet_rows(wb, sheet_name, is_calamine=False):
    if is_calamine:
        all_rows = wb.get_sheet_by_name(sheet_name).to_python()
        if not all_rows:
            return [], []
        cols = [("" if c is None else str(c).strip()) for c in all_rows[0]]
        return cols, all_rows[1:]
    ws = wb[sheet_name]
    it = ws.iter_rows(values_only=True)
    header = next(it, None)
    if header is None:
        return [], []
    cols = [("" if c is None else str(c).strip()) for c in header]
    return cols, list(it)


def _col_idx(cols, candidates, fallback=None):
    for cand in candidates:
        for i, c in enumerate(cols):
            if c == cand:
                return i
    for cand in candidates:
        for i, c in enumerate(cols):
            if cand in c:
                return i
    return fallback


def _cell(row, idx):
    return row[idx] if (idx is not None and 0 <= idx < len(row)) else None


def load_order_r_for_oem(master_path: str) -> dict:
    """
    order_r（マスター）.xlsx を読み取り専用で読み込み、
    SKU辞書（原価・標準売価・上代・商品名・JAN）・会社一覧・特値・ランク価格を返す。
    ※99999等のダミー高単価（>=90000）は自動除外する。
    """
    res = {
        "cost_dict": {},
        "default_min_map": {},
        "std_price_dict": {},
        "title_dict": {},
        "jan_dict": {},
        "cust_special_prices": {},  # norm_comp -> {sku: price}
        "cust_display_names": {},   # norm_comp -> display_name
        "cust_rank_map": {},        # norm_comp -> rank_label
        "rank_price_map": {},       # (sku, rank_label) -> price
        "engine": "",
        "sheets": [],
    }
    if not master_path or not os.path.exists(master_path):
        return res

    is_calamine = False
    wb = None
    tmp_copy_path = None
    open_path = master_path
    try:
        try:
            from python_calamine import CalamineWorkbook
            wb = CalamineWorkbook.from_path(open_path)
            s_names = list(wb.sheet_names)
            is_calamine = True
            res["engine"] = "calamine"
        except Exception:
            try:
                wb = openpyxl.load_workbook(open_path, read_only=True, data_only=True)
            except (PermissionError, OSError):
                # Excel開放中・Gドライブ同期ロック時は一時ファイルへコピーして再試行
                fd, tmp_copy_path = tempfile.mkstemp(prefix="oem_order_r_", suffix=".xlsx")
                os.close(fd)
                shutil.copyfile(master_path, tmp_copy_path)
                wb = openpyxl.load_workbook(tmp_copy_path, read_only=True, data_only=True)
            s_names = list(wb.sheetnames)
            is_calamine = False
            res["engine"] = "openpyxl"
    except Exception:
        if tmp_copy_path and os.path.exists(tmp_copy_path):
            try:
                os.remove(tmp_copy_path)
            except Exception:
                pass
        raise

    res["sheets"] = s_names
    try:
        # 1) 新原価
        if "新原価" in s_names:
            _, rows = _iter_sheet_rows(wb, "新原価", is_calamine)
            for r in rows:
                sk = clean_code_str(_cell(r, 0))
                if not sk:
                    continue
                co = clean_num(_cell(r, 1))
                if co > 0:
                    res["cost_dict"][sk] = int(round(co))
                min_p = int(round(clean_num(_cell(r, 3))))
                if 50 <= min_p < 90000:
                    res["default_min_map"][sk] = min_p

        # 2) 加盟店価格（得意先別特値・下限単価）
        if "加盟店価格" in s_names:
            cols, rows = _iter_sheet_rows(wb, "加盟店価格", is_calamine)
            if len(cols) >= 14:
                for r in rows:
                    sku_mgmt = clean_code_str(_cell(r, 3))
                    sku_num = clean_code_str(_cell(r, 4))
                    skus = (sku_mgmt,) if (sku_mgmt and sku_mgmt == sku_num) else tuple(s for s in (sku_mgmt, sku_num) if s)
                    if not skus:
                        continue
                    j_price = int(round(clean_num(_cell(r, 9))))
                    n_min = int(round(clean_num(_cell(r, 13))))
                    m_comp = _clean_s(_cell(r, 12))
                    norm_c = _norm_comp_key(m_comp)
                    for sk in skus:
                        if 50 <= n_min < 90000:
                            res["default_min_map"][sk] = n_min
                        if norm_c and 50 <= j_price < 90000:
                            res["cust_display_names"].setdefault(norm_c, m_comp)
                            res["cust_special_prices"].setdefault(norm_c, {})[sk] = j_price

        # 3) ランク価格
        if "ランク価格" in s_names:
            cols, rows = _iter_sheet_rows(wb, "ランク価格", is_calamine)
            i_rk = _col_idx(cols, ["ランク名", "ランク"], None)
            i_sk = _col_idx(cols, ["商品番号", "商品コード", "SKU", "品番", "商品管理番号"], 0)
            i_pr = _col_idx(cols, ["ロット単価", "単価", "下代", "価格"], None)
            if i_rk is not None and i_sk is not None and i_pr is not None:
                for r in rows:
                    sk = clean_code_str(_cell(r, i_sk))
                    rk = normalize_rank_label(_cell(r, i_rk))
                    pr = int(round(clean_num(_cell(r, i_pr))))
                    if sk and rk and 50 <= pr < 90000:
                        res["rank_price_map"][(sk, rk)] = pr

        # 4) item / select（商品名・JAN・標準売価・原価補完）
        for sh_nm, idx_a, idx_b, idx_t, idx_std, idx_sell, idx_cost, idx_jan in (
            ("item", 1, 4, 5, 9, 8, 16, 14),
            ("select", 0, 7, 8, 10, 11, 9, 16),
        ):
            if sh_nm not in s_names:
                continue
            _, rows = _iter_sheet_rows(wb, sh_nm, is_calamine)
            for r in rows:
                sk_a = clean_code_str(_cell(r, idx_a))
                sk_b = clean_code_str(_cell(r, idx_b))
                sk_list = (sk_a,) if (sk_a and sk_a == sk_b) else tuple(s for s in (sk_a, sk_b) if s)
                if not sk_list:
                    continue
                raw_nm = _clean_s(_cell(r, idx_t))
                nm_clean = ""
                if raw_nm:
                    nm_clean = raw_nm.split("】", 1)[-1].strip() if "】" in raw_nm else raw_nm
                    nm_clean = re.sub(r"[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$", "", nm_clean).strip()
                jan_str = _extract_jan_13(_cell(r, idx_jan)) or _extract_jan_13(raw_nm)
                std_p = int(round(clean_num(_cell(r, idx_std))))
                sell_p = int(round(clean_num(_cell(r, idx_sell))))
                c_val = int(round(clean_num(_cell(r, idx_cost))))
                for sk in sk_list:
                    if nm_clean:
                        res["title_dict"][sk] = nm_clean
                    if jan_str:
                        res["jan_dict"][sk] = jan_str
                    if 50 <= std_p < 90000:
                        res["std_price_dict"][sk] = std_p
                    if sk not in res["default_min_map"] and 50 <= sell_p < 90000:
                        res["default_min_map"][sk] = sell_p
                    if c_val > 0:
                        res["cost_dict"][sk] = c_val

        # 5) 注文者会社名（得意先一覧と加盟店ランク）
        if "注文者会社名" in s_names:
            cols, rows = _iter_sheet_rows(wb, "注文者会社名", is_calamine)
            i_comp = _col_idx(cols, ["注文者会社名", "会社名", "得意先名", "加盟店名"], 0)
            i_rk = _col_idx(cols, ["加盟店ランク", "ランク名", "ランク"], None)
            extra_rks = {rk for (_, rk) in res["rank_price_map"].keys()}
            for r in rows:
                c_nm = _clean_s(_cell(r, i_comp))
                if not c_nm:
                    continue
                norm_c = _norm_comp_key(c_nm)
                if not norm_c:
                    continue
                res["cust_display_names"].setdefault(norm_c, c_nm)
                if i_rk is not None:
                    rk = normalize_rank_label(_cell(r, i_rk), extra_valid_ranks=extra_rks)
                    if rk:
                        res["cust_rank_map"][norm_c] = rk
    finally:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass
        if tmp_copy_path and os.path.exists(tmp_copy_path):
            try:
                os.remove(tmp_copy_path)
            except Exception:
                pass

    return res


def _load_order_r_from_pickle_cache(search_dirs=None, include_project_root: bool = False) -> tuple[dict | None, str]:
    """
    order_r（マスター）.xlsx が Excel 開放中等でロックされている場合の安全フォールバック：
    既存ダッシュボードが生成済みの _order_r_master_cache_v2.pkl から同形式の辞書を高速復元する。
    """
    cand_dirs = list(search_dirs or [])
    if include_project_root:
        for extra in (
            os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
            os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "_gdrive_sync_cache"),
            os.getcwd(),
        ):
            if extra and extra not in cand_dirs:
                cand_dirs.append(extra)

    pkl_path = None
    for d in cand_dirs:
        if not d or not os.path.isdir(d):
            continue
        p = os.path.join(d, "_order_r_master_cache_v2.pkl")
        if os.path.exists(p):
            pkl_path = p
            break
    if not pkl_path:
        return None, ""

    try:
        with open(pkl_path, "rb") as fp:
            cached = pickle.load(fp)
    except Exception:
        return None, ""

    c_data = cached.get("data") if isinstance(cached, dict) and isinstance(cached.get("data"), dict) else cached
    if not isinstance(c_data, dict):
        return None, ""
    if not (c_data.get("cost_dict") or c_data.get("full_title_dict") or c_data.get("default_min_map")):
        return None, ""

    res = {
        "cost_dict": {},
        "default_min_map": {},
        "std_price_dict": {},
        "title_dict": {},
        "jan_dict": {},
        "cust_special_prices": {},
        "cust_display_names": {},
        "cust_rank_map": {},
        "rank_price_map": {},
        "engine": "pickle_cache",
        "sheets": list(c_data.get("_sheet_names", []) or []),
    }

    for k, v in (c_data.get("cost_dict") or {}).items():
        sk = clean_code_str(k)
        co = int(round(clean_num(v)))
        if sk and co > 0:
            res["cost_dict"][sk] = co
    for k, v in (c_data.get("default_min_map") or {}).items():
        sk = clean_code_str(k)
        pr = int(round(clean_num(v)))
        if sk and 50 <= pr < 90000:
            res["default_min_map"][sk] = pr
    for k, v in (c_data.get("std_price_dict") or {}).items():
        sk = clean_code_str(k)
        pr = int(round(clean_num(v)))
        if sk and pr > 0:
            res["std_price_dict"][sk] = pr
    for k, v in (c_data.get("jan_dict") or {}).items():
        sk = clean_code_str(k)
        if sk and v:
            res["jan_dict"][sk] = str(v).strip()

    titles_src = c_data.get("full_title_dict") or c_data.get("raw_title_dict") or {}
    for k, v in titles_src.items():
        sk = clean_code_str(k)
        if sk and v:
            res["title_dict"][sk] = str(v).strip()

    for key_pair, v in (c_data.get("rank_price_map") or {}).items():
        if isinstance(key_pair, (tuple, list)) and len(key_pair) == 2:
            sk = clean_code_str(key_pair[0])
            rk = normalize_rank_label(key_pair[1])
            pr = int(round(clean_num(v)))
            if sk and rk and 50 <= pr < 90000:
                res["rank_price_map"][(sk, rk)] = pr

    for opt in (c_data.get("cust_options") or []):
        c_nm = _clean_s(opt)
        if not c_nm or c_nm == "（手動入力）":
            continue
        norm_c = _norm_comp_key(c_nm)
        if norm_c:
            res["cust_display_names"].setdefault(norm_c, c_nm)

    extra_rks = {rk for (_, rk) in res["rank_price_map"].keys()}
    for c_key, rk_raw in (c_data.get("cust_rank_map") or {}).items():
        norm_c = _norm_comp_key(c_key)
        rk = normalize_rank_label(rk_raw, extra_valid_ranks=extra_rks)
        if norm_c and rk:
            res["cust_rank_map"][norm_c] = rk
            res["cust_display_names"].setdefault(norm_c, _clean_s(c_key))

    for key_pair, v in (c_data.get("cust_sku_map") or {}).items():
        if isinstance(key_pair, (tuple, list)) and len(key_pair) == 2:
            c_raw, sk_raw = key_pair
            c_nm = _clean_s(c_raw)
            norm_c = _norm_comp_key(c_nm)
            sk = clean_code_str(sk_raw)
            pr = int(round(clean_num(v)))
            if norm_c and sk and 50 <= pr < 90000:
                res["cust_display_names"].setdefault(norm_c, c_nm)
                res["cust_special_prices"].setdefault(norm_c, {})[sk] = pr

    return res, pkl_path


# ==========================================================
# 5. 実フリー在庫集計（ロジザード青山+名古屋 − 弥生確保 − スマレジ確保）
# ==========================================================
def _strip_xlsx_filters_bytes(raw_bytes: bytes) -> bytes:
    """openpyxl がオートフィルタ壊れシートで例外を出さないよう filter 定義を軽量除去"""
    try:
        out = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                    txt = data.decode("utf-8", errors="ignore")
                    txt = re.sub(r"<autoFilter\b[^>]*>.*?</autoFilter>", "", txt, flags=re.DOTALL)
                    txt = re.sub(r"<autoFilter\b[^>]*/>", "", txt)
                    data = txt.encode("utf-8")
                zout.writestr(item, data)
        return out.getvalue()
    except Exception:
        return raw_bytes


def _read_yayoi_kakuho_map(kakuho_path: str) -> dict:
    out = {}
    if not kakuho_path or not os.path.exists(kakuho_path):
        return out
    try:
        with open(kakuho_path, "rb") as f:
            raw_b = _strip_xlsx_filters_bytes(f.read())
        raw_df = pd.read_excel(io.BytesIO(raw_b), header=None, engine="openpyxl")
        h_idx = 0
        for ii in range(min(20, len(raw_df))):
            rv = [str(x).strip() for x in raw_df.iloc[ii].values if pd.notna(x)]
            if "商品コード" in rv or "受注残数" in rv:
                h_idx = ii
                break
        kdf = pd.read_excel(io.BytesIO(raw_b), header=h_idx, engine="openpyxl")
        c_sku = next((c for c in kdf.columns if "商品コード" in str(c) or "品番" in str(c)), None)
        c_rem = next((c for c in kdf.columns if "受注残" in str(c) or "確保残" in str(c)), None)
        c_qty = next((c for c in kdf.columns if str(c).strip() == "数量"), None)
        if c_sku is None:
            return out
        val_col = c_rem or c_qty
        if val_col is None:
            return out
        for _, r in kdf.iterrows():
            sk = clean_code_str(r.get(c_sku, ""))
            if not sk:
                continue
            q = int(round(clean_num(r.get(val_col, 0))))
            if q > 0:
                out[sk] = out.get(sk, 0) + q
    except Exception:
        return {}
    return out


def _read_smaregi_kakuho_map(b2b_cache_path: str) -> dict:
    out = {}
    if not b2b_cache_path or not os.path.exists(b2b_cache_path):
        return out
    try:
        with open(b2b_cache_path, "r", encoding="utf-8") as f:
            payload = json.load(f)
        orders = payload.get("orders", []) if isinstance(payload, dict) else (payload if isinstance(payload, list) else [])
        for od in orders:
            if not is_smaregi_kakuho_order(od):
                continue
            details = od.get("order_details") or od.get("details") or []
            for d in details:
                if not isinstance(d, dict):
                    continue
                sk = clean_code_str(d.get("product_code") or d.get("sku") or d.get("code") or "")
                q = int(round(clean_num(d.get("quantity") or d.get("qty") or 0)))
                if sk and q > 0:
                    out[sk] = out.get(sk, 0) + q
    except Exception:
        return {}
    return out


def load_free_stock_map(
    logi_aoyama: str | None = None,
    logi_nagoya: str | None = None,
    kakuho_path: str | None = None,
    b2b_cache_path: str | None = None,
):
    """
    ロジザード青山＋名古屋CSVの良品出荷可能数から、弥生確保＆スマレジ在庫確保を差し引いた
    実フリー在庫マップ（sku -> int）と診断情報を返す。
    """
    frames = []
    loaded_sources = []
    for label, p in (("青山", logi_aoyama), ("名古屋", logi_nagoya)):
        if p and os.path.exists(p):
            try:
                frames.append(read_inventory_csv(p))
                loaded_sources.append(f"ロジザード{label}:{os.path.basename(p)}")
            except Exception:
                pass

    if not frames:
        return {}, {"loaded": False, "sources": loaded_sources, "sku_count": 0}

    agg = aggregate_inventory(frames)
    yayoi_map = _read_yayoi_kakuho_map(kakuho_path) if kakuho_path else {}
    if yayoi_map:
        loaded_sources.append(f"弥生確保:{os.path.basename(kakuho_path)}({len(yayoi_map)}SKU)")
    smaregi_map = _read_smaregi_kakuho_map(b2b_cache_path) if b2b_cache_path else {}
    if smaregi_map:
        loaded_sources.append(f"スマレジ確保:{len(smaregi_map)}SKU")

    stock_map = {}
    for row in agg.itertuples(index=False):
        sk = clean_code_str(row.商品ID)
        if not sk:
            continue
        raw_free = int(row.free_stock)
        deduct = int(yayoi_map.get(sk, 0)) + int(smaregi_map.get(sk, 0))
        stock_map[sk] = max(0, raw_free - deduct)

    return stock_map, {
        "loaded": True,
        "sources": loaded_sources,
        "sku_count": len(stock_map),
        "yayoi_skus": len(yayoi_map),
        "smaregi_skus": len(smaregi_map),
    }


# ==========================================================
# 6. 統合データセット構築（実データ自動検出 → 無い場合はダミー）
# ==========================================================
def _build_initial_sets_for_real_catalog(catalog: list[dict]) -> list[dict]:
    """実商品モード起動時にすぐ触れるサンプルセット（実在SKUで構成）＋空の新規OEMセットを生成"""
    by_cat = {}
    for it in catalog:
        if it.get("cost", 0) <= 0 or it.get("std_price", 0) <= 0:
            continue
        if not it.get("is_core_oem"):
            continue
        st_q = it.get("stock")
        if st_q is not None and st_q <= 0:
            continue
        by_cat.setdefault(it["cat"], []).append(it)

    picked = []
    for ck in ("light", "hygiene", "warmth", "security", "food"):
        cands = sorted(
            by_cat.get(ck, []),
            key=lambda x: (-(x.get("stock") or 0), x.get("std_price", 99999)),
        )
        if cands:
            picked.append({"sku": cands[0]["sku"], "qty": 1})

    sets = []
    if picked:
        sets.append({
            "id": "REAL-SAMPLE-1",
            "name": "実商品テスト 防災標準セット案",
            "tags": ["オフィス用", "在宅用"],
            "price": 4000,
            "price_mode": "company_stack",
            "price_adjust": 0,
            "overhead_markup": False,
            "shipping_included": True,
            "pack_name": "A4ファイル型 備蓄BOX",
            "pack_cost": 280,
            "labor_cost": 150,
            "ship_cost": 400,
            "memo": "自社マスターの在庫あり防災系SKUから自動仮組したテスト案（自由に組み替え可）",
            "items": picked,
        })
    sets.append({
        "id": "REAL-BLANK-1",
        "name": "新規OEMセット（ゼロから組む）",
        "tags": ["在宅用"],
        "price": 3000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "不織布防災巾着袋",
        "pack_cost": 150,
        "labor_cost": 120,
        "ship_cost": 350,
        "memo": "下の全商品プルダウン／フリー検索から自社商品を自由に選んで構成してください",
        "items": [],
    })
    return sets


def build_dummy_oem_dataset(reason: str = "ダミーモード選択中") -> dict:
    return {
        "source": "dummy",
        "catalog": [dict(x) for x in DUMMY_CATALOG],
        "companies": [
            {**c, "special_prices": dict(c.get("special_prices", {}))}
            for c in DUMMY_COMPANIES
        ],
        "rank_price_map": {},
        "default_sets": [
            {**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]}
            for s in DEFAULT_PRESET_SETS
        ],
        "diagnostics": {
            "source": "dummy",
            "reason": reason,
            "order_r_path": "",
            "stock_loaded": False,
            "stock_sources": [],
            "sku_total": len(DUMMY_CATALOG),
            "core_oem_count": len(DUMMY_CATALOG),
            "company_count": len(DUMMY_COMPANIES),
            "loaded_at": datetime.now().strftime("%Y/%m/%d %H:%M:%S"),
        },
    }


def build_real_oem_dataset(
    search_dirs=None,
    custom_tags=None,
    force_dummy: bool = False,
    source_origin: str = "local",
    extra_diag: dict | None = None,
) -> dict:
    """
    実マスターがあれば読み取り専用でOEMデータセットを構築し、無ければ自動でダミーデータセットを返す。
    """
    if force_dummy:
        ds_d = build_dummy_oem_dataset("ユーザー切替（ダミーモード）")
        if extra_diag:
            ds_d["diagnostics"].update(extra_diag)
        return ds_d

    files = find_local_master_files(search_dirs=search_dirs)
    order_r_path = files.get("order_r")
    parsed = None
    fallback_note = ""
    if order_r_path and os.path.exists(order_r_path):
        try:
            parsed = load_order_r_for_oem(order_r_path)
        except (PermissionError, OSError) as exc:
            fallback_note = f"order_rロック中のため高速キャッシュ参照（{type(exc).__name__}）"
            parsed, pkl_used = _load_order_r_from_pickle_cache(files.get("search_dirs"), include_project_root=True)
            if parsed is not None:
                order_r_path = pkl_used
            else:
                ds_d = build_dummy_oem_dataset(
                    f"order_r（マスター）.xlsx が他アプリで開かれているため読込不可（{type(exc).__name__}）→ ダミーデータで起動"
                )
                if extra_diag:
                    ds_d["diagnostics"].update(extra_diag)
                return ds_d
    else:
        parsed, pkl_used = _load_order_r_from_pickle_cache(files.get("search_dirs"), include_project_root=(search_dirs is None))
        if parsed is not None:
            order_r_path = pkl_used
            fallback_note = "order_r高速キャッシュから起動"
        else:
            ds_d = build_dummy_oem_dataset("order_r（マスター）.xlsx が見つからないためダミーデータで起動")
            if extra_diag:
                ds_d["diagnostics"].update(extra_diag)
            return ds_d
    stock_map, stock_diag = load_free_stock_map(
        logi_aoyama=files.get("logi_aoyama"),
        logi_nagoya=files.get("logi_nagoya"),
        kakuho_path=files.get("kakuho"),
        b2b_cache_path=files.get("b2b_cache"),
    )

    all_skus = sorted(
        set(parsed["title_dict"].keys())
        | set(parsed["cost_dict"].keys())
        | set(parsed["default_min_map"].keys())
    )
    if not all_skus:
        return build_dummy_oem_dataset("order_r（マスター）.xlsx の商品行が空のためダミーデータで起動")

    catalog = []
    stock_loaded = bool(stock_diag.get("loaded"))
    for sk in all_skus:
        name = parsed["title_dict"].get(sk) or f"品番 {sk}"
        cost = int(parsed["cost_dict"].get(sk, 0) or 0)
        std_p = int(parsed["default_min_map"].get(sk, 0) or 0)
        if std_p <= 0:
            # 基準下代が未登録なら上代(定価)の6割を仮標準値にせず、0(単価未確定)として安全明示
            std_p = 0
        cat = classify_item_category(sk, name)
        has_exp, shelf_m = _estimate_shelf_life_months(name)
        tax_rate = 8 if cat == "food" else 10
        stock_val = int(stock_map.get(sk, 0)) if stock_loaded else None
        is_core = is_core_oem_candidate(sk, name, cat, custom_tags=custom_tags)
        jan_s = parsed["jan_dict"].get(sk, "")
        note_parts = []
        if jan_s:
            note_parts.append(f"JAN:{jan_s}")
        if cost <= 0:
            note_parts.append("⚠️ 原価未登録")
        if std_p <= 0:
            note_parts.append("⚠️ 単価未確定")
        catalog.append({
            "sku": sk,
            "name": name,
            "cat": cat,
            "cost": cost,
            "std_price": std_p,
            "list_price": int(parsed["std_price_dict"].get(sk, 0) or 0),
            "stock": stock_val,
            "has_expiry": has_exp,
            "shelf_life_months": shelf_m,
            "tax_rate": tax_rate,
            "jan": jan_s,
            "note": " / ".join(note_parts) if note_parts else "自社マスタ登録品",
            "is_core_oem": is_core,
            "cost_unconfirmed": (cost <= 0),
            "price_unconfirmed": (std_p <= 0),
        })

    # 防災・OEM主力→在庫あり→SKU昇順に整理
    catalog.sort(key=lambda x: (0 if x["is_core_oem"] else 1, 0 if (x["stock"] or 0) > 0 else 1, x["sku"]))

    # 得意先リスト構築（先頭に標準卸、続いて特値あり・ランク設定あり会社を優先配置）
    companies = [{
        "id": "STD",
        "name": "（標準卸・会社未指定）",
        "client_label": "（指定なし）",
        "rank": "標準（下限ロット単価）",
        "rank_key": "",
        "rate": 1.00,
        "memo": "order_r の標準ロット単価で計算",
        "special_prices": {},
    }]
    all_norm_comps = sorted(
        set(parsed["cust_display_names"].keys()),
        key=lambda nk: (
            -len(parsed["cust_special_prices"].get(nk, {})),
            0 if nk in parsed["cust_rank_map"] else 1,
            parsed["cust_display_names"].get(nk, nk),
        ),
    )
    for idx_c, nk in enumerate(all_norm_comps, 1):
        disp_nm = parsed["cust_display_names"].get(nk, nk)
        rk_lbl = parsed["cust_rank_map"].get(nk, "")
        sp_dict = parsed["cust_special_prices"].get(nk, {})
        rate = float(RANK_MULTIPLIERS.get(rk_lbl, 1.00))
        memo_bits = []
        if rk_lbl:
            memo_bits.append(f"加盟店ランク：{rk_lbl}")
        if sp_dict:
            memo_bits.append(f"個別特値 {len(sp_dict):,}品登録済")
        if not memo_bits:
            memo_bits.append("標準ロット単価ベース")
        companies.append({
            "id": f"REAL-C{idx_c:04d}",
            "name": disp_nm,
            "client_label": disp_nm,
            "rank": rk_lbl or ("特値登録あり" if sp_dict else "標準"),
            "rank_key": rk_lbl,
            "rate": rate,
            "memo": " ／ ".join(memo_bits),
            "special_prices": sp_dict,
        })

    core_cnt = sum(1 for x in catalog if x["is_core_oem"])
    origin_reason = (
        "Googleドライブから実マスターを読み込みました（読み取り専用・認証済）"
        if source_origin == "gdrive"
        else "会社PCローカルの実マスターを読み込みました（読み取り専用）"
    )
    if fallback_note:
        origin_reason = f"{origin_reason}（{fallback_note}）"
    diag_out = {
        "source": "real",
        "source_origin": source_origin,
        "reason": origin_reason,
        "order_r_path": order_r_path,
        "order_r_engine": parsed.get("engine", ""),
        "stock_loaded": stock_loaded,
        "stock_sources": stock_diag.get("sources", []),
        "sku_total": len(catalog),
        "core_oem_count": core_cnt,
        "company_count": len(companies),
        "rank_price_count": len(parsed["rank_price_map"]),
        "loaded_at": datetime.now().strftime("%Y/%m/%d %H:%M:%S"),
    }
    if extra_diag:
        diag_out.update(extra_diag)
    return {
        "source": "real",
        "catalog": catalog,
        "companies": companies,
        "rank_price_map": parsed["rank_price_map"],
        "default_sets": _build_initial_sets_for_real_catalog(catalog),
        "diagnostics": diag_out,
    }


# ==========================================================
# 7. 会社別単価・セット採算計算（既存プロトタイプ完全互換＋未確定ガード）
# ==========================================================
def get_company_unit_price(item_info: dict, company_obj: dict, rank_price_map: dict | None = None):
    """
    選択した会社の商品別販売単価と根拠ラベルを返す。
    優先順：① 部材自作／仮アイテム → ② 会社別特値 → ③ ランク価格シート → ④ 掛率/標準単価
    """
    if item_info.get("is_bom_built"):
        return int(item_info.get("std_price", 0) or 0), "部材自作"
    if item_info.get("is_temp"):
        return int(item_info.get("std_price", 0) or 0), "仮単価"

    sku = item_info["sku"]
    sp = company_obj.get("special_prices", {})
    if sku in sp:
        return int(sp[sku]), "特値"

    rk_key = company_obj.get("rank_key") or ""
    if rk_key and rank_price_map and (sku, rk_key) in rank_price_map:
        return int(rank_price_map[(sku, rk_key)]), f"ランク({rk_key})"

    std_p = int(item_info.get("std_price", 0) or 0)
    if std_p <= 0:
        return 0, "単価未確定"

    rate = float(company_obj.get("rate", 1.0))
    if abs(rate - 1.0) < 1e-6:
        return std_p, "標準"
    calc_p = int(round(std_p * rate / 10.0) * 10)
    lbl = rk_key if rk_key else f"{int(round(rate * 100))}%"
    return calc_p, lbl


def calc_set_metrics(
    set_obj: dict,
    company_obj: dict,
    catalog_map: dict,
    target_margin: int = 30,
    order_qty: int = 100,
    rank_price_map: dict | None = None,
) -> dict:
    items_detail = []
    goods_cost = 0
    goods_sell_total = 0
    food_cost = 0
    total_pcs = 0
    covered_cats = set()
    expiry_months_list = []
    max_buildable = None
    bottleneck_item = None
    shortages = []
    temp_item_names = []
    unconfirmed_items = []

    order_qty = max(1, int(order_qty or 1))

    for row in set_obj.get("items", []):
        sku = row["sku"]
        qty = max(1, int(row.get("qty", 1)))
        info = catalog_map.get(sku)
        if not info:
            continue
        cost_u = int(info.get("cost", 0) or 0)
        sub_cost = cost_u * qty
        unit_sell, price_basis = get_company_unit_price(info, company_obj, rank_price_map=rank_price_map)
        sub_sell = unit_sell * qty
        unit_profit = unit_sell - cost_u
        sub_profit = sub_sell - sub_cost

        if cost_u <= 0 or unit_sell <= 0:
            unconfirmed_items.append({
                "sku": sku,
                "name": info["name"],
                "cost_missing": (cost_u <= 0),
                "price_missing": (unit_sell <= 0),
            })

        goods_cost += sub_cost
        goods_sell_total += sub_sell
        if info.get("tax_rate") == 8:
            food_cost += sub_cost
        total_pcs += qty
        cat_k = info.get("cat", "other")
        if cat_k not in CAT_META:
            cat_k = "other"
        covered_cats.add(cat_k)
        if info.get("has_expiry") and info.get("shelf_life_months"):
            expiry_months_list.append((int(info["shelf_life_months"]), info["name"]))

        if info.get("stock") is None:
            temp_item_names.append(info["name"])
        else:
            st_qty = int(info["stock"])
            possible = st_qty // qty
            if max_buildable is None or possible < max_buildable:
                max_buildable = possible
                bottleneck_item = f"{info['name']}（残{st_qty:,}個）"
            need_total = qty * order_qty
            if need_total > st_qty:
                shortages.append({
                    "name": info["name"],
                    "need": need_total,
                    "stock": st_qty,
                    "short": need_total - st_qty,
                })

        sm = info.get("shelf_life_months")
        shelf_txt = (
            f"{int(sm) // 12}年" if (info.get("has_expiry") and sm and int(sm) % 12 == 0)
            else (f"{int(sm)}ヶ月" if (info.get("has_expiry") and sm) else "期限なし")
        )
        items_detail.append({
            **info,
            "cat": cat_k,
            "qty": qty,
            "sub_cost": sub_cost,
            "unit_sell": unit_sell,
            "price_basis": price_basis,
            "sub_sell": sub_sell,
            "unit_profit": unit_profit,
            "sub_profit": sub_profit,
            "cat_label": CAT_META[cat_k][0],
            "shelf_txt": shelf_txt,
        })

    pack_cost = int(set_obj.get("pack_cost", 0) or 0)
    labor_cost = int(set_obj.get("labor_cost", 0) or 0)
    raw_ship_cost = int(set_obj.get("ship_cost", 0) or 0)
    shipping_included = bool(set_obj.get("shipping_included", True))
    ship_cost = raw_ship_cost if shipping_included else 0
    overhead_cost = pack_cost + labor_cost + ship_cost
    total_cost = goods_cost + overhead_cost

    overhead_markup = bool(set_obj.get("overhead_markup", False))
    if overhead_markup and overhead_cost > 0:
        safe_mgn = min(max(float(target_margin), 0.0), 85.0) / 100.0
        overhead_sell = int(round((overhead_cost / (1.0 - safe_mgn)) / 10.0) * 10)
    else:
        overhead_sell = overhead_cost

    company_stacked_price = goods_sell_total + overhead_sell
    price_mode = set_obj.get("price_mode", "company_stack")
    price_adjust = int(set_obj.get("price_adjust", 0) or 0)

    if price_mode == "company_stack":
        price = max(0, company_stacked_price + price_adjust)
    else:
        price = int(set_obj.get("price", 0) or 0)

    diff_vs_company_stack = price - company_stacked_price
    profit = price - total_cost
    margin_pct = round(profit / price * 100.0, 1) if price > 0 else 0.0

    order_sales_total = price * order_qty
    order_profit_total = profit * order_qty

    if expiry_months_list:
        expiry_months_list.sort(key=lambda x: x[0])
        min_m, min_nm = expiry_months_list[0]
        min_shelf_txt = f"最短 {min_m // 12}年（{min_nm}）" if min_m % 12 == 0 else f"最短 {min_m}ヶ月（{min_nm}）"
        min_shelf_short = f"最短 {min_m // 12}年保存" if min_m % 12 == 0 else f"最短 {min_m}ヶ月"
    else:
        min_shelf_txt = "期限管理対象なし（長期雑貨のみ）"
        min_shelf_short = "期限対象なし"

    has_food = food_cost > 0
    food_ratio = (food_cost / goods_cost * 100.0) if goods_cost > 0 else 0.0
    if not has_food:
        tax_note = "標準税率 10%（雑貨のみ）"
    elif price <= 10000 and food_ratio >= 66.7:
        tax_note = f"軽減税率 8%対象目安（食品原価比率 {food_ratio:.0f}% ≧ 2/3）"
    else:
        tax_note = f"標準税率 10%目安（食品混在・食品原価比率 {food_ratio:.0f}% ＜ 2/3）"

    return {
        "items_detail": items_detail,
        "item_kinds": len(items_detail),
        "total_pcs": total_pcs,
        "goods_cost": goods_cost,
        "goods_sell_total": goods_sell_total,
        "pack_cost": pack_cost,
        "labor_cost": labor_cost,
        "ship_cost": ship_cost,
        "raw_ship_cost": raw_ship_cost,
        "shipping_included": shipping_included,
        "overhead_cost": overhead_cost,
        "overhead_sell": overhead_sell,
        "overhead_markup": overhead_markup,
        "total_cost": total_cost,
        "company_stacked_price": company_stacked_price,
        "diff_vs_company_stack": diff_vs_company_stack,
        "price": price,
        "profit": profit,
        "margin_pct": margin_pct,
        "order_qty": order_qty,
        "order_sales_total": order_sales_total,
        "order_profit_total": order_profit_total,
        "shortages": shortages,
        "temp_item_names": temp_item_names,
        "unconfirmed_items": unconfirmed_items,
        "has_stock_managed_items": (max_buildable is not None),
        "covered_cats": covered_cats,
        "min_shelf_txt": min_shelf_txt,
        "min_shelf_short": min_shelf_short,
        "max_buildable": 0 if max_buildable is None else max_buildable,
        "bottleneck_item": bottleneck_item or ("仮/自作アイテムのみ（別途手配）" if temp_item_names else "-"),
        "has_food": has_food,
        "tax_note": tax_note,
    }


# ==========================================================
# 8. ローカル安全JSON読み書き（定番セット・部材マスター保存用）
# ==========================================================
def get_oem_local_data_dir() -> str:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(root, "_oem_local_data")


def load_json_safe(path: str, default_val):
    if not path or not os.path.exists(path):
        return default_val
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return default_val


def save_json_safe(path: str, data) -> bool:
    try:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        tmp_path = f"{path}.tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, path)
        return True
    except Exception:
        return False


# ==========================================================
# 9. Google Drive 読み取り専用取得 ＆ クラウド必須パスワード安全ポリシー（案B）
# ==========================================================
OEM_DRIVE_READONLY_SCOPES = ["https://www.googleapis.com/auth/drive.readonly"]
OEM_B2B_CACHE_MAX_BYTES = 35 * 1024 * 1024  # 35MB超の巨大JSONはメモリ保護のためスキップ


def get_oem_gdrive_cache_dir() -> str:
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(root, "_oem_gdrive_cache")


def extract_drive_creds_from_mapping(secrets_like) -> tuple[dict | None, str]:
    """
    メインアプリ（app.py）と100%同一形式の Secrets から Google Drive 認証情報と folder_id を抽出する。
    対応キー：folder_id ＋ (gcp_service_account_json または gcp_service_account)
    """
    if secrets_like is None:
        return None, ""
    try:
        folder_id = str(secrets_like.get("folder_id", "") or "").strip()
        if not folder_id:
            return None, ""
        raw_json = secrets_like.get("gcp_service_account_json", "")
        if raw_json:
            if isinstance(raw_json, dict):
                return dict(raw_json), folder_id
            parsed = json.loads(str(raw_json), strict=False)
            if isinstance(parsed, dict):
                return parsed, folder_id
        if "gcp_service_account" in secrets_like:
            sa_obj = secrets_like["gcp_service_account"]
            if sa_obj:
                return dict(sa_obj), folder_id
    except Exception:
        return None, ""
    return None, ""


def extract_oem_password_from_mapping(secrets_like=None, env_like=None) -> str:
    """OEMパズル専用パスワード（OEM_APP_PASSWORD / oem_app_password）を抽出する"""
    env_map = env_like if env_like is not None else os.environ
    for k in ("OEM_APP_PASSWORD", "oem_app_password"):
        v = str(env_map.get(k, "") or "").strip()
        if v:
            return v
    if secrets_like is not None:
        for k in ("OEM_APP_PASSWORD", "oem_app_password"):
            try:
                v = str(secrets_like.get(k, "") or "").strip()
                if v:
                    return v
            except Exception:
                pass
    return ""


def verify_oem_password(input_pw: str, expected_pw: str) -> bool:
    if not expected_pw:
        return False
    return hmac.compare_digest(str(input_pw or "").strip(), str(expected_pw).strip())


def check_cloud_real_data_policy(
    has_local_order_r: bool,
    has_drive_creds: bool,
    configured_password: str,
) -> str:
    """
    実データ取得の安全ポリシーを判定する純粋関数。
    - "local_real": 会社PCローカルに order_r がある（ローカル直結）
    - "cloud_require_password": クラウドに Drive 認証＋OEM_APP_PASSWORD 両方あり → ログイン後に Drive 読取専用取得
    - "cloud_blocked_no_password": クラウドに Drive 認証はあるが OEM_APP_PASSWORD 未設定 → 情報漏洩防止のため実データ読込を完全ブロックしダミー起動
    - "dummy_only": ローカルも Drive 認証も無い → ダミーモード起動
    """
    if has_local_order_r:
        return "local_real"
    if not has_drive_creds:
        return "dummy_only"
    if not str(configured_password or "").strip():
        return "cloud_blocked_no_password"
    return "cloud_require_password"


def select_oem_drive_targets(drive_items: list[dict]) -> dict:
    """
    Google Drive フォルダ直下のファイル一覧から、OEMパズルに必要な最小5種のみを選定する純粋関数。
    ※sales_cache.parquet・売上CSV・価格改定原紙等の無関係・巨大ファイルは一切対象外。
    戻り値: {"order_r": item|None, "logi_aoyama": item|None, "logi_nagoya": item|None, "kakuho": item|None, "b2b_cache": item|None}
    """
    targets = {
        "order_r": None,
        "logi_aoyama": None,
        "logi_nagoya": None,
        "kakuho": None,
        "b2b_cache": None,
    }
    order_r_score = -1

    def _is_newer(cand: dict, cur: dict | None) -> bool:
        if cur is None:
            return True
        return str(cand.get("modifiedTime", "") or "") > str(cur.get("modifiedTime", "") or "")

    for it in (drive_items or []):
        if not isinstance(it, dict):
            continue
        mtype = str(it.get("mimeType", "") or "")
        if mtype == "application/vnd.google-apps.folder":
            continue
        fname = str(it.get("name", "") or "").strip()
        if not fname or fname.startswith("~$") or fname.startswith("."):
            continue
        fl = fname.lower()

        # 無関係・巨大ファイルは即除外
        if fl == "sales_cache.parquet" or fl.endswith(".parquet"):
            continue
        if "自動見積書原紙" in fname or fl.startswith("yayoi_"):
            continue

        is_gsheet = (mtype == "application/vnd.google-apps.spreadsheet")
        is_shortcut = (mtype == "application/vnd.google-apps.shortcut")
        sc_mime = str((it.get("shortcutDetails") or {}).get("targetMimeType", "") or "") if is_shortcut else ""
        eff_is_gsheet = is_gsheet or (sc_mime == "application/vnd.google-apps.spreadsheet")

        # 1) order_r（マスター）.xlsx（order_r + マスター を最優先、次点 order_r）
        if ("order_r" in fl) and (fl.endswith((".xlsx", ".xls", ".xlsm")) or eff_is_gsheet):
            sc = 2 if "マスター" in fname else 1
            if sc > order_r_score or (sc == order_r_score and _is_newer(it, targets["order_r"])):
                order_r_score = sc
                targets["order_r"] = it
            continue

        # 2) ロジザード在庫CSV（青山・名古屋）
        if "ロジザード在庫" in fname and fl.endswith(".csv"):
            if "青山" in fname and _is_newer(it, targets["logi_aoyama"]):
                targets["logi_aoyama"] = it
            elif "名古屋" in fname and _is_newer(it, targets["logi_nagoya"]):
                targets["logi_nagoya"] = it
            continue

        # 3) 在庫確保.xlsx
        if "在庫確保" in fname and (fl.endswith((".xlsx", ".xls")) or eff_is_gsheet):
            if _is_newer(it, targets["kakuho"]):
                targets["kakuho"] = it
            continue

        # 4) b2b_orders_cache.json
        if fl == "b2b_orders_cache.json":
            if _is_newer(it, targets["b2b_cache"]):
                targets["b2b_cache"] = it
            continue

    return targets


def sync_oem_files_from_gdrive(
    creds_info: dict,
    folder_id: str,
    cache_dir: str | None = None,
    force: bool = False,
    timeout_sec: int = 45,
) -> tuple[bool, str, dict]:
    """
    Google Drive API（drive.readonly スコープ限定）で、OEMパズルに必要な最大5ファイルのみを
    ローカル一時キャッシュへ安全同期する。既存のDriveファイルへは一切書き込まない。
    """
    target_dir = cache_dir or get_oem_gdrive_cache_dir()
    os.makedirs(target_dir, exist_ok=True)
    meta_path = os.path.join(target_dir, "_sync_meta.json")
    local_meta = load_json_safe(meta_path, {})
    if not isinstance(local_meta, dict):
        local_meta = {}

    diag = {
        "gdrive_synced": False,
        "gdrive_downloaded": [],
        "gdrive_reused": [],
        "gdrive_skipped": [],
        "gdrive_error": "",
    }
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseDownload

        creds = service_account.Credentials.from_service_account_info(
            creds_info, scopes=OEM_DRIVE_READONLY_SCOPES
        )
        try:
            import httplib2
            import google_auth_httplib2
            authed_http = google_auth_httplib2.AuthorizedHttp(creds, http=httplib2.Http(timeout=timeout_sec))
            service = build("drive", "v3", http=authed_http, cache_discovery=False)
        except Exception:
            service = build("drive", "v3", credentials=creds, cache_discovery=False)

        q = f"'{folder_id}' in parents and trashed = false"
        items = []
        page_tok = None
        while True:
            kwargs_q = dict(
                q=q,
                fields="nextPageToken, files(id, name, mimeType, modifiedTime, size, shortcutDetails)",
                pageSize=300,
                supportsAllDrives=True,
                includeItemsFromAllDrives=True,
            )
            if page_tok:
                kwargs_q["pageToken"] = page_tok
            resp = service.files().list(**kwargs_q).execute()
            items.extend(resp.get("files", []))
            page_tok = resp.get("nextPageToken")
            if not page_tok:
                break

        targets = select_oem_drive_targets(items)

        for role_key, it in targets.items():
            if not it:
                continue
            fid = it["id"]
            fname = str(it.get("name", "") or "").strip()
            mtype = str(it.get("mimeType", "") or "")
            mtime = str(it.get("modifiedTime", "") or "")
            fsize = int(it.get("size") or 0) if str(it.get("size") or "").isdigit() else 0

            # ショートカット解決
            if mtype == "application/vnd.google-apps.shortcut":
                sc = it.get("shortcutDetails") or {}
                tid = sc.get("targetId")
                if tid:
                    fid = tid
                    mtype = str(sc.get("targetMimeType", "") or mtype)
                    try:
                        t_meta = service.files().get(
                            fileId=fid,
                            fields="name, mimeType, modifiedTime, size",
                            supportsAllDrives=True,
                        ).execute()
                        mtime = str(t_meta.get("modifiedTime", mtime) or mtime)
                        mtype = str(t_meta.get("mimeType", mtype) or mtype)
                        if str(t_meta.get("size") or "").isdigit():
                            fsize = int(t_meta["size"])
                    except Exception:
                        pass

            if role_key == "b2b_cache" and fsize > OEM_B2B_CACHE_MAX_BYTES:
                diag["gdrive_skipped"].append(f"{fname}(サイズ上限超過:{fsize // (1024*1024)}MB)")
                continue

            is_gsheet = (mtype == "application/vnd.google-apps.spreadsheet")
            if is_gsheet and not fname.lower().endswith(".xlsx"):
                fname = f"{fname}.xlsx"
            if role_key == "order_r" and not fname.lower().endswith((".xlsx", ".xls", ".xlsm")):
                fname = f"{fname}.xlsx"

            # 同役割の古いキャッシュファイルがあれば掃除（最新日付CSVのみ保持）
            dst_path = os.path.join(target_dir, fname)
            prev_info = local_meta.get(role_key)
            if isinstance(prev_info, dict) and prev_info.get("name") and prev_info["name"] != fname:
                old_p = os.path.join(target_dir, prev_info["name"])
                if os.path.exists(old_p):
                    try:
                        os.remove(old_p)
                    except Exception:
                        pass

            if (
                (not force)
                and os.path.exists(dst_path)
                and isinstance(prev_info, dict)
                and prev_info.get("id") == fid
                and prev_info.get("mtime") == mtime
            ):
                diag["gdrive_reused"].append(fname)
                continue

            if is_gsheet:
                req = service.files().export_media(
                    fileId=fid,
                    mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            else:
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)

            tmp_p = f"{dst_path}.{os.getpid()}.{threading.get_ident()}.tmp"
            try:
                with open(tmp_p, "wb") as out_f:
                    downloader = MediaIoBaseDownload(out_f, req, chunksize=5 * 1024 * 1024)
                    done = False
                    while not done:
                        _, done = downloader.next_chunk()
                os.replace(tmp_p, dst_path)
            except Exception:
                if os.path.exists(tmp_p):
                    try:
                        os.remove(tmp_p)
                    except Exception:
                        pass
                raise

            if mtime:
                try:
                    s_iso = mtime[:-1] + "+00:00" if mtime.endswith("Z") else mtime
                    ts_m = datetime.fromisoformat(s_iso).timestamp()
                    os.utime(dst_path, (ts_m, ts_m))
                except Exception:
                    pass

            local_meta[role_key] = {"id": fid, "name": fname, "mtime": mtime}
            diag["gdrive_downloaded"].append(fname)

        save_json_safe(meta_path, local_meta)
        diag["gdrive_synced"] = True
        return True, target_dir, diag
    except Exception as ex:
        diag["gdrive_error"] = f"{type(ex).__name__}: {ex}"
        return False, target_dir, diag


# ==========================================================
# 10. 言葉入力（自然文解析）＆ A案・B案・C案 複製ヘルパー
# ==========================================================
_OEM_BUDGET_RE = re.compile(r"(?:予算|下代|売価|単価|目標価格|価格)\s*[:：]?\s*[¥￥]?\s*(\d{1,3}(?:,\d{3})+|\d{3,6})\s*円?")
_OEM_BARE_YEN_RE = re.compile(r"[¥￥]?\s*(\d{1,3}(?:,\d{3})+|\d{3,6})\s*円(?:くらい|ぐらい|前後|程度|以内|まで|セット|台|の)?")
_OEM_ORDER_QTY_RE = re.compile(r"(\d{1,3}(?:,\d{3})+|\d{1,6})\s*(?:セット|set|SET|組)")
_OEM_ITEM_QTY_TAIL_RE = re.compile(r"(?:[×xX\*]\s*|[\s\u3000]*)(\d{1,4})\s*(?:個|本|枚|袋|箱|点|冊|パック|組)?\s*$")
_OEM_NOISE_WORDS = (
    "お願い", "お願いします", "してください", "ください", "作って", "つくって", "組んで", "くんで",
    "入れて", "いれて", "追加", "見積", "見積もり", "見積り", "提案", "防災セット", "セット",
    "オリジナル", "oem", "OEM", "くらい", "ぐらい", "前後", "程度", "以内", "まで", "向け",
    "用", "で", "を", "に", "へ", "の", "から", "など", "とか", "です", "ます",
)


def _match_catalog_by_jp_keyword(phrase: str, catalog: list[dict], max_candidates: int = 8) -> list[dict]:
    """日本語キーワード（例：『トイレ』『LEDライト』『防寒ブランケット』）から自社カタログ候補を検索"""
    p_norm = unicodedata.normalize("NFKC", str(phrase or "")).strip()
    if not p_norm:
        return []
    # 末尾の数量表記（「2個」「×3」など）を除いた語句で検索
    p_core = re.sub(r"\s*(?:[×xX\*]\s*\d+|\d+\s*(?:個|本|枚|袋|箱|点|パック))\s*$", "", p_norm).strip()
    for nw in _OEM_NOISE_WORDS:
        if p_core == nw:
            return []
        if p_core.endswith(nw) and len(p_core) > len(nw) + 1:
            p_core = p_core[:-len(nw)].strip()
    p_core = re.sub(r"^[・･\-*●◆■□▶▷\s\u3000]+", "", p_core).strip()
    if len(p_core) < 2:
        return []

    tokens = [t.lower() for t in re.split(r"[\s\u3000]+", p_core) if len(t) >= 1]
    if not tokens:
        return []

    scored = []
    p_low = p_core.lower()
    for it in catalog:
        sku_s = str(it.get("sku", "") or "")
        nm_s = str(it.get("name", "") or "")
        note_s = str(it.get("note", "") or "")
        hay_nm = unicodedata.normalize("NFKC", f"{sku_s} {nm_s}").lower()
        hay_all = unicodedata.normalize("NFKC", f"{sku_s} {nm_s} {note_s}").lower()
        if all(t in hay_nm for t in tokens):
            sc = 100
            if p_low == sku_s.lower() or p_low == nm_s.lower():
                sc += 50
            elif p_low in nm_s.lower():
                sc += 25
        elif len(tokens) >= 1 and all(t in hay_all for t in tokens):
            sc = 60
        else:
            continue
        if it.get("is_core_oem"):
            sc += 15
        if (it.get("stock") or 0) > 0:
            sc += 10
        scored.append((-sc, len(nm_s), sku_s, it))

    scored.sort(key=lambda x: (x[0], x[1], x[2]))
    return [x[3] for x in scored[:max_candidates]]


def parse_oem_set_natural_text(
    raw_text: str,
    catalog: list[dict],
    companies: list[dict],
) -> dict:
    """
    ダッシュボード見積画面と同じ自然文解析（core.chat_datagen.parse_natural_order_or_price_text）に加え、
    個数なしの日本語キーワード（例：『3000円 トイレ、LEDライト、ブランケット』）でも
    会社名・予算・希望セット数・商品候補を一括抽出する純粋関数。
    """
    from core.chat_datagen import parse_natural_order_or_price_text

    txt = str(raw_text or "").strip()
    if not txt:
        return {
            "company_id": None,
            "company_name": "",
            "company_matches": [],
            "order_qty": None,
            "budget": None,
            "items": [],
            "variant_choices": [],
            "unresolved_lines": [],
        }

    norm_txt = unicodedata.normalize("NFKC", txt)
    budget = None
    m_b = _OEM_BUDGET_RE.search(norm_txt)
    if m_b:
        try:
            bv = int(m_b.group(1).replace(",", ""))
            if 100 <= bv <= 500000:
                budget = bv
        except Exception:
            pass
    if budget is None:
        m_yen = _OEM_BARE_YEN_RE.search(norm_txt)
        if m_yen:
            try:
                bv = int(m_yen.group(1).replace(",", ""))
                if 300 <= bv <= 500000:
                    budget = bv
            except Exception:
                pass

    order_qty = None
    m_oq = _OEM_ORDER_QTY_RE.search(norm_txt)
    if m_oq:
        try:
            qv = int(m_oq.group(1).replace(",", ""))
            if 1 <= qv <= 1000000:
                order_qty = qv
        except Exception:
            pass

    # 予算・希望セット数の記述を商品名誤認識から外すため前処理したコピーをパーサーへ渡す
    cleaned_for_parse = _OEM_BUDGET_RE.sub(" ", norm_txt)
    cleaned_for_parse = _OEM_BARE_YEN_RE.sub(" ", cleaned_for_parse)
    cleaned_for_parse = _OEM_ORDER_QTY_RE.sub(" ", cleaned_for_parse)

    all_skus = [it["sku"] for it in catalog if it.get("sku")]
    jan_master_dict = {it["sku"]: str(it.get("jan") or "") for it in catalog if it.get("jan")}
    jan_title_dict = {it["sku"]: str(it.get("name") or "") for it in catalog if it.get("name")}
    comp_name_to_id = {}
    comp_candidates = []
    for c in companies:
        if c.get("id") == "STD":
            continue
        nm = str(c.get("name") or "").strip()
        if nm and nm not in comp_name_to_id:
            comp_name_to_id[nm] = c["id"]
            comp_candidates.append(nm)

    parsed = parse_natural_order_or_price_text(
        cleaned_for_parse,
        all_skus=all_skus,
        company_candidates=comp_candidates,
        jan_master_dict=jan_master_dict,
        jan_title_dict=jan_title_dict,
        norm_comp_fn=_norm_comp_key,
        mode="quote",
    )

    matched_comp_name = str(parsed.get("company") or "").strip()
    matched_comp_id = comp_name_to_id.get(matched_comp_name)
    comp_matches = [
        {"id": comp_name_to_id[nm], "name": nm}
        for nm in (parsed.get("company_matches") or [])
        if nm in comp_name_to_id
    ]

    items_out = []
    seen_skus = {}
    for it in (parsed.get("items") or []):
        sk = it["sku"]
        q = max(1, int(it.get("qty") or 1))
        if sk in seen_skus:
            seen_skus[sk]["qty"] += q
        else:
            row = {"sku": sk, "qty": q}
            seen_skus[sk] = row
            items_out.append(row)

    variant_choices = list(parsed.get("variant_choices") or [])
    already_variant_bases = {str(vc.get("base_code", "")).lower() for vc in variant_choices}

    # 品番・数量付き解析で拾えなかった日本語キーワード（例：『トイレ、ライト、ブランケット』『ABO-3500、マット』）も救済検索！
    rem_text = cleaned_for_parse
    # 既に品番一致したSKUや会社名は除去して未マッチ語句だけ抽出
    for sk_done in seen_skus.keys():
        rem_text = re.sub(re.escape(sk_done), " ", rem_text, flags=re.IGNORECASE)
    for vc_done in variant_choices:
        bc_done = str(vc_done.get("base_code") or "").strip()
        if bc_done:
            rem_text = re.sub(re.escape(bc_done), " ", rem_text, flags=re.IGNORECASE)
    if matched_comp_name:
        rem_text = rem_text.replace(matched_comp_name, " ")
        short_c = re.sub(r"(?:株式会社|有限会社|合同会社|\(株\)|（株）|㈱|様|御中)", "", matched_comp_name).strip()
        if len(short_c) >= 2:
            rem_text = rem_text.replace(short_c, " ")
    for cm in comp_matches[:3]:
        short_c = re.sub(r"(?:株式会社|有限会社|合同会社|\(株\)|（株）|㈱|様|御中)", "", cm["name"]).strip()
        if len(short_c) >= 2:
            rem_text = rem_text.replace(short_c, " ")

    # 改行・読点・カンマ・中黒・「と」「＋」「/」およびスペースで分割
    chunks = [c.strip() for c in re.split(r"[\r\n、,，・＋+/／]+|(?<=[一-龥ぁ-んァ-ヶーa-zA-Z0-9])と(?=[一-龥ぁ-んァ-ヶーa-zA-Z0-9])", rem_text) if c.strip()]
    expanded_chunks = []
    for ch in chunks:
        if len(chunks) == 1 and re.search(r"[\s\u3000]+", ch):
            whole_hits = _match_catalog_by_jp_keyword(ch, catalog, max_candidates=8)
            if whole_hits:
                expanded_chunks.append(ch)
            else:
                expanded_chunks.extend([s.strip() for s in re.split(r"[\s\u3000]+", ch) if s.strip()])
        else:
            expanded_chunks.append(ch)

    for ch in expanded_chunks:
        qty_ch = 1
        m_q = _OEM_ITEM_QTY_TAIL_RE.search(ch)
        if m_q and re.search(r"(?:個|本|枚|袋|箱|点|冊|パック|組|[×xX\*])", ch[m_q.start():]):
            try:
                qty_ch = max(1, int(m_q.group(1)))
            except Exception:
                qty_ch = 1
        hits = _match_catalog_by_jp_keyword(ch, catalog, max_candidates=8)
        if len(hits) == 1:
            sk = hits[0]["sku"]
            if sk in seen_skus:
                seen_skus[sk]["qty"] += qty_ch
            else:
                row = {"sku": sk, "qty": qty_ch}
                seen_skus[sk] = row
                items_out.append(row)
        elif len(hits) >= 2:
            base_lbl = ch[:18]
            if base_lbl.lower() not in already_variant_bases:
                already_variant_bases.add(base_lbl.lower())
                variant_choices.append({
                    "base_code": base_lbl,
                    "candidates": [h["sku"] for h in hits],
                    "qty": qty_ch,
                    "price": None,
                    "raw_line": ch,
                })
        elif not matched_comp_id and not comp_matches and len(ch) >= 2:
            # 会社名の略称（例：『丸藤』『アスクル』等）でのフォールバック検出
            ch_norm = _norm_comp_key(re.sub(r"(?:様|御中|向け|宛|用)$", "", ch))
            if len(ch_norm) >= 2:
                c_hits = [
                    {"id": c["id"], "name": c["name"]}
                    for c in companies
                    if c.get("id") != "STD" and ch_norm in _norm_comp_key(c.get("name", ""))
                ]
                if len(c_hits) == 1:
                    matched_comp_id = c_hits[0]["id"]
                    matched_comp_name = c_hits[0]["name"]
                elif 2 <= len(c_hits) <= 12:
                    comp_matches = c_hits

    unresolved_final = []
    if not items_out and not variant_choices:
        for u_line in (parsed.get("unresolved_lines") or []):
            u_clean = str(u_line or "").strip()
            if not u_clean or len(u_clean) <= 1:
                continue
            if matched_comp_name and _norm_comp_key(u_clean) in _norm_comp_key(matched_comp_name):
                continue
            unresolved_final.append(u_clean)

    return {
        "company_id": matched_comp_id,
        "company_name": matched_comp_name,
        "company_matches": comp_matches,
        "order_qty": order_qty,
        "budget": budget,
        "items": items_out,
        "variant_choices": variant_choices,
        "unresolved_lines": unresolved_final,
    }


def _next_plan_letter(existing_names: list[str]) -> str:
    letters = "ABCDEFGHIJKLMN"
    used = set()
    for nm in existing_names:
        m = re.match(r"^\s*([A-Z])案", str(nm or ""))
        if m:
            used.add(m.group(1))
    for ch in letters:
        if ch not in used:
            return ch
    return f"{len(existing_names) + 1}"


def make_duplicated_set_plan(src_set: dict, existing_sets: list[dict], custom_name: str = "") -> dict:
    """既存セットを複製してA案/B案/C案の新しい比較案オブジェクトを生成する純粋関数"""
    existing_ids = {s.get("id") for s in existing_sets}
    seq = len(existing_sets) + 1
    while f"SET-PLAN-{seq}" in existing_ids:
        seq += 1
    letter = _next_plan_letter([s.get("name", "") for s in existing_sets])
    base_nm = re.sub(r"^\s*[A-Z0-9]+案[：:\s]*", "", str(src_set.get("name") or "OEMセット")).strip()
    new_nm = custom_name.strip() if custom_name and custom_name.strip() else f"{letter}案：{base_nm}"
    return {
        **src_set,
        "id": f"SET-PLAN-{seq}",
        "name": new_nm,
        "tags": list(src_set.get("tags", ["在宅用"])),
        "items": [dict(x) for x in src_set.get("items", [])],
        "memo": f"{src_set.get('name', '')} をベースに作成した比較案",
    }


def apply_set_comparison_qty_edits(
    sets_list: list[dict],
    col_to_plan_id: dict[str, str],
    edited_rows: list[dict],
) -> bool:
    """
    見比べ画面の差分比較テーブル（st.data_editor）での個数変更を各セットへ反映する純粋関数。
    - 0 に変更 → その案から該当SKUを削除
    - 1以上に変更 → 既存SKUの個数を更新（未収録なら新規追加）
    変更が1件でもあれば True を返す。
    """
    sets_by_id = {s["id"]: s for s in sets_list}
    changed = False
    for row in edited_rows:
        sk = str(row.get("品番") or "").strip()
        if not sk:
            continue
        for col_name, pid in col_to_plan_id.items():
            target_set = sets_by_id.get(pid)
            if target_set is None:
                continue
            raw_v = row.get(col_name, 0)
            try:
                new_q = max(0, int(round(float(raw_v)))) if (raw_v is not None and not (isinstance(raw_v, float) and math.isnan(raw_v))) else 0
            except Exception:
                new_q = 0
            cur_items = target_set.get("items", [])
            cur_q = sum(int(x.get("qty", 0)) for x in cur_items if x.get("sku") == sk)
            if new_q == cur_q:
                continue
            changed = True
            # 対象SKUの既存行を更新または削除
            found = False
            next_items = []
            for it in cur_items:
                if it.get("sku") == sk:
                    if new_q > 0 and not found:
                        next_items.append({**it, "qty": new_q})
                        found = True
                    # new_q == 0 や重複行は落とす
                else:
                    next_items.append(it)
            if new_q > 0 and not found:
                next_items.append({"sku": sk, "qty": new_q})
            target_set["items"] = next_items
    return changed


# ==========================================================
# 11. 高速価格キャッシュ ＆ Read-Merge-Write 楽観ロック rev 保存（10名同時利用対策）
# ==========================================================
def build_company_price_cache(
    catalog: list[dict],
    company_obj: dict,
    rank_price_map: dict | None = None,
) -> tuple[dict, dict]:
    """
    1,600+品番の会社別単価と検索用小文字テキストを事前キャッシュする純粋関数。
    左棚のフィルタ・表示リラン時の計算負荷を O(1) ルックアップへ落とし体感3〜5倍速を実現する。
    """
    price_cache = {}
    search_index = {}
    for it in catalog:
        sk = it["sku"]
        price_cache[sk] = get_company_unit_price(it, company_obj, rank_price_map=rank_price_map)
        hay = unicodedata.normalize(
            "NFKC",
            f"{sk} {it.get('name', '')} {it.get('jan', '')} {it.get('note', '')}",
        ).lower()
        search_index[sk] = hay
    return price_cache, search_index


def save_record_with_rev_lock(
    json_path: str,
    updated_rec: dict,
    *,
    id_key: str = "id",
    backup_dir: str | None = None,
    keep_backups: int = 10,
) -> tuple[bool, str, list[dict]]:
    """
    単一JSONに対する 3段競合ガード保存：
      1) 保存直前の Read-Merge-Write（別IDレコードを絶対に消さない）
      2) 各レコードの楽観ロック rev チェック（ディスク側の rev が進んでいれば上書き停止し 'conflict' を返す）
      3) 上書き前に _backup/ へ世代スナップショットを退避（最新 keep_backups 世代保持）
    Returns: (ok, status_code['saved'|'conflict'|'error'], merged_records)
    """
    rec_id = updated_rec.get(id_key)
    if not rec_id:
        return False, "error", []
    disk_list = load_json_safe(json_path, [])
    if not isinstance(disk_list, list):
        disk_list = []

    client_rev = int(updated_rec.get("rev", 0) or 0)
    found_idx = None
    disk_rev = 0
    for idx, r in enumerate(disk_list):
        if isinstance(r, dict) and r.get(id_key) == rec_id:
            found_idx = idx
            disk_rev = int(r.get("rev", 0) or 0)
            break

    if found_idx is not None and disk_rev > client_rev:
        return False, "conflict", disk_list

    # 更新前バックアップ（ファイルが存在する場合）
    if os.path.exists(json_path):
        bk_root = backup_dir or os.path.join(os.path.dirname(os.path.abspath(json_path)), "_backup")
        try:
            os.makedirs(bk_root, exist_ok=True)
            stem = os.path.splitext(os.path.basename(json_path))[0]
            bk_file = os.path.join(bk_root, f"{stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json")
            with open(json_path, "r", encoding="utf-8") as fr, open(bk_file, "w", encoding="utf-8") as fw:
                fw.write(fr.read())
            old_bks = sorted(glob.glob(os.path.join(bk_root, f"{stem}_*.json")))
            for ob in old_bks[:-max(1, int(keep_backups))]:
                try:
                    os.remove(ob)
                except Exception:
                    pass
        except Exception:
            pass

    next_rec = dict(updated_rec)
    next_rec["rev"] = disk_rev + 1
    next_rec["updated_at"] = datetime.now().strftime("%Y/%m/%d %H:%M")

    merged = list(disk_list)
    if found_idx is not None:
        merged[found_idx] = next_rec
    else:
        merged.insert(0, next_rec)

    ok = save_json_safe(json_path, merged)
    return (True, "saved", merged) if ok else (False, "error", disk_list)
