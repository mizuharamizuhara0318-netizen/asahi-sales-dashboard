# -*- coding: utf-8 -*-
"""
OEM防災セットパズル：スタイリッシュ2ペイン版 ダミーUIモック（100%ダミーデータ専用）
- 本番 app.py / oem_puzzle_app.py とは完全独立。実データ・認証情報は一切読み込みません。
- 爆速＆SaaS洗練UIの検証ポイント：
  1. 白ヘッダー＋最上端3pxトップライン＋単色 :material/...: アイコン統一（絵文字は防災5アイコンのみ）
  2. 1枚の白い横長KPIバー（4区画＋目標粗利プログレスバー）＋ 左右2ペインを1つの @st.fragment で部分リラン化
  3. 左ペイン：st.form ＋ st.data_editor で複数品チェック＆個数入力中はリランゼロ → 1クリック一括追加
  4. 右ペイン：カート st.data_editor で数量0=自動削除の即編集 ／ 価格・包材・送料は st.popover へスマート収納
  5. 松竹梅の見比べは @st.dialog(width="large") モーダルで起動（お客様モード＝原価非表示／社内＝直接編集対応）

起動方法:
  python -m streamlit run tests/oem_stylish_ui_mock.py --server.port 8503
"""
from datetime import datetime
import hashlib
import html as _html
import io
import json
import os
import re
import shutil
import tempfile
import unicodedata
import zipfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

from core.oem_data_loader import (
    build_dummy_oem_dataset,
    build_real_oem_dataset,
    check_cloud_real_data_policy,
    extract_drive_creds_from_mapping,
    extract_oem_password_from_mapping,
    find_local_master_files,
    get_oem_local_data_dir,
    load_json_safe,
    sync_oem_files_from_gdrive,
    verify_oem_password,
)

_RANK_PRICE_MAP: dict = {}
_OEM_DATA_SOURCE: str = "dummy"
_OEM_DIAG_INFO: dict = {}



# ==========================================================
# 1. 100% ダミーデータ（主力防災・防犯15品 ＋ 仮食料3品 ＋ 一般OEM2品 ＝ 20品）
# ==========================================================
CATEGORIES = [
    ("light", "💡 明かり", "#fef3c7", "#92400e", "#fcd34d"),
    ("hygiene", "🚽 衛生", "#e0f2fe", "#075985", "#7dd3fc"),
    ("warmth", "🛏️ 防寒", "#f3e8ff", "#6b21a8", "#d8b4fe"),
    ("security", "🚨 防犯", "#fee2e2", "#991b1b", "#fca5a5"),
    ("food", "🍙 食料", "#dcfce7", "#166534", "#86efac"),
    ("other", "📦 その他", "#f1f5f9", "#334155", "#cbd5e1"),
]
CAT_META = {k: (lbl, bg, tx, bd) for k, lbl, bg, tx, bd in CATEGORIES}

DUMMY_CATALOG = [
    {"sku": "DMY-LT01", "name": "スリムLEDペンライト（電池付）", "cat": "light", "cost": 260, "std_price": 480, "stock": 620, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "胸ポケット収納・防滴仕様"},
    {"sku": "DMY-LT02", "name": "高輝度アルミLED懐中電灯", "cat": "light", "cost": 520, "std_price": 950, "stock": 340, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "200ルーメン・ズーム機能付"},
    {"sku": "DMY-LT03", "name": "ソーラー＆手回し充電ランタン", "cat": "light", "cost": 980, "std_price": 1750, "stock": 140, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "スマホ充電対応・停電の主役"},
    {"sku": "DMY-LT04", "name": "両手が空くLEDヘッドライト", "cat": "light", "cost": 430, "std_price": 780, "stock": 210, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "夜間避難・作業に最適"},
    {"sku": "DMY-HY01", "name": "非常用簡易トイレ（10回分）", "cat": "hygiene", "cost": 420, "std_price": 750, "stock": 850, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "is_core": True, "note": "凝固剤10年保存・防臭袋付"},
    {"sku": "DMY-HY02", "name": "非常用簡易トイレ（30回分）", "cat": "hygiene", "cost": 1050, "std_price": 1850, "stock": 290, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "is_core": True, "note": "家族3日分・凝固剤10年保存"},
    {"sku": "DMY-HY03", "name": "超大判ウェットボディシート（20枚）", "cat": "hygiene", "cost": 180, "std_price": 340, "stock": 540, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 10, "is_core": True, "note": "断水時の入浴代わり・5年保存"},
    {"sku": "DMY-HY04", "name": "携帯マスク＆口腔ケアシート", "cat": "hygiene", "cost": 150, "std_price": 290, "stock": 700, "has_expiry": True, "shelf_life_months": 36, "tax_rate": 10, "is_core": True, "note": "避難所の感染症・乾燥対策"},
    {"sku": "DMY-HY05", "name": "高機能防臭処理袋（30枚・多層フィルム）", "cat": "hygiene", "cost": 360, "std_price": 680, "stock": 520, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "7層防臭構造・臭気透過試験済"},
    {"sku": "DMY-WM01", "name": "静音アルミ防寒ブランケット", "cat": "warmth", "cost": 190, "std_price": 360, "stock": 920, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "カサカサ音軽減・体温保持"},
    {"sku": "DMY-WM02", "name": "コンパクト防災エアマット", "cat": "warmth", "cost": 680, "std_price": 1200, "stock": 180, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "避難所の硬い床・底冷え対策（耐荷重120kg）"},
    {"sku": "DMY-WM05", "name": "高耐久エアマット（耐荷重200kg・防炎）", "cat": "warmth", "cost": 920, "std_price": 1650, "stock": 240, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "入札対応モデル・耐荷重200kg・防炎静音仕様"},
    {"sku": "DMY-WM03", "name": "携帯エアー枕＆アイマスク耳栓", "cat": "warmth", "cost": 220, "std_price": 420, "stock": 410, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "避難所・車中泊の睡眠改善"},
    {"sku": "DMY-WM04", "name": "目隠し兼用フード付ポンチョ", "cat": "warmth", "cost": 240, "std_price": 450, "stock": 480, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "着替え・トイレ時の目隠しにも"},
    {"sku": "DMY-SC01", "name": "大音量90dB 防犯ブザー（LED付）", "cat": "security", "cost": 310, "std_price": 580, "stock": 430, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "女性・避難時の防犯＆救助要請"},
    {"sku": "DMY-SC02", "name": "高音防災ホイッスル（ID付）", "cat": "security", "cost": 110, "std_price": 220, "stock": 1200, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": True, "note": "軽い息で遠くまで届く救助笛"},
    {"sku": "DMY-SC03", "name": "長期保存アルカリ乾電池（単3×4）", "cat": "security", "cost": 160, "std_price": 300, "stock": 960, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "is_core": True, "note": "10年保存・ライト用予備電源"},
    {"sku": "DMY-FD01", "name": "5年保存水 500ml（2本セット）", "cat": "food", "cost": 190, "std_price": 350, "stock": 500, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "is_core": True, "note": "軟水・5年長期保存（食品8%）"},
    {"sku": "DMY-FD02", "name": "5年保存 アルファ米（五目）", "cat": "food", "cost": 240, "std_price": 440, "stock": 380, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "is_core": True, "note": "水でも戻せるスプーン付（食品8%）"},
    {"sku": "DMY-FD03", "name": "5年保存 えいようかん（5本入）", "cat": "food", "cost": 310, "std_price": 560, "stock": 320, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "is_core": True, "note": "水なしで食べられる補給食（食品8%）"},
    {"sku": "DMY-OT01", "name": "防刃・滑り止め付レスキュー軍手", "cat": "security", "cost": 140, "std_price": 260, "stock": 760, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": False, "note": "ガラス片・瓦礫片付け用（検索対象）"},
    {"sku": "DMY-OT02", "name": "給水バッグ 5L（自立マチ付）", "cat": "hygiene", "cost": 170, "std_price": 320, "stock": 640, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "is_core": False, "note": "給水車からの運搬用（検索対象）"},
]

DUMMY_COMPANIES = [
    {"id": "STD", "name": "標準卸（未指定）", "client_label": "ご提案先を指定なし", "rank_code": "標準", "rank": "標準（100%）", "rate": 1.00, "special_prices": {}},
    {"id": "COMP-A", "name": "ダミー物産株式会社", "client_label": "ダミー物産株式会社", "rank_code": "Aランク", "rank": "Aランク（90%）＋特値4品", "rate": 0.90, "special_prices": {"DMY-LT02": 800, "DMY-HY01": 620, "DMY-WM02": 1020, "DMY-FD01": 300}},
    {"id": "COMP-B", "name": "モック商事株式会社", "client_label": "モック商事株式会社", "rank_code": "Bランク", "rank": "Bランク（95%）＋特値3品", "rate": 0.95, "special_prices": {"DMY-LT01": 420, "DMY-WM01": 310, "DMY-SC02": 190}},
    {"id": "COMP-C", "name": "サンプル防災サービス株式会社", "client_label": "サンプル防災サービス株式会社", "rank_code": "Sランク", "rank": "Sランク（82%）＋特値6品", "rate": 0.82, "special_prices": {"DMY-LT02": 720, "DMY-HY01": 580, "DMY-WM01": 270, "DMY-WM02": 950, "DMY-FD01": 270, "DMY-FD02": 340}},
    {"id": "COMP-D", "name": "テスト法人外商株式会社", "client_label": "テスト法人外商株式会社", "rank_code": "外商ランク", "rank": "外商ランク（108%）＋特値2品", "rate": 1.08, "special_prices": {"DMY-SC01": 680, "DMY-LT03": 1980}},
]
COMPANY_MAP = {c["id"]: c for c in DUMMY_COMPANIES}

PACKAGING_PRESETS = [
    ("不織布防災巾着袋", 150),
    ("A4ファイル型 備蓄BOX", 280),
    ("撥水防災リュック", 580),
    ("車載用ハードケース", 450),
]

# 包材マスタの保管サイズ・ケース入数（全商品3辺計測をせず包材基準で95%カバー）
PACKAGING_SPEC_MAP = {
    "不織布防災巾着袋": {"dims": "W220×D80×H300mm", "case_qty": 20, "copy_box_ratio": 0.9, "cab_per_case": 0.06},
    "A4ファイル型 備蓄BOX": {"dims": "W240×D75×H315mm（A4縦）", "case_qty": 10, "copy_box_ratio": 1.0, "cab_per_case": 0.08},
    "撥水防災リュック": {"dims": "W320×D150×H450mm", "case_qty": 8, "copy_box_ratio": 1.6, "cab_per_case": 0.14},
    "車載用ハードケース": {"dims": "W300×D180×H220mm", "case_qty": 6, "copy_box_ratio": 1.4, "cab_per_case": 0.12},
}

PURPOSE_OPTIONS = [
    "従業員の帰宅困難対策（オフィス備蓄）",
    "顧客配布・周年記念ノベルティ",
    "社用車・営業車への車載備蓄",
    "自治体・施設・マンション向け備蓄",
    "その他・オリジナルOEM企画",
]

STATUS_OPTIONS = ["作成中", "提案済", "成約", "見送り"]
STATUS_STYLE = {
    "作成中": ("#f1f5f9", "#334155", "#cbd5e1"),
    "提案済": ("#eff6ff", "#1d4ed8", "#bfdbfe"),
    "成約": ("#ecfdf5", "#065f46", "#6ee7b7"),
    "見送り": ("#fef2f2", "#b91c1c", "#fecaca"),
}

DEFAULT_PROPOSAL_META = {
    "channel": "direct",  # "direct"（法人直販：ご提供単価） | "wholesale"（卸・代理店：ご提供下代＋参考上代）
    "proposal_type": "normal",  # "normal"（通常法人） | "tender"（入札・仕様指定）
    "status": "作成中",
    "contact_name": "総務部 ご担当者様",
    "purpose": "従業員の帰宅困難対策（オフィス備蓄）",
    "delivery_due": "ご発注後 約2〜3週間",
    "budget_cap": "1名あたり税込5,000円以内",
    "hearing_memo": "デスク引き出し・共有書庫へ保管予定。まずA/B/Cの3案で社内稟議へかけたい。",
    "req_memo": "",
    "valid_days": 30,
    "show_volume_tiers": False,
    "allow_branding": True,
    "allow_sample": True,
    "delivery_note": "原則1箇所一括納品（北海道・沖縄・離島・複数拠点分納は別途御見積）",
    "payment_terms": "貴社規定条件に準ずる（初回お取引時は別途ご相談）",
}

# ==========================================================
# 1-B. 仕様・試験データ辞書（主力3カテゴリ特化：防災トイレ・防臭袋・エアマット）
# ==========================================================
SPEC_CATEGORIES = [
    ("toilet", "防災トイレ"),
    ("odor_bag", "防臭袋"),
    ("air_mat", "エアマット"),
]
SPEC_CAT_LABEL = {k: v for k, v in SPEC_CATEGORIES}

SPEC_FIELD_DEFS = {
    "toilet": [
        ("shelf_years", "保存年数（10年/15年）"),
        ("antibacterial", "抗菌試験"),
        ("deodorant", "消臭試験"),
        ("absorption", "凝固時間・吸水量"),
        ("bag_shield", "汚物袋の遮光・厚み"),
    ],
    "odor_bag": [
        ("odor_test", "臭気透過試験"),
        ("material_layer", "素材構造（多層フィルム）"),
        ("bag_size", "サイズ・容量"),
        ("temp_range", "耐熱・耐冷温度"),
    ],
    "air_mat": [
        ("load_kg", "耐荷重（kg）"),
        ("size_thick", "膨張後サイズ・厚み"),
        ("inflate_way", "空気入れ方式"),
        ("flame_insul", "防炎・断熱性能"),
        ("quietness", "静音性"),
    ],
}
SPEC_FIELD_LABEL = {fk: fl for fields in SPEC_FIELD_DEFS.values() for fk, fl in fields}

SPEC_JUDGES = ["◎", "△", "✕", "？"]
SPEC_JUDGE_STYLE = {
    "◎": ("対応", "#ecfdf5", "#065f46", "#6ee7b7"),
    "△": ("条件付", "#fffbeb", "#b45309", "#fcd34d"),
    "✕": ("非対応", "#fef2f2", "#b91c1c", "#fecaca"),
    "？": ("未確認", "#f1f5f9", "#475569", "#cbd5e1"),
}

# 左棚カテゴリ選択時の1タップ要件絞り込みチップ定義
SHELF_REQ_CHIPS = {
    "hygiene": [
        ("antibacterial", "抗菌試験◎"),
        ("deodorant", "消臭試験◎"),
        ("odor_test", "臭気透過試験◎"),
        ("shelf_years", "10年保存◎"),
    ],
    "warmth": [
        ("load_kg", "耐荷重150kg以上◎"),
        ("flame_insul", "防炎・断熱◎"),
        ("quietness", "静音性◎"),
    ],
}

DEFAULT_SPEC_EVIDENCE = [
    # --- 防災トイレ（DMY-HY01：10回分）---
    {"id": "EV-01", "sku": "DMY-HY01", "product_name": "非常用簡易トイレ（10回分）", "spec_cat": "toilet", "field_key": "shelf_years", "field_label": "保存年数（10年/15年）", "judge": "◎", "value": "10年保存（アルミ包材・加速劣化試験済）", "pdf_url": "https://drive.google.com/file/d/dummy-hy01-shelf10/view", "drive_file_id": "MOCK-DRV-HY01-SH", "file_name": "DMY-HY01_保存年数_20250601.pdf", "test_date": "2025-06", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-10", "updated_by": "品質管理・山田"},
    {"id": "EV-02", "sku": "DMY-HY01", "product_name": "非常用簡易トイレ（10回分）", "spec_cat": "toilet", "field_key": "antibacterial", "field_label": "抗菌試験", "judge": "◎", "value": "JIS Z 2801準拠 抗菌活性値4.2（大腸菌・黄色ブドウ球菌99.9%抑制／ボーケン）", "pdf_url": "https://drive.google.com/file/d/dummy-hy01-antibac/view", "drive_file_id": "MOCK-DRV-HY01-AB", "file_name": "DMY-HY01_抗菌試験_20250410.pdf", "test_date": "2025-04", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-10", "updated_by": "品質管理・山田"},
    {"id": "EV-03", "sku": "DMY-HY01", "product_name": "非常用簡易トイレ（10回分）", "spec_cat": "toilet", "field_key": "deodorant", "field_label": "消臭試験", "judge": "◎", "value": "アンモニア98.5%減少・硫化水素94%減少（検知管法／日本食品分析センター）", "pdf_url": "https://drive.google.com/file/d/dummy-hy01-deod/view", "drive_file_id": "MOCK-DRV-HY01-DO", "file_name": "DMY-HY01_消臭試験_20220518.pdf", "test_date": "2022-05", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-10", "updated_by": "品質管理・山田"},
    {"id": "EV-04", "sku": "DMY-HY01", "product_name": "非常用簡易トイレ（10回分）", "spec_cat": "toilet", "field_key": "absorption", "field_label": "凝固時間・吸水量", "judge": "◎", "value": "500mlを約30秒で完全凝固（最大吸水量600ml）", "pdf_url": "https://drive.google.com/file/d/dummy-hy01-absorb/view", "drive_file_id": "MOCK-DRV-HY01-AS", "file_name": "DMY-HY01_凝固吸水量_20250312.pdf", "test_date": "2025-03", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-10", "updated_by": "品質管理・山田"},
    {"id": "EV-05", "sku": "DMY-HY01", "product_name": "非常用簡易トイレ（10回分）", "spec_cat": "toilet", "field_key": "bag_shield", "field_label": "汚物袋の遮光・厚み", "judge": "◎", "value": "黒色遮光ポリ袋 0.04mm厚（透け防止仕様）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2025-03", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-10", "updated_by": "品質管理・山田"},
    # --- 防災トイレ（DMY-HY02：30回分 ※抗菌試験を意図的に「？未確認」にして社内確認文テスト可能に）---
    {"id": "EV-06", "sku": "DMY-HY02", "product_name": "非常用簡易トイレ（30回分）", "spec_cat": "toilet", "field_key": "shelf_years", "field_label": "保存年数（10年/15年）", "judge": "◎", "value": "10年保存（アルミ蒸着袋）", "pdf_url": "https://drive.google.com/file/d/dummy-hy02-shelf10/view", "drive_file_id": "MOCK-DRV-HY02-SH", "file_name": "DMY-HY02_保存年数_20250120.pdf", "test_date": "2025-01", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-12", "updated_by": "商品企画・佐藤"},
    {"id": "EV-07", "sku": "DMY-HY02", "product_name": "非常用簡易トイレ（30回分）", "spec_cat": "toilet", "field_key": "antibacterial", "field_label": "抗菌試験", "judge": "？", "value": "仕入先へ最新JIS試験成績書の有無を確認中", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "", "external_share_ok": True, "needs_recheck": False, "alt_sku": "抗菌試験書急ぎなら DMY-HY01（10回分）×3個構成で代替可", "updated_at": "2026-12-18", "updated_by": "未確認"},
    {"id": "EV-08", "sku": "DMY-HY02", "product_name": "非常用簡易トイレ（30回分）", "spec_cat": "toilet", "field_key": "deodorant", "field_label": "消臭試験", "judge": "◎", "value": "アンモニア96.0%減少（第三者試験済）", "pdf_url": "https://drive.google.com/file/d/dummy-hy02-deod/view", "drive_file_id": "MOCK-DRV-HY02-DO", "file_name": "DMY-HY02_消臭試験_20241105.pdf", "test_date": "2024-11", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-12", "updated_by": "商品企画・佐藤"},
    {"id": "EV-09", "sku": "DMY-HY02", "product_name": "非常用簡易トイレ（30回分）", "spec_cat": "toilet", "field_key": "absorption", "field_label": "凝固時間・吸水量", "judge": "△", "value": "450mlを約45秒で凝固（500ml仕様指定時は要確認）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2024-11", "external_share_ok": True, "needs_recheck": False, "alt_sku": "500ml指定時は DMY-HY01（最大600ml）を提案", "updated_at": "2026-12-12", "updated_by": "商品企画・佐藤"},
    # --- 防臭袋（DMY-HY05 ※素材構造書を「社内確認専用（工場名あり）」にしてZIP自動除外テスト可能に）---
    {"id": "EV-10", "sku": "DMY-HY05", "product_name": "高機能防臭処理袋（30枚・多層フィルム）", "spec_cat": "odor_bag", "field_key": "odor_test", "field_label": "臭気透過試験", "judge": "◎", "value": "アンモニア・メチルメルカプタン24時間後 透過率0.1%未満（カケンテストセンター）", "pdf_url": "https://drive.google.com/file/d/dummy-hy05-odor/view", "drive_file_id": "MOCK-DRV-HY05-OD", "file_name": "DMY-HY05_臭気透過試験_20250815.pdf", "test_date": "2025-08", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-15", "updated_by": "品質管理・山田"},
    {"id": "EV-11", "sku": "DMY-HY05", "product_name": "高機能防臭処理袋（30枚・多層フィルム）", "spec_cat": "odor_bag", "field_key": "material_layer", "field_label": "素材構造（多層フィルム）", "judge": "◎", "value": "EVOHバリア層含む7層共押出フィルム（厚み0.045mm・工場名記載原本）", "pdf_url": "https://drive.google.com/file/d/dummy-hy05-spec/view", "drive_file_id": "MOCK-DRV-HY05-SP", "file_name": "DMY-HY05_素材構造書_工場名入_20250815.pdf", "test_date": "2025-08", "external_share_ok": False, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-15", "updated_by": "品質管理・山田"},
    {"id": "EV-12", "sku": "DMY-HY05", "product_name": "高機能防臭処理袋（30枚・多層フィルム）", "spec_cat": "odor_bag", "field_key": "bag_size", "field_label": "サイズ・容量", "judge": "◎", "value": "幅230×長さ380mm（マチ付・Mサイズ）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2025-08", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-15", "updated_by": "品質管理・山田"},
    {"id": "EV-13", "sku": "DMY-HY05", "product_name": "高機能防臭処理袋（30枚・多層フィルム）", "spec_cat": "odor_bag", "field_key": "temp_range", "field_label": "耐熱・耐冷温度", "judge": "？", "value": "耐冷-30℃表記あり／耐熱上限はメーカー確認待ち", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-18", "updated_by": "未確認"},
    # --- エアマット（DMY-WM02：コンパクト120kg ※代替品番メモ付き）---
    {"id": "EV-14", "sku": "DMY-WM02", "product_name": "コンパクト防災エアマット", "spec_cat": "air_mat", "field_key": "load_kg", "field_label": "耐荷重（kg）", "judge": "△", "value": "静止耐荷重120kg（150kg指定案件では高耐久モデル推奨）", "pdf_url": "https://drive.google.com/file/d/dummy-wm02-load/view", "drive_file_id": "MOCK-DRV-WM02-LD", "file_name": "DMY-WM02_耐荷重試験120kg_20240901.pdf", "test_date": "2024-09", "external_share_ok": True, "needs_recheck": False, "alt_sku": "耐荷重150kg以上指定時は DMY-WM05（高耐久200kg・防炎）を提案", "updated_at": "2026-12-08", "updated_by": "商品企画・佐藤"},
    {"id": "EV-15", "sku": "DMY-WM02", "product_name": "コンパクト防災エアマット", "spec_cat": "air_mat", "field_key": "size_thick", "field_label": "膨張後サイズ・厚み", "judge": "◎", "value": "長さ190×幅58×厚み5.0cm", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2024-09", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-08", "updated_by": "商品企画・佐藤"},
    {"id": "EV-16", "sku": "DMY-WM02", "product_name": "コンパクト防災エアマット", "spec_cat": "air_mat", "field_key": "inflate_way", "field_label": "空気入れ方式", "judge": "◎", "value": "付属ストロー膨張（逆止弁付・約90秒）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2024-09", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-08", "updated_by": "商品企画・佐藤"},
    {"id": "EV-17", "sku": "DMY-WM02", "product_name": "コンパクト防災エアマット", "spec_cat": "air_mat", "field_key": "flame_insul", "field_label": "防炎・断熱性能", "judge": "？", "value": "断熱試験あり／防炎試験成績書の有無は未確認", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "", "external_share_ok": True, "needs_recheck": False, "alt_sku": "防炎必須時は DMY-WM05（防炎性能試験合格）を提案", "updated_at": "2026-12-18", "updated_by": "未確認"},
    {"id": "EV-18", "sku": "DMY-WM02", "product_name": "コンパクト防災エアマット", "spec_cat": "air_mat", "field_key": "quietness", "field_label": "静音性", "judge": "△", "value": "標準PEフィルム（寝返り音ややあり）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2024-09", "external_share_ok": True, "needs_recheck": False, "alt_sku": "静音指定時は DMY-WM05（低騒音TPU加工）を提案", "updated_at": "2026-12-08", "updated_by": "商品企画・佐藤"},
    # --- エアマット（DMY-WM05：高耐久200kg・防炎）---
    {"id": "EV-19", "sku": "DMY-WM05", "product_name": "高耐久エアマット（耐荷重200kg・防炎）", "spec_cat": "air_mat", "field_key": "load_kg", "field_label": "耐荷重（kg）", "judge": "◎", "value": "静止耐荷重200kg合格（第三者圧縮強度試験済）", "pdf_url": "https://drive.google.com/file/d/dummy-wm05-load200/view", "drive_file_id": "MOCK-DRV-WM05-LD", "file_name": "DMY-WM05_耐荷重試験200kg_20251010.pdf", "test_date": "2025-10", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-16", "updated_by": "品質管理・山田"},
    {"id": "EV-20", "sku": "DMY-WM05", "product_name": "高耐久エアマット（耐荷重200kg・防炎）", "spec_cat": "air_mat", "field_key": "size_thick", "field_label": "膨張後サイズ・厚み", "judge": "◎", "value": "長さ195×幅62×厚み6.5cm（底冷え遮断厚型）", "pdf_url": "https://drive.google.com/file/d/dummy-wm05-spec/view", "drive_file_id": "MOCK-DRV-WM05-SP", "file_name": "DMY-WM05_仕様書_20251010.xlsx", "test_date": "2025-10", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-16", "updated_by": "品質管理・山田"},
    {"id": "EV-21", "sku": "DMY-WM05", "product_name": "高耐久エアマット（耐荷重200kg・防炎）", "spec_cat": "air_mat", "field_key": "inflate_way", "field_label": "空気入れ方式", "judge": "◎", "value": "足踏み内蔵ポンプ式（衛生仕様・約60秒）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2025-10", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-16", "updated_by": "品質管理・山田"},
    {"id": "EV-22", "sku": "DMY-WM05", "product_name": "高耐久エアマット（耐荷重200kg・防炎）", "spec_cat": "air_mat", "field_key": "flame_insul", "field_label": "防炎・断熱性能", "judge": "◎", "value": "防炎性能試験合格（日本防炎協会基準準拠）・R値3.2断熱", "pdf_url": "https://drive.google.com/file/d/dummy-wm05-flame/view", "drive_file_id": "MOCK-DRV-WM05-FL", "file_name": "DMY-WM05_防炎性能試験_20251010.pdf", "test_date": "2025-10", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-16", "updated_by": "品質管理・山田"},
    {"id": "EV-23", "sku": "DMY-WM05", "product_name": "高耐久エアマット（耐荷重200kg・防炎）", "spec_cat": "air_mat", "field_key": "quietness", "field_label": "静音性", "judge": "◎", "value": "低騒音TPU加工（避難所向け静音設計）", "pdf_url": "", "drive_file_id": "", "file_name": "", "test_date": "2025-10", "external_share_ok": True, "needs_recheck": False, "alt_sku": "", "updated_at": "2026-12-16", "updated_by": "品質管理・山田"},
]

USAGE_TAGS_ALL = ["オフィス用", "在宅用", "車載用", "女性向け", "ノベルティ"]

DEFAULT_PRESET_SETS = [
    {
        "id": "SET-3000",
        "name": "A案：3,000円 在宅・基本",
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
        "name": "B案：4,000円 オフィス標準",
        "is_recommended": True,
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
        "name": "C案：5,000円 充実リュック",
        "tags": ["車載用", "女性向け", "在宅用"],
        "price": 5000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "撥水防災リュック",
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
# 2. 計算ロジック（会社単価キャッシュ・採算・自然文パース・Excel出力）
# ==========================================================
def get_all_catalog():
    return DUMMY_CATALOG + st.session_state.get("mock_custom_catalog", [])


def get_catalog_map():
    return {it["sku"]: it for it in get_all_catalog()}


def get_company_unit_price(item_info, company_obj):
    if item_info.get("is_temp"):
        return int(item_info.get("std_price", 0) or 0), "仮単価"
    sku = item_info["sku"]
    sp = company_obj.get("special_prices", {})
    if sku in sp:
        return int(sp[sku]), "特値"
    rk_key = str(company_obj.get("rank_key") or company_obj.get("rank_code") or "").strip()
    if rk_key and (sku, rk_key) in _RANK_PRICE_MAP:
        return int(_RANK_PRICE_MAP[(sku, rk_key)]), rk_key
    std_p = int(item_info.get("std_price", 0) or 0)
    if std_p <= 0:
        return 0, "未確定"
    rate = float(company_obj.get("rate", 1.0))
    if abs(rate - 1.0) < 1e-6:
        return std_p, "標準"
    rc = company_obj.get("rank_code") or f"{int(round(rate * 100))}%"
    return int(round(std_p * rate / 10.0) * 10), rc


def calc_set_metrics(set_obj, company_obj, catalog_map, target_margin=30, order_qty=100):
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
    order_qty = max(1, int(order_qty or 1))

    for row in set_obj.get("items", []):
        sku = row["sku"]
        qty = max(1, int(row.get("qty", 1)))
        info = catalog_map.get(sku)
        if not info:
            continue
        sub_cost = info["cost"] * qty
        unit_sell, price_basis = get_company_unit_price(info, company_obj)
        sub_sell = unit_sell * qty
        sub_profit = sub_sell - sub_cost
        goods_cost += sub_cost
        goods_sell_total += sub_sell
        if info["tax_rate"] == 8:
            food_cost += sub_cost
        total_pcs += qty
        covered_cats.add(info["cat"])
        if info["has_expiry"] and info["shelf_life_months"]:
            expiry_months_list.append((info["shelf_life_months"], info["name"]))

        if info.get("stock") is None:
            temp_item_names.append(info["name"])
        else:
            possible = info["stock"] // qty
            if max_buildable is None or possible < max_buildable:
                max_buildable = possible
                bottleneck_item = f"{info['name']}（残{info['stock']:,}）"
            need_total = qty * order_qty
            if need_total > info["stock"]:
                shortages.append({
                    "name": info["name"],
                    "need": need_total,
                    "stock": info["stock"],
                    "short": need_total - info["stock"],
                })

        items_detail.append({
            **info,
            "qty": qty,
            "sub_cost": sub_cost,
            "unit_sell": unit_sell,
            "price_basis": price_basis,
            "sub_sell": sub_sell,
            "sub_profit": sub_profit,
            "cat_label": CAT_META[info["cat"]][0],
            "shelf_txt": (
                f"{info['shelf_life_months'] // 12}年" if (info["has_expiry"] and info["shelf_life_months"] and info["shelf_life_months"] % 12 == 0)
                else (f"{info['shelf_life_months']}ヶ月" if (info["has_expiry"] and info["shelf_life_months"]) else "期限なし")
            ),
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
    price = max(0, company_stacked_price + price_adjust) if price_mode == "company_stack" else int(set_obj.get("price", 0) or 0)
    diff_vs_company_stack = price - company_stacked_price
    profit = price - total_cost
    margin_pct = round(profit / price * 100.0, 1) if price > 0 else 0.0

    if expiry_months_list:
        expiry_months_list.sort(key=lambda x: x[0])
        min_m, _ = expiry_months_list[0]
        min_shelf_short = f"最短{min_m // 12}年保存" if min_m % 12 == 0 else f"最短{min_m}ヶ月"
    else:
        min_shelf_short = "期限対象なし"

    food_ratio = (food_cost / goods_cost * 100.0) if goods_cost > 0 else 0.0
    if food_cost <= 0:
        tax_rate_applied = 10
        tax_note = "標準税率10%"
    elif price <= 10000 and food_ratio >= 66.7:
        tax_rate_applied = 8
        tax_note = f"軽減8%目安(食品{food_ratio:.0f}%)"
    else:
        tax_rate_applied = 10
        tax_note = f"標準10%目安(食品{food_ratio:.0f}%)"

    price_inc_tax = int(round(price * (1.0 + tax_rate_applied / 100.0)))
    order_sales_total = price * order_qty
    order_sales_inc_tax = int(round(order_sales_total * (1.0 + tax_rate_applied / 100.0)))
    msrp_est = int(round((price * 1.45) / 100.0) * 100) if price > 0 else 0

    # 5年備蓄時の1名あたり月額換算 ＆ 5年後更新コスト削減率
    monthly_per_person = int(round(price_inc_tax / 60.0)) if price_inc_tax > 0 else 0
    expiry_sell_total = sum(int(it["sub_sell"]) for it in items_detail if it.get("has_expiry"))
    renewal_save_pct = (
        max(0, min(95, int(round((1.0 - (expiry_sell_total / max(price, 1))) * 100.0))))
        if (price > 0 and expiry_sell_total > 0) else 0
    )

    # オフィス保管スペース換算（包材マスタ基準）
    pk_spec = PACKAGING_SPEC_MAP.get(
        set_obj.get("pack_name", ""),
        {"dims": "W240×D75×H315mm", "case_qty": 10, "copy_box_ratio": 1.0, "cab_per_case": 0.08},
    )
    case_qty = max(1, int(pk_spec["case_qty"]))
    storage_cases = max(1, int((order_qty + case_qty - 1) // case_qty))
    storage_copy_boxes = max(1, int(round(storage_cases * pk_spec["copy_box_ratio"])))
    storage_cabinets = round(max(0.2, storage_cases * pk_spec["cab_per_case"]), 1)

    # オフィス備蓄基本4要素（水・食料・トイレ・明かり）の充足判定
    all_names_joined = " ".join(it["name"] for it in items_detail)
    g_water = ("水" in all_names_joined) or ("給水" in all_names_joined)
    g_food = any(it["cat"] == "food" and ("水" not in it["name"]) for it in items_detail)
    g_toilet = ("トイレ" in all_names_joined)
    g_light = ("light" in covered_cats)
    guideline_checks = [
        ("飲料水", g_water),
        ("非常食", g_food),
        ("簡易トイレ", g_toilet),
        ("明かり", g_light),
    ]

    # ロット別単価目安（任意ON/OFF用：100 / 300 / 500セット）
    volume_tiers = [
        {"qty": 100, "disc": 0, "unit": price, "total_inc": int(round(price * 100 * (1.0 + tax_rate_applied / 100.0)))},
        {"qty": 300, "disc": 3, "unit": int(round(price * 0.97 / 10.0) * 10), "total_inc": int(round(round(price * 0.97 / 10.0) * 10 * 300 * (1.0 + tax_rate_applied / 100.0)))},
        {"qty": 500, "disc": 5, "unit": int(round(price * 0.95 / 10.0) * 10), "total_inc": int(round(round(price * 0.95 / 10.0) * 10 * 500 * (1.0 + tax_rate_applied / 100.0)))},
    ]

    return {
        "items_detail": items_detail,
        "item_kinds": len(items_detail),
        "total_pcs": total_pcs,
        "goods_cost": goods_cost,
        "goods_sell_total": goods_sell_total,
        "pack_cost": pack_cost,
        "labor_cost": labor_cost,
        "ship_cost": ship_cost,
        "shipping_included": shipping_included,
        "overhead_cost": overhead_cost,
        "overhead_sell": overhead_sell,
        "overhead_markup": overhead_markup,
        "total_cost": total_cost,
        "company_stacked_price": company_stacked_price,
        "diff_vs_company_stack": diff_vs_company_stack,
        "price": price,
        "price_inc_tax": price_inc_tax,
        "msrp_est": msrp_est,
        "tax_rate_applied": tax_rate_applied,
        "profit": profit,
        "margin_pct": margin_pct,
        "order_qty": order_qty,
        "order_sales_total": order_sales_total,
        "order_sales_inc_tax": order_sales_inc_tax,
        "order_profit_total": profit * order_qty,
        "monthly_per_person": monthly_per_person,
        "has_food": (food_cost > 0),
        "expiry_sell_total": expiry_sell_total,
        "renewal_save_pct": renewal_save_pct,
        "storage_dims": pk_spec["dims"],
        "storage_case_qty": case_qty,
        "storage_cases": storage_cases,
        "storage_copy_boxes": storage_copy_boxes,
        "storage_cabinets": storage_cabinets,
        "guideline_checks": guideline_checks,
        "volume_tiers": volume_tiers,
        "shortages": shortages,
        "temp_item_names": temp_item_names,
        "has_stock_managed_items": (max_buildable is not None),
        "covered_cats": covered_cats,
        "min_shelf_short": min_shelf_short,
        "max_buildable": 0 if max_buildable is None else max_buildable,
        "bottleneck_item": bottleneck_item or "-",
        "tax_note": tax_note,
    }


def parse_mock_natural_text(text, catalog_all):
    """試作用の簡易自然文パーサ（全角NFKC正規化＋予算・セット数・キーワードから一発抽出）"""
    txt = unicodedata.normalize("NFKC", str(text or "")).strip()
    budget = None
    order_qty = None
    m_b = re.search(r"(?:予算)?\s*([1-9][0-9,]{2,5})\s*円", txt)
    if m_b:
        budget = int(m_b.group(1).replace(",", ""))
    m_q = re.search(r"([1-9][0-9,]{0,4})\s*(?:セット|個口|箱)", txt)
    if m_q:
        order_qty = int(m_q.group(1).replace(",", ""))
    clean = re.sub(r"(?:予算)?\s*[0-9,]+\s*円", " ", txt)
    clean = re.sub(r"[0-9,]+\s*(?:セット|個口|箱)", " ", clean)
    tokens = [t.strip() for t in re.split(r"[、,\s/・\n]+", clean) if len(t.strip()) >= 2]
    matched = []
    seen = set()
    for tok in tokens:
        tl = tok.lower()
        for it in catalog_all:
            if it["sku"] in seen:
                continue
            hay = f"{it['sku']} {it['name']} {it['note']}".lower()
            if tl in hay:
                matched.append({"sku": it["sku"], "qty": 1})
                seen.add(it["sku"])
                break
    return {"budget": budget, "order_qty": order_qty, "items": matched}


def _apply_excel_a4_landscape(ws):
    """印刷時にA4横・1ページ幅へ美しく自動フィットする設定を適用"""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def build_client_proposal_excel_bytes(set_obj, metrics, company_obj, channel="direct"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OEM企画提案書"
    _apply_excel_a4_landscape(ws)
    plbl = _get_price_label(channel)
    f_title = Font(name="Yu Gothic", size=15, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=14, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:F1")
    pref = f"{company_obj['name']} 様向け " if company_obj["id"] != "STD" else ""
    ws["A1"] = f"{pref}オリジナル防災セット ご企画提案書（{set_obj['name']}）"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_top
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ship_lbl = "送料込" if set_obj.get("shipping_included", True) else "送料別"
    ws["A3"] = f"{plbl}（1セット・税別）"
    ws["A3"].font = f_hdr
    ws.merge_cells("A3:B3")
    ws["C3"] = f"¥{metrics['price']:,} （{ship_lbl}）"
    ws["C3"].font = f_price
    ws.merge_cells("C3:D3")
    ws["E3"] = "作成日"
    ws["E3"].font = f_hdr
    ws["F3"] = datetime.now().strftime("%Y/%m/%d")
    ws["F3"].font = f_body

    ws["A4"] = "包材"
    ws["A4"].font = f_hdr
    ws["B4"] = set_obj.get("pack_name", "")
    ws["B4"].font = f_body
    ws["C4"] = "構成"
    ws["C4"].font = f_hdr
    ws["D4"] = f"全{metrics['item_kinds']}種 / {metrics['total_pcs']}点"
    ws["D4"].font = f_body
    ws["E4"] = "想定数量"
    ws["E4"].font = f_hdr
    ws["F4"] = f"{metrics['order_qty']:,}セット（計¥{metrics['order_sales_total']:,}）"
    ws["F4"].font = f_body

    headers = ["No.", "カテゴリ", "商品名", "数量", "特徴・ポイント", "保存目安"]
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=6, column=ci, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, it in enumerate(metrics["items_detail"], 1):
        rr = 6 + idx
        for ci, v in enumerate([idx, it["cat_label"], it["name"], it["qty"], it["note"], it["shelf_txt"]], 1):
            c = ws.cell(row=rr, column=ci, value=v)
            c.font = f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4, 6) else "left", vertical="center")

    ev_ok = _collect_plan_evidences(metrics["items_detail"])
    if ev_ok:
        r_ev = 8 + len(metrics["items_detail"])
        ws.merge_cells(start_row=r_ev, start_column=1, end_row=r_ev, end_column=6)
        ev_summary = " ／ ".join(f"{e['product_name']}：{e['field_label']}({e['value'][:24]})" for e in ev_ok[:6])
        c_ev = ws.cell(row=r_ev, column=1, value=f"※各種試験成績書のご提出が可能です：{ev_summary}")
        c_ev.font = Font(name="Yu Gothic", size=9, bold=True, color="0F766E")
        c_ev.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r_ev].height = 28

    for col_l, w in [("A", 6), ("B", 14), ("C", 34), ("D", 8), ("E", 34), ("F", 16)]:
        ws.column_dimensions[col_l].width = w
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_multi_plan_excel_bytes(metrics_list, company_obj, channel="direct"):
    """A/B/C複数案まとめ1ブックExcel（表紙：横並び比較一覧シート ＋ 各案詳細シート／原価・個別単価完全カット）"""
    plbl = _get_price_label(channel)
    wb = openpyxl.Workbook()
    f_title = Font(name="Yu Gothic", size=14, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=12, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    # シート1：比較一覧
    ws0 = wb.active
    ws0.title = "プラン比較一覧"
    _apply_excel_a4_landscape(ws0)
    last_col = max(4, 2 + len(metrics_list))
    ws0.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    pref = f"{company_obj['name']} 様向け " if company_obj["id"] != "STD" else ""
    ws0.cell(row=1, column=1, value=f"{pref}オリジナル防災セット ご比較提案書（全{len(metrics_list)}案）")
    ws0.cell(row=1, column=1).font = f_title
    ws0.cell(row=1, column=1).fill = fill_top
    ws0.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws0.row_dimensions[1].height = 30

    ws0.cell(row=2, column=1, value=f"作成日：{datetime.now().strftime('%Y/%m/%d')}（価格は税別・1セットあたり）").font = f_body

    # 概要比較表
    ws0.cell(row=4, column=1, value="項目").font = f_hdr
    ws0.cell(row=4, column=1).fill = fill_hdr
    ws0.cell(row=4, column=1).border = bd
    ws0.cell(row=4, column=2, value="基準・詳細").font = f_hdr
    ws0.cell(row=4, column=2).fill = fill_hdr
    ws0.cell(row=4, column=2).border = bd
    for idx_m, (ps, _pm) in enumerate(metrics_list):
        c = ws0.cell(row=4, column=3 + idx_m, value=ps["name"])
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    overview_defs = [
        ("おすすめ", "イチオシ", lambda ps, pm: "★ おすすめプラン" if ps.get("is_recommended") else "—"),
        (plbl, "1セット・税別", lambda ps, pm: f"¥{pm['price']:,}（{'送料込' if ps.get('shipping_included', True) else '送料別'}）"),
        ("想定数量合計", f"{metrics_list[0][1]['order_qty']:,}セット時", lambda ps, pm: f"¥{pm['order_sales_total']:,}"),
        ("包材", "パッケージ", lambda ps, pm: ps.get("pack_name", "")),
        ("構成点数", "種別 / 点数", lambda ps, pm: f"全{pm['item_kinds']}種 / {pm['total_pcs']}点"),
        ("保存目安", "最短期限品", lambda ps, pm: pm["min_shelf_short"]),
        ("提案ポイント", "ひとこと特徴", lambda ps, pm: ps.get("memo", "") or "—"),
    ]
    for r_off, (k_lbl, sub_lbl, fn) in enumerate(overview_defs):
        rr = 5 + r_off
        ws0.cell(row=rr, column=1, value=k_lbl).font = f_hdr
        ws0.cell(row=rr, column=1).border = bd
        ws0.cell(row=rr, column=2, value=sub_lbl).font = f_body
        ws0.cell(row=rr, column=2).border = bd
        for idx_m, (ps, pm) in enumerate(metrics_list):
            c = ws0.cell(row=rr, column=3 + idx_m, value=fn(ps, pm))
            c.font = f_price if r_off in (0, 1) else f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if r_off < 6 else "left", vertical="center", wrap_text=(r_off == 6))

    # 構成品差分マトリクス
    r_mat = 14
    for ci, h in enumerate(["カテゴリ", "商品名"] + [ps["name"] for ps, _ in metrics_list], 1):
        c = ws0.cell(row=r_mat, column=ci, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    cmap = get_catalog_map()
    used_skus = []
    for ps, _ in metrics_list:
        for it in ps["items"]:
            if it["sku"] not in used_skus:
                used_skus.append(it["sku"])
    for idx_s, sk in enumerate(used_skus, 1):
        info = cmap.get(sk)
        if not info:
            continue
        rr = r_mat + idx_s
        ws0.cell(row=rr, column=1, value=CAT_META[info["cat"]][0]).font = f_body
        ws0.cell(row=rr, column=1).border = bd
        ws0.cell(row=rr, column=1).alignment = Alignment(horizontal="center", vertical="center")
        ws0.cell(row=rr, column=2, value=info["name"]).font = f_body
        ws0.cell(row=rr, column=2).border = bd
        for idx_m, (ps, _pm) in enumerate(metrics_list):
            hq = sum(int(x["qty"]) for x in ps["items"] if x["sku"] == sk)
            c = ws0.cell(row=rr, column=3 + idx_m, value=f"◎ ({hq})" if hq > 0 else "—")
            c.font = f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 34
    for idx_m in range(len(metrics_list)):
        col_let = openpyxl.utils.get_column_letter(3 + idx_m)
        ws0.column_dimensions[col_let].width = 24

    # シート2以降：各案の個別詳細シート
    for idx_m, (ps, pm) in enumerate(metrics_list, 1):
        safe_title = re.sub(r"[\\/*?:\[\]]", "", ps["name"])[:24] or f"案{idx_m}"
        ws = wb.create_sheet(title=f"{idx_m}_{safe_title}"[:31])
        _apply_excel_a4_landscape(ws)
        ws.merge_cells("A1:F1")
        ws["A1"] = f"{pref}{ps['name']} ご提案詳細"
        ws["A1"].font = f_title
        ws["A1"].fill = fill_top
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28
        ship_lbl = "送料込" if ps.get("shipping_included", True) else "送料別"
        ws["A3"] = f"{plbl}（1セット・税別）"
        ws["A3"].font = f_hdr
        ws.merge_cells("A3:B3")
        ws["C3"] = f"¥{pm['price']:,}（{ship_lbl}）"
        ws["C3"].font = f_price
        ws.merge_cells("C3:D3")
        ws["E3"] = "包材"
        ws["E3"].font = f_hdr
        ws["F3"] = ps.get("pack_name", "")
        ws["F3"].font = f_body

        for ci, h in enumerate(["No.", "カテゴリ", "商品名", "数量", "特徴・ポイント", "保存目安"], 1):
            c = ws.cell(row=5, column=ci, value=h)
            c.font = f_hdr
            c.fill = fill_hdr
            c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center")
        for idx_i, it in enumerate(pm["items_detail"], 1):
            rr = 5 + idx_i
            for ci, v in enumerate([idx_i, it["cat_label"], it["name"], it["qty"], it["note"], it["shelf_txt"]], 1):
                c = ws.cell(row=rr, column=ci, value=v)
                c.font = f_body
                c.border = bd
                c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4, 6) else "left", vertical="center")
        ev_ok_m = _collect_plan_evidences(pm["items_detail"])
        if ev_ok_m:
            r_ev = 7 + len(pm["items_detail"])
            ws.merge_cells(start_row=r_ev, start_column=1, end_row=r_ev, end_column=6)
            ev_s = " ／ ".join(f"{e['product_name']}：{e['field_label']}({e['value'][:22]})" for e in ev_ok_m[:6])
            c_ev = ws.cell(row=r_ev, column=1, value=f"※各種試験成績書のご提出が可能です：{ev_s}")
            c_ev.font = Font(name="Yu Gothic", size=9, bold=True, color="0F766E")
            c_ev.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r_ev].height = 28
        for col_l, w in [("A", 6), ("B", 14), ("C", 34), ("D", 8), ("E", 34), ("F", 16)]:
            ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_followup_email_texts(metrics_list, company_obj, tone="formal", channel="direct"):
    """件名・本文のワンクリックコピー用テキストを生成（原価・粗利・個別単価は一切含めない）"""
    plbl = _get_price_label(channel)
    comp_nm = company_obj["name"] if company_obj["id"] != "STD" else "〇〇株式会社"
    n_plans = len(metrics_list)
    is_multi = (n_plans >= 2)
    o_qty = metrics_list[0][1]["order_qty"] if metrics_list else 100

    if is_multi:
        if tone == "followup":
            subject = f"【お礼・ご提案】オリジナル防災セット {n_plans}案ご比較資料の送付（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                "本日はお忙しい中、お打ち合わせのお時間をいただき誠にありがとうございました。\n\n"
                f"お話しいたしましたオリジナル防災セットにつきまして、ご予算・用途に合わせて比較いただける {n_plans}案 を取りまとめました。\n"
                "詳細は添付の比較提案書Excel（一覧＋各案明細）もあわせてご確認ください。"
            )
        else:
            subject = f"【ご提案】オリジナル防災セット {n_plans}案比較ご提案書のご案内（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                f"オリジナル防災セットのご企画につきまして、ご予算帯別に比較いただける {n_plans}案 をご提案申し上げます。\n"
                "各案の構成品一覧・差分は添付のExcelファイルへまとめております。"
            )
    else:
        ps0, pm0 = metrics_list[0]
        if tone == "followup":
            subject = f"【お礼・ご提案】{ps0['name']} ご提案資料の送付（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                "本日はお打ち合わせのお時間をいただき誠にありがとうございました。\n\n"
                f"話題に上がりました防災セットの構成・{plbl}を下記の通りまとめましたので、添付の企画提案書Excelとあわせてご確認ください。"
            )
        else:
            subject = f"【ご提案】{ps0['name']} ご企画提案書のご案内（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                "オリジナル防災セットのご提案書を作成いたしましたのでお送り申し上げます。\n"
                "詳細は添付の企画提案書Excelもあわせてご確認ください。"
            )

    plan_blocks = []
    for idx_m, (ps, pm) in enumerate(metrics_list, 1):
        ship_lbl = "送料込" if ps.get("shipping_included", True) else "送料別"
        top_names = "、".join(it["name"] for it in pm["items_detail"][:4])
        if len(pm["items_detail"]) > 4:
            top_names += f" ほか計{pm['item_kinds']}種"
        rec_tag = " 【★おすすめプラン】" if ps.get("is_recommended") else ""
        memo_line = f"\n　・ポイント　：{ps.get('memo', '').strip()}" if str(ps.get("memo", "")).strip() else ""
        block = (
            f"■ {ps['name']}{rec_tag}\n"
            f"　・{plbl}：¥{pm['price']:,}（1セット・税別・{ship_lbl}）\n"
            f"　・ご想定数量：{pm['order_qty']:,}セット時 合計 ¥{pm['order_sales_total']:,}（税別）\n"
            f"　・包材／点数：{ps.get('pack_name', '')} ／ 全{pm['item_kinds']}種（{pm['total_pcs']}点）\n"
            f"　・保存目安　：{pm['min_shelf_short']}\n"
            f"　・主な内容　：{top_names or '（構成品未設定）'}{memo_line}"
        )
        plan_blocks.append(block)

    closing = (
        "\n\nご予算に合わせた中身の入れ替えや包材変更、数量違いでの再試算もすぐに対応可能です。\n"
        "ご確認のうえ、気になる点やご希望がございましたらお気軽にお申し付けください。\n\n"
        "引き続きよろしくお願い申し上げます。"
    )
    body = lead + "\n\n" + "\n\n".join(plan_blocks) + closing
    return subject, body


def _get_price_label(channel: str) -> str:
    return "ご提供単価" if channel == "direct" else "ご提供下代"


def build_ringi_draft_text(pmeta: dict, metrics_list: list, company_obj: dict) -> str:
    """先方の総務・購買担当者へそのまま渡せる「社内稟議起案書ドラフト」を自動生成"""
    comp_nm = company_obj["name"] if company_obj["id"] != "STD" else "貴社"
    rec_pair = next(((ps, pm) for ps, pm in metrics_list if ps.get("is_recommended")), metrics_list[0])
    rec_s, rec_m = rec_pair
    ch = pmeta.get("channel", "direct")
    plbl = _get_price_label(ch)
    ship_s = "送料込" if rec_s.get("shipping_included", True) else "送料別"

    comp_lines = []
    for ps, pm in metrics_list:
        mk = "【★推奨案】" if ps.get("is_recommended") else ""
        comp_lines.append(
            f"・{ps['name']}{mk}：{plbl} ¥{pm['price']:,}（税別）／ 税込総額 ¥{pm['order_sales_inc_tax']:,}（{pm['order_qty']:,}セット・税率{pm['tax_rate_applied']}%）"
        )

    renew_txt = (
        f"5年後に交換が必要なのは期限対象品（約¥{rec_m['expiry_sell_total']:,}分）のみのため、次回更新コストを約{rec_m['renewal_save_pct']}%圧縮可能です。"
        if rec_m.get("expiry_sell_total", 0) > 0
        else "長期保管可能な雑貨中心の構成のため、維持コストを抑えて長期運用できます。"
    )
    guide_ok = "・".join(k for k, ok in rec_m["guideline_checks"] if ok) or "基本防災アイテム"

    return (
        f"【件名】{pmeta.get('purpose', '防災備蓄品')} 導入の件（稟議起案書ドラフト）\n\n"
        f"1. 導入目的・背景\n"
        f"　{pmeta.get('purpose', '従業員の帰宅困難対策（オフィス備蓄）')}として、{rec_m['order_qty']:,}セットの導入を申請いたします。\n"
        f"　{pmeta.get('hearing_memo', '')}\n\n"
        f"2. 比較検討プラン（全{len(metrics_list)}案）\n"
        + "\n".join(comp_lines)
        + f"\n\n3. 推奨案および選定理由\n"
        f"　■ 推奨案：{rec_s['name']}\n"
        f"　■ 費用　：1セット ¥{rec_m['price']:,}（税別・{ship_s}）／ 税込総額 ¥{rec_m['order_sales_inc_tax']:,}（適用税率 {rec_m['tax_rate_applied']}%）\n"
        f"　■ コスパ：5年備蓄換算で 1名あたり月額 約¥{rec_m['monthly_per_person']:,}（税込）。{renew_txt}\n"
        f"　■ 構成根拠：基本要素（{guide_ok}）をカバー。{rec_s.get('memo', '')}\n\n"
        f"4. 保管スペース・納品条件\n"
        f"　■ 保管目安：{rec_m['order_qty']:,}セット ＝ 外箱 約{rec_m['storage_cases']}ケース（コピー用紙箱 約{rec_m['storage_copy_boxes']}箱分 ／ 標準オフィス書庫 約{rec_m['storage_cabinets']}台分）\n"
        f"　■ 納品時期：{pmeta.get('delivery_due', 'ご発注後 約2〜3週間')}（{pmeta.get('delivery_note', '原則1箇所一括納品')}）\n"
        f"　■ 御見積有効期限：発行より{pmeta.get('valid_days', 30)}日間（在庫は流動的なためご発注確定時引き当て）\n"
    )


def build_a4_proposal_html(pmeta: dict, metrics_list: list, company_obj: dict) -> str:
    """役員・社内稟議にそのまま回せる A4横2枚 印刷最適化HTML企画提案書（Ctrl+P→PDF保存で100%壊れない）"""
    comp_nm = company_obj["name"] if company_obj["id"] != "STD" else "貴社"
    contact = pmeta.get("contact_name", "ご担当者様")
    purpose = pmeta.get("purpose", "従業員の帰宅困難対策（オフィス備蓄）")
    ch = pmeta.get("channel", "direct")
    plbl = _get_price_label(ch)
    today_s = datetime.now().strftime("%Y年%m月%d日")

    rec_pair = next(((ps, pm) for ps, pm in metrics_list if ps.get("is_recommended")), metrics_list[0])
    rec_s, rec_m = rec_pair

    # 1枚目：A/B/C 比較カードHTML
    cards_html = []
    for ps, pm in metrics_list[:3]:
        is_rec = bool(ps.get("is_recommended"))
        ship_s = "送料込" if ps.get("shipping_included", True) else "送料別"
        msrp_line = (
            f'<div style="font-size:10px; color:#64748b;">参考上代目安：¥{pm["msrp_est"]:,}（税別）</div>'
            if ch == "wholesale" else ""
        )
        rib = '<div style="background:#0f766e; color:#fff; font-size:10px; font-weight:800; padding:3px 10px; border-radius:6px 6px 0 0; margin:-12px -14px 8px -14px;">★ おすすめプラン（推奨）</div>' if is_rec else ""
        memo_s = f'<div style="font-size:10.5px; color:#0f766e; background:#f0fdfa; padding:4px 7px; border-radius:5px; margin-top:6px;">{_html.escape(ps.get("memo", ""))}</div>' if str(ps.get("memo", "")).strip() else ""
        cards_html.append(
            f'<div style="flex:1; background:#fff; border:{"2px solid #0f766e" if is_rec else "1px solid #cbd5e1"}; border-radius:8px; padding:12px 14px;">'
            f'{rib}'
            f'<div style="font-size:13px; font-weight:900; color:#0f172a;">{_html.escape(ps["name"])}</div>'
            f'<div style="font-size:10px; color:#64748b; margin-top:2px;">{plbl}（1セット・税別・{ship_s}）</div>'
            f'<div style="font-size:22px; font-weight:900; color:#0f766e; font-variant-numeric:tabular-nums;">¥{pm["price"]:,} '
            f'<span style="font-size:11px; color:#475569; font-weight:600;">(税込 ¥{pm["price_inc_tax"]:,} / {pm["tax_rate_applied"]}%)</span></div>'
            f'{msrp_line}'
            f'<div style="font-size:11px; font-weight:700; color:#0f172a; margin-top:4px; background:#f8fafc; padding:4px 7px; border-radius:5px;">'
            f'{pm["order_qty"]:,}セット税込総額：¥{pm["order_sales_inc_tax"]:,} ｜ 月額約¥{pm["monthly_per_person"]}/人</div>'
            f'<div style="font-size:10.5px; color:#475569; margin-top:5px;">包材：{_html.escape(ps.get("pack_name", ""))} ／ 全{pm["item_kinds"]}種({pm["total_pcs"]}点) ／ {pm["min_shelf_short"]}</div>'
            f'{memo_s}'
            f'{render_balance_pills_html(pm["covered_cats"], compact=True)}'
            f'</div>'
        )

    # ロット別単価表（任意ON時）
    vol_html = ""
    if pmeta.get("show_volume_tiers"):
        v_rows = "".join(
            f'<tr><td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:center; font-weight:700;">{vt["qty"]:,}セット</td>'
            f'<td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:right; font-weight:800; color:#0f766e;">¥{vt["unit"]:,}（税別）</td>'
            f'<td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:center;">{"標準" if vt["disc"] == 0 else ("▲" + str(vt["disc"]) + "%")}</td>'
            f'<td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:right;">¥{vt["total_inc"]:,}（税込）</td></tr>'
            for vt in rec_m["volume_tiers"]
        )
        vol_html = (
            '<div style="margin-top:8px;">'
            f'<div style="font-size:11px; font-weight:800; color:#0f172a; margin-bottom:3px;">■ 推奨案（{_html.escape(rec_s["name"])}）ロット別参考価格</div>'
            '<table style="width:100%; border-collapse:collapse; font-size:10.5px;">'
            '<tr style="background:#f1f5f9;"><th style="padding:4px; border:1px solid #cbd5e1;">数量目安</th><th style="padding:4px; border:1px solid #cbd5e1;">1セット単価</th><th style="padding:4px; border:1px solid #cbd5e1;">ボリューム割</th><th style="padding:4px; border:1px solid #cbd5e1;">税込合計目安</th></tr>'
            f'{v_rows}</table></div>'
        )

    # 賞味期限保証注記（食品含む場合自動表示）
    has_any_food = any(pm.get("has_food") for _, pm in metrics_list)
    expiry_clause = "<li><b>賞味期限保証</b>：食品・飲料水を含むセットは、納品時点で残存賞味期限4年以上を保証いたします。</li>" if has_any_food else ""
    brand_clause = "<li><b>名入れ・オリジナル帯・サンプル</b>：名入れ／オリジナル帯対応可（別途御見積）。事前サンプル貸出もご相談ください。</li>" if (pmeta.get("allow_branding") or pmeta.get("allow_sample")) else ""

    # 2枚目：推奨案の明細行＋ガイドラインチェック
    detail_rows = "".join(
        f'<tr><td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{i}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{_html.escape(it["cat_label"])}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; font-weight:700;">{_html.escape(it["name"])}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{it["qty"]}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1;">{_html.escape(it["note"])}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{_html.escape(it["shelf_txt"])}</td></tr>'
        for i, it in enumerate(rec_m["items_detail"], 1)
    )
    guide_pills = "".join(
        f'<span style="background:{"#ecfdf5" if ok else "#f1f5f9"}; color:{"#065f46" if ok else "#94a3b8"}; '
        f'border:1px solid {"#6ee7b7" if ok else "#cbd5e1"}; padding:3px 9px; border-radius:999px; font-size:10.5px; font-weight:700; margin-right:6px;">'
        f'{"✓ " if ok else "− "}{lbl}</span>'
        for lbl, ok in rec_m["guideline_checks"]
    )

    renew_msg = (
        f"5年後に交換が必要なのは期限品（約¥{rec_m['expiry_sell_total']:,}分）のみ。ライト・ブランケット等は再利用できるため、<b>次回更新コストを約{rec_m['renewal_save_pct']}%圧縮</b>できます。"
        if rec_m["expiry_sell_total"] > 0
        else "長期保管可能な雑貨中心のため、定期的な入れ替え負担を大幅に軽減できます。"
    )

    ev_ok_a4 = _collect_plan_evidences(rec_m["items_detail"])
    if ev_ok_a4:
        ev_li = "".join(
            f"<li><b>{_html.escape(e['product_name'])}</b>〔{_html.escape(e['field_label'])}〕：{_html.escape(e['value'])}"
            f"{'（試験成績書PDF提出可）' if e.get('pdf_url') else ''}</li>"
            for e in ev_ok_a4[:8]
        )
        ev_block_html = (
            '<div style="margin-top:10px; padding:8px 12px; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; font-size:10.5px; color:#1e293b;">'
            '<b>■ 各種試験成績書・仕様エビデンス（ご提出可能項目）</b>'
            f'<ul style="margin:4px 0 0 0; padding-left:16px; line-height:1.5;">{ev_li}</ul></div>'
        )
    else:
        ev_block_html = ""

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<title>{_html.escape(comp_nm)}様 オリジナル防災セット企画提案書</title>
<style>
  @page {{ size: A4 landscape; margin: 10mm; }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic", "Meiryo", sans-serif; color: #0f172a; background: #e2e8f0; margin: 0; padding: 16px; }}
  .print-bar {{ max-width: 277mm; margin: 0 auto 12px auto; display: flex; justify-content: space-between; align-items: center; background: #0f172a; color: #fff; padding: 10px 16px; border-radius: 8px; font-size: 13px; }}
  .print-btn {{ background: #10b981; color: #fff; border: none; padding: 7px 18px; border-radius: 6px; font-weight: 800; cursor: pointer; font-size: 13px; }}
  .page {{ width: 277mm; min-height: 188mm; background: #fff; margin: 0 auto 16px auto; padding: 12mm 14mm; border-radius: 6px; box-shadow: 0 4px 16px rgba(15,23,42,0.12); page-break-after: always; }}
  .page:last-child {{ page-break-after: auto; }}
  @media print {{
    body {{ background: #fff; padding: 0; }}
    .print-bar {{ display: none !important; }}
    .page {{ width: 100%; min-height: auto; margin: 0; padding: 0; box-shadow: none; border-radius: 0; }}
  }}
</style>
</head>
<body>
<div class="print-bar">
  <span><b>A4企画提案書プレビュー</b>（このまま「PDFとして保存 / 印刷」でデザイナー品質のPDFになります）</span>
  <button class="print-btn" onclick="window.print()">🖨️ PDF保存 / 印刷する</button>
</div>

<div class="page">
  <div style="border-top:5px solid #0f766e; padding-top:10px; display:flex; justify-content:space-between; align-items:flex-end; border-bottom:1px solid #e2e8f0; padding-bottom:8px; margin-bottom:12px;">
    <div>
      <div style="font-size:11px; color:#0f766e; font-weight:800; letter-spacing:0.05em;">ORIGINAL DISASTER KIT PROPOSAL</div>
      <div style="font-size:20px; font-weight:900; color:#0f172a; margin-top:2px;">{_html.escape(comp_nm)} {_html.escape(contact)} ご企画提案書</div>
      <div style="font-size:11.5px; color:#475569; margin-top:3px;">案件名：<b>{_html.escape(pmeta.get("proposal_name", ""))}</b> ｜ 導入目的：<b>{_html.escape(purpose)}</b></div>
    </div>
    <div style="text-align:right; font-size:11px; color:#475569;">
      <div>発行日：{today_s}</div>
      <div>御見積有効期限：発行より{pmeta.get("valid_days", 30)}日間</div>
      <div>ご想定数量：<b>{rec_m["order_qty"]:,}セット</b></div>
    </div>
  </div>

  <div style="display:flex; gap:10px; margin-bottom:12px;">
    {"".join(cards_html)}
  </div>

  <div style="display:flex; gap:10px; margin-bottom:10px;">
    <div style="flex:1; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:9px 12px;">
      <div style="font-size:11px; font-weight:800; color:#0f172a;">📦 オフィス保管スペース目安（推奨案・{rec_m["order_qty"]:,}セット時）</div>
      <div style="font-size:13px; font-weight:900; color:#1e3a8a; margin-top:3px;">
        外箱 約{rec_m["storage_cases"]}ケース（コピー用紙箱 約{rec_m["storage_copy_boxes"]}箱分 ／ 標準オフィス書庫 約{rec_m["storage_cabinets"]}台分）
      </div>
      <div style="font-size:10px; color:#64748b; margin-top:2px;">包材サイズ目安：{_html.escape(rec_m["storage_dims"])}（1ケース {rec_m["storage_case_qty"]}セット入換算）</div>
    </div>
    <div style="flex:1; background:#f0fdfa; border:1px solid #99f6e4; border-radius:8px; padding:9px 12px;">
      <div style="font-size:11px; font-weight:800; color:#0f766e;">⏳ 1名あたり月額換算 ＆ 5年後更新コスト圧縮メリット</div>
      <div style="font-size:13px; font-weight:900; color:#0f766e; margin-top:3px;">
        5年備蓄で 従業員1名あたり 月額わずか 約¥{rec_m["monthly_per_person"]:,}（税込）
      </div>
      <div style="font-size:10.5px; color:#115e59; margin-top:2px;">{renew_msg}</div>
    </div>
  </div>

  {vol_html}

  <div style="margin-top:8px; background:#fff; border:1px solid #e2e8f0; border-radius:8px; padding:8px 12px; font-size:10px; color:#475569;">
    <div style="font-size:11px; font-weight:800; color:#0f172a; margin-bottom:3px;">■ お取引条件・ご注意事項</div>
    <ul style="margin:0; padding-left:16px; line-height:1.55;">
      <li><b>納期・在庫引き当て</b>：{_html.escape(pmeta.get("delivery_due", ""))}（在庫は流動的なため、ご発注確定時点での引き当てとなります）。</li>
      <li><b>納品条件</b>：{_html.escape(pmeta.get("delivery_note", ""))}。</li>
      <li><b>お支払条件</b>：{_html.escape(pmeta.get("payment_terms", ""))}。</li>
      {expiry_clause}
      {brand_clause}
    </ul>
  </div>
</div>

<div class="page">
  <div style="border-top:5px solid #0f766e; padding-top:10px; display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:8px; margin-bottom:12px;">
    <div>
      <div style="font-size:11px; color:#0f766e; font-weight:800;">RECOMMENDED PLAN DETAILS</div>
      <div style="font-size:18px; font-weight:900; color:#0f172a;">推奨プラン詳細：{_html.escape(rec_s["name"])}</div>
    </div>
    <div style="text-align:right; font-variant-numeric:tabular-nums;">
      <div style="font-size:18px; font-weight:900; color:#0f766e;">{plbl} ¥{rec_m["price"]:,}（税込 ¥{rec_m["price_inc_tax"]:,}）</div>
      <div style="font-size:11px; color:#475569;">{rec_m["order_qty"]:,}セット税込総額：<b>¥{rec_m["order_sales_inc_tax"]:,}</b></div>
    </div>
  </div>

  <div style="margin-bottom:10px; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; background:#f8fafc; padding:8px 12px; border-radius:8px; border:1px solid #e2e8f0;">
    <div><span style="font-size:11px; font-weight:800; color:#334155; margin-right:8px;">🏢 備蓄ガイドライン基本4要素充足：</span>{guide_pills}</div>
    <div style="font-size:11px; color:#475569;">包材：<b>{_html.escape(rec_s.get("pack_name", ""))}</b> ／ 全{rec_m["item_kinds"]}種（{rec_m["total_pcs"]}点）</div>
  </div>

  <table style="width:100%; border-collapse:collapse; font-size:11px;">
    <thead>
      <tr style="background:#f1f5f9;">
        <th style="padding:6px; border:1px solid #cbd5e1; width:5%;">No.</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:14%;">カテゴリ</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:31%;">商品名</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:7%;">数量</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:31%;">特徴・ポイント</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:12%;">保存目安</th>
      </tr>
    </thead>
    <tbody>
      {detail_rows}
    </tbody>
  </table>

  <div style="margin-top:12px; padding:9px 12px; background:#f0fdfa; border:1px solid #99f6e4; border-radius:8px; font-size:11px; color:#115e59;">
    <b>■ ご提案ポイント・ヒアリング整理</b><br>
    {_html.escape(rec_s.get("memo", "") or "ご予算・用途に合わせて最適化いたしました。")} ／ {_html.escape(pmeta.get("hearing_memo", ""))}
  </div>
  {ev_block_html}
</div>
</body>
</html>"""


def render_balance_pills_html(covered_cats, compact=False):
    pills = []
    pad = "2px 7px" if compact else "3px 9px"
    fs = "11px" if compact else "12px"
    for k, lbl, bg, tx, bd in CATEGORIES:
        if k in covered_cats:
            pills.append(
                f'<span style="background:{bg}; color:{tx}; border:1px solid {bd}; '
                f'padding:{pad}; border-radius:999px; font-size:{fs}; font-weight:700; white-space:nowrap;">'
                f'{_html.escape(lbl)}</span>'
            )
        else:
            pills.append(
                f'<span style="background:#f8fafc; color:#94a3b8; border:1px dashed #cbd5e1; '
                f'padding:{pad}; border-radius:999px; font-size:{fs}; font-weight:500; white-space:nowrap;">'
                f'{_html.escape(lbl)}</span>'
            )
    return '<div style="display:flex; flex-wrap:wrap; gap:4px; margin-top:4px;">' + "".join(pills) + "</div>"


# ==========================================================
# 3. セッション初期化（★起動時は必ずお客様モード＝フェイルセーフ）
# ==========================================================

# 2層永続化（① 商談・案件データ：A/B/Cまるごと保存 ／ ② 社内定番テンプレ：ひな形専用）
_MOCK_PROPOSALS_PATH = os.path.join(tempfile.gettempdir(), "oem_stylish_mock_proposals.json")
_MOCK_TEMPLATES_PATH = os.path.join(tempfile.gettempdir(), "oem_stylish_mock_templates.json")
_MOCK_SPEC_EV_PATH = os.path.join(tempfile.gettempdir(), "oem_stylish_mock_spec_evidence.json")
_MOCK_EVIDENCE_DIR = os.path.join(tempfile.gettempdir(), "oem_stylish_mock_evidence")
_MOCK_EVIDENCE_BACKUP_DIR = os.path.join(_MOCK_EVIDENCE_DIR, "_backup")
ALLOWED_EVIDENCE_EXTS = ("pdf", "xlsx", "xls", "png", "jpg", "jpeg")
MAX_EVIDENCE_BYTES = 10 * 1024 * 1024  # 10MB上限（Streamlit Cloud 1GBメモリ保護）


def _load_json_temp(path, default):
    try:
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as fp:
                data = json.load(fp)
            if isinstance(data, type(default)):
                return data
    except Exception:
        pass
    return default


def _save_json_temp(path, obj):
    try:
        with open(path, "w", encoding="utf-8") as fp:
            json.dump(obj, fp, ensure_ascii=False, indent=2)
    except Exception:
        pass


def _normalize_evidence_rec(e: dict) -> dict:
    """Phase 1/2共通スキーマを安全補完（古い保存JSONでもKeyErrorゼロ）"""
    seed_map = {s["id"]: s for s in DEFAULT_SPEC_EVIDENCE}
    sd = seed_map.get(e.get("id", ""), {})
    return {
        **sd,
        **e,
        "drive_file_id": str(e.get("drive_file_id", sd.get("drive_file_id", "")) or ""),
        "file_name": str(e.get("file_name", sd.get("file_name", "")) or ""),
        "pdf_url": str(e.get("pdf_url", sd.get("pdf_url", "")) or ""),
        "test_date": str(e.get("test_date", sd.get("test_date", "")) or ""),
        "external_share_ok": bool(e.get("external_share_ok", sd.get("external_share_ok", True))),
        "needs_recheck": bool(e.get("needs_recheck", sd.get("needs_recheck", False))),
        "alt_sku": str(e.get("alt_sku", sd.get("alt_sku", "")) or ""),
        "updated_at": str(e.get("updated_at", sd.get("updated_at", "")) or ""),
        "updated_by": str(e.get("updated_by", sd.get("updated_by", "")) or ""),
    }


def _is_evidence_stale(test_date_str: str, years: int = 3) -> bool:
    """試験実施年月（YYYY-MM または YYYY/MM）が現在から3年以上経過しているか判定"""
    m = re.match(r"^\s*(\d{4})[-/](\d{1,2})", str(test_date_str or ""))
    if not m:
        return False
    ty, tm = int(m.group(1)), int(m.group(2))
    now = datetime.now()
    months_diff = (now.year - ty) * 12 + (now.month - tm)
    return months_diff >= years * 12


def _sanitize_fname_token(text: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s（）()]+', "_", str(text or "")).strip("_")[:28] or "spec"


def _save_uploaded_evidence_file(sku: str, field_label: str, uploaded_file, old_file_name: str = ""):
    """原本ファイル（PDF/Excel/画像・最大10MB）を命名規則で保存＆旧版を _backup へ自動退避（Drive Phase 2動作のモック再現）"""
    raw = uploaded_file.getvalue()
    if len(raw) > MAX_EVIDENCE_BYTES:
        raise ValueError("ファイルサイズが上限（10MB）を超えています。圧縮して再アップロードしてください。")
    orig_ext = os.path.splitext(uploaded_file.name)[1].lstrip(".").lower()
    if orig_ext not in ALLOWED_EVIDENCE_EXTS:
        raise ValueError(f"未対応の拡張子（.{orig_ext}）です。PDF / Excel / PNG / JPG を選択してください。")
    os.makedirs(_MOCK_EVIDENCE_BACKUP_DIR, exist_ok=True)
    # 旧ファイルが存在する場合は _backup へ日付付き退避
    if old_file_name:
        old_path = os.path.join(_MOCK_EVIDENCE_DIR, os.path.basename(old_file_name))
        if os.path.exists(old_path):
            stem, ext = os.path.splitext(os.path.basename(old_file_name))
            bk_name = f"{stem}_old_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"
            shutil.move(old_path, os.path.join(_MOCK_EVIDENCE_BACKUP_DIR, bk_name))
    today_s = datetime.now().strftime("%Y%m%d")
    new_fname = f"{_sanitize_fname_token(sku)}_{_sanitize_fname_token(field_label)}_{today_s}.{orig_ext}"
    dst_path = os.path.join(_MOCK_EVIDENCE_DIR, new_fname)
    with open(dst_path, "wb") as fp:
        fp.write(raw)
    mock_drv_id = f"MOCK-DRV-{hashlib.md5((new_fname + str(len(raw))).encode('utf-8')).hexdigest()[:10].upper()}"
    return new_fname, mock_drv_id


def _build_submission_zip_bytes(proposal_name: str, a4_html_bytes: bytes, excel_bytes: bytes, excel_fname: str, share_ok_evidences: list):
    """遅延生成：A4提案書HTML＋Excel＋社外提出OKの試験データのみを提出用リネームしてZIP化"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        safe_p = _sanitize_fname_token(proposal_name)
        zf.writestr(f"00_A4企画提案書_{safe_p}.html", a4_html_bytes)
        zf.writestr(f"00_{excel_fname}", excel_bytes)
        for idx, ev in enumerate(share_ok_evidences, 1):
            p_tok = _sanitize_fname_token(ev.get("product_name", ev.get("sku", "")))
            f_tok = _sanitize_fname_token(ev.get("field_label", "試験書"))
            fn = ev.get("file_name", "")
            local_p = os.path.join(_MOCK_EVIDENCE_DIR, os.path.basename(fn)) if fn else ""
            if local_p and os.path.exists(local_p):
                ext = os.path.splitext(local_p)[1] or ".pdf"
                with open(local_p, "rb") as fp:
                    zf.writestr(f"{idx:02d}_{p_tok}_{f_tok}{ext}", fp.read())
            else:
                # ダミーシード品（未アップロード）でもZIPの中身・リネームを確認できるようサンプル証明書を同梱
                sample_body = (
                    f"【ダミー試験成績書サンプル（本番ではGoogleドライブ原本PDF/Excelを自動取得）】\n"
                    f"商品名：{ev.get('product_name', '')}（{ev.get('sku', '')}）\n"
                    f"項目　：{ev.get('field_label', '')}\n"
                    f"試験年月：{ev.get('test_date', '—')}\n"
                    f"結果　：{ev.get('value', '')}\n"
                    f"原本参照：{ev.get('pdf_url', '—')}\n"
                ).encode("utf-8-sig")
                zf.writestr(f"{idx:02d}_{p_tok}_{f_tok}_サンプル確認用.txt", sample_body)
    return buf.getvalue()


def _get_spec_evidence_list():
    if "mock_spec_evidence" not in st.session_state:
        loaded_ev = _load_json_temp(_MOCK_SPEC_EV_PATH, [])
        base_ev = loaded_ev if loaded_ev else ([] if _OEM_DATA_SOURCE == "real" else json.loads(json.dumps(DEFAULT_SPEC_EVIDENCE, ensure_ascii=False)))
        st.session_state["mock_spec_evidence"] = [_normalize_evidence_rec(e) for e in base_ev]
    else:
        st.session_state["mock_spec_evidence"] = [_normalize_evidence_rec(e) for e in st.session_state["mock_spec_evidence"]]
    return st.session_state["mock_spec_evidence"]


def _save_spec_evidence_list(ev_list):
    normed = [_normalize_evidence_rec(e) for e in ev_list]
    st.session_state["mock_spec_evidence"] = normed
    st.session_state["mock_spec_ver"] = int(st.session_state.get("mock_spec_ver", 0)) + 1
    _save_json_temp(_MOCK_SPEC_EV_PATH, normed)


def _bump_proposal_version():
    """案件切替・新規作成時に前案件のウィジェット残留キーを一括クリアし、上書き戻りを完全防止"""
    st.session_state["mock_prop_ver"] = int(st.session_state.get("mock_prop_ver", 0)) + 1
    clear_prefixes = (
        "hdr_prop_name_in", "hdr_meta_", "m_pack_", "m_labor_", "m_ship_",
        "m_memo_", "m_pm_", "m_bp_", "m_adj_", "m_oh_", "m_ship_inc_",
        "m_rec_", "bom_rec_", "bom_memo_",
    )
    for k in list(st.session_state.keys()):
        if k in ("m_tmgn_in", "m_oq_in") or any(k.startswith(p) for p in clear_prefixes):
            st.session_state.pop(k, None)


def _collect_plan_evidences(items_detail, include_unknown=False, only_shareable=True):
    """カート内商品に紐づく試験エビデンスを抽出（既定は社外提出OKかつ要再確認OFFの ◎対応 のみ）"""
    skus = {it["sku"] for it in (items_detail or []) if isinstance(it, dict) and it.get("sku")}
    if not skus:
        return []
    ev_all = _get_spec_evidence_list()
    out = []
    for e in ev_all:
        if e.get("sku") not in skus:
            continue
        jdg = e.get("judge", "？")
        if include_unknown:
            if jdg in ("◎", "？"):
                out.append(e)
        elif jdg == "◎":
            if only_shareable and (not e.get("external_share_ok", True) or e.get("needs_recheck", False)):
                continue
            out.append(e)
    return out


def _render_locked_proposal_banner(key_prefix: str):
    """提案済・成約案件を開いて編集しようとした際の上書き防止ロック注意バナー（流用誘導）"""
    pmeta = {**DEFAULT_PROPOSAL_META, **st.session_state.get("mock_proposal_meta", {})}
    st_now = pmeta.get("status", "作成中")
    if st_now not in ("提案済", "成約"):
        return
    cur_pid = st.session_state.get("mock_proposal_id")
    bc1, bc2 = st.columns([2.6, 1.0], vertical_alignment="center")
    with bc1:
        st.markdown(
            f'<div style="background:#fffbeb; border:1px solid #fcd34d; border-left:4px solid #d97706; border-radius:8px; '
            f'padding:7px 12px; font-size:12px; color:#92400e; margin-bottom:6px;">'
            f'🔒 <b>この案件は【{_html.escape(st_now)}】です。</b>提出時の証跡を守るため、条件を変えて再提案する場合は右のボタンから「流用して新規作成」を推奨します。'
            f'</div>',
            unsafe_allow_html=True,
        )
    with bc2:
        if st.button("流用して新規作成", icon=":material/content_copy:", use_container_width=True, key=f"{key_prefix}_clone_locked_btn"):
            src_rec = next((r for r in st.session_state["mock_proposals"] if r["id"] == cur_pid), None)
            if src_rec:
                _open_proposal(src_rec, as_clone=True)
            else:
                st.session_state["mock_proposal_id"] = None
                st.session_state["mock_proposal_name"] = f"{st.session_state['mock_proposal_name']}（改訂）"
                st.session_state["mock_proposal_meta"]["status"] = "作成中"
                _bump_proposal_version()
                st.session_state["mock_saved_sig"] = ""
                st.session_state["mock_toast_msg"] = "別案件（作成中）として複製しました"
            st.rerun()


# 入札要件キーワード辞書（仕様書テキストから自動検出するルール）
TENDER_REQ_RULES = [
    ("antibacterial", "抗菌試験", "toilet", ["抗菌", "除菌", "jis z 2801", "抗菌試験"]),
    ("deodorant", "消臭試験", "toilet", ["消臭", "アンモニア", "消臭試験"]),
    ("shelf_years", "10年保存", "toilet", ["10年", "１０年", "15年", "１５年", "長期保存", "保存年数"]),
    ("absorption", "凝固・吸水量", "toilet", ["凝固", "吸水", "500ml", "５００ｍｌ"]),
    ("bag_shield", "汚物袋遮光・厚み", "toilet", ["遮光", "透け", "汚物袋", "0.04"]),
    ("odor_test", "臭気透過試験", "odor_bag", ["臭気", "防臭袋", "臭気透過", "におい漏れ", "臭い漏れ"]),
    ("material_layer", "多層フィルム素材", "odor_bag", ["多層", "evoh", "フィルム"]),
    ("temp_range", "耐熱・耐冷温度", "odor_bag", ["耐熱", "耐冷"]),
    ("load_kg", "耐荷重150kg以上", "air_mat", ["耐荷重", "150kg", "１５０", "200kg", "２００", "エアマット", "エアーマット"]),
    ("flame_insul", "防炎・断熱性能", "air_mat", ["防炎", "難燃", "断熱"]),
    ("quietness", "静音性", "air_mat", ["静音", "低騒音", "音が出ない", "カサカサ"]),
]


def _match_tender_requirements(spec_text: str, catalog_all: list, evidence_list: list):
    """仕様書メール・要件テキストから対象要件を抽出し、候補商品×要件の ◎/△/✕/？ 適合表と社内確認文を生成"""
    norm_text = unicodedata.normalize("NFKC", str(spec_text or ""))
    low = norm_text.lower()
    detected = []
    for fk, flbl, scat, kws in TENDER_REQ_RULES:
        if any(kw in low for kw in kws):
            detected.append((fk, flbl, scat))
    # キーワードにヒットしなければ主要5要件をデフォルトで照合
    if not detected:
        detected = [
            ("antibacterial", "抗菌試験", "toilet"),
            ("deodorant", "消臭試験", "toilet"),
            ("odor_test", "臭気透過試験", "odor_bag"),
            ("load_kg", "耐荷重150kg以上", "air_mat"),
            ("flame_insul", "防炎・断熱性能", "air_mat"),
        ]

    target_cats = {scat for _, _, scat in detected}
    # SKUごとの spec_cat & field_key マップを構築
    ev_by_sku = {}
    sku_cats = {}
    for e in evidence_list:
        sk = e.get("sku")
        if not sk:
            continue
        sku_cats[sk] = e.get("spec_cat", "")
        ev_by_sku.setdefault(sk, {})[e.get("field_key")] = e

    # 耐荷重数値指定（例：150kg以上）の数値チェック
    m_kg = re.search(r"(\d{2,3})\s*kg", low)
    req_kg = int(m_kg.group(1)) if m_kg else 150

    cmap = {it["sku"]: it for it in catalog_all}
    rows = []
    unknown_items = []
    alt_suggestions = []
    seen_alt = set()
    for sk, scat in sku_cats.items():
        if scat not in target_cats:
            continue
        c_item = cmap.get(sk)
        if not c_item:
            continue
        fmap = ev_by_sku.get(sk, {})
        rel_reqs = [(fk, flbl) for fk, flbl, sc in detected if sc == scat]
        score = 0
        ok_cnt = 0
        unk_cnt = 0
        cells = {}
        for fk, flbl in rel_reqs:
            ev = fmap.get(fk)
            if not ev:
                jdg = "？"
                val = "DB未登録"
            else:
                jdg = ev.get("judge", "？")
                val = ev.get("value", "")
                if ev.get("needs_recheck") and jdg == "◎":
                    jdg = "△"
                if fk == "load_kg" and jdg in ("◎", "△"):
                    m_vkg = re.search(r"(\d{2,3})\s*kg", str(val).lower())
                    if m_vkg and int(m_vkg.group(1)) < req_kg:
                        jdg = "✕"
                if jdg in ("✕", "△", "？") and str(ev.get("alt_sku", "")).strip():
                    akey = (sk, fk)
                    if akey not in seen_alt:
                        seen_alt.add(akey)
                        alt_suggestions.append(f"・{c_item['name']}〔{flbl}：{jdg}〕→ {ev['alt_sku'].strip()}")
            cells[flbl] = jdg
            if jdg == "◎":
                score += 3
                ok_cnt += 1
            elif jdg == "△":
                score += 1
            elif jdg == "？":
                unk_cnt += 1
                unknown_items.append({"sku": sk, "name": c_item["name"], "field": flbl, "note": val})
            else:
                score -= 2
        rows.append({
            "sku": sk,
            "spec_cat": SPEC_CAT_LABEL.get(scat, scat),
            "name": c_item["name"],
            "cost": c_item["cost"],
            "score": score,
            "ok_cnt": ok_cnt,
            "req_cnt": len(rel_reqs),
            "unk_cnt": unk_cnt,
            "cells": cells,
        })

    rows.sort(key=lambda r: (-r["score"], -r["ok_cnt"], r["cost"]))

    # ？未確認だけの社内確認メッセージ自動生成
    ask_msg = ""
    if unknown_items:
        # 件名・冒頭に社名が入っていれば拾う
        m_co = re.search(r"([^\s、。・\n]{2,12}様)", str(spec_text or ""))
        co_pref = f"{m_co.group(1)}の入札・仕様確認案件につきまして、" if m_co else "法人入札・仕様確認案件につきまして、"
        bullets = "\n".join(
            f"・{u['name']}（{u['sku']}）：【{u['field']}】の試験データ・成績書PDFの有無"
            + (f"（現状メモ：{u['note']}）" if u["note"] and u["note"] != "DB未登録" else "")
            for u in unknown_items
        )
        ask_msg = (
            f"お疲れ様です。\n"
            f"{co_pref}社内の仕様・試験DBで未確認となっている下記 {len(unknown_items)}点 の有無をご確認いただけますでしょうか？\n\n"
            f"{bullets}\n\n"
            f"お手数ですが、対応可否と試験成績書（PDF）があればご共有いただけますと幸いです。\n"
            f"確認できた内容はそのままダッシュボードの「仕様・試験DB」へ登録しておきます。よろしくお願いいたします。"
        )
    return {
        "detected": detected,
        "rows": rows,
        "unknown_items": unknown_items,
        "alt_suggestions": alt_suggestions,
        "ask_msg": ask_msg,
    }


def _build_seed_proposals():
    """初回表示用のダミー過去提案＆テスト案件4件（通常法人＋サイボウ様入札案件サンプル）"""
    return [
        {
            "id": "PROP-SEED-4",
            "name": "サイボウ様 災害備蓄品入札案件（抗菌・耐荷重指定）",
            "workspace": "set",
            "company_id": "COMP-C",
            "company_name": "サンプル防災サービス株式会社",
            "order_qty": 300,
            "target_mgn": 30,
            "plan_count": 2,
            "saved_at": "12/25 17:20",
            "meta": {
                **DEFAULT_PROPOSAL_META,
                "channel": "direct",
                "proposal_type": "tender",
                "status": "提案済",
                "contact_name": "総務・入札担当 サイボウ様",
                "purpose": "自治体・施設・マンション向け備蓄",
                "delivery_due": "2月中旬 指定倉庫一括納品",
                "budget_cap": "1セット税別5,000円以内",
                "hearing_memo": "入札仕様書に合わせて抗菌・消臭試験◎トイレ＋7層防臭袋＋耐荷重200kg防炎エアマットで構成。",
                "req_memo": "【入札必須要件】①防災トイレ：抗菌試験(JIS)＋消臭試験＋10年保存必須、②防臭袋：臭気透過試験あり、③エアマット：耐荷重150kg以上・防炎（120kgコンパクトマットは見送り→高耐久200kg採用）",
            },
            "plans": [
                {
                    "id": "SET-TENDER-A",
                    "name": "A案：サイボウ様入札 必須要件フル適合",
                    "is_recommended": True,
                    "tags": ["オフィス用", "在宅用"],
                    "price": 4800,
                    "price_mode": "company_stack",
                    "price_adjust": 0,
                    "overhead_markup": False,
                    "shipping_included": True,
                    "pack_name": "撥水防災リュック",
                    "pack_cost": 580,
                    "labor_cost": 200,
                    "ship_cost": 450,
                    "memo": "抗菌・消臭トイレ＋臭気透過試験済防臭袋＋耐荷重200kg防炎エアマットの全試験書提出可モデル",
                    "items": [
                        {"sku": "DMY-HY01", "qty": 1},
                        {"sku": "DMY-HY05", "qty": 1},
                        {"sku": "DMY-WM05", "qty": 1},
                        {"sku": "DMY-LT02", "qty": 1},
                        {"sku": "DMY-FD01", "qty": 1},
                    ],
                },
                {
                    "id": "SET-TENDER-B",
                    "name": "B案：A4BOX省スペース代替案",
                    "is_recommended": False,
                    "tags": ["オフィス用"],
                    "price": 4200,
                    "price_mode": "company_stack",
                    "price_adjust": 0,
                    "overhead_markup": False,
                    "shipping_included": True,
                    "pack_name": "A4ファイル型 備蓄BOX",
                    "pack_cost": 280,
                    "labor_cost": 150,
                    "ship_cost": 400,
                    "memo": "書庫保管優先時のコストダウン代替案（必須試験エビデンス維持）",
                    "items": [
                        {"sku": "DMY-HY01", "qty": 1},
                        {"sku": "DMY-HY05", "qty": 1},
                        {"sku": "DMY-WM05", "qty": 1},
                        {"sku": "DMY-LT01", "qty": 1},
                    ],
                },
            ],
        },
        {
            "id": "PROP-SEED-1",
            "name": "ダミー物産様 本社オフィス備蓄（300名）",
            "workspace": "set",
            "company_id": "COMP-A",
            "company_name": "ダミー物産株式会社",
            "order_qty": 300,
            "target_mgn": 30,
            "plan_count": 3,
            "saved_at": "12/20 15:30",
            "meta": {**DEFAULT_PROPOSAL_META, "channel": "direct", "proposal_type": "normal", "status": "成約", "contact_name": "総務部 佐藤様", "purpose": "従業員の帰宅困難対策（オフィス備蓄）", "delivery_due": "1月中旬 一括納品", "budget_cap": "税込130万円以内", "hearing_memo": "A4書庫に収まるB案（4,000円）で稟議通過・成約！次回5年後の更新案内予定。", "req_memo": "デスク引き出し＆A4書庫収納必須。食料は5年保存希望。"},
            "plans": json.loads(json.dumps(DEFAULT_PRESET_SETS, ensure_ascii=False)),
        },
        {
            "id": "PROP-SEED-2",
            "name": "モック商事様 法人配布ノベルティ案件",
            "workspace": "set",
            "company_id": "COMP-B",
            "company_name": "モック商事株式会社",
            "order_qty": 200,
            "target_mgn": 32,
            "plan_count": 2,
            "saved_at": "12/23 11:15",
            "meta": {**DEFAULT_PROPOSAL_META, "channel": "wholesale", "proposal_type": "normal", "status": "提案済", "contact_name": "営業企画 鈴木様", "purpose": "顧客配布・周年記念ノベルティ", "delivery_due": "2月末納品希望", "budget_cap": "下代3,000円前後", "hearing_memo": "卸案件のため参考上代付きで2案提出済。年明けに先方回答待ち。", "req_memo": "名入れ帯オプション検討中。"},
            "plans": json.loads(json.dumps(DEFAULT_PRESET_SETS[:2], ensure_ascii=False)),
        },
        {
            "id": "PROP-SEED-3",
            "name": "サンプル防災様 オリジナル50回トイレOEM試算",
            "workspace": "parts",
            "company_id": "COMP-C",
            "company_name": "サンプル防災サービス株式会社",
            "order_qty": 500,
            "target_mgn": 35,
            "plan_count": 3,
            "saved_at": "12/24 16:40",
            "meta": {**DEFAULT_PROPOSAL_META, "channel": "wholesale", "proposal_type": "tender", "status": "見送り", "contact_name": "商品部 田中様", "purpose": "その他・オリジナルOEM企画", "delivery_due": "ご発注後 約4週間", "budget_cap": "1個下代2,500円目標", "hearing_memo": "凝固剤Aでは予算オーバーで見送り。凝固剤B＋白無地箱でリベンジ再提案候補。", "req_memo": "見送り理由：凝固剤A指定だと予算2,500円を300円超過。凝固剤Bの抗菌試験書が取れれば再提案可能。"},
            "plans": [],  # DEFAULT_BOM_PLANS定義後に補完
        },
    ]




def _persist_templates():
    _save_json_temp(
        _MOCK_TEMPLATES_PATH,
        {"set": st.session_state["mock_set_templates"], "parts": st.session_state["mock_bom_templates"]},
    )


def _compute_proposal_sig():
    ws = st.session_state.get("mock_workspace", "set")
    if ws in ("archive", "spec_db"):
        return st.session_state.get("mock_saved_sig", "")
    plans = st.session_state["mock_bom_plans"] if ws == "parts" else st.session_state["mock_sets"]
    payload = {
        "ws": ws,
        "name": st.session_state.get("mock_proposal_name", ""),
        "cid": st.session_state.get("mock_company_id", "STD"),
        "oqty": int(st.session_state.get("mock_order_qty", 100)),
        "tmgn": int(st.session_state.get("mock_target_mgn", 30)),
        "meta": st.session_state.get("mock_proposal_meta", DEFAULT_PROPOSAL_META),
        "plans": plans,
    }
    return hashlib.md5(json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()


def _is_proposal_dirty():
    if st.session_state.get("mock_workspace") in ("archive", "spec_db"):
        return False
    return _compute_proposal_sig() != st.session_state.get("mock_saved_sig", "")


def _save_active_proposal(as_new_name=None):
    """現在の商談案件（A/B/C案まるごと＋カルテ＋取引条件）を保存または別名保存"""
    ws = st.session_state.get("mock_workspace", "set")
    if ws in ("archive", "spec_db"):
        ws = "set"
    cid = st.session_state.get("mock_company_id", "STD")
    comp = COMPANY_MAP.get(cid, DUMMY_COMPANIES[0])
    plans = st.session_state["mock_bom_plans"] if ws == "parts" else st.session_state["mock_sets"]
    if as_new_name is not None:
        st.session_state["mock_proposal_name"] = as_new_name.strip() or f"{comp['name']} ご提案"
        pid = f"PROP-{datetime.now().strftime('%Y%m%d%H%M%S')}-{len(st.session_state['mock_proposals']) + 1}"
        st.session_state["mock_proposal_id"] = pid
    else:
        pid = st.session_state.get("mock_proposal_id")
        if not pid:
            pid = f"PROP-{datetime.now().strftime('%Y%m%d%H%M%S')}-{len(st.session_state['mock_proposals']) + 1}"
            st.session_state["mock_proposal_id"] = pid

    rec = {
        "id": pid,
        "name": st.session_state["mock_proposal_name"],
        "workspace": ws,
        "company_id": cid,
        "company_name": comp["name"],
        "order_qty": int(st.session_state.get("mock_order_qty", 100)),
        "target_mgn": int(st.session_state.get("mock_target_mgn", 30)),
        "plan_count": len(plans),
        "saved_at": datetime.now().strftime("%m/%d %H:%M"),
        "meta": json.loads(json.dumps(st.session_state.get("mock_proposal_meta", DEFAULT_PROPOSAL_META), ensure_ascii=False)),
        "plans": json.loads(json.dumps(plans, ensure_ascii=False)),
    }
    props = [p for p in st.session_state["mock_proposals"] if p["id"] != pid]
    props.insert(0, rec)
    st.session_state["mock_proposals"] = props
    _save_json_temp(_MOCK_PROPOSALS_PATH, props)
    st.session_state["mock_saved_sig"] = _compute_proposal_sig()
    return rec


def _open_proposal(rec: dict, as_clone: bool = False):
    """保存済み案件（A/B/C案まるごと＋カルテ）を復元（as_clone=Trueで別案件として流用）"""
    ws = rec.get("workspace", "set")
    cid = rec.get("company_id", "STD")
    if cid in COMPANY_MAP:
        st.session_state["mock_company_id"] = cid
        st.session_state["_mock_pending_company_id"] = cid
    st.session_state["mock_workspace"] = ws
    st.session_state["_mock_pending_ws"] = ws
    st.session_state["mock_proposal_id"] = None if as_clone else rec["id"]
    st.session_state["mock_proposal_name"] = f"{rec['name']}（流用）" if as_clone else rec["name"]
    st.session_state["mock_order_qty"] = max(1, int(rec.get("order_qty", 100)))
    st.session_state["mock_target_mgn"] = int(rec.get("target_mgn", 30))
    st.session_state["mock_proposal_meta"] = {
        **DEFAULT_PROPOSAL_META,
        **json.loads(json.dumps(rec.get("meta", {}), ensure_ascii=False)),
    }
    if as_clone:
        st.session_state["mock_proposal_meta"]["status"] = "作成中"
        st.session_state["mock_internal_mode"] = True
        st.session_state["_mock_pending_internal"] = True
    plans_cp = json.loads(json.dumps(rec.get("plans", []), ensure_ascii=False))
    if ws == "parts":
        st.session_state["mock_bom_plans"] = plans_cp or [{**p, "lines": [dict(x) for x in p["lines"]]} for p in DEFAULT_BOM_PLANS]
        _sync_active_bom(st.session_state["mock_bom_plans"][0]["id"])
    else:
        st.session_state["mock_sets"] = plans_cp or [{**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]} for s in DEFAULT_PRESET_SETS]
        _reset_set_price_widget_keys(st.session_state["mock_sets"][0]["id"])
        _sync_active_set(st.session_state["mock_sets"][0]["id"])
    st.session_state["mock_saved_sig"] = "" if as_clone else _compute_proposal_sig()
    _bump_proposal_version()
    st.session_state["mock_toast_msg"] = f"案件「{st.session_state['mock_proposal_name']}」を{'流用コピー' if as_clone else '開き'}ました"


def _create_new_blank_proposal(new_name: str, ws: str, company_obj: dict, channel: str = "direct"):
    """白紙の新規案件を作成し、すぐ編集モードで開始"""
    ws_clean = "parts" if ws == "parts" else "set"
    st.session_state["mock_proposal_id"] = None
    st.session_state["mock_proposal_name"] = new_name.strip() or f"{company_obj['name'][:10]} 新規ご提案"
    st.session_state["mock_proposal_meta"] = {**DEFAULT_PROPOSAL_META, "channel": channel, "status": "作成中"}
    st.session_state["mock_workspace"] = ws_clean
    st.session_state["_mock_pending_ws"] = ws_clean
    st.session_state["mock_internal_mode"] = True
    st.session_state["_mock_pending_internal"] = True
    if ws_clean == "parts":
        blank_b = {
            "id": "BOM-NEW-1",
            "name": "A案：新規部材プラン",
            "is_recommended": True,
            "use_count": 50,
            "price_mode": "margin_auto",
            "sell_price": 2500,
            "target_margin": 35,
            "lot_qty": 500,
            "memo": "",
            "lines": [],
        }
        st.session_state["mock_bom_plans"] = [blank_b]
        _sync_active_bom("BOM-NEW-1")
    else:
        blank_s = {
            "id": "SET-NEW-1",
            "name": "A案：新規防災セット",
            "is_recommended": True,
            "tags": ["オフィス用"],
            "price": 4000,
            "price_mode": "company_stack",
            "price_adjust": 0,
            "overhead_markup": False,
            "shipping_included": True,
            "pack_name": "A4ファイル型 備蓄BOX",
            "pack_cost": 280,
            "labor_cost": 150,
            "ship_cost": 400,
            "memo": "",
            "items": [],
        }
        st.session_state["mock_sets"] = [blank_s]
        _reset_set_price_widget_keys("SET-NEW-1")
        _sync_active_set("SET-NEW-1")
    st.session_state["mock_saved_sig"] = ""
    _bump_proposal_version()
    st.session_state["mock_toast_msg"] = f"新規案件「{st.session_state['mock_proposal_name']}」を作成しました"


def _set_recommended_exclusive(plans_list, target_id, value: bool):
    """★イチオシ案を1案件につき1案だけ排他設定（他案の古いトグルキーも安全クリア）"""
    for p in plans_list:
        is_tgt = (p["id"] == target_id)
        p["is_recommended"] = (bool(value) and is_tgt)
        if not is_tgt:
            st.session_state.pop(f"m_rec_{p['id']}", None)
            st.session_state.pop(f"bom_rec_{p['id']}", None)


def _next_plan_letter(plans_list):
    letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    idx = len(plans_list)
    return f"{letters[idx]}案" if idx < len(letters) else f"案{idx + 1}"


def _add_blank_set_plan():
    lbl = _next_plan_letter(st.session_state["mock_sets"])
    nid = f"SET-BLANK-{datetime.now().strftime('%H%M%S')}-{len(st.session_state['mock_sets']) + 1}"
    st.session_state["mock_sets"].append({
        "id": nid,
        "name": f"{lbl}：新規プラン",
        "is_recommended": False,
        "tags": ["在宅用"],
        "price": 4000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "A4ファイル型 備蓄BOX",
        "pack_cost": 280,
        "labor_cost": 150,
        "ship_cost": 400,
        "memo": "",
        "items": [],
    })
    _sync_active_set(nid)


def _add_template_set_plan(tpl: dict):
    lbl = _next_plan_letter(st.session_state["mock_sets"])
    nid = f"SET-TPL-{datetime.now().strftime('%H%M%S')}-{len(st.session_state['mock_sets']) + 1}"
    cp = json.loads(json.dumps(tpl, ensure_ascii=False))
    cp["id"] = nid
    cp["name"] = f"{lbl}：{cp['name'].split('：')[-1]}"
    cp["is_recommended"] = False
    st.session_state["mock_sets"].append(cp)
    _sync_active_set(nid)


def _add_blank_bom_plan():
    lbl = _next_plan_letter(st.session_state["mock_bom_plans"])
    nid = f"BOM-BLANK-{datetime.now().strftime('%H%M%S')}-{len(st.session_state['mock_bom_plans']) + 1}"
    st.session_state["mock_bom_plans"].append({
        "id": nid,
        "name": f"{lbl}：新規部材プラン",
        "is_recommended": False,
        "use_count": 50,
        "price_mode": "margin_auto",
        "sell_price": 2500,
        "target_margin": 35,
        "lot_qty": 500,
        "memo": "",
        "lines": [],
    })
    _sync_active_bom(nid)


def _add_template_bom_plan(tpl: dict):
    lbl = _next_plan_letter(st.session_state["mock_bom_plans"])
    nid = f"BOM-TPL-{datetime.now().strftime('%H%M%S')}-{len(st.session_state['mock_bom_plans']) + 1}"
    cp = json.loads(json.dumps(tpl, ensure_ascii=False))
    cp["id"] = nid
    cp["name"] = f"{lbl}：{cp['name'].split('：')[-1]}"
    cp["is_recommended"] = False
    st.session_state["mock_bom_plans"].append(cp)
    _sync_active_bom(nid)

# ==========================================================
# 3B. 部材見積（BOM）ダミーマスター・計算・Excel・メールロジック
# ==========================================================
PART_CATEGORIES = [
    ("coagulant", "凝固剤"),
    ("bag", "処理袋"),
    ("odor_bag", "防臭外袋"),
    ("glove", "手袋"),
    ("box", "化粧箱"),
    ("manual", "取説"),
    ("label", "シール"),
    ("labor", "加工工賃"),
    ("logistics", "物流費"),
]
PART_CAT_META = dict(PART_CATEGORIES)
SCALE_LABELS = {"per_use": "回数連動", "per_10": "10回毎", "fixed": "固定"}

DUMMY_PARTS = [
    {"id": "P-CG-A", "cat": "coagulant", "name": "凝固剤A（国産・10年高品質）", "unit_cost": 22.0, "unit": "袋", "scale_mode": "per_use", "spec": "抗菌消臭・10年長期保存"},
    {"id": "P-CG-B", "cat": "coagulant", "name": "凝固剤B（標準・10年保存）", "unit_cost": 16.0, "unit": "袋", "scale_mode": "per_use", "spec": "標準吸水・10年保存"},
    {"id": "P-CG-C", "cat": "coagulant", "name": "凝固剤C（コスパ・7年保存）", "unit_cost": 12.0, "unit": "袋", "scale_mode": "per_use", "spec": "低単価・7年保存"},
    {"id": "P-BG-A", "cat": "bag", "name": "処理袋A（厚手0.04mm黒）", "unit_cost": 12.0, "unit": "枚", "scale_mode": "per_use", "spec": "破れにくい厚手・透け防止黒"},
    {"id": "P-BG-B", "cat": "bag", "name": "処理袋B（標準0.03mm黒）", "unit_cost": 8.5, "unit": "枚", "scale_mode": "per_use", "spec": "標準仕様・黒色ポリ袋"},
    {"id": "P-BG-C", "cat": "bag", "name": "処理袋C（薄手0.025mm）", "unit_cost": 6.5, "unit": "枚", "scale_mode": "per_use", "spec": "コスト重視仕様"},
    {"id": "P-OD-A", "cat": "odor_bag", "name": "防臭外袋A（高機能防臭）", "unit_cost": 24.0, "unit": "枚", "scale_mode": "per_10", "spec": "10回分をまとめて強力防臭"},
    {"id": "P-OD-B", "cat": "odor_bag", "name": "防臭外袋B（標準防臭）", "unit_cost": 14.0, "unit": "枚", "scale_mode": "per_10", "spec": "標準防臭チャック袋"},
    {"id": "P-GL-A", "cat": "glove", "name": "使い捨てポリ手袋（10双）", "unit_cost": 35.0, "unit": "組", "scale_mode": "fixed", "spec": "衛生用ディスポ手袋"},
    {"id": "P-BX-A", "cat": "box", "name": "フルカラー化粧箱（A4備蓄型）", "unit_cost": 145.0, "unit": "箱", "scale_mode": "fixed", "spec": "本棚収納OK・オリジナル印刷対応"},
    {"id": "P-BX-B", "cat": "box", "name": "2色印刷クラフト化粧箱", "unit_cost": 95.0, "unit": "箱", "scale_mode": "fixed", "spec": "法人向けシンプルデザイン"},
    {"id": "P-BX-C", "cat": "box", "name": "白無地ダンボール箱", "unit_cost": 65.0, "unit": "箱", "scale_mode": "fixed", "spec": "コスト重視・ラベル貼付向け"},
    {"id": "P-MN-A", "cat": "manual", "name": "カラーイラスト取扱説明書", "unit_cost": 18.0, "unit": "枚", "scale_mode": "fixed", "spec": "図解入りで迷わず使える"},
    {"id": "P-MN-B", "cat": "manual", "name": "モノクロ取扱説明書", "unit_cost": 7.0, "unit": "枚", "scale_mode": "fixed", "spec": "簡易モノクロ印刷"},
    {"id": "P-LB-A", "cat": "label", "name": "JAN・名入れシール", "unit_cost": 9.0, "unit": "枚", "scale_mode": "fixed", "spec": "JAN・社名表記ラベル"},
    {"id": "P-LB-50", "cat": "labor", "name": "セット封入工賃（50回相当）", "unit_cost": 130.0, "unit": "式", "scale_mode": "fixed", "spec": "袋詰め・検品・箱入作業"},
    {"id": "P-LB-100", "cat": "labor", "name": "セット封入工賃（100回相当）", "unit_cost": 190.0, "unit": "式", "scale_mode": "fixed", "spec": "大口封入・検品作業"},
    {"id": "P-LG-A", "cat": "logistics", "name": "国内検品・納品物流費", "unit_cost": 110.0, "unit": "式", "scale_mode": "fixed", "spec": "倉庫検品・出荷送料按分"},
]

DEFAULT_BOM_PLANS = [
    {
        "id": "BOM-A",
        "name": "A案：防災トイレ50回 高品質",
        "is_recommended": True,
        "use_count": 50,
        "price_mode": "margin_auto",
        "sell_price": 3600,
        "target_margin": 35,
        "lot_qty": 500,
        "memo": "国産10年凝固剤＋厚手処理袋＋A4カラー箱のプレミアム仕様",
        "lines": [
            {"part_id": "P-CG-A", "qty_override": None},
            {"part_id": "P-BG-A", "qty_override": None},
            {"part_id": "P-OD-A", "qty_override": None},
            {"part_id": "P-GL-A", "qty_override": None},
            {"part_id": "P-BX-A", "qty_override": None},
            {"part_id": "P-MN-A", "qty_override": None},
            {"part_id": "P-LB-A", "qty_override": None},
            {"part_id": "P-LB-50", "qty_override": None},
            {"part_id": "P-LG-A", "qty_override": None},
        ],
    },
    {
        "id": "BOM-B",
        "name": "B案：防災トイレ50回 コスパ",
        "use_count": 50,
        "price_mode": "margin_auto",
        "sell_price": 2650,
        "target_margin": 35,
        "lot_qty": 500,
        "memo": "標準10年凝固剤＋白無地箱で価格競争力を高めた定番OEM仕様",
        "lines": [
            {"part_id": "P-CG-B", "qty_override": None},
            {"part_id": "P-BG-B", "qty_override": None},
            {"part_id": "P-OD-B", "qty_override": None},
            {"part_id": "P-BX-C", "qty_override": None},
            {"part_id": "P-MN-B", "qty_override": None},
            {"part_id": "P-LB-A", "qty_override": None},
            {"part_id": "P-LB-50", "qty_override": None},
            {"part_id": "P-LG-A", "qty_override": None},
        ],
    },
    {
        "id": "BOM-C",
        "name": "C案：防災トイレ100回 法人備蓄",
        "use_count": 100,
        "price_mode": "margin_auto",
        "sell_price": 4600,
        "target_margin": 35,
        "lot_qty": 300,
        "memo": "オフィス・自治体向けの大容量100回備蓄モデル",
        "lines": [
            {"part_id": "P-CG-B", "qty_override": None},
            {"part_id": "P-BG-B", "qty_override": None},
            {"part_id": "P-OD-B", "qty_override": None},
            {"part_id": "P-BX-B", "qty_override": None},
            {"part_id": "P-MN-A", "qty_override": None},
            {"part_id": "P-LB-A", "qty_override": None},
            {"part_id": "P-LB-100", "qty_override": None},
            {"part_id": "P-LG-A", "qty_override": None},
        ],
    },
]



def _get_parts_map():
    return {p["id"]: p for p in st.session_state["mock_parts"]}


def _get_active_bom():
    for p in st.session_state["mock_bom_plans"]:
        if p["id"] == st.session_state["mock_bom_active_id"]:
            return p
    st.session_state["mock_bom_active_id"] = st.session_state["mock_bom_plans"][0]["id"]
    return st.session_state["mock_bom_plans"][0]


def _sync_active_bom(new_bid):
    st.session_state["mock_bom_active_id"] = new_bid
    st.session_state["_mock_pending_bom_id"] = new_bid
    st.session_state["mock_bom_ver"] += 1


def _resolve_part_qty(part_info, use_count, qty_override):
    if qty_override is not None:
        return max(0, int(qty_override)), True
    sm = part_info.get("scale_mode", "fixed")
    if sm == "per_use":
        return max(1, int(use_count)), False
    if sm == "per_10":
        return max(1, int((int(use_count) + 9) // 10)), False
    return 1, False


def calc_bom_metrics(plan_obj, parts_map):
    uses = max(1, int(plan_obj.get("use_count", 50) or 50))
    lot = max(1, int(plan_obj.get("lot_qty", 500) or 500))
    t_mgn = min(80, max(5, int(plan_obj.get("target_margin", 35) or 35)))
    details = []
    unit_cost_total = 0.0
    for idx_l, ln in enumerate(plan_obj.get("lines", [])):
        pinfo = parts_map.get(ln["part_id"])
        if not pinfo:
            continue
        q, is_ov = _resolve_part_qty(pinfo, uses, ln.get("qty_override"))
        sub = round(float(pinfo["unit_cost"]) * q, 1)
        unit_cost_total += sub
        details.append({
            **pinfo,
            "line_idx": idx_l,
            "part_id": pinfo["id"],
            "cat_label": PART_CAT_META.get(pinfo["cat"], "その他"),
            "qty": q,
            "is_override": is_ov,
            "sub_cost": sub,
        })
    unit_cost_total = round(unit_cost_total, 1)
    unit_cost_int = int(round(unit_cost_total))
    rec_sell = int(round((unit_cost_total / (1.0 - t_mgn / 100.0)) / 10.0) * 10) if unit_cost_total > 0 else 0
    pmode = plan_obj.get("price_mode", "margin_auto")
    sell_price = rec_sell if pmode == "margin_auto" else int(plan_obj.get("sell_price", rec_sell) or 0)
    profit = sell_price - unit_cost_total
    profit_int = int(round(profit))
    mgn_pct = round(profit / sell_price * 100.0, 1) if sell_price > 0 else 0.0
    return {
        "parts_detail": details,
        "use_count": uses,
        "lot_qty": lot,
        "target_margin": t_mgn,
        "unit_cost_total": unit_cost_total,
        "unit_cost_int": unit_cost_int,
        "cost_per_use": round(unit_cost_total / uses, 1),
        "recommended_sell_price": rec_sell,
        "sell_price": sell_price,
        "sell_per_use": round(sell_price / uses, 1),
        "profit_int": profit_int,
        "margin_pct": mgn_pct,
        "lot_sales_total": sell_price * lot,
        "lot_cost_total": int(round(unit_cost_total * lot)),
        "lot_profit_total": int(round(profit * lot)),
    }


def simulate_bom_swap_delta(plan_obj, parts_map, line_idx, new_part_id):
    cur_m = calc_bom_metrics(plan_obj, parts_map)
    alt_lines = [dict(x) for x in plan_obj.get("lines", [])]
    if 0 <= line_idx < len(alt_lines):
        alt_lines[line_idx]["part_id"] = new_part_id
        alt_lines[line_idx]["qty_override"] = None
    alt_m = calc_bom_metrics({**plan_obj, "lines": alt_lines}, parts_map)
    return round(alt_m["unit_cost_total"] - cur_m["unit_cost_total"], 1)


def build_bom_excel_bytes(plan_obj, bm, company_obj):
    """部材見積・社外提出用仕様提案書Excel（部材仕入単価・原価・工賃・物流費完全カット）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OEM部材仕様書"
    f_title = Font(name="Yu Gothic", size=14, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=13, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:E1")
    pref = f"{company_obj['name']} 様向け " if company_obj["id"] != "STD" else ""
    ws["A1"] = f"{pref}オリジナルOEM 仕様ご提案書（{plan_obj['name']}）"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_top
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws["A3"] = "ご提供下代（1個・税別）"
    ws["A3"].font = f_hdr
    ws["B3"] = f"¥{bm['sell_price']:,}（1回あたり 約¥{bm['sell_per_use']:,.1f}）"
    ws["B3"].font = f_price
    ws.merge_cells("B3:C3")
    ws["D3"] = "想定ロット"
    ws["D3"].font = f_hdr
    ws["E3"] = f"{bm['lot_qty']:,}個（合計 ¥{bm['lot_sales_total']:,}）"
    ws["E3"].font = f_body

    for ci, h in enumerate(["No.", "区分", "採用仕様", "入数", "特徴・仕様"], 1):
        c = ws.cell(row=5, column=ci, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    pub_parts = [x for x in bm["parts_detail"] if x["cat"] not in ("labor", "logistics")]
    for idx, pt in enumerate(pub_parts, 1):
        rr = 5 + idx
        for ci, v in enumerate([idx, pt["cat_label"], pt["name"], f"{pt['qty']:,}{pt['unit']}", pt["spec"]], 1):
            c = ws.cell(row=rr, column=ci, value=v)
            c.font = f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4) else "left", vertical="center")

    for col_l, w in [("A", 6), ("B", 14), ("C", 34), ("D", 12), ("E", 36)]:
        ws.column_dimensions[col_l].width = w
    _apply_excel_a4_landscape(ws)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_multi_bom_excel_bytes(bom_metrics_list, company_obj):
    """部材A/B/C複数案まとめ1ブックExcel（原価・仕入単価・工賃・物流費完全カット）"""
    wb = openpyxl.Workbook()
    f_title = Font(name="Yu Gothic", size=14, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=12, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws0 = wb.active
    ws0.title = "仕様比較一覧"
    last_col = max(4, 1 + len(bom_metrics_list))
    ws0.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    pref = f"{company_obj['name']} 様向け " if company_obj["id"] != "STD" else ""
    ws0.cell(row=1, column=1, value=f"{pref}オリジナルOEM 仕様比較ご提案書（全{len(bom_metrics_list)}案）")
    ws0.cell(row=1, column=1).font = f_title
    ws0.cell(row=1, column=1).fill = fill_top
    ws0.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws0.row_dimensions[1].height = 30

    ws0.cell(row=3, column=1, value="項目").font = f_hdr
    ws0.cell(row=3, column=1).fill = fill_hdr
    ws0.cell(row=3, column=1).border = bd
    for idx_m, (po, _pm) in enumerate(bom_metrics_list):
        c = ws0.cell(row=3, column=2 + idx_m, value=po["name"])
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    ov = [
        ("おすすめ", lambda po, pm: "★ おすすめプラン" if po.get("is_recommended") else "—"),
        ("ご提供下代（1個・税別）", lambda po, pm: f"¥{pm['sell_price']:,}"),
        ("1回あたり単価目安", lambda po, pm: f"約¥{pm['sell_per_use']:,.1f}（{pm['use_count']}回分）"),
        ("想定ロット合計", lambda po, pm: f"{pm['lot_qty']:,}個 計¥{pm['lot_sales_total']:,}"),
        ("提案ポイント", lambda po, pm: po.get("memo", "") or "—"),
    ]
    for r_i, (lbl, fn) in enumerate(ov):
        rr = 4 + r_i
        ws0.cell(row=rr, column=1, value=lbl).font = f_hdr
        ws0.cell(row=rr, column=1).border = bd
        for idx_m, (po, pm) in enumerate(bom_metrics_list):
            c = ws0.cell(row=rr, column=2 + idx_m, value=fn(po, pm))
            c.font = f_price if r_i in (0, 1) else f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if r_i < 4 else "left", vertical="center", wrap_text=(r_i == 4))

    pub_cats = [c for c in PART_CATEGORIES if c[0] not in ("labor", "logistics")]
    for r_i, (ck, clbl) in enumerate(pub_cats):
        rr = 10 + r_i
        ws0.cell(row=rr, column=1, value=clbl).font = f_hdr
        ws0.cell(row=rr, column=1).fill = fill_hdr
        ws0.cell(row=rr, column=1).border = bd
        for idx_m, (_po, pm) in enumerate(bom_metrics_list):
            hits = [x for x in pm["parts_detail"] if x["cat"] == ck]
            txt = " ＋ ".join(f"{x['name']} ×{x['qty']}" for x in hits) if hits else "—"
            c = ws0.cell(row=rr, column=2 + idx_m, value=txt)
            c.font = f_body
            c.border = bd

    ws0.column_dimensions["A"].width = 22
    for idx_m in range(len(bom_metrics_list)):
        ws0.column_dimensions[openpyxl.utils.get_column_letter(2 + idx_m)].width = 30
    _apply_excel_a4_landscape(ws0)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_bom_followup_email(bom_metrics_list, company_obj, tone="formal"):
    """部材見積用フォローメール生成（原価・工賃・物流費完全除外）"""
    comp_nm = company_obj["name"] if company_obj["id"] != "STD" else "〇〇株式会社"
    is_multi = len(bom_metrics_list) >= 2
    if tone == "followup":
        subj = f"【お礼・OEM仕様ご提案】オリジナル防災トイレ {'比較' + str(len(bom_metrics_list)) + '案' if is_multi else bom_metrics_list[0][0]['name']} のご案内（{comp_nm} 様）"
        lead = f"{comp_nm}\nご担当者様\n\nいつも大変お世話になっております。\n本日はお打ち合わせのお時間をいただき誠にありがとうございました。\n\nご相談いただきましたオリジナル仕様につきまして、下記の通りお見積・仕様案をまとめました。添付Excelもあわせてご確認ください。"
    else:
        subj = f"【OEM仕様ご提案】オリジナル防災トイレ {'比較' + str(len(bom_metrics_list)) + '案' if is_multi else bom_metrics_list[0][0]['name']} ご提案書（{comp_nm} 様）"
        lead = f"{comp_nm}\nご担当者様\n\nいつも大変お世話になっております。\nご要望に合わせて部材構成を最適化したオリジナルOEM仕様をご提案申し上げます。詳細は添付Excelもご確認ください。"

    blocks = []
    for po, pm in bom_metrics_list:
        pub_list = [x for x in pm["parts_detail"] if x["cat"] not in ("labor", "logistics")]
        pub_specs = " ／ ".join(f"{x['name'].split('（')[0]}×{x['qty']}" for x in pub_list[:5])
        rec_tag = " 【★おすすめプラン】" if po.get("is_recommended") else ""
        memo_ln = f"\n　・ポイント　：{po.get('memo', '').strip()}" if str(po.get("memo", "")).strip() else ""
        blocks.append(
            f"■ {po['name']}（{pm['use_count']}回分）{rec_tag}\n"
            f"　・ご提供下代：¥{pm['sell_price']:,}（1個・税別 ／ 1回あたり約¥{pm['sell_per_use']:,.1f}）\n"
            f"　・想定ロット：{pm['lot_qty']:,}個 合計 ¥{pm['lot_sales_total']:,}（税別）\n"
            f"　・主な仕様　：{pub_specs}{memo_ln}"
        )
    closing = "\n\n凝固剤・処理袋・化粧箱のグレード調整や回数変更（30回／50回／100回等）もすぐ再試算可能です。\nご検討のほどよろしくお願い申し上げます。"
    return subj, lead + "\n\n" + "\n\n".join(blocks) + closing


def _register_bom_to_set_catalog(plan_obj, bm, also_add_to_set=False):
    sku = f"BOM-{plan_obj['id']}"
    new_it = {
        "sku": sku,
        "name": f"{plan_obj['name']}（部材自作）",
        "cat": "hygiene",
        "cost": int(bm["unit_cost_int"]),
        "std_price": int(bm["sell_price"]),
        "stock": None,
        "has_expiry": True,
        "shelf_life_months": 120,
        "tax_rate": 10,
        "is_core": True,
        "is_temp": True,
        "note": f"部材BOM試算（{bm['use_count']}回分・別途製造手配）",
    }
    clist = st.session_state["mock_custom_catalog"]
    replaced = False
    for i, ex in enumerate(clist):
        if ex["sku"] == sku:
            clist[i] = new_it
            replaced = True
            break
    if not replaced:
        clist.append(new_it)
    if also_add_to_set:
        _add_sku_to_set(_get_active_set(), sku, 1)
        st.session_state["mock_cart_ver"] += 1
    return new_it


def _get_active_set():
    for s in st.session_state["mock_sets"]:
        if s["id"] == st.session_state["mock_active_id"]:
            return s
    st.session_state["mock_active_id"] = st.session_state["mock_sets"][0]["id"]
    return st.session_state["mock_sets"][0]


def _add_sku_to_set(set_obj, sku, add_qty=1):
    add_qty = max(1, int(add_qty))
    for x in set_obj["items"]:
        if x["sku"] == sku:
            x["qty"] += add_qty
            return
    set_obj["items"].append({"sku": sku, "qty": add_qty})


def _apply_pack_cb(set_id, pk_nm, pk_c):
    for s in st.session_state["mock_sets"]:
        if s["id"] == set_id:
            s["pack_name"] = pk_nm
            s["pack_cost"] = int(pk_c)
            break
    st.session_state[f"m_pack_{set_id}"] = int(pk_c)


def _sync_active_set(new_set_id):
    """案切替を安全予約（次リランのウィジェット描画前にキー同期し StreamlitAPIException を完全防止）"""
    st.session_state["mock_active_id"] = new_set_id
    st.session_state["_mock_pending_active_id"] = new_set_id
    st.session_state["mock_cart_ver"] += 1


def _reset_set_price_widget_keys(set_id):
    """プログラム側から価格・数量を書き換えた直後に該当ウィジェットキーのリセットを安全予約"""
    st.session_state["_mock_pending_reset_price_sid"] = set_id


def _dup_set(base_set):
    lbl = _next_plan_letter(st.session_state["mock_sets"])
    new_id = f"SET-CUSTOM-{datetime.now().strftime('%H%M%S')}-{len(st.session_state['mock_sets']) + 1}"
    dup = {
        **base_set,
        "id": new_id,
        "name": f"{lbl}：{base_set['name'].split('：')[-1][:14]}",
        "is_recommended": False,
        "tags": list(base_set.get("tags", [])),
        "items": [dict(x) for x in base_set.get("items", [])],
    }
    st.session_state["mock_sets"].append(dup)
    _sync_active_set(new_id)


# ==========================================================
# 4. 見比べモーダル（@st.dialog width="large"）
# ==========================================================
@st.dialog("A案・B案・C案 見比べ", width="large")
def open_compare_modal():
    is_in = bool(st.session_state["mock_internal_mode"])
    cur_comp = COMPANY_MAP.get(st.session_state["mock_company_id"], DUMMY_COMPANIES[0])
    cmap = get_catalog_map()
    t_mgn = int(st.session_state["mock_target_mgn"])
    o_qty = int(st.session_state["mock_order_qty"])
    all_sets = st.session_state["mock_sets"]

    pick_ids = st.multiselect(
        "比較する案を選択（2〜4案）",
        [s["id"] for s in all_sets],
        default=[s["id"] for s in all_sets[:3]],
        format_func=lambda sid: next((s["name"] for s in all_sets if s["id"] == sid), sid),
        key="mock_dlg_pick_ids",
    )
    picked = [s for s in all_sets if s["id"] in pick_ids]
    if len(picked) < 2:
        st.info("比較したい案を2つ以上選んでください。")
        return

    metrics_list = [(ps, calc_set_metrics(ps, cur_comp, cmap, target_margin=t_mgn, order_qty=o_qty)) for ps in picked]
    base_m = metrics_list[0][1]
    cols = st.columns(len(metrics_list))
    col_labels = []
    used = set()
    col_to_sid = {}

    for idx_m, (ps, pm) in enumerate(metrics_list):
        base_l = ps["name"][:14]
        clbl = base_l if base_l not in used else f"{base_l} #{idx_m + 1}"
        used.add(clbl)
        col_labels.append(clbl)
        col_to_sid[clbl] = ps["id"]

        dp = pm["price"] - base_m["price"]
        diff_pill = (
            '<span style="background:#f1f5f9; color:#334155; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;">基準案</span>'
            if idx_m == 0
            else f'<span style="background:{"#fef2f2" if dp > 0 else "#ecfdf5"}; color:{"#b91c1c" if dp > 0 else "#065f46"}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;">基準比 {"+" if dp > 0 else ""}¥{dp:,}</span>'
        )
        ship_s = "送料込" if ps.get("shipping_included", True) else "送料別"
        is_active = (ps["id"] == st.session_state["mock_active_id"])
        border_col = "#2563eb" if (is_active and is_in) else ("#0f766e" if is_active else "#e2e8f0")

        internal_lines = ""
        if is_in:
            m_col = "#15803d" if pm["margin_pct"] >= t_mgn else "#dc2626"
            inv_s = f"不足{len(pm['shortages'])}品" if pm["shortages"] else f"即納OK(最大{pm['max_buildable']})"
            internal_lines = (
                f'<div style="font-size:12px; color:#475569; margin-top:4px; font-variant-numeric:tabular-nums;">原価 ¥{pm["total_cost"]:,} ／ '
                f'<b style="color:{m_col};">粗利 ¥{pm["profit"]:,} ({pm["margin_pct"]:.1f}%)</b></div>'
                f'<div style="font-size:11px; color:#64748b;">{o_qty:,}セット粗利 ¥{pm["order_profit_total"]:,} ・ {inv_s}</div>'
            )

        with cols[idx_m]:
            rec_ribbon = (
                '<div style="background:#0f766e; color:#ffffff; font-size:10.5px; font-weight:800; padding:3px 10px; '
                'margin:-12px -14px 8px -14px; border-radius:10px 10px 0 0; letter-spacing:0.04em;">★ おすすめプラン</div>'
                if ps.get("is_recommended") else ""
            )
            memo_html = (
                f'<div style="font-size:11px; color:#0f766e; background:#f0fdfa; border-radius:6px; padding:4px 7px; margin:5px 0 3px 0;">{_html.escape(ps.get("memo", ""))}</div>'
                if str(ps.get("memo", "")).strip() else ""
            )
            st.markdown(
                f'<div style="background:#ffffff; border:2px solid {"#0f766e" if ps.get("is_recommended") else border_col}; border-radius:12px; padding:12px 14px; margin-bottom:8px;">'
                f'{rec_ribbon}'
                f'<div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">'
                f'<span style="font-size:13px; font-weight:800; color:#0f172a;">{_html.escape(ps["name"])}</span>{diff_pill}</div>'
                f'<div style="font-size:22px; font-weight:900; color:{"#0f172a" if is_in else "#0f766e"}; margin:4px 0; font-variant-numeric:tabular-nums;">'
                f'¥{pm["price"]:,} <span style="font-size:11px; font-weight:600; color:#64748b;">({ship_s})</span></div>'
                f'<div style="font-size:11.5px; color:#475569;">全{pm["item_kinds"]}種({pm["total_pcs"]}点) ・ {_html.escape(ps["pack_name"])} ・ {pm["min_shelf_short"]}</div>'
                f'{memo_html}'
                f'{internal_lines}'
                f'{render_balance_pills_html(pm["covered_cats"], compact=True)}'
                f'</div>',
                unsafe_allow_html=True,
            )
            if is_in:
                if st.button("この案を編集", icon=":material/edit:", key=f"dlg_edit_{ps['id']}", type="primary" if is_active else "secondary", use_container_width=True):
                    _sync_active_set(ps["id"])
                    st.rerun()

    # 上部ユーティリティ行：違いのみ表示 ＋ 比較中〇案まとめ1ブックExcel出力
    cur_ch_dlg = st.session_state.get("mock_proposal_meta", {}).get("channel", "direct")
    dc1, dc2 = st.columns([1.4, 1.2], vertical_alignment="center")
    with dc1:
        only_diff = st.checkbox("違いがある商品だけ表示", value=False, key="mock_dlg_only_diff")
    with dc2:
        st.download_button(
            f"比較中 {len(metrics_list)}案まとめExcelを保存",
            icon=":material/download:",
            data=build_multi_plan_excel_bytes(metrics_list, cur_comp, channel=cur_ch_dlg),
            file_name=f"OEM複数案比較提案書_{len(metrics_list)}案_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key="mock_dlg_multi_xlsx",
        )
    # 比較中〇案のフォローメール作成（文字切れゼロ・環境依存ゼロの1クリックコピー方式）
    with st.expander(f"比較中 {len(metrics_list)}案のフォローメール文面を作成（コピー用）", icon=":material/mail:", expanded=False):
        tone_dlg = st.radio(
            "メールのトーン",
            ["formal", "followup"],
            format_func=lambda v: "丁寧な初回提案" if v == "formal" else "商談お礼・スピード確認",
            horizontal=True,
            key="mock_dlg_mail_tone",
        )
        subj_dlg, body_dlg = build_followup_email_texts(metrics_list, cur_comp, tone=tone_dlg, channel=cur_ch_dlg)
        st.caption("① 件名（右上のコピーアイコンで1クリックコピー）")
        st.code(subj_dlg, language="text")
        st.caption("② 本文（右上のコピーアイコンで1クリックコピー → 上のまとめExcelを添付して送信）")
        st.code(body_dlg, language="text")

    used_skus = []
    for ps, _ in metrics_list:
        for it in ps["items"]:
            if it["sku"] not in used_skus:
                used_skus.append(it["sku"])

    diff_rows = []
    for sk in used_skus:
        ci = cmap.get(sk)
        if not ci:
            continue
        row = {"カテゴリ": CAT_META[ci["cat"]][0], "品番": sk, "商品名": ci["name"]}
        qs = []
        for (ps, _), clbl in zip(metrics_list, col_labels):
            hq = sum(int(x["qty"]) for x in ps["items"] if x["sku"] == sk)
            qs.append(hq)
            row[clbl] = hq if is_in else (f"◎ ({hq})" if hq > 0 else "—")
        if only_diff and len(set(qs)) <= 1:
            continue
        diff_rows.append(row)

    if not diff_rows:
        st.info("選択した案の構成品はすべて同じです。")
        return

    if is_in:
        st.caption("表内の個数を直接クリックして連続編集できます（0で削除 → モーダルを閉じずに上のカードへ即反映）")
        cfg = {
            clbl: st.column_config.NumberColumn(clbl, min_value=0, max_value=99, step=1, format="%d")
            for clbl in col_labels
        }
        ed_df = st.data_editor(
            pd.DataFrame(diff_rows),
            disabled=["カテゴリ", "品番", "商品名"],
            column_config=cfg,
            hide_index=True,
            use_container_width=True,
            key=f"mock_dlg_ed_{'_'.join(pick_ids)}_{only_diff}_{st.session_state['mock_cart_ver']}",
        )
        changed = False
        for rec in ed_df.to_dict("records"):
            sk = rec["品番"]
            for clbl, sid in col_to_sid.items():
                new_q = max(0, int(rec.get(clbl) or 0))
                tgt = next((s for s in all_sets if s["id"] == sid), None)
                if tgt is None:
                    continue
                old_q = sum(int(x["qty"]) for x in tgt["items"] if x["sku"] == sk)
                if new_q != old_q:
                    changed = True
                    tgt["items"] = [x for x in tgt["items"] if x["sku"] != sk]
                    if new_q > 0:
                        tgt["items"].append({"sku": sk, "qty": new_q})
        if changed:
            st.session_state["mock_cart_ver"] += 1
            st.rerun(scope="fragment")
        if st.button("変更をメイン画面へ反映して閉じる", icon=":material/check:", type="primary", use_container_width=True, key="mock_dlg_close_apply"):
            st.rerun()
    else:
        pub_df = pd.DataFrame(diff_rows).drop(columns=["品番"])
        st.dataframe(pub_df, use_container_width=True, hide_index=True)


@st.dialog("部材見積 A案・B案・C案 見比べ", width="large")
def open_bom_compare_modal():
    is_in = bool(st.session_state["mock_internal_mode"])
    cur_comp = COMPANY_MAP.get(st.session_state["mock_company_id"], DUMMY_COMPANIES[0])
    pmap = _get_parts_map()
    all_plans = st.session_state["mock_bom_plans"]

    pick_ids = st.multiselect(
        "比較する部材案を選択（2〜4案）",
        [p["id"] for p in all_plans],
        default=[p["id"] for p in all_plans[:3]],
        format_func=lambda pid: next((p["name"] for p in all_plans if p["id"] == pid), pid),
        key="mock_bom_dlg_pick",
    )
    picked = [p for p in all_plans if p["id"] in pick_ids]
    if len(picked) < 2:
        st.info("比較したい部材案を2つ以上選んでください。")
        return

    bm_list = [(po, calc_bom_metrics(po, pmap)) for po in picked]
    base_bm = bm_list[0][1]
    cols = st.columns(len(bm_list))
    for i_m, (po, pm) in enumerate(bm_list):
        ds = pm["sell_price"] - base_bm["sell_price"]
        dc = round(pm["unit_cost_total"] - base_bm["unit_cost_total"], 1)
        diff_pill = (
            '<span style="background:#f1f5f9; color:#334155; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;">基準案</span>'
            if i_m == 0
            else f'<span style="background:{"#fef2f2" if ds > 0 else "#ecfdf5"}; color:{"#b91c1c" if ds > 0 else "#065f46"}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;">基準比 {"+" if ds > 0 else ""}¥{ds:,}</span>'
        )
        is_act = (po["id"] == st.session_state["mock_bom_active_id"])
        bd_col = "#2563eb" if (is_act and is_in) else ("#0f766e" if is_act else "#e2e8f0")
        in_html = ""
        if is_in:
            mc = "#15803d" if pm["margin_pct"] >= pm["target_margin"] else "#dc2626"
            in_html = (
                f'<div style="font-size:12px; color:#475569; margin-top:4px; font-variant-numeric:tabular-nums;">'
                f'1個原価 ¥{pm["unit_cost_total"]:,.1f}（基準比 {"+" if dc > 0 else ""}¥{dc:,.1f}）</div>'
                f'<div style="font-size:12.5px; font-weight:800; color:{mc};">粗利 ¥{pm["profit_int"]:,}（{pm["margin_pct"]:.1f}%）</div>'
                f'<div style="font-size:11px; color:#64748b;">ロット{pm["lot_qty"]:,}個 粗利 ¥{pm["lot_profit_total"]:,}</div>'
            )
        with cols[i_m]:
            rec_rib = (
                '<div style="background:#0f766e; color:#ffffff; font-size:10.5px; font-weight:800; padding:3px 10px; '
                'margin:-12px -14px 8px -14px; border-radius:10px 10px 0 0; letter-spacing:0.04em;">★ おすすめプラン</div>'
                if po.get("is_recommended") else ""
            )
            bm_memo = (
                f'<div style="font-size:11px; color:#0f766e; background:#f0fdfa; border-radius:6px; padding:4px 7px; margin:4px 0;">{_html.escape(po.get("memo", ""))}</div>'
                if str(po.get("memo", "")).strip() else ""
            )
            st.markdown(
                f'<div style="background:#ffffff; border:2px solid {"#0f766e" if po.get("is_recommended") else bd_col}; border-radius:12px; padding:12px 14px; margin-bottom:8px;">'
                f'{rec_rib}'
                f'<div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">'
                f'<span style="font-size:13px; font-weight:800; color:#0f172a;">{_html.escape(po["name"])}</span>{diff_pill}</div>'
                f'<div style="font-size:22px; font-weight:900; color:{"#0f172a" if is_in else "#0f766e"}; margin:4px 0; font-variant-numeric:tabular-nums;">'
                f'¥{pm["sell_price"]:,} <span style="font-size:11px; color:#64748b;">({pm["use_count"]}回・1回約¥{pm["sell_per_use"]:,.1f})</span></div>'
                f'{bm_memo}'
                f'{in_html}'
                f'</div>',
                unsafe_allow_html=True,
            )
            if is_in:
                if st.button("この案を編集", icon=":material/edit:", key=f"bom_dlg_ed_{po['id']}", type="primary" if is_act else "secondary", use_container_width=True):
                    _sync_active_bom(po["id"])
                    st.rerun()

    dc1, dc2 = st.columns([1.4, 1.2], vertical_alignment="center")
    with dc1:
        only_diff_b = st.checkbox("違いがある部材区分だけ表示", value=False, key="mock_bom_dlg_diff")
    with dc2:
        st.download_button(
            f"比較中 {len(bm_list)}案まとめ仕様Excelを保存",
            icon=":material/download:",
            data=build_multi_bom_excel_bytes(bm_list, cur_comp),
            file_name=f"OEM部材仕様比較_{len(bm_list)}案_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
            key="mock_bom_dlg_xlsx",
        )

    with st.expander(f"比較中 {len(bm_list)}案のフォローメール文面を作成（コピー用）", icon=":material/mail:", expanded=False):
        tb = st.radio(
            "メールのトーン",
            ["formal", "followup"],
            format_func=lambda v: "丁寧な初回提案" if v == "formal" else "商談お礼・スピード確認",
            horizontal=True,
            key="mock_bom_dlg_mtone",
        )
        sb, bb = build_bom_followup_email(bm_list, cur_comp, tone=tb)
        st.caption("① 件名（1クリックコピー）")
        st.code(sb, language="text")
        st.caption("② 本文（1クリックコピー → 上のまとめExcel添付）")
        st.code(bb, language="text")

    cats_show = PART_CATEGORIES if is_in else [c for c in PART_CATEGORIES if c[0] not in ("labor", "logistics")]
    rows = []
    for ck, clbl in cats_show:
        r = {"部材区分": clbl}
        vals = []
        for po, pm in bm_list:
            hits = [x for x in pm["parts_detail"] if x["cat"] == ck]
            if is_in:
                txt = " ＋ ".join(f"{x['name'].split('（')[0]} ¥{x['unit_cost']:g}×{x['qty']}=¥{x['sub_cost']:,.0f}" for x in hits) if hits else "—"
            else:
                txt = " ＋ ".join(f"{x['name']} ×{x['qty']}" for x in hits) if hits else "—"
            vals.append(txt)
            r[po["name"][:14]] = txt
        if only_diff_b and len(set(vals)) <= 1:
            continue
        rows.append(r)
    if rows:
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
    else:
        st.info("選択した案の採用部材はすべて同じです。")


# ==========================================================
# 5. SaaS クリーンCSS ＆ 3pxトップライン＋白ヘッダー（ナビ本体）
# ==========================================================


# ==========================================================
# 4-Z. 自社実データ＆クラウド必須パスワードアダプタ（土曜モックv7 100%忠実接続）
# ==========================================================
_SEED_DUMMY_CATALOG = [dict(x) for x in DUMMY_CATALOG]
_SEED_DUMMY_COMPANIES = [dict(x) for x in DUMMY_COMPANIES]
_SEED_DEFAULT_PRESET_SETS = json.loads(json.dumps(DEFAULT_PRESET_SETS, ensure_ascii=False))


@st.cache_resource(show_spinner=False, max_entries=1)
def _load_oem_v7_dataset_cached(mode_key: str, reload_nonce: int, _creds_info=None, folder_id: str = ""):
    local_dir = get_oem_local_data_dir()
    custom_tags = load_json_safe(os.path.join(local_dir, "oem_item_tags.json"), {})
    if mode_key == "dummy":
        return build_dummy_oem_dataset("ダミー切替モード")
    if mode_key == "cloud_gdrive" and _creds_info and folder_id:
        ok_sync, gdir, gdiag = sync_oem_files_from_gdrive(
            _creds_info,
            folder_id,
            force=(reload_nonce > 0),
        )
        if not ok_sync:
            ds_err = build_dummy_oem_dataset(
                f"Googleドライブ同期エラーのためダミー起動（{gdiag.get('gdrive_error', '不明')}）"
            )
            ds_err["diagnostics"].update(gdiag)
            return ds_err
        return build_real_oem_dataset(
            search_dirs=[gdir],
            custom_tags=custom_tags,
            force_dummy=False,
            source_origin="gdrive",
            extra_diag=gdiag,
        )
    if mode_key == "cloud_blocked_no_password":
        return build_dummy_oem_dataset(
            "クラウド環境で OEM_APP_PASSWORD が未設定のため安全ブロック（ダミー起動）"
        )
    return build_real_oem_dataset(custom_tags=custom_tags, force_dummy=False, source_origin="local")


def _render_cloud_password_gate(expected_password: str):
    if st.session_state.get("_oem_pw_ok"):
        return
    st.markdown(
        '<div style="max-width:440px; margin:70px auto 0 auto; background:#ffffff; '
        'border:1px solid #e2e8f0; border-top:4px solid #0f766e; border-radius:12px; '
        'padding:24px 26px; box-shadow:0 6px 24px rgba(15,23,42,0.08);">'
        '<div style="font-size:18px; font-weight:900; color:#0f172a; margin-bottom:6px;">OEM防災パズル 社内認証</div>'
        '<div style="font-size:13px; color:#475569; margin-bottom:14px;">'
        '自社マスター（原価・得意先特値・在庫）を保護するため、社内パスワードを入力してください。</div>'
        '</div>',
        unsafe_allow_html=True,
    )
    _, c_mid, _ = st.columns([1.0, 1.35, 1.0])
    with c_mid:
        with st.form("oem_v7_pw_form", border=True):
            pw_in = st.text_input("社内パスワード", type="password", placeholder="パスワードを入力")
            ok_btn = st.form_submit_button("ログインして開く", type="primary", use_container_width=True)
        if ok_btn:
            if verify_oem_password(pw_in, expected_password):
                st.session_state["_oem_pw_ok"] = True
                st.rerun()
            else:
                st.error("パスワードが一致しません。")
    st.stop()


def _bootstrap_real_data_adapter():
    global DUMMY_CATALOG, DUMMY_COMPANIES, COMPANY_MAP, DEFAULT_PRESET_SETS
    global _RANK_PRICE_MAP, _OEM_DATA_SOURCE, _OEM_DIAG_INFO
    global _MOCK_PROPOSALS_PATH, _MOCK_TEMPLATES_PATH, _MOCK_SPEC_EV_PATH, _MOCK_EVIDENCE_DIR, _MOCK_EVIDENCE_BACKUP_DIR

    st.session_state.setdefault("oem_force_dummy", False)
    st.session_state.setdefault("oem_reload_nonce", 0)

    local_files = find_local_master_files()
    has_local_order_r = bool(local_files.get("order_r"))
    try:
        secrets_obj = st.secrets
    except Exception:
        secrets_obj = None
    creds_info, folder_id = extract_drive_creds_from_mapping(secrets_obj)
    configured_pw = extract_oem_password_from_mapping(secrets_obj, os.environ)
    policy = check_cloud_real_data_policy(
        has_local_order_r=has_local_order_r,
        has_drive_creds=bool(creds_info and folder_id),
        configured_password=configured_pw,
    )

    if st.session_state["oem_force_dummy"]:
        load_mode = "dummy"
    elif policy == "cloud_require_password":
        _render_cloud_password_gate(configured_pw)
        load_mode = "cloud_gdrive"
    elif policy == "cloud_blocked_no_password":
        load_mode = "cloud_blocked_no_password"
    elif policy == "local_real":
        load_mode = "local_real"
    else:
        load_mode = "dummy"

    if load_mode == "cloud_gdrive":
        with st.spinner("Googleドライブから自社商品マスター・在庫を読み取り専用で取得中..."):
            dataset = _load_oem_v7_dataset_cached(
                load_mode,
                int(st.session_state["oem_reload_nonce"]),
                _creds_info=creds_info,
                folder_id=folder_id,
            )
    else:
        dataset = _load_oem_v7_dataset_cached(
            load_mode,
            int(st.session_state["oem_reload_nonce"]),
        )

    data_source = dataset["source"]
    diag_info = dataset["diagnostics"]
    _OEM_DATA_SOURCE = data_source
    _OEM_DIAG_INFO = diag_info

    if data_source == "real":
        norm_cat = []
        for it in dataset["catalog"]:
            c_key = it.get("cat") if it.get("cat") in CAT_META else "other"
            norm_cat.append({
                **it,
                "cat": c_key,
                "is_core": bool(it.get("is_core_oem", False)),
                "note": str(it.get("note") or ""),
            })
        norm_comps = []
        for c in dataset["companies"]:
            norm_comps.append({
                **c,
                "rank_code": str(c.get("rank_key") or c.get("rank") or "標準"),
                "client_label": str(c.get("client_label") or c.get("name") or ""),
            })
        DUMMY_CATALOG = norm_cat
        DUMMY_COMPANIES = norm_comps
        COMPANY_MAP = {c["id"]: c for c in DUMMY_COMPANIES}
        _RANK_PRICE_MAP = dict(dataset.get("rank_price_map") or {})
        DEFAULT_PRESET_SETS = [
            {
                "tags": list(s.get("tags", ["オフィス用"])),
                "price": int(s.get("price", 4000) or 4000),
                "price_mode": s.get("price_mode", "company_stack"),
                "price_adjust": int(s.get("price_adjust", 0) or 0),
                "overhead_markup": bool(s.get("overhead_markup", False)),
                "shipping_included": bool(s.get("shipping_included", True)),
                "pack_name": s.get("pack_name", "A4ファイル型 備蓄BOX"),
                "pack_cost": int(s.get("pack_cost", 280) or 280),
                "labor_cost": int(s.get("labor_cost", 150) or 150),
                "ship_cost": int(s.get("ship_cost", 400) or 400),
                "memo": str(s.get("memo", "")),
                "is_recommended": (idx_s == 0),
                **s,
                "items": [dict(x) for x in s.get("items", [])],
            }
            for idx_s, s in enumerate(dataset.get("default_sets") or [])
        ]
    else:
        DUMMY_CATALOG = [dict(x) for x in _SEED_DUMMY_CATALOG]
        DUMMY_COMPANIES = [dict(x) for x in _SEED_DUMMY_COMPANIES]
        COMPANY_MAP = {c["id"]: c for c in DUMMY_COMPANIES}
        _RANK_PRICE_MAP = {}
        DEFAULT_PRESET_SETS = json.loads(json.dumps(_SEED_DEFAULT_PRESET_SETS, ensure_ascii=False))

    data_root = os.path.join(get_oem_local_data_dir(), data_source)
    os.makedirs(data_root, exist_ok=True)
    _MOCK_PROPOSALS_PATH = os.path.join(data_root, "oem_proposals.json")
    _MOCK_TEMPLATES_PATH = os.path.join(data_root, "oem_templates.json")
    _MOCK_SPEC_EV_PATH = os.path.join(data_root, "oem_spec_evidence.json")
    _MOCK_EVIDENCE_DIR = os.path.join(data_root, "evidence")
    _MOCK_EVIDENCE_BACKUP_DIR = os.path.join(_MOCK_EVIDENCE_DIR, "_backup")
    os.makedirs(_MOCK_EVIDENCE_BACKUP_DIR, exist_ok=True)

    if st.session_state.get("_oem_v7_loaded_source") != data_source:
        for k_rm in (
            "mock_sets", "mock_active_id", "mock_company_id", "mock_proposals",
            "mock_set_templates", "mock_bom_templates", "mock_spec_evidence",
            "mock_proposal_id", "mock_proposal_name", "mock_saved_sig",
            "mock_company_sel", "mock_active_set_seg",
        ):
            st.session_state.pop(k_rm, None)
        st.session_state["_oem_v7_loaded_source"] = data_source
        if data_source == "real":
            st.session_state["mock_proposal_name"] = "新規OEMご提案案件"

    with st.sidebar:
        st.markdown("### データ接続 ＆ 設定")
        if data_source == "real":
            origin_lbl = (
                "Googleドライブ接続中（読取専用・認証済）"
                if diag_info.get("source_origin") == "gdrive"
                else "会社PCローカル実マスター連動中"
            )
            st.success(
                f"**{origin_lbl}**\n\n"
                f"- 登録商品：`{diag_info.get('sku_total', len(DUMMY_CATALOG)):,}` 品（防災主力 `{diag_info.get('core_oem_count', 0):,}` 品）\n"
                f"- 得意先：`{diag_info.get('company_count', len(DUMMY_COMPANIES)):,}` 社\n"
                f"- 実フリー在庫：{'連動中' if diag_info.get('stock_loaded') else '未検出'}\n"
                f"- 読込時刻：{diag_info.get('loaded_at', '')}"
            )
        else:
            st.info(f"ダミーデータ表示中（{diag_info.get('reason', '')}）")

        use_dummy_chk = st.toggle(
            "強制的にダミーデータで表示",
            value=bool(st.session_state["oem_force_dummy"]),
            key="oem_v7_force_dummy_toggle",
        )
        if use_dummy_chk != bool(st.session_state["oem_force_dummy"]):
            st.session_state["oem_force_dummy"] = use_dummy_chk
            st.rerun()

        if st.button("マスター・在庫を再読込", icon=":material/refresh:", use_container_width=True, key="oem_v7_reload_btn"):
            st.session_state["oem_reload_nonce"] += 1
            st.rerun()

        if st.session_state.get("_oem_pw_ok"):
            if st.button("ログアウト", icon=":material/logout:", use_container_width=True, key="oem_v7_logout_btn"):
                st.session_state["_oem_pw_ok"] = False
                st.session_state["mock_internal_mode"] = False
                st.rerun()


def _init_v7_session_state():
    if "mock_sets" not in st.session_state:
        st.session_state["mock_sets"] = [
            {**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]}
            for s in DEFAULT_PRESET_SETS
        ]
    st.session_state.setdefault("mock_custom_catalog", [])
    st.session_state.setdefault("mock_active_id", (st.session_state["mock_sets"][0]["id"] if st.session_state.get("mock_sets") else "SET-4000"))
    st.session_state.setdefault("mock_internal_mode", False)  # 初期＝お客様ご提案モード
    st.session_state.setdefault("mock_company_id", (DUMMY_COMPANIES[1]["id"] if len(DUMMY_COMPANIES) > 1 else DUMMY_COMPANIES[0]["id"]))
    if st.session_state["mock_company_id"] not in COMPANY_MAP:
        st.session_state["mock_company_id"] = DUMMY_COMPANIES[0]["id"]
    st.session_state.setdefault("mock_target_mgn", 30)
    st.session_state.setdefault("mock_order_qty", 100)
    st.session_state.setdefault("mock_picker_ver", 0)
    st.session_state.setdefault("mock_cart_ver", 0)
    st.session_state.setdefault("mock_prop_ver", 0)
    st.session_state.setdefault("mock_spec_ver", 0)
    st.session_state.setdefault("mock_picker_mode", "search")  # "search" | "natural"
    st.session_state.setdefault("mock_toast_msg", "")
    st.session_state.setdefault("mock_workspace", "set")  # "set" | "parts"
    st.session_state.setdefault("mock_mob_preview", False)

    if "mock_proposals" not in st.session_state:
        loaded_props = _load_json_temp(_MOCK_PROPOSALS_PATH, [])
        st.session_state["mock_proposals"] = loaded_props if loaded_props else ([] if _OEM_DATA_SOURCE == "real" else _build_seed_proposals())
    st.session_state.setdefault("mock_proposal_meta", dict(DEFAULT_PROPOSAL_META))
    if "mock_set_templates" not in st.session_state:
        saved_tpls = _load_json_temp(_MOCK_TEMPLATES_PATH, {})
        st.session_state["mock_set_templates"] = (
            saved_tpls.get("set")
            if isinstance(saved_tpls.get("set"), list) and saved_tpls.get("set")
            else [{**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]} for s in DEFAULT_PRESET_SETS]
        )
        st.session_state["mock_bom_templates"] = (
            saved_tpls.get("parts")
            if isinstance(saved_tpls.get("parts"), list) and saved_tpls.get("parts")
            else None  # DEFAULT_BOM_PLANS定義後に補完
        )
    st.session_state.setdefault("mock_proposal_id", None)
    st.session_state.setdefault("mock_proposal_name", "ダミー物産様 防災セットご提案")
    st.session_state.setdefault("mock_saved_sig", "")

    if "mock_parts" not in st.session_state:
        st.session_state["mock_parts"] = [dict(p) for p in DUMMY_PARTS]
    if "mock_bom_plans" not in st.session_state:
        st.session_state["mock_bom_plans"] = [{**p, "lines": [dict(x) for x in p["lines"]]} for p in DEFAULT_BOM_PLANS]
    if st.session_state.get("mock_bom_templates") is None:
        st.session_state["mock_bom_templates"] = [{**p, "lines": [dict(x) for x in p["lines"]]} for p in DEFAULT_BOM_PLANS]
    # シード案件（PROP-SEED-3）の部材プランを補完
    for _sp in st.session_state["mock_proposals"]:
        if _sp.get("id") == "PROP-SEED-3" and not _sp.get("plans"):
            _sp["plans"] = [{**p, "lines": [dict(x) for x in p["lines"]]} for p in DEFAULT_BOM_PLANS]
    st.session_state.setdefault("mock_bom_active_id", "BOM-A")
    if not st.session_state.get("mock_saved_sig"):
        st.session_state["mock_saved_sig"] = _compute_proposal_sig()
    st.session_state.setdefault("mock_bom_ver", 0)
    st.session_state.setdefault("mock_bom_picker_ver", 0)


def _render_v7_body():
    pend_ws = st.session_state.pop("_mock_pending_ws", None)
    if pend_ws is not None:
        st.session_state["mock_workspace"] = pend_ws
        st.session_state["mock_ws_seg"] = pend_ws
    pend_cid = st.session_state.pop("_mock_pending_company_id", None)
    if pend_cid is not None:
        st.session_state["mock_company_id"] = pend_cid
        st.session_state["mock_company_sel"] = pend_cid
    pend_mob = st.session_state.pop("_mock_pending_mob", None)
    if pend_mob is not None:
        st.session_state["mock_mob_preview"] = pend_mob
        st.session_state["mock_mob_toggle"] = pend_mob
    pend_in_mode = st.session_state.pop("_mock_pending_internal", None)
    if pend_in_mode is not None:
        st.session_state["mock_internal_mode"] = pend_in_mode
        st.session_state["mock_internal_toggle"] = pend_in_mode

    is_internal = bool(st.session_state["mock_internal_mode"])
    is_mob_preview = bool(st.session_state["mock_mob_preview"])
    top_line_color = "#1e293b" if is_internal else "#0f766e"
    container_max_w = "430px" if is_mob_preview else "100%"
    container_extra_css = (
        "margin: 0 auto !important; border-left: 1px solid #cbd5e1; border-right: 1px solid #cbd5e1; box-shadow: 0 0 24px rgba(15,23,42,0.08);"
        if is_mob_preview else ""
    )
    kpi_cols_css = "repeat(2, minmax(0, 1fr))" if is_mob_preview else "repeat(4, minmax(0, 1fr))"

    st.markdown(
        f"""
        <style>
            .stApp {{ background-color: {"#e2e8f0" if is_mob_preview else "#f8fafc"}; }}
            header[data-testid="stHeader"] {{
                background: rgba(248, 250, 252, 0.85) !important;
                height: 2.6rem !important;
            }}
            .block-container,
            [data-testid="stMainBlockContainer"] {{
                max-width: {container_max_w} !important;
                width: 100% !important;
                background-color: #f8fafc;
                padding-top: 3.1rem !important;
                padding-left: {"0.85rem" if is_mob_preview else "1.5rem"} !important;
                padding-right: {"0.85rem" if is_mob_preview else "1.5rem"} !important;
                padding-bottom: 2.0rem !important;
                {container_extra_css}
            }}
            .top-accent-line {{
                height: 4px;
                background: {top_line_color};
                border-radius: 999px;
                margin: 0 0 10px 0;
            }}
            .saas-card {{
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 12px;
                box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
            }}
            .kpi-strip {{
                display: grid;
                grid-template-columns: {kpi_cols_css};
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 12px;
                box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
                margin: 6px 0 12px 0;
                overflow: hidden;
            }}
            .kpi-cell {{
                padding: 11px 15px;
                border-right: 1px solid #e2e8f0;
                {"border-bottom: 1px solid #e2e8f0;" if is_mob_preview else ""}
                font-variant-numeric: tabular-nums;
            }}
            .kpi-cell:last-child {{ border-right: none; }}
            .kpi-lbl {{ font-size: 11px; font-weight: 700; color: #64748b; letter-spacing: 0.02em; }}
            .kpi-val {{ font-size: {"18px" if is_mob_preview else "21px"}; font-weight: 800; color: #0f172a; line-height: 1.25; margin-top: 2px; }}
            .kpi-sub {{ font-size: 11px; color: #64748b; margin-top: 3px; }}
            @media (max-width: 900px) {{
                .kpi-strip {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
                .kpi-cell {{ border-bottom: 1px solid #e2e8f0; }}
            }}
            .pane-title {{
                font-size: 13px;
                font-weight: 800;
                color: #0f172a;
                letter-spacing: 0.02em;
                margin-bottom: 6px;
            }}
            input, select, textarea {{ font-size: 15px !important; }}
        </style>
        <div class="top-accent-line"></div>
        """,
        unsafe_allow_html=True,
    )

    if is_mob_preview:
        mb1, mb2 = st.columns([1.8, 1.0], vertical_alignment="center")
        with mb1:
            st.caption("スマホ幅プレビュー中（iPhone 390〜430px相当）")
        with mb2:
            if st.button("PC幅へ戻す", icon=":material/desktop_windows:", type="primary", use_container_width=True, key="mock_exit_mob_btn"):
                st.session_state["_mock_pending_mob"] = False
                st.rerun()

    # 1行スリム白ヘッダー（スマホ幅プレビュー時は自動で段分け配置）
    prop_cnt = len(st.session_state["mock_proposals"])
    is_dirty_now = _is_proposal_dirty()
    cur_ws_now = st.session_state["mock_workspace"]
    is_archive_ws = (cur_ws_now == "archive")
    is_spec_ws = (cur_ws_now == "spec_db")
    is_tool_ws = is_archive_ws or is_spec_ws
    if is_mob_preview:
        h1, h_ws = st.columns([0.9, 1.6], vertical_alignment="center")
        h2, h_sv = st.columns([1.35, 1.15], vertical_alignment="center")
        h3, h_mob, h4 = st.columns([1.0, 0.9, 1.1], vertical_alignment="center")
    else:
        h1, h_ws, h2, h_sv, h3, h_mob, h4 = st.columns([1.1, 2.05, 1.25, 1.08, 0.64, 0.62, 0.82], vertical_alignment="center")
    with h1:
        if is_spec_ws:
            badge_bg, badge_tx, badge_bd, badge_lbl = "#f5f3ff", "#6d28d9", "#ddd6fe", "仕様DB"
        elif is_archive_ws:
            badge_bg, badge_tx, badge_bd, badge_lbl = "#eff6ff", "#1d4ed8", "#bfdbfe", "一覧"
        elif is_internal:
            badge_bg, badge_tx, badge_bd, badge_lbl = "#f1f5f9", "#1e293b", "#cbd5e1", "社内編集"
        else:
            badge_bg, badge_tx, badge_bd, badge_lbl = "#ecfdf5", "#065f46", "#6ee7b7", "ご提案"
        dirty_dot = (
            '<span style="color:#d97706; font-size:11px; font-weight:800; white-space:nowrap;">● 未保存</span>'
            if (is_internal and is_dirty_now and not is_tool_ws) else ""
        )
        st.markdown(
            f'<div style="display:flex; align-items:center; gap:6px; padding:2px 0;">'
            f'<span style="font-size:16px; font-weight:900; color:#0f172a; white-space:nowrap;">OEMパズル</span>'
            f'<span style="background:{badge_bg}; color:{badge_tx}; border:1px solid {badge_bd}; '
            f'padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; white-space:nowrap;">{badge_lbl}</span>'
            f'{dirty_dot}'
            f'</div>',
            unsafe_allow_html=True,
        )
    with h_ws:
        ws_sel = st.segmented_control(
            "モード",
            ["set", "parts", "archive", "spec_db"],
            default=cur_ws_now,
            format_func=lambda v: (
                "セット" if v == "set"
                else ("部材BOM" if v == "parts" else (f"案件一覧({prop_cnt})" if v == "archive" else "仕様・試験DB"))
            ),
            label_visibility="collapsed",
            key="mock_ws_seg",
        )
        if ws_sel is None:
            st.session_state["_mock_pending_ws"] = cur_ws_now
            st.rerun()
        elif ws_sel != cur_ws_now:
            st.session_state["mock_workspace"] = ws_sel
            st.rerun()
    with h2:
        comp_ids = [c["id"] for c in DUMMY_COMPANIES]
        if st.session_state.get("mock_company_id") not in COMPANY_MAP:
            st.session_state["mock_company_id"] = comp_ids[0]
        c_idx = comp_ids.index(st.session_state["mock_company_id"]) if st.session_state["mock_company_id"] in comp_ids else 0
        sel_cid = st.selectbox(
            "見積先" if is_internal else "ご提案先",
            comp_ids,
            index=c_idx,
            format_func=lambda cid: (
                f"{COMPANY_MAP[cid]['name']}（{COMPANY_MAP[cid]['rank']}）"
                if is_internal else COMPANY_MAP[cid]["client_label"]
            ),
            label_visibility="collapsed",
            key="mock_company_sel",
        )
        st.session_state["mock_company_id"] = sel_cid
    with h_sv:
        pmeta_hdr = {**DEFAULT_PROPOSAL_META, **st.session_state.get("mock_proposal_meta", {})}
        st.session_state["mock_proposal_meta"] = pmeta_hdr
        ch_short = "入札" if pmeta_hdr.get("proposal_type") == "tender" else ("直販" if pmeta_hdr["channel"] == "direct" else "卸")
        pop_lbl = f"案件カルテ({ch_short})"
        with st.popover(pop_lbl, icon=":material/assignment:", use_container_width=True):
            cur_comp_hdr = COMPANY_MAP.get(st.session_state["mock_company_id"], DUMMY_COMPANIES[0])
            cur_ws_hdr = "parts" if cur_ws_now == "parts" else "set"
            tk1, tk2 = st.tabs(["案件カルテ・条件", "保存・新規作成"])
            with tk1:
                pver = int(st.session_state.get("mock_prop_ver", 0))
                pn_in = st.text_input("案件名", value=st.session_state["mock_proposal_name"], key=f"hdr_prop_name_in_{pver}")
                if pn_in.strip() and pn_in.strip() != st.session_state["mock_proposal_name"]:
                    st.session_state["mock_proposal_name"] = pn_in.strip()
                kc0, kc1, kc2 = st.columns([1.0, 1.0, 0.85])
                with kc0:
                    pt_val = st.radio(
                        "案件区分",
                        ["normal", "tender"],
                        index=0 if pmeta_hdr.get("proposal_type", "normal") == "normal" else 1,
                        format_func=lambda v: "通常法人" if v == "normal" else "入札・仕様指定",
                        key=f"hdr_meta_ptype_{pver}",
                    )
                with kc1:
                    ch_val = st.radio(
                        "商流区分",
                        ["direct", "wholesale"],
                        index=0 if pmeta_hdr["channel"] == "direct" else 1,
                        format_func=lambda v: "法人直販（単価）" if v == "direct" else "卸（下代＋上代）",
                        key=f"hdr_meta_channel_{pver}",
                    )
                with kc2:
                    st_idx = STATUS_OPTIONS.index(pmeta_hdr["status"]) if pmeta_hdr["status"] in STATUS_OPTIONS else 0
                    st_val = st.selectbox("ステータス", STATUS_OPTIONS, index=st_idx, key=f"hdr_meta_status_{pver}")
                kp1, kp2 = st.columns(2)
                with kp1:
                    ct_val = st.text_input("先方担当者名", value=pmeta_hdr["contact_name"], key=f"hdr_meta_contact_{pver}")
                with kp2:
                    du_val = st.text_input("希望納期", value=pmeta_hdr["delivery_due"], key=f"hdr_meta_due_{pver}")
                purp_idx = PURPOSE_OPTIONS.index(pmeta_hdr["purpose"]) if pmeta_hdr["purpose"] in PURPOSE_OPTIONS else 0
                purp_val = st.selectbox("導入目的（提案書・稟議書へ自動記載）", PURPOSE_OPTIONS, index=purp_idx, key=f"hdr_meta_purpose_{pver}")
                bg_val = st.text_input("先方予算上限・目安", value=pmeta_hdr["budget_cap"], placeholder="例：税込100万円以内 / 1人4,000円", key=f"hdr_meta_budget_{pver}")
                req_val = st.text_area("先方必須要件・見送り理由メモ（案件一覧で検索ヒット）", value=pmeta_hdr.get("req_memo", ""), height=62, placeholder="例：抗菌・消臭試験書必須／耐荷重150kg以上（120kgは見送り）", key=f"hdr_meta_req_{pver}")
                hm_val = st.text_area("商談メモ（提案書にも反映可）", value=pmeta_hdr["hearing_memo"], height=62, placeholder="例：A4書庫に収めたい／5年後の更新コストを抑えたい", key=f"hdr_meta_memo_{pver}")

                with st.expander("標準取引条件・A4提案書オプション（デフォルト自動適用）", expanded=False):
                    vd_val = st.number_input("御見積有効期限（日）", min_value=7, max_value=180, value=int(pmeta_hdr["valid_days"]), step=1, key=f"hdr_meta_vdays_{pver}")
                    dn_val = st.text_input("納品・送料条件注記", value=pmeta_hdr["delivery_note"], key=f"hdr_meta_dnote_{pver}")
                    vt_val = st.checkbox("A4提案書にロット別3段階単価表（100/300/500等）を載せる", value=bool(pmeta_hdr["show_volume_tiers"]), key=f"hdr_meta_vtiers_{pver}")
                    ab_val = st.checkbox("名入れ・オリジナル帯対応可の注記を載せる", value=bool(pmeta_hdr["allow_branding"]), key=f"hdr_meta_brand_{pver}")
                    as_val = st.checkbox("事前サンプル貸出可の注記を載せる", value=bool(pmeta_hdr["allow_sample"]), key=f"hdr_meta_sample_{pver}")

                new_meta = {
                    "channel": ch_val,
                    "proposal_type": pt_val,
                    "status": st_val,
                    "contact_name": ct_val.strip() or "ご担当者様",
                    "purpose": purp_val,
                    "delivery_due": du_val.strip() or "ご発注後 約2〜3週間",
                    "budget_cap": bg_val.strip(),
                    "hearing_memo": hm_val.strip(),
                    "req_memo": req_val.strip(),
                    "valid_days": int(vd_val),
                    "delivery_note": dn_val.strip() or DEFAULT_PROPOSAL_META["delivery_note"],
                    "show_volume_tiers": bool(vt_val),
                    "allow_branding": bool(ab_val),
                    "allow_sample": bool(as_val),
                    "payment_terms": pmeta_hdr.get("payment_terms", DEFAULT_PROPOSAL_META["payment_terms"]),
                }
                if new_meta != pmeta_hdr:
                    st.session_state["mock_proposal_meta"] = new_meta
                    st.rerun()

            with tk2:
                if is_dirty_now and not is_tool_ws:
                    st.warning("● 未保存の変更があります（下のボタンで保存できます）")
                if st.button("この案件（全案＋カルテ）を保存", icon=":material/save:", type="primary", use_container_width=True, key="hdr_prop_save_btn", disabled=is_tool_ws):
                    rec_s = _save_active_proposal()
                    st.session_state["mock_toast_msg"] = f"案件「{rec_s['name']}」（{rec_s['plan_count']}案）を保存しました"
                    st.rerun()
                if st.button(f"案件一覧（過去提案 {prop_cnt}件）を開く", icon=":material/inventory_2:", use_container_width=True, key="hdr_goto_archive_btn"):
                    st.session_state["_mock_pending_ws"] = "archive"
                    st.rerun()

                st.markdown("---")
                st.markdown("**新規案件を白紙から始める**")
                new_p_cids = [c["id"] for c in DUMMY_COMPANIES]
                cur_p_cidx = new_p_cids.index(cur_comp_hdr["id"]) if cur_comp_hdr["id"] in new_p_cids else 0
                pick_new_cid = st.selectbox(
                    "提案先の会社（ランク・特値を自動適用）",
                    new_p_cids,
                    index=cur_p_cidx,
                    format_func=lambda cid: f"{COMPANY_MAP[cid]['name']}【{COMPANY_MAP[cid]['rank']}】",
                    key="hdr_new_prop_cid",
                )
                pick_new_comp = COMPANY_MAP[pick_new_cid]
                st.caption(f"適用設定：{pick_new_comp['rank_code']} ／ 個別特値 {len(pick_new_comp.get('special_prices', {}))}品")
                nw1, nw2 = st.columns(2)
                with nw1:
                    pick_new_ws = st.radio("種別", ["set", "parts"], index=0 if cur_ws_hdr == "set" else 1, format_func=lambda v: "防災セット" if v == "set" else "部材BOM", horizontal=True, key="hdr_new_prop_ws")
                with nw2:
                    pick_new_ch = st.radio("商流", ["direct", "wholesale"], format_func=lambda v: "法人直販" if v == "direct" else "卸・代理店", horizontal=True, key="hdr_new_prop_ch")
                new_pn = st.text_input("新規案件名", value=f"{pick_new_comp['name'][:12]} ご提案", key=f"hdr_new_prop_nm_{pick_new_cid}")
                if st.button("この会社で白紙の新規案件を作成", icon=":material/note_add:", use_container_width=True, key="hdr_new_prop_btn"):
                    st.session_state["mock_company_id"] = pick_new_cid
                    st.session_state["_mock_pending_company_id"] = pick_new_cid
                    _create_new_blank_proposal(new_pn, pick_new_ws, pick_new_comp, channel=pick_new_ch)
                    st.rerun()
    with h3:
        if st.button("見比べ", icon=":material/compare_arrows:", use_container_width=True, key="mock_open_cmp_btn", disabled=is_tool_ws):
            if cur_ws_now == "parts":
                open_bom_compare_modal()
            else:
                open_compare_modal()
    with h_mob:
        new_mob = st.toggle(
            "スマホ",
            value=is_mob_preview,
            key="mock_mob_toggle",
            help="iPhone幅（約390〜430px）での見え方をPC上で確認できます。",
        )
        if new_mob != is_mob_preview:
            st.session_state["mock_mob_preview"] = new_mob
            st.rerun()
    with h4:
        new_in = st.toggle(
            "社内編集",
            value=is_internal,
            key="mock_internal_toggle",
            disabled=is_tool_ws,
            help="商談でお客様に見せる時はOFF（緑ライン）にしてください。",
        )
        if new_in != is_internal:
            st.session_state["mock_internal_mode"] = new_in
            st.rerun()

    st.markdown('<hr style="margin:4px 0 10px 0; border:none; border-top:1px solid #e2e8f0;">', unsafe_allow_html=True)


    # ==========================================================
    # 6. コックピット本体（@st.fragment でKPIバー＋左右2ペインを部分リラン化！）
    # ==========================================================
    @st.fragment
    def render_cockpit_fragment():
        # ウィジェット描画前に予約された選択同期・リセットを安全適用（StreamlitAPIException完全防止）
        pend_sid = st.session_state.pop("_mock_pending_active_id", None)
        if pend_sid is not None:
            st.session_state["mock_active_id"] = pend_sid
            st.session_state["mock_in_plan_seg"] = pend_sid
            st.session_state["mock_pub_plan_seg"] = pend_sid
        pend_reset_sid = st.session_state.pop("_mock_pending_reset_price_sid", None)
        if pend_reset_sid is not None:
            for k in (f"m_pm_{pend_reset_sid}", f"m_bp_{pend_reset_sid}", f"m_adj_{pend_reset_sid}", "m_oq_in"):
                st.session_state.pop(k, None)
        pend_pm = st.session_state.pop("_mock_pending_picker_mode", None)
        if pend_pm is not None:
            st.session_state["mock_picker_mode"] = pend_pm
            st.session_state["mock_picker_mode_seg"] = pend_pm
        pend_cat = st.session_state.pop("_mock_pending_cat", None)
        if pend_cat is not None:
            st.session_state["mock_cat_seg"] = pend_cat

        is_in = bool(st.session_state["mock_internal_mode"])
        cur_comp = COMPANY_MAP.get(st.session_state["mock_company_id"], DUMMY_COMPANIES[0])
        catalog_all = get_all_catalog()
        cmap = get_catalog_map()
        active_set = _get_active_set()
        t_mgn = int(st.session_state["mock_target_mgn"])
        o_qty = int(st.session_state["mock_order_qty"])

        if st.session_state.get("mock_toast_msg"):
            st.toast(st.session_state["mock_toast_msg"], icon=":material/check_circle:")
            st.session_state["mock_toast_msg"] = ""

        # ------------------------------------------------------
        # A. お客様ご提案モード（プレゼン資料のように洗練された1画面）
        # ------------------------------------------------------
        if not is_in:
            set_ids = [s["id"] for s in st.session_state["mock_sets"]]
            pt_top1, pt_top2 = st.columns([3.2, 0.85], vertical_alignment="center")
            with pt_top1:
                sel_sid = st.segmented_control(
                    "ご提案プラン",
                    set_ids,
                    default=active_set["id"],
                    format_func=lambda sid: next((s["name"] for s in st.session_state["mock_sets"] if s["id"] == sid), sid),
                    label_visibility="collapsed",
                    key="mock_pub_plan_seg",
                )
            with pt_top2:
                if st.button("内容を編集する", icon=":material/edit:", use_container_width=True, key="pub_top_edit_btn"):
                    st.session_state["_mock_pending_internal"] = True
                    st.rerun()
            if sel_sid is None:
                _sync_active_set(active_set["id"])
                st.rerun(scope="fragment")
            elif sel_sid != active_set["id"]:
                _sync_active_set(sel_sid)
                st.rerun(scope="fragment")

            active_set = _get_active_set()
            m = calc_set_metrics(active_set, cur_comp, cmap, target_margin=t_mgn, order_qty=o_qty)
            pmeta = {**DEFAULT_PROPOSAL_META, **st.session_state.get("mock_proposal_meta", {})}
            pmeta_full = {**pmeta, "proposal_name": st.session_state["mock_proposal_name"]}
            ch = pmeta["channel"]
            plbl = _get_price_label(ch)
            ship_s = "送料込" if active_set.get("shipping_included", True) else "送料別"
            comp_hdr = (
                f'<div style="font-size:12px; font-weight:700; color:#0f766e; margin-bottom:2px;">{_html.escape(cur_comp["name"])} {_html.escape(pmeta["contact_name"])} 御提案（{_html.escape(st.session_state["mock_proposal_name"])}）</div>'
                if cur_comp["id"] != "STD" else f'<div style="font-size:12px; font-weight:700; color:#0f766e; margin-bottom:2px;">{_html.escape(st.session_state["mock_proposal_name"])}</div>'
            )
            rec_top = (
                '<div style="background:#0f766e; color:#ffffff; font-size:11.5px; font-weight:800; padding:4px 14px; '
                'margin:-18px -22px 12px -22px; border-radius:11px 11px 0 0; letter-spacing:0.04em;">★ おすすめプラン</div>'
                if active_set.get("is_recommended") else ""
            )
            tags_html = "".join(
                f'<span style="background:#f1f5f9; color:#334155; padding:2px 9px; border-radius:999px; font-size:11px; font-weight:600; margin-right:5px;">#{_html.escape(t)}</span>'
                for t in active_set.get("tags", [])
            )
            purp_pill = f'<span style="background:#ecfdf5; color:#065f46; border:1px solid #a7f3d0; padding:2px 9px; border-radius:999px; font-size:11px; font-weight:700; margin-right:5px;">目的：{_html.escape(pmeta["purpose"])}</span>'
            memo_box = (
                f'<div style="background:#f0fdfa; border-left:3px solid #0f766e; padding:6px 10px; border-radius:6px; font-size:12.5px; color:#0f766e; font-weight:600; margin-top:8px;">{_html.escape(active_set.get("memo", ""))}</div>'
                if str(active_set.get("memo", "")).strip() else ""
            )
            msrp_html = (
                f'<div style="font-size:11px; color:#475569; margin-top:2px;">参考上代目安：¥{m["msrp_est"]:,}（税別）</div>'
                if ch == "wholesale" else ""
            )
            st.markdown(
                f'<div class="saas-card" style="padding:18px 22px; margin:8px 0 10px 0; border-left:4px solid #0f766e;">'
                f'{rec_top}'
                f'<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:flex-start; gap:12px;">'
                f'<div>'
                f'{comp_hdr}'
                f'<div style="font-size:21px; font-weight:900; color:#0f172a;">{_html.escape(active_set["name"])}</div>'
                f'<div style="margin-top:6px;">{purp_pill}{tags_html}</div>'
                f'<div style="margin-top:10px; font-size:12.5px; color:#475569;">'
                f'包材：<b>{_html.escape(active_set.get("pack_name", ""))}</b> ｜ '
                f'構成：<b>全{m["item_kinds"]}種（{m["total_pcs"]}点）</b> ｜ '
                f'保存目安：<b>{_html.escape(m["min_shelf_short"])}</b>'
                f'</div>'
                f'{memo_box}'
                f'</div>'
                f'<div style="text-align:right; background:#f0fdfa; border:1px solid #99f6e4; border-radius:12px; padding:10px 18px; font-variant-numeric:tabular-nums;">'
                f'<div style="font-size:11px; font-weight:700; color:#0f766e;">{plbl}（1セット・税別・{ship_s}）</div>'
                f'<div style="font-size:28px; font-weight:900; color:#0f766e; line-height:1.15;">¥{m["price"]:,}</div>'
                f'<div style="font-size:12px; font-weight:700; color:#115e59;">税込 ¥{m["price_inc_tax"]:,}（適用税率 {m["tax_rate_applied"]}%）</div>'
                f'{msrp_html}'
                f'<div style="font-size:11.5px; font-weight:800; color:#0f172a; margin-top:4px; padding-top:4px; border-top:1px dashed #99f6e4;">'
                f'{m["order_qty"]:,}セット税込総額 ¥{m["order_sales_inc_tax"]:,}</div>'
                f'<div style="font-size:11px; color:#0f766e;">5年備蓄換算：1名 月額約¥{m["monthly_per_person"]:,}（税込）</div>'
                f'</div>'
                f'</div>'
                f'<div style="margin-top:12px; padding-top:10px; border-top:1px solid #f1f5f9;">'
                f'<div style="font-size:11px; font-weight:700; color:#64748b;">防災バランス（5カテゴリ）</div>'
                f'{render_balance_pills_html(m["covered_cats"])}'
                f'</div>'
                f'</div>',
                unsafe_allow_html=True,
            )

            # ★ 法人稟議・総務ウケ抜群の自動算出カード2枚（保管スペース換算 ＋ 5年更新コスト＆備蓄ガイドライン）
            guide_badges = "".join(
                f'<span style="background:{"#ecfdf5" if ok else "#f1f5f9"}; color:{"#065f46" if ok else "#94a3b8"}; '
                f'border:1px solid {"#6ee7b7" if ok else "#e2e8f0"}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; margin-right:5px;">'
                f'{"✓ " if ok else "− "}{lbl}</span>'
                for lbl, ok in m["guideline_checks"]
            )
            renew_line = (
                f"5年後は期限品（約¥{m['expiry_sell_total']:,}分）のみ交換でOK → <b style='color:#0f766e;'>次回更新コスト約{m['renewal_save_pct']}%圧縮</b>"
                if m["expiry_sell_total"] > 0
                else "長期保管可能な雑貨中心のため、定期入替コストを最小化できます"
            )
            bv1, bv2 = st.columns(2)
            with bv1:
                st.markdown(
                    f'<div class="saas-card" style="padding:10px 14px; margin-bottom:10px; font-size:12px;">'
                    f'<div style="font-size:11px; font-weight:800; color:#0f766e; margin-bottom:4px;">■ オフィス保管スペース目安（{m["order_qty"]:,}セット）</div>'
                    f'<div style="color:#0f172a;">外箱 <b>約{m["storage_cases"]}ケース</b>（1箱{m["storage_case_qty"]}個入） ／ コピー用紙箱 <b>約{m["storage_copy_boxes"]}箱分</b></div>'
                    f'<div style="color:#475569; margin-top:2px;">標準オフィス書庫 <b>約{m["storage_cabinets"]}台分</b>（包材サイズ目安：{_html.escape(m["storage_dims"])}）</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            with bv2:
                st.markdown(
                    f'<div class="saas-card" style="padding:10px 14px; margin-bottom:10px; font-size:12px;">'
                    f'<div style="font-size:11px; font-weight:800; color:#0f766e; margin-bottom:4px;">■ 5年運用コスト ＆ 備蓄ガイドライン基本4要素</div>'
                    f'<div style="color:#0f172a;">{renew_line}</div>'
                    f'<div style="margin-top:5px;">{guide_badges}</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            if m["items_detail"]:
                pub_rows = [
                    {
                        "No.": i,
                        "カテゴリ": it["cat_label"],
                        "商品名": it["name"],
                        "数量": it["qty"],
                        "特徴・ポイント": it["note"],
                        "保存目安": it["shelf_txt"],
                    }
                    for i, it in enumerate(m["items_detail"], 1)
                ]
                st.dataframe(pd.DataFrame(pub_rows), use_container_width=True, hide_index=True)
            else:
                st.info("まだ商品が入っていません。「編集へ戻る」から商品を追加してください。")

            # 取引条件フッター（免責ガード自動印字）
            exp_txt = " ｜ 食品・飲料水は納品時残存賞味期限4年以上保証" if m.get("has_food") else ""
            st.caption(
                f"【標準御取引条件】御見積有効期限：発行より{pmeta['valid_days']}日間 ｜ "
                f"在庫は流動的なためご発注確定時引き当て ｜ {pmeta['delivery_note']}{exp_txt}"
            )

            all_pub_metrics = [
                (ps, calc_set_metrics(ps, cur_comp, cmap, target_margin=t_mgn, order_qty=o_qty))
                for ps in st.session_state["mock_sets"]
            ]
            n_all_sets = len(all_pub_metrics)
            a4_html_bytes = build_a4_proposal_html(pmeta_full, all_pub_metrics, cur_comp).encode("utf-8")

            if is_mob_preview:
                dl0, dl1 = st.columns(2)
                dl_pdf, dl2, dl3 = st.columns([1.2, 1.0, 1.0])
            else:
                dl0, dl1, dl_pdf, dl2, dl3 = st.columns([0.85, 0.95, 1.25, 1.05, 1.05])
            with dl0:
                if st.button("編集へ戻る", icon=":material/edit:", use_container_width=True, key="pub_back_edit_btn"):
                    st.session_state["_mock_pending_internal"] = True
                    st.rerun()
            with dl1:
                if st.button(f"{n_all_sets}案を見比べる", icon=":material/compare_arrows:", use_container_width=True, key="pub_open_cmp_btn", disabled=(n_all_sets < 2)):
                    open_compare_modal()
            with dl_pdf:
                safe_pname_dl = _sanitize_fname_token(st.session_state["mock_proposal_name"])
                st.download_button(
                    "A4提案書 (PDF印刷用)",
                    icon=":material/picture_as_pdf:",
                    data=a4_html_bytes,
                    file_name=f"A4企画提案書_{safe_pname_dl}_{datetime.now().strftime('%Y%m%d')}.html",
                    mime="text/html",
                    type="primary",
                    use_container_width=True,
                    help="ダウンロードしてブラウザで開き「PDF保存 / 印刷」を押すだけでデザイナー品質のA4横2枚PDFになります。",
                )
            with dl2:
                if n_all_sets >= 2:
                    st.download_button(
                        f"全{n_all_sets}案Excel",
                        icon=":material/download:",
                        data=build_multi_plan_excel_bytes(all_pub_metrics, cur_comp, channel=ch),
                        file_name=f"OEM提案書_{safe_pname_dl}_{n_all_sets}案_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
                else:
                    st.download_button(
                        "企画提案書Excel",
                        icon=":material/download:",
                        data=build_client_proposal_excel_bytes(active_set, m, cur_comp, channel=ch),
                        file_name=f"OEM提案書_{_sanitize_fname_token(active_set['name'])}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
            with dl3:
                target_mail_list = all_pub_metrics if n_all_sets >= 2 else [(active_set, m)]
                all_plan_items = []
                seen_skus_ev = set()
                for _, pm_i in target_mail_list:
                    for it_i in pm_i["items_detail"]:
                        if it_i["sku"] not in seen_skus_ev:
                            seen_skus_ev.add(it_i["sku"])
                            all_plan_items.append(it_i)
                ev_all_for_plan = _collect_plan_evidences(all_plan_items, include_unknown=True, only_shareable=False)
                ev_share_ok = [
                    e for e in ev_all_for_plan
                    if e.get("judge") == "◎" and e.get("external_share_ok", True) and not e.get("needs_recheck", False)
                    and (e.get("pdf_url") or e.get("file_name"))
                ]
                ev_internal_only = [
                    e for e in ev_all_for_plan
                    if e.get("judge") == "◎" and not e.get("external_share_ok", True)
                ]
                ev_recheck = [e for e in ev_all_for_plan if e.get("needs_recheck", False)]
                ev_stale = [e for e in ev_share_ok if _is_evidence_stale(e.get("test_date", ""))]
                ev_unks = [e for e in ev_all_for_plan if e.get("judge") == "？"]

                with st.popover("メール＆稟議", icon=":material/mail:", use_container_width=True):
                    tm1, tm2, tm3 = st.tabs(["フォローメール", "社内稟議ドラフト", f"提出ZIP＆添付({len(ev_share_ok)})"])
                    with tm1:
                        tone_pub = st.radio(
                            "メールのトーン",
                            ["formal", "followup"],
                            format_func=lambda v: "丁寧な初回提案" if v == "formal" else "商談お礼・確認",
                            horizontal=True,
                            key="mock_pub_mail_tone",
                        )
                        subj_p, body_p = build_followup_email_texts(target_mail_list, cur_comp, tone=tone_pub, channel=ch)
                        st.caption("① 件名（1クリックコピー）")
                        st.code(subj_p, language="text")
                        st.caption("② 本文（1クリックコピー → 提出一式ZIPまたはA4提案書・Excelを添付）")
                        st.code(body_p, language="text")
                    with tm2:
                        st.caption("先方の総務・購買担当者がそのまま社内稟議へコピペできる起案書ドラフトです。")
                        ringi_txt = build_ringi_draft_text(pmeta_full, target_mail_list, cur_comp)
                        st.code(ringi_txt, language="text")
                    with tm3:
                        st.caption("【社内提出準備用】「社外提出OK」かつ「要再確認OFF」の試験書だけを自動抽出・ZIP梱包します。")
                        if ev_internal_only:
                            int_names = "、".join(f"{e['product_name']}〔{e['field_label']}〕" for e in ev_internal_only)
                            st.error(f"🔴 社内確認専用（仕入先・工場名あり／要マスク）が {len(ev_internal_only)}件 あります → 誤流出防止のためZIPから自動除外しました（{int_names}）")
                        if ev_recheck:
                            rc_names = "、".join(f"{e['product_name']}〔{e['field_label']}〕" for e in ev_recheck)
                            st.warning(f"⚠️ 仕様変更・要再確認ブレーキ中が {len(ev_recheck)}件 あります → ZIPから自動除外しました（{rc_names}）")
                        if ev_stale:
                            st_names = "、".join(f"{e['product_name']}〔{e['field_label']}：{e['test_date']}〕" for e in ev_stale)
                            st.warning(f"⏳ 試験日から3年以上経過（要鮮度確認）が {len(ev_stale)}件 あります（{st_names}）")
                        if ev_unks:
                            st.info(f"？ 未確認仕様が {len(ev_unks)}件 残っています（仕様・試験DBで更新できます）。")

                        if ev_share_ok:
                            for ep in ev_share_ok:
                                stale_tag = " `⚠️3年超`" if _is_evidence_stale(ep.get("test_date", "")) else ""
                                fn_disp = ep.get("file_name") or ep.get("pdf_url") or "登録済"
                                st.markdown(
                                    f"- ✅ **{ep['product_name']}** 〔{ep['field_label']}〕（試験日:{ep.get('test_date') or '—'}）{stale_tag}  \n"
                                    f"  📎 `{fn_disp}`"
                                )
                        else:
                            st.info("現在の構成品に社外提出OKの試験書ファイルはありません（A4提案書＋ExcelのみでZIP生成可能です）。")

                        # ★ 遅延2ステップZIP生成（会社・数量・カルテ・PDF差し替えまで完全ハッシュ連動！）
                        st.markdown("---")
                        ev_sig_part = "|".join(
                            f"{e['id']}:{e.get('updated_at','')}:{e.get('file_name','')}:{e.get('external_share_ok')}:{e.get('needs_recheck')}"
                            for e in ev_share_ok
                        )
                        zip_sig = hashlib.md5(
                            f"{_compute_proposal_sig()}|{st.session_state.get('mock_spec_ver', 0)}|{ev_sig_part}".encode("utf-8")
                        ).hexdigest()[:10]
                        if st.button(
                            f"📦 提出一式ZIPを作成（A4提案書＋Excel＋社外OK試験書 {len(ev_share_ok)}件）",
                            type="primary",
                            use_container_width=True,
                            key=f"pub_build_zip_{zip_sig}",
                        ):
                            xl_bytes = (
                                build_multi_plan_excel_bytes(all_pub_metrics, cur_comp, channel=ch)
                                if n_all_sets >= 2 else build_client_proposal_excel_bytes(active_set, m, cur_comp, channel=ch)
                            )
                            xl_fn = f"比較提案書_{n_all_sets}案.xlsx" if n_all_sets >= 2 else "企画提案書.xlsx"
                            zbytes = _build_submission_zip_bytes(
                                st.session_state["mock_proposal_name"], a4_html_bytes, xl_bytes, xl_fn, ev_share_ok
                            )
                            st.session_state["_mock_ready_zip"] = {"sig": zip_sig, "bytes": zbytes}

                        ready_z = st.session_state.get("_mock_ready_zip")
                        if ready_z and ready_z.get("sig") == zip_sig:
                            z_sz = len(ready_z["bytes"])
                            if z_sz >= 15 * 1024 * 1024:
                                st.warning("⚠️ ZIPサイズが15MBを超えています。メール添付上限を超える可能性があるため、ギガファイル便やGoogleドライブ共有リンクをご利用ください。")
                            sz_lbl = f"{z_sz / 1024:.1f} KB" if z_sz < 1024 * 1024 else f"{z_sz / (1024 * 1024):.1f} MB"
                            st.download_button(
                                f"提出一式ZIPをダウンロード（{sz_lbl}）",
                                icon=":material/folder_zip:",
                                data=ready_z["bytes"],
                                file_name=f"提出一式_{_sanitize_fname_token(st.session_state['mock_proposal_name'])}_{datetime.now().strftime('%Y%m%d')}.zip",
                                mime="application/zip",
                                use_container_width=True,
                                key=f"pub_dl_zip_{zip_sig}",
                            )
            return

        # ------------------------------------------------------
        # B. 社内編集モード（1枚の白いKPIバー ＋ 左右2ペイン・ECカート風）
        # ------------------------------------------------------
        _render_locked_proposal_banner("set_in")
        m = calc_set_metrics(active_set, cur_comp, cmap, target_margin=t_mgn, order_qty=o_qty)

        # ① 1枚の白い横長KPIバー（4区画＋目標粗利プログレスバー）
        allowed_cost = int(round(m["price"] * (1.0 - t_mgn / 100.0)))
        remain_cost = allowed_cost - m["total_cost"]
        mgn_ok = m["margin_pct"] >= t_mgn
        mgn_col = "#15803d" if mgn_ok else "#dc2626"
        prog_pct = min(100, max(0, int(round((m["margin_pct"] / max(t_mgn, 1)) * 100))))

        ship_tag = "送料込" if m["shipping_included"] else "送料別"
        oh_tag = f"諸掛利益乗せ¥{m['overhead_sell']:,}" if m["overhead_markup"] else f"諸掛実費¥{m['overhead_sell']:,}"
        if m["diff_vs_company_stack"] != 0:
            sg = "+" if m["diff_vs_company_stack"] > 0 else "▲"
            price_sub = f"会社積上 ¥{m['company_stacked_price']:,} ({sg}¥{abs(m['diff_vs_company_stack']):,})"
        else:
            price_sub = f"商品売価 ¥{m['goods_sell_total']:,} ＋ {oh_tag}"

        if not m["items_detail"]:
            inv_pill = '<span style="background:#f1f5f9; color:#475569; padding:1px 7px; border-radius:999px; font-weight:700;">商品未追加</span>'
        elif not m["has_stock_managed_items"]:
            inv_pill = '<span style="background:#f5f3ff; color:#6d28d9; padding:1px 7px; border-radius:999px; font-weight:700;">仮商品のみ（別途手配）</span>'
        elif m["shortages"]:
            sh_nm = m["shortages"][0]["name"][:8]
            inv_pill = f'<span style="background:#fef2f2; color:#dc2626; padding:1px 7px; border-radius:999px; font-weight:700;">不足あり({sh_nm}等・最大{m["max_buildable"]})</span>'
        else:
            inv_pill = f'<span style="background:#ecfdf5; color:#065f46; padding:1px 7px; border-radius:999px; font-weight:700;">即納OK（最大{m["max_buildable"]:,}セット）</span>'

        remain_txt = (
            f"あと ¥{remain_cost:,} 分の原価を追加可"
            if remain_cost >= 0 else f"目標まで原価 ¥{abs(remain_cost):,} 超過"
        )

        st.markdown(
            f'<div class="kpi-strip">'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">販売金額（1セット・{ship_tag}）</div>'
            f'<div class="kpi-val">¥{m["price"]:,}</div>'
            f'<div class="kpi-sub">{price_sub}</div>'
            f'</div>'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">1セット粗利 ／ 粗利率（目標 {t_mgn}%）</div>'
            f'<div class="kpi-val" style="color:{mgn_col};">¥{m["profit"]:,} <span style="font-size:15px;">({m["margin_pct"]:.1f}%)</span></div>'
            f'<div style="height:4px; background:#e2e8f0; border-radius:999px; overflow:hidden; margin:5px 0 3px 0;">'
            f'<div style="width:{prog_pct}%; height:100%; background:{mgn_col}; border-radius:999px;"></div></div>'
            f'<div class="kpi-sub" style="color:{mgn_col}; font-weight:600;">{remain_txt}</div>'
            f'</div>'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">{m["order_qty"]:,}セット受注合計 ＆ 在庫判定</div>'
            f'<div class="kpi-val" style="font-size:17px;">売上 ¥{m["order_sales_total"]:,} <span style="font-size:12px; color:#64748b;">/ 粗利 ¥{m["order_profit_total"]:,}</span></div>'
            f'<div class="kpi-sub" style="margin-top:5px;">{inv_pill}</div>'
            f'</div>'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">防災バランス ＆ {m["min_shelf_short"]}（{m["tax_note"]}）</div>'
            f'{render_balance_pills_html(m["covered_cats"], compact=True)}'
            f'<div class="kpi-sub">総原価 ¥{m["total_cost"]:,}（商品¥{m["goods_cost"]:,}＋諸掛¥{m["overhead_cost"]:,}）</div>'
            f'</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        # ② 左右2ペイン・コックピット（左：44% 商品を選ぶ棚 ／ 右：56% 作成中のセット）
        if st.session_state.get("mock_mob_preview"):
            right_pane = st.container()
            left_pane = st.container()
        else:
            left_pane, right_pane = st.columns([0.44, 0.56], gap="medium")

        # ==================== 左ペイン：商品を選ぶ棚 ====================
        with left_pane:
            with st.container(border=True):
                sp_count = len(cur_comp.get("special_prices", {}))
                lp_h1, lp_h2, lp_h3, lp_h4 = st.columns([1.1, 1.15, 0.9, 0.72], vertical_alignment="center")
                with lp_h1:
                    st.markdown('<div class="pane-title">商品を選ぶ棚</div>', unsafe_allow_html=True)
                with lp_h2:
                    pm_seg = st.segmented_control(
                        "追加方法",
                        ["search", "natural"],
                        default=st.session_state["mock_picker_mode"],
                        format_func=lambda v: "検索棚" if v == "search" else "文章・入札",
                        label_visibility="collapsed",
                        key="mock_picker_mode_seg",
                    )
                    if pm_seg is None:
                        st.session_state["_mock_pending_picker_mode"] = st.session_state["mock_picker_mode"]
                        st.rerun(scope="fragment")
                    elif pm_seg != st.session_state["mock_picker_mode"]:
                        st.session_state["mock_picker_mode"] = pm_seg
                        st.rerun(scope="fragment")
                with lp_h3:
                    with st.popover(f"登録単価({sp_count})", icon=":material/sell:", use_container_width=True):
                        st.markdown(f"**{cur_comp['name']} の登録価格一覧**")
                        st.caption(f"適用条件：{cur_comp['rank']}（個別特値 {sp_count}品）")
                        reg_rows = []
                        for it_r in catalog_all:
                            us_r, pb_r = get_company_unit_price(it_r, cur_comp)
                            mgn_r = round((us_r - it_r["cost"]) / us_r * 100.0, 1) if us_r > 0 else 0.0
                            reg_rows.append({
                                "区分": "★特値" if pb_r == "特値" else pb_r,
                                "品番": it_r["sku"],
                                "商品名": it_r["name"],
                                "標準単価": it_r["std_price"],
                                "会社登録売価": us_r,
                                "原価": it_r["cost"],
                                "粗利率": f"{mgn_r:.1f}%",
                            })
                        # 特値がある商品を先頭へ並べる
                        reg_rows.sort(key=lambda r: (0 if r["区分"] == "★特値" else 1, r["品番"]))
                        st.dataframe(pd.DataFrame(reg_rows), use_container_width=True, hide_index=True, height=340)
                with lp_h4:
                    with st.popover("仮商品", icon=":material/add_circle:", use_container_width=True):
                        st.markdown("**マスタ未登録の仮商品を追加**")
                        t_nm = st.text_input("仮商品名", placeholder="例：5年保存パン（缶入）", key="m_tmp_nm")
                        tc1, tc2 = st.columns(2)
                        with tc1:
                            t_cat = st.selectbox("カテゴリ", [k for k, *_ in CATEGORIES], format_func=lambda k: CAT_META[k][0], index=4, key="m_tmp_cat")
                            t_cost = st.number_input("仮原価(円)", min_value=10, max_value=20000, value=280, step=10, key="m_tmp_cost")
                        with tc2:
                            t_exp = st.selectbox("保存目安", [0, 36, 60, 120], index=2, format_func=lambda v: "期限なし" if v == 0 else f"{v//12}年", key="m_tmp_exp")
                            t_sell = st.number_input("仮売価(円)", min_value=10, max_value=30000, value=480, step=10, key="m_tmp_sell")
                        t_tax = st.radio("税率", [8, 10], horizontal=True, format_func=lambda v: f"{v}%", key="m_tmp_tax")
                        if st.button("カートへ追加", icon=":material/add:", type="primary", use_container_width=True, key="m_tmp_add_btn"):
                            if not t_nm.strip():
                                st.warning("仮商品名を入力してください。")
                            else:
                                new_sk = f"TMP-{len(st.session_state['mock_custom_catalog']) + 1:02d}"
                                st.session_state["mock_custom_catalog"].append({
                                    "sku": new_sk, "name": t_nm.strip(), "cat": t_cat,
                                    "cost": int(t_cost), "std_price": int(t_sell), "stock": None,
                                    "has_expiry": t_exp > 0, "shelf_life_months": int(t_exp) if t_exp > 0 else None,
                                    "tax_rate": int(t_tax), "is_core": True, "is_temp": True,
                                    "note": "企画試作・新規手配アイテム",
                                })
                                _add_sku_to_set(active_set, new_sk, 1)
                                st.session_state["mock_cart_ver"] += 1
                                st.session_state["mock_toast_msg"] = f"仮商品「{t_nm.strip()}」をカートへ追加しました"
                                st.rerun(scope="fragment")

                if st.session_state["mock_picker_mode"] == "search":
                    # 選択会社の登録価格条件をひと目で表示
                    st.markdown(
                        f'<div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; padding:5px 10px; margin-bottom:6px; font-size:11.5px; color:#334155;">'
                        f'適用単価：<b>{_html.escape(cur_comp["name"])}</b>（{_html.escape(cur_comp["rank"])}・特値 <b>{sp_count}品</b>）'
                        f'</div>',
                        unsafe_allow_html=True,
                    )
                    s_col1, s_col2, s_col3 = st.columns([1.3, 0.95, 0.72], vertical_alignment="center")
                    with s_col1:
                        free_q = st.text_input(
                            "商品検索",
                            placeholder="品番・商品名で検索（空欄＝主力品）",
                            label_visibility="collapsed",
                            key="mock_free_q",
                        )
                    with s_col2:
                        is_fixed_mode = (active_set.get("price_mode", "company_stack") == "fixed_budget")
                        if is_fixed_mode:
                            budget_lbl = f"原価¥{remain_cost:,}以下" if remain_cost >= 0 else f"超過¥{abs(remain_cost):,}"
                        else:
                            budget_lbl = f"原価¥{remain_cost:,}以下" if remain_cost >= 0 else "目標粗利品"
                        only_fit_budget = st.toggle(
                            budget_lbl,
                            value=False,
                            key="mock_only_fit_budget",
                            help="残り原価枠（または目標粗利）に収まる商品だけへ絞り込みます。",
                        )
                    with s_col3:
                        only_special_price = st.toggle(
                            "★特値のみ",
                            value=False,
                            disabled=(sp_count == 0),
                            key="mock_only_special_price",
                            help="選択中の会社に個別特値が登録されている商品だけを表示します。",
                        )
                    sel_cat = st.segmented_control(
                        "カテゴリ",
                        ["all"] + [k for k, *_ in CATEGORIES],
                        default="all",
                        format_func=lambda k: "すべて" if k == "all" else CAT_META[k][0],
                        label_visibility="collapsed",
                        key="mock_cat_seg",
                    )
                    if sel_cat is None:
                        st.session_state["_mock_pending_cat"] = "all"
                        st.rerun(scope="fragment")

                    # ★ カテゴリ選択時のみ静かに出現する「試験要件1タップ絞り込みチップ」
                    req_chips_sel = []
                    if sel_cat in SHELF_REQ_CHIPS:
                        chip_defs = SHELF_REQ_CHIPS[sel_cat]
                        chip_map = {fk: fl for fk, fl in chip_defs}
                        req_chips_sel = st.pills(
                            "試験要件で絞る",
                            [fk for fk, _ in chip_defs],
                            format_func=lambda fk: chip_map[fk],
                            selection_mode="multi",
                            label_visibility="collapsed",
                            key=f"mock_req_chips_{sel_cat}",
                        ) or []

                    ev_all_shelf = _get_spec_evidence_list()
                    ev_ok_map = {}
                    for ev_i in ev_all_shelf:
                        if ev_i.get("judge") == "◎" and not ev_i.get("needs_recheck", False):
                            ev_ok_map.setdefault(ev_i["sku"], set()).add(ev_i["field_key"])

                    q_tokens = [tok.lower() for tok in free_q.replace("　", " ").split() if tok.strip()]
                    filtered = []
                    for it in catalog_all:
                        if sel_cat != "all" and it["cat"] != sel_cat:
                            continue
                        # 検索窓が空なら「防災主力品」だけを表示し、文字入力時のみ全商品横断（本番数千品番対応設計）
                        if not q_tokens and not only_special_price and not req_chips_sel and not it.get("is_core", True):
                            continue
                        if only_special_price and it["sku"] not in cur_comp.get("special_prices", {}):
                            continue
                        if req_chips_sel:
                            sku_oks = ev_ok_map.get(it["sku"], set())
                            if not all(rk in sku_oks for rk in req_chips_sel):
                                continue
                        if only_fit_budget:
                            if is_fixed_mode:
                                if remain_cost < 0 or it["cost"] > remain_cost:
                                    continue
                            else:
                                u_s_chk, _ = get_company_unit_price(it, cur_comp)
                                it_mgn = ((u_s_chk - it["cost"]) / u_s_chk * 100.0) if u_s_chk > 0 else 0.0
                                if remain_cost >= 0:
                                    if it["cost"] > remain_cost:
                                        continue
                                elif it_mgn < t_mgn:
                                    continue
                        if q_tokens:
                            hay = f"{it['sku']} {it['name']} {it['note']} {CAT_META[it['cat']][0]}".lower()
                            if not all(tok in hay for tok in q_tokens):
                                continue
                        filtered.append(it)

                    filtered = filtered[:30]
                    in_qty_map = {x["sku"]: int(x["qty"]) for x in active_set["items"]}

                    if not filtered:
                        st.info("条件に一致する商品がありません。フィルタやキーワードを緩めてみてください。")
                    else:
                        picker_rows = []
                        for it in filtered:
                            u_sell, p_basis = get_company_unit_price(it, cur_comp)
                            in_q = in_qty_map.get(it["sku"], 0)
                            ev_cnt = len(ev_ok_map.get(it["sku"], set()))
                            nm_disp = f"{it['name']} [入{in_q}]" if in_q > 0 else it["name"]
                            if ev_cnt > 0:
                                nm_disp = f"{nm_disp} [試験◎{ev_cnt}]"
                            basis_disp = f"★特値(標¥{it['std_price']})" if p_basis == "特値" else p_basis
                            picker_rows.append({
                                "選択": False,
                                "個数": 1,
                                "sku": it["sku"],
                                "商品名": nm_disp,
                                "登録売価": u_sell,
                                "区分": basis_disp,
                                "原価": it["cost"],
                                "在庫": "別途" if it.get("stock") is None else f"{it['stock']:,}",
                            })

                        # ★ st.form で包むことで、複数チェック＆個数入力中はリランゼロ・通信ゼロ！
                        sig_raw = f"{st.session_state['mock_picker_ver']}|{st.session_state['mock_cart_ver']}|{cur_comp['id']}|{sel_cat}|{'+'.join(sorted(req_chips_sel))}|{free_q}|{only_fit_budget}|{only_special_price}|{remain_cost}|{len(picker_rows)}"
                        sig_hash = hashlib.md5(sig_raw.encode("utf-8")).hexdigest()[:8]
                        with st.form(f"mock_picker_form_{sig_hash}", border=False):
                            st.caption(f"表示 {len(picker_rows)}件（チェック中は画面リロードしません → 下のボタンで一括追加）")
                            ed_pick = st.data_editor(
                                pd.DataFrame(picker_rows),
                                column_order=["選択", "個数", "商品名", "登録売価", "区分", "原価", "在庫"],
                                disabled=["商品名", "登録売価", "区分", "原価", "在庫"],
                                column_config={
                                    "選択": st.column_config.CheckboxColumn("✓", width="small"),
                                    "個数": st.column_config.NumberColumn("数", min_value=1, max_value=50, step=1, width="small"),
                                    "商品名": st.column_config.TextColumn("商品名", width="large"),
                                    "登録売価": st.column_config.NumberColumn("登録売価", format="¥%d", width="small"),
                                    "区分": st.column_config.TextColumn("価格区分", width="small"),
                                    "原価": st.column_config.NumberColumn("原価", format="¥%d", width="small"),
                                    "在庫": st.column_config.TextColumn("在庫", width="small"),
                                },
                                hide_index=True,
                                use_container_width=True,
                                height=360,
                                key=f"mock_picker_ed_{sig_hash}",
                            )
                            submitted_add = st.form_submit_button(
                                "チェックした商品をカートへまとめて追加",
                                icon=":material/add_shopping_cart:",
                                type="primary",
                                use_container_width=True,
                            )
                            if submitted_add:
                                picked_recs = [r for r in ed_pick.to_dict("records") if r.get("選択")]
                                if not picked_recs:
                                    st.warning("追加したい商品の左端「✓」にチェックを入れてください。")
                                else:
                                    for r in picked_recs:
                                        _add_sku_to_set(active_set, r["sku"], int(r.get("個数") or 1))
                                    st.session_state["mock_picker_ver"] += 1
                                    st.session_state["mock_cart_ver"] += 1
                                    st.session_state["mock_toast_msg"] = f"{len(picked_recs)}品をカートへ追加しました"
                                    st.rerun(scope="fragment")
                else:
                    nat_sub = st.radio(
                        "入力モード",
                        ["tender_check", "quick_set"],
                        format_func=lambda v: "入札要件チェック（◎△✕？）" if v == "tender_check" else "文章で一発セット",
                        horizontal=True,
                        label_visibility="collapsed",
                        key="mock_nat_sub_mode",
                    )
                    if nat_sub == "quick_set":
                        st.caption("メールや依頼メモをそのまま貼り付けると、予算・セット数・商品をまとめて反映します。")
                        with st.form("mock_nat_form", border=False):
                            nat_txt = st.text_area(
                                "依頼文",
                                placeholder="例：予算4000円 200セット 懐中電灯、簡易トイレ、ブランケット、保存水、アルファ米",
                                height=110,
                                label_visibility="collapsed",
                                key="mock_nat_ta",
                            )
                            nb1, nb2 = st.columns(2)
                            with nb1:
                                do_add = st.form_submit_button("今の案へ追加", icon=":material/add:", type="primary", use_container_width=True)
                            with nb2:
                                do_rep = st.form_submit_button("今の案を上書き", icon=":material/auto_awesome:", use_container_width=True)
                            if do_add or do_rep:
                                res = parse_mock_natural_text(nat_txt, catalog_all)
                                if not (res["budget"] or res["order_qty"] or res["items"]):
                                    st.warning("キーワード・予算・セット数を読み取れませんでした。")
                                else:
                                    if res["order_qty"]:
                                        st.session_state["mock_order_qty"] = res["order_qty"]
                                    if res["budget"]:
                                        active_set["price_mode"] = "fixed_budget"
                                        active_set["price"] = res["budget"]
                                    if do_rep and res["items"]:
                                        active_set["items"] = []
                                    for it_p in res["items"]:
                                        _add_sku_to_set(active_set, it_p["sku"], it_p["qty"])
                                    _reset_set_price_widget_keys(active_set["id"])
                                    st.session_state["mock_cart_ver"] += 1
                                    st.session_state["mock_toast_msg"] = f"文章から {len(res['items'])}品 を反映しました"
                                    st.rerun(scope="fragment")
                    else:
                        # ★ 仕様書コピペ → 適合マトリクス（◎△✕？）→ ？未確認だけの社内確認メッセージ1本化
                        pend_t_txt = st.session_state.pop("_mock_pending_tender_txt", None)
                        if pend_t_txt is not None:
                            st.session_state["mock_tender_ta"] = pend_t_txt
                        tc_h1, tc_h2 = st.columns([1.3, 1.0], vertical_alignment="center")
                        with tc_h1:
                            st.caption("仕様書メールを貼ると候補商品との ◎/△/✕/？ 適合表を自動生成します。")
                        with tc_h2:
                            if st.button("サイボウ様サンプルを流し込む", icon=":material/science:", use_container_width=True, key="mock_tender_sample_btn"):
                                st.session_state["_mock_pending_tender_txt"] = (
                                    "サイボウ様 入札仕様要件：\n"
                                    "・防災トイレは抗菌試験・消臭試験あり、10年保存必須\n"
                                    "・防臭袋は臭気透過試験あり（多層フィルム）\n"
                                    "・エアマットは耐荷重150kg以上、防炎性能あり"
                                )
                                st.session_state["mock_tender_run"] = True
                                st.rerun(scope="fragment")

                        t_txt = st.text_area(
                            "仕様要件テキスト",
                            placeholder="例：トイレは抗菌・消臭試験あり10年保存、防臭袋は臭気試験あり、エアマットは耐荷重150kg以上",
                            height=95,
                            label_visibility="collapsed",
                            key="mock_tender_ta",
                        )
                        if st.button("仕様・試験DBと照合する", icon=":material/fact_check:", type="primary", use_container_width=True, key="mock_tender_check_go"):
                            st.session_state["mock_tender_run"] = True

                        if st.session_state.get("mock_tender_run") and str(t_txt or "").strip():
                            tres = _match_tender_requirements(t_txt, catalog_all, _get_spec_evidence_list())
                            req_pills_html = "".join(
                                f'<span style="background:#eff6ff; color:#1d4ed8; border:1px solid #bfdbfe; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; margin-right:4px;">{_html.escape(fl)}</span>'
                                for _, fl, _ in tres["detected"]
                            )
                            st.markdown(f'<div style="margin:4px 0 8px 0;">検出要件：{req_pills_html}</div>', unsafe_allow_html=True)

                            if tres["rows"]:
                                all_req_cols = [fl for _, fl, _ in tres["detected"]]
                                t_rows = []
                                for r_t in tres["rows"]:
                                    row_d = {
                                        "選択": (r_t["ok_cnt"] == r_t["req_cnt"] and r_t["req_cnt"] > 0),
                                        "数": 1,
                                        "sku": r_t["sku"],
                                        "区分": r_t["spec_cat"],
                                        "商品名": r_t["name"],
                                        "適合": f"{r_t['ok_cnt']}/{r_t['req_cnt']}◎",
                                    }
                                    for rc in all_req_cols:
                                        row_d[rc] = r_t["cells"].get(rc, "—")
                                    t_rows.append(row_d)

                                tsig = hashlib.md5((t_txt + str(st.session_state["mock_cart_ver"])).encode("utf-8")).hexdigest()[:8]
                                with st.form(f"mock_tender_add_form_{tsig}", border=False):
                                    ed_t = st.data_editor(
                                        pd.DataFrame(t_rows),
                                        column_order=["選択", "数", "区分", "商品名", "適合"] + all_req_cols,
                                        disabled=["区分", "商品名", "適合"] + all_req_cols,
                                        column_config={
                                            "選択": st.column_config.CheckboxColumn("✓", width="small"),
                                            "数": st.column_config.NumberColumn("数", min_value=1, max_value=50, step=1, width="small"),
                                            "商品名": st.column_config.TextColumn("候補商品", width="medium"),
                                        },
                                        hide_index=True,
                                        use_container_width=True,
                                        key=f"mock_tender_ed_{tsig}",
                                    )
                                    if st.form_submit_button("適合品をカートへ一括追加", icon=":material/add_shopping_cart:", type="primary", use_container_width=True):
                                        picks_t = [r for r in ed_t.to_dict("records") if r.get("選択")]
                                        if not picks_t:
                                            st.warning("追加したい候補にチェックを入れてください。")
                                        else:
                                            for r in picks_t:
                                                _add_sku_to_set(active_set, r["sku"], int(r.get("数") or 1))
                                            st.session_state["mock_cart_ver"] += 1
                                            st.session_state["mock_toast_msg"] = f"入札適合品 {len(picks_t)}品をカートへ追加しました"
                                            st.rerun(scope="fragment")

                            # 非対応・条件付時の「代替品番 1行ガイド」自動表示
                            if tres.get("alt_suggestions"):
                                st.info("💡 **代替提案ガイド（非対応・条件付の切り返し）**\n" + "\n".join(tres["alt_suggestions"]))

                            # ？未確認がある場合のみ「担当者への確認メッセージ」を自動生成
                            if tres["unknown_items"]:
                                st.warning(f"「？未確認」が {len(tres['unknown_items'])}件 あります（既知の項目は自動除外済）")
                                st.caption("担当者への確認メッセージ（右上のコピーボタンで1クリックコピー）")
                                st.code(tres["ask_msg"], language="text")
                                if st.button("分かった結果を「仕様・試験DB」へ登録する →", icon=":material/verified:", use_container_width=True, key="mock_tender_goto_db"):
                                    st.session_state["_mock_pending_ws"] = "spec_db"
                                    st.rerun()
                            else:
                                st.success("検出した要件はすべて確認済みです（？未確認なし）")

        # ==================== 右ペイン：作成中のセット（カート＆採算） ====================
        with right_pane:
            with st.container(border=True):
                # 案切替ピル ＋ 「＋ 新規案(3択)」 popover ＋ 価格・包材・送料 popover
                rp_t1, rp_t_add, rp_t2 = st.columns([2.05, 0.72, 1.1], vertical_alignment="center")
                with rp_t1:
                    set_ids = [s["id"] for s in st.session_state["mock_sets"]]
                    sel_sid = st.segmented_control(
                        "案切替",
                        set_ids,
                        default=active_set["id"],
                        format_func=lambda sid: (
                            ("★ " if next((s.get("is_recommended") for s in st.session_state["mock_sets"] if s["id"] == sid), False) else "")
                            + next((s["name"].split("：")[0] for s in st.session_state["mock_sets"] if s["id"] == sid), sid)
                        ),
                        label_visibility="collapsed",
                        key="mock_in_plan_seg",
                    )
                    if sel_sid is None:
                        _sync_active_set(active_set["id"])
                        st.rerun(scope="fragment")
                    elif sel_sid != active_set["id"]:
                        _sync_active_set(sel_sid)
                        st.rerun(scope="fragment")
                with rp_t_add:
                    with st.popover("新規案", icon=":material/add:", use_container_width=True):
                        st.markdown("**① 提案先の会社を選択（ランク・商品特値）**")
                        c_ids_add = [c["id"] for c in DUMMY_COMPANIES]
                        c_idx_add = c_ids_add.index(cur_comp["id"]) if cur_comp["id"] in c_ids_add else 0
                        chosen_cid_add = st.selectbox(
                            "提案先会社",
                            c_ids_add,
                            index=c_idx_add,
                            format_func=lambda cid: f"{COMPANY_MAP[cid]['name']}【{COMPANY_MAP[cid]['rank']}】",
                            label_visibility="collapsed",
                            key=f"m_add_cid_{active_set['id']}",
                        )
                        chosen_comp_add = COMPANY_MAP[chosen_cid_add]
                        st.caption(f"適用：{chosen_comp_add['rank_code']}・個別特値 {len(chosen_comp_add.get('special_prices', {}))}品（ダッシュボード登録準拠）")
                        comp_switched_add = (chosen_cid_add != cur_comp["id"])

                        def _apply_chosen_comp_if_changed():
                            if comp_switched_add:
                                st.session_state["mock_company_id"] = chosen_cid_add
                                st.session_state["_mock_pending_company_id"] = chosen_cid_add
                                st.session_state["mock_proposal_name"] = f"{chosen_comp_add['name'][:12]} 防災セットご提案"

                        st.markdown("**② 作り方をえらぶ（3つの方法）**")
                        if st.button("白紙から新しい案を作る", icon=":material/note_add:", type="primary", use_container_width=True, key=f"m_add_blank_{active_set['id']}"):
                            _apply_chosen_comp_if_changed()
                            _add_blank_set_plan()
                            st.session_state["mock_toast_msg"] = f"{chosen_comp_add['name']}（{chosen_comp_add['rank_code']}）向けに白紙の新規案を作成しました"
                            st.rerun() if comp_switched_add else st.rerun(scope="fragment")
                        if st.button("今の案を複製して別案を作る", icon=":material/content_copy:", use_container_width=True, key=f"m_dup_{active_set['id']}"):
                            _apply_chosen_comp_if_changed()
                            _dup_set(active_set)
                            st.session_state["mock_toast_msg"] = f"{chosen_comp_add['name']}（{chosen_comp_add['rank_code']}）向けに現在の案を複製しました"
                            st.rerun() if comp_switched_add else st.rerun(scope="fragment")
                        st.markdown("---")
                        st.caption("社内定番テンプレから追加（元の定番は壊れません）")
                        tpls = st.session_state["mock_set_templates"]
                        pick_tpl_idx = st.selectbox(
                            "定番テンプレ",
                            list(range(len(tpls))),
                            format_func=lambda i: tpls[i]["name"],
                            label_visibility="collapsed",
                            key=f"m_tpl_pick_{active_set['id']}",
                        )
                        if st.button("この定番テンプレから案を追加", icon=":material/library_add:", use_container_width=True, key=f"m_tpl_add_{active_set['id']}"):
                            _apply_chosen_comp_if_changed()
                            _add_template_set_plan(tpls[pick_tpl_idx])
                            st.session_state["mock_toast_msg"] = f"{chosen_comp_add['name']}向けに定番「{tpls[pick_tpl_idx]['name']}」から新案を追加しました"
                            st.rerun() if comp_switched_add else st.rerun(scope="fragment")
                with rp_t2:
                    with st.popover("価格・包材・送料", icon=":material/tune:", use_container_width=True):
                        st.markdown("**価格・諸掛・案の詳細設定**")
                        pop_changed = False
                        new_nm = st.text_input("案名", value=active_set["name"], key=f"m_nm_{active_set['id']}")
                        if new_nm.strip() and new_nm.strip() != active_set["name"]:
                            active_set["name"] = new_nm.strip()
                            pop_changed = True

                        pm_c = st.radio(
                            "販売金額の決め方",
                            ["company_stack", "fixed_budget"],
                            index=0 if active_set.get("price_mode", "company_stack") == "company_stack" else 1,
                            format_func=lambda v: "会社単価から自動算出" if v == "company_stack" else "先方予算に固定",
                            horizontal=True,
                            key=f"m_pm_{active_set['id']}",
                        )
                        if pm_c != active_set.get("price_mode"):
                            active_set["price_mode"] = pm_c
                            pop_changed = True

                        if pm_c == "company_stack":
                            oh_m = st.toggle(
                                "諸掛（包材・工賃・送料）にも目標粗利率を乗せる",
                                value=bool(active_set.get("overhead_markup", False)),
                                key=f"m_oh_{active_set['id']}",
                            )
                            if oh_m != bool(active_set.get("overhead_markup", False)):
                                active_set["overhead_markup"] = oh_m
                                pop_changed = True

                        st.caption("包材プリセット（ワンクリック切替）")
                        pk_c = st.columns(2)
                        for pi, (pkn, pkcost) in enumerate(PACKAGING_PRESETS):
                            with pk_c[pi % 2]:
                                st.button(
                                    f"{pkn[:9]} (¥{pkcost})",
                                    key=f"m_pkbtn_{active_set['id']}_{pi}",
                                    on_click=_apply_pack_cb,
                                    args=(active_set["id"], pkn, pkcost),
                                    use_container_width=True,
                                )

                        # 送料込チェックを送料入力より上に置き、disabled 状態の1回遅れを防止
                        sc1, sc2 = st.columns(2)
                        with sc1:
                            new_si = bool(st.checkbox("送料込で提案", value=bool(active_set.get("shipping_included", True)), key=f"m_si_{active_set['id']}"))
                            if new_si != bool(active_set.get("shipping_included", True)):
                                active_set["shipping_included"] = new_si
                                pop_changed = True
                        with sc2:
                            new_tm = int(st.number_input("目標粗利(%)", 5, 70, int(st.session_state["mock_target_mgn"]), 5, key="m_tmgn_in"))
                            if new_tm != int(st.session_state["mock_target_mgn"]):
                                st.session_state["mock_target_mgn"] = new_tm
                                pop_changed = True

                        pc1, pc2, pc3 = st.columns(3)
                        with pc1:
                            new_pk = int(st.number_input("包材代", 0, 5000, int(active_set["pack_cost"]), 10, key=f"m_pack_{active_set['id']}"))
                            if new_pk != int(active_set["pack_cost"]):
                                active_set["pack_cost"] = new_pk
                                pop_changed = True
                        with pc2:
                            new_lb = int(st.number_input("組込工賃", 0, 3000, int(active_set["labor_cost"]), 10, key=f"m_labor_{active_set['id']}"))
                            if new_lb != int(active_set["labor_cost"]):
                                active_set["labor_cost"] = new_lb
                                pop_changed = True
                        with pc3:
                            new_sh = int(st.number_input("送料" if new_si else "送料(除外)", 0, 3000, int(active_set["ship_cost"]), 50, disabled=not new_si, key=f"m_ship_{active_set['id']}"))
                            if new_sh != int(active_set["ship_cost"]):
                                active_set["ship_cost"] = new_sh
                                pop_changed = True

                        if pop_changed:
                            st.rerun(scope="fragment")

                        if len(st.session_state["mock_sets"]) > 1:
                            st.markdown("---")
                            if st.button("この案を削除", icon=":material/delete:", use_container_width=True, key=f"m_del_{active_set['id']}"):
                                st.session_state["mock_sets"] = [s for s in st.session_state["mock_sets"] if s["id"] != active_set["id"]]
                                _sync_active_set(st.session_state["mock_sets"][0]["id"])
                                st.rerun(scope="fragment")

                # よく触る2項目だけスリム1行表示 ＋ 現在の諸掛要約チップ
                q1, q2, q3 = st.columns([1.0, 1.0, 1.8], vertical_alignment="center")
                with q1:
                    if active_set.get("price_mode", "company_stack") == "company_stack":
                        new_adj = int(st.number_input("値引/調整(円)", -20000, 20000, int(active_set.get("price_adjust", 0)), 50, key=f"m_adj_{active_set['id']}"))
                        if new_adj != int(active_set.get("price_adjust", 0)):
                            active_set["price_adjust"] = new_adj
                            st.rerun(scope="fragment")
                    else:
                        new_bp = int(st.number_input("固定予算(円)", 500, 50000, max(500, int(active_set.get("price", 4000))), 100, key=f"m_bp_{active_set['id']}"))
                        if new_bp != int(active_set.get("price", 4000)):
                            active_set["price"] = new_bp
                            st.rerun(scope="fragment")
                with q2:
                    new_oq = int(st.number_input("希望セット数", 1, 100000, int(st.session_state["mock_order_qty"]), 10, key="m_oq_in"))
                    if new_oq != int(st.session_state["mock_order_qty"]):
                        st.session_state["mock_order_qty"] = new_oq
                        st.rerun(scope="fragment")
                with q3:
                    st.markdown(
                        f'<div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; padding:7px 10px; margin-top:14px; font-size:11.5px; color:#475569;">'
                        f'<b>{_html.escape(active_set["pack_name"])}</b>(¥{m["pack_cost"]}) ・ 工賃¥{m["labor_cost"]} ・ '
                        f'{"送料¥" + str(m["ship_cost"]) if m["shipping_included"] else "送料別"}'
                        f'</div>',
                        unsafe_allow_html=True,
                    )

                # ★ 右ペインのカート本体（st.data_editor：数量0で自動削除・即時部分リラン！）
                st.caption(f"セット構成：全 {m['item_kinds']}種（{m['total_pcs']}点）｜ 「数量」を直接編集・0にすると自動削除されます")
                if not m["items_detail"]:
                    st.info("カートが空です。左の棚からチェックして「まとめて追加」してください。")
                else:
                    cart_rows = [
                        {
                            "sku": it["sku"],
                            "区分": it["cat_label"].split(" ")[0],
                            "商品名": it["name"],
                            "数量": int(it["qty"]),
                            "登録単価": int(it["unit_sell"]),
                            "価格区分": "★特値" if it["price_basis"] == "特値" else it["price_basis"],
                            "売価計": int(it["sub_sell"]),
                            "粗利": int(it["sub_profit"]),
                            "在庫": "別途" if it.get("stock") is None else f"{it['stock']:,}",
                        }
                        for it in m["items_detail"]
                    ]
                    ed_cart = st.data_editor(
                        pd.DataFrame(cart_rows),
                        column_order=["区分", "商品名", "数量", "登録単価", "価格区分", "売価計", "粗利", "在庫"],
                        disabled=["区分", "商品名", "登録単価", "価格区分", "売価計", "粗利", "在庫"],
                        column_config={
                            "区分": st.column_config.TextColumn("", width="small"),
                            "商品名": st.column_config.TextColumn("商品名", width="large"),
                            "数量": st.column_config.NumberColumn("数量", min_value=0, max_value=99, step=1, width="small", help="0にするとセットから自動削除されます"),
                            "登録単価": st.column_config.NumberColumn("登録単価", format="¥%d", width="small"),
                            "価格区分": st.column_config.TextColumn("区分", width="small"),
                            "売価計": st.column_config.NumberColumn("売価計", format="¥%d", width="small"),
                            "粗利": st.column_config.NumberColumn("粗利", format="¥%d", width="small"),
                            "在庫": st.column_config.TextColumn("在庫", width="small"),
                        },
                        hide_index=True,
                        use_container_width=True,
                        height=330,
                        key=f"mock_cart_ed_{active_set['id']}_{st.session_state['mock_cart_ver']}",
                    )
                    cart_changed = False
                    new_items = []
                    for rec in ed_cart.to_dict("records"):
                        nq = max(0, int(rec.get("数量") or 0))
                        sk = rec["sku"]
                        old_q = next((int(x["qty"]) for x in active_set["items"] if x["sku"] == sk), 0)
                        if nq != old_q:
                            cart_changed = True
                        if nq > 0:
                            new_items.append({"sku": sk, "qty": nq})
                    if cart_changed:
                        active_set["items"] = new_items
                        st.session_state["mock_cart_ver"] += 1
                        st.rerun(scope="fragment")

                # ★ カート直下：丁寧な提案仕上げ 1行バー（★イチオシ案排他トグル ＋ お客様向けひとこと提案コメント）
                fin1, fin2 = st.columns([0.85, 2.35], vertical_alignment="center")
                with fin1:
                    cur_rec = bool(active_set.get("is_recommended", False))
                    new_rec = st.toggle("★ イチオシ案", value=cur_rec, key=f"m_rec_{active_set['id']}", help="1案件につき1案だけ自動で光り、お客様画面・比較表・Excel・メールに反映されます")
                    if new_rec != cur_rec:
                        _set_recommended_exclusive(st.session_state["mock_sets"], active_set["id"], new_rec)
                        st.rerun(scope="fragment")
                with fin2:
                    new_memo = st.text_input(
                        "お客様向けひとこと提案コメント",
                        value=str(active_set.get("memo", "")),
                        placeholder="お客様向けひとこと（例：デスクの引き出しに収まる定番構成。初回導入におすすめです）",
                        label_visibility="collapsed",
                        key=f"m_memo_{active_set['id']}",
                    )
                    if new_memo != str(active_set.get("memo", "")):
                        active_set["memo"] = new_memo

                # ★ 視線の終着点：1本レール遷移バー（案件を保存 → 提案プレビューを確認 → ＋ 補助メニュー ⋯）
                dirty_set = _is_proposal_dirty()
                ft1, ft2, ft3 = st.columns([1.05, 1.4, 0.36], vertical_alignment="center")
                with ft1:
                    if st.button(
                        "案件を保存" if dirty_set else "保存済み ✓",
                        icon=":material/save:",
                        type="primary" if dirty_set else "secondary",
                        use_container_width=True,
                        key="m_bottom_save_prop",
                    ):
                        rec_sv = _save_active_proposal()
                        st.session_state["mock_toast_msg"] = f"案件「{rec_sv['name']}」（全{rec_sv['plan_count']}案）を保存しました"
                        st.rerun()
                with ft2:
                    if st.button(
                        "提案プレビューを確認 →",
                        icon=":material/slideshow:",
                        type="primary",
                        use_container_width=True,
                        key="m_goto_preview_btn",
                        help="1クリックでお客様ご提案画面へ移動し、そのまま見比べ・Excel出力・メール作成ができます（未保存でも最新内容で表示）",
                    ):
                        st.session_state["_mock_pending_internal"] = False
                        st.rerun()
                with ft3:
                    with st.popover("⋯", use_container_width=True):
                        if st.button("価格の安い順（松竹梅）に並べ替え", icon=":material/sort:", use_container_width=True, key="m_sort_sets_btn"):
                            st.session_state["mock_sets"].sort(
                                key=lambda s: calc_set_metrics(s, cur_comp, cmap, target_margin=t_mgn, order_qty=o_qty)["price"]
                            )
                            st.session_state["mock_toast_msg"] = "価格の安い順（松竹梅）に整列しました"
                            st.rerun(scope="fragment")
                        if st.button("この1案を社内定番テンプレへ登録", icon=":material/bookmark_add:", use_container_width=True, key=f"m_prom_tpl_{active_set['id']}"):
                            tpl_cp = json.loads(json.dumps(active_set, ensure_ascii=False))
                            tpl_cp["id"] = f"TPL-{len(st.session_state['mock_set_templates']) + 1}"
                            tpl_cp["is_recommended"] = False
                            st.session_state["mock_set_templates"].append(tpl_cp)
                            _persist_templates()
                            st.session_state["mock_toast_msg"] = f"「{active_set['name']}」を社内定番テンプレへ登録しました"
                            st.rerun(scope="fragment")
                        st.markdown("---")
                        as_nm = st.text_input("別名で案件を保存", value=f"{st.session_state['mock_proposal_name']}（改訂版）", key="m_save_as_nm")
                        if st.button("別名保存を実行", icon=":material/save_as:", use_container_width=True, key="m_save_as_btn"):
                            rec_as = _save_active_proposal(as_new_name=as_nm)
                            st.session_state["mock_toast_msg"] = f"別名案件「{rec_as['name']}」として保存しました"
                            st.rerun()
                        st.markdown("---")
                        st.caption("見積用1行コピー")
                        comp_txt = f"【{cur_comp['name']}】 " if cur_comp["id"] != "STD" else ""
                        est_line = f"{comp_txt}{active_set['name']}（全{m['item_kinds']}種・{active_set['pack_name']}） {m['order_qty']}セット @¥{m['price']:,}（{ship_tag}）"
                        st.code(est_line, language="text")


    # ==========================================================
    # 7. 部材見積（BOM組み合わせ）コックピット（同じ白いKPIバー＋左右2ペイン！）
    # ==========================================================
    @st.fragment
    def render_bom_cockpit_fragment():
        pend_bid = st.session_state.pop("_mock_pending_bom_id", None)
        if pend_bid is not None:
            st.session_state["mock_bom_active_id"] = pend_bid
            st.session_state["mock_bom_in_seg"] = pend_bid
            st.session_state["mock_bom_pub_seg"] = pend_bid

        is_in = bool(st.session_state["mock_internal_mode"])
        cur_comp = COMPANY_MAP.get(st.session_state["mock_company_id"], DUMMY_COMPANIES[0])
        parts_list = st.session_state["mock_parts"]
        pmap = _get_parts_map()
        plan = _get_active_bom()

        if st.session_state.get("mock_toast_msg"):
            st.toast(st.session_state["mock_toast_msg"], icon=":material/check_circle:")
            st.session_state["mock_toast_msg"] = ""

        # ------------------------------------------------------
        # A. 部材見積：お客様ご提案モード（仕入単価・原価・工賃・物流費完全カット）
        # ------------------------------------------------------
        if not is_in:
            pids = [p["id"] for p in st.session_state["mock_bom_plans"]]
            sel_pid = st.segmented_control(
                "ご提案仕様",
                pids,
                default=plan["id"],
                format_func=lambda pid: next((p["name"] for p in st.session_state["mock_bom_plans"] if p["id"] == pid), pid),
                label_visibility="collapsed",
                key="mock_bom_pub_seg",
            )
            if sel_pid is None:
                _sync_active_bom(plan["id"])
                st.rerun(scope="fragment")
            elif sel_pid != plan["id"]:
                _sync_active_bom(sel_pid)
                st.rerun(scope="fragment")

            plan = _get_active_bom()
            bm = calc_bom_metrics(plan, pmap)
            comp_hdr = (
                f'<div style="font-size:12px; font-weight:700; color:#0f766e; margin-bottom:2px;">{_html.escape(cur_comp["name"])} 様 オリジナルOEM仕様ご提案（{_html.escape(st.session_state["mock_proposal_name"])}）</div>'
                if cur_comp["id"] != "STD" else f'<div style="font-size:12px; font-weight:700; color:#0f766e; margin-bottom:2px;">{_html.escape(st.session_state["mock_proposal_name"])}</div>'
            )
            rec_b_top = (
                '<div style="background:#0f766e; color:#ffffff; font-size:11.5px; font-weight:800; padding:4px 14px; '
                'margin:-18px -22px 12px -22px; border-radius:11px 11px 0 0; letter-spacing:0.04em;">★ おすすめプラン</div>'
                if plan.get("is_recommended") else ""
            )
            bm_memo_box = (
                f'<div style="background:#f0fdfa; border-left:3px solid #0f766e; padding:6px 10px; border-radius:6px; font-size:12.5px; color:#0f766e; font-weight:600; margin-top:8px;">{_html.escape(plan.get("memo", ""))}</div>'
                if str(plan.get("memo", "")).strip() else ""
            )
            st.markdown(
                f'<div class="saas-card" style="padding:18px 22px; margin:8px 0 14px 0; border-left:4px solid #0f766e;">'
                f'{rec_b_top}'
                f'<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:flex-start; gap:12px;">'
                f'<div>'
                f'{comp_hdr}'
                f'<div style="font-size:21px; font-weight:900; color:#0f172a;">{_html.escape(plan["name"])}</div>'
                f'<div style="margin-top:8px; font-size:12.5px; color:#475569;">回数仕様：<b>{bm["use_count"]}回分</b> ｜ 想定製造ロット：<b>{bm["lot_qty"]:,}個</b></div>'
                f'{bm_memo_box}'
                f'</div>'
                f'<div style="text-align:right; background:#f0fdfa; border:1px solid #99f6e4; border-radius:12px; padding:10px 18px; font-variant-numeric:tabular-nums;">'
                f'<div style="font-size:11px; font-weight:700; color:#0f766e;">ご提供下代（1個・税別）</div>'
                f'<div style="font-size:28px; font-weight:900; color:#0f766e; line-height:1.2;">¥{bm["sell_price"]:,}</div>'
                f'<div style="font-size:11.5px; color:#115e59; margin-top:2px;">1回あたり 約¥{bm["sell_per_use"]:,.1f} ／ {bm["lot_qty"]:,}個計 ¥{bm["lot_sales_total"]:,}</div>'
                f'</div></div></div>',
                unsafe_allow_html=True,
            )

            pub_parts = [x for x in bm["parts_detail"] if x["cat"] not in ("labor", "logistics")]
            if pub_parts:
                st.dataframe(
                    pd.DataFrame([
                        {"No.": i, "区分": pt["cat_label"], "採用仕様": pt["name"], "入数": f"{pt['qty']:,}{pt['unit']}", "特徴・仕様": pt["spec"]}
                        for i, pt in enumerate(pub_parts, 1)
                    ]),
                    use_container_width=True,
                    hide_index=True,
                )
            else:
                st.info("まだ部材が入っていません。「編集へ戻る」から部材を追加してください。")

            all_bom_m = [(po, calc_bom_metrics(po, pmap)) for po in st.session_state["mock_bom_plans"]]
            n_boms = len(all_bom_m)
            b0, b1, b2, b3 = st.columns([0.95, 1.05, 1.35, 1.15])
            with b0:
                if st.button("編集へ戻る", icon=":material/edit:", use_container_width=True, key="bom_pub_back_btn"):
                    st.session_state["_mock_pending_internal"] = True
                    st.rerun()
            with b1:
                if st.button(f"{n_boms}案を見比べる", icon=":material/compare_arrows:", use_container_width=True, key="bom_pub_cmp_btn", disabled=(n_boms < 2)):
                    open_bom_compare_modal()
            with b2:
                if n_boms >= 2:
                    st.download_button(
                        f"全{n_boms}案まとめ仕様Excel",
                        icon=":material/download:",
                        data=build_multi_bom_excel_bytes(all_bom_m, cur_comp),
                        file_name=f"OEM部材仕様書_{st.session_state['mock_proposal_name']}_{n_boms}案_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )
                else:
                    st.download_button(
                        "仕様提案書Excelを保存",
                        icon=":material/download:",
                        data=build_bom_excel_bytes(plan, bm, cur_comp),
                        file_name=f"OEM部材仕様書_{plan['name']}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                    )
            with b3:
                with st.popover("フォローメール", icon=":material/mail:", use_container_width=True):
                    tp = st.radio("トーン", ["formal", "followup"], format_func=lambda v: "丁寧な初回提案" if v == "formal" else "商談お礼・確認", horizontal=True, key="bom_pub_mtone")
                    sb, bb = build_bom_followup_email(all_bom_m if n_boms >= 2 else [(plan, bm)], cur_comp, tone=tp)
                    st.caption("① 件名（1クリックコピー）")
                    st.code(sb, language="text")
                    st.caption("② 本文（1クリックコピー）")
                    st.code(bb, language="text")
            return

        # ------------------------------------------------------
        # B. 部材見積：社内編集モード（1枚の白いKPIバー ＋ 左右2ペイン）
        # ------------------------------------------------------
        _render_locked_proposal_banner("bom_in")
        bm = calc_bom_metrics(plan, pmap)
        mgn_ok = bm["margin_pct"] >= bm["target_margin"]
        mgn_col = "#15803d" if mgn_ok else "#dc2626"
        prog_pct = min(100, max(0, int(round((bm["margin_pct"] / max(bm["target_margin"], 1)) * 100))))

        st.markdown(
            f'<div class="kpi-strip">'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">1個 部材総原価（{bm["use_count"]}回分）</div>'
            f'<div class="kpi-val">¥{bm["unit_cost_total"]:,.1f}</div>'
            f'<div class="kpi-sub">1回あたり原価 ¥{bm["cost_per_use"]:,.1f}</div>'
            f'</div>'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">1個 想定下代（税別）</div>'
            f'<div class="kpi-val">¥{bm["sell_price"]:,}</div>'
            f'<div class="kpi-sub">1回売価 ¥{bm["sell_per_use"]:,.1f}（推奨 ¥{bm["recommended_sell_price"]:,}）</div>'
            f'</div>'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">1個 粗利 ／ 粗利率（目標 {bm["target_margin"]}%）</div>'
            f'<div class="kpi-val" style="color:{mgn_col};">¥{bm["profit_int"]:,} <span style="font-size:15px;">({bm["margin_pct"]:.1f}%)</span></div>'
            f'<div style="height:4px; background:#e2e8f0; border-radius:999px; overflow:hidden; margin:5px 0 3px 0;">'
            f'<div style="width:{prog_pct}%; height:100%; background:{mgn_col}; border-radius:999px;"></div></div>'
            f'<div class="kpi-sub" style="color:{mgn_col}; font-weight:600;">{"目標粗利クリア" if mgn_ok else "目標未達（部材差し替えor値上げ）"}</div>'
            f'</div>'
            f'<div class="kpi-cell">'
            f'<div class="kpi-lbl">製造ロット {bm["lot_qty"]:,}個 合計採算</div>'
            f'<div class="kpi-val" style="font-size:17px;">売上 ¥{bm["lot_sales_total"]:,} <span style="font-size:12px; color:#64748b;">/ 粗利 ¥{bm["lot_profit_total"]:,}</span></div>'
            f'<div class="kpi-sub">ロット原価合計 ¥{bm["lot_cost_total"]:,}</div>'
            f'</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        if st.session_state.get("mock_mob_preview"):
            right_p = st.container()
            left_p = st.container()
        else:
            left_p, right_p = st.columns([0.45, 0.55], gap="medium")

        # ==================== 左ペイン：回数切替・A/B差し替え・部材追加 ====================
        with left_p:
            with st.container(border=True):
                lh1, lh2 = st.columns([1.8, 1.0], vertical_alignment="center")
                with lh1:
                    st.markdown('<div class="pane-title">回数連動 ＆ 部材A/B差し替え</div>', unsafe_allow_html=True)
                with lh2:
                    with st.popover("部材単価編集", icon=":material/edit_note:", use_container_width=True):
                        st.caption("仕入見積に合わせてダミー単価を直接書き換えできます")
                        ed_pm = st.data_editor(
                            pd.DataFrame(parts_list),
                            column_order=["cat", "name", "unit_cost", "scale_mode"],
                            disabled=["cat", "scale_mode"],
                            column_config={
                                "cat": st.column_config.TextColumn("区分", width="small"),
                                "name": st.column_config.TextColumn("部材名", width="large"),
                                "unit_cost": st.column_config.NumberColumn("単価", min_value=0.0, max_value=10000.0, step=0.5, format="¥%.1f"),
                                "scale_mode": st.column_config.TextColumn("連動", width="small"),
                            },
                            hide_index=True,
                            use_container_width=True,
                            key="mock_bom_pm_editor",
                        )
                        if st.button("単価変更を反映", icon=":material/check:", type="primary", use_container_width=True, key="mock_bom_pm_apply"):
                            for idx_r, rr in enumerate(ed_pm.to_dict("records")):
                                if idx_r < len(st.session_state["mock_parts"]):
                                    st.session_state["mock_parts"][idx_r]["name"] = str(rr["name"])
                                    st.session_state["mock_parts"][idx_r]["unit_cost"] = float(rr["unit_cost"] or 0.0)
                            st.session_state["mock_bom_ver"] += 1
                            st.session_state["mock_toast_msg"] = "部材単価を更新しました"
                            st.rerun(scope="fragment")

                # ワンクリック回数切替
                u_cols = st.columns(4)
                for ui, uval in enumerate((10, 30, 50, 100)):
                    with u_cols[ui]:
                        if st.button(
                            f"{uval}回分",
                            key=f"bom_u_{plan['id']}_{uval}",
                            type="primary" if int(plan["use_count"]) == uval else "secondary",
                            use_container_width=True,
                        ):
                            plan["use_count"] = uval
                            st.session_state["mock_bom_ver"] += 1
                            st.rerun(scope="fragment")

                # A/Bワンクリック差し替え（1個原価差額プレビュー付き！）
                st.caption("主要部材のグレード差し替え（1個あたりの原価差額を即表示）")
                swap_rendered = False
                for pt in bm["parts_detail"]:
                    cands = [p for p in parts_list if p["cat"] == pt["cat"]]
                    if len(cands) < 2:
                        continue
                    swap_rendered = True
                    cand_ids = [p["id"] for p in cands]
                    c_idx = cand_ids.index(pt["part_id"]) if pt["part_id"] in cand_ids else 0

                    def _fmt_sw(cid, _li=pt["line_idx"], _cur=pt["part_id"]):
                        cp = pmap[cid]
                        if cid == _cur:
                            return f"{cp['name']} (¥{cp['unit_cost']:g})"
                        d = simulate_bom_swap_delta(plan, pmap, _li, cid)
                        return f"{cp['name']} ({'+' if d > 0 else ''}¥{d:,.0f}/個)"

                    new_pid = st.selectbox(
                        pt["cat_label"],
                        cand_ids,
                        index=c_idx,
                        format_func=_fmt_sw,
                        key=f"bom_sw_{plan['id']}_{pt['line_idx']}_{pt['part_id']}_{plan['use_count']}_{st.session_state['mock_bom_ver']}",
                    )
                    if new_pid != pt["part_id"]:
                        plan["lines"][pt["line_idx"]]["part_id"] = new_pid
                        plan["lines"][pt["line_idx"]]["qty_override"] = None
                        st.session_state["mock_bom_ver"] += 1
                        st.rerun(scope="fragment")
                if not swap_rendered:
                    st.caption("（現在入っている部材に代替候補はありません）")

                # その他の部材を st.form チェック表でまとめて追加（リランゼロ！）
                with st.expander("部材を追加（チェックして一括追加）", icon=":material/add:", expanded=False):
                    cur_pids = {ln["part_id"] for ln in plan["lines"]}
                    add_rows = [
                        {
                            "選択": False,
                            "pid": p["id"],
                            "区分": PART_CAT_META.get(p["cat"], "他"),
                            "部材名": p["name"] + (" [採用中]" if p["id"] in cur_pids else ""),
                            "単価": p["unit_cost"],
                            "連動": SCALE_LABELS.get(p["scale_mode"], "固定"),
                        }
                        for p in parts_list
                    ]
                    with st.form(f"bom_add_form_{st.session_state['mock_bom_picker_ver']}_{plan['id']}", border=False):
                        ed_add = st.data_editor(
                            pd.DataFrame(add_rows),
                            column_order=["選択", "区分", "部材名", "単価", "連動"],
                            disabled=["区分", "部材名", "単価", "連動"],
                            column_config={
                                "選択": st.column_config.CheckboxColumn("✓", width="small"),
                                "区分": st.column_config.TextColumn("区分", width="small"),
                                "部材名": st.column_config.TextColumn("部材名", width="large"),
                                "単価": st.column_config.NumberColumn("単価", format="¥%.1f", width="small"),
                                "連動": st.column_config.TextColumn("連動", width="small"),
                            },
                            hide_index=True,
                            use_container_width=True,
                            height=240,
                            key=f"bom_add_ed_{st.session_state['mock_bom_picker_ver']}_{plan['id']}",
                        )
                        if st.form_submit_button("チェックした部材を一括追加", icon=":material/add:", type="primary", use_container_width=True):
                            sel_recs = [r for r in ed_add.to_dict("records") if r.get("選択")]
                            if sel_recs:
                                for r in sel_recs:
                                    plan["lines"].append({"part_id": r["pid"], "qty_override": None})
                                st.session_state["mock_bom_picker_ver"] += 1
                                st.session_state["mock_bom_ver"] += 1
                                st.session_state["mock_toast_msg"] = f"{len(sel_recs)}件の部材を追加しました"
                                st.rerun(scope="fragment")

        # ==================== 右ペイン：作成中の部材見積カート ====================
        with right_p:
            with st.container(border=True):
                rt1, rt_add, rt2 = st.columns([2.05, 0.72, 1.1], vertical_alignment="center")
                with rt1:
                    pids = [p["id"] for p in st.session_state["mock_bom_plans"]]
                    sel_pid = st.segmented_control(
                        "部材案",
                        pids,
                        default=plan["id"],
                        format_func=lambda pid: (
                            ("★ " if next((p.get("is_recommended") for p in st.session_state["mock_bom_plans"] if p["id"] == pid), False) else "")
                            + next((p["name"].split("：")[0] for p in st.session_state["mock_bom_plans"] if p["id"] == pid), pid)
                        ),
                        label_visibility="collapsed",
                        key="mock_bom_in_seg",
                    )
                    if sel_pid is None:
                        _sync_active_bom(plan["id"])
                        st.rerun(scope="fragment")
                    elif sel_pid != plan["id"]:
                        _sync_active_bom(sel_pid)
                        st.rerun(scope="fragment")
                with rt_add:
                    with st.popover("新規案", icon=":material/add:", use_container_width=True):
                        st.markdown("**① 提案先の会社を選択**")
                        bc_ids_add = [c["id"] for c in DUMMY_COMPANIES]
                        bc_idx_add = bc_ids_add.index(cur_comp["id"]) if cur_comp["id"] in bc_ids_add else 0
                        b_chosen_cid = st.selectbox(
                            "提案先会社",
                            bc_ids_add,
                            index=bc_idx_add,
                            format_func=lambda cid: f"{COMPANY_MAP[cid]['name']}【{COMPANY_MAP[cid]['rank']}】",
                            label_visibility="collapsed",
                            key=f"bom_add_cid_{plan['id']}",
                        )
                        b_chosen_comp = COMPANY_MAP[b_chosen_cid]
                        b_comp_sw = (b_chosen_cid != cur_comp["id"])

                        def _apply_bom_chosen_comp():
                            if b_comp_sw:
                                st.session_state["mock_company_id"] = b_chosen_cid
                                st.session_state["_mock_pending_company_id"] = b_chosen_cid
                                st.session_state["mock_proposal_name"] = f"{b_chosen_comp['name'][:12]} OEM部材ご提案"

                        st.markdown("**② 作り方をえらぶ（3つの方法）**")
                        if st.button("白紙から新しい案を作る", icon=":material/note_add:", type="primary", use_container_width=True, key=f"bom_add_blank_{plan['id']}"):
                            _apply_bom_chosen_comp()
                            _add_blank_bom_plan()
                            st.session_state["mock_toast_msg"] = f"{b_chosen_comp['name']}向けに白紙の新規部材案を作成しました"
                            st.rerun() if b_comp_sw else st.rerun(scope="fragment")
                        if st.button("今の案を複製して別案を作る", icon=":material/content_copy:", use_container_width=True, key=f"bom_dup_{plan['id']}"):
                            _apply_bom_chosen_comp()
                            lbl = _next_plan_letter(st.session_state["mock_bom_plans"])
                            nid = f"BOM-CUSTOM-{datetime.now().strftime('%H%M%S')}-{len(st.session_state['mock_bom_plans']) + 1}"
                            st.session_state["mock_bom_plans"].append({
                                **plan,
                                "id": nid,
                                "name": f"{lbl}：{plan['name'].split('：')[-1][:14]}",
                                "is_recommended": False,
                                "lines": [dict(x) for x in plan["lines"]],
                            })
                            _sync_active_bom(nid)
                            st.session_state["mock_toast_msg"] = f"{b_chosen_comp['name']}向けに部材案を複製しました"
                            st.rerun() if b_comp_sw else st.rerun(scope="fragment")
                        st.markdown("---")
                        st.caption("社内定番テンプレから追加")
                        btpls = st.session_state["mock_bom_templates"]
                        pick_bt_idx = st.selectbox(
                            "定番部材テンプレ",
                            list(range(len(btpls))),
                            format_func=lambda i: btpls[i]["name"],
                            label_visibility="collapsed",
                            key=f"bom_tpl_pick_{plan['id']}",
                        )
                        if st.button("この定番テンプレから案を追加", icon=":material/library_add:", use_container_width=True, key=f"bom_tpl_add_{plan['id']}"):
                            _apply_bom_chosen_comp()
                            _add_template_bom_plan(btpls[pick_bt_idx])
                            st.session_state["mock_toast_msg"] = f"{b_chosen_comp['name']}向けに定番「{btpls[pick_bt_idx]['name']}」から新案を追加しました"
                            st.rerun() if b_comp_sw else st.rerun(scope="fragment")
                with rt2:
                    with st.popover("価格・ロット設定", icon=":material/tune:", use_container_width=True):
                        b_chg = False
                        bnm = st.text_input("案名", value=plan["name"], key=f"bom_nm_{plan['id']}")
                        if bnm.strip() and bnm.strip() != plan["name"]:
                            plan["name"] = bnm.strip()
                            b_chg = True
                        bpm = st.radio(
                            "下代の決め方",
                            ["margin_auto", "fixed"],
                            index=0 if plan.get("price_mode", "margin_auto") == "margin_auto" else 1,
                            format_func=lambda v: "目標粗利から自動逆算" if v == "margin_auto" else "希望下代を固定",
                            horizontal=True,
                            key=f"bom_pm_{plan['id']}",
                        )
                        if bpm != plan.get("price_mode"):
                            plan["price_mode"] = bpm
                            b_chg = True
                        new_u = int(st.number_input("回数(回分)", 1, 500, int(plan["use_count"]), 10, key=f"bom_u_in_{plan['id']}"))
                        if new_u != int(plan["use_count"]):
                            plan["use_count"] = new_u
                            b_chg = True
                        if b_chg:
                            st.session_state["mock_bom_ver"] += 1
                            st.rerun(scope="fragment")
                        if len(st.session_state["mock_bom_plans"]) > 1:
                            st.markdown("---")
                            if st.button("この案を削除", icon=":material/delete:", use_container_width=True, key=f"bom_del_p_{plan['id']}"):
                                st.session_state["mock_bom_plans"] = [p for p in st.session_state["mock_bom_plans"] if p["id"] != plan["id"]]
                                _sync_active_bom(st.session_state["mock_bom_plans"][0]["id"])
                                st.rerun(scope="fragment")

                # よく触る2項目（目標粗利 or 希望下代、ロット数）
                q1, q2, q3 = st.columns([1.0, 1.0, 1.5], vertical_alignment="center")
                with q1:
                    if plan.get("price_mode", "margin_auto") == "fixed":
                        nsp = int(st.number_input("希望下代(円)", 100, 50000, max(100, int(plan.get("sell_price", bm["sell_price"]))), 50, key=f"bom_sp_{plan['id']}"))
                        if nsp != int(plan.get("sell_price", 0)):
                            plan["sell_price"] = nsp
                            st.rerun(scope="fragment")
                    else:
                        ntm = int(st.number_input("目標粗利(%)", 5, 75, int(plan.get("target_margin", 35)), 5, key=f"bom_tm_{plan['id']}"))
                        if ntm != int(plan.get("target_margin", 35)):
                            plan["target_margin"] = ntm
                            st.rerun(scope="fragment")
                with q2:
                    nl = int(st.number_input("製造ロット(個)", 10, 100000, int(plan.get("lot_qty", 500)), 100, key=f"bom_lot_{plan['id']}"))
                    if nl != int(plan.get("lot_qty", 500)):
                        plan["lot_qty"] = nl
                        st.rerun(scope="fragment")
                with q3:
                    if st.button("セット組みへ投入", icon=":material/move_to_inbox:", type="primary", use_container_width=True, key=f"bom_to_set_{plan['id']}", help="この部材見積を自作商品として防災セット組みパズルへ1個追加して移動します"):
                        _register_bom_to_set_catalog(plan, bm, also_add_to_set=True)
                        st.session_state["_mock_pending_ws"] = "set"
                        st.session_state["mock_toast_msg"] = f"「{plan['name']}」を防災セットへ追加しました！"
                        st.rerun()

                # 採用部材カート表（数量直接編集・0で自動削除！）
                st.caption(f"採用部材：{len(bm['parts_detail'])}点｜数量を直接編集（0にすると自動削除されます）")
                if not bm["parts_detail"]:
                    st.info("部材が入っていません。左の「部材を追加」から選んでください。")
                else:
                    b_rows = [
                        {
                            "line_idx": pt["line_idx"],
                            "区分": pt["cat_label"],
                            "部材名": pt["name"],
                            "単価": float(pt["unit_cost"]),
                            "数量": int(pt["qty"]),
                            "小計": float(pt["sub_cost"]),
                            "連動": "手動" if pt["is_override"] else SCALE_LABELS.get(pt["scale_mode"], "固定"),
                        }
                        for pt in bm["parts_detail"]
                    ]
                    ed_bcart = st.data_editor(
                        pd.DataFrame(b_rows),
                        column_order=["区分", "部材名", "単価", "数量", "小計", "連動"],
                        disabled=["区分", "部材名", "単価", "小計", "連動"],
                        column_config={
                            "区分": st.column_config.TextColumn("区分", width="small"),
                            "部材名": st.column_config.TextColumn("部材名", width="large"),
                            "単価": st.column_config.NumberColumn("単価", format="¥%.1f", width="small"),
                            "数量": st.column_config.NumberColumn("数量", min_value=0, max_value=1000, step=1, width="small"),
                            "小計": st.column_config.NumberColumn("小計", format="¥%.1f", width="small"),
                            "連動": st.column_config.TextColumn("連動", width="small"),
                        },
                        hide_index=True,
                        use_container_width=True,
                        height=330,
                        key=f"mock_bom_cart_{plan['id']}_{plan['use_count']}_{st.session_state['mock_bom_ver']}",
                    )
                    b_changed = False
                    new_lines = []
                    for rec in ed_bcart.to_dict("records"):
                        li = int(rec["line_idx"])
                        orig_ln = plan["lines"][li]
                        orig_pt = next((p for p in bm["parts_detail"] if p["line_idx"] == li), None)
                        nq = max(0, int(rec.get("数量") or 0))
                        if nq == 0:
                            b_changed = True
                            continue
                        if orig_pt is not None and nq != int(orig_pt["qty"]):
                            b_changed = True
                            new_lines.append({"part_id": orig_ln["part_id"], "qty_override": nq})
                        else:
                            new_lines.append(orig_ln)
                    if b_changed:
                        plan["lines"] = new_lines
                        st.session_state["mock_bom_ver"] += 1
                        st.rerun(scope="fragment")

                # ★ カート直下：丁寧な提案仕上げ 1行バー（★イチオシ案排他トグル ＋ お客様向けひとこと提案コメント）
                bfin1, bfin2 = st.columns([0.85, 2.35], vertical_alignment="center")
                with bfin1:
                    cur_brec = bool(plan.get("is_recommended", False))
                    new_brec = st.toggle("★ イチオシ案", value=cur_brec, key=f"bom_rec_{plan['id']}")
                    if new_brec != cur_brec:
                        _set_recommended_exclusive(st.session_state["mock_bom_plans"], plan["id"], new_brec)
                        st.rerun(scope="fragment")
                with bfin2:
                    new_bmemo = st.text_input(
                        "お客様向けひとこと提案コメント",
                        value=str(plan.get("memo", "")),
                        placeholder="お客様向けひとこと（例：国産10年凝固剤採用。法人備蓄の本命仕様です）",
                        label_visibility="collapsed",
                        key=f"bom_memo_{plan['id']}",
                    )
                    if new_bmemo != str(plan.get("memo", "")):
                        plan["memo"] = new_bmemo

                # ★ 視線の終着点：1本レール遷移バー（案件を保存 → 提案プレビューを確認 → ＋ 補助メニュー ⋯）
                dirty_bom = _is_proposal_dirty()
                bf1, bf2, bf3 = st.columns([1.05, 1.4, 0.36], vertical_alignment="center")
                with bf1:
                    if st.button(
                        "案件を保存" if dirty_bom else "保存済み ✓",
                        icon=":material/save:",
                        type="primary" if dirty_bom else "secondary",
                        use_container_width=True,
                        key="bom_bottom_save_prop",
                    ):
                        rec_bsv = _save_active_proposal()
                        st.session_state["mock_toast_msg"] = f"部材案件「{rec_bsv['name']}」（全{rec_bsv['plan_count']}案）を保存しました"
                        st.rerun()
                with bf2:
                    if st.button(
                        "提案プレビューを確認 →",
                        icon=":material/slideshow:",
                        type="primary",
                        use_container_width=True,
                        key="bom_goto_preview_btn",
                    ):
                        st.session_state["_mock_pending_internal"] = False
                        st.rerun()
                with bf3:
                    with st.popover("⋯", use_container_width=True):
                        if st.button("価格の安い順（松竹梅）に並べ替え", icon=":material/sort:", use_container_width=True, key="bom_sort_btn"):
                            st.session_state["mock_bom_plans"].sort(key=lambda po: calc_bom_metrics(po, pmap)["sell_price"])
                            st.session_state["mock_toast_msg"] = "価格の安い順（松竹梅）に整列しました"
                            st.rerun(scope="fragment")
                        if st.button("この1案を社内定番テンプレへ登録", icon=":material/bookmark_add:", use_container_width=True, key=f"bom_prom_tpl_{plan['id']}"):
                            bt_cp = json.loads(json.dumps(plan, ensure_ascii=False))
                            bt_cp["id"] = f"BTPL-{len(st.session_state['mock_bom_templates']) + 1}"
                            bt_cp["is_recommended"] = False
                            st.session_state["mock_bom_templates"].append(bt_cp)
                            _persist_templates()
                            st.session_state["mock_toast_msg"] = f"「{plan['name']}」を社内定番テンプレへ登録しました"
                            st.rerun(scope="fragment")
                        st.markdown("---")
                        b_as_nm = st.text_input("別名で案件を保存", value=f"{st.session_state['mock_proposal_name']}（改訂版）", key="bom_save_as_nm")
                        if st.button("別名保存を実行", icon=":material/save_as:", use_container_width=True, key="bom_save_as_btn"):
                            rec_bas = _save_active_proposal(as_new_name=b_as_nm)
                            st.session_state["mock_toast_msg"] = f"別名案件「{rec_bas['name']}」として保存しました"
                            st.rerun()
                        st.markdown("---")
                        st.caption("見積用1行コピー")
                        comp_txt = f"【{cur_comp['name']}】 " if cur_comp["id"] != "STD" else ""
                        st.code(f"{comp_txt}{plan['name']}（{bm['use_count']}回分） {bm['lot_qty']:,}個 @¥{bm['sell_price']:,}", language="text")


    # ==========================================================
    # 8. 案件一覧・過去提案アーカイブ（テストデータ＆過去提案を一覧検索・流用・A4出力）
    # ==========================================================
    @st.fragment
    def render_archive_workspace():
        if st.session_state.get("mock_toast_msg"):
            st.toast(st.session_state["mock_toast_msg"], icon=":material/check_circle:")
            st.session_state["mock_toast_msg"] = ""

        props = st.session_state["mock_proposals"]
        cmap = get_catalog_map()
        pmap = _get_parts_map()

        # ステータス別サマリーKPIバー
        cnt_all = len(props)
        cnt_won = sum(1 for r in props if r.get("meta", {}).get("status") == "成約")
        cnt_sent = sum(1 for r in props if r.get("meta", {}).get("status") == "提案済")
        cnt_wip = sum(1 for r in props if r.get("meta", {}).get("status", "作成中") == "作成中")
        cnt_lost = sum(1 for r in props if r.get("meta", {}).get("status") == "見送り")

        st.markdown(
            f"""
            <div class="kpi-strip">
              <div class="kpi-cell">
                <div class="kpi-lbl">登録・過去提案（総数）</div>
                <div class="kpi-val">{cnt_all} 件</div>
                <div class="kpi-sub">テストデータ＋保存済み案件</div>
              </div>
              <div class="kpi-cell">
                <div class="kpi-lbl">成約（稟議通過）</div>
                <div class="kpi-val" style="color:#065f46;">{cnt_won} 件</div>
                <div class="kpi-sub">そのまま流用して別社へ横展開可</div>
              </div>
              <div class="kpi-cell">
                <div class="kpi-lbl">提案済（回答待ち）</div>
                <div class="kpi-val" style="color:#1d4ed8;">{cnt_sent} 件</div>
                <div class="kpi-sub">フォローメール・微調整対象</div>
              </div>
              <div class="kpi-cell">
                <div class="kpi-lbl">作成中 ／ 見送り（再提案候補）</div>
                <div class="kpi-val" style="color:#475569;">{cnt_wip} ／ {cnt_lost} 件</div>
                <div class="kpi-sub">見送り案件も1クリックでリベンジ改訂</div>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # 絞り込み＆アクションバー
        af1, af2, af3, af4 = st.columns([1.4, 0.9, 1.3, 1.0], vertical_alignment="center")
        with af1:
            st_filter = st.segmented_control(
                "ステータス",
                ["ALL"] + STATUS_OPTIONS,
                default="ALL",
                format_func=lambda v: "すべて" if v == "ALL" else v,
                label_visibility="collapsed",
                key="arch_status_seg",
            )
            if st_filter is None:
                st_filter = "ALL"
        with af2:
            ws_filter = st.selectbox(
                "種別",
                ["ALL", "tender", "set", "parts"],
                format_func=lambda v: (
                    "全種別" if v == "ALL"
                    else ("入札・仕様指定のみ" if v == "tender" else ("防災セット" if v == "set" else "部材BOM"))
                ),
                label_visibility="collapsed",
                key="arch_ws_sel",
            )
        with af3:
            kw_arch = st.text_input(
                "案件検索",
                placeholder="社名・サイボウ・抗菌・必須要件・メモで検索...",
                label_visibility="collapsed",
                key="arch_kw_in",
            )
        with af4:
            existing_ids = {r["id"] for r in props}
            missing_seeds = [s for s in _build_seed_proposals() if s["id"] not in existing_ids]
            if missing_seeds:
                if st.button(f"テスト過去案件({len(missing_seeds)}件)を追加", icon=":material/science:", use_container_width=True, key="arch_add_seeds_btn"):
                    for ms in missing_seeds:
                        if ms["id"] == "PROP-SEED-3" and not ms["plans"]:
                            ms["plans"] = json.loads(json.dumps(DEFAULT_BOM_PLANS, ensure_ascii=False))
                        st.session_state["mock_proposals"].insert(0, ms)
                    _save_json_temp(_MOCK_PROPOSALS_PATH, st.session_state["mock_proposals"])
                    st.session_state["mock_toast_msg"] = f"サンプル過去案件を{len(missing_seeds)}件追加しました"
                    st.rerun(scope="fragment")
            else:
                with st.popover("白紙から新規案件", icon=":material/note_add:", use_container_width=True):
                    ac_ids = [c["id"] for c in DUMMY_COMPANIES]
                    ac_cid = st.selectbox("提案先の会社", ac_ids, format_func=lambda cid: f"{COMPANY_MAP[cid]['name']}【{COMPANY_MAP[cid]['rank']}】", key="arch_new_cid")
                    ac_comp = COMPANY_MAP[ac_cid]
                    ac_ws = st.radio("種別", ["set", "parts"], format_func=lambda v: "防災セット" if v == "set" else "部材BOM", horizontal=True, key="arch_new_ws")
                    ac_ch = st.radio("商流", ["direct", "wholesale"], format_func=lambda v: "法人直販" if v == "direct" else "卸・代理店", horizontal=True, key="arch_new_ch")
                    ac_nm = st.text_input("案件名", value=f"{ac_comp['name'][:12]} ご提案", key=f"arch_new_nm_{ac_cid}")
                    if st.button("新規作成して編集へ", type="primary", use_container_width=True, key="arch_new_go"):
                        st.session_state["mock_company_id"] = ac_cid
                        st.session_state["_mock_pending_company_id"] = ac_cid
                        _create_new_blank_proposal(ac_nm, ac_ws, ac_comp, channel=ac_ch)
                        st.rerun()

        # フィルタ適用
        kw_l = kw_arch.strip().lower()
        filtered = []
        for rec in props:
            meta = {**DEFAULT_PROPOSAL_META, **rec.get("meta", {})}
            if st_filter != "ALL" and meta["status"] != st_filter:
                continue
            if ws_filter == "tender":
                if meta.get("proposal_type") != "tender":
                    continue
            elif ws_filter != "ALL" and rec.get("workspace", "set") != ws_filter:
                continue
            if kw_l:
                hay = " ".join([
                    str(rec.get("name", "")),
                    str(rec.get("company_name", "")),
                    str(meta.get("contact_name", "")),
                    str(meta.get("purpose", "")),
                    str(meta.get("hearing_memo", "")),
                    str(meta.get("req_memo", "")),
                    str(meta.get("budget_cap", "")),
                ]).lower()
                if kw_l not in hay:
                    continue
            filtered.append((rec, meta))

        if not filtered:
            st.info("条件に合う案件がありません。フィルタを解除するか、右上の「白紙から新規案件」で作成してください。")
            return

        st.caption(f"表示中：{len(filtered)}件（クリックでそのまま編集へ復帰、または「流用コピー」で別社向けに即アレンジできます）")

        for rec, meta in filtered:
            ws_r = rec.get("workspace", "set")
            is_set_r = (ws_r != "parts")
            comp_r = COMPANY_MAP.get(rec.get("company_id", "STD"), DUMMY_COMPANIES[0])
            st_lbl = meta["status"]
            sbg, stx, sbd = STATUS_STYLE.get(st_lbl, ("#f1f5f9", "#334155", "#cbd5e1"))
            ch_lbl = "法人直販" if meta["channel"] == "direct" else "卸・代理店"
            ws_badge = "防災セット" if is_set_r else "部材BOM"
            ws_bg = "#ecfdf5" if is_set_r else "#f5f3ff"
            ws_tx = "#065f46" if is_set_r else "#6d28d9"
            oqty_r = max(1, int(rec.get("order_qty", 100)))
            tmgn_r = int(rec.get("target_mgn", 30))
            plans_r = rec.get("plans") or []

            # おすすめ案・総額サマリーをリアルタイム計算
            summary_line = f"全{len(plans_r)}案"
            a4_bytes_r = None
            if is_set_r and plans_r:
                m_list_r = [(ps, calc_set_metrics(ps, comp_r, cmap, target_margin=tmgn_r, order_qty=oqty_r)) for ps in plans_r]
                rec_s_r, rec_m_r = next(((ps, pm) for ps, pm in m_list_r if ps.get("is_recommended")), m_list_r[0])
                plbl_r = _get_price_label(meta["channel"])
                summary_line = (
                    f"全{len(plans_r)}案 ｜ おすすめ：<b>{_html.escape(rec_s_r['name'])}</b> "
                    f"（{plbl_r} ¥{rec_m_r['price']:,} ／ {oqty_r:,}セット税込総額 <b>¥{rec_m_r['order_sales_inc_tax']:,}</b>）"
                )
                a4_bytes_r = build_a4_proposal_html({**meta, "proposal_name": rec["name"]}, m_list_r, comp_r).encode("utf-8")
            elif (not is_set_r) and plans_r:
                bm_list_r = [(po, calc_bom_metrics(po, pmap)) for po in plans_r]
                rec_b_r, rec_bm_r = next(((po, pm) for po, pm in bm_list_r if po.get("is_recommended")), bm_list_r[0])
                summary_line = (
                    f"全{len(plans_r)}案 ｜ おすすめ：<b>{_html.escape(rec_b_r['name'])}</b> "
                    f"（1個 ¥{rec_bm_r['sell_price']:,} ／ {rec_bm_r['lot_qty']:,}個合計 ¥{rec_bm_r['lot_sales_total']:,}）"
                )

            memo_html_r = (
                f'<div style="background:#f8fafc; border-left:3px solid #cbd5e1; padding:5px 10px; border-radius:5px; font-size:12px; color:#334155; margin-top:6px;">'
                f'📝 {_html.escape(meta["hearing_memo"])}</div>'
                if meta.get("hearing_memo") else ""
            )
            req_html_r = (
                f'<div style="background:#fff7ed; border-left:3px solid #ea580c; padding:5px 10px; border-radius:5px; font-size:12px; color:#9a3412; margin-top:5px;">'
                f'📌 <b>必須要件・見送り理由：</b>{_html.escape(meta["req_memo"])}</div>'
                if meta.get("req_memo") else ""
            )
            tender_badge = (
                '<span style="background:#ffedd5; color:#c2410c; border:1px solid #fdba74; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:800;">入札・仕様指定</span>'
                if meta.get("proposal_type") == "tender" else ""
            )
            budget_chip = f' ｜ 予算：<b>{_html.escape(meta["budget_cap"])}</b>' if meta.get("budget_cap") else ""
            is_active_prop = (rec["id"] == st.session_state.get("mock_proposal_id"))
            card_border = "2px solid #2563eb" if is_active_prop else "1px solid #e2e8f0"

            st.markdown(
                f'<div class="saas-card" style="padding:14px 18px; margin-bottom:8px; border:{card_border};">'
                f'<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">'
                f'<div style="display:flex; align-items:center; flex-wrap:wrap; gap:6px;">'
                f'<span style="background:{sbg}; color:{stx}; border:1px solid {sbd}; padding:2px 9px; border-radius:999px; font-size:11px; font-weight:800;">{_html.escape(st_lbl)}</span>'
                f'{tender_badge}'
                f'<span style="background:{ws_bg}; color:{ws_tx}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;">{ws_badge}</span>'
                f'<span style="background:#f1f5f9; color:#475569; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;">{ch_lbl}</span>'
                f'<span style="font-size:15px; font-weight:900; color:#0f172a;">{_html.escape(rec["name"])}</span>'
                f'</div>'
                f'<span style="font-size:11px; color:#64748b;">更新：{rec.get("saved_at", "—")}</span>'
                f'</div>'
                f'<div style="font-size:12px; color:#475569; margin-top:6px;">'
                f'提案先：<b>{_html.escape(rec.get("company_name", ""))}</b>（{_html.escape(meta["contact_name"])}） ｜ '
                f'目的：<b>{_html.escape(meta["purpose"])}</b> ｜ 納期：{_html.escape(meta["delivery_due"])}{budget_chip}'
                f'</div>'
                f'<div style="font-size:12.5px; color:#0f172a; margin-top:4px; font-variant-numeric:tabular-nums;">{summary_line}</div>'
                f'{req_html_r}'
                f'{memo_html_r}'
                f'</div>',
                unsafe_allow_html=True,
            )

            # カード直下の1行アクションバー
            ac1, ac2, ac3, ac4, ac5 = st.columns([1.1, 1.15, 1.15, 0.95, 0.55], vertical_alignment="center")
            with ac1:
                if st.button("開いて編集", icon=":material/folder_open:", type="primary", use_container_width=True, key=f"arch_open_{rec['id']}"):
                    _open_proposal(rec, as_clone=False)
                    st.rerun()
            with ac2:
                if st.button("流用して新規作成", icon=":material/content_copy:", use_container_width=True, key=f"arch_clone_{rec['id']}"):
                    _open_proposal(rec, as_clone=True)
                    st.rerun()
            with ac3:
                safe_r_nm = _sanitize_fname_token(rec["name"])
                if a4_bytes_r is not None:
                    st.download_button(
                        "A4提案書HTML",
                        icon=":material/picture_as_pdf:",
                        data=a4_bytes_r,
                        file_name=f"A4企画提案書_{safe_r_nm}_{datetime.now().strftime('%Y%m%d')}.html",
                        mime="text/html",
                        use_container_width=True,
                        key=f"arch_a4_{rec['id']}",
                    )
                elif (not is_set_r) and plans_r:
                    bm_dl_list = [(po, calc_bom_metrics(po, pmap)) for po in plans_r]
                    st.download_button(
                        "部材仕様Excel",
                        icon=":material/download:",
                        data=build_multi_bom_excel_bytes(bm_dl_list, comp_r),
                        file_name=f"OEM部材仕様_{safe_r_nm}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key=f"arch_bxl_{rec['id']}",
                    )
            with ac4:
                cur_si = STATUS_OPTIONS.index(st_lbl) if st_lbl in STATUS_OPTIONS else 0
                new_st_r = st.selectbox(
                    "状態変更",
                    STATUS_OPTIONS,
                    index=cur_si,
                    label_visibility="collapsed",
                    key=f"arch_st_sel_{rec['id']}",
                )
                if new_st_r != st_lbl:
                    rec.setdefault("meta", dict(DEFAULT_PROPOSAL_META))["status"] = new_st_r
                    _save_json_temp(_MOCK_PROPOSALS_PATH, st.session_state["mock_proposals"])
                    if rec["id"] == st.session_state.get("mock_proposal_id"):
                        st.session_state["mock_proposal_meta"]["status"] = new_st_r
                        _bump_proposal_version()
                    st.session_state["mock_toast_msg"] = f"「{rec['name']}」を【{new_st_r}】へ更新しました"
                    st.rerun(scope="fragment")
            with ac5:
                if st.button("削除", icon=":material/delete:", use_container_width=True, key=f"arch_del_{rec['id']}"):
                    st.session_state["mock_proposals"] = [x for x in st.session_state["mock_proposals"] if x["id"] != rec["id"]]
                    _save_json_temp(_MOCK_PROPOSALS_PATH, st.session_state["mock_proposals"])
                    if st.session_state.get("mock_proposal_id") == rec["id"]:
                        st.session_state["mock_proposal_id"] = None
                    st.session_state["mock_toast_msg"] = f"案件「{rec['name']}」を削除しました"
                    st.rerun(scope="fragment")
            st.markdown('<div style="height:6px;"></div>', unsafe_allow_html=True)


    # ==========================================================
    # 9. 仕様・試験データDB（防災トイレ・防臭袋・エアマット特化／PDF・Excel保存＆_backup退避）
    # ==========================================================
    @st.fragment
    def render_spec_db_workspace():
        if st.session_state.get("mock_toast_msg"):
            st.toast(st.session_state["mock_toast_msg"], icon=":material/check_circle:")
            st.session_state["mock_toast_msg"] = ""

        ev_list = _get_spec_evidence_list()
        cnt_tot = len(ev_list)
        cnt_share_ok = sum(
            1 for e in ev_list
            if e.get("judge") == "◎" and e.get("external_share_ok", True) and not e.get("needs_recheck", False)
        )
        cnt_int_only = sum(1 for e in ev_list if not e.get("external_share_ok", True))
        cnt_stale = sum(1 for e in ev_list if _is_evidence_stale(e.get("test_date", "")))
        cnt_recheck = sum(1 for e in ev_list if e.get("needs_recheck", False))
        cnt_unk = sum(1 for e in ev_list if e.get("judge") == "？")

        st.markdown(
            f"""
            <div class="kpi-strip">
              <div class="kpi-cell">
                <div class="kpi-lbl">登録仕様・試験データ</div>
                <div class="kpi-val">{cnt_tot} 件</div>
                <div class="kpi-sub">主力3カテゴリ（トイレ・防臭袋・エアマット）</div>
              </div>
              <div class="kpi-cell">
                <div class="kpi-lbl">◎ 社外提出OK（ZIP自動梱包対象）</div>
                <div class="kpi-val" style="color:#065f46;">{cnt_share_ok} 件</div>
                <div class="kpi-sub">A4提案書・Excel・提出一式ZIPへ自動連動</div>
              </div>
              <div class="kpi-cell">
                <div class="kpi-lbl">社内専用 ／ 要再確認 ／ 3年超</div>
                <div class="kpi-val" style="color:#b45309;">{cnt_int_only} ／ {cnt_recheck} ／ {cnt_stale} 件</div>
                <div class="kpi-sub">社内専用＆要再確認はZIPから自動除外ガード</div>
              </div>
              <div class="kpi-cell">
                <div class="kpi-lbl">？ 未確認（要確認）</div>
                <div class="kpi-val" style="color:#dc2626;">{cnt_unk} 件</div>
                <div class="kpi-sub">原本PDF/Excelドロップで旧版自動 _backup 退避</div>
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        sf1, sf2, sf3, sf4 = st.columns([1.2, 1.15, 1.35, 1.0], vertical_alignment="center")
        with sf1:
            sc_filter = st.segmented_control(
                "試験カテゴリ",
                ["ALL"] + [k for k, _ in SPEC_CATEGORIES],
                default="ALL",
                format_func=lambda v: "すべて" if v == "ALL" else SPEC_CAT_LABEL[v],
                label_visibility="collapsed",
                key="spec_cat_seg",
            )
            if sc_filter is None:
                sc_filter = "ALL"
        with sf2:
            jdg_filter = st.segmented_control(
                "判定フィルタ",
                ["ALL"] + SPEC_JUDGES + ["WARN"],
                default="ALL",
                format_func=lambda v: (
                    "全判定" if v == "ALL"
                    else ("？未確認" if v == "？" else ("⚠️注意" if v == "WARN" else v))
                ),
                label_visibility="collapsed",
                key="spec_jdg_seg",
            )
            if jdg_filter is None:
                jdg_filter = "ALL"
        with sf3:
            kw_spec = st.text_input(
                "仕様検索",
                placeholder="商品名・品番・抗菌・消臭・耐荷重・代替品番で検索...",
                label_visibility="collapsed",
                key="spec_kw_in",
            )
        with sf4:
            with st.popover("PDF/Excel登録・更新", icon=":material/upload_file:", use_container_width=True):
                st.markdown("**試験データ＆原本ファイル登録（最大10MB・旧版自動 `_backup` 退避）**")
                cat_all_db = get_all_catalog()
                sku_opts = [it["sku"] for it in cat_all_db]
                add_sku = st.selectbox(
                    "対象商品",
                    sku_opts,
                    format_func=lambda s: f"{s}：{next((x['name'] for x in cat_all_db if x['sku'] == s), s)}",
                    key="spec_add_sku",
                )
                r_c1, r_c2 = st.columns(2)
                with r_c1:
                    add_scat = st.selectbox(
                        "仕様カテゴリ",
                        [k for k, _ in SPEC_CATEGORIES],
                        format_func=lambda k: SPEC_CAT_LABEL[k],
                        key="spec_add_scat",
                    )
                with r_c2:
                    f_defs = SPEC_FIELD_DEFS[add_scat]
                    add_fk = st.selectbox(
                        "試験・仕様項目",
                        [fk for fk, _ in f_defs],
                        format_func=lambda fk: SPEC_FIELD_LABEL[fk],
                        key=f"spec_add_fk_{add_scat}",
                    )
                r_j1, r_j2 = st.columns([1.2, 1.0])
                with r_j1:
                    add_jdg = st.radio(
                        "判定",
                        SPEC_JUDGES,
                        format_func=lambda j: f"{j} {SPEC_JUDGE_STYLE[j][0]}",
                        horizontal=True,
                        key="spec_add_jdg",
                    )
                with r_j2:
                    add_tdate = st.text_input("試験実施年月（鮮度判定用）", value=datetime.now().strftime("%Y-%m"), placeholder="YYYY-MM", key="spec_add_tdate")
                add_share = st.radio(
                    "社外共有区分（中抜き・工場名流出防止）",
                    [True, False],
                    format_func=lambda v: "✅ 社外提出OK（自社名義・マスク済）" if v else "🔴 社内確認専用（工場名あり・ZIP自動除外）",
                    horizontal=True,
                    key="spec_add_share",
                )
                add_val = st.text_input("根拠・数値（試験機関・結果など）", placeholder="例：JIS Z 2801準拠 抗菌活性値4.2（ボーケン）", key="spec_add_val")
                add_alt = st.text_input("非対応/条件付時の代替品番1行メモ（任意）", placeholder="例：150kg以上指定時は DMY-WM05 を提案", key="spec_add_alt")
                add_up = st.file_uploader(
                    "原本ファイル（PDF / Excel / PNG / JPG・10MBまで）",
                    type=list(ALLOWED_EVIDENCE_EXTS),
                    key="spec_add_file_up",
                    help="本番では Googleドライブ専用フォルダ OEM_Puzzle_Data/evidence/ へ直接アップロード＆旧版を _backup へ自動退避します。",
                )
                add_pdf = st.text_input("外部Driveリンク（ファイル未添付時・任意）", placeholder="https://drive.google.com/file/d/...", key="spec_add_pdf")
                add_by = st.text_input("確認者", value="営業担当", key="spec_add_by")
                if st.button("仕様・試験DBへ保存（上書き＆旧版退避）", icon=":material/save:", type="primary", use_container_width=True, key="spec_add_save_btn"):
                    p_nm = next((x["name"] for x in cat_all_db if x["sku"] == add_sku), add_sku)
                    today_str = datetime.now().strftime("%Y-%m-%d")
                    existing = next((ex for ex in ev_list if ex.get("sku") == add_sku and ex.get("field_key") == add_fk), None)
                    fname_sv = existing.get("file_name", "") if existing else ""
                    drvid_sv = existing.get("drive_file_id", "") if existing else ""
                    url_sv = add_pdf.strip() or (existing.get("pdf_url", "") if existing else "")
                    err_up = None
                    if add_up is not None:
                        try:
                            fname_sv, drvid_sv = _save_uploaded_evidence_file(add_sku, SPEC_FIELD_LABEL[add_fk], add_up, old_file_name=fname_sv)
                            url_sv = url_sv or f"https://drive.google.com/file/d/{drvid_sv}/view"
                        except Exception as ex_u:
                            err_up = str(ex_u)
                    if err_up:
                        st.error(err_up)
                    else:
                        new_rec = {
                            "id": existing["id"] if existing else f"EV-{datetime.now().strftime('%H%M%S')}-{len(ev_list) + 1}",
                            "sku": add_sku,
                            "product_name": p_nm,
                            "spec_cat": add_scat,
                            "field_key": add_fk,
                            "field_label": SPEC_FIELD_LABEL[add_fk],
                            "judge": add_jdg,
                            "value": add_val.strip() or "（根拠未記入）",
                            "pdf_url": url_sv,
                            "drive_file_id": drvid_sv,
                            "file_name": fname_sv,
                            "test_date": add_tdate.strip(),
                            "external_share_ok": bool(add_share),
                            "needs_recheck": False,
                            "alt_sku": add_alt.strip(),
                            "updated_at": today_str,
                            "updated_by": add_by.strip() or "営業担当",
                        }
                        if existing:
                            ev_list[ev_list.index(existing)] = new_rec
                        else:
                            ev_list.insert(0, new_rec)
                        _save_spec_evidence_list(ev_list)
                        bk_note = "（旧ファイルは _backup へ自動退避）" if (existing and add_up is not None) else ""
                        st.session_state["mock_toast_msg"] = f"「{p_nm}」の【{SPEC_FIELD_LABEL[add_fk]}】を保存しました{bk_note}"
                        st.rerun(scope="fragment")

        kw_sl = kw_spec.strip().lower()
        filt_ev = []
        for e in ev_list:
            if sc_filter != "ALL" and e.get("spec_cat") != sc_filter:
                continue
            if jdg_filter == "WARN":
                if not (not e.get("external_share_ok", True) or e.get("needs_recheck", False) or _is_evidence_stale(e.get("test_date", ""))):
                    continue
            elif jdg_filter != "ALL" and e.get("judge") != jdg_filter:
                continue
            if kw_sl:
                hay = " ".join([
                    str(e.get("sku", "")),
                    str(e.get("product_name", "")),
                    str(e.get("field_label", "")),
                    str(e.get("value", "")),
                    str(e.get("alt_sku", "")),
                    str(e.get("file_name", "")),
                    str(e.get("updated_by", "")),
                ]).lower()
                if kw_sl not in hay:
                    continue
            filt_ev.append(e)

        if not filt_ev:
            st.info("条件に合う試験データがありません。フィルタを緩めるか「PDF/Excel登録・更新」から追加してください。")
            return

        st.caption(f"表示 {len(filt_ev)}件（「判定」「社外提出OK」「要再確認ブレーキ」「試験年月」「根拠」「代替品番メモ」を直接編集して一括保存できます）")
        ed_rows = [
            {
                "id": e["id"],
                "カテゴリ": SPEC_CAT_LABEL.get(e.get("spec_cat", ""), ""),
                "商品名": f"{e['product_name']} ({e['sku']})",
                "試験項目": e["field_label"],
                "判定": e["judge"],
                "社外OK": bool(e.get("external_share_ok", True)),
                "要再確認": bool(e.get("needs_recheck", False)),
                "試験年月": e.get("test_date", ""),
                "鮮度": "⚠️3年超" if _is_evidence_stale(e.get("test_date", "")) else ("OK" if e.get("test_date") else "—"),
                "根拠・数値": e["value"],
                "代替品番メモ": e.get("alt_sku", ""),
                "原本ファイル": e.get("file_name") or ("DriveURL有" if e.get("pdf_url") else "—"),
                "確認者": e.get("updated_by", ""),
            }
            for e in filt_ev
        ]
        sig_sp = hashlib.md5(f"{st.session_state.get('mock_spec_ver', 0)}|{sc_filter}|{jdg_filter}|{kw_spec}|{len(ed_rows)}".encode("utf-8")).hexdigest()[:8]
        with st.form(f"spec_db_edit_form_{sig_sp}", border=False):
            ed_sp_df = st.data_editor(
                pd.DataFrame(ed_rows),
                column_order=["カテゴリ", "商品名", "試験項目", "判定", "社外OK", "要再確認", "試験年月", "鮮度", "根拠・数値", "代替品番メモ", "原本ファイル", "確認者"],
                disabled=["カテゴリ", "商品名", "試験項目", "鮮度", "原本ファイル"],
                column_config={
                    "判定": st.column_config.SelectboxColumn("判定", options=SPEC_JUDGES, width="small", required=True),
                    "社外OK": st.column_config.CheckboxColumn("社外OK", help="OFF＝社内確認専用（工場名あり・ZIPから自動除外）", width="small"),
                    "要再確認": st.column_config.CheckboxColumn("要再確認", help="仕様変更時の1クリック安全ブレーキ（ZIPから自動除外）", width="small"),
                    "試験年月": st.column_config.TextColumn("試験年月", width="small"),
                    "鮮度": st.column_config.TextColumn("鮮度", width="small"),
                    "根拠・数値": st.column_config.TextColumn("根拠・数値", width="large"),
                    "代替品番メモ": st.column_config.TextColumn("代替品番メモ", width="medium"),
                    "確認者": st.column_config.TextColumn("確認者", width="small"),
                },
                hide_index=True,
                use_container_width=True,
                height=390,
                key=f"spec_db_ed_{sig_sp}",
            )
            sb1, sb2 = st.columns([1.2, 2.2], vertical_alignment="center")
            with sb1:
                do_save_sp = st.form_submit_button("表の編集内容をDBへ保存", icon=":material/save:", type="primary", use_container_width=True)
            with sb2:
                st.caption("※「社外OK」OFFや「要再確認」ONにすると、即座に提出一式ZIPから自動除外され警告が表示されます。")
            if do_save_sp:
                today_str = datetime.now().strftime("%Y-%m-%d")
                by_id = {e["id"]: e for e in ev_list}
                upd_cnt = 0
                for rec_e in ed_sp_df.to_dict("records"):
                    tgt_e = by_id.get(rec_e["id"])
                    if not tgt_e:
                        continue
                    nj = str(rec_e.get("判定") or "？")
                    nsh = bool(rec_e.get("社外OK", True))
                    nrc = bool(rec_e.get("要再確認", False))
                    ntd = str(rec_e.get("試験年月") or "").strip()
                    nv = str(rec_e.get("根拠・数値") or "").strip()
                    nalt = str(rec_e.get("代替品番メモ") or "").strip()
                    nby = str(rec_e.get("確認者") or "").strip()
                    old_t = (tgt_e["judge"], tgt_e["external_share_ok"], tgt_e["needs_recheck"], tgt_e["test_date"], tgt_e["value"], tgt_e["alt_sku"], tgt_e["updated_by"])
                    new_t = (nj, nsh, nrc, ntd, nv, nalt, nby)
                    if new_t != old_t:
                        tgt_e["judge"] = nj
                        tgt_e["external_share_ok"] = nsh
                        tgt_e["needs_recheck"] = nrc
                        tgt_e["test_date"] = ntd
                        tgt_e["value"] = nv
                        tgt_e["alt_sku"] = nalt
                        tgt_e["updated_by"] = nby
                        tgt_e["updated_at"] = today_str
                        upd_cnt += 1
                if upd_cnt > 0:
                    _save_spec_evidence_list(ev_list)
                    st.session_state["mock_toast_msg"] = f"仕様・試験DBを {upd_cnt}件 更新しました"
                    st.rerun(scope="fragment")
                else:
                    st.info("変更されたセルはありませんでした。")

        # アップロード済み原本ファイルの個別ダウンロード ＆ _backup 退避履歴（軽量・インラインプレビュー無し）
        uploaded_local = [
            e for e in filt_ev
            if e.get("file_name") and os.path.exists(os.path.join(_MOCK_EVIDENCE_DIR, os.path.basename(e["file_name"])))
        ]
        bk_files = sorted(os.listdir(_MOCK_EVIDENCE_BACKUP_DIR), reverse=True) if os.path.exists(_MOCK_EVIDENCE_BACKUP_DIR) else []
        with st.expander(f"アップロード済み原本ファイル（{len(uploaded_local)}件）＆ _backup 退避履歴（{len(bk_files)}件）", icon=":material/folder_copy:", expanded=bool(uploaded_local)):
            if uploaded_local:
                for ue in uploaded_local:
                    lp = os.path.join(_MOCK_EVIDENCE_DIR, os.path.basename(ue["file_name"]))
                    u1, u2 = st.columns([2.4, 0.9], vertical_alignment="center")
                    with u1:
                        sh_b = "✅社外OK" if ue.get("external_share_ok") else "🔴社内専用"
                        st.markdown(f"**{ue['product_name']}** 〔{ue['field_label']}〕 {sh_b} — `{ue['file_name']}`")
                    with u2:
                        with open(lp, "rb") as fp:
                            st.download_button("原本DL", icon=":material/download:", data=fp.read(), file_name=ue["file_name"], use_container_width=True, key=f"dl_ev_{ue['id']}")
            else:
                st.caption("右上の「PDF/Excel登録・更新」からテスト用のPDF・Excel・画像をドロップすると、ここに原本DLと _backup 自動退避が表示されます。")
            if bk_files:
                st.markdown("**`_backup/` 自動退避済み旧ファイル一覧**")
                st.code("\n".join(bk_files[:15]), language="text")


    if st.session_state["mock_workspace"] == "spec_db":
        render_spec_db_workspace()
    elif st.session_state["mock_workspace"] == "archive":
        render_archive_workspace()
    elif st.session_state["mock_workspace"] == "parts":
        render_bom_cockpit_fragment()
    else:
        render_cockpit_fragment()


def main():
    st.set_page_config(
        page_title="OEM 防災セットパズル＆法人提案スタジオ",
        page_icon="🧩",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    _bootstrap_real_data_adapter()
    _init_v7_session_state()
    _render_v7_body()


if __name__ == "__main__":
    main()
