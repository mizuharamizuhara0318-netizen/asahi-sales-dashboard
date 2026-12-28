# -*- coding: utf-8 -*-
"""
OEM防災セット＆部材BOMパズル v3（5回壁打ち・完全確定版ダミー試作）
=======================================================================
100%ダミーデータ専用・本番 app.py / main ブランチ / 実データとは完全分離。

搭載機能（Phase 1〜3 コア全部入り体感版）:
  - タブ1 🧩 見積・BOMパズル（🎒 防災セット組み ⇄ 🧪 部材BOM）
      ・防災トイレ50回×1,000セット等の「予算×数量→A/B/C 3案自動生成」
      ・総手配数（ロス率込）・外箱ケース切り上げ・特注MOQ買切按分＆余剰警告
      ・固定費「単価コミコミ按分 ⇄ 初回別途請求」2指標（本体粗利／初回合算粗利）
      ・送料4方式（ケース単価／チャーター便台数自動切上／1セット固定／着払い）
      ・最長LT逆算（土日シフト＆過去日発注リミット赤帯アラート）
      ・社内ワザ帳の予算オーバー／納期危険時自動レコメンド＆3秒ワザ登録
      ・スポット部材1行追加（社外表示名／社内メモ物理分離）
      ・社外秘ホワイトリスト物理遮断（build_client_payload + scan_client_leaks）
      ・A4企画提案書HTML（印刷A4横3列／スマホ375px縦1列）・3案比較Excel・フォローメール・提出ZIP
      ・BOM自作商品→防災セット用アイテム1クリック登録＆基準ロット割れ警告
  - タブ2 🔎 過去案・勝ちレシピ
      ・予算・数量・ステータス・見送り理由チップ検索
      ・当時スナップショット原価 vs 最新部材単価自動再計算（±¥〇〇・廃盤後継フォールバック）
      ・1クリック「最新単価でタブ1へ流用」＆共通2タップ見送りダイアログ
  - タブ3 🚨 進行案件・危険締切
      ・2層ボード（①提出締切あり商談［7日超過自動折りたたみ退避］／②受注進行中5マイルストーン）
      ・自社／先方ボール1タップ切替＋先方ボール行「📩 先方催促メール文コピー」
      ・部材3色手配信号機（🟢確保済／🟡要手配／🔵発注済）＋1行自由追記
      ・朝チャット用リマインド文1クリックコピー
  - 右上 ⚙️ マスタ・試験DB
      ・部材単価ライブ編集（タブ2最新再計算へ即連動）
      ・1シートExcel差分プレビュー取込・試験DB複合条件確認・6本JSONヘルスチェック表

起動コマンド:
    python -m streamlit run tests/oem_bom_studio_v3_proto.py --server.port 8508
"""
from __future__ import annotations

import copy
import html
import io
import math
import re
import zipfile
from datetime import date, datetime, timedelta
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import streamlit as st

# =========================================================================
# 1. 定数・社外秘NGパターン・例外
# =========================================================================
CLIENT_LEAK_PATTERNS = [
    r"原価",
    r"仕入",
    r"粗利",
    r"マージン",
    r"工場",
    r"MOQ",
    r"買切",
    r"ロス率",
    r"ワザ",
    r"円引",
    r"下代",
    r"¥\s*[0-9,]+",
    r"USD",
    r"RMB",
]
CLIENT_LEAK_RE = re.compile("|".join(CLIENT_LEAK_PATTERNS), re.IGNORECASE)

LOST_REASON_OPTIONS = ["価格NG", "納期NG", "仕様・試験NG", "競合負け", "案件中止"]

DELIVERY_MODE_LABELS = {
    "per_carton": "ケース単価（外箱c/s連動）",
    "charter": "一括チャーター便（台数自動切上）",
    "per_set": "1セット固定送料",
    "ex_works": "倉庫渡し・着払い（送料別途）",
}

PROCUREMENT_LABELS = {
    "secured": "🟢 在庫確保済",
    "to_order": "🟡 要手配",
    "ordered": "🔵 発注済",
}

STATUS_LABELS = {
    "draft": "📝 見積中",
    "submission_due": "⭐ 提出締切あり",
    "in_progress": "🚀 受注・進行中",
    "completed": "✅ 納品済",
    "lost": "📦 見送り",
}


class ClientLeakError(ValueError):
    """社外向け出力データに社外秘情報や未設定金額が検出されたときのブロック例外。"""


# =========================================================================
# 2. 初期ダミーマスタ・試験DB・サンプル案件（Round 3 検算準拠）
# =========================================================================
def build_default_master_bundle() -> dict[str, Any]:
    parts = [
        {
            "part_id": "PRT-COAG-S",
            "name": "抗菌凝固剤S（標準）",
            "public_name": "抗菌性凝固剤（標準グレード）",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_coagulant",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 5000,
            "loss_rate": 0.02,
            "order_unit": 5000,
            "lead_time_days": 18,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 9.0},
                {"min_qty": 20000, "unit_cost": 8.0},
                {"min_qty": 100000, "unit_cost": 7.2},
            ],
        },
        {
            "part_id": "PRT-COAG-B",
            "name": "汎用凝固剤B（試験なし）",
            "public_name": "高吸水凝固剤（スタンダード）",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_coagulant",
            "tier_role": "economy",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 5000,
            "loss_rate": 0.02,
            "order_unit": 5000,
            "lead_time_days": 14,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 8.0},
                {"min_qty": 20000, "unit_cost": 7.0},
                {"min_qty": 100000, "unit_cost": 6.4},
            ],
        },
        {
            "part_id": "PRT-COAG-A",
            "name": "抗菌凝固剤A（アルミ・10年◎）",
            "public_name": "アルミ個包装・長期保存抗菌凝固剤",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_coagulant",
            "tier_role": "premium",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 10000,
            "loss_rate": 0.02,
            "order_unit": 5000,
            "lead_time_days": 25,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 12.0},
                {"min_qty": 20000, "unit_cost": 10.0},
                {"min_qty": 100000, "unit_cost": 9.0},
            ],
        },
        {
            "part_id": "PRT-COAG-OLD",
            "name": "旧・凝固剤X（廃盤）",
            "public_name": "抗菌凝固剤（旧仕様）",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_coagulant",
            "tier_role": "standard",
            "status": "deprecated",
            "replaced_by_part_id": "PRT-COAG-S",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 5000,
            "loss_rate": 0.02,
            "order_unit": 5000,
            "lead_time_days": 18,
            "setup_cost": 0,
            "tier_prices": [{"min_qty": 1, "unit_cost": 7.5}],
        },
        {
            "part_id": "PRT-BAG-BLK",
            "name": "黒色処理袋（厚手0.03mm）",
            "public_name": "透けにくい黒色汚物処理袋",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_bag",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 10000,
            "loss_rate": 0.02,
            "order_unit": 5000,
            "lead_time_days": 10,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 4.5},
                {"min_qty": 20000, "unit_cost": 4.0},
                {"min_qty": 100000, "unit_cost": 3.6},
            ],
        },
        {
            "part_id": "PRT-ODOR-STD",
            "name": "汎用防臭外袋",
            "public_name": "防臭処理用外袋",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_odor_bag",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 1000,
            "loss_rate": 0.02,
            "order_unit": 1000,
            "lead_time_days": 10,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 13.0},
                {"min_qty": 3000, "unit_cost": 12.0},
            ],
        },
        {
            "part_id": "PRT-ODOR-BAR",
            "name": "高バリア防臭外袋（10年対応）",
            "public_name": "高バリア多層防臭外袋（長期保管対応）",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_odor_bag",
            "tier_role": "premium",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 1000,
            "loss_rate": 0.02,
            "order_unit": 1000,
            "lead_time_days": 15,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 20.0},
                {"min_qty": 3000, "unit_cost": 18.0},
            ],
        },
        {
            "part_id": "PRT-BOX-OEM",
            "name": "特注フルカラー化粧箱（50回用）",
            "public_name": "オリジナルフルカラー化粧箱（A4スリム）",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_box",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": True,
            "moq": 3000,
            "loss_rate": 0.0,
            "order_unit": 1000,
            "lead_time_days": 25,
            "setup_cost": 50000,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 55.0},
                {"min_qty": 3000, "unit_cost": 55.0},
                {"min_qty": 5000, "unit_cost": 48.0},
            ],
        },
        {
            "part_id": "PRT-BOX-WHT",
            "name": "白無地箱（汎用・A4スリム）",
            "public_name": "A4スリム白無地化粧箱",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_box",
            "tier_role": "economy",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 500,
            "loss_rate": 0.0,
            "order_unit": 500,
            "lead_time_days": 5,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 68.0},
                {"min_qty": 1000, "unit_cost": 65.0},
                {"min_qty": 3000, "unit_cost": 58.0},
            ],
        },
        {
            "part_id": "PRT-OBI-OEM",
            "name": "特注オリジナル帯（名入れカラー）",
            "public_name": "オリジナルカラー巻帯（名入れ対応）",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_obi",
            "tier_role": "economy",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": True,
            "moq": 1000,
            "loss_rate": 0.0,
            "order_unit": 1000,
            "lead_time_days": 10,
            "setup_cost": 10000,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 22.0},
                {"min_qty": 1000, "unit_cost": 22.0},
                {"min_qty": 3000, "unit_cost": 16.0},
            ],
        },
        {
            "part_id": "PRT-MAN-CLR",
            "name": "カラー取扱説明書",
            "public_name": "日本語カラー図解取扱説明書",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_manual",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 500,
            "loss_rate": 0.0,
            "order_unit": 500,
            "lead_time_days": 10,
            "setup_cost": 10000,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 18.0},
                {"min_qty": 1000, "unit_cost": 15.0},
            ],
        },
        {
            "part_id": "PRT-MAN-BW",
            "name": "モノクロ共通取扱説明書",
            "public_name": "見やすい大文字・日本語取扱説明書",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_manual",
            "tier_role": "economy",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 500,
            "loss_rate": 0.0,
            "order_unit": 500,
            "lead_time_days": 5,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 9.0},
                {"min_qty": 1000, "unit_cost": 8.0},
            ],
        },
        {
            "part_id": "PRT-MAN-ML",
            "name": "カラー多言語取扱説明書",
            "public_name": "カラー多言語対応（日・英・中・韓）取扱説明書",
            "category": "防災トイレ",
            "part_role": "component",
            "alt_group": "toilet_manual",
            "tier_role": "premium",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "pcs",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 500,
            "loss_rate": 0.0,
            "order_unit": 500,
            "lead_time_days": 10,
            "setup_cost": 10000,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 22.0},
                {"min_qty": 1000, "unit_cost": 18.0},
            ],
        },
        {
            "part_id": "PRT-LAB-STD",
            "name": "アッセンブリ工賃（50回標準）",
            "public_name": "国内検品・セット組込加工",
            "category": "防災トイレ",
            "part_role": "labor",
            "alt_group": "toilet_labor",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "set",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 300,
            "loss_rate": 0.0,
            "order_unit": 100,
            "lead_time_days": 7,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 125.0},
                {"min_qty": 1000, "unit_cost": 110.0},
                {"min_qty": 3000, "unit_cost": 98.0},
            ],
        },
        {
            "part_id": "PRT-LAB-OBI",
            "name": "アッセンブリ工賃（帯巻・高仕様込）",
            "public_name": "国内検品・セット組込加工（帯巻仕上げ）",
            "category": "防災トイレ",
            "part_role": "labor",
            "alt_group": "toilet_labor",
            "tier_role": "economy",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "set",
            "sets_per_unit": 1,
            "is_dedicated": False,
            "moq": 300,
            "loss_rate": 0.0,
            "order_unit": 100,
            "lead_time_days": 7,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 130.0},
                {"min_qty": 1000, "unit_cost": 115.0},
                {"min_qty": 3000, "unit_cost": 103.0},
            ],
        },
        {
            "part_id": "PRT-OUTER-12",
            "name": "輸送用外箱（12セット入/ケース）",
            "public_name": "段ボール外装ケース（12セット入）",
            "category": "防災トイレ",
            "part_role": "outer_carton",
            "alt_group": "toilet_outer",
            "tier_role": "standard",
            "status": "active",
            "replaced_by_part_id": "",
            "unit_basis": "carton",
            "sets_per_unit": 12,
            "is_dedicated": False,
            "moq": 50,
            "loss_rate": 0.0,
            "order_unit": 50,
            "lead_time_days": 5,
            "setup_cost": 0,
            "tier_prices": [
                {"min_qty": 1, "unit_cost": 180.0},
                {"min_qty": 200, "unit_cost": 165.0},
            ],
        },
    ]

    base_recipes = [
        {
            "recipe_id": "RCP-TOILET-50",
            "name": "防災トイレ50回分（標準ベース）",
            "category": "防災トイレ",
            "default_sets": 1000,
            "lines": [
                {"part_id": "PRT-COAG-S", "qty_per_set": 50},
                {"part_id": "PRT-BAG-BLK", "qty_per_set": 50},
                {"part_id": "PRT-ODOR-STD", "qty_per_set": 5},
                {"part_id": "PRT-BOX-OEM", "qty_per_set": 1},
                {"part_id": "PRT-MAN-CLR", "qty_per_set": 1},
                {"part_id": "PRT-LAB-STD", "qty_per_set": 1},
                {"part_id": "PRT-OUTER-12", "qty_per_set": 1},
            ],
        },
        {
            "recipe_id": "RCP-TOILET-30",
            "name": "防災トイレ30回分（コンパクト）",
            "category": "防災トイレ",
            "default_sets": 1000,
            "lines": [
                {"part_id": "PRT-COAG-S", "qty_per_set": 30},
                {"part_id": "PRT-BAG-BLK", "qty_per_set": 30},
                {"part_id": "PRT-ODOR-STD", "qty_per_set": 3},
                {"part_id": "PRT-BOX-WHT", "qty_per_set": 1},
                {"part_id": "PRT-OBI-OEM", "qty_per_set": 1},
                {"part_id": "PRT-MAN-BW", "qty_per_set": 1},
                {"part_id": "PRT-LAB-OBI", "qty_per_set": 1},
                {"part_id": "PRT-OUTER-12", "qty_per_set": 1},
            ],
        },
    ]

    cost_tips = [
        {
            "tip_id": "TIP-004",
            "category": "防災トイレ",
            "trigger_part_ids": ["PRT-BOX-OEM"],
            "min_qty": 1000,
            "unit_cost_delta": -78,
            "setup_fee_delta": -40000,
            "lead_time_delta_days": -15,
            "caution_tags": ["フルカラー箱指定入札は不可"],
            "memo": "1,000個以上なら白無地箱＋オリジナル帯で-¥78＆固定費-¥4万＆納期15日短縮",
            "author": "水原",
            "updated_at": "2026-12-29",
        },
        {
            "tip_id": "TIP-002",
            "category": "防災トイレ",
            "trigger_part_ids": ["PRT-COAG-S", "PRT-COAG-A"],
            "min_qty": 500,
            "unit_cost_delta": -51,
            "setup_fee_delta": 0,
            "lead_time_delta_days": -4,
            "caution_tags": ["10年保存自治体入札はA必須"],
            "memo": "凝固剤Bへ変更で50回あたり-¥51。ただし抗菌・10年保存試験書が必要な入札は不可",
            "author": "佐藤",
            "updated_at": "2026-12-28",
        },
        {
            "tip_id": "TIP-003",
            "category": "防災トイレ",
            "trigger_part_ids": ["PRT-MAN-CLR", "PRT-MAN-ML"],
            "min_qty": 300,
            "unit_cost_delta": -7,
            "setup_fee_delta": -10000,
            "lead_time_delta_days": -5,
            "caution_tags": ["シニア向けは文字10pt以上維持"],
            "memo": "取説をモノクロ共通版へ変えると-¥7＆版代¥1万ゼロ＆納期5日短縮",
            "author": "高橋",
            "updated_at": "2026-12-26",
        },
        {
            "tip_id": "TIP-005",
            "category": "防災トイレ",
            "trigger_part_ids": ["PRT-OUTER-12"],
            "min_qty": 800,
            "unit_cost_delta": -30,
            "setup_fee_delta": 0,
            "lead_time_delta_days": 0,
            "caution_tags": ["1拠点一括納品限定"],
            "memo": "関東1か所一括納品ならチャーター便¥45,000へ切替でケース発送比 -¥30/個圧縮可",
            "author": "水原",
            "updated_at": "2026-12-29",
        },
    ]

    bom_set_catalog = [
        {
            "catalog_item_id": "BOMITEM-001",
            "name": "自社オリジナル防災トイレ50回（白無地＋帯）",
            "source_proposal_id": "OEM-202612-001",
            "source_plan_key": "B",
            "base_lot_sets": 1000,
            "unit_cost_at_base_lot": 922.92,
            "setup_cost": 10000,
            "lead_time_days": 14,
            "evidence_ids": [],
            "updated_at": "2026-12-29",
        }
    ]

    return {
        "schema_version": 1,
        "rev": 1,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "parts": parts,
        "base_recipes": base_recipes,
        "cost_tips": cost_tips,
        "bom_set_catalog": bom_set_catalog,
    }


def build_default_evidences() -> list[dict[str, Any]]:
    return [
        {
            "evidence_id": "EV-ANTIBAC-S",
            "title": "抗菌性能試験成績書（JIS準拠）",
            "evidence_scope": "part_only",
            "target_part_ids": ["PRT-COAG-S", "PRT-COAG-A"],
            "required_co_part_ids": [],
            "disclosure_level": "client_ok",
            "tested_year": "2025",
            "file_ref_raw": "drive://ev_antibac_raw.pdf",
            "file_ref_masked": "drive://ev_antibac_public.pdf",
            "public_note": "※試験対象：抗菌凝固剤（部材単体試験）",
        },
        {
            "evidence_id": "EV-10YR-TOILET",
            "title": "10年長期保存性能試験（抗菌・消臭）",
            "evidence_scope": "combo_required",
            "target_part_ids": ["PRT-COAG-A"],
            "required_co_part_ids": ["PRT-ODOR-BAR"],
            "disclosure_level": "client_ok",
            "tested_year": "2025",
            "file_ref_raw": "drive://ev_10yr_raw.pdf",
            "file_ref_masked": "drive://ev_10yr_public.pdf",
            "public_note": "※試験対象：アルミ個包装抗菌凝固剤＋高バリア防臭外袋の組み合わせ保管試験",
        },
        {
            "evidence_id": "EV-ODOR-MASKED",
            "title": "臭気透過防止試験（黒塗り版必須）",
            "evidence_scope": "part_only",
            "target_part_ids": ["PRT-ODOR-BAR"],
            "required_co_part_ids": [],
            "disclosure_level": "masked_required",
            "tested_year": "2024",
            "file_ref_raw": "drive://ev_odor_supplier_raw.pdf",
            "file_ref_masked": "",  # 未登録ガードのデモ用
            "public_note": "※試験対象：高バリア防臭外袋（仕入先名マスク版を別途ご提出）",
        },
        {
            "evidence_id": "EV-INTERNAL-QC",
            "title": "協力工場 社内品質監査レポート（社外秘）",
            "evidence_scope": "part_only",
            "target_part_ids": ["PRT-COAG-A", "PRT-COAG-S"],
            "required_co_part_ids": [],
            "disclosure_level": "internal_only",
            "tested_year": "2026",
            "file_ref_raw": "drive://internal_qc_secret.pdf",
            "file_ref_masked": "",
            "public_note": "社内確認専用",
        },
    ]


SET_STANDARD_ITEMS = [
    {"sku": "AST-LED01", "name": "乾電池式コンパクトLEDランタン", "cost": 480, "sell": 1100, "stock": 1450, "cat": "💡 明かり"},
    {"sku": "AST-BLK02", "name": "静音アルミブランケット", "cost": 165, "sell": 420, "stock": 3200, "cat": "🛏️ 防寒"},
    {"sku": "AST-WTR05", "name": "10年保存水 500ml×2本", "cost": 190, "sell": 460, "stock": 2100, "cat": "🍙 水・食料"},
    {"sku": "AST-WHI01", "name": "大音量アルミホイッスル（ID付）", "cost": 95, "sell": 280, "stock": 4000, "cat": "🚨 連絡"},
    {"sku": "AST-PCH01", "name": "A4スリム防水防災ポーチ", "cost": 310, "sell": 780, "stock": 820, "cat": "🎒 収納"},
]


# =========================================================================
# 3. 純粋計算エンジン（core/oem_bom_engine.py 相当）
# =========================================================================
def _parts_index(master_bundle: dict[str, Any]) -> dict[str, dict[str, Any]]:
    return {p["part_id"]: p for p in master_bundle.get("parts", [])}


def _select_tier_unit_cost(part: dict[str, Any], total_qty: int) -> float:
    tiers = sorted(part.get("tier_prices", []), key=lambda t: int(t.get("min_qty", 0)))
    if not tiers:
        return 0.0
    chosen = float(tiers[0]["unit_cost"])
    for t in tiers:
        if total_qty >= int(t.get("min_qty", 0)):
            chosen = float(t["unit_cost"])
    return chosen


def _shift_weekend_prev_friday(d: date) -> date:
    if d.weekday() == 5:  # Sat
        return d - timedelta(days=1)
    if d.weekday() == 6:  # Sun
        return d - timedelta(days=2)
    return d


def calc_reverse_schedule(
    final_delivery_date: date,
    max_material_lt_days: int,
    labor_lt_days: int = 7,
    base_date: date | None = None,
) -> dict[str, Any]:
    """最終納期から土日を前金曜へシフトしつつ5マイルストーンを自動逆算する。"""
    today = base_date or date.today()
    ship_date = _shift_weekend_prev_friday(final_delivery_date - timedelta(days=2))
    asm_start = _shift_weekend_prev_friday(ship_date - timedelta(days=max(1, labor_lt_days)))
    order_limit = _shift_weekend_prev_friday(asm_start - timedelta(days=max(1, max_material_lt_days)))
    proof_limit = _shift_weekend_prev_friday(order_limit - timedelta(days=3))
    spec_limit = _shift_weekend_prev_friday(proof_limit - timedelta(days=4))

    milestones = [
        {"ms_id": "MS-1", "name": "仕様・価格確定", "due_date": spec_limit.isoformat(), "ball": "client", "done": False, "custom": False},
        {"ms_id": "MS-2", "name": "デザイン・版下校了", "due_date": proof_limit.isoformat(), "ball": "client", "done": False, "custom": False},
        {"ms_id": "MS-3", "name": "部材発注リミット", "due_date": order_limit.isoformat(), "ball": "self", "done": False, "custom": False},
        {"ms_id": "MS-4", "name": "アッセンブリ・サンプル確認", "due_date": asm_start.isoformat(), "ball": "self", "done": False, "custom": False},
        {"ms_id": "MS-5", "name": "検品・出荷", "due_date": ship_date.isoformat(), "ball": "self", "done": False, "custom": False},
    ]
    is_past_due_order = order_limit < today
    return {
        "final_delivery_date": final_delivery_date.isoformat(),
        "order_limit": order_limit.isoformat(),
        "is_past_due_order": is_past_due_order,
        "days_until_order_limit": (order_limit - today).days,
        "milestones": milestones,
    }


def evaluate_evidences(
    part_ids: list[str], evidences: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    """part_id 完全一致＆combo_required 複合条件で連動試験書を判定する。"""
    pset = set(part_ids)
    matched: list[dict[str, Any]] = []
    for ev in evidences:
        targets = set(ev.get("target_part_ids", []))
        if not (pset & targets):
            continue
        scope = ev.get("evidence_scope", "part_only")
        if scope == "combo_required":
            req_co = set(ev.get("required_co_part_ids", []))
            if not req_co.issubset(pset):
                continue
        matched.append(ev)
    return matched


def calc_bom_plan(
    lines: list[dict[str, Any]],
    sets: int,
    sell_price: float,
    setup_sell_price: float | None,
    fixed_fee_mode: str,
    delivery: dict[str, Any],
    parts_map: dict[str, dict[str, Any]],
    evidences: list[dict[str, Any]],
    final_delivery_date: date | None = None,
    base_date: date | None = None,
) -> dict[str, Any]:
    """
    Round 3 検算準拠のBOM原価・粗利2指標・MOQ買切・外箱ケース連動送料・LT逆算エンジン。
    """
    sets = max(1, int(sets))
    line_details: list[dict[str, Any]] = []
    used_part_ids: list[str] = []

    var_and_buyout_total = 0.0
    setup_cost_total = 0.0
    max_material_lt = 0
    max_material_lt_name = ""
    labor_lt = 7
    outer_sets_per_unit: int | None = None
    moq_warnings: list[dict[str, Any]] = []

    for ln in lines:
        is_spot = bool(ln.get("is_spot", False))
        qty_per_set = float(ln.get("qty_per_set", 1))
        if is_spot:
            p_name = str(ln.get("public_name") or ln.get("name") or "スポット部材")
            unit_cost = float(ln.get("unit_cost", 0.0))
            setup_cost = float(ln.get("setup_cost", 0.0))
            lt_days = int(ln.get("lead_time_days", 14))
            total_qty = int(math.ceil(sets * qty_per_set))
            billed_qty = total_qty
            line_total_cost = billed_qty * unit_cost
            line_cost_per_set = line_total_cost / sets
            var_and_buyout_total += line_total_cost
            setup_cost_total += setup_cost
            if lt_days > max_material_lt:
                max_material_lt = lt_days
                max_material_lt_name = p_name
            line_details.append(
                {
                    "line_id": ln.get("line_id", ""),
                    "is_spot": True,
                    "part_id": ln.get("part_id", "SPOT"),
                    "name": p_name,
                    "public_name": p_name,
                    "internal_memo": str(ln.get("internal_memo", "")),
                    "part_role": "component",
                    "qty_per_set": qty_per_set,
                    "total_qty": total_qty,
                    "billed_qty": billed_qty,
                    "unit_cost": unit_cost,
                    "setup_cost": setup_cost,
                    "line_cost_per_set": round(line_cost_per_set, 4),
                    "lead_time_days": lt_days,
                    "moq_alert": "",
                    "moq_surplus_cost": 0.0,
                }
            )
            continue

        pid = str(ln.get("part_id", ""))
        part = parts_map.get(pid)
        if not part:
            continue
        used_part_ids.append(pid)
        role = part.get("part_role", "component")
        loss_rate = float(part.get("loss_rate", 0.0))
        moq = int(part.get("moq", 0))
        is_dedicated = bool(part.get("is_dedicated", False))
        lt_days = int(part.get("lead_time_days", 10))
        setup_cost = float(part.get("setup_cost", 0.0))

        if role == "outer_carton":
            spu = max(1, int(part.get("sets_per_unit", 12)))
            outer_sets_per_unit = spu
            total_qty = int(math.ceil(sets / spu))
        else:
            total_qty = int(math.ceil(sets * qty_per_set * (1.0 + loss_rate)))

        moq_alert = ""
        moq_surplus_cost = 0.0
        billed_qty = total_qty

        if moq > 0 and total_qty < moq:
            if is_dedicated:
                billed_qty = moq
                unit_cost = _select_tier_unit_cost(part, billed_qty)
                moq_surplus_cost = (moq - total_qty) * unit_cost
                moq_alert = f"⚠️ 特注MOQ {moq:,}買切試算中（余剰{moq - total_qty:,}個分=¥{int(round(moq_surplus_cost)):,}含む）"
                moq_warnings.append(
                    {
                        "part_id": pid,
                        "name": part["name"],
                        "is_dedicated": True,
                        "moq": moq,
                        "needed": total_qty,
                        "surplus_cost": round(moq_surplus_cost, 2),
                        "message": moq_alert,
                    }
                )
            else:
                unit_cost = _select_tier_unit_cost(part, total_qty)
                moq_alert = f"⚠️ MOQ {moq:,}（要小口相談）"
                moq_warnings.append(
                    {
                        "part_id": pid,
                        "name": part["name"],
                        "is_dedicated": False,
                        "moq": moq,
                        "needed": total_qty,
                        "surplus_cost": 0.0,
                        "message": moq_alert,
                    }
                )
        else:
            unit_cost = _select_tier_unit_cost(part, billed_qty)

        line_total_cost = billed_qty * unit_cost
        line_cost_per_set = line_total_cost / sets
        var_and_buyout_total += line_total_cost
        setup_cost_total += setup_cost

        if role == "labor":
            labor_lt = max(labor_lt, lt_days)
        else:
            if lt_days > max_material_lt:
                max_material_lt = lt_days
                max_material_lt_name = part["name"]

        line_details.append(
            {
                "line_id": ln.get("line_id", pid),
                "is_spot": False,
                "part_id": pid,
                "name": part["name"],
                "public_name": part.get("public_name", part["name"]),
                "internal_memo": "",
                "part_role": role,
                "alt_group": part.get("alt_group", ""),
                "qty_per_set": qty_per_set,
                "total_qty": total_qty,
                "billed_qty": billed_qty,
                "unit_cost": unit_cost,
                "setup_cost": setup_cost,
                "line_cost_per_set": round(line_cost_per_set, 4),
                "lead_time_days": lt_days,
                "moq_alert": moq_alert,
                "moq_surplus_cost": round(moq_surplus_cost, 2),
            }
        )

    # 配送条件（案件ヘッダー側）
    fallback_spu = max(1, int(delivery.get("fallback_sets_per_carton", 12)))
    spu_used = outer_sets_per_unit or fallback_spu
    total_cartons = int(math.ceil(sets / spu_used))
    d_mode = str(delivery.get("mode", "per_carton"))
    d_rate = float(delivery.get("rate", 900.0))
    max_c_truck = max(1, int(delivery.get("max_cartons_per_truck", 100)))
    delivery_warning = ""
    truck_count = 0

    if d_mode == "per_carton":
        delivery_total = d_rate * total_cartons
    elif d_mode == "charter":
        truck_count = int(math.ceil(total_cartons / max_c_truck))
        delivery_total = d_rate * truck_count
        if total_cartons > max_c_truck:
            delivery_warning = f"⚠️ {total_cartons}c/s（{max_c_truck}c/s超）：チャーター{truck_count}台で自動試算"
    elif d_mode == "per_set":
        delivery_total = d_rate * sets
    else:  # ex_works
        delivery_total = 0.0

    delivery_cost_per_set = delivery_total / sets
    var_total_with_delivery = var_and_buyout_total + delivery_total
    var_cost_per_set = var_total_with_delivery / sets
    setup_cost_per_set = setup_cost_total / sets
    amortized_cost_per_set = var_cost_per_set + setup_cost_per_set
    total_cost_all = var_total_with_delivery + setup_cost_total

    sell_p = float(sell_price)
    # 指標1：単価コミコミ按分
    amortized_profit_per_set = sell_p - amortized_cost_per_set
    amortized_margin_rate = (amortized_profit_per_set / sell_p) if sell_p > 0 else 0.0

    # 指標2：初回別途請求（本体リピート粗利率 ＆ 初回合算粗利率）
    repeat_profit_per_set = sell_p - var_cost_per_set
    repeat_margin_rate = (repeat_profit_per_set / sell_p) if sell_p > 0 else 0.0

    eff_setup_sell = float(setup_sell_price) if setup_sell_price is not None else 0.0
    initial_total_sales = sell_p * sets + eff_setup_sell
    initial_total_profit = initial_total_sales - total_cost_all
    initial_combined_margin_rate = (initial_total_profit / initial_total_sales) if initial_total_sales > 0 else 0.0

    # 試験連動
    matched_evidences = evaluate_evidences(used_part_ids, evidences)

    # 納期逆算
    schedule_preview = None
    if final_delivery_date is not None:
        schedule_preview = calc_reverse_schedule(
            final_delivery_date=final_delivery_date,
            max_material_lt_days=max_material_lt,
            labor_lt_days=labor_lt,
            base_date=base_date,
        )

    return {
        "sets": sets,
        "sell_price": sell_p,
        "setup_sell_price": setup_sell_price,
        "fixed_fee_mode": fixed_fee_mode,
        "lines": line_details,
        "used_part_ids": used_part_ids,
        "total_cartons": total_cartons,
        "delivery_mode": d_mode,
        "delivery_total": round(delivery_total, 2),
        "delivery_cost_per_set": round(delivery_cost_per_set, 2),
        "delivery_warning": delivery_warning,
        "truck_count": truck_count,
        "var_cost_per_set": round(var_cost_per_set, 2),
        "var_cost_total": round(var_total_with_delivery, 2),
        "setup_cost_total": round(setup_cost_total, 2),
        "setup_cost_per_set": round(setup_cost_per_set, 2),
        "amortized_cost_per_set": round(amortized_cost_per_set, 2),
        "total_cost_all": round(total_cost_all, 2),
        "amortized_profit_per_set": round(amortized_profit_per_set, 2),
        "amortized_margin_rate": round(amortized_margin_rate, 4),
        "repeat_profit_per_set": round(repeat_profit_per_set, 2),
        "repeat_margin_rate": round(repeat_margin_rate, 4),
        "initial_total_sales": round(initial_total_sales, 2),
        "initial_total_profit": round(initial_total_profit, 2),
        "initial_combined_margin_rate": round(initial_combined_margin_rate, 4),
        "max_material_lt_days": max_material_lt,
        "max_material_lt_name": max_material_lt_name,
        "labor_lt_days": labor_lt,
        "moq_warnings": moq_warnings,
        "matched_evidences": matched_evidences,
        "schedule_preview": schedule_preview,
    }


def generate_three_bom_plans(
    recipe_id: str,
    sets: int,
    target_sell_price: float,
    target_margin_rate: float,
    master_bundle: dict[str, Any],
) -> dict[str, dict[str, Any]]:
    """
    ベースレシピ × 3ロール（standard / economy / premium）で A/B/C 3案を一括自動生成する。
    白無地箱（economy）置換時はオリジナル帯＋帯巻工賃を自動ペアリングする。
    """
    recipes = master_bundle.get("base_recipes", [])
    recipe = next((r for r in recipes if r["recipe_id"] == recipe_id), recipes[0])
    parts = master_bundle.get("parts", [])
    pmap = _parts_index(master_bundle)

    def _find_by_role(alt_group: str, role: str, fallback_pid: str) -> str:
        for p in parts:
            if p.get("status") == "active" and p.get("alt_group") == alt_group and p.get("tier_role") == role:
                return p["part_id"]
        return fallback_pid

    def _build_lines(role: str) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        has_obi = False
        for idx, raw in enumerate(recipe["lines"], 1):
            base_pid = raw["part_id"]
            base_p = pmap.get(base_pid)
            ag = base_p.get("alt_group", "") if base_p else ""
            if role == "standard":
                new_pid = base_pid
            elif role == "economy":
                new_pid = _find_by_role(ag, "economy", base_pid)
            else:  # premium
                new_pid = _find_by_role(ag, "premium", base_pid)
                if ag == "toilet_labor":
                    new_pid = "PRT-LAB-OBI" if "PRT-LAB-OBI" in pmap else base_pid
            if new_pid == "PRT-OBI-OEM":
                has_obi = True
            out.append({"line_id": f"L-{idx:02d}", "is_spot": False, "part_id": new_pid, "qty_per_set": raw["qty_per_set"]})
            if role == "economy" and new_pid == "PRT-BOX-WHT" and "PRT-OBI-OEM" in pmap and not has_obi:
                has_obi = True
                out.append({"line_id": f"L-{idx:02d}B", "is_spot": False, "part_id": "PRT-OBI-OEM", "qty_per_set": 1})
        return out

    lines_a = _build_lines("standard")
    lines_b = _build_lines("economy")
    lines_c = _build_lines("premium")

    sell_a = int(round(target_sell_price))
    sell_b = max(500, int(round((target_sell_price - 120) / 10) * 10))
    sell_c = int(round((target_sell_price + 350) / 10) * 10)

    def _sum_setup(lns: list[dict[str, Any]]) -> float:
        return sum(float(pmap[l["part_id"]].get("setup_cost", 0.0)) for l in lns if l.get("part_id") in pmap)

    return {
        "A": {
            "label": "A：王道バランス",
            "recommend_reason": "ご指定条件に沿ったオリジナル化粧箱の標準バランス仕様",
            "sell_price": sell_a,
            "setup_sell_price": _sum_setup(lines_a),
            "lines": lines_a,
        },
        "B": {
            "label": "B：コスト攻め（短納期）",
            "recommend_reason": "白無地箱＋オリジナル帯で初期費圧縮・ご予算＆短納期を両立",
            "sell_price": sell_b,
            "setup_sell_price": _sum_setup(lines_b),
            "lines": lines_b,
        },
        "C": {
            "label": "C：品質・長期保存UP",
            "recommend_reason": "抗菌＋10年長期保存試験対応のハイグレード（生協・入札向け）",
            "sell_price": sell_c,
            "setup_sell_price": _sum_setup(lines_c),
            "lines": lines_c,
        },
    }


def recommend_cost_tips(
    lines: list[dict[str, Any]],
    sets: int,
    cost_tips: list[dict[str, Any]],
    category: str = "防災トイレ",
    prioritize_lt: bool = False,
) -> list[dict[str, Any]]:
    """予算オーバー時は実質1個削減額順、納期危険時はLT短縮優先で上位3ワザを返す。"""
    used = {str(l.get("part_id", "")) for l in lines}
    cands: list[dict[str, Any]] = []
    for t in cost_tips:
        if t.get("category") and category and t["category"] != category:
            continue
        if sets < int(t.get("min_qty", 0)):
            continue
        trigs = set(t.get("trigger_part_ids", []))
        if trigs and not (trigs & used):
            continue
        eff_delta = float(t.get("unit_cost_delta", 0)) + float(t.get("setup_fee_delta", 0)) / max(1, sets)
        cands.append({**t, "effective_unit_delta": round(eff_delta, 1)})
    if prioritize_lt:
        cands.sort(key=lambda x: (int(x.get("lead_time_delta_days", 0)), x["effective_unit_delta"]))
    else:
        cands.sort(key=lambda x: x["effective_unit_delta"])
    return cands[:3]


def calc_lot_tiers(
    plan: dict[str, Any],
    lots: list[int],
    delivery: dict[str, Any],
    parts_map: dict[str, dict[str, Any]],
    evidences: list[dict[str, Any]],
    fixed_fee_mode: str,
    target_margin_rate: float = 0.35,
    base_sets: int = 1000,
) -> list[dict[str, Any]]:
    """同じ構成のままロット数（500/1,000/3,000等）を変えた3段階見積を自動試算する。"""
    base_calc = calc_bom_plan(
        plan["lines"], base_sets, plan["sell_price"], plan.get("setup_sell_price"), fixed_fee_mode, delivery, parts_map, evidences
    )
    rows: list[dict[str, Any]] = []
    for lot in lots:
        c = calc_bom_plan(
            plan["lines"], lot, plan["sell_price"], plan.get("setup_sell_price"), fixed_fee_mode, delivery, parts_map, evidences
        )
        # 基準ロットとの原価差額を売価へ反映した参考売価（10円丸め）
        delta = c["amortized_cost_per_set"] - base_calc["amortized_cost_per_set"] if fixed_fee_mode == "amortized" else c["var_cost_per_set"] - base_calc["var_cost_per_set"]
        suggested_sell = max(500, int(round((float(plan["sell_price"]) + delta) / 10) * 10))
        repeat_sell = max(500, int(round((float(plan["sell_price"]) + (c["var_cost_per_set"] - base_calc["var_cost_per_set"])) / 10) * 10))
        severe_moq = any(w["is_dedicated"] and w["surplus_cost"] / max(1, lot) > c["var_cost_per_set"] * 0.25 for w in c["moq_warnings"])
        rows.append(
            {
                "lot": lot,
                "unit_price": suggested_sell,
                "repeat_unit_price": repeat_sell,
                "initial_fee": float(plan.get("setup_sell_price") or 0.0),
                "total_amount": suggested_sell * lot + (float(plan.get("setup_sell_price") or 0.0) if fixed_fee_mode == "separate" else 0.0),
                "severe_moq_jump": severe_moq,
                "delivery_warning": c["delivery_warning"],
                "internal_cost": c["amortized_cost_per_set"],
            }
        )
    return rows


# =========================================================================
# 4. 過去案最新単価再計算 ＆ 2系統部分マージ（core/oem_schema_store.py 相当）
# =========================================================================
def recalculate_past_proposal(
    proposal: dict[str, Any], parts_map: dict[str, dict[str, Any]]
) -> dict[str, Any]:
    """
    過去案の確定スナップショット（不変）と、現在の最新部材マスタ単価を比較再計算する（3分岐）。
    """
    plan_key = proposal.get("active_plan_key", "B")
    plan = proposal.get("plans", {}).get(plan_key) or next(iter(proposal.get("plans", {}).values()), {})
    sets = max(1, int(proposal.get("target_sets", 1000)))
    lines = plan.get("lines", [])

    orig_cost_per_set = 0.0
    latest_cost_per_set = 0.0
    badges: list[str] = []
    line_diffs: list[dict[str, Any]] = []

    for ln in lines:
        snap_cost_set = float(ln.get("snapshot_line_cost_per_set", 0.0))
        orig_cost_per_set += snap_cost_set
        if ln.get("is_spot"):
            latest_cost_per_set += snap_cost_set
            line_diffs.append({"name": ln.get("snapshot_name", "スポット"), "status": "spot", "diff": 0.0})
            continue

        pid = str(ln.get("part_id", ""))
        part = parts_map.get(pid)
        snap_basis = str(ln.get("snapshot_unit_basis", "pcs"))
        qty_per_set = float(ln.get("qty_per_set", 1))

        if not part:
            latest_cost_per_set += snap_cost_set
            badges.append(f"⚠️ 要確認（マスタ未登録：{ln.get('snapshot_name', pid)}）")
            line_diffs.append({"name": ln.get("snapshot_name", pid), "status": "missing", "diff": 0.0})
            continue

        status = part.get("status", "active")
        target_part = part
        note = ""

        if status in ("deprecated", "merged"):
            rep_id = str(part.get("replaced_by_part_id", ""))
            if rep_id and rep_id in parts_map and parts_map[rep_id].get("status") == "active":
                target_part = parts_map[rep_id]
                note = f"🔄 代替品（{target_part['name']}）で試算"
                badges.append(note)
            else:
                latest_cost_per_set += snap_cost_set
                note = f"⚠️ 要確認（廃盤・後継なし：{part['name']}）"
                badges.append(note)
                line_diffs.append({"name": part["name"], "status": "deprecated_no_rep", "diff": 0.0, "note": note})
                continue

        if str(target_part.get("unit_basis", "pcs")) != snap_basis:
            latest_cost_per_set += snap_cost_set
            note = f"⚠️ 要確認（単位変更：{target_part['name']}）"
            badges.append(note)
            line_diffs.append({"name": target_part["name"], "status": "unit_mismatch", "diff": 0.0, "note": note})
            continue

        # 最新単価で再計算
        if target_part.get("part_role") == "outer_carton":
            spu = max(1, int(target_part.get("sets_per_unit", 12)))
            t_qty = int(math.ceil(sets / spu))
        else:
            t_qty = int(math.ceil(sets * qty_per_set * (1.0 + float(target_part.get("loss_rate", 0.0)))))
        moq = int(target_part.get("moq", 0))
        b_qty = moq if (target_part.get("is_dedicated") and moq > 0 and t_qty < moq) else t_qty
        u_cost = _select_tier_unit_cost(target_part, b_qty)
        new_cost_set = (b_qty * u_cost) / sets
        latest_cost_per_set += new_cost_set
        line_diffs.append(
            {
                "name": target_part["name"],
                "status": "recalculated",
                "orig": round(snap_cost_set, 2),
                "latest": round(new_cost_set, 2),
                "diff": round(new_cost_set - snap_cost_set, 2),
                "note": note,
            }
        )

    return {
        "orig_cost_per_set": round(orig_cost_per_set, 2),
        "latest_cost_per_set": round(latest_cost_per_set, 2),
        "diff_per_set": round(latest_cost_per_set - orig_cost_per_set, 2),
        "badges": badges,
        "line_diffs": line_diffs,
    }


def merge_proposal_patch(
    proposals_store: dict[str, dict[str, Any]],
    proposal_id: str,
    patch: dict[str, Any],
    lane: str = "quote",
    expected_rev: int | None = None,
) -> dict[str, Any]:
    """
    quote_rev（見積）と schedule_rev（進行）の2系統部分マージ。
    同一案件を営業（quote）と生産管理（schedule）が同時編集しても衝突ゼロを保証する。
    """
    existing = copy.deepcopy(proposals_store.get(proposal_id, {}))
    rev_key = "quote_rev" if lane == "quote" else "schedule_rev"
    cur_rev = int(existing.get(rev_key, 0))
    if expected_rev is not None and existing and cur_rev != expected_rev:
        raise RuntimeError(f"競合検知({rev_key}): 期待rev={expected_rev} / 最新rev={cur_rev}")

    quote_fields = {
        "proposal_id", "proposal_kind", "customer_name", "title", "staff",
        "target_sets", "target_sell_price", "target_margin_rate",
        "fixed_fee_mode", "delivery", "active_plan_key", "plans",
        "lost_reasons", "lost_memo", "origin_catalog_prop_id",
    }
    schedule_fields = {"status", "submission_due", "schedule", "lost_reasons", "lost_memo"}
    allowed = quote_fields if lane == "quote" else schedule_fields

    for k, v in patch.items():
        if k in allowed:
            existing[k] = copy.deepcopy(v)
    if lane == "quote" and "status" in patch and not existing.get("status"):
        existing["status"] = patch["status"]

    existing[rev_key] = cur_rev + 1
    existing.setdefault("quote_rev", 1)
    existing.setdefault("schedule_rev", 1)
    existing["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    proposals_store[proposal_id] = existing
    return existing


# =========================================================================
# 5. 社外秘ホワイトリスト物理遮断＆出力（core/oem_client_exporter.py 相当）
# =========================================================================
def _normalize_customer_honorific(name: str) -> str:
    s = str(name or "").strip()
    if not s:
        return "御中"
    if s.endswith(("様", "御中", "殿")):
        return s
    return f"{s} 様"


def scan_client_leaks(text: str) -> list[str]:
    hits = CLIENT_LEAK_RE.findall(str(text or ""))
    return sorted(set(hits))


def build_client_payload(
    proposal: dict[str, Any],
    plan_calcs: dict[str, dict[str, Any]],
    parts_map: dict[str, dict[str, Any]],
    evidences: list[dict[str, Any]],
    include_lot_tiers: bool = True,
    master_lots: list[int] | None = None,
    suppress_severe_moq_lot: bool = True,
) -> dict[str, Any]:
    """
    完全ホワイトリスト方式で社外提示用Payloadのみを新規辞書として構築する。
    原価・粗利・setup_cost・cost_tips・lost_memo・file_ref_raw は一切読まない。
    """
    fixed_mode = str(proposal.get("fixed_fee_mode", "separate"))
    sets = int(proposal.get("target_sets", 1000))
    customer_disp = _normalize_customer_honorific(proposal.get("customer_name", ""))
    title_disp = str(proposal.get("title", "オリジナルOEMご提案")).strip()
    active_key = str(proposal.get("active_plan_key", "B"))
    delivery = proposal.get("delivery", {})

    # 社外表示名のNGワード検閲（1件でもヒットしたら即ブロック）
    for pk, plan in proposal.get("plans", {}).items():
        for ln in plan.get("lines", []):
            if ln.get("is_spot"):
                pub = str(ln.get("public_name") or ln.get("name") or "")
                leaks = scan_client_leaks(pub)
                if leaks:
                    raise ClientLeakError(
                        f"社外出力をブロックしました（{pk}案スポット部材『{pub}』に社外秘NG語 {leaks} を検出）。社外表示名を修正してください。"
                    )
        if fixed_mode == "separate" and plan.get("setup_sell_price") is None:
            raise ClientLeakError(
                f"社外出力をブロックしました（{pk}案の『初回初期費用（請求額）』が未入力です。原価への自動流用は禁止されています）。"
            )

    client_plans: list[dict[str, Any]] = []
    excluded_evidence_warnings: list[str] = []
    zip_evidence_files: list[dict[str, str]] = []
    seen_ev_ids: set[str] = set()

    for pk in ("A", "B", "C"):
        if pk not in proposal.get("plans", {}) or pk not in plan_calcs:
            continue
        p_raw = proposal["plans"][pk]
        calc = plan_calcs[pk]
        sell_p = int(round(float(p_raw.get("sell_price", 0))))
        initial_fee = int(round(float(p_raw.get("setup_sell_price") or 0))) if fixed_mode == "separate" else 0
        total_initial_amount = sell_p * sets + initial_fee

        # 仕様項目（社外表示名のみ）
        spec_by_group: dict[str, str] = {}
        for ld in calc.get("lines", []):
            if ld.get("part_role") == "outer_carton":
                continue
            grp = ld.get("alt_group") or ("spot" if ld.get("is_spot") else "other")
            pub_n = str(ld.get("public_name", ""))
            spec_by_group[grp] = f"{spec_by_group[grp]} ＋ {pub_n}" if grp in spec_by_group else pub_n

        # 試験書（client_ok / masked_required のみ。file_ref_raw は一切参照しない）
        ev_public_list: list[dict[str, str]] = []
        for ev in calc.get("matched_evidences", []):
            disc = ev.get("disclosure_level", "internal_only")
            if disc == "internal_only":
                continue
            eid = ev["evidence_id"]
            if disc == "masked_required":
                masked_ref = str(ev.get("file_ref_masked", "")).strip()
                if not masked_ref:
                    warn = f"⚠️ 黒塗り版未登録のため添付除外：{ev['title']}"
                    if warn not in excluded_evidence_warnings:
                        excluded_evidence_warnings.append(warn)
                    ev_public_list.append(
                        {
                            "title": ev["title"],
                            "note": f"{ev.get('public_note', '')}（試験実施済・黒塗り成績書は別途ご提出）",
                            "year": str(ev.get("tested_year", "")),
                        }
                    )
                    continue
                if eid not in seen_ev_ids:
                    seen_ev_ids.add(eid)
                    zip_evidence_files.append({"filename": f"02_試験書_{ev['title']}_黒塗り済.pdf", "ref": masked_ref})
            elif disc == "client_ok":
                pub_ref = str(ev.get("file_ref_masked", "")).strip()
                if pub_ref and eid not in seen_ev_ids:
                    seen_ev_ids.add(eid)
                    zip_evidence_files.append({"filename": f"02_試験書_{ev['title']}.pdf", "ref": pub_ref})
            ev_public_list.append(
                {
                    "title": ev["title"],
                    "note": str(ev.get("public_note", "")),
                    "year": str(ev.get("tested_year", "")),
                }
            )

        lead_days = int(calc.get("max_material_lt_days", 14)) + int(calc.get("labor_lt_days", 7)) + 4
        client_plans.append(
            {
                "key": pk,
                "label": str(p_raw.get("label", f"{pk}案")),
                "is_recommended": (pk == active_key),
                "recommend_reason": str(p_raw.get("recommend_reason", "")),
                "unit_price": sell_p,
                "initial_fee_price": initial_fee,
                "total_initial_amount": total_initial_amount,
                "lead_time_approx": f"ご発注後 約{lead_days}営業日",
                "specs": spec_by_group,
                "evidences": ev_public_list,
            }
        )

    # 差分がある仕様行だけ抽出
    group_labels = {
        "toilet_coagulant": "凝固剤",
        "toilet_box": "化粧箱・パッケージ",
        "toilet_obi": "オリジナル帯",
        "toilet_manual": "取扱説明書",
        "toilet_odor_bag": "防臭外袋",
        "spot": "追加仕様",
    }
    diff_rows: list[dict[str, Any]] = []
    for gk, glabel in group_labels.items():
        vals = [cp["specs"].get(gk, "—") for cp in client_plans]
        if len(set(vals)) > 1:
            diff_rows.append({"item": glabel, "values": vals})

    # ロット別3段階表（おすすめ1案のみ）
    lot_rows: list[dict[str, Any]] = []
    if include_lot_tiers and active_key in proposal.get("plans", {}):
        raw_lots = calc_lot_tiers(
            proposal["plans"][active_key],
            master_lots or [500, 1000, 3000],
            delivery,
            parts_map,
            evidences,
            fixed_mode,
            base_sets=sets,
        )
        for rl in raw_lots:
            if suppress_severe_moq_lot and rl["severe_moq_jump"]:
                lot_rows.append(
                    {
                        "lot": rl["lot"],
                        "price_text": "1,000個〜対応（小ロットは白無地箱＋帯仕様で対応可）",
                        "repeat_text": "—",
                    }
                )
            else:
                lot_rows.append(
                    {
                        "lot": rl["lot"],
                        "price_text": f"¥{rl['unit_price']:,} / 個",
                        "repeat_text": f"¥{rl['repeat_unit_price']:,} / 個",
                    }
                )

    delivery_note = (
        "※送料別途（倉庫渡し・着払い）"
        if delivery.get("mode") == "ex_works"
        else "※ご指定1拠点への一括納品送料を含みます（北海道・沖縄・離島・分納は別途御見積）"
    )

    payload = {
        "customer_display": customer_disp,
        "title": title_disp,
        "proposal_date": date.today().strftime("%Y年%m月%d日"),
        "staff": str(proposal.get("staff", "担当")),
        "sets": sets,
        "fixed_fee_mode": fixed_mode,
        "delivery_note": delivery_note,
        "plans": client_plans,
        "diff_rows": diff_rows,
        "lot_rows": lot_rows,
        "excluded_evidence_warnings": excluded_evidence_warnings,
        "zip_evidence_files": zip_evidence_files,
    }
    return payload


def render_client_a4_html(payload: dict[str, Any]) -> str:
    """印刷時はA4横3列、スマホ（<=768px）では縦1列カードへ折り返す2段CSSのA4企画提案書HTML。"""
    esc = html.escape
    cust = esc(payload["customer_display"])
    title = esc(payload["title"])
    pdate = esc(payload["proposal_date"])
    staff = esc(payload["staff"])
    sets = int(payload["sets"])
    fmode = payload["fixed_fee_mode"]

    cards_html: list[str] = []
    for cp in payload["plans"]:
        rec_badge = '<span class="rec">★ おすすめプラン</span>' if cp["is_recommended"] else ""
        if fmode == "separate":
            fee_block = f"""
            <div class="price-sub">初回初期費用（版代・型代等）：<strong>¥{cp['initial_fee_price']:,}</strong>（初回のみ）</div>
            <div class="price-tot">初回お見積り合計：¥{cp['total_initial_amount']:,}（{sets:,}個＋初期費用）</div>
            """
            unit_lbl = "本体単価（リピート単価・税別）"
        else:
            fee_block = f'<div class="price-sub">※初期版代・型代込み ／ {sets:,}個 合計 ¥{cp["total_initial_amount"]:,}</div>'
            unit_lbl = "ご提供単価（初期費込・税別）"

        ev_tags = "".join(f'<span class="ev-tag">🏅 {esc(e["title"])}</span>' for e in cp["evidences"])
        cards_html.append(
            f"""
            <div class="plan-card {'rec-card' if cp['is_recommended'] else ''}">
              <div class="plan-head"><span>{esc(cp['label'])}</span>{rec_badge}</div>
              <div class="unit-lbl">{unit_lbl}</div>
              <div class="price-main">¥{cp['unit_price']:,}<span class="per"> / 個</span></div>
              {fee_block}
              <div class="lt-line">目安納期：{esc(cp['lead_time_approx'])}</div>
              <div class="reason">{esc(cp['recommend_reason'])}</div>
              <div class="ev-wrap">{ev_tags}</div>
            </div>
            """
        )

    diff_ths = "".join(f"<th>{esc(cp['label'])}</th>" for cp in payload["plans"])
    diff_trs = ""
    for dr in payload["diff_rows"]:
        tds = "".join(f"<td>{esc(v)}</td>" for v in dr["values"])
        diff_trs += f"<tr><th>{esc(dr['item'])}</th>{tds}</tr>"

    lot_html = ""
    if payload["lot_rows"]:
        ltrs = "".join(
            f"<tr><td>{r['lot']:,} 個</td><td><strong>{esc(r['price_text'])}</strong></td><td>{esc(r['repeat_text'])}</td></tr>"
            for r in payload["lot_rows"]
        )
        lot_note = (
            "※初回のみ初期費用別途（2回目以降のリピートご発注時は初期費用不要で本体単価のみとなります）"
            if fmode == "separate"
            else "※初期費用按分込み単価です（2回目以降はリピート参考単価となります）"
        )
        lot_html = f"""
        <h3>■ ご参考：数量別 3段階お見積り（おすすめ案ベース）</h3>
        <table class="spec-tbl">
          <thead><tr><th>ご発注数量</th><th>初回ご提供単価（税別）</th><th>リピート参考単価</th></tr></thead>
          <tbody>{ltrs}</tbody>
        </table>
        <div class="note">{lot_note}</div>
        """

    all_evs = []
    seen_t = set()
    for cp in payload["plans"]:
        for e in cp["evidences"]:
            if e["title"] not in seen_t:
                seen_t.add(e["title"])
                all_evs.append(e)
    ev_rows = "".join(
        f"<li><strong>{esc(e['title'])}</strong>（実施年：{esc(e['year'])}）— {esc(e['note'])}</li>"
        for e in all_evs
    )

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{title}｜ご提案書</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; color: #0f172a; margin: 0; padding: 16px; background: #f8fafc; }}
  .sheet {{ max-width: 1080px; margin: 0 auto; background: #ffffff; border-top: 6px solid #0f766e; border-radius: 10px; padding: 24px 28px; box-shadow: 0 2px 12px rgba(15,23,42,.06); }}
  .top-bar {{ display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #e2e8f0; padding-bottom: 12px; margin-bottom: 18px; flex-wrap: wrap; gap: 8px; }}
  .cust {{ font-size: 16px; font-weight: 700; color: #0f766e; }}
  h1 {{ margin: 4px 0 0 0; font-size: 22px; }}
  .meta {{ font-size: 12px; color: #475569; text-align: right; }}
  .grid3 {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; margin-bottom: 18px; }}
  .plan-card {{ border: 1px solid #cbd5e1; border-radius: 10px; padding: 14px; background: #ffffff; }}
  .rec-card {{ border: 2px solid #0f766e; background: #f0fdfa; }}
  .plan-head {{ display: flex; justify-content: space-between; align-items: center; font-weight: 700; font-size: 15px; margin-bottom: 6px; }}
  .rec {{ background: #0f766e; color: #fff; font-size: 11px; padding: 2px 8px; border-radius: 999px; }}
  .unit-lbl {{ font-size: 11px; color: #64748b; }}
  .price-main {{ font-size: 28px; font-weight: 800; color: #0f172a; margin: 2px 0 6px; }}
  .price-main .per {{ font-size: 13px; font-weight: 600; color: #475569; }}
  .price-sub, .price-tot, .lt-line {{ font-size: 12px; color: #334155; margin-bottom: 3px; }}
  .reason {{ margin-top: 8px; padding: 8px; background: #ffffff; border-left: 3px solid #0f766e; font-size: 12px; color: #1e293b; border-radius: 4px; }}
  .ev-wrap {{ margin-top: 8px; display: flex; flex-wrap: wrap; gap: 4px; }}
  .ev-tag {{ font-size: 11px; background: #ecfdf5; color: #065f46; border: 1px solid #a7f3d0; padding: 2px 6px; border-radius: 6px; }}
  h3 {{ font-size: 14px; color: #0f766e; margin: 16px 0 8px; }}
  .spec-tbl {{ width: 100%; border-collapse: collapse; font-size: 12.5px; margin-bottom: 8px; }}
  .spec-tbl th, .spec-tbl td {{ border: 1px solid #cbd5e1; padding: 7px 10px; text-align: left; }}
  .spec-tbl thead th {{ background: #f1f5f9; }}
  .spec-tbl tbody th {{ background: #f8fafc; width: 18%; }}
  .note {{ font-size: 11.5px; color: #475569; margin-bottom: 12px; }}
  .ev-ul {{ margin: 4px 0 12px 18px; font-size: 12px; color: #334155; }}
  .print-btn {{ background: #0f766e; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; cursor: pointer; font-weight: 700; margin-bottom: 12px; }}
  @media screen and (max-width: 768px) {{
    body {{ padding: 8px; }}
    .sheet {{ padding: 14px; }}
    .grid3 {{ grid-template-columns: 1fr; }}
    .meta {{ text-align: left; }}
  }}
  @media print {{
    @page {{ size: A4 landscape; margin: 8mm; }}
    body {{ background: #fff; padding: 0; }}
    .sheet {{ box-shadow: none; padding: 10px; max-width: 100%; }}
    .print-btn {{ display: none; }}
    .grid3 {{ grid-template-columns: repeat(3, 1fr); }}
  }}
</style>
</head>
<body>
<div class="sheet">
  <button class="print-btn" onclick="window.print()">🖨️ A4横 PDF印刷</button>
  <div class="top-bar">
    <div>
      <div class="cust">{cust}</div>
      <h1>{title}（ご想定数量：{sets:,}セット）</h1>
    </div>
    <div class="meta">ご提案日：{pdate}<br/>担当：{staff}</div>
  </div>
  <div class="grid3">{"".join(cards_html)}</div>
  <h3>■ 仕様差分ハイライト（3案の違いが一目でわかるポイント）</h3>
  <table class="spec-tbl">
    <thead><tr><th>比較項目</th>{diff_ths}</tr></thead>
    <tbody>{diff_trs}</tbody>
  </table>
  {lot_html}
  {f'<h3>■ 提出可能な試験・仕様エビデンス</h3><ul class="ev-ul">{ev_rows}</ul>' if ev_rows else ''}
  <div class="note">{esc(payload["delivery_note"])} ／ 御見積有効期限：30日間</div>
</div>
</body>
</html>"""


def render_client_excel_bytes(payload: dict[str, Any]) -> bytes:
    """社外向け3案比較Excel（原価・粗利・社内ワザ完全除外・A4横印刷最適化）。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "3案比較ご提案書"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    head_fill = PatternFill("solid", fgColor="0F766E")
    sub_fill = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws["A1"] = f"{payload['customer_display']}　{payload['title']}（{payload['sets']:,}セット）"
    ws["A1"].font = Font(name="Yu Gothic", size=14, bold=True, color="0F172A")
    ws["A2"] = f"ご提案日：{payload['proposal_date']} ／ 担当：{payload['staff']}"
    ws["A2"].font = Font(name="Yu Gothic", size=10, color="475569")

    headers = ["項目"] + [cp["label"] for cp in payload["plans"]]
    for col_i, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=col_i, value=h)
        c.fill = head_fill
        c.font = Font(name="Yu Gothic", size=11, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr

    rows_data = [
        ["本体単価（税別）"] + [f"¥{cp['unit_price']:,}" for cp in payload["plans"]],
        ["初回初期費用（版代等）"] + [f"¥{cp['initial_fee_price']:,}" if payload["fixed_fee_mode"] == "separate" else "単価に含む" for cp in payload["plans"]],
        ["初回お見積り合計（税別）"] + [f"¥{cp['total_initial_amount']:,}" for cp in payload["plans"]],
        ["目安納期"] + [cp["lead_time_approx"] for cp in payload["plans"]],
        ["選定ポイント"] + [cp["recommend_reason"] for cp in payload["plans"]],
    ]
    for dr in payload["diff_rows"]:
        rows_data.append([dr["item"]] + dr["values"])

    for r_idx, rvals in enumerate(rows_data, 5):
        for c_idx, val in enumerate(rvals, 1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.font = Font(name="Yu Gothic", size=10, bold=(c_idx == 1))
            if c_idx == 1:
                c.fill = sub_fill
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.border = bdr

    ws.column_dimensions["A"].width = 24
    for col_ltr in ("B", "C", "D"):
        ws.column_dimensions[col_ltr].width = 30

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def render_client_follow_email(payload: dict[str, Any]) -> tuple[str, str]:
    subject = f"【ご提案】{payload['title']}（{payload['sets']:,}セット・3案比較）のご送付"
    lines = [
        f"{payload['customer_display']}",
        "",
        f"いつも大変お世話になっております。{payload['staff']}でございます。",
        f"ご相談いただきました「{payload['title']}（{payload['sets']:,}セット）」につきまして、",
        "ご予算・納期・仕様の異なる3案をご用意いたしました。",
        "",
    ]
    for cp in payload["plans"]:
        rec = " ★おすすめ" if cp["is_recommended"] else ""
        if payload["fixed_fee_mode"] == "separate":
            fee_txt = f" ／ 初回初期費用 ¥{cp['initial_fee_price']:,}（初回のみ・リピート時は本体単価のみ）"
        else:
            fee_txt = "（初期版代・型代込み）"
        lines.append(f"■ {cp['label']}{rec}")
        lines.append(f"  ・本体単価：¥{cp['unit_price']:,} / 個{fee_txt}")
        lines.append(f"  ・目安納期：{cp['lead_time_approx']}")
        lines.append(f"  ・ポイント：{cp['recommend_reason']}")
        lines.append("")
    lines.extend(
        [
            "詳細は添付のご提案書（A4 HTML / 比較Excel）をご覧くださいませ。",
            payload["delivery_note"],
            "ご希望の方向性やサンプルのご要望がございましたら、お気軽にお申し付けください。",
            "",
            f"引き続きよろしくお願い申し上げます。（担当：{payload['staff']}）",
        ]
    )
    return subject, "\n".join(lines)


def render_client_zip_bytes(payload: dict[str, Any]) -> bytes:
    """遅延提出一式ZIP（A4 HTML＋3案Excel＋社外OK/黒塗り済試験書ダミーPDFのみ）。"""
    html_str = render_client_a4_html(payload)
    xlsx_bytes = render_client_excel_bytes(payload)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"00_A4企画提案書_{payload['title'][:20]}.html", html_str.encode("utf-8"))
        zf.writestr(f"01_3案比較提案書_{payload['title'][:20]}.xlsx", xlsx_bytes)
        for evf in payload.get("zip_evidence_files", []):
            # ダミーPDFプレースホルダ（本番はDriveからfile_ref_maskedを取得）
            zf.writestr(evf["filename"], f"%PDF-1.4\n% {evf['filename']} ({evf['ref']})\n".encode("utf-8"))
    return buf.getvalue()


# =========================================================================
# 6. 2層危険締切ボード・ゾンビ自動退避・催促＆朝チャット生成
# =========================================================================
def build_schedule_board(
    proposals: dict[str, dict[str, Any]], base_date: date | None = None
) -> dict[str, list[dict[str, Any]]]:
    today = base_date or date.today()
    sub_active: list[dict[str, Any]] = []
    sub_zombie: list[dict[str, Any]] = []
    in_prog: list[dict[str, Any]] = []

    for pid, prop in proposals.items():
        st_code = prop.get("status", "draft")
        if st_code == "submission_due":
            sd = prop.get("submission_due", {})
            d_str = str(sd.get("date", ""))
            if not d_str:
                continue
            due_d = date.fromisoformat(d_str)
            diff = (due_d - today).days
            rec = {
                "proposal_id": pid,
                "customer_name": prop.get("customer_name", ""),
                "title": prop.get("title", ""),
                "staff": prop.get("staff", ""),
                "due_date": d_str,
                "days_left": diff,
                "note": sd.get("note", ""),
                "level": "danger" if diff <= 0 else ("warn" if diff <= 3 else "ok"),
            }
            if diff < -7 and not sd.get("done"):
                sub_zombie.append(rec)
            elif not sd.get("done"):
                sub_active.append(rec)
        elif st_code == "in_progress":
            sched = prop.get("schedule", {})
            for ms in sched.get("milestones", []):
                if ms.get("done"):
                    continue
                due_d = date.fromisoformat(ms["due_date"])
                diff = (due_d - today).days
                in_prog.append(
                    {
                        "proposal_id": pid,
                        "ms_id": ms["ms_id"],
                        "customer_name": prop.get("customer_name", ""),
                        "title": prop.get("title", ""),
                        "staff": prop.get("staff", ""),
                        "ms_name": ms["name"],
                        "due_date": ms["due_date"],
                        "days_left": diff,
                        "ball": ms.get("ball", "self"),
                        "level": "client" if ms.get("ball") == "client" else ("danger" if diff <= 0 else ("warn" if diff <= 3 else "ok")),
                    }
                )

    sub_active.sort(key=lambda x: x["days_left"])
    sub_zombie.sort(key=lambda x: x["days_left"])
    in_prog.sort(key=lambda x: x["days_left"])
    return {"submission_active": sub_active, "submission_zombie": sub_zombie, "in_progress": in_prog}


def build_client_nudge_email(customer_name: str, title: str, ms_name: str, due_date: str, staff: str) -> str:
    cust = _normalize_customer_honorific(customer_name)
    return (
        f"{cust}\n\n"
        f"いつも大変お世話になっております。{staff}でございます。\n"
        f"進行中の「{title}」につきまして、ご希望納期に間に合わせるため\n"
        f"『{ms_name}』の目安期限が【{due_date}】となっております。\n\n"
        f"お忙しいところ恐縮ですが、現在のご確認状況をお知らせいただけますと幸いです。\n"
        f"何かご不明点や調整のご希望がございましたら、いつでもお申し付けください。\n\n"
        f"引き続きよろしくお願い申し上げます。（担当：{staff}）"
    )


def build_morning_chat_reminder(board: dict[str, list[dict[str, Any]]], base_date: date | None = None) -> str:
    today_s = (base_date or date.today()).strftime("%m/%d")
    lines = [f"【📅 OEM案件・今週の締切リマインド（{today_s}）】"]
    if board["submission_active"]:
        lines.append("\n⭐ 提出締切あり商談")
        for r in board["submission_active"][:5]:
            mark = "🔴" if r["days_left"] <= 0 else ("🟠" if r["days_left"] <= 3 else "🟡")
            lines.append(f"{mark} {r['due_date']}（あと{r['days_left']}日）｜{r['customer_name']}『{r['title']}』：{r['note']}（担当:{r['staff']}）")
    if board["in_progress"]:
        lines.append("\n🚀 受注・進行中マイルストーン（直近）")
        for r in board["in_progress"][:8]:
            if r["ball"] == "client":
                lines.append(f"📩 [先方ボール] {r['due_date']}｜{r['customer_name']}『{r['ms_name']}』（担当:{r['staff']}→催促確認）")
            else:
                mark = "🔴" if r["days_left"] <= 0 else ("🟠" if r["days_left"] <= 3 else "🟢")
                lines.append(f"{mark} {r['due_date']}（あと{r['days_left']}日）｜{r['customer_name']}『{r['ms_name']}』（担当:{r['staff']}）")
    return "\n".join(lines)


# =========================================================================
# 7. 初期サンプル案件（タブ2・タブ3を初見でフル体験できる5件）
# =========================================================================
def build_default_proposals(master_bundle: dict[str, Any], evidences: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    pmap = _parts_index(master_bundle)
    today = date.today()
    plans_1000 = generate_three_bom_plans("RCP-TOILET-50", 1000, 1600, 0.35, master_bundle)

    # スナップショット付与ヘルパー
    def _attach_snapshots(plans: dict[str, Any], sets: int, delivery: dict[str, Any]) -> dict[str, Any]:
        out = copy.deepcopy(plans)
        for pk, pl in out.items():
            c = calc_bom_plan(pl["lines"], sets, pl["sell_price"], pl.get("setup_sell_price"), "separate", delivery, pmap, evidences)
            for raw_ln, det in zip(pl["lines"], c["lines"]):
                raw_ln["snapshot_name"] = det["name"]
                raw_ln["snapshot_unit_basis"] = pmap.get(raw_ln.get("part_id", ""), {}).get("unit_basis", "pcs")
                raw_ln["snapshot_unit_cost"] = det["unit_cost"]
                raw_ln["snapshot_setup_cost"] = det["setup_cost"]
                raw_ln["snapshot_total_qty"] = det["total_qty"]
                raw_ln["snapshot_line_cost_per_set"] = det["line_cost_per_set"]
        return out

    deliv_std = {"mode": "per_carton", "rate": 900.0, "max_cartons_per_truck": 100, "fallback_sets_per_carton": 12}
    snapped_1000 = _attach_snapshots(plans_1000, 1000, deliv_std)

    # 進行中案件の逆算スケジュール
    sched_inprog = calc_reverse_schedule(today + timedelta(days=28), 14, 7, today)
    sched_inprog["milestones"][0]["done"] = True
    sched_inprog["milestones"][1]["ball"] = "client"
    sched_inprog["milestones"][1]["due_date"] = (today + timedelta(days=2)).isoformat()
    sched_inprog["milestones"].append(
        {"ms_id": "MS-C1", "name": "抗菌試験成績書PDFを先方へメール提出", "due_date": (today + timedelta(days=1)).isoformat(), "ball": "self", "done": False, "custom": True}
    )

    # 過去成約案件（旧凝固剤 PRT-COAG-OLD を含む → タブ2で代替品＆値上げ差額デモ）
    old_lines = [
        {"line_id": "L-1", "is_spot": False, "part_id": "PRT-COAG-OLD", "qty_per_set": 50, "snapshot_name": "旧・凝固剤X（廃盤）", "snapshot_unit_basis": "pcs", "snapshot_unit_cost": 7.5, "snapshot_setup_cost": 0, "snapshot_total_qty": 51000, "snapshot_line_cost_per_set": 382.5},
        {"line_id": "L-2", "is_spot": False, "part_id": "PRT-BAG-BLK", "qty_per_set": 50, "snapshot_name": "黒色処理袋", "snapshot_unit_basis": "pcs", "snapshot_unit_cost": 3.8, "snapshot_setup_cost": 0, "snapshot_total_qty": 51000, "snapshot_line_cost_per_set": 193.8},
        {"line_id": "L-3", "is_spot": False, "part_id": "PRT-BOX-WHT", "qty_per_set": 1, "snapshot_name": "白無地箱（汎用）", "snapshot_unit_basis": "pcs", "snapshot_unit_cost": 60.0, "snapshot_setup_cost": 0, "snapshot_total_qty": 1000, "snapshot_line_cost_per_set": 60.0},
        {"line_id": "L-4", "is_spot": False, "part_id": "PRT-OBI-OEM", "qty_per_set": 1, "snapshot_name": "特注オリジナル帯", "snapshot_unit_basis": "pcs", "snapshot_unit_cost": 20.0, "snapshot_setup_cost": 10000, "snapshot_total_qty": 1000, "snapshot_line_cost_per_set": 20.0},
        {"line_id": "L-5", "is_spot": False, "part_id": "PRT-LAB-OBI", "qty_per_set": 1, "snapshot_name": "アッセンブリ工賃", "snapshot_unit_basis": "set", "snapshot_unit_cost": 108.0, "snapshot_setup_cost": 0, "snapshot_total_qty": 1000, "snapshot_line_cost_per_set": 108.0},
    ]

    return {
        "OEM-202612-001": {
            "proposal_id": "OEM-202612-001",
            "proposal_kind": "bom",
            "status": "submission_due",
            "quote_rev": 2,
            "schedule_rev": 1,
            "customer_name": "〇〇自治体様",
            "title": "オリジナル防災トイレ50回分",
            "staff": "水原",
            "target_sets": 1000,
            "target_sell_price": 1600,
            "target_margin_rate": 0.35,
            "fixed_fee_mode": "separate",
            "delivery": deliv_std,
            "active_plan_key": "B",
            "plans": snapped_1000,
            "lost_reasons": [],
            "lost_memo": "",
            "submission_due": {"date": (today + timedelta(days=2)).isoformat(), "note": "サンプル＋3案見積書提出", "done": False},
            "schedule": {
                "final_delivery_date": (today + timedelta(days=34)).isoformat(),
                "milestones": [],
                "part_procurement": [],
            },
            "updated_at": "2026-12-28 15:00:00",
        },
        "OEM-202611-002": {
            "proposal_id": "OEM-202611-002",
            "proposal_kind": "bom",
            "status": "in_progress",
            "quote_rev": 3,
            "schedule_rev": 2,
            "customer_name": "関西生活協同組合様",
            "title": "生協オリジナル防災トイレ50回（白無地＋帯）",
            "staff": "水原",
            "target_sets": 1500,
            "target_sell_price": 1520,
            "target_margin_rate": 0.35,
            "fixed_fee_mode": "separate",
            "delivery": deliv_std,
            "active_plan_key": "B",
            "plans": snapped_1000,
            "lost_reasons": [],
            "lost_memo": "",
            "submission_due": {"date": "", "note": "", "done": True},
            "schedule": {
                "final_delivery_date": sched_inprog["final_delivery_date"],
                "milestones": sched_inprog["milestones"],
                "part_procurement": [
                    {"part_id": "PRT-COAG-B", "name": "汎用凝固剤B", "status": "secured", "eta_date": ""},
                    {"part_id": "PRT-BOX-WHT", "name": "白無地箱（汎用）", "status": "ordered", "eta_date": (today + timedelta(days=6)).isoformat()},
                    {"part_id": "PRT-OBI-OEM", "name": "特注オリジナル帯", "status": "to_order", "eta_date": ""},
                ],
            },
            "updated_at": "2026-12-27 11:30:00",
        },
        "OEM-202611-003": {
            "proposal_id": "OEM-202611-003",
            "proposal_kind": "bom",
            "status": "submission_due",
            "quote_rev": 1,
            "schedule_rev": 1,
            "customer_name": "テスト商事様（10日放置デモ）",
            "title": "ノベルティ防災トイレ30回分",
            "staff": "佐藤",
            "target_sets": 500,
            "target_sell_price": 1280,
            "target_margin_rate": 0.35,
            "fixed_fee_mode": "amortized",
            "delivery": deliv_std,
            "active_plan_key": "B",
            "plans": snapped_1000,
            "lost_reasons": [],
            "lost_memo": "",
            "submission_due": {"date": (today - timedelta(days=10)).isoformat(), "note": "概算見積提出（7日超過自動退避デモ）", "done": False},
            "schedule": {"final_delivery_date": "", "milestones": [], "part_procurement": []},
            "updated_at": "2026-12-10 09:00:00",
        },
        "OEM-202606-004": {
            "proposal_id": "OEM-202606-004",
            "proposal_kind": "bom",
            "status": "completed",
            "quote_rev": 4,
            "schedule_rev": 3,
            "customer_name": "大手不動産管理様",
            "title": "マンション備蓄用50回トイレ（旧凝固剤仕様）",
            "staff": "水原",
            "target_sets": 1000,
            "target_sell_price": 1480,
            "target_margin_rate": 0.36,
            "fixed_fee_mode": "separate",
            "delivery": deliv_std,
            "active_plan_key": "B",
            "plans": {"B": {"label": "B：コスト攻め", "recommend_reason": "白無地箱＋オリジナル帯で成約", "sell_price": 1480, "setup_sell_price": 10000, "lines": old_lines}},
            "lost_reasons": [],
            "lost_memo": "",
            "submission_due": {"date": "", "note": "", "done": True},
            "schedule": {"final_delivery_date": "2026-08-20", "milestones": [], "part_procurement": []},
            "updated_at": "2026-08-20 17:00:00",
        },
        "OEM-202609-005": {
            "proposal_id": "OEM-202609-005",
            "proposal_kind": "bom",
            "status": "lost",
            "quote_rev": 2,
            "schedule_rev": 1,
            "customer_name": "東北ホームセンター様",
            "title": "店頭PB防災トイレ50回（特注箱）",
            "staff": "高橋",
            "target_sets": 1000,
            "target_sell_price": 1500,
            "target_margin_rate": 0.35,
            "fixed_fee_mode": "amortized",
            "delivery": deliv_std,
            "active_plan_key": "A",
            "plans": snapped_1000,
            "lost_reasons": ["価格NG", "納期NG"],
            "lost_memo": "特注箱MOQ3,000買切で予算¥1,500に届かず。次回は白無地箱＋帯でリベンジ予定。",
            "submission_due": {"date": "", "note": "", "done": True},
            "schedule": {"final_delivery_date": "", "milestones": [], "part_procurement": []},
            "updated_at": "2026-09-18 14:20:00",
        },
    }


# =========================================================================
# 8. Streamlit UI（3タブ固定 ＋ 右上 ⚙️ マスタ・試験DB）
# =========================================================================
def _init_state() -> None:
    if "oem3_init" not in st.session_state:
        mb = build_default_master_bundle()
        evs = build_default_evidences()
        props = build_default_proposals(mb, evs)
        st.session_state["oem3_master"] = mb
        st.session_state["oem3_evidences"] = evs
        st.session_state["oem3_proposals"] = props
        st.session_state["oem3_active_prop_id"] = "OEM-202612-001"
        st.session_state["oem3_staff"] = "水原"
        st.session_state["oem3_show_master"] = False
        st.session_state["oem3_puzzle_mode"] = "🧪 部材BOM（オリジナル品）"
        st.session_state["oem3_set_cart"] = [
            {"sku": "AST-LED01", "name": "乾電池式コンパクトLEDランタン", "cost": 480.0, "sell": 1100.0, "qty": 1, "is_bom": False, "base_lot": 0},
            {"sku": "AST-BLK02", "name": "静音アルミブランケット", "cost": 165.0, "sell": 420.0, "qty": 1, "is_bom": False, "base_lot": 0},
        ]
        st.session_state["oem3_set_lots"] = 1000
        st.session_state["oem3_lost_dialog_pid"] = None
        st.session_state["oem3_init"] = True


@st.dialog("📦 見送り理由の記録（2タップで資産化）")
def _lost_reason_dialog(prop_id: str) -> None:
    prop = st.session_state["oem3_proposals"].get(prop_id)
    if not prop:
        return
    st.caption(f"対象案件：{prop.get('customer_name')} ／ {prop.get('title')}")
    reasons = st.pills("① 見送り理由を選択（複数OK・必須）", LOST_REASON_OPTIONS, selection_mode="multi", default=prop.get("lost_reasons", []))
    memo = st.text_input("② ひとことメモ（任意・次回リベンジのヒント）", value=prop.get("lost_memo", ""), placeholder="例：先方予算¥1,400で届かず。白無地箱＋帯なら通った")
    c1, c2 = st.columns(2)
    if c1.button("📦 見送りとして保存", type="primary", use_container_width=True, disabled=not reasons):
        merge_proposal_patch(
            st.session_state["oem3_proposals"],
            prop_id,
            {"status": "lost", "lost_reasons": list(reasons or []), "lost_memo": memo},
            lane="schedule",
        )
        st.session_state["oem3_lost_dialog_pid"] = None
        st.toast("見送り理由を記録しました（タブ2からいつでも掘り出せます！）")
        st.rerun()
    if c2.button("キャンセル", use_container_width=True):
        st.session_state["oem3_lost_dialog_pid"] = None
        st.rerun()


def _render_master_screen() -> None:
    st.markdown("### ⚙️ マスタ・試験DB・6本JSONヘルスチェック（管理エリア）")
    if st.button("← 見積・スケジュール画面へ戻る", type="primary"):
        st.session_state["oem3_show_master"] = False
        st.rerun()

    t1, t2, t3 = st.tabs(["🔩 部材単価マスタ（ライブ連動）", "🏅 試験DB（原本／黒塗り分離）", "🩺 6本JSONヘルスチェック"])
    mb = st.session_state["oem3_master"]

    with t1:
        st.info("💡 ここで部材単価を変更すると、**タブ2『過去案・勝ちレシピ』の「最新単価再計算（±¥〇〇）」がリアルタイムで変化**します！ぜひ凝固剤Sや白無地箱の単価をいじって確認してみてください。")
        for p in mb["parts"]:
            if p["status"] != "active":
                continue
            with st.container(border=True):
                c1, c2, c3, c4 = st.columns([3.2, 1.5, 1.5, 1.5])
                c1.markdown(f"**{p['name']}** `{p['part_id']}`\n\nロール:`{p['tier_role']}` / MOQ:`{p['moq']:,}` / 特注:`{'はい' if p['is_dedicated'] else 'いいえ'}`")
                base_t = p["tier_prices"][1] if len(p["tier_prices"]) > 1 else p["tier_prices"][0]
                new_u = c2.number_input("主力ロット単価(¥)", value=float(base_t["unit_cost"]), step=1.0, key=f"mu_{p['part_id']}")
                new_lt = c3.number_input("LT(日)", value=int(p["lead_time_days"]), step=1, key=f"mlt_{p['part_id']}")
                new_set = c4.number_input("固定費(¥)", value=int(p["setup_cost"]), step=5000, key=f"mset_{p['part_id']}")
                base_t["unit_cost"] = new_u
                p["lead_time_days"] = int(new_lt)
                p["setup_cost"] = int(new_set)

    with t2:
        st.caption("`file_ref_raw`（社内原本）と `file_ref_masked`（黒塗り済・社外提出用）を物理分離しています。`masked_required` で黒塗り版が空の試験書はZIP添付から自動除外されます。")
        for ev in st.session_state["oem3_evidences"]:
            with st.container(border=True):
                c1, c2 = st.columns([3, 2])
                c1.markdown(
                    f"**{ev['title']}** (`{ev['evidence_id']}`)\n\n"
                    f"範囲：`{ev['evidence_scope']}` ／ 対象：`{ev['target_part_ids']}` ／ 必須ペア：`{ev['required_co_part_ids']}` ／ 開示区分：**`{ev['disclosure_level']}`**"
                )
                new_masked = c2.text_input(
                    "黒塗り済・社外用ファイル参照（空欄だとmasked_requiredは添付除外）",
                    value=str(ev.get("file_ref_masked", "")),
                    key=f"evmask_{ev['evidence_id']}",
                )
                ev["file_ref_masked"] = new_masked

    with t3:
        st.markdown("#### 🩺 柱②スタジオ 6本JSON 接続ヘルスチェック（ダミー模擬）")
        health_rows = [
            {"区分": "企画カタログ", "ファイル名": "proposal_ai_catalog.json", "状態": "🟢 接続OK・書込可", "更新方式": "既存file_id上書き専用"},
            {"区分": "企画カタログ", "ファイル名": "rep_catalogs.json", "状態": "🟢 接続OK・書込可", "更新方式": "営業キー部分マージ"},
            {"区分": "企画カタログ", "ファイル名": "catalog_sent_history.json", "状態": "🟢 接続OK・書込可", "更新方式": "追記マージ"},
            {"区分": "OEMパズル", "ファイル名": "oem_parts_and_recipes.json", "状態": "🟢 接続OK・書込可", "更新方式": "セクション別部分マージ"},
            {"区分": "OEMパズル", "ファイル名": "oem_spec_evidence.json", "状態": "🟢 接続OK・書込可", "更新方式": "原本/黒塗り分離管理"},
            {"区分": "OEMパズル", "ファイル名": "oem_proposals.json", "状態": "🟢 接続OK・書込可", "更新方式": "quote_rev/schedule_rev 2系統"},
        ]
        st.table(health_rows)


def _render_tab1_puzzle() -> None:
    mb = st.session_state["oem3_master"]
    pmap = _parts_index(mb)
    evs = st.session_state["oem3_evidences"]
    props = st.session_state["oem3_proposals"]

    st.caption("💻 見積・BOMパズル編集はPC推奨（締切確認・過去案・A4プレビューはスマホ375px対応済み）")

    m_col1, m_col2 = st.columns([2.2, 2.8])
    mode = m_col1.pills(
        "パズルモード",
        ["🧪 部材BOM（オリジナル品）", "🎒 防災セット組み"],
        default=st.session_state["oem3_puzzle_mode"],
        label_visibility="collapsed",
    )
    if mode:
        st.session_state["oem3_puzzle_mode"] = mode

    if st.session_state["oem3_puzzle_mode"] == "🎒 防災セット組み":
        _render_set_puzzle_submode(mb)
        return

    # 案件切替・新規
    prop_ids = list(props.keys())
    cur_pid = st.session_state["oem3_active_prop_id"]
    if cur_pid not in props:
        cur_pid = prop_ids[0]
        st.session_state["oem3_active_prop_id"] = cur_pid

    sel_pid = m_col2.selectbox(
        "編集中案件",
        prop_ids,
        index=prop_ids.index(cur_pid),
        format_func=lambda pid: f"{STATUS_LABELS.get(props[pid]['status'], '')} {props[pid]['customer_name']}｜{props[pid]['title']}（{props[pid]['target_sets']:,}個）",
        label_visibility="collapsed",
    )
    if sel_pid != cur_pid:
        st.session_state["oem3_active_prop_id"] = sel_pid
        st.rerun()

    prop = props[sel_pid]

    # 案件条件バー
    with st.container(border=True):
        c1, c2, c3, c4, c5 = st.columns([1.8, 2.0, 1.0, 1.0, 1.3])
        prop["customer_name"] = c1.text_input("提案先会社名", value=prop["customer_name"], key=f"pcust_{sel_pid}")
        prop["title"] = c2.text_input("案件名", value=prop["title"], key=f"ptit_{sel_pid}")
        prop["target_sets"] = int(c3.number_input("数量(セット)", min_value=50, value=int(prop["target_sets"]), step=100, key=f"psets_{sel_pid}"))
        prop["target_sell_price"] = int(c4.number_input("目標売価(¥)", min_value=300, value=int(prop["target_sell_price"]), step=50, key=f"psell_{sel_pid}"))
        def_d = date.fromisoformat(prop["schedule"]["final_delivery_date"]) if prop.get("schedule", {}).get("final_delivery_date") else (date.today() + timedelta(days=34))
        fin_d = c5.date_input("希望納期", value=def_d, key=f"pfdate_{sel_pid}")
        prop["schedule"]["final_delivery_date"] = fin_d.isoformat()

    # 折りたたみ：逆算・自動3案ジェネレーター
    with st.expander("⚡ 逆算・自動3案ジェネレーター（『〇〇円で1,000個』→ A/B/C 一括生成）", expanded=True):
        gc1, gc2, gc3 = st.columns([2.2, 1.2, 1.6])
        rec_opts = {r["recipe_id"]: r["name"] for r in mb["base_recipes"]}
        chosen_rec = gc1.selectbox("ベースレシピ", list(rec_opts.keys()), format_func=lambda x: rec_opts[x], label_visibility="collapsed")
        prop["target_margin_rate"] = gc2.slider("目標粗利率(%)", 20, 55, int(round(prop["target_margin_rate"] * 100)), key=f"pmar_{sel_pid}") / 100.0
        if gc3.button("✨ A / B / C 3案を自動生成", type="primary", use_container_width=True):
            prop["plans"] = generate_three_bom_plans(chosen_rec, prop["target_sets"], prop["target_sell_price"], prop["target_margin_rate"], mb)
            prop["active_plan_key"] = "A"
            st.toast("A（王道）・B（コスト攻め）・C（品質UP）の3案を自動生成しました！")
            st.rerun()

    # 全案計算
    plan_calcs: dict[str, dict[str, Any]] = {}
    for pk, pl in prop["plans"].items():
        plan_calcs[pk] = calc_bom_plan(
            pl["lines"],
            prop["target_sets"],
            pl["sell_price"],
            pl.get("setup_sell_price"),
            prop["fixed_fee_mode"],
            prop["delivery"],
            pmap,
            evs,
            final_delivery_date=fin_d,
        )

    # 3案横並びミニ比較バー
    mcols = st.columns(len(plan_calcs))
    for idx, (pk, calc) in enumerate(plan_calcs.items()):
        pl = prop["plans"][pk]
        is_act = pk == prop["active_plan_key"]
        margin_show = calc["repeat_margin_rate"] if prop["fixed_fee_mode"] == "separate" else calc["amortized_margin_rate"]
        lt_bad = bool(calc["schedule_preview"] and calc["schedule_preview"]["is_past_due_order"])
        with mcols[idx]:
            with st.container(border=True):
                st.markdown(f"**{'★ ' if is_act else ''}{pl['label']}**")
                st.markdown(f"売価 **¥{int(pl['sell_price']):,}** ／ 粗利率 **{margin_show*100:.1f}%** {'🟢' if margin_show >= prop['target_margin_rate'] else '🟠'}")
                tags = []
                if calc["moq_warnings"]:
                    tags.append("⚠️MOQ買切")
                if lt_bad:
                    tags.append("🔥納期危険")
                if any(e["evidence_id"] == "EV-10YR-TOILET" for e in calc["matched_evidences"]):
                    tags.append("🏅10年保存◎")
                st.caption(" ".join(tags) if tags else "🟢 MOQ・納期クリア")
                if st.button(f"{'編集中' if is_act else f'{pk}案を開く'}", key=f"sw_{sel_pid}_{pk}", use_container_width=True, type="primary" if is_act else "secondary"):
                    prop["active_plan_key"] = pk
                    st.rerun()

    ak = prop["active_plan_key"] if prop["active_plan_key"] in prop["plans"] else next(iter(prop["plans"]))
    active_plan = prop["plans"][ak]
    active_calc = plan_calcs[ak]

    # 左右2ペイン（左58%：構成パズル / 右42%：粗利2指標・納期・ワザ・出力）
    left, right = st.columns([5.8, 4.2], gap="medium")

    with left:
        st.markdown(f"#### 🧩 構成パズル（{active_plan['label']}）")
        sp_c1, sp_c2 = st.columns(2)
        active_plan["sell_price"] = int(sp_c1.number_input("この案の提案売価(¥/個)", min_value=300, value=int(active_plan["sell_price"]), step=20, key=f"ps_{sel_pid}_{ak}"))
        if prop["fixed_fee_mode"] == "separate":
            cur_ss = active_plan.get("setup_sell_price")
            ss_val = sp_c2.number_input("初回初期費用・請求額(¥)", min_value=0, value=int(cur_ss or 0), step=5000, key=f"pss_{sel_pid}_{ak}")
            active_plan["setup_sell_price"] = float(ss_val)
        else:
            sp_c2.metric("固定費合計（単価按分）", f"¥{int(active_calc['setup_cost_total']):,}", f"¥{active_calc['setup_cost_per_set']:.1f}/個")

        # 部材行一覧（差し替え・削除可能）
        rm_idx = None
        for i, (raw_ln, det) in enumerate(zip(active_plan["lines"], active_calc["lines"])):
            with st.container(border=True):
                rc1, rc2, rc3, rc4 = st.columns([3.3, 1.0, 1.3, 0.6])
                if raw_ln.get("is_spot"):
                    rc1.markdown(f"**🆕 [スポット] {det['public_name']}**\n\n社内メモ：{det['internal_memo'] or 'なし'}")
                else:
                    rc1.markdown(f"**{det['name']}**\n\n総手配:`{det['total_qty']:,}` / LT:`{det['lead_time_days']}日` / 単価:`¥{det['unit_cost']:g}`")
                new_q = rc2.number_input("入数", min_value=1, value=int(raw_ln.get("qty_per_set", 1)), step=1, key=f"lq_{sel_pid}_{ak}_{i}", label_visibility="collapsed")
                raw_ln["qty_per_set"] = int(new_q)
                rc3.markdown(f"**¥{det['line_cost_per_set']:.1f}**/個")
                if rc4.button("✕", key=f"lrm_{sel_pid}_{ak}_{i}"):
                    rm_idx = i
                if det["moq_alert"]:
                    st.warning(det["moq_alert"])
        if rm_idx is not None:
            active_plan["lines"].pop(rm_idx)
            st.rerun()

        # マスタ部材追加 ＆ スポット部材1行追加（社外表示名/社内メモ分離）
        a1, a2 = st.columns(2)
        with a1.popover("➕ マスタ部材を追加", use_container_width=True):
            act_parts = [p for p in mb["parts"] if p["status"] == "active"]
            add_pid = st.selectbox("追加する部材", [p["part_id"] for p in act_parts], format_func=lambda x: f"{pmap[x]['name']} (LT{pmap[x]['lead_time_days']}日)")
            add_qty = st.number_input("1セット入数", min_value=1, value=1, step=1, key="add_m_qty")
            if st.button("追加する", type="primary", key="btn_add_m"):
                active_plan["lines"].append({"line_id": f"L-{len(active_plan['lines'])+1}", "is_spot": False, "part_id": add_pid, "qty_per_set": int(add_qty)})
                st.rerun()

        with a2.popover("🆕 スポット部材を1行追加（社外秘ブロック実験OK）", use_container_width=True):
            st.caption("試しに社外表示名へ『〇〇工場 原価40円』と入れて出力ボタンを押すと、物理ブロックを体感できます！")
            sp_pub = st.text_input("社外表示名（企画書に出る名前）", placeholder="例：オリジナル防災ステッカー")
            sp_memo = st.text_input("社内メモ（仕入先・原価メモ／社外非出力）", placeholder="例：〇〇印刷・特値交渉済")
            sp_c = st.number_input("単価(¥)", min_value=0.0, value=35.0, step=5.0)
            sp_s = st.number_input("版代等固定費(¥)", min_value=0, value=10000, step=5000)
            if st.button("スポット行を追加", type="primary", key="btn_add_sp"):
                if sp_pub.strip():
                    active_plan["lines"].append(
                        {
                            "line_id": f"SP-{len(active_plan['lines'])+1}",
                            "is_spot": True,
                            "part_id": "SPOT",
                            "public_name": sp_pub.strip(),
                            "internal_memo": sp_memo.strip(),
                            "qty_per_set": 1,
                            "unit_cost": float(sp_c),
                            "setup_cost": float(sp_s),
                            "lead_time_days": 14,
                        }
                    )
                    st.rerun()

    with right:
        # 1) 見積サマリー（固定費切替＆2指標）
        with st.container(border=True):
            st.markdown("#### 📊 採算サマリー（社内専用）")
            fm = st.radio(
                "固定費（版代・型代）の扱い",
                ["separate", "amortized"],
                index=0 if prop["fixed_fee_mode"] == "separate" else 1,
                format_func=lambda x: "初回別途請求（リピート安）" if x == "separate" else "単価コミコミ按分",
                horizontal=True,
                key=f"fm_{sel_pid}",
            )
            if fm != prop["fixed_fee_mode"]:
                prop["fixed_fee_mode"] = fm
                st.rerun()

            k1, k2 = st.columns(2)
            if prop["fixed_fee_mode"] == "separate":
                k1.metric("本体（リピート）粗利率", f"{active_calc['repeat_margin_rate']*100:.1f}%", f"粗利 ¥{active_calc['repeat_profit_per_set']:.0f}/個")
                k2.metric("初回合算 粗利率", f"{active_calc['initial_combined_margin_rate']*100:.1f}%", f"総粗利 ¥{int(active_calc['initial_total_profit']):,}")
            else:
                k1.metric("按分込み 粗利率", f"{active_calc['amortized_margin_rate']*100:.1f}%", f"原価 ¥{active_calc['amortized_cost_per_set']:.1f}/個")
                target_cost_lim = prop["target_sell_price"] * (1.0 - prop["target_margin_rate"])
                gap = target_cost_lim - active_calc["amortized_cost_per_set"]
                k2.metric("目標原価まで", f"{'+' if gap >= 0 else ''}{gap:.1f}円", "達成 🟢" if gap >= 0 else "オーバー 🟠")

            # 配送条件（案件ヘッダー側）
            with st.popover(f"🚚 配送条件：{DELIVERY_MODE_LABELS[prop['delivery']['mode']]}（{active_calc['total_cartons']}c/s・¥{active_calc['delivery_cost_per_set']:.1f}/個）", use_container_width=True):
                dm = st.selectbox("送料方式", list(DELIVERY_MODE_LABELS.keys()), index=list(DELIVERY_MODE_LABELS.keys()).index(prop["delivery"]["mode"]), format_func=lambda x: DELIVERY_MODE_LABELS[x], key=f"dm_{sel_pid}")
                dr = st.number_input("単価 / チャーター1台料金(¥)", min_value=0.0, value=float(prop["delivery"]["rate"]), step=100.0, key=f"dr_{sel_pid}")
                prop["delivery"]["mode"] = dm
                prop["delivery"]["rate"] = float(dr)
            if active_calc["delivery_warning"]:
                st.warning(active_calc["delivery_warning"])

        # 2) 納期逆算プレビュー（手遅れ赤帯）
        sp = active_calc["schedule_preview"]
        if sp:
            if sp["is_past_due_order"]:
                st.error(
                    f"🔥 **納期危険**：最長部材『{active_calc['max_material_lt_name']}（LT{active_calc['max_material_lt_days']}日）』の発注リミットが **{sp['order_limit']}（超過）** です！納期調整または短納期仕様（B案：白無地箱＋帯）を推奨します。"
                )
            else:
                st.success(
                    f"🟢 **納期クリア**：最長LT {active_calc['max_material_lt_days']}日 ／ 部材発注リミット **{sp['order_limit']}**（あと{sp['days_until_order_limit']}日）"
                )

        # 3) 社内ワザ自動レコメンド ＋ 3秒ワザ登録
        with st.container(border=True):
            st.markdown("#### 💡 社内ワザ提案（自動レコメンド）")
            tips = recommend_cost_tips(
                active_plan["lines"],
                prop["target_sets"],
                mb["cost_tips"],
                prioritize_lt=bool(sp and sp["is_past_due_order"]),
            )
            if tips:
                for t in tips:
                    st.markdown(f"- **{t['memo']}**（目安 `{t['effective_unit_delta']:+g}円/個`・LT `{t['lead_time_delta_days']:+d}日`）")
            else:
                st.caption("現在適用可能な追加ワザはありません。")
            with st.popover("➕ 今の気付きを3秒ワザ登録（メモ1行だけでOK）", use_container_width=True):
                tmemo = st.text_input("ワザ本文（必須・1行）", placeholder="例：〇〇生協は取説10pt以上必須")
                tdelta = st.number_input("1個あたり削減目安(¥・任意)", value=0, step=10)
                if st.button("ワザ帳へ保存", type="primary"):
                    if tmemo.strip():
                        mb["cost_tips"].append(
                            {
                                "tip_id": f"TIP-{len(mb['cost_tips'])+10:03d}",
                                "category": "防災トイレ",
                                "trigger_part_ids": list(active_calc["used_part_ids"][:1]),
                                "min_qty": 0,
                                "unit_cost_delta": int(tdelta),
                                "setup_fee_delta": 0,
                                "lead_time_delta_days": 0,
                                "caution_tags": [],
                                "memo": tmemo.strip(),
                                "author": st.session_state["oem3_staff"],
                                "updated_at": date.today().isoformat(),
                            }
                        )
                        st.toast("ワザ帳へ即保存しました！")
                        st.rerun()

        # 4) 自動連動試験書
        with st.container(border=True):
            st.markdown("#### 🏅 自動連動試験書（複合条件チェック済）")
            if active_calc["matched_evidences"]:
                for ev in active_calc["matched_evidences"]:
                    tag = "🟢社外OK" if ev["disclosure_level"] == "client_ok" else ("🟡要黒塗り" if ev["disclosure_level"] == "masked_required" else "🔒社内専用(非出力)")
                    st.markdown(f"- `{tag}` **{ev['title']}** — {ev['public_note']}")
            else:
                st.caption("この構成に紐づく試験書はありません（凝固剤A＋高バリア袋で10年保存試験が自動点灯します）。")

        # 5) 社外出力（ホワイトリスト物理遮断）
        with st.container(border=True):
            st.markdown("#### 📤 社外向け提案出力（原価・ワザ物理遮断）")
            try:
                payload = build_client_payload(prop, plan_calcs, pmap, evs, include_lot_tiers=True)
                for ew in payload["excluded_evidence_warnings"]:
                    st.warning(ew)
                html_out = render_client_a4_html(payload)
                xlsx_out = render_client_excel_bytes(payload)
                subj, body = render_client_follow_email(payload)
                zip_out = render_client_zip_bytes(payload)

                o1, o2 = st.columns(2)
                o1.download_button("📄 A4企画書HTML", data=html_out.encode("utf-8"), file_name=f"A4企画提案書_{prop['title'][:15]}.html", mime="text/html", use_container_width=True, type="primary")
                o2.download_button("📊 3案比較Excel", data=xlsx_out, file_name=f"3案比較提案書_{prop['title'][:15]}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
                o3, o4 = st.columns(2)
                o3.download_button("📦 提出一式ZIP", data=zip_out, file_name=f"提出一式_{prop['title'][:15]}.zip", mime="application/zip", use_container_width=True)
                with o4.popover("✉️ フォローメール", use_container_width=True):
                    st.text_input("件名", value=subj)
                    st.code(body, language="text")
                with st.expander("👁️ A4企画提案書プレビュー（スマホでは縦1列カード）"):
                    st.components.v1.html(html_out, height=560, scrolling=True)
            except ClientLeakError as e:
                st.error(f"🛑 {e}")

        # 6) 案件アクション＆防災セット登録
        ac1, ac2, ac3 = st.columns(3)
        if ac1.button("🚀 受注・進行へ", use_container_width=True):
            new_sched = calc_reverse_schedule(fin_d, active_calc["max_material_lt_days"], active_calc["labor_lt_days"])
            proc_list = [
                {"part_id": d["part_id"], "name": d["name"], "status": "to_order", "eta_date": ""}
                for d in active_calc["lines"]
                if d["part_role"] == "component"
            ]
            merge_proposal_patch(
                props,
                sel_pid,
                {"status": "in_progress", "schedule": {"final_delivery_date": fin_d.isoformat(), "milestones": new_sched["milestones"], "part_procurement": proc_list}},
                lane="schedule",
            )
            st.toast("受注・進行中へ昇格し、5マイルストーンを自動逆算しました（タブ3で確認）！")
            st.rerun()
        if ac2.button("📦 見送り記録", use_container_width=True):
            st.session_state["oem3_lost_dialog_pid"] = sel_pid
            st.rerun()
        if ac3.button("🎒 セット品登録", use_container_width=True):
            new_item = {
                "catalog_item_id": f"BOMITEM-{len(mb['bom_set_catalog'])+1:03d}",
                "name": f"自作：{prop['title']}（{active_plan['label']}）",
                "source_proposal_id": sel_pid,
                "source_plan_key": ak,
                "base_lot_sets": prop["target_sets"],
                "unit_cost_at_base_lot": active_calc["var_cost_per_set"],
                "setup_cost": active_calc["setup_cost_total"],
                "lead_time_days": active_calc["max_material_lt_days"],
                "evidence_ids": [e["evidence_id"] for e in active_calc["matched_evidences"]],
                "updated_at": date.today().isoformat(),
            }
            mb["bom_set_catalog"].append(new_item)
            st.toast(f"『{new_item['name']}』を防災セット用アイテムへ登録しました！")


def _render_set_puzzle_submode(mb: dict[str, Any]) -> None:
    st.markdown("#### 🎒 防災セット組みパズル（自作BOM品1クリック投入＆基準ロット割れ警告デモ）")
    lots = st.number_input("防災セット受注数量", min_value=50, value=int(st.session_state["oem3_set_lots"]), step=100)
    st.session_state["oem3_set_lots"] = int(lots)

    c_l, c_r = st.columns([1.2, 1.3])
    with c_l:
        st.markdown("**🧪 自作BOM品（タブ1で登録したオリジナルトイレ等）**")
        for bi in mb["bom_set_catalog"]:
            with st.container(border=True):
                st.markdown(f"**{bi['name']}**\n\n基準ロット:`{bi['base_lot_sets']:,}個` / 基準原価:`¥{bi['unit_cost_at_base_lot']:.1f}`")
                if st.button("➕ セットへ投入", key=f"put_{bi['catalog_item_id']}", type="primary"):
                    st.session_state["oem3_set_cart"].append(
                        {
                            "sku": bi["catalog_item_id"],
                            "name": bi["name"],
                            "cost": float(bi["unit_cost_at_base_lot"]),
                            "sell": round(float(bi["unit_cost_at_base_lot"]) / 0.62, -1),
                            "qty": 1,
                            "is_bom": True,
                            "base_lot": int(bi["base_lot_sets"]),
                        }
                    )
                    st.rerun()
        st.markdown("**📦 自社定番商品（ダミー）**")
        for si in SET_STANDARD_ITEMS:
            if st.button(f"➕ {si['cat']} {si['name']}（原価¥{si['cost']}）", key=f"std_{si['sku']}", use_container_width=True):
                st.session_state["oem3_set_cart"].append({**si, "qty": 1, "is_bom": False, "base_lot": 0})
                st.rerun()

    with c_r:
        st.markdown("**🛒 作成中の防災セット**")
        tot_cost = sum(x["cost"] * x["qty"] for x in st.session_state["oem3_set_cart"])
        tot_sell = sum(x["sell"] * x["qty"] for x in st.session_state["oem3_set_cart"])
        margin = (tot_sell - tot_cost) / tot_sell * 100 if tot_sell else 0.0
        k1, k2, k3 = st.columns(3)
        k1.metric("セット売価目安", f"¥{int(tot_sell):,}")
        k2.metric("セット原価計", f"¥{int(tot_cost):,}")
        k3.metric("粗利率", f"{margin:.1f}%")

        for idx, it in enumerate(st.session_state["oem3_set_cart"]):
            with st.container(border=True):
                st.markdown(f"**{it['name']}** — 原価 ¥{it['cost']:.1f} × {it['qty']}")
                if it["is_bom"] and lots < it["base_lot"] * 0.5:
                    st.warning(f"⚠️ BOM基準ロット（{it['base_lot']:,}個）の半分未満（現在{lots:,}セット）：単価再確認が必要です！")


def _render_tab2_history() -> None:
    st.markdown("### 🔎 過去案・勝ちレシピ発掘（当時原価 vs 最新部材単価 自動再計算）")
    mb = st.session_state["oem3_master"]
    pmap = _parts_index(mb)
    props = st.session_state["oem3_proposals"]

    f1, f2, f3 = st.columns([2.2, 1.5, 2.3])
    kw = f1.text_input("キーワード検索", placeholder="例：トイレ / 自治体 / 白無地 / 生協")
    st_f = f2.selectbox("ステータス", ["すべて", "completed", "lost", "submission_due", "in_progress"], format_func=lambda x: "すべて" if x == "すべて" else STATUS_LABELS[x])
    lost_f = f3.pills("見送り理由で絞り込み", LOST_REASON_OPTIONS, selection_mode="multi")

    for pid, prop in props.items():
        if st_f != "すべて" and prop["status"] != st_f:
            continue
        if lost_f and not (set(lost_f) & set(prop.get("lost_reasons", []))):
            continue
        blob = f"{prop['customer_name']} {prop['title']} {prop.get('lost_memo', '')}"
        if kw.strip() and kw.strip() not in blob:
            continue

        recalc = recalculate_past_proposal(prop, pmap)
        diff = recalc["diff_per_set"]
        diff_badge = f"📈 +{diff:.1f}円" if diff > 0 else (f"📉 {diff:.1f}円" if diff < 0 else "±0円")

        with st.container(border=True):
            c1, c2 = st.columns([3.5, 1.5])
            c1.markdown(
                f"**{STATUS_LABELS.get(prop['status'], '')} {prop['customer_name']}｜{prop['title']}** (`{pid}`)\n\n"
                f"数量：`{prop['target_sets']:,}個` ／ 当時売価：`¥{prop['target_sell_price']:,}` ／ 担当：{prop['staff']}"
            )
            c1.markdown(
                f"当時の部材原価：**¥{recalc['orig_cost_per_set']:.1f}** → 最新単価再計算：**¥{recalc['latest_cost_per_set']:.1f}**（**{diff_badge}**）"
            )
            for b in recalc["badges"]:
                c1.info(b)
            if prop.get("lost_reasons"):
                c1.warning(f"見送り理由：{', '.join(prop['lost_reasons'])} ／ メモ：{prop.get('lost_memo', '')}")

            if c2.button("📋 最新単価でタブ1へ流用", key=f"clone_{pid}", type="primary", use_container_width=True):
                new_id = f"OEM-{datetime.now().strftime('%Y%m')}-{len(props)+1:03d}"
                cloned = copy.deepcopy(prop)
                cloned["proposal_id"] = new_id
                cloned["status"] = "draft"
                cloned["title"] = f"【流用】{prop['title']}"
                cloned["lost_reasons"] = []
                cloned["lost_memo"] = ""
                # 廃盤部材があれば後継品へ自動差し替え
                for pl in cloned["plans"].values():
                    for ln in pl["lines"]:
                        old_p = pmap.get(ln.get("part_id", ""))
                        if old_p and old_p.get("status") in ("deprecated", "merged") and old_p.get("replaced_by_part_id"):
                            ln["part_id"] = old_p["replaced_by_part_id"]
                props[new_id] = cloned
                st.session_state["oem3_active_prop_id"] = new_id
                st.toast(f"最新単価・後継部材へ更新して新規案件 `{new_id}` としてタブ1へコピーしました！")
                st.rerun()


def _render_tab3_schedule() -> None:
    st.markdown("### 🚨 進行案件・危険締切ボード（2層管理＆3色手配信号機）")
    props = st.session_state["oem3_proposals"]
    board = build_schedule_board(props)

    with st.expander("📋 朝チャット用リマインド文（1クリックコピー）", expanded=False):
        st.code(build_morning_chat_reminder(board), language="text")

    # ①層：提出締切あり商談
    st.markdown(f"#### ⭐ ① 提出締切あり商談（{len(board['submission_active'])}件）")
    if not board["submission_active"]:
        st.caption("現在、提出待ちの商談はありません。")
    for item in board["submission_active"]:
        pid = item["proposal_id"]
        color = "#dc2626" if item["days_left"] <= 0 else ("#ea580c" if item["days_left"] <= 3 else "#0f766e")
        with st.container(border=True):
            st.markdown(
                f"<div style='border-left:5px solid {color}; padding-left:10px;'>"
                f"<strong>{item['due_date']}（あと{item['days_left']}日）</strong>｜{html.escape(item['customer_name'])}『{html.escape(item['title'])}』<br/>"
                f"<span style='color:#475569;font-size:13px;'>提出物：{html.escape(item['note'])}（担当：{html.escape(item['staff'])}）</span></div>",
                unsafe_allow_html=True,
            )
            b1, b2, b3 = st.columns(3)
            if b1.button("✅ 提出済", key=f"subdone_{pid}", use_container_width=True):
                props[pid]["submission_due"]["done"] = True
                st.rerun()
            if b2.button("🚀 受注へ昇格", key=f"subwin_{pid}", type="primary", use_container_width=True):
                sched = calc_reverse_schedule(date.today() + timedelta(days=30), 14, 7)
                merge_proposal_patch(props, pid, {"status": "in_progress", "schedule": {"final_delivery_date": sched["final_delivery_date"], "milestones": sched["milestones"], "part_procurement": []}}, lane="schedule")
                st.rerun()
            if b3.button("📦 見送り", key=f"sublost_{pid}", use_container_width=True):
                st.session_state["oem3_lost_dialog_pid"] = pid
                st.rerun()

    if board["submission_zombie"]:
        with st.expander(f"💤 要結果確認：提出日から7日以上超過して自動退避中（{len(board['submission_zombie'])}件）"):
            for z in board["submission_zombie"]:
                st.markdown(f"- **{z['due_date']}**｜{z['customer_name']}『{z['title']}』：{z['note']}")
                if st.button("📦 見送り理由を記録して整理", key=f"zlost_{z['proposal_id']}"):
                    st.session_state["oem3_lost_dialog_pid"] = z["proposal_id"]
                    st.rerun()

    # ②層：受注・進行中案件（マイルストーン＋1行追記＋先方催促＋3色手配信号機）
    st.markdown("#### 🚀 ② 受注・進行中案件（いつまでに何が必要 ＋ 部材手配信号機）")
    in_prog_props = [p for p in props.values() if p["status"] == "in_progress"]
    if not in_prog_props:
        st.caption("現在、受注進行中の案件はありません。")

    for prop in in_prog_props:
        pid = prop["proposal_id"]
        with st.container(border=True):
            st.markdown(f"**🚀 {prop['customer_name']}｜{prop['title']}**（{prop['target_sets']:,}セット ／ 納品日：**{prop['schedule'].get('final_delivery_date', '未定')}**）")
            st.caption("各工程のボール持ち（自社 ⇄ 先方）を1タップ切替。先方ボール行は赤警告の代わりに『📩 催促メール文コピー』になります。")
            for ms in prop["schedule"].get("milestones", []):
                mc1, mc2, mc3, mc4 = st.columns([0.5, 2.7, 1.2, 1.6])
                done_v = mc1.checkbox("完", value=bool(ms["done"]), key=f"msd_{pid}_{ms['ms_id']}", label_visibility="collapsed")
                ms["done"] = done_v
                due_d = date.fromisoformat(ms["due_date"])
                dl = (due_d - date.today()).days
                if done_v:
                    mc2.markdown(f"~~{ms['due_date']}｜{ms['name']}~~ ✅")
                elif ms["ball"] == "client":
                    mc2.markdown(f"📩 **【先方ボール】{ms['due_date']}｜{ms['name']}**")
                else:
                    mk = "🔴" if dl <= 0 else ("🟠" if dl <= 3 else "🟢")
                    mc2.markdown(f"{mk} **{ms['due_date']}（あと{dl}日）｜{ms['name']}**")

                ball_lbl = "先方ボール ⇄" if ms["ball"] == "client" else "自社ボール ⇄"
                if mc3.button(ball_lbl, key=f"msb_{pid}_{ms['ms_id']}", use_container_width=True):
                    ms["ball"] = "self" if ms["ball"] == "client" else "client"
                    st.rerun()
                if ms["ball"] == "client" and not done_v:
                    with mc4.popover("📩 催促メール", use_container_width=True):
                        st.code(build_client_nudge_email(prop["customer_name"], prop["title"], ms["name"], ms["due_date"], prop["staff"]), language="text")

            # 1行自由追記
            ac1, ac2, ac3 = st.columns([2.5, 1.3, 1.0])
            new_ms_name = ac1.text_input("必要事項を1行追加", placeholder="例：JANコード新規取得／名入れロゴ受領", key=f"nms_{pid}", label_visibility="collapsed")
            new_ms_date = ac2.date_input("期限日", value=date.today() + timedelta(days=5), key=f"nmsd_{pid}", label_visibility="collapsed")
            if ac3.button("＋ 期限追加", key=f"addms_{pid}", use_container_width=True):
                if new_ms_name.strip():
                    prop["schedule"]["milestones"].append(
                        {"ms_id": f"MS-C{len(prop['schedule']['milestones'])+1}", "name": new_ms_name.strip(), "due_date": new_ms_date.isoformat(), "ball": "self", "done": False, "custom": True}
                    )
                    st.rerun()

            # 部材3色手配信号機
            if prop["schedule"].get("part_procurement"):
                st.markdown("**📦 部材手配信号機（実在庫台帳の代わりに3状態だけ管理）**")
                pcols = st.columns(min(3, len(prop["schedule"]["part_procurement"])))
                for idx, pr in enumerate(prop["schedule"]["part_procurement"]):
                    with pcols[idx % len(pcols)]:
                        cur_st = pr["status"]
                        nxt_map = {"to_order": "ordered", "ordered": "secured", "secured": "to_order"}
                        if st.button(f"{PROCUREMENT_LABELS[cur_st]}\n{pr['name']}", key=f"proc_{pid}_{idx}", use_container_width=True):
                            pr["status"] = nxt_map[cur_st]
                            st.rerun()


def main() -> None:
    st.set_page_config(page_title="OEM防災セット＆部材BOMパズル v3（ダミー試作）", page_icon="🧩", layout="wide")
    _init_state()

    st.markdown(
        """
        <style>
        .stApp { background-color: #f8fafc; }
        .block-container, [data-testid="stMainBlockContainer"] {
            max-width: 1440px;
            padding-top: 3.6rem !important;
            padding-bottom: 3rem;
        }
        input, select, textarea { font-size: 16px !important; }
        .v3-bar {
            background: #ffffff;
            border-top: 4px solid #0f766e;
            border-radius: 10px;
            padding: 12px 18px;
            margin-bottom: 12px;
            box-shadow: 0 1px 6px rgba(15,23,42,.06);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    h1, h2, h3 = st.columns([3.8, 1.1, 1.3])
    h1.markdown('<div class="v3-bar"><strong style="font-size:19px;">🧩 OEM防災セット＆部材BOMパズル v3</strong> <span style="color:#0f766e;font-size:12px;font-weight:700;">5回壁打ち確定版・ダミー試作</span></div>', unsafe_allow_html=True)
    st.session_state["oem3_staff"] = h2.selectbox("担当", ["水原", "佐藤", "高橋"], index=["水原", "佐藤", "高橋"].index(st.session_state["oem3_staff"]), label_visibility="collapsed")
    if h3.button("⚙️ マスタ・試験DB", use_container_width=True, type="primary" if st.session_state["oem3_show_master"] else "secondary"):
        st.session_state["oem3_show_master"] = not st.session_state["oem3_show_master"]
        st.rerun()

    if st.session_state.get("oem3_lost_dialog_pid"):
        _lost_reason_dialog(st.session_state["oem3_lost_dialog_pid"])

    if st.session_state["oem3_show_master"]:
        _render_master_screen()
        return

    board = build_schedule_board(st.session_state["oem3_proposals"])
    danger_cnt = len(board["submission_active"]) + len([x for x in board["in_progress"] if x["days_left"] <= 3])

    tab1, tab2, tab3 = st.tabs(
        [
            "🧩 1. 見積・BOMパズル",
            "🔎 2. 過去案・勝ちレシピ",
            f"🚨 3. 進行案件・危険締切 ({danger_cnt})",
        ]
    )
    with tab1:
        _render_tab1_puzzle()
    with tab2:
        _render_tab2_history()
    with tab3:
        _render_tab3_schedule()


if __name__ == "__main__":
    main()
