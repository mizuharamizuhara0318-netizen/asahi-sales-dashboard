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

import base64
import calendar
import copy
import functools
import html
import io
import json
import math
import os
import sys
_PROJ_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJ_ROOT not in sys.path:
    sys.path.insert(0, _PROJ_ROOT)
from core.ai_concierge import ConciergeApplyItem, DraftAction, FactCard, NextChip
from views.shared_concierge import (
    apply_concierge_bundle_safe,
    consume_concierge_apply,
    render_concierge_apply_feedback,
    render_concierge_bar,
)
import re
import zipfile
from datetime import date, datetime, timedelta
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
from PIL import Image, ImageChops, ImageDraw, ImageFont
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


BALANCE_5_CATS = [
    ("light", "💡", "明かり"),
    ("toilet", "🚽", "トイレ"),
    ("food", "🍙", "水・食"),
    ("warm", "🛏️", "防寒"),
    ("hygiene", "🚨", "衛生・連絡"),
]

_SMILEKIDS_THUMB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "smilekids_thumbs")

_SMILEKIDS_PRODUCT_URLS: dict[str, str] = {
    "ABO-094": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-094/",
    "ABO-097": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-097/",
    "ABO-099": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-099/",
    "ABO-1100": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-1100/",
    "ABO-181": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-181/",
    "ABO-19": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-19/",
    "ABO-1906": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-1906/",
    "ABO-3410": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-3410/",
    "ABO-3430": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-3430/",
    "ABO-3504": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-3504/",
    "ABO-4030": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-4030/",
    "ABO-7010": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/abo-7010/",
    "ACA-4307": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/aca-4307/",
    "ADH-100": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/adh-100/",
    "ADL-006": "https://asahi-electro-chemical.com/products/smile-kids/light/adl-006/",
    "ASK-14": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/ask-14/",
    "ATP-20": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/atp-20/",
    "KBO-3530": "https://asahi-electro-chemical.com/products/smile-kids/disaster-prevention/kbo-3530/",
    "KLA-3404SA": "https://asahi-electro-chemical.com/products/smile-kids/light/kla-3404sa/",
}
_SMILEKIDS_INDEX_PATH = os.path.join(_SMILEKIDS_THUMB_DIR, "catalog_image_index.json")


def _trim_studio_margin(img: Image.Image, tol: int = 34) -> Image.Image:
    """純白マットとスタジオ背景（白／淡グレー）の余白を除去して商品本体だけを切り抜く。"""
    rgb = img.convert("RGB")
    w, h = rgb.size
    wbg = Image.new("RGB", (w, h), (255, 255, 255))
    wmask = ImageChops.difference(rgb, wbg).convert("L").point(lambda p: 255 if p > 12 else 0)
    wb = wmask.getbbox()
    inner = rgb.crop(wb) if wb else rgb
    iw, ih = inner.size
    pts = [
        inner.getpixel((min(2, iw - 1), min(2, ih - 1))),
        inner.getpixel((max(0, iw - 3), min(2, ih - 1))),
        inner.getpixel((min(2, iw - 1), max(0, ih - 3))),
        inner.getpixel((max(0, iw - 3), max(0, ih - 3))),
    ]
    bg_c = tuple(sum(p[i] for p in pts) // 4 for i in range(3))
    bg = Image.new("RGB", (iw, ih), bg_c)
    diff = ImageChops.difference(inner, bg).convert("L")
    mask = diff.point(lambda p: 255 if p > tol else 0)
    bbox = mask.getbbox()
    return inner.crop(bbox) if bbox else inner


def dhash64(img: Image.Image) -> int:
    """スタジオ余白トリム後の64bit dHash（Pillow単独・BILINEARでベタ領域リンギング回避）。"""
    cropped = _trim_studio_margin(img).convert("L").resize((9, 8), Image.Resampling.BILINEAR)
    px = list(cropped.tobytes())
    bits = 0
    for r in range(8):
        row = px[r * 9 : (r + 1) * 9]
        for c in range(8):
            bits = (bits << 1) | (1 if row[c] > row[c + 1] else 0)
    return bits


def hamming_dist(h1: int, h2: int) -> int:
    return (h1 ^ h2).bit_count()


def is_duplicate_product_image(img_a: Image.Image, img_b: Image.Image, max_hamming: int = 16) -> bool:
    """白・淡グレー余白差を吸収した上で同一・近似カットかを判定する。"""
    return hamming_dist(dhash64(img_a), dhash64(img_b)) <= max_hamming


@functools.lru_cache(maxsize=1)
def _load_catalog_image_index() -> dict[str, dict[str, Any]]:
    """バッチ生成済みの商品画像インデックスJSON（schema_version=1）を読み込む。"""
    if os.path.exists(_SMILEKIDS_INDEX_PATH):
        try:
            with open(_SMILEKIDS_INDEX_PATH, "r", encoding="utf-8") as fp:
                data = json.load(fp)
            items = data.get("items", {})
            if isinstance(items, dict):
                return items
        except Exception:
            pass
    return {}


@functools.lru_cache(maxsize=80)
def _load_product_gallery_b64s(sku: str, max_items: int = 2) -> tuple[str, ...]:
    """重複除去済みの使用シーン写真（最大2枚・200px軽量JPEG）をLRUキャッシュ上限80で読み込む。"""
    idx_item = _load_catalog_image_index().get(sku, {})
    rel_files = list(idx_item.get("usage", []))
    if not rel_files:
        rel_files = [f"{sku}_u{i}.jpg" for i in range(1, 3)]
    res: list[str] = []
    for fname in rel_files[:max_items]:
        p = os.path.join(_SMILEKIDS_THUMB_DIR, fname)
        if os.path.exists(p):
            try:
                with open(p, "rb") as fp:
                    res.append(base64.b64encode(fp.read()).decode("ascii"))
            except Exception:
                pass
    return tuple(res)

SET_STANDARD_ITEMS = [
    # 💡 明かり
    {"sku": "ADL-006", "name": "手回し・ソーラー充電式ライト", "public_name": "手回し・ソーラー充電式ライト（ADL-006）", "short_feature": "電池切れでも手回し＆ソーラーで点灯", "cost": 980, "sell": 2200, "stock": 1450, "cat": "💡 明かり", "bal": "light", "accent": "#f59e0b", "icon_txt": "充電灯"},
    {"sku": "KLA-3404SA", "name": "LEDランタンライト（電池付）", "public_name": "LEDランタンライト 電池付（KLA-3404SA）", "short_feature": "届いてすぐ使える電池付コンパクトランタン", "cost": 540, "sell": 1280, "stock": 1820, "cat": "💡 明かり", "bal": "light", "accent": "#eab308", "icon_txt": "ランタン"},
    {"sku": "ATP-20", "name": "地震ポンライトⅡ", "public_name": "地震ポンライトⅡ（ATP-20）", "short_feature": "揺れや衝撃で自動点灯する安心常備灯", "cost": 620, "sell": 1450, "stock": 980, "cat": "💡 明かり", "bal": "light", "accent": "#d97706", "icon_txt": "ポン灯"},
    {"sku": "ACA-4307", "name": "スーパーワイドCOBヘッドライト", "public_name": "スーパーワイドCOBヘッドライト（ACA-4307）", "short_feature": "両手が空いて広範囲を照らすCOBライト", "cost": 680, "sell": 1580, "stock": 1100, "cat": "💡 明かり", "bal": "light", "accent": "#f59e0b", "icon_txt": "ヘッド灯"},
    # 🚽 トイレ
    {"sku": "ABO-3410", "name": "すぐに固まる災害時の緊急トイレ 10回分", "public_name": "すぐに固まる災害時の緊急トイレ 10回分（ABO-3410）", "short_feature": "W抗菌消臭・省スペース長期備蓄トイレ", "cost": 430, "sell": 980, "stock": 2600, "cat": "🚽 トイレ", "bal": "toilet", "accent": "#0f766e", "icon_txt": "10回"},
    {"sku": "ABO-3430", "name": "すぐに固まる災害時の緊急トイレ 30回分", "public_name": "すぐに固まる災害時の緊急トイレ 30回分（ABO-3430）", "short_feature": "W抗菌消臭・家族で使える30回分セット", "cost": 890, "sell": 1980, "stock": 1350, "cat": "🚽 トイレ", "bal": "toilet", "accent": "#0b7285", "icon_txt": "30回"},
    {"sku": "ABO-7010", "name": "水で洗える組立式簡易トイレ 10回分", "public_name": "水で洗える組立式簡易トイレ 10回分（ABO-7010）", "short_feature": "便器がなくても安心な耐荷重組立便座付", "cost": 1150, "sell": 2680, "stock": 640, "cat": "🚽 トイレ", "bal": "toilet", "accent": "#0d9488", "icon_txt": "組立便座"},
    # 🍙 水・食
    {"sku": "ABO-1906", "name": "背負えるウォーターバッグ 6L", "public_name": "背負えるウォーターバッグ 6L（ABO-1906）", "short_feature": "給水所から両手フリーで運べる6L給水袋", "cost": 260, "sell": 620, "stock": 2100, "cat": "🍙 水・食", "bal": "food", "accent": "#0284c7", "icon_txt": "給水6L"},
    {"sku": "ABO-19", "name": "防災用薄型ウォーターバッグ 9L", "public_name": "防災用薄型ウォーターバッグ 9L（ABO-19）", "short_feature": "折り畳めて場所を取らない大容量9L水袋", "cost": 210, "sell": 520, "stock": 2400, "cat": "🍙 水・食", "bal": "food", "accent": "#0369a1", "icon_txt": "給水9L"},
    # 🛏️ 防寒
    {"sku": "ABO-094", "name": "静音アルミブランケット", "public_name": "静音アルミブランケット（ABO-094）", "short_feature": "避難所でも気にならないカサカサ音軽減仕様", "cost": 165, "sell": 420, "stock": 3200, "cat": "🛏️ 防寒", "bal": "warm", "accent": "#4f46e5", "icon_txt": "静音毛布"},
    {"sku": "ABO-099", "name": "厚手あったかブランケット", "public_name": "厚手あったかブランケット（ABO-099）", "short_feature": "底冷えする避難所でも安心の厚手保温毛布", "cost": 460, "sell": 1080, "stock": 940, "cat": "🛏️ 防寒", "bal": "warm", "accent": "#6366f1", "icon_txt": "厚手毛布"},
    {"sku": "ABO-181", "name": "コンパクト防災エアマット", "public_name": "コンパクト防災エアマット（ABO-181）", "short_feature": "床冷えと硬さを和らげる避難所用マット", "cost": 540, "sell": 1280, "stock": 740, "cat": "🛏️ 防寒", "bal": "warm", "accent": "#7c3aed", "icon_txt": "エアマット"},
    {"sku": "ABO-097", "name": "静音アルミポンチョ", "public_name": "静音アルミポンチョ（ABO-097）", "short_feature": "着替え・トイレ目隠しと防寒を1枚で両立", "cost": 240, "sell": 580, "stock": 1750, "cat": "🛏️ 防寒", "bal": "warm", "accent": "#4338ca", "icon_txt": "ポンチョ"},
    # 🚨 衛生・連絡
    {"sku": "ABO-1100", "name": "メディカル救急セット", "public_name": "メディカル救急セット（ABO-1100）", "short_feature": "応急処置の基本をコンパクトにまとめたポーチ", "cost": 380, "sell": 880, "stock": 1850, "cat": "🚨 衛生・連絡", "bal": "hygiene", "accent": "#dc2626", "icon_txt": "救急"},
    {"sku": "ABO-4030", "name": "防臭処理袋 30枚入", "public_name": "防臭処理袋 30枚入（ABO-4030）", "short_feature": "断水時の衛生管理・臭い対策に役立つ30枚", "cost": 220, "sell": 540, "stock": 2850, "cat": "🚨 衛生・連絡", "bal": "hygiene", "accent": "#059669", "icon_txt": "防臭袋"},
    {"sku": "ASK-14", "name": "巻きつく安全反射バンドⅡ", "public_name": "巻きつく安全反射バンドⅡ（ASK-14）", "short_feature": "夜間避難や停電時の視認性を高める反射材", "cost": 120, "sell": 320, "stock": 3900, "cat": "🚨 衛生・連絡", "bal": "hygiene", "accent": "#0891b2", "icon_txt": "反射帯"},
    {"sku": "ADH-100", "name": "車脱出用ハンマーⅢ", "public_name": "車脱出用ハンマーⅢ（ADH-100）", "short_feature": "水没・閉じ込め時のガラス破砕＆ベルト切断", "cost": 420, "sell": 980, "stock": 1400, "cat": "🚨 衛生・連絡", "bal": "hygiene", "accent": "#b91c1c", "icon_txt": "脱出槌"},
    # 🎒 収納
    {"sku": "ABO-3504", "name": "避難用防災リュック 防水タイプ", "public_name": "避難用防災リュック 防水タイプ（ABO-3504）", "short_feature": "雨天避難でも中身を守る防水仕様リュック", "cost": 980, "sell": 2280, "stock": 820, "cat": "🎒 収納", "bal": "storage", "accent": "#1e293b", "icon_txt": "防水リュック"},
    {"sku": "KBO-3530", "name": "あると安心！スツールにもなる防災缶", "public_name": "スツールにもなる防災缶（KBO-3530）", "short_feature": "普段は腰掛け・非常時は備蓄庫の2Way収納", "cost": 1120, "sell": 2580, "stock": 620, "cat": "🎒 収納", "bal": "storage", "accent": "#334155", "icon_txt": "防災缶"},
]

_PIL_FONT_BOLD = [
    r"C:\Windows\Fonts\YuGothB.ttc",
    r"C:\Windows\Fonts\meiryob.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
]
_PIL_FONT_REG = [
    r"C:\Windows\Fonts\YuGothM.ttc",
    r"C:\Windows\Fonts\meiryo.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
]


def _pil_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for p in (_PIL_FONT_BOLD if bold else _PIL_FONT_REG):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def _pil_wrap_by_width(draw: ImageDraw.ImageDraw, text: str, font: Any, max_w: int, max_lines: int = 2) -> list[str]:
    """日本語対応の描画幅ベース折り返し（最大行数超過時は末尾を … で丸める）。"""
    s = str(text or "").strip()
    if not s:
        return [""]
    lines: list[str] = []
    cur = ""
    for ch in s:
        if draw.textlength(cur + ch, font=font) <= max_w:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
            if len(lines) >= max_lines:
                break
    if cur and len(lines) < max_lines:
        lines.append(cur)
    elif cur and len(lines) == max_lines:
        last = lines[-1]
        while len(last) > 1 and draw.textlength(last + "…", font=font) > max_w:
            last = last[:-1]
        lines[-1] = last + "…"
    return lines


@functools.lru_cache(maxsize=80)
def _generate_dummy_product_thumb_b64(sku: str, title: str, icon_txt: str, accent: str) -> str:
    """バッチJSONのメイン画像（280px軽量JPEG）をLRUキャッシュ上限80で優先読込し、未配置時のみ白背景ダミーを生成。"""
    idx_item = _load_catalog_image_index().get(sku, {})
    thumb_name = str(idx_item.get("thumb") or f"{sku}.jpg")
    local_jpg = os.path.join(_SMILEKIDS_THUMB_DIR, thumb_name)
    if os.path.exists(local_jpg):
        try:
            with open(local_jpg, "rb") as fp:
                return base64.b64encode(fp.read()).decode("ascii")
        except Exception:
            pass
    img = Image.new("RGB", (320, 320), "#ffffff")
    draw = ImageDraw.Draw(img)
    # 清潔な製品ボックス風イラスト
    draw.rounded_rectangle([24, 24, 296, 296], radius=24, fill="#f8fafc", outline="#e2e8f0", width=3)
    draw.rounded_rectangle([72, 54, 248, 214], radius=20, fill=accent)
    draw.rounded_rectangle([86, 68, 234, 200], radius=14, outline="#ffffff", width=3)
    f_big = _pil_font(36, bold=True)
    f_sub = _pil_font(18, bold=True)
    tw = draw.textlength(icon_txt, font=f_big)
    draw.text(((320 - tw) / 2, 114), icon_txt, font=f_big, fill="#ffffff")
    short_t = _pil_wrap_by_width(draw, title, f_sub, 250, max_lines=2)
    yy = 230
    for ln in short_t:
        lw = draw.textlength(ln, font=f_sub)
        draw.text(((320 - lw) / 2, yy), ln, font=f_sub, fill="#334155")
        yy += 24
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=78, optimize=True)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _normalize_uploaded_image_to_400_jpeg_b64(raw_bytes: bytes) -> str:
    """アップロード画像を白背景合成＋400×400正方形パディング＋JPEG圧縮（約20KB）する。"""
    with Image.open(io.BytesIO(raw_bytes)) as src:
        if src.mode in ("RGBA", "LA") or (src.mode == "P" and "transparency" in src.info):
            bg = Image.new("RGB", src.size, (255, 255, 255))
            rgba = src.convert("RGBA")
            bg.paste(rgba, mask=rgba.split()[3])
            im = bg
        else:
            im = src.convert("RGB")
        im.thumbnail((376, 376))
        canvas = Image.new("RGB", (400, 400), (255, 255, 255))
        ox = (400 - im.width) // 2
        oy = (400 - im.height) // 2
        canvas.paste(im, (ox, oy))
        out = io.BytesIO()
        canvas.save(out, format="JPEG", quality=78, optimize=True)
        return base64.b64encode(out.getvalue()).decode("ascii")


def build_default_set_plans() -> dict[str, dict[str, Any]]:
    """営業がそのまま比較・組み替えできる3パターンの防災セット初期カタログ。"""
    smap = {x["sku"]: x for x in SET_STANDARD_ITEMS}

    def _mk(sku: str, qty: int = 1) -> dict[str, Any]:
        s = smap[sku]
        return {
            "sku": s["sku"],
            "name": s["name"],
            "public_name": s["public_name"],
            "short_feature": s["short_feature"],
            "cost": float(s["cost"]),
            "sell": float(s["sell"]),
            "qty": qty,
            "is_bom": False,
            "base_lot": 0,
            "cat": s["cat"],
            "bal": s["bal"],
        }

    return {
        "A": {
            "key": "A",
            "label": "A案：オフィス帰宅困難 7点セット",
            "target_note": "従業員1名・オフィスや玄関に置けるスマイルキッズ定番7点",
            "storage_note": "スツールにもなる防災缶（KBO-3530）収納",
            "items": [_mk("KBO-3530"), _mk("ADL-006"), _mk("ABO-3410"), _mk("ABO-1906"), _mk("ABO-094"), _mk("ABO-1100"), _mk("ASK-14")],
        },
        "B": {
            "key": "B",
            "label": "B案：車載コンパクト 5点セット",
            "target_note": "大雪渋滞・営業車の常備向け（脱出ハンマー＆自動点灯ライト付）",
            "storage_note": "コンパクト収納（車内シート下・トランク常備）",
            "items": [_mk("ATP-20"), _mk("ABO-3410"), _mk("ABO-094"), _mk("ABO-19"), _mk("ADH-100")],
        },
        "C": {
            "key": "C",
            "label": "C案：女性・シニア安心 10点セット",
            "target_note": "防水リュック＋厚手毛布・エアマット・目隠しポンチョの充実プラン",
            "storage_note": "避難用防水防災リュック（ABO-3504）一式収納",
            "items": [
                _mk("ABO-3504"), _mk("KLA-3404SA"), _mk("ACA-4307"), _mk("ABO-3430"),
                _mk("ABO-1906", 2), _mk("ABO-099"), _mk("ABO-181"), _mk("ABO-097"),
                _mk("ABO-1100"), _mk("ABO-4030"),
            ],
        },
    }


def build_green_shelf_payload(
    standard_items: list[dict[str, Any]],
    bom_catalog: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    """
    お客様同席『グリーン編集』専用の完全ホワイトリスト棚データ。
    原価(cost)・粗利・在庫(stock)・個別売価(sell)は一切含めない。
    """
    shelf: list[dict[str, Any]] = []
    for bi in bom_catalog:
        shelf.append({
            "sku": bi["catalog_item_id"],
            "public_name": str(bi["name"]).replace("自社オリジナル", "オリジナル"),
            "cat": "🚽 トイレ",
            "bal": "toilet",
            "short_feature": "御社仕様のオリジナル帯・箱対応可",
            "is_bom": True,
            "spec_lines": ["50回分相当 ／ 白無地箱＋名入れ帯", "※デザイン・回数調整可"],
        })
    for s in standard_items:
        shelf.append({
            "sku": s["sku"],
            "public_name": s["public_name"],
            "cat": s["cat"],
            "bal": s["bal"],
            "short_feature": s["short_feature"],
            "is_bom": False,
            "spec_lines": [],
        })
    return shelf


def build_set_visual_catalog_payload(
    set_plans: dict[str, dict[str, Any]],
    active_key: str,
    customer_name: str,
    staff: str,
    lots: int,
    target_margin_pct: float,
    extra_cost: float,
    custom_images: dict[str, str] | None = None,
    custom_hide_usage: set[str] | None = None,
) -> dict[str, Any]:
    """
    防災セット・ビジュアル中身カタログ用の完全ホワイトリストPayloadを構築する。
    ・原価・粗利・在庫・個別単体売価は1文字も含めない（バラ売り値切り防止＆社外秘遮断）。
    ・点数に応じて列数（3/3/4/5列）と特長表示有無を自動切替。
    ・BOM基準ロット割れ等は営業だけ気づける極小6pxドット用フラグ `has_secret_risk_dot` のみ保持。
    """
    cust_images = custom_images or {}
    hide_usage = custom_hide_usage or set()
    img_index = _load_catalog_image_index()
    smap = {x["sku"]: x for x in SET_STANDARD_ITEMS}
    cust_disp = _normalize_customer_honorific(customer_name)
    m_rate = min(0.85, max(0.05, float(target_margin_pct) / 100.0))

    plans_out: list[dict[str, Any]] = []
    for pk in ("A", "B", "C", "D"):
        if pk not in set_plans:
            continue
        pl = set_plans[pk]
        items_raw = pl.get("items", [])
        item_cost_sum = sum(float(x.get("cost", 0.0)) * int(x.get("qty", 1)) for x in items_raw)
        tot_cost = item_cost_sum + float(extra_cost)
        # 概算ご提供単価（目標粗利率から10円丸め自動算出）
        unit_price = max(500, int(round((tot_cost / (1.0 - m_rate)) / 10.0) * 10))
        has_secret_risk = any(
            bool(x.get("is_bom")) and int(x.get("base_lot", 0)) > 0 and lots < int(x.get("base_lot", 0)) * 0.5
            for x in items_raw
        )

        # 点数別の動的グリッド列数＆情報密度
        n_items = len(items_raw)
        if n_items <= 6:
            grid_cols, grid_cls, show_feat = 3, "grid-6", True
        elif n_items <= 9:
            grid_cols, grid_cls, show_feat = 3, "grid-9", True
        elif n_items <= 12:
            grid_cols, grid_cls, show_feat = 4, "grid-12", False
        else:
            grid_cols, grid_cls, show_feat = 5, "grid-15", False

        covered_bals = {str(x.get("bal", "")) for x in items_raw}
        balance_list = [
            {"code": code, "icon": ico, "label": lbl, "covered": (code in covered_bals)}
            for code, ico, lbl in BALANCE_5_CATS
        ]

        cards: list[dict[str, Any]] = []
        for it in items_raw:
            sku = str(it.get("sku", ""))
            pub_name = str(it.get("public_name") or it.get("name") or "防災アイテム")
            leaks = scan_client_leaks(pub_name)
            if leaks:
                raise ClientLeakError(f"社外出力をブロックしました（セット内『{pub_name}』に社外秘NG語 {leaks} を検出）。")
            is_bom = bool(it.get("is_bom", False))
            img_b64 = cust_images.get(sku, "")
            if not img_b64 and not is_bom and sku in smap:
                s_src = smap[sku]
                img_b64 = _generate_dummy_product_thumb_b64(sku, s_src["public_name"], s_src["icon_txt"], s_src["accent"])
            gal_b64s = [] if (is_bom or sku in hide_usage) else list(_load_product_gallery_b64s(sku, max_items=2))
            prod_url = "" if is_bom else str(img_index.get(sku, {}).get("product_url") or _SMILEKIDS_PRODUCT_URLS.get(sku, ""))
            cards.append({
                "sku": sku,
                "public_name": pub_name,
                "cat_short": str(it.get("cat", "")).split(" ", 1)[-1],
                "qty": int(it.get("qty", 1)),
                "short_feature": str(it.get("short_feature", ""))[:28],
                "is_bom_card": (is_bom and not img_b64),
                "spec_lines": it.get("spec_lines") or ["オリジナル仕様（回数・箱デザイン調整可）", "※ご要望に合わせ個別設計"],
                "img_b64": img_b64,
                "gallery_b64s": gal_b64s,
                "product_url": prod_url,
            })

        plans_out.append({
            "key": pk,
            "label": str(pl.get("label", f"{pk}案")),
            "is_active": (pk == active_key),
            "target_note": str(pl.get("target_note", "")),
            "storage_note": str(pl.get("storage_note", "")),
            "unit_price": unit_price,
            "total_pieces": sum(int(x.get("qty", 1)) for x in items_raw),
            "item_types_count": n_items,
            "grid_cols": grid_cols,
            "grid_cls": grid_cls,
            "show_feature": show_feat,
            "balance": balance_list,
            "has_secret_risk_dot": has_secret_risk,
            "cards": cards,
        })

    return {
        "customer_display": cust_disp,
        "proposal_date": date.today().strftime("%Y年%m月%d日"),
        "staff": str(staff or "担当"),
        "lots": int(lots),
        "plans": plans_out,
    }


def render_set_catalog_png_bytes(plan_payload: dict[str, Any], customer_display: str, staff: str, lots: int) -> bytes:
    """LINE・メール本文貼付用の1枚カタログ画像PNG（横1200px固定・Pillow日本語・豆腐文字ゼロ）。"""
    cards = plan_payload.get("cards", [])
    cols = 4 if len(cards) >= 4 else 3
    rows = max(1, math.ceil(len(cards) / cols))
    W = 1200
    gap = 16
    card_w = (W - 60 - (cols - 1) * gap) // cols
    card_h = 248
    thumb_box = 138
    top_h = 204
    foot_h = 56
    H = top_h + rows * (card_h + gap) + foot_h

    img = Image.new("RGB", (W, H), "#f8fafc")
    draw = ImageDraw.Draw(img)
    f_eyebrow = _pil_font(20, bold=True)
    f_title = _pil_font(34, bold=True)
    f_price = _pil_font(44, bold=True)
    f_card_t = _pil_font(17, bold=True)
    f_badge = _pil_font(15, bold=True)
    f_small = _pil_font(14, bold=False)

    # 上部ティール帯ヒーロー
    draw.rectangle([0, 0, W, 138], fill="#0f766e")
    draw.text((30, 18), f"{customer_display} ご提案用 ｜ 防災セット中身カタログ（想定 {lots:,}セット）", font=f_eyebrow, fill="#ccfbf1")
    draw.text((30, 54), str(plan_payload["label"])[:24], font=f_title, fill="#ffffff")
    draw.text((30, 100), str(plan_payload.get("storage_note", ""))[:36], font=f_small, fill="#a7f3d0")

    # 右上：大字単価
    p_str = f"¥{plan_payload['unit_price']:,}"
    pw = draw.textlength(p_str, font=f_price)
    draw.text((W - pw - 34, 34), p_str, font=f_price, fill="#ffffff")
    sub_p = f"参考ご提供単価(税別) ／ 計{plan_payload['total_pieces']}点"
    sw = draw.textlength(sub_p, font=f_small)
    draw.text((W - sw - 34, 92), sub_p, font=f_small, fill="#ccfbf1")

    # 防災バランス5カテゴリ帯（豆腐防止のためテキストバッジ）
    draw.rectangle([0, 138, W, 190], fill="#ffffff")
    draw.line([0, 190, W, 190], fill="#e2e8f0", width=2)
    draw.text((30, 155), "防災バランス：", font=f_badge, fill="#475569")
    bx = 160
    for b in plan_payload["balance"]:
        fill_c = "#0f766e" if b["covered"] else "#e2e8f0"
        txt_c = "#ffffff" if b["covered"] else "#94a3b8"
        lbl = f"{'OK ' if b['covered'] else '未 '}{b['label']}"
        bw = int(draw.textlength(lbl, font=f_badge)) + 24
        draw.rounded_rectangle([bx, 149, bx + bw, 179], radius=14, fill=fill_c)
        draw.text((bx + 12, 156), lbl, font=f_badge, fill=txt_c)
        bx += bw + 10

    # コンパクト4列（〜3列）写真グリッド
    start_x = (W - (cols * card_w + (cols - 1) * gap)) // 2
    for idx, cd in enumerate(cards):
        r = idx // cols
        c = idx % cols
        x0 = start_x + c * (card_w + gap)
        y0 = top_h + r * (card_h + gap)
        is_bom_c = bool(cd.get("is_bom_card"))
        bg_c = "#f0fdfa" if is_bom_c else "#ffffff"
        bd_c = "#0f766e" if is_bom_c else "#cbd5e1"
        draw.rounded_rectangle([x0, y0, x0 + card_w, y0 + card_h], radius=10, fill=bg_c, outline=bd_c, width=2)

        # 上部サムネ枠（コンパクト138px高）
        if cd.get("img_b64"):
            try:
                raw = base64.b64decode(cd["img_b64"])
                with Image.open(io.BytesIO(raw)) as th:
                    th_rgb = th.convert("RGB")
                    th_rgb.thumbnail((thumb_box, thumb_box))
                    px = x0 + (card_w - th_rgb.width) // 2
                    py = y0 + 10 + (thumb_box - th_rgb.height) // 2
                    img.paste(th_rgb, (px, py))
            except Exception:
                pass
        else:
            # オリジナル仕様カード（NO IMAGE禁止！）
            draw.rounded_rectangle([x0 + 16, y0 + 12, x0 + card_w - 16, y0 + thumb_box + 8], radius=8, fill="#ffffff", outline="#0f766e", width=2)
            draw.rounded_rectangle([x0 + 52, y0 + 24, x0 + card_w - 52, y0 + 50], radius=12, fill="#0f766e")
            tw_b = draw.textlength("オリジナル仕様", font=f_badge)
            draw.text((x0 + (card_w - tw_b) / 2, y0 + 29), "オリジナル仕様", font=f_badge, fill="#ffffff")
            draw.text((x0 + 28, y0 + 68), "御社仕様で個別設計可", font=f_card_t, fill="#0f766e")
            draw.text((x0 + 28, y0 + 98), "※デザイン・入数調整可", font=f_small, fill="#475569")

        # 2個以上のときだけ右上 ×N 丸バッジ
        if int(cd.get("qty", 1)) >= 2:
            q_lbl = f"x{cd['qty']}"
            draw.rounded_rectangle([x0 + card_w - 52, y0 + 10, x0 + card_w - 10, y0 + 36], radius=12, fill="#0f766e")
            draw.text((x0 + card_w - 41, y0 + 15), q_lbl, font=f_badge, fill="#ffffff")

        # カテゴリ小タグ＋商品名（最大2行）
        draw.text((x0 + 12, y0 + thumb_box + 18), f"[{cd['cat_short']}]", font=f_small, fill="#0f766e")
        ty = y0 + thumb_box + 40
        for ln in _pil_wrap_by_width(draw, cd["public_name"], f_card_t, card_w - 24, max_lines=2):
            draw.text((x0 + 12, ty), ln, font=f_card_t, fill="#0f172a")
            ty += 22

    # フッター注記
    draw.text((30, H - 36), f"※数量・仕様確定後に正式お見積りをご提示いたします。 ／ 担当：{staff}", font=f_small, fill="#64748b")
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def render_multi_set_catalog_html(catalog_payload: dict[str, Any]) -> str:
    """
    複数防災セットまとめHTMLカタログ（1頁目＝比較サマリー、2頁目以降＝1セット＝A4横1頁固定＋スマホ2列対応）。
    企画カタログスタジオ（Chapter 2）と完全統一されたティール #0f766e 文法。
    """
    esc = html.escape
    cust = esc(catalog_payload["customer_display"])
    pdate = esc(catalog_payload["proposal_date"])
    staff = esc(catalog_payload["staff"])
    lots = int(catalog_payload["lots"])
    plans = catalog_payload["plans"]

    # 1頁目：A/B/C横並び比較表紙
    comp_cards = ""
    for pl in plans:
        bal_str = " ".join(
            f"<span class='b-pill {'b-on' if b['covered'] else 'b-off'}'>{b['icon']}{esc(b['label'])}</span>"
            for b in pl["balance"]
        )
        comp_cards += f"""
        <div class="sum-card {'sum-act' if pl['is_active'] else ''}">
          <div class="sum-lbl">{esc(pl['label'])}</div>
          <div class="sum-price">¥{pl['unit_price']:,}<span class="per"> / セット（税別）</span></div>
          <div class="sum-meta">入り点数：計{pl['total_pieces']}点（{pl['item_types_count']}品目） ／ {esc(pl['storage_note'])}</div>
          <div class="sum-note">{esc(pl['target_note'])}</div>
          <div class="bal-row">{bal_str}</div>
        </div>
        """

    # 2頁目以降（前半）：各セット中身構成（メイン写真1枚ずつのみ・A4横1頁固定）
    pages_html = ""
    unique_items: dict[str, dict[str, Any]] = {}
    unique_plan_refs: dict[str, list[str]] = {}
    for pl in plans:
        bal_str = " ".join(
            f"<span class='b-pill {'b-on' if b['covered'] else 'b-off'}'>{b['icon']} {esc(b['label'])}</span>"
            for b in pl["balance"]
        )
        cards_html = ""
        for cd in pl["cards"]:
            sku_u = str(cd.get("sku") or cd["public_name"])
            if not cd["is_bom_card"]:
                if sku_u not in unique_items:
                    unique_items[sku_u] = cd
                    unique_plan_refs[sku_u] = []
                if pl["key"] not in unique_plan_refs[sku_u]:
                    unique_plan_refs[sku_u].append(pl["key"])
            qty_badge = f"<span class='q-badge'>×{cd['qty']}</span>" if cd["qty"] >= 2 else ""
            feat_html = f"<div class='c-feat'>{esc(cd['short_feature'])}</div>" if (pl["show_feature"] and cd["short_feature"]) else ""
            purl = cd.get("product_url", "")
            if cd["is_bom_card"]:
                thumb_html = (
                    f"<div class='thumb bom-thumb'>{qty_badge}"
                    f"<div class='bom-tag'>✨ オリジナル仕様</div>"
                    f"<div class='bom-spec'>{esc(cd['spec_lines'][0])}</div>"
                    f"<div class='bom-sub'>{esc(cd['spec_lines'][-1])}</div></div>"
                )
            else:
                thumb_html = f"<div class='thumb'>{qty_badge}<img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{esc(cd['public_name'])}' /></div>"
            link_tag = (
                f"<a class='c-link' href='{esc(purl)}' target='_blank' rel='noopener noreferrer'>↗ 公式ページ</a>"
                if purl
                else ""
            )
            cards_html += f"""
            <div class="item-card">
              {thumb_html}
              <div class="c-meta-row"><span class="c-cat">{esc(cd['cat_short'])}</span>{link_tag}</div>
              <div class="c-name">{esc(cd['public_name'])}</div>
              {feat_html}
            </div>
            """

        pages_html += f"""
        <section class="cat-page">
          <div class="hero-band">
            <div class="h-left">
              <div class="h-cust">{cust} ご提案カタログ（想定 {lots:,}セット）</div>
              <h2>{esc(pl['label'])}</h2>
              <div class="h-sub">{esc(pl['target_note'])} ／ {esc(pl['storage_note'])}</div>
            </div>
            <div class="h-mid">{bal_str}</div>
            <div class="h-right">
              <div class="h-plbl">参考ご提供単価（税別）</div>
              <div class="h-price">¥{pl['unit_price']:,}</div>
              <div class="h-cnt">計 {pl['total_pieces']}点（{pl['item_types_count']}品目）</div>
            </div>
          </div>
          <div class="item-grid {pl['grid_cls']}" style="grid-template-columns: repeat({pl['grid_cols']}, 1fr);">
            {cards_html}
          </div>
          <div class="page-foot">※数量・仕様確定後に正式お見積りをご提示いたします。個別商品の単体販売価格は含みません。 ／ ご提案日：{pdate} ／ 担当：{staff}</div>
        </section>
        """

    # 後半：採用アイテム詳細カタログ（全案の採用商品を重複なし1品番1回だけ・1.35:1:1横並び＆200px軽量base64）
    detail_cards_html = ""
    for sku_u, cd in unique_items.items():
        purl = cd.get("product_url", "")
        gals = cd.get("gallery_b64s") or []
        plan_badges = "".join(f"<span class='ref-p'>{esc(pk)}案</span>" for pk in unique_plan_refs.get(sku_u, []))
        link_btn = (
            f"<a class='c-link' href='{esc(purl)}' target='_blank' rel='noopener noreferrer'>↗ 公式ページ</a>"
            if purl
            else ""
        )
        if gals:
            cols_tpl = "1.35fr 1fr 1fr" if len(gals) >= 2 else "1.35fr 1fr"
            imgs_strip = f"<div class='dt-ph dt-main'><img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{esc(cd['public_name'])}' /></div>"
            for gb in gals[:2]:
                imgs_strip += f"<div class='dt-ph'><img src='data:image/jpeg;base64,{gb}' alt='使用イメージ' /></div>"
            detail_cards_html += f"""
            <div class="dt-card">
              <div class="dt-strip" style="grid-template-columns: {cols_tpl};">{imgs_strip}</div>
              <div class="dt-foot">
                <div>
                  <div class="dt-meta"><span class="c-cat">{esc(cd['cat_short'])}</span> {plan_badges}</div>
                  <div class="dt-name">{esc(cd['public_name'])}</div>
                  <div class="c-feat">{esc(cd['short_feature'])}</div>
                </div>
                <div style="flex-shrink:0;">{link_btn}</div>
              </div>
            </div>
            """
        else:
            detail_cards_html += f"""
            <div class="dt-card dt-single">
              <div class="dt-ph dt-main" style="height:112px;"><img src="data:image/jpeg;base64,{cd['img_b64']}" alt="{esc(cd['public_name'])}" /></div>
              <div class="dt-sbody">
                <div class="dt-meta"><span class="c-cat">{esc(cd['cat_short'])}</span> {plan_badges}</div>
                <div class="dt-name">{esc(cd['public_name'])}</div>
                <div class="c-feat">{esc(cd['short_feature'])}</div>
                <div style="margin-top:auto;padding-top:6px;">{link_btn}</div>
              </div>
            </div>
            """

    detail_section_html = f"""
    <section class="cat-page detail-catalog-sec last-page">
      <div class="cover-head" style="margin-bottom:12px;">
        <div>
          <div class="h-cust">{cust} 採用アイテム詳細カタログ（全{len(unique_items)}品番・重複なし）</div>
          <h2 style="margin:2px 0 0;font-size:19px;">スマイルキッズ 採用商品・使用イメージ一覧</h2>
        </div>
        <div style="font-size:11.5px;color:#475569;text-align:right;">各案に採用した商品の詳細カット一覧<br/>ご提案日：{pdate} ／ 担当：{staff}</div>
      </div>
      <div class="dt-grid">{detail_cards_html}</div>
      <div class="page-foot">※詳細仕様は各商品の「↗ 公式ページ」よりご覧いただけます。 ／ 担当：{staff}</div>
    </section>
    """ if unique_items else ""

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{cust} 防災セット中身カタログ</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; color: #0f172a; margin: 0; padding: 14px; background: #f1f5f9; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .print-bar {{ max-width: 1120px; margin: 0 auto 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; background: #0f172a; color: #fff; padding: 10px 16px; border-radius: 8px; font-size: 13px; }}
  .print-ctl {{ display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }}
  .print-chk {{ display: inline-flex; align-items: center; gap: 5px; font-size: 12px; color: #e2e8f0; cursor: pointer; }}
  .print-btn {{ background: #0f766e; color: #fff; border: none; padding: 7px 14px; border-radius: 6px; font-weight: 700; cursor: pointer; }}
  .cat-page {{ max-width: 1120px; margin: 0 auto 18px; background: #ffffff; border-top: 6px solid #0f766e; border-radius: 10px; padding: 18px 22px; box-shadow: 0 2px 10px rgba(15,23,42,.06); }}
  .cover-head {{ display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #e2e8f0; padding-bottom: 10px; margin-bottom: 16px; }}
  .sum-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; }}
  .sum-card {{ border: 1px solid #cbd5e1; border-radius: 10px; padding: 14px; background: #ffffff; }}
  .sum-act {{ border: 2px solid #0f766e; background: #f0fdfa; }}
  .sum-lbl {{ font-size: 15px; font-weight: 800; color: #0f172a; }}
  .sum-price {{ font-size: 26px; font-weight: 900; color: #0f766e; margin: 6px 0; }}
  .sum-price .per {{ font-size: 12px; color: #475569; font-weight: 600; }}
  .sum-meta {{ font-size: 12px; color: #334155; font-weight: 700; }}
  .sum-note {{ font-size: 12px; color: #475569; margin: 6px 0 8px; }}
  .hero-band {{ display: flex; justify-content: space-between; align-items: center; gap: 12px; border-bottom: 2px solid #e2e8f0; padding-bottom: 10px; margin-bottom: 12px; flex-wrap: wrap; }}
  .h-cust {{ font-size: 12px; color: #0f766e; font-weight: 700; }}
  .hero-band h2 {{ margin: 2px 0; font-size: 20px; color: #0f172a; }}
  .h-sub {{ font-size: 12px; color: #475569; }}
  .h-mid {{ display: flex; flex-wrap: wrap; gap: 5px; max-width: 340px; }}
  .b-pill {{ font-size: 11px; font-weight: 700; padding: 3px 8px; border-radius: 999px; }}
  .b-on {{ background: #0f766e; color: #ffffff; }}
  .b-off {{ background: #f1f5f9; color: #94a3b8; }}
  .h-right {{ text-align: right; }}
  .h-plbl {{ font-size: 11px; color: #64748b; }}
  .h-price {{ font-size: 28px; font-weight: 900; color: #0f172a; line-height: 1.1; }}
  .h-cnt {{ font-size: 12px; color: #0f766e; font-weight: 700; }}
  .item-grid {{ display: grid; gap: 10px; }}
  .item-card {{ border: 1px solid #e2e8f0; border-radius: 8px; padding: 8px; background: #ffffff; display: flex; flex-direction: column; }}
  .thumb {{ position: relative; height: 138px; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 6px; padding: 6px; display: flex; align-items: center; justify-content: center; overflow: hidden; }}
  .thumb img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .c-meta-row {{ display: flex; justify-content: space-between; align-items: center; margin-top: 6px; gap: 4px; }}
  .c-link {{ font-size: 10px; color: #0f766e; font-weight: 700; text-decoration: none; background: #f0fdfa; border: 1px solid #99f6e4; padding: 2px 7px; border-radius: 999px; white-space: nowrap; }}
  .c-link:hover {{ background: #0f766e; color: #fff; }}
  .bom-thumb {{ background: #f0fdfa; border: 1.5px dashed #0f766e; flex-direction: column; text-align: center; gap: 4px; padding: 10px; }}
  .bom-tag {{ background: #0f766e; color: #fff; font-size: 11px; font-weight: 800; padding: 2px 8px; border-radius: 999px; }}
  .bom-spec {{ font-size: 12px; font-weight: 800; color: #065f46; }}
  .bom-sub {{ font-size: 10.5px; color: #475569; }}
  .q-badge {{ position: absolute; top: 5px; right: 5px; background: #0f766e; color: #fff; font-size: 11px; font-weight: 800; padding: 2px 7px; border-radius: 999px; }}
  .c-cat {{ font-size: 10.5px; color: #0f766e; font-weight: 700; }}
  .c-name {{ font-size: 12.5px; font-weight: 800; color: #0f172a; line-height: 1.3; margin-top: 2px; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }}
  .c-feat {{ font-size: 11px; color: #475569; margin-top: 2px; }}
  .dt-grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 10px; }}
  .dt-card {{ border: 1px solid #e2e8f0; border-radius: 8px; padding: 9px; background: #ffffff; display: flex; flex-direction: column; gap: 7px; break-inside: avoid; }}
  .dt-single {{ display: grid; grid-template-columns: 128px 1fr; gap: 10px; align-items: stretch; }}
  .dt-sbody {{ display: flex; flex-direction: column; }}
  .dt-strip {{ display: grid; gap: 6px; }}
  .dt-ph {{ height: 108px; background: #fff; border: 1px solid #e2e8f0; border-radius: 6px; padding: 4px; display: flex; align-items: center; justify-content: center; overflow: hidden; }}
  .dt-main {{ border-color: #cbd5e1; }}
  .dt-ph img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .dt-foot {{ display: flex; justify-content: space-between; align-items: flex-end; gap: 8px; }}
  .dt-meta {{ display: flex; align-items: center; gap: 4px; flex-wrap: wrap; }}
  .ref-p {{ font-size: 9.5px; font-weight: 700; color: #334155; background: #f1f5f9; border: 1px solid #cbd5e1; padding: 0 5px; border-radius: 999px; }}
  .dt-name {{ font-size: 12.5px; font-weight: 800; color: #0f172a; margin-top: 2px; }}
  .page-foot {{ margin-top: auto; padding-top: 8px; font-size: 11px; color: #64748b; text-align: right; }}
  body.hide-detail-print .detail-catalog-sec {{ opacity: 0.45; }}
  @media screen and (max-width: 768px) {{
    body {{ padding: 6px; }}
    .sum-grid, .dt-grid {{ grid-template-columns: 1fr; }}
    .item-grid {{ grid-template-columns: repeat(2, 1fr) !important; }}
    .h-right {{ text-align: left; }}
  }}
  @media print {{
    @page {{ size: A4 landscape; margin: 8mm; }}
    body {{ background: #fff; padding: 0; }}
    .print-bar, .c-link {{ display: none; }}
    body.hide-detail-print .detail-catalog-sec {{ display: none !important; }}
    .cat-page {{ max-width: 100%; height: 190mm; overflow: hidden; break-after: page; page-break-after: always; display: flex; flex-direction: column; box-shadow: none; margin: 0; padding: 10px 14px; }}
    .detail-catalog-sec {{ height: auto !important; overflow: visible !important; break-after: auto !important; page-break-after: auto !important; }}
    .cat-page.last-page {{ break-after: auto; page-break-after: auto; }}
    .grid-6 .thumb {{ height: 48mm; aspect-ratio: auto; }}
    .grid-9 .thumb {{ height: 32mm; aspect-ratio: auto; }}
    .grid-12 .thumb {{ height: 30mm; aspect-ratio: auto; }}
    .grid-15 .thumb {{ height: 28mm; aspect-ratio: auto; }}
    .dt-ph {{ height: 28mm; }}
  }}
</style>
</head>
<body>
<div class="print-bar">
  <span>📄 {cust} 向け 防災セット中身ビジュアルカタログ（A4横印刷・オフライン完全対応）</span>
  <div class="print-ctl">
    <label class="print-chk"><input type="checkbox" checked onchange="document.body.classList.toggle('hide-detail-print', !this.checked)" /> 後半『採用アイテム詳細カタログ』も印刷に含める</label>
    <button class="print-btn" onclick="window.print()">🖨️ A4横 PDF印刷</button>
  </div>
</div>
<section class="cat-page">
  <div class="cover-head">
    <div><div class="h-cust">{cust}</div><h1 style="margin:2px 0 0;font-size:22px;">オリジナル防災セット 比較カタログ（ご想定 {lots:,}セット）</h1></div>
    <div style="font-size:12px;color:#475569;text-align:right;">ご提案日：{pdate}<br/>担当：{staff}</div>
  </div>
  <div class="sum-grid">{comp_cards}</div>
  <div class="page-foot">次ページより各セット構成と、巻末に採用アイテムの使用イメージ詳細カタログを掲載しています。 ／ ※価格は参考ご提供単価（税別）です。</div>
</section>
{pages_html}
{detail_section_html}
</body>
</html>"""


# =========================================================================
# 2.5 単品ピックアップ・商品提案カタログ（セット価格なし・純粋メーカー提案モード）
# =========================================================================
SINGLE_PROPOSAL_PRESETS: dict[str, dict[str, Any]] = {
    "rain": {
        "key": "rain",
        "btn_label": "☔ 梅雨・停電対策（6品番）",
        "theme_title": "梅雨・台風・停電対策 スマイルキッズおすすめ商品ご提案",
        "subtitle": "豪雨・停電シーズン前の売場企画・チラシ特集向け厳選6品番",
        "buyer_message": "季節売場・特設コーナー向けの主力アイテムをピックアップいたしました。ご発注数量・納品形態に合わせた個別お見積りをすぐにご提示いたします。",
        "skus": ["ADL-006", "KLA-3404SA", "ATP-20", "ABO-3410", "ABO-1906", "ABO-3504"],
        "rep_notes": {
            "ADL-006": "電池不要の手回し＋ソーラーで店頭実演ウケ抜群",
            "ATP-20": "揺れで自動点灯！寝室・廊下の定番リピート品",
            "ABO-3410": "省スペースで陳列しやすく停電・断水企画の鉄板",
        },
    },
    "car": {
        "key": "car",
        "btn_label": "🚗 車載・立ち往生対策（5品番）",
        "theme_title": "車載・大雪立ち往生対策 コンパクト防災アイテムご提案",
        "subtitle": "カー用品売場・法人営業車向け・トランク常備おすすめ5品番",
        "buyer_message": "営業車・社用車やカー用品コーナーへそのまま導入いただけるコンパクト定番を厳選しました。名入れ帯やアソート展開もご相談可能です。",
        "skus": ["ADH-100", "ATP-20", "ABO-3410", "ABO-094", "ABO-097"],
        "rep_notes": {
            "ADH-100": "水没・閉じ込め対策の必須アイテム。カー売場相性◎",
            "ABO-097": "車中泊・渋滞時のトイレ目隠し＋防寒の2Way訴求",
        },
    },
    "corp": {
        "key": "corp",
        "btn_label": "🏢 法人備蓄・トイレ強化（6品番）",
        "theme_title": "法人・オフィス備蓄強化 トイレ＆防寒おすすめご提案",
        "subtitle": "従業員向け備蓄見直し・生協カタログ企画向け厳選6品番",
        "buyer_message": "近年お問い合わせが急増している「簡易トイレ」と「避難所防寒」の売れ筋6品番です。サンプル手配・仕様書提出も即日対応いたします。",
        "skus": ["KBO-3530", "ABO-3430", "ABO-7010", "ABO-4030", "ABO-099", "ABO-181"],
        "rep_notes": {
            "KBO-3530": "普段はスツール・非常時は備蓄庫としてオフィス導入急増中",
            "ABO-7010": "水で洗えて衛生的。法人・自治体案件で指名買い多数",
        },
    },
}


def build_default_single_proposal(preset_key: str = "rain") -> dict[str, Any]:
    """単品ピックアップ・商品提案カタログの初期データを作成する。"""
    pre = SINGLE_PROPOSAL_PRESETS.get(preset_key, SINGLE_PROPOSAL_PRESETS["rain"])
    smap = {x["sku"]: x for x in SET_STANDARD_ITEMS}
    rep_notes = pre.get("rep_notes", {})
    items: list[dict[str, Any]] = []
    for sku in pre["skus"]:
        s = smap.get(sku)
        if not s:
            continue
        items.append({
            "sku": s["sku"],
            "name": s["name"],
            "public_name": s["public_name"],
            "short_feature": s["short_feature"],
            "cat": s["cat"],
            "bal": s["bal"],
            "is_bom": False,
            "rep_note": str(rep_notes.get(sku, "")),
            "msrp_hint": f"参考上代 ¥{int(round(float(s['sell']) * 1.45 / 100.0) * 100):,}（税別）",
        })
    return {
        "preset_key": pre["key"],
        "theme_title": pre["theme_title"],
        "subtitle": pre["subtitle"],
        "buyer_message": pre["buyer_message"],
        "show_msrp": False,
        "items": items,
    }


def build_single_catalog_payload(
    single_prop: dict[str, Any],
    customer_name: str,
    staff: str,
    custom_images: dict[str, str] | None = None,
    custom_hide_usage: set[str] | None = None,
) -> dict[str, Any]:
    """
    単品ピックアップ・商品提案カタログ用の完全ホワイトリストPayload。
    ・セット合計金額・原価・粗利・仕切価格・在庫数は1文字も含めない。
    ・テキスト全項目へ社外秘NGワード検閲（scan_client_leaks）を適用し、違反時は即ブロック。
    """
    cust_images = custom_images or {}
    hide_usage = custom_hide_usage or set()
    img_index = _load_catalog_image_index()
    smap = {x["sku"]: x for x in SET_STANDARD_ITEMS}
    cust_disp = _normalize_customer_honorific(customer_name)

    theme_title = str(single_prop.get("theme_title") or "おすすめ商品ご提案カタログ").strip()
    subtitle = str(single_prop.get("subtitle") or "").strip()
    buyer_msg = str(single_prop.get("buyer_message") or "").strip()
    show_msrp = bool(single_prop.get("show_msrp", False))

    for fld_lbl, fld_val in (("テーマ見出し", theme_title), ("サブ見出し", subtitle), ("バイヤー様へのひとこと", buyer_msg)):
        leaks = scan_client_leaks(fld_val)
        if leaks:
            raise ClientLeakError(f"社外出力をブロックしました（{fld_lbl}に社外秘NG語 {leaks} を検出）。")

    cards: list[dict[str, Any]] = []
    for it in single_prop.get("items", []):
        sku = str(it.get("sku", ""))
        pub_name = str(it.get("public_name") or it.get("name") or "おすすめ商品").strip()
        rep_note = str(it.get("rep_note", "")).strip()
        msrp_hint = str(it.get("msrp_hint", "")).strip() if show_msrp else ""
        for fld_lbl, fld_val in ((f"商品名『{pub_name}』", pub_name), (f"おすすめメモ『{rep_note}』", rep_note)):
            leaks = scan_client_leaks(fld_val)
            if leaks:
                raise ClientLeakError(f"社外出力をブロックしました（{fld_lbl}に社外秘NG語 {leaks} を検出）。")
        is_bom = bool(it.get("is_bom", False))
        img_b64 = cust_images.get(sku, "")
        if not img_b64 and not is_bom and sku in smap:
            s_src = smap[sku]
            img_b64 = _generate_dummy_product_thumb_b64(sku, s_src["public_name"], s_src["icon_txt"], s_src["accent"])
        gal_b64s = [] if (is_bom or sku in hide_usage) else list(_load_product_gallery_b64s(sku, max_items=2))
        prod_url = "" if is_bom else str(img_index.get(sku, {}).get("product_url") or _SMILEKIDS_PRODUCT_URLS.get(sku, ""))
        cards.append({
            "sku": sku,
            "public_name": pub_name,
            "cat_short": str(it.get("cat", "")).split(" ", 1)[-1],
            "short_feature": str(it.get("short_feature", ""))[:32],
            "rep_note": rep_note[:44],
            "msrp_hint": msrp_hint,
            "is_bom_card": (is_bom and not img_b64),
            "spec_lines": it.get("spec_lines") or ["オリジナル仕様（回数・箱デザイン調整可）", "※ご要望に合わせ個別設計"],
            "img_b64": img_b64,
            "gallery_b64s": gal_b64s,
            "product_url": prod_url,
        })

    return {
        "customer_display": cust_disp,
        "proposal_date": date.today().strftime("%Y年%m月%d日"),
        "staff": str(staff or "担当"),
        "theme_title": theme_title,
        "subtitle": subtitle,
        "buyer_message": buyer_msg,
        "show_msrp": show_msrp,
        "item_count": len(cards),
        "cards": cards,
    }


def render_single_catalog_png_bytes(payload: dict[str, Any]) -> bytes:
    """LINE・メール貼付用の単品おすすめ商品チラシPNG（横1200px・セット金額なし・Pillow日本語）。"""
    cards = payload.get("cards", [])
    cols = 4 if len(cards) >= 4 else max(1, len(cards))
    rows = max(1, math.ceil(max(1, len(cards)) / cols))
    W = 1200
    gap = 16
    card_w = (W - 60 - (cols - 1) * gap) // cols
    card_h = 266
    thumb_box = 138
    top_h = 178
    foot_h = 56
    H = top_h + rows * (card_h + gap) + foot_h

    img = Image.new("RGB", (W, H), "#f8fafc")
    draw = ImageDraw.Draw(img)
    f_eyebrow = _pil_font(19, bold=True)
    f_title = _pil_font(31, bold=True)
    f_badge_big = _pil_font(22, bold=True)
    f_card_t = _pil_font(16, bold=True)
    f_badge = _pil_font(14, bold=True)
    f_small = _pil_font(13, bold=False)

    # 上部ティール帯（セット価格なし・テーマ提案ヒーロー）
    draw.rectangle([0, 0, W, 142], fill="#0f766e")
    draw.text((30, 18), f"{payload['customer_display']} ご提案用 ｜ スマイルキッズ おすすめ商品ピックアップ", font=f_eyebrow, fill="#ccfbf1")
    draw.text((30, 52), str(payload["theme_title"])[:30], font=f_title, fill="#ffffff")
    if payload.get("subtitle"):
        draw.text((30, 98), str(payload["subtitle"])[:46], font=f_small, fill="#a7f3d0")

    # 右上：厳選N品番バッジ
    cnt_lbl = f"厳選 {payload['item_count']} 品番"
    cw = int(draw.textlength(cnt_lbl, font=f_badge_big)) + 34
    draw.rounded_rectangle([W - cw - 30, 44, W - 30, 94], radius=24, fill="#ffffff")
    draw.text((W - cw - 13, 56), cnt_lbl, font=f_badge_big, fill="#0f766e")

    # 商品グリッド
    start_x = (W - (cols * card_w + (cols - 1) * gap)) // 2
    for idx, cd in enumerate(cards):
        r = idx // cols
        c = idx % cols
        x0 = start_x + c * (card_w + gap)
        y0 = top_h + r * (card_h + gap)
        is_bom_c = bool(cd.get("is_bom_card"))
        draw.rounded_rectangle(
            [x0, y0, x0 + card_w, y0 + card_h],
            radius=10,
            fill="#f0fdfa" if is_bom_c else "#ffffff",
            outline="#0f766e" if is_bom_c else "#cbd5e1",
            width=2,
        )
        if cd.get("img_b64"):
            try:
                raw = base64.b64decode(cd["img_b64"])
                with Image.open(io.BytesIO(raw)) as th:
                    th_rgb = th.convert("RGB")
                    th_rgb.thumbnail((thumb_box, thumb_box))
                    px = x0 + (card_w - th_rgb.width) // 2
                    py = y0 + 10 + (thumb_box - th_rgb.height) // 2
                    img.paste(th_rgb, (px, py))
            except Exception:
                pass
        else:
            draw.rounded_rectangle([x0 + 16, y0 + 12, x0 + card_w - 16, y0 + thumb_box + 8], radius=8, fill="#ffffff", outline="#0f766e", width=2)
            tw_b = draw.textlength("オリジナル仕様", font=f_badge)
            draw.text((x0 + (card_w - tw_b) / 2, y0 + 62), "オリジナル仕様", font=f_badge, fill="#0f766e")

        draw.text((x0 + 12, y0 + thumb_box + 16), f"[{cd['cat_short']}]", font=f_small, fill="#0f766e")
        ty = y0 + thumb_box + 36
        for ln in _pil_wrap_by_width(draw, cd["public_name"], f_card_t, card_w - 24, max_lines=2):
            draw.text((x0 + 12, ty), ln, font=f_card_t, fill="#0f172a")
            ty += 21
        sub_line = cd.get("rep_note") or cd.get("short_feature") or ""
        if sub_line:
            ln_s = _pil_wrap_by_width(draw, sub_line, f_small, card_w - 24, max_lines=1)[0]
            draw.text((x0 + 12, y0 + card_h - 24), ln_s, font=f_small, fill="#475569")

    draw.text(
        (30, H - 36),
        f"※ご発注数量・納品形態に応じたお見積りを個別にご提示いたします。 ／ ご提案日：{payload['proposal_date']} ／ 担当：{payload['staff']}",
        font=f_small,
        fill="#64748b",
    )
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def render_single_catalog_html(payload: dict[str, Any]) -> str:
    """
    単品ピックアップ・商品提案カタログHTML（A4横印刷・オフライン完結・セット金額なし）。
    ・1頁目：テーマ表紙＆コンパクト一覧（メイン写真1枚）
    ・2頁目以降（印刷チェック切替対応）：1.35:1:1 被りゼロ使用写真3枚＋特長＋営業おすすめメモ＋公式リンク
    """
    esc = html.escape
    cust = esc(payload["customer_display"])
    pdate = esc(payload["proposal_date"])
    staff = esc(payload["staff"])
    theme = esc(payload["theme_title"])
    sub = esc(payload.get("subtitle", ""))
    bmsg = esc(payload.get("buyer_message", ""))
    cards = payload.get("cards", [])
    n_cards = len(cards)
    ov_cols = 3 if n_cards <= 6 else (4 if n_cards <= 12 else 5)

    # 1頁目：コンパクト一覧カード
    ov_cards_html = ""
    detail_cards_html = ""
    for cd in cards:
        purl = cd.get("product_url", "")
        gals = cd.get("gallery_b64s") or []
        link_btn = (
            f"<a class='c-link' href='{esc(purl)}' target='_blank' rel='noopener noreferrer'>↗ 公式ページ</a>"
            if purl
            else ""
        )
        msrp_html = f"<div class='msrp-lbl'>{esc(cd['msrp_hint'])}</div>" if cd.get("msrp_hint") else ""
        note_html = f"<div class='rep-note'>💡 {esc(cd['rep_note'])}</div>" if cd.get("rep_note") else ""

        if cd["is_bom_card"]:
            ov_thumb = (
                f"<div class='thumb bom-thumb'><div class='bom-tag'>✨ オリジナル仕様</div>"
                f"<div class='bom-spec'>{esc(cd['spec_lines'][0])}</div></div>"
            )
            detail_cards_html += f"""
            <div class="dt-card">
              <div class="dt-ph bom-thumb" style="height:112px;"><div class="bom-tag">✨ オリジナル仕様</div><div class="bom-spec">{esc(cd['spec_lines'][0])}</div></div>
              <div class="dt-foot"><div><span class="c-cat">{esc(cd['cat_short'])}</span><div class="dt-name">{esc(cd['public_name'])}</div><div class="c-feat">{esc(cd['short_feature'])}</div>{note_html}{msrp_html}</div></div>
            </div>"""
        else:
            ov_thumb = f"<div class='thumb'><img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{esc(cd['public_name'])}' /></div>"
            if gals:
                cols_tpl = "1.35fr 1fr 1fr" if len(gals) >= 2 else "1.35fr 1fr"
                imgs_strip = f"<div class='dt-ph dt-main'><img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{esc(cd['public_name'])}' /></div>"
                for gb in gals[:2]:
                    imgs_strip += f"<div class='dt-ph'><img src='data:image/jpeg;base64,{gb}' alt='使用イメージ' /></div>"
                detail_cards_html += f"""
                <div class="dt-card">
                  <div class="dt-strip" style="grid-template-columns: {cols_tpl};">{imgs_strip}</div>
                  <div class="dt-foot">
                    <div>
                      <span class="c-cat">{esc(cd['cat_short'])}</span>
                      <div class="dt-name">{esc(cd['public_name'])}</div>
                      <div class="c-feat">{esc(cd['short_feature'])}</div>
                      {note_html}{msrp_html}
                    </div>
                    <div style="flex-shrink:0;">{link_btn}</div>
                  </div>
                </div>"""
            else:
                detail_cards_html += f"""
                <div class="dt-card dt-single">
                  <div class="dt-ph dt-main" style="height:118px;"><img src="data:image/jpeg;base64,{cd['img_b64']}" alt="{esc(cd['public_name'])}" /></div>
                  <div class="dt-sbody">
                    <span class="c-cat">{esc(cd['cat_short'])}</span>
                    <div class="dt-name">{esc(cd['public_name'])}</div>
                    <div class="c-feat">{esc(cd['short_feature'])}</div>
                    {note_html}{msrp_html}
                    <div style="margin-top:auto;padding-top:6px;text-align:right;">{link_btn}</div>
                  </div>
                </div>"""

        ov_cards_html += f"""
        <div class="item-card">
          {ov_thumb}
          <div class="c-meta-row"><span class="c-cat">{esc(cd['cat_short'])}</span>{link_btn}</div>
          <div class="c-name">{esc(cd['public_name'])}</div>
          <div class="c-feat">{esc(cd['short_feature'])}</div>
          {msrp_html}
        </div>"""

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{cust} {theme}</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; color: #0f172a; margin: 0; padding: 14px; background: #f1f5f9; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .print-bar {{ max-width: 1120px; margin: 0 auto 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; background: #0f172a; color: #fff; padding: 10px 16px; border-radius: 8px; font-size: 13px; }}
  .print-ctl {{ display: flex; align-items: center; gap: 12px; flex-wrap: wrap; }}
  .print-chk {{ display: inline-flex; align-items: center; gap: 5px; font-size: 12px; color: #e2e8f0; cursor: pointer; }}
  .print-btn {{ background: #0f766e; color: #fff; border: none; padding: 7px 14px; border-radius: 6px; font-weight: 700; cursor: pointer; }}
  .cat-page {{ max-width: 1120px; margin: 0 auto 18px; background: #ffffff; border-top: 6px solid #0f766e; border-radius: 10px; padding: 18px 22px; box-shadow: 0 2px 10px rgba(15,23,42,.06); }}
  .hero-band {{ display: flex; justify-content: space-between; align-items: flex-end; gap: 12px; border-bottom: 2px solid #e2e8f0; padding-bottom: 10px; margin-bottom: 12px; flex-wrap: wrap; }}
  .h-cust {{ font-size: 12px; color: #0f766e; font-weight: 800; }}
  .hero-band h1 {{ margin: 2px 0; font-size: 21px; color: #0f172a; }}
  .h-sub {{ font-size: 12px; color: #475569; }}
  .msg-box {{ background: #f0fdfa; border-left: 4px solid #0f766e; padding: 9px 14px; border-radius: 6px; font-size: 12.5px; color: #134e4a; margin-bottom: 14px; }}
  .item-grid {{ display: grid; gap: 10px; }}
  .item-card {{ border: 1px solid #e2e8f0; border-radius: 8px; padding: 8px; background: #ffffff; display: flex; flex-direction: column; }}
  .thumb {{ height: 136px; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 6px; padding: 6px; display: flex; align-items: center; justify-content: center; overflow: hidden; }}
  .thumb img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .bom-thumb {{ background: #f0fdfa; border: 1.5px dashed #0f766e; flex-direction: column; text-align: center; gap: 4px; padding: 10px; }}
  .bom-tag {{ background: #0f766e; color: #fff; font-size: 11px; font-weight: 800; padding: 2px 8px; border-radius: 999px; }}
  .bom-spec {{ font-size: 12px; font-weight: 800; color: #065f46; }}
  .c-meta-row {{ display: flex; justify-content: space-between; align-items: center; margin-top: 6px; gap: 4px; }}
  .c-cat {{ font-size: 10.5px; color: #0f766e; font-weight: 800; }}
  .c-link {{ font-size: 10px; color: #0f766e; font-weight: 700; text-decoration: none; background: #f0fdfa; border: 1px solid #99f6e4; padding: 2px 7px; border-radius: 999px; white-space: nowrap; }}
  .c-link:hover {{ background: #0f766e; color: #fff; }}
  .c-name {{ font-size: 12.5px; font-weight: 800; color: #0f172a; line-height: 1.3; margin-top: 2px; }}
  .c-feat {{ font-size: 11px; color: #475569; margin-top: 2px; }}
  .rep-note {{ font-size: 11px; color: #065f46; background: #ecfdf5; border-radius: 5px; padding: 3px 7px; margin-top: 4px; font-weight: 700; }}
  .msrp-lbl {{ font-size: 11px; color: #334155; font-weight: 700; margin-top: 3px; }}
  .dt-grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 10px; }}
  .dt-card {{ border: 1px solid #e2e8f0; border-radius: 8px; padding: 9px; background: #ffffff; display: flex; flex-direction: column; gap: 7px; break-inside: avoid; }}
  .dt-single {{ display: grid; grid-template-columns: 128px 1fr; gap: 10px; align-items: stretch; }}
  .dt-sbody {{ display: flex; flex-direction: column; }}
  .dt-strip {{ display: grid; gap: 6px; }}
  .dt-ph {{ height: 112px; background: #fff; border: 1px solid #e2e8f0; border-radius: 6px; padding: 4px; display: flex; align-items: center; justify-content: center; overflow: hidden; }}
  .dt-main {{ border-color: #cbd5e1; }}
  .dt-ph img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .dt-foot {{ display: flex; justify-content: space-between; align-items: flex-end; gap: 8px; }}
  .dt-name {{ font-size: 13px; font-weight: 800; color: #0f172a; margin-top: 2px; }}
  .page-foot {{ margin-top: auto; padding-top: 10px; font-size: 11px; color: #64748b; text-align: right; }}
  body.hide-detail-print .detail-catalog-sec {{ opacity: 0.45; }}
  @media screen and (max-width: 768px) {{
    body {{ padding: 6px; }}
    .dt-grid {{ grid-template-columns: 1fr; }}
    .item-grid {{ grid-template-columns: repeat(2, 1fr) !important; }}
  }}
  @media print {{
    @page {{ size: A4 landscape; margin: 8mm; }}
    body {{ background: #fff; padding: 0; }}
    .print-bar, .c-link {{ display: none; }}
    body.hide-detail-print .detail-catalog-sec {{ display: none !important; }}
    .cat-page {{ max-width: 100%; height: 190mm; overflow: hidden; break-after: page; page-break-after: always; display: flex; flex-direction: column; box-shadow: none; margin: 0; padding: 10px 14px; }}
    .detail-catalog-sec {{ height: auto !important; overflow: visible !important; break-after: auto !important; page-break-after: auto !important; }}
    .thumb {{ height: 34mm; }}
    .dt-ph {{ height: 28mm; }}
  }}
</style>
</head>
<body>
<div class="print-bar">
  <span>🛍️ {cust} 向け スマイルキッズおすすめ商品ご提案カタログ（全{n_cards}品番・オフライン完全対応）</span>
  <div class="print-ctl">
    <label class="print-chk"><input type="checkbox" checked onchange="document.body.classList.toggle('hide-detail-print', !this.checked)" /> 2頁目以降『使用イメージ詳細ページ』も印刷に含める</label>
    <button class="print-btn" onclick="window.print()">🖨️ A4横 PDF印刷</button>
  </div>
</div>
<section class="cat-page">
  <div class="hero-band">
    <div>
      <div class="h-cust">{cust} ご提案用カタログ（厳選 {n_cards}品番）</div>
      <h1>{theme}</h1>
      <div class="h-sub">{sub}</div>
    </div>
    <div style="font-size:12px;color:#475569;text-align:right;">ご提案日：{pdate}<br/>担当：{staff}</div>
  </div>
  {f'<div class="msg-box">{bmsg}</div>' if bmsg else ''}
  <div class="item-grid" style="grid-template-columns: repeat({ov_cols}, 1fr);">{ov_cards_html}</div>
  <div class="page-foot">※お見積り・卸価格・サンプル手配は数量・納品条件に合わせて個別にご案内いたします。 ／ 担当：{staff}</div>
</section>
<section class="cat-page detail-catalog-sec">
  <div class="hero-band" style="margin-bottom:10px;">
    <div>
      <div class="h-cust">{cust} 掲載商品 使用イメージ詳細（全{n_cards}品番）</div>
      <h1 style="font-size:18px;">{theme}</h1>
    </div>
    <div style="font-size:11.5px;color:#475569;text-align:right;">ご提案日：{pdate} ／ 担当：{staff}</div>
  </div>
  <div class="dt-grid">{detail_cards_html}</div>
  <div class="page-foot">※詳細仕様は各商品の「↗ 公式ページ」よりご覧いただけます。 ／ 担当：{staff}</div>
</section>
</body>
</html>"""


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
        {"ms_id": "MS-1", "name": "仕様・価格確定", "due_date": spec_limit.isoformat(), "ball": "client", "assignee": "水原", "comment": "", "done": False, "custom": False},
        {"ms_id": "MS-2", "name": "デザイン・版下校了", "due_date": proof_limit.isoformat(), "ball": "client", "assignee": "企画", "comment": "ロゴAIデータ受領後に校了", "done": False, "custom": False},
        {"ms_id": "MS-3", "name": "部材発注リミット", "due_date": order_limit.isoformat(), "ball": "self", "assignee": "発注", "comment": "", "done": False, "custom": False},
        {"ms_id": "MS-4", "name": "アッセンブリ・サンプル確認", "due_date": asm_start.isoformat(), "ball": "self", "assignee": "倉庫", "comment": "", "done": False, "custom": False},
        {"ms_id": "MS-5", "name": "検品・出荷", "due_date": ship_date.isoformat(), "ball": "self", "assignee": "事務", "comment": "送り状番号を先方へ連絡", "done": False, "custom": False},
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
    sched_inprog["milestones"][0]["comment"] = "12/26 先方決裁OK"
    sched_inprog["milestones"][1]["ball"] = "client"
    sched_inprog["milestones"][1]["due_date"] = (today + timedelta(days=2)).isoformat()
    sched_inprog["milestones"][1]["comment"] = "先方広報部の帯ロゴ修正待ち"
    sched_inprog["milestones"].append(
        {"ms_id": "MS-C1", "name": "抗菌試験成績書PDFを先方へメール提出", "due_date": (today + timedelta(days=1)).isoformat(), "ball": "self", "assignee": "水原", "comment": "黒塗り済版を添付すること", "done": False, "custom": True}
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
                "project_memo": "生協春号向けオリジナル帯案件。1/10までに抗菌試験書と最終箱サイズ確定を先方バイヤーへ報告すること。",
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
# 8. Streamlit UI（PCフルワイド SaaS 2ペイン ＋ 以前の社内編集機能を完全継承）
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
        st.session_state["oem3_workspace"] = "parts"  # set | parts | history | schedule | master
        st.session_state["oem3_is_internal"] = True   # True=社内編集(紺) / False=お客様ご提案(緑)
        st.session_state["oem3_client_locked"] = False
        st.session_state["oem3_cart_ver"] = 0
        st.session_state["oem3_set_plans"] = build_default_set_plans()
        st.session_state["oem3_active_set_key"] = "A"
        st.session_state["oem3_set_custom_images"] = {}
        st.session_state["oem3_set_custom_hide_usage"] = set()
        st.session_state["oem3_catalog_kind"] = "set"  # set | single
        st.session_state["oem3_single_prop"] = build_default_single_proposal("rain")
        st.session_state["oem3_set_lots"] = 1000
        st.session_state["oem3_set_target_margin"] = 35
        st.session_state["oem3_set_pack_cost"] = 120
        st.session_state["oem3_set_labor_cost"] = 85
        st.session_state["oem3_set_ship_cost"] = 75
        st.session_state["oem3_lost_dialog_pid"] = None
        st.session_state["oem3_open_compare"] = False
        st.session_state["oem3_open_green_edit"] = False
        st.session_state["oem3_open_single_green_edit"] = False
        st.session_state["oem3_open_unlock"] = False
        st.session_state["oem3_sched_view"] = "calendar"
        st.session_state["oem3_cal_year"] = date.today().year
        st.session_state["oem3_cal_month"] = date.today().month
        st.session_state["oem3_sched_pid"] = "OEM-202611-002"
        st.session_state["oem3_init"] = True
    st.session_state.setdefault("oem3_catalog_kind", "set")
    st.session_state.setdefault("oem3_single_prop", build_default_single_proposal("rain"))
    st.session_state.setdefault("oem3_open_single_green_edit", False)
    st.session_state.setdefault("oem3_set_custom_hide_usage", set())
    # 既存セッションに旧ダミーSKU(AST-*)が残っている場合はスマイルキッズ実品番へ自動切替
    _sp = st.session_state.get("oem3_set_plans", {})
    if any(str(it.get("sku", "")).startswith("AST-") for pl in _sp.values() for it in pl.get("items", [])):
        st.session_state["oem3_set_plans"] = build_default_set_plans()
        st.session_state["oem3_active_set_key"] = "A"


def _bump_cart_ver() -> None:
    st.session_state["oem3_cart_ver"] = int(st.session_state.get("oem3_cart_ver", 0)) + 1


def _simulate_part_swap_delta(
    plan: dict[str, Any],
    line_idx: int,
    new_part_id: str,
    prop: dict[str, Any],
    pmap: dict[str, dict[str, Any]],
    evs: list[dict[str, Any]],
) -> tuple[float, float]:
    """同区分部材を差し替えた際の「1個原価差額」と「固定費差額」を即計算する。"""
    base_c = calc_bom_plan(
        plan["lines"], prop["target_sets"], plan["sell_price"], plan.get("setup_sell_price"),
        prop["fixed_fee_mode"], prop["delivery"], pmap, evs,
    )
    alt_lines = copy.deepcopy(plan["lines"])
    alt_lines[line_idx]["part_id"] = new_part_id
    alt_c = calc_bom_plan(
        alt_lines, prop["target_sets"], plan["sell_price"], plan.get("setup_sell_price"),
        prop["fixed_fee_mode"], prop["delivery"], pmap, evs,
    )
    return round(alt_c["var_cost_per_set"] - base_c["var_cost_per_set"], 1), round(alt_c["setup_cost_total"] - base_c["setup_cost_total"], 0)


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
        st.toast("見送り理由を記録しました（『過去案』からいつでも掘り出せます！）")
        st.rerun()
    if c2.button("キャンセル", use_container_width=True):
        st.session_state["oem3_lost_dialog_pid"] = None
        st.rerun()


@st.dialog("⚖️ A案・B案・C案 見比べ（松竹梅比較）", width="large")
def _compare_plans_dialog() -> None:
    mb = st.session_state["oem3_master"]
    pmap = _parts_index(mb)
    evs = st.session_state["oem3_evidences"]
    prop = st.session_state["oem3_proposals"][st.session_state["oem3_active_prop_id"]]
    is_internal = bool(st.session_state["oem3_is_internal"])
    fin_d = date.fromisoformat(prop["schedule"]["final_delivery_date"]) if prop.get("schedule", {}).get("final_delivery_date") else (date.today() + timedelta(days=34))

    calcs = {
        pk: calc_bom_plan(pl["lines"], prop["target_sets"], pl["sell_price"], pl.get("setup_sell_price"), prop["fixed_fee_mode"], prop["delivery"], pmap, evs, final_delivery_date=fin_d)
        for pk, pl in prop["plans"].items()
    }

    if is_internal:
        st.caption("社内編集モード：3案の売価・原価・粗利2指標・MOQ買切・納期を横並びで比較し、そのまま編集画面へ切り替えられます。")
        cols = st.columns(len(calcs))
        for idx, (pk, calc) in enumerate(calcs.items()):
            pl = prop["plans"][pk]
            is_act = (pk == prop["active_plan_key"])
            with cols[idx]:
                with st.container(border=True):
                    st.markdown(f"#### {'★ ' if is_act else ''}{pl['label']}")
                    st.metric("提案売価（税別）", f"¥{int(pl['sell_price']):,}/個", f"初回別途 ¥{int(pl.get('setup_sell_price') or 0):,}" if prop["fixed_fee_mode"] == "separate" else "固定費按分込")
                    st.markdown(f"- 変動・買切原価：**¥{calc['var_cost_per_set']:.1f}** / 個（固定費計 ¥{int(calc['setup_cost_total']):,}）")
                    st.markdown(f"- 本体粗利率：**{calc['repeat_margin_rate']*100:.1f}%** ／ 初回合算：**{calc['initial_combined_margin_rate']*100:.1f}%**")
                    st.markdown(f"- 最長LT：**{calc['max_material_lt_days']}日**（発注リミット `{calc['schedule_preview']['order_limit']}`）")
                    if calc["moq_warnings"]:
                        st.warning(calc["moq_warnings"][0]["message"])
                    if calc["schedule_preview"]["is_past_due_order"]:
                        st.error("🔥 発注リミット超過")
                    if st.button(f"{'現在編集中' if is_act else f'{pk}案を編集する'}", key=f"cmp_sw_{pk}", type="primary" if is_act else "secondary", use_container_width=True):
                        prop["active_plan_key"] = pk
                        st.session_state["oem3_open_compare"] = False
                        _bump_cart_ver()
                        st.rerun()
    else:
        st.caption("お客様ご提案モード（原価・粗利・社内メモは物理カット済）")
        try:
            payload = build_client_payload(prop, calcs, pmap, evs, include_lot_tiers=False)
            cols = st.columns(len(payload["plans"]))
            for idx, cp in enumerate(payload["plans"]):
                with cols[idx]:
                    with st.container(border=True):
                        st.markdown(f"#### {'★ ' if cp['is_recommended'] else ''}{cp['label']}")
                        st.metric("ご提供単価（税別）", f"¥{cp['unit_price']:,}/個", f"初回初期費 ¥{cp['initial_fee_price']:,}" if payload["fixed_fee_mode"] == "separate" else "初期費込")
                        st.caption(f"目安納期：{cp['lead_time_approx']}")
                        st.info(cp["recommend_reason"])
            if payload["diff_rows"]:
                st.markdown("**仕様の違い（差分のみ）**")
                diff_df = pd.DataFrame([{"比較項目": dr["item"], **{cp["label"]: dr["values"][i] for i, cp in enumerate(payload["plans"])}} for dr in payload["diff_rows"]])
                st.dataframe(diff_df, hide_index=True, use_container_width=True)
        except ClientLeakError as e:
            st.error(f"🛑 {e}")

    if st.button("閉じる", use_container_width=True):
        st.session_state["oem3_open_compare"] = False
        st.rerun()


def _render_client_presentation_view(prop: dict[str, Any], plan_calcs: dict[str, dict[str, Any]], pmap: dict[str, dict[str, Any]], evs: list[dict[str, Any]]) -> None:
    """緑帯のお客様ご提案モード（原価・粗利・社内ワザを100%物理カットした1本レール提示画面）。"""
    try:
        payload = build_client_payload(prop, plan_calcs, pmap, evs, include_lot_tiers=True)
    except ClientLeakError as e:
        st.error(f"🛑 {e}")
        if st.button("← 社内編集へ戻って修正する", type="primary"):
            st.session_state["oem3_is_internal"] = True
            st.rerun()
        return

    html_out = render_client_a4_html(payload)
    xlsx_out = render_client_excel_bytes(payload)
    subj, body = render_client_follow_email(payload)
    zip_out = render_client_zip_bytes(payload)

    # 上部1本レール操作バー（見せる・比べる・提出する）
    b1, b2, b3, b4, b5, b6 = st.columns([1.2, 1.0, 1.15, 1.15, 1.1, 1.15])
    if b1.button("← 社内編集へ戻る", use_container_width=True):
        st.session_state["oem3_is_internal"] = True
        st.rerun()
    if b2.button("⚖️ 3案見比べ", use_container_width=True):
        st.session_state["oem3_open_compare"] = True
        st.rerun()
    b3.download_button("📄 A4企画書HTML", data=html_out.encode("utf-8"), file_name=f"A4企画提案書_{prop['title'][:15]}.html", mime="text/html", type="primary", use_container_width=True)
    b4.download_button("📊 3案比較Excel", data=xlsx_out, file_name=f"3案比較提案書_{prop['title'][:15]}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
    b5.download_button("📦 提出一式ZIP", data=zip_out, file_name=f"提出一式_{prop['title'][:15]}.zip", mime="application/zip", use_container_width=True)
    with b6.popover("✉️ フォローメール", use_container_width=True):
        st.text_input("件名", value=subj)
        st.code(body, language="text")

    for ew in payload["excluded_evidence_warnings"]:
        st.warning(ew)

    # お客様ご提案ヒーロー（PCワイド3列／スマホ縦1列）
    st.markdown(
        f"<div class='saas-card' style='padding:16px 22px; margin:8px 0 14px; border-left:5px solid #0f766e;'>"
        f"<div style='color:#0f766e; font-size:13px; font-weight:700;'>{html.escape(payload['customer_display'])}</div>"
        f"<div style='font-size:22px; font-weight:900; color:#0f172a;'>{html.escape(payload['title'])}（ご想定数量：{payload['sets']:,}セット）</div>"
        f"<div style='font-size:12px; color:#475569; margin-top:4px;'>ご提案日：{payload['proposal_date']} ／ 担当：{html.escape(payload['staff'])} ／ {html.escape(payload['delivery_note'])}</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    cols = st.columns(len(payload["plans"]), gap="medium")
    for idx, cp in enumerate(payload["plans"]):
        with cols[idx]:
            bd_css = "2px solid #0f766e; background:#f0fdfa;" if cp["is_recommended"] else "1px solid #cbd5e1; background:#ffffff;"
            rec_tag = '<span style="background:#0f766e;color:#fff;font-size:11px;padding:2px 8px;border-radius:999px;font-weight:700;">★ おすすめ</span>' if cp["is_recommended"] else ""
            fee_line = (
                f"初回初期費用：<strong>¥{cp['initial_fee_price']:,}</strong>（初回のみ）／ 合計 ¥{cp['total_initial_amount']:,}"
                if payload["fixed_fee_mode"] == "separate"
                else f"初期版代・型代込み ／ 合計 ¥{cp['total_initial_amount']:,}"
            )
            ev_html = " ".join(f'<span style="background:#ecfdf5;color:#065f46;border:1px solid #a7f3d0;padding:2px 7px;border-radius:6px;font-size:11px;">🏅 {html.escape(e["title"])}</span>' for e in cp["evidences"])
            st.markdown(
                f"<div style='border:{bd_css} border-radius:12px; padding:16px; min-height:230px;'>"
                f"<div style='display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;'><strong style='font-size:16px;'>{html.escape(cp['label'])}</strong>{rec_tag}</div>"
                f"<div style='font-size:30px;font-weight:900;color:#0f172a;'>¥{cp['unit_price']:,}<span style='font-size:13px;font-weight:600;color:#475569;'> / 個（税別）</span></div>"
                f"<div style='font-size:12.5px;color:#334155;margin-top:4px;'>{fee_line}</div>"
                f"<div style='font-size:12px;color:#0f766e;font-weight:700;margin-top:4px;'>目安納期：{html.escape(cp['lead_time_approx'])}</div>"
                f"<div style='margin-top:10px;padding:8px 10px;background:#ffffff;border-left:3px solid #0f766e;font-size:12.5px;border-radius:4px;'>{html.escape(cp['recommend_reason'])}</div>"
                f"<div style='margin-top:10px;display:flex;flex-wrap:wrap;gap:4px;'>{ev_html}</div>"
                f"</div>",
                unsafe_allow_html=True,
            )

    c_diff, c_lot = st.columns([1.4, 1.0], gap="medium")
    with c_diff:
        st.markdown("#### ■ 仕様差分ハイライト（3案の違い）")
        if payload["diff_rows"]:
            df_diff = pd.DataFrame([{"比較項目": dr["item"], **{cp["label"]: dr["values"][i] for i, cp in enumerate(payload["plans"])}} for dr in payload["diff_rows"]])
            st.dataframe(df_diff, hide_index=True, use_container_width=True)
    with c_lot:
        st.markdown("#### ■ 数量別 3段階お見積り（おすすめ案）")
        if payload["lot_rows"]:
            df_lot = pd.DataFrame([{"ご発注数量": f"{r['lot']:,}個", "初回ご提供単価": r["price_text"], "リピート参考": r["repeat_text"]} for r in payload["lot_rows"]])
            st.dataframe(df_lot, hide_index=True, use_container_width=True)

    with st.expander("🖨️ A4横 印刷用HTMLプレビュー（このままPDF保存OK）"):
        st.components.v1.html(html_out, height=580, scrolling=True)


def _build_oem_concierge_context_and_tools(
    prop: dict[str, Any],
    ak: str,
    active_plan: dict[str, Any],
    active_calc: dict[str, Any],
    mb: dict[str, Any],
    pmap: dict[str, dict[str, Any]],
    evs: list[dict[str, Any]],
    props: dict[str, dict[str, Any]],
    def_d: date,
) -> tuple[dict[str, Any], list[dict[str, Any]], dict[str, Any]]:
    """OEMパズル v3（社内編集）用のDIツールとコンテキストを構築する。"""
    fmode = prop["fixed_fee_mode"]
    target_m = prop["target_margin_rate"] * 100.0
    cur_m = (active_calc["repeat_margin_rate"] if fmode == "separate" else active_calc["amortized_margin_rate"]) * 100.0
    cur_cost = active_calc["var_cost_per_set"] if fmode == "separate" else active_calc["amortized_cost_per_set"]
    target_cost = float(active_plan["sell_price"]) * (1.0 - float(prop["target_margin_rate"]))
    cost_over = round(cur_cost - target_cost, 1)
    sp = active_calc.get("schedule_preview") or {}
    is_lt_danger = bool(sp.get("is_past_due_order", False))
    is_mgn_miss = cur_m < target_m

    def _oem_diagnose(_ctx: dict[str, Any]) -> dict[str, Any]:
        moq_w = active_calc.get("moq_warnings") or []
        causes = []
        if moq_w:
            causes.append(f"特注MOQ買切：{moq_w[0]['name']}（余剰 ¥{int(moq_w[0]['surplus_cost']):,}）")
        if is_lt_danger:
            causes.append(f"最長LT：{active_calc['max_material_lt_name']}（{active_calc['max_material_lt_days']}日・発注期限超過）")
        if not causes:
            causes.append("特段の赤字・納期超過はありません（さらなる利益UP余地を試算できます）")
        tips = recommend_cost_tips(active_plan["lines"], prop["target_sets"], mb.get("cost_tips", []), prioritize_lt=is_lt_danger)
        tip_str = " ／ ".join(f"{str(t.get('title') or t.get('summary') or t.get('text') or '')[:28]}({t['effective_unit_delta']:+.0f}円)" for t in tips[:2]) or "登録ワザ確認OK"
        fc = FactCard(
            title=f"🔥 現行 {active_plan['label']} のボトルネック診断（{prop['target_sets']:,}セット）",
            tone="danger" if (is_lt_danger or is_mgn_miss) else "ok",
            metrics=[
                ("目標原価との差", f"{cost_over:+.1f}円/個"),
                ("現行粗利率", f"{cur_m:.1f}% (目標{target_m:.0f}%)"),
                ("最長部材LT", f"{active_calc['max_material_lt_days']}日"),
                ("発注リミット", str(sp.get("order_limit", "—"))),
            ],
            footnote=f"主な原因：{' ／ '.join(causes)} ｜ 該当ワザ：{tip_str}",
        )
        return {
            "answer_md": f"現在 **{active_plan['label']}** は目標原価比 **{cost_over:+.1f}円/個**、最長LT **{active_calc['max_material_lt_days']}日** です。下のチップで改善案を1タップ試算できます。",
            "fact_cards": [fc],
            "next_chips": [
                NextChip("⚡ 白無地箱＋帯へ差替試算", "sim_oem_swap", {"preset": "white_box_obi"}),
                NextChip("🛡️ バイヤー予想ツッコミ3選", "buyer_pushback_3", {}),
                NextChip("✉️ 納期・3案フォローメール(AI)", "open_bridge_email", {"extra_note": "白無地箱＋帯による短納期＆コスト提案"}),
            ],
        }

    def _oem_sim_swap(_ctx: dict[str, Any], _params: dict[str, Any]) -> dict[str, Any]:
        # 白無地箱＋オリジナル帯へ差し替えた実BOM計算を実行
        sim_lines = copy.deepcopy(active_plan["lines"])
        has_obi = any(l.get("part_id") == "PRT-OBI-OEM" for l in sim_lines)
        for ln in sim_lines:
            pid = str(ln.get("part_id", ""))
            p_info = pmap.get(pid, {})
            if p_info.get("alt_group") == "toilet_box" and "PRT-BOX-WHT" in pmap:
                ln["part_id"] = "PRT-BOX-WHT"
            if p_info.get("alt_group") == "toilet_labor" and "PRT-LAB-OBI" in pmap:
                ln["part_id"] = "PRT-LAB-OBI"
        if not has_obi and "PRT-OBI-OEM" in pmap:
            sim_lines.append({"line_id": "L-OBI-SIM", "is_spot": False, "part_id": "PRT-OBI-OEM", "qty_per_set": 1})
        sim_setup = sum(float(pmap[l["part_id"]].get("setup_cost", 0.0)) for l in sim_lines if l.get("part_id") in pmap)
        sim_c = calc_bom_plan(
            sim_lines, prop["target_sets"], active_plan["sell_price"], sim_setup,
            prop["fixed_fee_mode"], prop["delivery"], pmap, evs, final_delivery_date=def_d,
        )
        sim_m = (sim_c["repeat_margin_rate"] if fmode == "separate" else sim_c["amortized_margin_rate"]) * 100.0
        sim_cost = sim_c["var_cost_per_set"] if fmode == "separate" else sim_c["amortized_cost_per_set"]
        diff_cost = round(sim_cost - cur_cost, 1)
        sim_sp = sim_c.get("schedule_preview") or {}
        fc = FactCard(
            title="⚡ 試算結果：白無地箱＋オリジナル帯へ差替（実BOMエンジン計算）",
            tone="ok" if sim_m >= target_m else "info",
            metrics=[
                ("1個原価の変化", f"¥{cur_cost:.1f} → ¥{sim_cost:.1f} ({diff_cost:+.1f}円)"),
                ("粗利率の変化", f"{cur_m:.1f}% → {sim_m:.1f}%"),
                ("初期固定費", f"¥{int(active_calc['setup_cost_total']):,} → ¥{int(sim_c['setup_cost_total']):,}"),
                ("発注リミット", f"{sp.get('order_limit', '—')} → {sim_sp.get('order_limit', '—')}"),
            ],
            footnote="※下の「元画面へ反映」を押すと、現行案のBOM構成へ安全に一括反映します。",
        )
        drf = DraftAction(
            draft_id=f"drf_bom_swap_{ak}",
            action_type="update_bom",
            target_app="oem_studio",
            title=f"⚡ {active_plan['label']} へ『白無地箱＋オリジナル帯』差替を反映",
            fields={
                "plan_key": ak,
                "preset": "white_box_obi",
                "summary": f"化粧箱→白無地箱＋帯へ置換（1個 {diff_cost:+.1f}円 ／ 粗利率 {sim_m:.1f}% ／ 発注期限 {sim_sp.get('order_limit', '—')}）",
            },
            missing_fields=[],
            checked_default=True,
        )
        return {
            "answer_md": f"✅ **白無地箱＋オリジナル帯** へ差し替えると、1個原価 **{diff_cost:+.1f}円**・粗利率 **{sim_m:.1f}%** まで改善します！",
            "fact_cards": [fc],
            "draft_actions": [drf],
            "next_chips": [
                NextChip("✉️ 差替提案メールを作る(AI)", "open_bridge_email", {"extra_note": "白無地箱＋オリジナル帯によるコスト＆短納期のご提案"}),
            ],
        }

    def _buyer_pushback(_ctx: dict[str, Any]) -> dict[str, Any]:
        ev_cnt = len(active_calc.get("matched_evidences", []))
        fc = FactCard(
            title="🛡️ バイヤー想定ツッコミ3選 ＆ 鉄壁切り返し（商談直前30秒メモ）",
            tone="info",
            metrics=[
                ("① 価格が高い", "白無地箱＋オリジナル帯で初期版代と単価を同時圧縮できます（B案即提示）"),
                ("② 納期が間に合う？", "特注箱LT25日→白無地箱＋帯ならLT14日へ短縮可能です"),
                ("③ 10年保存のエビデンス", f"該当試験書 {ev_cnt}件 を確認済。黒塗り済PDFを本日中に提出可能です"),
            ],
            footnote="※すべて社内専用メモ（社外HTML・Excelへは1文字も出力されません）",
        )
        return {
            "answer_md": "🛡️ 現行のBOM構成・試験DB・LTから想定されるバイヤーのツッコミ3問と切り返し案です。",
            "fact_cards": [fc],
            "next_chips": [
                NextChip("⚡ 白無地箱＋帯へ差替試算", "sim_oem_swap", {"preset": "white_box_obi"}),
                NextChip("✉️ 3案フォローメール(AI)", "open_bridge_email", {}),
            ],
        }

    # 横断お節介シグナル（発注期限超過・過去見送り・黒塗り未登録）
    overdue_sig = []
    if is_lt_danger:
        overdue_sig.append({"id": prop["proposal_id"], "label": f"{active_plan['label']} 発注リミット超過", "due_date": sp.get("order_limit", "")})
    lost_sig = [
        {"proposal_id": pid, "customer": p["customer_name"], "months_ago": 3, "lost_reasons": p.get("lost_reasons", []), "lost_memo": p.get("lost_memo", "")}
        for pid, p in props.items()
        if p.get("status") == "lost" and p.get("lost_reasons")
    ]
    unmasked_sig = [
        {"evidence_id": e["evidence_id"], "title": e["title"]}
        for e in active_calc.get("matched_evidences", [])
        if e.get("disclosure_level") == "masked_required" and not str(e.get("file_ref_masked", "")).strip()
    ]

    issue_tags = []
    if is_mgn_miss:
        issue_tags.append("目標粗利未達")
    if is_lt_danger:
        issue_tags.append("発注リミット超過")
    if active_calc.get("moq_warnings"):
        issue_tags.append("特注MOQ買切")

    ctx = {
        "screen_key": "oem_parts",
        "customer_name": prop.get("customer_name", ""),
        "staff": prop.get("staff", "水原"),
        "item_category_label": prop.get("title", "防災トイレOEMセット"),
        "target_sell_price": int(active_plan.get("sell_price", 1500)),
        "target_sets": int(prop.get("target_sets", 1000)),
        "issue_tags": issue_tags or ["OEM提案最適化"],
        "channel_hint": "自治体・生協・法人向け",
        "catalog_items": [
            {"sku": s["sku"], "name": s["name"], "cat": s["cat"], "short_feature": s["short_feature"], "case_qty": 12}
            for s in SET_STANDARD_ITEMS
        ],
        "customer_names": list(dict.fromkeys([p["customer_name"] for p in props.values()] + ["〇〇自治体", "関西生協"])),
        "cross_signals": {
            "overdue_items": overdue_sig,
            "past_lost_hits": lost_sig[:2],
            "unmasked_evidences": unmasked_sig[:2],
        },
        "nda_strict": bool(prop.get("nda_strict", False)),
    }

    if is_mgn_miss or is_lt_danger or bool(active_calc.get("moq_warnings")):
        chips = [
            {"label": "🔥 原価・納期を一発改善する", "action_id": "oem_improve_cost_lt"},
            {"label": "📝 商談メモから4箇所仕分け", "action_id": "memo_intake_prompt"},
            {"label": "✉️ 3案フォローメール(AI)", "action_id": "open_bridge_email"},
        ]
    else:
        chips = [
            {"label": "🛡️ バイヤー予想ツッコミ3選", "action_id": "buyer_pushback_3"},
            {"label": "📝 商談メモから4箇所仕分け", "action_id": "memo_intake_prompt"},
            {"label": "✉️ 3案フォローメール(AI)", "action_id": "open_bridge_email"},
        ]

    tools = {
        "oem_diagnose": _oem_diagnose,
        "oem_sim_swap": _oem_sim_swap,
        "buyer_pushback": _buyer_pushback,
    }
    return ctx, chips, tools


def _render_bom_cockpit() -> None:
    """PCフルワイド・以前の快適な社内編集2ペインUI＋5回壁打ち新機能全部入り。"""
    mb = st.session_state["oem3_master"]
    pmap = _parts_index(mb)
    evs = st.session_state["oem3_evidences"]
    props = st.session_state["oem3_proposals"]
    sel_pid = st.session_state["oem3_active_prop_id"]
    prop = props[sel_pid]

    def_d = date.fromisoformat(prop["schedule"]["final_delivery_date"]) if prop.get("schedule", {}).get("final_delivery_date") else (date.today() + timedelta(days=34))

    # 🧭 3秒ナビ＆AI相談（社内編集モードのみ：Apply消費＆反映）
    _oem_cng_report = None
    if st.session_state["oem3_is_internal"]:
        _oem_bundle = consume_concierge_apply("oem_parts")
        if _oem_bundle is not None:
            def _h_update_bom(item: ConciergeApplyItem) -> None:
                pk = str(item.fields.get("plan_key") or prop["active_plan_key"])
                tgt_pl = prop["plans"].get(pk)
                if not tgt_pl:
                    raise ValueError(f"対象案 {pk} が見つかりません")
                has_obi = any(l.get("part_id") == "PRT-OBI-OEM" for l in tgt_pl["lines"])
                for ln in tgt_pl["lines"]:
                    p_info = pmap.get(str(ln.get("part_id", "")), {})
                    if p_info.get("alt_group") == "toilet_box" and "PRT-BOX-WHT" in pmap:
                        ln["part_id"] = "PRT-BOX-WHT"
                    if p_info.get("alt_group") == "toilet_labor" and "PRT-LAB-OBI" in pmap:
                        ln["part_id"] = "PRT-LAB-OBI"
                if not has_obi and "PRT-OBI-OEM" in pmap:
                    tgt_pl["lines"].append({"line_id": f"L-OBI-{len(tgt_pl['lines'])+1}", "is_spot": False, "part_id": "PRT-OBI-OEM", "qty_per_set": 1})
                tgt_pl["setup_sell_price"] = sum(float(pmap[l["part_id"]].get("setup_cost", 0.0)) for l in tgt_pl["lines"] if l.get("part_id") in pmap)
                _bump_cart_ver()

            def _h_add_tip(item: ConciergeApplyItem) -> None:
                txt = str(item.fields.get("tip_text") or "").strip()
                if not txt:
                    raise ValueError("ワザ本文が空です")
                mb.setdefault("cost_tips", []).append({
                    "tip_id": f"TIP-CNG-{len(mb.get('cost_tips', []))+1:03d}",
                    "category": "防災トイレ",
                    "min_qty": 0,
                    "trigger_part_ids": [],
                    "unit_cost_delta": -30,
                    "setup_fee_delta": 0,
                    "lead_time_delta_days": 0,
                    "title": txt[:30],
                    "summary": txt,
                    "text": txt,
                })

            def _h_add_deadline(item: ConciergeApplyItem) -> None:
                dd = str(item.fields.get("due_date") or "").strip()
                if not dd:
                    raise ValueError("提出締切日が未入力です")
                prop["submission_due"] = {"date": dd, "note": str(item.fields.get("note") or "3秒ナビ登録"), "done": False}
                if prop.get("status") == "draft":
                    prop["status"] = "submission_due"

            def _h_log_lost(item: ConciergeApplyItem) -> None:
                merge_proposal_patch(
                    props,
                    sel_pid,
                    {"status": "lost", "lost_reasons": list(item.fields.get("reasons") or ["価格NG"]), "lost_memo": str(item.fields.get("memo") or "")},
                    lane="schedule",
                )

            def _h_check_ev(_item: ConciergeApplyItem) -> None:
                st.toast("🏅 試験書確認メモを反映しました（右の仕様・試験DBをご確認ください）")

            _oem_cng_report = apply_concierge_bundle_safe(
                _oem_bundle,
                {
                    "update_bom": _h_update_bom,
                    "add_tip": _h_add_tip,
                    "add_deadline": _h_add_deadline,
                    "log_lost": _h_log_lost,
                    "check_evidence": _h_check_ev,
                },
            )

    # 全案計算
    plan_calcs = {
        pk: calc_bom_plan(pl["lines"], prop["target_sets"], pl["sell_price"], pl.get("setup_sell_price"), prop["fixed_fee_mode"], prop["delivery"], pmap, evs, final_delivery_date=def_d)
        for pk, pl in prop["plans"].items()
    }

    # お客様ご提案モード（緑帯）なら専用提示画面を表示
    if not st.session_state["oem3_is_internal"]:
        _render_client_presentation_view(prop, plan_calcs, pmap, evs)
        return

    ak = prop["active_plan_key"] if prop["active_plan_key"] in prop["plans"] else next(iter(prop["plans"]))
    active_plan = prop["plans"][ak]
    active_calc = plan_calcs[ak]
    sp = active_calc["schedule_preview"]

    # =====================================================================
    # 1枚の白い横長4区画 KPIバー（以前の大好評デザインを完全再現＋新指標統合）
    # =====================================================================
    fmode = prop["fixed_fee_mode"]
    target_m = prop["target_margin_rate"] * 100.0
    mgn_pct = (active_calc["repeat_margin_rate"] if fmode == "separate" else active_calc["amortized_margin_rate"]) * 100.0
    mgn_ok = mgn_pct >= target_m
    mgn_col = "#065f46" if mgn_ok else "#dc2626"
    prog_w = min(100.0, max(0.0, (mgn_pct / max(1.0, target_m)) * 100.0))
    lt_col = "#dc2626" if (sp and sp["is_past_due_order"]) else "#065f46"
    lt_txt = f"🔥 発注超過({sp['order_limit']})" if (sp and sp["is_past_due_order"]) else (f"🟢 発注期限 {sp['order_limit']}（あと{sp['days_until_order_limit']}日）" if sp else "—")
    cost_sub = (
        f"固定費 ¥{int(active_calc['setup_cost_total']):,}（初回別途） ／ 送料 ¥{active_calc['delivery_cost_per_set']:.1f}({active_calc['total_cartons']}c/s)"
        if fmode == "separate"
        else f"内訳：変動¥{active_calc['var_cost_per_set']:.1f}＋固定按分¥{active_calc['setup_cost_per_set']:.1f} ／ 送料({active_calc['total_cartons']}c/s)"
    )
    sell_sub = (
        f"初回別途 ¥{int(active_plan.get('setup_sell_price') or 0):,} ／ 初回合算粗利 {active_calc['initial_combined_margin_rate']*100:.1f}%"
        if fmode == "separate"
        else f"固定費按分込 ／ 目標売価 ¥{int(prop['target_sell_price']):,}"
    )

    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell">
            <div class="kpi-lbl">1個 原価（{active_plan['label']}・{prop['target_sets']:,}セット）</div>
            <div class="kpi-val">¥{active_calc['var_cost_per_set'] if fmode == 'separate' else active_calc['amortized_cost_per_set']:,.1f}</div>
            <div class="kpi-sub">{cost_sub}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-lbl">1個 提案売価（税別）</div>
            <div class="kpi-val">¥{int(active_plan['sell_price']):,}</div>
            <div class="kpi-sub">{sell_sub}</div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-lbl">{'本体(リピート)' if fmode == 'separate' else '按分込'} 粗利率（目標 {target_m:.0f}%）</div>
            <div class="kpi-val" style="color:{mgn_col};">¥{int(active_calc['repeat_profit_per_set'] if fmode == 'separate' else active_calc['amortized_profit_per_set']):,} <span style="font-size:15px;">({mgn_pct:.1f}%)</span></div>
            <div style="height:5px;background:#e2e8f0;border-radius:999px;margin-top:4px;overflow:hidden;"><div style="width:{prog_w:.0f}%;height:100%;background:{mgn_col};"></div></div>
          </div>
          <div class="kpi-cell">
            <div class="kpi-lbl">ロット合計採算 ＆ 納期逆算（最長LT {active_calc['max_material_lt_days']}日）</div>
            <div class="kpi-val" style="font-size:17px;">売上 ¥{int(active_calc['initial_total_sales']):,} <span style="font-size:12px;color:#64748b;">/ 粗利 ¥{int(active_calc['initial_total_profit']):,}</span></div>
            <div class="kpi-sub" style="color:{lt_col};font-weight:700;">{lt_txt}</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 納期赤帯 / MOQ買切警告（発生時だけ1行でスマート表示）
    if sp and sp["is_past_due_order"]:
        st.error(f"🔥 **納期危険**：最長部材『{active_calc['max_material_lt_name']}（LT{active_calc['max_material_lt_days']}日）』の発注リミットが **{sp['order_limit']}（超過）** です！納期調整または短納期仕様（B案：白無地箱＋帯）を推奨します。")
    if active_calc["moq_warnings"]:
        st.warning(" ／ ".join(w["message"] for w in active_calc["moq_warnings"]))

    # 🧭 3秒ナビ＆AI相談バー（社内編集モードのみ表示・文脈連動チップ動的差し替え）
    _oem_ctx, _oem_chips, _oem_tools = _build_oem_concierge_context_and_tools(prop, ak, active_plan, active_calc, mb, pmap, evs, props, def_d)
    render_concierge_apply_feedback(_oem_cng_report, "oem_parts", _oem_ctx)
    render_concierge_bar("oem_parts", _oem_ctx, _oem_chips, tool_registry=_oem_tools)

    # =====================================================================
    # PCフルワイド 左右2ペイン（左44%：選ぶ・差し替える・ワザ棚 × 右56%：編集カート＆1本レール）
    # =====================================================================
    left_col, right_col = st.columns([4.4, 5.6], gap="medium")

    with left_col:
        # 1) ⚡ 逆算・自動3案ジェネレーター（既存案がある間は折りたたんで左ペインをスリム化）
        with st.expander("⚡ 逆算・自動3案ジェネレーター（〇〇円で1,000個 → A/B/C一発作成）", expanded=(len(prop["plans"]) < 2)):
            g1, g2, g3, g4 = st.columns([1.7, 0.9, 0.9, 1.3])
            rec_opts = {r["recipe_id"]: r["name"] for r in mb["base_recipes"]}
            chosen_rec = g1.selectbox("レシピ", list(rec_opts.keys()), format_func=lambda x: rec_opts[x], label_visibility="collapsed", key=f"rec_{sel_pid}")
            new_sets = g2.number_input("数量", min_value=50, value=int(prop["target_sets"]), step=100, key=f"qs_{sel_pid}", label_visibility="collapsed", help="製造数量(セット)")
            new_tsell = g3.number_input("目標¥", min_value=300, value=int(prop["target_sell_price"]), step=50, key=f"qt_{sel_pid}", label_visibility="collapsed", help="目標売価(¥)")
            prop["target_sets"] = int(new_sets)
            prop["target_sell_price"] = int(new_tsell)
            if g4.button("✨ 3案生成", type="primary", use_container_width=True):
                prop["plans"] = generate_three_bom_plans(chosen_rec, prop["target_sets"], prop["target_sell_price"], prop["target_margin_rate"], mb)
                prop["active_plan_key"] = "A"
                _bump_cart_ver()
                st.toast("A（王道）・B（コスト攻め）・C（品質UP）を一括生成しました！")
                st.rerun()

        # 2) 1枚のカード内2タブへ圧縮（🔁 同区分差し替え ｜ 📦 部材追加・スポット行）
        with st.container(border=True):
            lt1, lt2 = st.tabs(["🔁 同区分差し替え（原価差額）", "📦 部材を追加・スポット行"])

            with lt1:
                swappable = []
                for idx_l, raw_ln in enumerate(active_plan["lines"]):
                    if raw_ln.get("is_spot"):
                        continue
                    cur_p = pmap.get(raw_ln.get("part_id", ""))
                    if not cur_p or not cur_p.get("alt_group"):
                        continue
                    alts = [p for p in mb["parts"] if p["status"] == "active" and p.get("alt_group") == cur_p["alt_group"]]
                    if len(alts) > 1:
                        swappable.append((idx_l, cur_p, alts))
                if not swappable:
                    st.caption("差し替え可能な同区分部材はありません。")
                for idx_l, cur_p, alts in swappable[:5]:
                    sc1, sc2 = st.columns([1.15, 2.85], vertical_alignment="center")
                    sc1.caption(f"**{cur_p['alt_group'].replace('toilet_', '')}**")
                    alt_ids = [a["part_id"] for a in alts]
                    def _fmt_swap(cid: str, _idx: int = idx_l, _cur: str = cur_p["part_id"]) -> str:
                        nm = pmap[cid]["name"]
                        if cid == _cur:
                            return f"● {nm}（現在）"
                        d_unit, d_setup = _simulate_part_swap_delta(active_plan, _idx, cid, prop, pmap, evs)
                        st_str = f" / 固定費{d_setup:+,.0f}円" if d_setup != 0 else ""
                        return f"{nm}（{d_unit:+.1f}円/個{st_str}）"
                    picked = sc2.selectbox(
                        "差し替え",
                        alt_ids,
                        index=alt_ids.index(cur_p["part_id"]),
                        format_func=_fmt_swap,
                        key=f"swp_{sel_pid}_{ak}_{idx_l}_{st.session_state['oem3_cart_ver']}",
                        label_visibility="collapsed",
                    )
                    if picked != cur_p["part_id"]:
                        active_plan["lines"][idx_l]["part_id"] = picked
                        _bump_cart_ver()
                        st.rerun()

            with lt2:
                used_pids = {ln.get("part_id") for ln in active_plan["lines"]}
                shelf_rows = []
                for p in mb["parts"]:
                    if p["status"] != "active":
                        continue
                    u_disp = p["tier_prices"][1]["unit_cost"] if len(p["tier_prices"]) > 1 else p["tier_prices"][0]["unit_cost"]
                    shelf_rows.append({
                        "選択": False,
                        "入数": 1,
                        "部材名": f"{'[入] ' if p['part_id'] in used_pids else ''}{p['name']}",
                        "単価目安": float(u_disp),
                        "LT日": int(p["lead_time_days"]),
                        "part_id": p["part_id"],
                    })
                with st.form(f"shelf_form_{sel_pid}_{ak}_{st.session_state['oem3_cart_ver']}", border=False):
                    ed_shelf = st.data_editor(
                        pd.DataFrame(shelf_rows),
                        hide_index=True,
                        use_container_width=True,
                        height=230,
                        column_order=["選択", "入数", "部材名", "単価目安", "LT日"],
                        disabled=["部材名", "単価目安", "LT日"],
                        column_config={
                            "選択": st.column_config.CheckboxColumn("選", width="small"),
                            "入数": st.column_config.NumberColumn("入数", min_value=1, step=1, width="small"),
                            "単価目安": st.column_config.NumberColumn("単価¥", format="¥%.1f", width="small"),
                            "LT日": st.column_config.NumberColumn("LT", format="%d日", width="small"),
                        },
                    )
                    if st.form_submit_button("➕ チェックした部材をまとめて追加", use_container_width=True):
                        sel_df = ed_shelf[ed_shelf["選択"] == True]  # noqa: E712
                        if not sel_df.empty:
                            for _, rr in sel_df.iterrows():
                                active_plan["lines"].append({
                                    "line_id": f"L-{len(active_plan['lines'])+1}", "is_spot": False,
                                    "part_id": str(rr["part_id"]), "qty_per_set": int(rr["入数"]),
                                })
                            _bump_cart_ver()
                            st.rerun()

                with st.popover("🆕 スポット部材を1行追加（社外秘ブロック実験OK）", use_container_width=True):
                    st.caption("社外表示名に『〇〇工場 原価40円』と入れると社外秘ブロックを実験できます！")
                    sp_pub = st.text_input("社外表示名（企画書に出る名前）", placeholder="例：オリジナル防災ステッカー")
                    sp_memo = st.text_input("社内メモ（仕入先・原価／非出力）", placeholder="例：〇〇印刷・特値")
                    sc_a, sc_b = st.columns(2)
                    sp_c = sc_a.number_input("単価(¥)", min_value=0.0, value=35.0, step=5.0)
                    sp_s = sc_b.number_input("固定費(¥)", min_value=0, value=10000, step=5000)
                    if st.button("スポット行を追加", type="primary", use_container_width=True):
                        if sp_pub.strip():
                            active_plan["lines"].append({
                                "line_id": f"SP-{len(active_plan['lines'])+1}", "is_spot": True, "part_id": "SPOT",
                                "public_name": sp_pub.strip(), "internal_memo": sp_memo.strip(), "qty_per_set": 1,
                                "unit_cost": float(sp_c), "setup_cost": float(sp_s), "lead_time_days": 14,
                            })
                            _bump_cart_ver()
                            st.rerun()

        # 左下：3秒ワザ登録（常時邪魔にならないスリム1ボタン）
        with st.popover("💡 社内ワザ帳を見る・3秒ワザ登録", use_container_width=True):
            tmemo = st.text_input("ワザ本文（必須・1行）", placeholder="例：〇〇生協は取説10pt以上必須")
            tdelta = st.number_input("1個削減目安(¥・任意)", value=0, step=10)
            if st.button("ワザ帳へ保存", type="primary", use_container_width=True):
                if tmemo.strip():
                    mb["cost_tips"].append({
                        "tip_id": f"TIP-{len(mb['cost_tips'])+10:03d}", "category": "防災トイレ",
                        "trigger_part_ids": list(active_calc["used_part_ids"][:1]), "min_qty": 0,
                        "unit_cost_delta": int(tdelta), "setup_fee_delta": 0, "lead_time_delta_days": 0,
                        "caution_tags": [], "memo": tmemo.strip(), "author": st.session_state["oem3_staff"],
                        "updated_at": date.today().isoformat(),
                    })
                    st.toast("ワザ帳へ保存しました！")
                    st.rerun()
            st.divider()
            for t in mb["cost_tips"][:6]:
                st.caption(f"・{t['memo']}（{t['author']}）")

    with right_col:
        # 1) 案タブ切替（A/B/C）＋ 新規案 ＋ 配送・目標粗利ポップオーバー
        rc1, rc2, rc3 = st.columns([2.7, 1.15, 1.65], vertical_alignment="center")
        plan_keys = list(prop["plans"].keys())
        picked_pk = rc1.segmented_control(
            "案切替",
            plan_keys,
            default=ak,
            format_func=lambda k: f"{'★' if k == prop['active_plan_key'] else ''}{k}案 ¥{int(prop['plans'][k]['sell_price']):,}",
            label_visibility="collapsed",
            key=f"pk_seg_{sel_pid}_{st.session_state['oem3_cart_ver']}",
        )
        if picked_pk and picked_pk != ak:
            prop["active_plan_key"] = picked_pk
            _bump_cart_ver()
            st.rerun()

        with rc2.popover("➕ 新規案", use_container_width=True):
            if st.button("今の案を複製して別案作成", use_container_width=True):
                next_k = next((ch for ch in ("A", "B", "C", "D") if ch not in prop["plans"]), f"P{len(prop['plans'])+1}")
                prop["plans"][next_k] = copy.deepcopy(active_plan)
                prop["plans"][next_k]["label"] = f"{next_k}：別案（コピー）"
                prop["active_plan_key"] = next_k
                _bump_cart_ver()
                st.rerun()

        with rc3.popover("🚚 配送・目標粗利", use_container_width=True):
            prop["target_margin_rate"] = st.slider("目標粗利率(%)", 20, 55, int(round(prop["target_margin_rate"] * 100)), key=f"tm_{sel_pid}") / 100.0
            dm = st.selectbox("配送・送料方式", list(DELIVERY_MODE_LABELS.keys()), index=list(DELIVERY_MODE_LABELS.keys()).index(prop["delivery"]["mode"]), format_func=lambda x: DELIVERY_MODE_LABELS[x], key=f"dm_{sel_pid}")
            dr = st.number_input("単価 / チャーター1台料金(¥)", min_value=0.0, value=float(prop["delivery"]["rate"]), step=100.0, key=f"dr_{sel_pid}")
            prop["delivery"]["mode"] = dm
            prop["delivery"]["rate"] = float(dr)
            if st.button("設定を反映", type="primary", use_container_width=True):
                st.rerun()

        # 最重要入力（提案売価・固定費トグル・初回別途請求額）をカート直上1行へ常時露出！
        pr1, pr2, pr3 = st.columns([1.3, 1.5, 1.4], vertical_alignment="bottom")
        new_sell = pr1.number_input("提案売価 (¥/個)", min_value=300, value=int(active_plan["sell_price"]), step=20, key=f"ps_top_{sel_pid}_{ak}")
        if int(new_sell) != int(active_plan["sell_price"]):
            active_plan["sell_price"] = int(new_sell)
            st.rerun()
        fm_pick = pr2.segmented_control(
            "固定費の扱い",
            ["separate", "amortized"],
            default=prop["fixed_fee_mode"],
            format_func=lambda x: "初回別途" if x == "separate" else "単価按分",
            key=f"fm_top_{sel_pid}_{st.session_state['oem3_cart_ver']}",
        )
        if fm_pick and fm_pick != prop["fixed_fee_mode"]:
            prop["fixed_fee_mode"] = fm_pick
            _bump_cart_ver()
            st.rerun()
        if prop["fixed_fee_mode"] == "separate":
            ss_v = pr3.number_input("初回初期費・請求額 (¥)", min_value=0, value=int(active_plan.get("setup_sell_price") or 0), step=5000, key=f"pss_top_{sel_pid}_{ak}")
            if float(ss_v) != float(active_plan.get("setup_sell_price") or 0):
                active_plan["setup_sell_price"] = float(ss_v)
                st.rerun()
        else:
            pr3.markdown(f"<div style='font-size:12px;color:#475569;padding:8px 10px;background:#f1f5f9;border-radius:8px;'>固定費按分：<strong>¥{active_calc['setup_cost_per_set']:.1f}/個</strong></div>", unsafe_allow_html=True)

        # 2) 構成カート st.data_editor（入数を直接編集・0にすると自動削除！）
        with st.container(border=True):
            st.markdown(f'<div class="pane-title">🛒 構成カート：{active_plan["label"]}（入数を直接編集・0で削除）</div>', unsafe_allow_html=True)
            cart_rows = []
            for idx_c, (raw_ln, det) in enumerate(zip(active_plan["lines"], active_calc["lines"])):
                cart_rows.append({
                    "_idx": idx_c,
                    "部材名": f"🆕 {det['public_name']}" if raw_ln.get("is_spot") else det["name"],
                    "入数": int(raw_ln.get("qty_per_set", 1)),
                    "総手配数": f"{det['total_qty']:,}",
                    "単価¥": float(det["unit_cost"]),
                    "1個原価¥": round(float(det["line_cost_per_set"]), 1),
                    "LT日": int(det["lead_time_days"]),
                    "注記": det["moq_alert"] or (f"社内:{det['internal_memo']}" if det.get("internal_memo") else ""),
                })
            ed_cart = st.data_editor(
                pd.DataFrame(cart_rows),
                hide_index=True,
                use_container_width=True,
                height=290,
                column_order=["部材名", "入数", "総手配数", "単価¥", "1個原価¥", "LT日", "注記"],
                disabled=["部材名", "総手配数", "単価¥", "1個原価¥", "LT日", "注記"],
                column_config={
                    "入数": st.column_config.NumberColumn("入数(0=削除)", min_value=0, step=1, width="small"),
                    "単価¥": st.column_config.NumberColumn("単価", format="¥%.1f", width="small"),
                    "1個原価¥": st.column_config.NumberColumn("原価/個", format="¥%.1f", width="small"),
                    "LT日": st.column_config.NumberColumn("LT", format="%d日", width="small"),
                },
                key=f"cart_ed_{sel_pid}_{ak}_{st.session_state['oem3_cart_ver']}",
            )
            changed_cart = False
            new_lines = []
            for _, rr in ed_cart.iterrows():
                orig_idx = int(rr["_idx"])
                new_q = int(rr["入数"])
                orig_ln = active_plan["lines"][orig_idx]
                if new_q <= 0:
                    changed_cart = True
                    continue
                if new_q != int(orig_ln.get("qty_per_set", 1)):
                    orig_ln["qty_per_set"] = new_q
                    changed_cart = True
                new_lines.append(orig_ln)
            if changed_cart:
                active_plan["lines"] = new_lines
                _bump_cart_ver()
                st.rerun()

            ev_badges = []
            for ev in active_calc["matched_evidences"]:
                t_ico = "🟢" if ev["disclosure_level"] == "client_ok" else ("🟡要黒塗" if ev["disclosure_level"] == "masked_required" else "🔒社内専用")
                ev_badges.append(f"`{t_ico} {ev['title']}`")
            st.markdown("**🏅 連動試験書**：" + (" ".join(ev_badges) if ev_badges else "なし（凝固剤A＋高バリア袋で10年保存試験が自動点灯）"))

            # 予算オーバー／MOQ買切／納期赤帯のときだけ右カート直下に社内ワザを自動ハイライト！
            needs_tip = (not mgn_ok) or bool(active_calc["moq_warnings"]) or bool(sp and sp["is_past_due_order"])
            if needs_tip:
                tips = recommend_cost_tips(active_plan["lines"], prop["target_sets"], mb["cost_tips"], prioritize_lt=bool(sp and sp["is_past_due_order"]))
                if tips:
                    tip_lines = " ／ ".join(f"**{t['memo']}**（`{t['effective_unit_delta']:+g}円/個`・LT`{t['lead_time_delta_days']:+d}日`）" for t in tips[:2])
                    st.info(f"💡 **おすすめ改善ワザ**：{tip_lines}")

        # 3) 1行仕上げバー（★おすすめ選定ポイント）
        f_c1, f_c2 = st.columns([1.2, 3.8], vertical_alignment="center")
        f_c1.markdown("**★ 選定ポイント**")
        active_plan["recommend_reason"] = f_c2.text_input(
            "お客様向け選定ポイント",
            value=str(active_plan.get("recommend_reason", "")),
            key=f"rr_{sel_pid}_{ak}",
            label_visibility="collapsed",
            placeholder="お客様へ伝える一言（企画書＆メールへ自動連動）",
        )

        # 4) 1本レール下部バー（受注昇格時は長納期部材の発注タスクを工程へ自動統合！）
        b1, b2, b3, b4 = st.columns([1.15, 1.0, 1.15, 1.7])
        if b1.button("🚀 受注・進行へ", use_container_width=True):
            new_sched = calc_reverse_schedule(def_d, active_calc["max_material_lt_days"], active_calc["labor_lt_days"])
            ms_list = list(new_sched["milestones"])
            if active_calc.get("max_material_lt_name"):
                ms_list.append({
                    "ms_id": "MS-MAT",
                    "name": f"📦 長納期部材手配・入庫確認（{active_calc['max_material_lt_name'][:14]}）",
                    "due_date": new_sched["order_limit"],
                    "assignee": "発注",
                    "ball": "self",
                    "comment": f"LT{active_calc['max_material_lt_days']}日・入庫日確認必須",
                    "done": False,
                    "custom": True,
                })
                ms_list.sort(key=lambda x: x["due_date"])
            merge_proposal_patch(props, sel_pid, {"status": "in_progress", "schedule": {"final_delivery_date": def_d.isoformat(), "project_memo": "", "milestones": ms_list, "part_procurement": []}}, lane="schedule")
            st.session_state["oem3_sched_pid"] = sel_pid
            st.toast("受注・進行中へ昇格しました（長納期部材の発注工程も自動追加済！）")
            st.rerun()
        if b2.button("📦 見送り", use_container_width=True):
            st.session_state["oem3_lost_dialog_pid"] = sel_pid
            st.rerun()
        if b3.button("🎒 セット品登録", use_container_width=True):
            new_item = {
                "catalog_item_id": f"BOMITEM-{len(mb['bom_set_catalog'])+1:03d}",
                "name": f"自作：{prop['title']}（{active_plan['label']}）",
                "source_proposal_id": sel_pid, "source_plan_key": ak,
                "base_lot_sets": prop["target_sets"], "unit_cost_at_base_lot": active_calc["var_cost_per_set"],
                "setup_cost": active_calc["setup_cost_total"], "lead_time_days": active_calc["max_material_lt_days"],
                "evidence_ids": [e["evidence_id"] for e in active_calc["matched_evidences"]],
                "updated_at": date.today().isoformat(),
            }
            mb["bom_set_catalog"].append(new_item)
            st.toast(f"『{new_item['name']}』を防災セット用アイテムへ登録しました！")
        if b4.button("👁️ お客様ご提案画面へ →", type="primary", use_container_width=True):
            st.session_state["oem3_is_internal"] = False
            st.rerun()


@st.dialog("🔒 社内編集モード（原価表示）へ戻りますか？")
def _unlock_internal_dialog() -> None:
    st.warning("社内編集モードへ切り替えると、画面に **原価・粗利率・社内メモ** が表示されます。お客様の目の前・画面共有中ではないことを確認してください。")
    c1, c2 = st.columns(2)
    if c1.button("🔓 社内編集モードへ戻る", type="primary", use_container_width=True):
        st.session_state["oem3_is_internal"] = True
        st.rerun()
    if c2.button("キャンセル（緑帯のまま）", use_container_width=True):
        st.rerun()


@st.dialog("🔄 中身をその場で調整（お客様同席・原価非表示）", width="large")
def _green_set_edit_dialog() -> None:
    """
    完全ホワイトリスト棚（build_green_shelf_payload）のみを使うお客様同席安全組み替えダイアログ。
    原価・粗利・在庫・個別売価はDOMに1文字も載らない。
    """
    mb = st.session_state["oem3_master"]
    set_plans = st.session_state["oem3_set_plans"]
    ak = st.session_state["oem3_active_set_key"]
    cur_plan = set_plans[ak]
    items = cur_plan["items"]
    smap = {x["sku"]: x for x in SET_STANDARD_ITEMS}
    bmap = {b["catalog_item_id"]: b for b in mb.get("bom_set_catalog", [])}

    st.caption(f"編集中：{cur_plan['label']}（追加・入替すると参考ご提供単価と写真カタログが3秒で自動更新されます）")

    # 上段：現在の中身（個数 − / ＋ / 除外）
    c_now, c_add = st.columns([1.05, 1.25], gap="medium")
    with c_now:
        st.markdown("**🛒 現在入っているアイテム**")
        for idx, it in enumerate(items):
            rc1, rc2, rc3, rc4 = st.columns([2.6, 0.55, 0.55, 0.55], vertical_alignment="center")
            rc1.markdown(f"**{it.get('public_name') or it['name']}** (`×{it['qty']}`)")
            if rc2.button("－", key=f"ge_m_{ak}_{idx}", use_container_width=True):
                if it["qty"] <= 1:
                    items.pop(idx)
                else:
                    it["qty"] -= 1
                _bump_cart_ver()
                st.rerun()
            if rc3.button("＋", key=f"ge_p_{ak}_{idx}", use_container_width=True):
                it["qty"] += 1
                _bump_cart_ver()
                st.rerun()
            if rc4.button("✕", key=f"ge_x_{ak}_{idx}", use_container_width=True):
                items.pop(idx)
                _bump_cart_ver()
                st.rerun()

    with c_add:
        st.markdown("**✨ 追加・入れ替え候補（写真・社外名のみ）**")
        shelf = build_green_shelf_payload(SET_STANDARD_ITEMS, mb.get("bom_set_catalog", []))
        cat_opts = ["すべて", "💡 明かり", "🚽 トイレ", "🍙 水・食", "🛏️ 防寒", "🚨 衛生・連絡", "🎒 収納"]
        cat_pick = st.pills("カテゴリ絞込", cat_opts, default="すべて", label_visibility="collapsed", key="ge_cat_f")
        for s_item in shelf:
            if cat_pick and cat_pick != "すべて" and s_item["cat"] != cat_pick:
                continue
            sc1, sc2 = st.columns([3.2, 1.0], vertical_alignment="center")
            bom_mark = " ✨オリジナル" if s_item["is_bom"] else ""
            sc1.markdown(f"**{s_item['public_name']}**{bom_mark}\n\n<span style='font-size:11.5px;color:#64748b;'>{s_item['short_feature']}</span>", unsafe_allow_html=True)
            if sc2.button("➕ 追加", key=f"ge_add_{s_item['sku']}", type="primary" if s_item["is_bom"] else "secondary", use_container_width=True):
                existing = next((x for x in items if x["sku"] == s_item["sku"]), None)
                if existing:
                    existing["qty"] += 1
                elif s_item["is_bom"] and s_item["sku"] in bmap:
                    bi = bmap[s_item["sku"]]
                    items.append({
                        "sku": bi["catalog_item_id"], "name": bi["name"], "public_name": s_item["public_name"],
                        "short_feature": s_item["short_feature"], "spec_lines": s_item["spec_lines"],
                        "cost": float(bi["unit_cost_at_base_lot"]), "sell": round(float(bi["unit_cost_at_base_lot"]) / 0.65, -1),
                        "qty": 1, "is_bom": True, "base_lot": int(bi["base_lot_sets"]), "cat": "🚽 トイレ", "bal": "toilet",
                    })
                elif s_item["sku"] in smap:
                    src = smap[s_item["sku"]]
                    items.append({
                        "sku": src["sku"], "name": src["name"], "public_name": src["public_name"],
                        "short_feature": src["short_feature"], "cost": float(src["cost"]), "sell": float(src["sell"]),
                        "qty": 1, "is_bom": False, "base_lot": 0, "cat": src["cat"], "bal": src["bal"],
                    })
                _bump_cart_ver()
                st.rerun()

    if st.button("✅ 調整を反映してカタログを見る", type="primary", use_container_width=True):
        st.rerun()


@st.dialog("🔄 掲載商品をその場で調整（お客様同席・原価非表示）", width="large")
def _green_single_edit_dialog() -> None:
    """単品ピックアップ提案専用の完全ホワイトリスト・グリーン編集ダイアログ（原価・仕切・在庫ゼロ）。"""
    mb = st.session_state["oem3_master"]
    sp = st.session_state["oem3_single_prop"]
    items = sp["items"]
    smap = {x["sku"]: x for x in SET_STANDARD_ITEMS}

    # テーマ見出し＆参考上代表示トグル
    ec1, ec2 = st.columns([3.0, 1.3], vertical_alignment="bottom")
    sp["theme_title"] = ec1.text_input("カタログ表紙タイトル", value=sp["theme_title"], key="gse_title")
    sp["show_msrp"] = ec2.checkbox("参考上代目安を表示", value=bool(sp.get("show_msrp", False)), key="gse_msrp")

    c_now, c_add = st.columns([1.05, 1.25], gap="medium")
    with c_now:
        st.markdown(f"**🛍️ 掲載中の商品（{len(items)}品番）**")
        for idx, it in enumerate(items):
            rc1, rc2 = st.columns([3.4, 0.7], vertical_alignment="center")
            rc1.markdown(f"**{it.get('public_name') or it['name']}**")
            if rc2.button("✕", key=f"gse_rm_{idx}", use_container_width=True):
                items.pop(idx)
                _bump_cart_ver()
                st.rerun()
    with c_add:
        st.markdown("**✨ 掲載候補（写真・社外名のみ）**")
        shelf = build_green_shelf_payload(SET_STANDARD_ITEMS, mb.get("bom_set_catalog", []))
        cat_opts = ["すべて", "💡 明かり", "🚽 トイレ", "🍙 水・食", "🛏️ 防寒", "🚨 衛生・連絡", "🎒 収納"]
        cat_pick = st.pills("カテゴリ絞込", cat_opts, default="すべて", label_visibility="collapsed", key="gse_cat_f")
        existing_skus = {x["sku"] for x in items}
        for s_item in shelf:
            if cat_pick and cat_pick != "すべて" and s_item["cat"] != cat_pick:
                continue
            sc1, sc2 = st.columns([3.2, 1.0], vertical_alignment="center")
            bom_mark = " ✨オリジナル" if s_item["is_bom"] else ""
            sc1.markdown(f"**{s_item['public_name']}**{bom_mark}\n\n<span style='font-size:11.5px;color:#64748b;'>{s_item['short_feature']}</span>", unsafe_allow_html=True)
            already = s_item["sku"] in existing_skus
            if sc2.button("済" if already else "➕ 掲載", key=f"gse_add_{s_item['sku']}", disabled=already, use_container_width=True):
                src = smap.get(s_item["sku"])
                items.append({
                    "sku": s_item["sku"],
                    "name": s_item["public_name"],
                    "public_name": s_item["public_name"],
                    "short_feature": s_item["short_feature"],
                    "spec_lines": s_item.get("spec_lines", []),
                    "cat": s_item["cat"],
                    "bal": s_item["bal"],
                    "is_bom": s_item["is_bom"],
                    "rep_note": "",
                    "msrp_hint": f"参考上代 ¥{int(round(float(src['sell']) * 1.45 / 100.0) * 100):,}（税別）" if src else "参考上代 別途ご相談",
                })
                _bump_cart_ver()
                st.rerun()

    if st.button("✅ 調整を反映して商品提案カタログを見る", type="primary", use_container_width=True):
        st.rerun()


def _render_catalog_kind_switcher(key_suffix: str) -> str:
    """🎒 防災セット提案 ⇄ 🛍️ 単品ピックアップ提案（セット価格なし）の1クリック切替バー。"""
    cur_k = st.session_state.get("oem3_catalog_kind", "set")
    sw1, sw2 = st.columns([2.6, 3.4], vertical_alignment="center")
    picked = sw1.segmented_control(
        "提案タイプ",
        ["set", "single"],
        default=cur_k,
        format_func=lambda v: "🎒 防災セット提案（価格・5バランス付）" if v == "set" else "🛍️ 単品ピックアップ提案（セット価格なし）",
        label_visibility="collapsed",
        key=f"oem3_ck_seg_{key_suffix}_{st.session_state['oem3_cart_ver']}",
    )
    if picked and picked != cur_k:
        st.session_state["oem3_catalog_kind"] = picked
        st.rerun()
    if cur_k == "single":
        sw2.caption("🛍️ 選んだ商品をそのまま並べるメーカー商品提案カタログ（セット合計金額・原価なし）")
    else:
        sw2.caption("🎒 複数の防災セット案（A/B/C）を比較・その場で中身組み替えできるセットカタログ")
    return st.session_state["oem3_catalog_kind"]


def _render_single_catalog_client_view() -> None:
    """緑帯・お客様ご提案用『🛍️ 単品ピックアップ・商品提案カタログ』（セット価格なし・原価ゼロ・被りゼロ3枚表示）。"""
    sp = st.session_state["oem3_single_prop"]
    cur_prop = st.session_state["oem3_proposals"][st.session_state["oem3_active_prop_id"]]

    try:
        payload = build_single_catalog_payload(
            single_prop=sp,
            customer_name=cur_prop.get("customer_name", "〇〇様"),
            staff=cur_prop.get("staff", st.session_state["oem3_staff"]),
            custom_images=st.session_state.get("oem3_set_custom_images", {}),
            custom_hide_usage=st.session_state.get("oem3_set_custom_hide_usage", set()),
        )
    except ClientLeakError as e:
        st.error(f"🛑 {e}")
        return

    png_bytes = render_single_catalog_png_bytes(payload)
    html_all = render_single_catalog_html(payload)
    is_locked = bool(st.session_state.get("oem3_client_locked", False))

    # 上部操作バー：テーマプリセット即切替 ＋ 🔄掲載商品調整 ＋ 📸1枚チラシPNG ＋ 📄商品提案HTML ＋ (任意)🔒
    if is_locked:
        t1, t2, t3, t4 = st.columns([2.9, 1.4, 1.25, 1.45], vertical_alignment="center")
    else:
        t1, t2, t3, t4, t5 = st.columns([2.8, 1.35, 1.2, 1.4, 0.45], vertical_alignment="center")

    pre_pick = t1.segmented_control(
        "提案テーマ切替",
        list(SINGLE_PROPOSAL_PRESETS.keys()),
        default=sp.get("preset_key") if sp.get("preset_key") in SINGLE_PROPOSAL_PRESETS else None,
        format_func=lambda k: SINGLE_PROPOSAL_PRESETS[k]["btn_label"],
        label_visibility="collapsed",
        key=f"sgl_pre_seg_{st.session_state['oem3_cart_ver']}",
    )
    if pre_pick and pre_pick != sp.get("preset_key"):
        st.session_state["oem3_single_prop"] = build_default_single_proposal(pre_pick)
        _bump_cart_ver()
        st.rerun()

    if t2.button("🔄 掲載商品を調整", type="primary", use_container_width=True):
        st.session_state["oem3_open_single_green_edit"] = True
        st.rerun()
    t3.download_button("📸 1枚チラシPNG", data=png_bytes, file_name="スマイルキッズおすすめ商品提案.png", mime="image/png", use_container_width=True)
    t4.download_button("📄 商品提案HTML", data=html_all.encode("utf-8"), file_name="スマイルキッズ商品提案カタログ_A4.html", mime="text/html", use_container_width=True)
    if not is_locked:
        if t5.button("🔒", type="tertiary", help="社内編集モードへ戻る", key="sgl_unlock_btn"):
            st.session_state["oem3_open_unlock"] = True
            st.rerun()

    # ヒーロー帯（セット合計金額なし！メーカー商品提案カタログ文法）
    bmsg_html = (
        f"<div style='background:#f0fdfa;border-left:4px solid #0f766e;padding:8px 12px;border-radius:6px;font-size:12.5px;color:#134e4a;margin-top:8px;'>"
        f"{html.escape(payload['buyer_message'])}</div>"
        if payload.get("buyer_message")
        else ""
    )
    st.markdown(
        f"""
        <div class="saas-card" style="border-left:6px solid #0f766e;padding:16px 22px;margin:8px 0 12px;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:12px;">
            <div style="flex:1.8;min-width:260px;">
              <div style="font-size:12px;color:#0f766e;font-weight:800;">{html.escape(payload['customer_display'])} ご提案用 ｜ スマイルキッズ商品ピックアップカタログ</div>
              <div style="font-size:22px;font-weight:900;color:#0f172a;margin:2px 0;">{html.escape(payload['theme_title'])}</div>
              <div style="font-size:12.5px;color:#475569;">{html.escape(payload['subtitle'])}</div>
            </div>
            <div style="text-align:right;min-width:190px;">
              <span style="display:inline-block;background:#0f766e;color:#ffffff;font-size:14px;font-weight:800;padding:5px 14px;border-radius:999px;">厳選 {payload['item_count']} 品番</span>
              <div style="font-size:11px;color:#64748b;margin-top:6px;">※卸価格・お見積りは数量に応じ個別提示</div>
              <div style="font-size:11px;color:#94a3b8;">ご提案日：{html.escape(payload['proposal_date'])} ／ 担当：{html.escape(payload['staff'])}</div>
            </div>
          </div>
          {bmsg_html}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 表示モード切替（📷 カタログ詳細［1.35:1:1 被りゼロ3枚］ ⇄ 🖼️ コンパクト一覧）
    st.session_state.setdefault("oem3_cat_layout", "gallery")
    ly_c1, ly_c2 = st.columns([2.4, 3.6], vertical_alignment="center")
    layout_mode = ly_c1.segmented_control(
        "表示切替",
        ["gallery", "compact"],
        default=st.session_state["oem3_cat_layout"],
        format_func=lambda v: "📷 カタログ詳細（使用写真つき）" if v == "gallery" else "🖼️ コンパクト一覧（全体一望）",
        label_visibility="collapsed",
        key="oem3_sgl_layout_seg",
    )
    if layout_mode and layout_mode != st.session_state["oem3_cat_layout"]:
        st.session_state["oem3_cat_layout"] = layout_mode
    cur_layout = st.session_state["oem3_cat_layout"]
    ly_c2.caption("💡 商談中の誤タップ防止のため写真はリンクなし。商品詳細を見たいときだけ右下の『↗ 公式ページ』を押してください。")

    cards_html = ""
    if cur_layout == "gallery":
        for cd in payload["cards"]:
            purl = cd.get("product_url", "")
            gals = cd.get("gallery_b64s") or []
            link_pill = (
                f"<a href='{html.escape(purl)}' target='_blank' rel='noopener noreferrer' "
                f"style='font-size:11px;font-weight:700;color:#0f766e;background:#f0fdfa;border:1px solid #99f6e4;padding:2px 9px;border-radius:999px;text-decoration:none;white-space:nowrap;'>↗ 公式ページ</a>"
                if purl
                else "<span style='font-size:10.5px;color:#0f766e;font-weight:700;'>OEM個別設計品</span>"
            )
            feat_html = f"<div style='font-size:11.5px;color:#475569;margin-top:3px;line-height:1.35;'>{html.escape(cd['short_feature'])}</div>" if cd.get("short_feature") else ""
            note_html = (
                f"<div style='font-size:11px;color:#065f46;background:#ecfdf5;border-radius:5px;padding:3px 8px;margin-top:5px;font-weight:700;'>💡 {html.escape(cd['rep_note'])}</div>"
                if cd.get("rep_note")
                else ""
            )
            msrp_html = (
                f"<div style='font-size:11px;color:#334155;font-weight:700;margin-top:4px;'>{html.escape(cd['msrp_hint'])}</div>"
                if cd.get("msrp_hint")
                else ""
            )

            if cd["is_bom_card"]:
                cards_html += (
                    f"<div class='saas-card' style='padding:10px 12px;display:flex;flex-direction:column;gap:8px;'>"
                    f"<div style='height:122px;background:#f0fdfa;border:1.5px dashed #0f766e;border-radius:8px;padding:10px;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;gap:5px;'>"
                    f"<span style='background:#0f766e;color:#fff;font-size:10.5px;font-weight:800;padding:2px 9px;border-radius:999px;'>✨ オリジナル仕様</span>"
                    f"<div style='font-size:12.5px;font-weight:800;color:#065f46;'>{html.escape(cd['spec_lines'][0])}</div></div>"
                    f"<div style='display:flex;justify-content:space-between;align-items:flex-end;gap:8px;'>"
                    f"<div><span style='font-size:10.5px;color:#0f766e;font-weight:800;'>{html.escape(cd['cat_short'])}</span>"
                    f"<div style='font-size:13.5px;font-weight:800;color:#0f172a;margin-top:2px;'>{html.escape(cd['public_name'])}</div>{feat_html}{note_html}{msrp_html}</div>"
                    f"<div style='flex-shrink:0;'>{link_pill}</div></div></div>"
                )
            elif gals:
                cols_tpl = "1.35fr 1fr 1fr" if len(gals) >= 2 else "1.35fr 1fr"
                ph_cells = (
                    f"<div class='svc-gal-photo' style='height:122px;background:#ffffff;border:1px solid #cbd5e1;border-radius:7px;padding:6px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                    f"<img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{html.escape(cd['public_name'])}' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                )
                for gb in gals[:2]:
                    ph_cells += (
                        f"<div class='svc-gal-photo' style='height:122px;background:#ffffff;border:1px solid #e2e8f0;border-radius:7px;padding:5px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                        f"<img src='data:image/jpeg;base64,{gb}' alt='使用イメージ' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                    )
                cards_html += (
                    f"<div class='saas-card' style='padding:10px 12px;display:flex;flex-direction:column;gap:8px;'>"
                    f"<div style='display:grid;grid-template-columns:{cols_tpl};gap:6px;'>{ph_cells}</div>"
                    f"<div style='display:flex;justify-content:space-between;align-items:flex-end;gap:8px;'>"
                    f"<div><span style='font-size:10.5px;color:#0f766e;font-weight:800;'>{html.escape(cd['cat_short'])}</span>"
                    f"<div style='font-size:13.5px;font-weight:800;color:#0f172a;line-height:1.3;margin-top:2px;'>{html.escape(cd['public_name'])}</div>{feat_html}{note_html}{msrp_html}</div>"
                    f"<div style='flex-shrink:0;'>{link_pill}</div></div></div>"
                )
            else:
                cards_html += (
                    f"<div class='saas-card' style='padding:10px 12px;display:grid;grid-template-columns:148px minmax(0, 1fr);gap:12px;align-items:stretch;'>"
                    f"<div class='svc-gal-photo' style='height:148px;background:#ffffff;border:1px solid #cbd5e1;border-radius:7px;padding:6px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                    f"<img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{html.escape(cd['public_name'])}' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                    f"<div style='display:flex;flex-direction:column;'>"
                    f"<span style='font-size:10.5px;color:#0f766e;font-weight:800;'>{html.escape(cd['cat_short'])}</span>"
                    f"<div style='font-size:14px;font-weight:800;color:#0f172a;line-height:1.35;margin-top:3px;'>{html.escape(cd['public_name'])}</div>"
                    f"{feat_html}{note_html}{msrp_html}"
                    f"<div style='margin-top:auto;padding-top:8px;text-align:right;'>{link_pill}</div></div></div>"
                )
        st.markdown(
            f"<div class='set-gal-grid' style='display:grid;grid-template-columns:repeat(2, minmax(0, 1fr));gap:10px;'>{cards_html}</div>",
            unsafe_allow_html=True,
        )
    else:
        n_cards = len(payload["cards"])
        web_cols = 5 if n_cards <= 5 else (4 if n_cards <= 8 else (5 if n_cards <= 12 else 6))
        thumb_h = 136 if n_cards <= 8 else 122
        for cd in payload["cards"]:
            purl = cd.get("product_url", "")
            feat_div = f"<div style='font-size:11px;color:#475569;margin-top:3px;line-height:1.3;'>{html.escape(cd['short_feature'])}</div>" if cd.get("short_feature") else ""
            note_div = f"<div style='font-size:10.5px;color:#065f46;font-weight:700;margin-top:3px;'>💡 {html.escape(cd['rep_note'])}</div>" if cd.get("rep_note") else ""
            msrp_div = f"<div style='font-size:10.5px;color:#334155;font-weight:700;margin-top:3px;'>{html.escape(cd['msrp_hint'])}</div>" if cd.get("msrp_hint") else ""
            if cd["is_bom_card"]:
                thumb_div = (
                    f"<div class='svc-thumb' style='height:{thumb_h}px;background:#f0fdfa;border:1.5px dashed #0f766e;border-radius:8px;padding:10px;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;gap:5px;'>"
                    f"<span style='background:#0f766e;color:#fff;font-size:10.5px;font-weight:800;padding:2px 8px;border-radius:999px;'>✨ オリジナル仕様</span>"
                    f"<div style='font-size:12px;font-weight:800;color:#065f46;'>{html.escape(cd['spec_lines'][0])}</div></div>"
                )
            else:
                thumb_div = (
                    f"<div class='svc-thumb' style='height:{thumb_h}px;background:#ffffff;border:1px solid #e2e8f0;border-radius:8px;padding:6px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                    f"<img src='data:image/jpeg;base64,{cd['img_b64']}' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                )
            link_small = (
                f"<a href='{html.escape(purl)}' target='_blank' rel='noopener noreferrer' style='font-size:10px;color:#0f766e;font-weight:700;text-decoration:none;background:#f0fdfa;border:1px solid #99f6e4;padding:1px 6px;border-radius:999px;white-space:nowrap;'>↗ 公式ページ</a>"
                if purl
                else ""
            )
            cards_html += (
                f"<div class='saas-card' style='padding:8px 9px;display:flex;flex-direction:column;'>"
                f"{thumb_div}"
                f"<div style='font-size:10.5px;color:#0f766e;font-weight:800;margin-top:6px;'>{html.escape(cd['cat_short'])}</div>"
                f"<div style='font-size:12.5px;font-weight:800;color:#0f172a;line-height:1.3;margin-top:2px;'>{html.escape(cd['public_name'])}</div>"
                f"{feat_div}{note_div}{msrp_div}"
                f"{f'<div style=\"margin-top:auto;padding-top:6px;text-align:right;\">{link_small}</div>' if link_small else ''}"
                f"</div>"
            )
        st.markdown(
            f"<div class='set-vis-grid' style='display:grid;grid-template-columns:repeat({web_cols}, minmax(0, 1fr));gap:10px;'>{cards_html}</div>",
            unsafe_allow_html=True,
        )

    with st.expander("📸 LINE・メール貼付用「1枚おすすめ商品チラシPNG」プレビュー"):
        st.image(png_bytes, width=760)
    with st.expander("🖨️ 印刷（A4横）・スマホ閲覧用「商品提案カタログHTML」プレビュー"):
        st.components.v1.html(html_all, height=580, scrolling=True)


def _render_single_internal_editor() -> None:
    """🛍️ 単品ピックアップ提案の社内作成2ペイン（テーマ読込・商品選定・ひとことメモ編集）。"""
    mb = st.session_state["oem3_master"]
    sp = st.session_state["oem3_single_prop"]
    items = sp["items"]

    left, right = st.columns([4.4, 5.6], gap="medium")
    with left:
        with st.container(border=True):
            st.markdown("**⚡ 季節・用途テーマを1クリック読込**")
            pcols = st.columns(3)
            for idx_p, (pk, pinfo) in enumerate(SINGLE_PROPOSAL_PRESETS.items()):
                if pcols[idx_p].button(
                    pinfo["btn_label"],
                    key=f"sgl_load_{pk}",
                    type="primary" if sp.get("preset_key") == pk else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["oem3_single_prop"] = build_default_single_proposal(pk)
                    _bump_cart_ver()
                    st.rerun()

            st.divider()
            lt1, lt2 = st.tabs(["📦 スマイルキッズ定番棚", "🧪 自作BOM品・📷写真差替"])
            with lt1:
                existing_skus = {x["sku"] for x in items}
                rows = [
                    {"選択": False, "掲載中": "✓" if s["sku"] in existing_skus else "", "区分": s["cat"], "商品名": s["name"], "品番": s["sku"]}
                    for s in SET_STANDARD_ITEMS
                ]
                with st.form(f"sgl_shelf_{st.session_state['oem3_cart_ver']}", border=False):
                    ed_s = st.data_editor(
                        pd.DataFrame(rows), hide_index=True, use_container_width=True, height=280,
                        column_order=["選択", "掲載中", "区分", "商品名", "品番"],
                        disabled=["掲載中", "区分", "商品名", "品番"],
                    )
                    if st.form_submit_button("➕ チェックした商品をカタログへ掲載", use_container_width=True, type="primary"):
                        for _, rr in ed_s[ed_s["選択"] == True].iterrows():  # noqa: E712
                            src = next(s for s in SET_STANDARD_ITEMS if s["sku"] == rr["品番"])
                            if not any(x["sku"] == src["sku"] for x in items):
                                items.append({
                                    "sku": src["sku"], "name": src["name"], "public_name": src["public_name"],
                                    "short_feature": src["short_feature"], "cat": src["cat"], "bal": src["bal"],
                                    "is_bom": False, "rep_note": "",
                                    "msrp_hint": f"参考上代 ¥{int(round(float(src['sell']) * 1.45 / 100.0) * 100):,}（税別）",
                                })
                        _bump_cart_ver()
                        st.rerun()

            with lt2:
                st.markdown("**🧪 自作BOM品（オリジナル仕様カードで掲載）**")
                for bi in mb["bom_set_catalog"]:
                    bc1, bc2 = st.columns([3.0, 1.2], vertical_alignment="center")
                    bc1.markdown(f"**{bi['name']}**")
                    if bc2.button("➕ 掲載", key=f"sgl_put_{bi['catalog_item_id']}", type="primary", use_container_width=True):
                        if not any(x["sku"] == bi["catalog_item_id"] for x in items):
                            items.append({
                                "sku": bi["catalog_item_id"], "name": bi["name"],
                                "public_name": str(bi["name"]).replace("自社オリジナル", "オリジナル"),
                                "short_feature": "御社仕様のオリジナル帯・箱対応可",
                                "spec_lines": ["50回分相当 ／ 白無地箱＋名入れ帯", "※デザイン・回数調整可"],
                                "cat": "🚽 トイレ", "bal": "toilet", "is_bom": True,
                                "rep_note": "OEM仕様・ロットに応じ柔軟対応", "msrp_hint": "参考上代 別途ご相談",
                            })
                            _bump_cart_ver()
                            st.rerun()
                st.divider()
                st.markdown("**📷 商品写真を1枚ドロップ差し替え（400px白背景へ自動整形）**")
                sku_opts = [x["sku"] for x in items] if items else [s["sku"] for s in SET_STANDARD_ITEMS]
                sku_lbls = {x["sku"]: x.get("public_name") or x["name"] for x in (items or SET_STANDARD_ITEMS)}
                up_sku = st.selectbox("差し替える商品", sku_opts, format_func=lambda k: sku_lbls.get(k, k), key="sgl_upsku")
                hide_u_chk = st.checkbox("特注デザイン差替（既存の使用写真①②を隠す）", value=False, key="sgl_uphide")
                up_file = st.file_uploader("商品画像（PNG/JPG）", type=["png", "jpg", "jpeg", "webp"], key="sgl_upimg")
                if up_file is not None and st.button("📷 この写真でカタログ画像を更新", key="sgl_upbtn", type="primary", use_container_width=True):
                    st.session_state["oem3_set_custom_images"][up_sku] = _normalize_uploaded_image_to_400_jpeg_b64(up_file.getvalue())
                    hu_set = st.session_state.setdefault("oem3_set_custom_hide_usage", set())
                    if hide_u_chk:
                        hu_set.add(up_sku)
                    else:
                        hu_set.discard(up_sku)
                    st.toast("商品写真を400px白背景へ自動整形して差し替えました！")
                    st.rerun()

    with right:
        with st.container(border=True):
            st.markdown(f"**🛍️ カタログ表紙・掲載商品リスト（現在 {len(items)} 品番・セット価格なし）**")
            sp["theme_title"] = st.text_input("表紙タイトル", value=sp["theme_title"], key="sgl_ed_title")
            r_c1, r_c2 = st.columns([2.4, 1.2], vertical_alignment="bottom")
            sp["subtitle"] = r_c1.text_input("サブ見出し", value=sp["subtitle"], key="sgl_ed_sub")
            sp["show_msrp"] = r_c2.checkbox("参考上代目安を表示", value=bool(sp.get("show_msrp", False)), key="sgl_ed_msrp")
            sp["buyer_message"] = st.text_area("バイヤー様へのひとこと（任意・社外秘NG自動検閲）", value=sp.get("buyer_message", ""), height=68, key="sgl_ed_msg")

            c_rows = [
                {"_i": i, "掲載": True, "区分": x.get("cat", ""), "商品名": x.get("public_name") or x["name"], "おすすめ一言メモ": x.get("rep_note", "")}
                for i, x in enumerate(items)
            ]
            ed_sc = st.data_editor(
                pd.DataFrame(c_rows), hide_index=True, use_container_width=True, height=235,
                column_order=["掲載", "区分", "商品名", "おすすめ一言メモ"],
                disabled=["区分", "商品名"],
                key=f"sgl_cart_ed_{st.session_state['oem3_cart_ver']}",
            )
            upd = []
            ch = False
            for _, rr in ed_sc.iterrows():
                orig = items[int(rr["_i"])]
                if not bool(rr["掲載"]):
                    ch = True
                    continue
                new_note = str(rr["おすすめ一言メモ"] or "")
                if new_note != str(orig.get("rep_note", "")):
                    orig["rep_note"] = new_note
                    ch = True
                upd.append(orig)
            if ch:
                sp["items"] = upd
                _bump_cart_ver()
                st.rerun()

            if st.button("👁️ 単品ピックアップ提案カタログ（緑帯・お客様モード）を開く →", type="primary", use_container_width=True, key="sgl_open_client"):
                st.session_state["oem3_is_internal"] = False
                st.rerun()


def _render_set_visual_catalog_client_view() -> None:
    """緑帯・お客様ご提案用『防災セット・ビジュアル中身カタログ』（1クリックで単品ピックアップ提案へ切替可能）。"""
    if _render_catalog_kind_switcher("client") == "single":
        _render_single_catalog_client_view()
        return

    set_plans = st.session_state["oem3_set_plans"]
    ak = st.session_state["oem3_active_set_key"]
    if ak not in set_plans:
        ak = next(iter(set_plans))
        st.session_state["oem3_active_set_key"] = ak
    lots = int(st.session_state["oem3_set_lots"])
    t_mgn = float(st.session_state["oem3_set_target_margin"])
    extra_c = float(st.session_state["oem3_set_pack_cost"]) + float(st.session_state["oem3_set_labor_cost"]) + float(st.session_state["oem3_set_ship_cost"])
    cur_prop = st.session_state["oem3_proposals"][st.session_state["oem3_active_prop_id"]]

    try:
        cat_payload = build_set_visual_catalog_payload(
            set_plans=set_plans,
            active_key=ak,
            customer_name=cur_prop.get("customer_name", "〇〇様"),
            staff=cur_prop.get("staff", st.session_state["oem3_staff"]),
            lots=lots,
            target_margin_pct=t_mgn,
            extra_cost=extra_c,
            custom_images=st.session_state.get("oem3_set_custom_images", {}),
            custom_hide_usage=st.session_state.get("oem3_set_custom_hide_usage", set()),
        )
    except ClientLeakError as e:
        st.error(f"🛑 {e}")
        return

    active_pl = next((p for p in cat_payload["plans"] if p["key"] == ak), cat_payload["plans"][0])
    png_bytes = render_set_catalog_png_bytes(active_pl, cat_payload["customer_display"], cat_payload["staff"], lots)
    html_all = render_multi_set_catalog_html(cat_payload)
    is_locked = bool(st.session_state.get("oem3_client_locked", False))

    # 上部操作バー：A/B/C即切替 ＋ 🔄グリーン編集 ＋ 📸1枚PNG ＋ 📄A4複数HTML ＋ (任意)極小🔒
    if is_locked:
        t1, t2, t3, t4 = st.columns([2.8, 1.45, 1.25, 1.45], vertical_alignment="center")
    else:
        t1, t2, t3, t4, t5 = st.columns([2.7, 1.4, 1.2, 1.4, 0.45], vertical_alignment="center")

    pk_pick = t1.segmented_control(
        "セット案切替",
        [p["key"] for p in cat_payload["plans"]],
        default=ak,
        format_func=lambda k: next(p["label"] for p in cat_payload["plans"] if p["key"] == k),
        label_visibility="collapsed",
        key=f"set_cl_seg_{st.session_state['oem3_cart_ver']}",
    )
    if pk_pick and pk_pick != ak:
        st.session_state["oem3_active_set_key"] = pk_pick
        st.rerun()

    if t2.button("🔄 中身をその場で調整", type="primary", use_container_width=True):
        st.session_state["oem3_open_green_edit"] = True
        st.rerun()
    t3.download_button("📸 1枚カタログPNG", data=png_bytes, file_name=f"防災セットカタログ_{active_pl['key']}案.png", mime="image/png", use_container_width=True)
    t4.download_button("📄 A4複数セットHTML", data=html_all.encode("utf-8"), file_name="防災セット比較カタログ_A4印刷.html", mime="text/html", use_container_width=True)
    if not is_locked:
        if t5.button("🔒", type="tertiary", help="社内編集モード（原価表示）へ戻る"):
            st.session_state["oem3_open_unlock"] = True
            st.rerun()

    # 1枚ヒーロー帯（左：セット名・保管サイズ ／ 中央：防災バランス5アイコン ／ 右：参考ご提供単価＋極小秘密ドット）
    bal_html = "".join(
        f"<span style='display:inline-block;padding:4px 10px;border-radius:999px;font-size:12px;font-weight:700;"
        f"background:{'#0f766e' if b['covered'] else '#f1f5f9'};color:{'#ffffff' if b['covered'] else '#94a3b8'};'>"
        f"{b['icon']} {html.escape(b['label'])}</span>"
        for b in active_pl["balance"]
    )
    secret_dot = (
        "<span title='BOM基準ロット要確認' style='display:inline-block;width:6px;height:6px;border-radius:50%;background:#f59e0b;margin-left:5px;vertical-align:middle;'></span>"
        if active_pl["has_secret_risk_dot"]
        else "<span style='display:inline-block;width:6px;height:6px;border-radius:50%;background:#cbd5e1;margin-left:5px;vertical-align:middle;'></span>"
    )
    st.markdown(
        f"""
        <div class="saas-card" style="border-left:6px solid #0f766e;padding:16px 22px;margin:8px 0 14px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:14px;">
          <div style="flex:1.4;min-width:240px;">
            <div style="font-size:12px;color:#0f766e;font-weight:800;">{html.escape(cat_payload['customer_display'])} ご提案用カタログ（ご想定 {lots:,}セット）</div>
            <div style="font-size:22px;font-weight:900;color:#0f172a;margin:2px 0;">{html.escape(active_pl['label'])}</div>
            <div style="font-size:12.5px;color:#475569;">{html.escape(active_pl['target_note'])} ／ 収納：{html.escape(active_pl['storage_note'])}</div>
          </div>
          <div style="flex:1.1;min-width:240px;">
            <div style="font-size:11px;font-weight:700;color:#64748b;margin-bottom:5px;">防災バランス 5要素チェック（不足カテゴリは薄表示）</div>
            <div style="display:flex;flex-wrap:wrap;gap:5px;">{bal_html}</div>
          </div>
          <div style="text-align:right;min-width:190px;">
            <div style="font-size:11px;color:#64748b;font-weight:700;">参考ご提供単価（税別）{secret_dot}</div>
            <div style="font-size:32px;font-weight:900;color:#0f172a;line-height:1.1;">¥{active_pl['unit_price']:,}</div>
            <div style="font-size:12px;color:#0f766e;font-weight:700;">計 {active_pl['total_pieces']}点（{active_pl['item_types_count']}品目）</div>
            <div style="font-size:10.5px;color:#94a3b8;margin-top:2px;">※数量・仕様確定後に正式お見積りをご提示いたします</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 表示モード切替（📷 カタログ詳細［1.35:1:1 被りゼロ3枚］ ⇄ 🖼️ コンパクト一覧［全体一望］）
    st.session_state.setdefault("oem3_cat_layout", "gallery")
    ly_c1, ly_c2 = st.columns([2.4, 3.6], vertical_alignment="center")
    layout_mode = ly_c1.segmented_control(
        "表示切替",
        ["gallery", "compact"],
        default=st.session_state["oem3_cat_layout"],
        format_func=lambda v: "📷 カタログ詳細（使用写真つき）" if v == "gallery" else "🖼️ コンパクト一覧（全体一望）",
        label_visibility="collapsed",
        key="oem3_cat_layout_seg",
    )
    if layout_mode and layout_mode != st.session_state["oem3_cat_layout"]:
        st.session_state["oem3_cat_layout"] = layout_mode
    cur_layout = st.session_state["oem3_cat_layout"]
    ly_c2.caption("💡 商談中の誤タップ防止のため写真はリンクなし。商品詳細を見たいときだけ右下の『↗ 公式ページ』を押してください。")

    cards_html = ""
    if cur_layout == "gallery":
        # 📷 カタログ詳細（2列：黒ラベル廃止・1.35:1:1比率でサムネ＋重複ゼロ使用画像①②・0枚時は右テキスト2カラム自動フォールバック）
        for cd in active_pl["cards"]:
            q_badge = f"<span style='position:absolute;top:5px;right:5px;background:#0f766e;color:#fff;font-size:11px;font-weight:800;padding:2px 7px;border-radius:999px;z-index:2;'>×{cd['qty']}</span>" if cd["qty"] >= 2 else ""
            purl = cd.get("product_url", "")
            gals = cd.get("gallery_b64s") or []
            link_pill = (
                f"<a href='{html.escape(purl)}' target='_blank' rel='noopener noreferrer' "
                f"style='font-size:11px;font-weight:700;color:#0f766e;background:#f0fdfa;border:1px solid #99f6e4;padding:2px 9px;border-radius:999px;text-decoration:none;white-space:nowrap;'>↗ 公式ページ</a>"
                if purl
                else "<span style='font-size:10.5px;color:#0f766e;font-weight:700;'>OEM個別設計品</span>"
            )
            feat_html = f"<div style='font-size:11.5px;color:#475569;margin-top:3px;line-height:1.35;'>{html.escape(cd['short_feature'])}</div>" if cd.get("short_feature") else ""

            if cd["is_bom_card"]:
                cards_html += (
                    f"<div class='saas-card' style='padding:10px 12px;display:flex;flex-direction:column;gap:8px;'>"
                    f"<div style='position:relative;height:122px;background:#f0fdfa;border:1.5px dashed #0f766e;border-radius:8px;padding:10px;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;gap:5px;'>"
                    f"{q_badge}<span style='background:#0f766e;color:#fff;font-size:10.5px;font-weight:800;padding:2px 9px;border-radius:999px;'>✨ オリジナル仕様</span>"
                    f"<div style='font-size:12.5px;font-weight:800;color:#065f46;'>{html.escape(cd['spec_lines'][0])}</div>"
                    f"<div style='font-size:11px;color:#475569;'>{html.escape(cd['spec_lines'][-1])}</div></div>"
                    f"<div style='display:flex;justify-content:space-between;align-items:flex-end;gap:8px;'>"
                    f"<div><span style='font-size:10.5px;color:#0f766e;font-weight:800;'>{html.escape(cd['cat_short'])}</span>"
                    f"<div style='font-size:13.5px;font-weight:800;color:#0f172a;line-height:1.3;margin-top:2px;'>{html.escape(cd['public_name'])}</div>{feat_html}</div>"
                    f"<div style='flex-shrink:0;'>{link_pill}</div></div></div>"
                )
            elif gals:
                # メイン大きめ(1.35fr) ＋ 使用①(1fr) ［＋ 使用②(1fr)］：黒ラベルなし・文字ゼロで主従明快！
                cols_tpl = "1.35fr 1fr 1fr" if len(gals) >= 2 else "1.35fr 1fr"
                ph_cells = (
                    f"<div class='svc-gal-photo' style='position:relative;height:122px;background:#ffffff;border:1px solid #cbd5e1;border-radius:7px;padding:6px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                    f"{q_badge}<img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{html.escape(cd['public_name'])}' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                )
                for gb in gals[:2]:
                    ph_cells += (
                        f"<div class='svc-gal-photo' style='height:122px;background:#ffffff;border:1px solid #e2e8f0;border-radius:7px;padding:5px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                        f"<img src='data:image/jpeg;base64,{gb}' alt='使用イメージ' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                    )
                cards_html += (
                    f"<div class='saas-card' style='padding:10px 12px;display:flex;flex-direction:column;gap:8px;'>"
                    f"<div style='display:grid;grid-template-columns:{cols_tpl};gap:6px;'>{ph_cells}</div>"
                    f"<div style='display:flex;justify-content:space-between;align-items:flex-end;gap:8px;'>"
                    f"<div><span style='font-size:10.5px;color:#0f766e;font-weight:800;'>{html.escape(cd['cat_short'])}</span>"
                    f"<div style='font-size:13.5px;font-weight:800;color:#0f172a;line-height:1.3;margin-top:2px;'>{html.escape(cd['public_name'])}</div>{feat_html}</div>"
                    f"<div style='flex-shrink:0;'>{link_pill}</div></div></div>"
                )
            else:
                # 使用写真0枚の品番：左写真＋右テキスト2カラムへ自動フォールバック（カード密度を統一！）
                cards_html += (
                    f"<div class='saas-card' style='padding:10px 12px;display:grid;grid-template-columns:148px minmax(0, 1fr);gap:12px;align-items:stretch;'>"
                    f"<div class='svc-gal-photo' style='position:relative;height:148px;background:#ffffff;border:1px solid #cbd5e1;border-radius:7px;padding:6px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                    f"{q_badge}<img src='data:image/jpeg;base64,{cd['img_b64']}' alt='{html.escape(cd['public_name'])}' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                    f"<div style='display:flex;flex-direction:column;'>"
                    f"<span style='font-size:10.5px;color:#0f766e;font-weight:800;'>{html.escape(cd['cat_short'])}</span>"
                    f"<div style='font-size:14px;font-weight:800;color:#0f172a;line-height:1.35;margin-top:3px;'>{html.escape(cd['public_name'])}</div>"
                    f"{feat_html}"
                    f"<ul style='margin:6px 0 0 16px;padding:0;font-size:11px;color:#64748b;line-height:1.5;'>"
                    f"<li>セット標準同梱（単体バラ売りなし）</li><li>詳細寸法・仕様は公式ページ参照</li></ul>"
                    f"<div style='margin-top:auto;padding-top:8px;text-align:right;'>{link_pill}</div>"
                    f"</div></div>"
                )
        st.markdown(
            f"<div class='set-gal-grid' style='display:grid;grid-template-columns:repeat(2, minmax(0, 1fr));gap:10px;'>{cards_html}</div>",
            unsafe_allow_html=True,
        )
    else:
        # 🖼️ コンパクト一覧（4〜5列・ミニバー廃止でメイン1枚＋商品名＋1行特長＋右下極小リンクのみ！）
        n_cards = len(active_pl["cards"])
        web_cols = 5 if n_cards <= 5 else (4 if n_cards <= 8 else (5 if n_cards <= 12 else 6))
        thumb_h = 136 if n_cards <= 8 else 122
        for cd in active_pl["cards"]:
            q_badge = f"<span style='position:absolute;top:5px;right:5px;background:#0f766e;color:#fff;font-size:11px;font-weight:800;padding:2px 7px;border-radius:999px;'>×{cd['qty']}</span>" if cd["qty"] >= 2 else ""
            feat_div = f"<div style='font-size:11px;color:#475569;margin-top:3px;line-height:1.3;'>{html.escape(cd['short_feature'])}</div>" if (active_pl["show_feature"] and cd["short_feature"]) else ""
            purl = cd.get("product_url", "")
            if cd["is_bom_card"]:
                thumb_div = (
                    f"<div class='svc-thumb' style='position:relative;height:{thumb_h}px;background:#f0fdfa;border:1.5px dashed #0f766e;border-radius:8px;padding:10px;display:flex;flex-direction:column;align-items:center;justify-content:center;text-align:center;gap:5px;'>"
                    f"{q_badge}<span style='background:#0f766e;color:#fff;font-size:10.5px;font-weight:800;padding:2px 8px;border-radius:999px;'>✨ オリジナル仕様</span>"
                    f"<div style='font-size:12px;font-weight:800;color:#065f46;line-height:1.25;'>{html.escape(cd['spec_lines'][0])}</div>"
                    f"<div style='font-size:10.5px;color:#475569;'>{html.escape(cd['spec_lines'][-1])}</div></div>"
                )
            else:
                thumb_div = (
                    f"<div class='svc-thumb' style='position:relative;height:{thumb_h}px;background:#ffffff;border:1px solid #e2e8f0;border-radius:8px;padding:6px;display:flex;align-items:center;justify-content:center;overflow:hidden;'>"
                    f"{q_badge}<img src='data:image/jpeg;base64,{cd['img_b64']}' style='max-width:100%;max-height:100%;object-fit:contain;' /></div>"
                )
            link_small = (
                f"<a href='{html.escape(purl)}' target='_blank' rel='noopener noreferrer' style='font-size:10px;color:#0f766e;font-weight:700;text-decoration:none;background:#f0fdfa;border:1px solid #99f6e4;padding:1px 6px;border-radius:999px;white-space:nowrap;'>↗ 公式ページ</a>"
                if purl
                else ""
            )
            cards_html += (
                f"<div class='saas-card' style='padding:8px 9px;display:flex;flex-direction:column;'>"
                f"{thumb_div}"
                f"<div style='font-size:10.5px;color:#0f766e;font-weight:800;margin-top:6px;'>{html.escape(cd['cat_short'])}</div>"
                f"<div style='font-size:12.5px;font-weight:800;color:#0f172a;line-height:1.3;margin-top:2px;'>{html.escape(cd['public_name'])}</div>"
                f"{feat_div}"
                f"{f'<div style=\"margin-top:auto;padding-top:6px;text-align:right;\">{link_small}</div>' if link_small else ''}"
                f"</div>"
            )
        st.markdown(
            f"<div class='set-vis-grid' style='display:grid;grid-template-columns:repeat({web_cols}, minmax(0, 1fr));gap:10px;'>{cards_html}</div>",
            unsafe_allow_html=True,
        )

    with st.expander("📸 LINE・メール貼付用「1枚カタログPNG」プレビュー"):
        st.image(png_bytes, width=760)
    with st.expander("🖨️ 印刷（A4横1頁収まり）・スマホ閲覧用「複数セットHTML」プレビュー"):
        st.components.v1.html(html_all, height=580, scrolling=True)


def _render_set_cockpit() -> None:
    """🎒 防災セット組みパズル ⇄ 🛍️ 単品ピックアップ提案（社内編集2ペイン ⇄ 緑帯ビジュアルカタログ＆グリーン編集）。"""
    if not st.session_state["oem3_is_internal"]:
        _render_set_visual_catalog_client_view()
        return

    if _render_catalog_kind_switcher("internal") == "single":
        _render_single_internal_editor()
        return

    mb = st.session_state["oem3_master"]
    set_plans = st.session_state["oem3_set_plans"]
    ak = st.session_state["oem3_active_set_key"]
    if ak not in set_plans:
        ak = next(iter(set_plans))
        st.session_state["oem3_active_set_key"] = ak
    cur_plan = set_plans[ak]
    cart = cur_plan["items"]
    lots = int(st.session_state["oem3_set_lots"])
    t_mgn = int(st.session_state["oem3_set_target_margin"])
    extra_c = int(st.session_state["oem3_set_pack_cost"]) + int(st.session_state["oem3_set_labor_cost"]) + int(st.session_state["oem3_set_ship_cost"])

    item_cost = sum(float(x["cost"]) * int(x["qty"]) for x in cart)
    tot_cost = item_cost + extra_c
    # 目標粗利率からの推奨ご提供単価（10円丸め）
    auto_sell = max(500, int(round((tot_cost / max(0.15, 1.0 - t_mgn / 100.0)) / 10.0) * 10))
    profit = auto_sell - tot_cost
    margin = (profit / auto_sell * 100.0) if auto_sell else 0.0
    m_col = "#065f46" if margin >= t_mgn else "#dc2626"
    covered_cnt = len({str(x.get("bal", "")) for x in cart} & {c[0] for c in BALANCE_5_CATS})

    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell"><div class="kpi-lbl">1セット 原価合計（諸掛¥{extra_c}込）</div><div class="kpi-val">¥{int(tot_cost):,}</div><div class="kpi-sub">商品原価 ¥{int(item_cost):,} ／ {len(cart)}品目（計{sum(int(x['qty']) for x in cart)}点）</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">参考ご提供単価（目標粗利{t_mgn}%逆算）</div><div class="kpi-val">¥{auto_sell:,}</div><div class="kpi-sub">希望数量 {lots:,}セット ／ 防災5要素 {covered_cnt}/5 充足</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">1セット 粗利 ／ 粗利率</div><div class="kpi-val" style="color:{m_col};">¥{int(profit):,} <span style="font-size:15px;">({margin:.1f}%)</span></div><div class="kpi-sub">{'目標粗利クリア 🟢' if margin >= t_mgn else '目標未達 🟠'}</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">案件合計（{lots:,}セット）</div><div class="kpi-val" style="font-size:17px;">売上 ¥{int(auto_sell*lots):,}</div><div class="kpi-sub">合計粗利 ¥{int(profit*lots):,}</div></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    left, right = st.columns([4.4, 5.6], gap="medium")
    with left:
        with st.container(border=True):
            lt1, lt2 = st.tabs(["📦 自社定番商品棚", "🧪 自作BOM品・📷写真差替"])
            with lt1:
                rows = [{"選択": False, "個数": 1, "区分": s["cat"], "商品名": s["name"], "原価¥": s["cost"], "在庫": s["stock"], "sku": s["sku"]} for s in SET_STANDARD_ITEMS]
                with st.form(f"set_shelf_{ak}_{st.session_state['oem3_cart_ver']}", border=False):
                    ed_s = st.data_editor(
                        pd.DataFrame(rows), hide_index=True, use_container_width=True, height=290,
                        column_order=["選択", "個数", "区分", "商品名", "原価¥", "在庫"],
                        disabled=["区分", "商品名", "原価¥", "在庫"],
                    )
                    if st.form_submit_button("➕ チェックした商品をセットへ追加", use_container_width=True, type="primary"):
                        for _, rr in ed_s[ed_s["選択"] == True].iterrows():  # noqa: E712
                            src = next(s for s in SET_STANDARD_ITEMS if s["sku"] == rr["sku"])
                            ex = next((x for x in cart if x["sku"] == src["sku"]), None)
                            if ex:
                                ex["qty"] += int(rr["個数"])
                            else:
                                cart.append({**src, "qty": int(rr["個数"]), "is_bom": False, "base_lot": 0})
                        _bump_cart_ver()
                        st.rerun()

            with lt2:
                st.markdown("**🧪 自作BOM品（オリジナル仕様カードでカタログ掲載）**")
                for bi in mb["bom_set_catalog"]:
                    bc1, bc2 = st.columns([3.0, 1.2], vertical_alignment="center")
                    bc1.markdown(f"**{bi['name']}**\n\n基準ロット:`{bi['base_lot_sets']:,}個` ／ 基準原価:`¥{bi['unit_cost_at_base_lot']:.1f}`")
                    if bc2.button("➕ 投入", key=f"put_{ak}_{bi['catalog_item_id']}", type="primary", use_container_width=True):
                        cart.append({
                            "sku": bi["catalog_item_id"], "name": bi["name"],
                            "public_name": str(bi["name"]).replace("自社オリジナル", "オリジナル"),
                            "short_feature": "御社仕様のオリジナル帯・箱対応可",
                            "spec_lines": ["50回分相当 ／ 白無地箱＋名入れ帯", "※デザイン・回数調整可"],
                            "cost": float(bi["unit_cost_at_base_lot"]), "sell": round(float(bi["unit_cost_at_base_lot"]) / 0.65, -1),
                            "qty": 1, "is_bom": True, "base_lot": int(bi["base_lot_sets"]), "cat": "🚽 トイレ", "bal": "toilet",
                        })
                        _bump_cart_ver()
                        st.rerun()
                st.divider()
                st.markdown("**📷 商品写真を1枚ドロップ差し替え（400px白背景へ自動整形）**")
                sku_opts = [x["sku"] for x in cart] if cart else [s["sku"] for s in SET_STANDARD_ITEMS]
                sku_lbls = {x["sku"]: x.get("public_name") or x["name"] for x in (cart or SET_STANDARD_ITEMS)}
                up_sku = st.selectbox("差し替える商品", sku_opts, format_func=lambda k: sku_lbls.get(k, k), key=f"upsku_{ak}")
                hide_u_chk = st.checkbox("特注デザイン差替（既存の使用写真①②を隠す）", value=False, key=f"uphide_{ak}")
                up_file = st.file_uploader("商品画像（PNG/JPG）", type=["png", "jpg", "jpeg", "webp"], key=f"upimg_{ak}")
                if up_file is not None and st.button("📷 この写真でカタログ画像を更新", type="primary", use_container_width=True):
                    st.session_state["oem3_set_custom_images"][up_sku] = _normalize_uploaded_image_to_400_jpeg_b64(up_file.getvalue())
                    hu_set = st.session_state.setdefault("oem3_set_custom_hide_usage", set())
                    if hide_u_chk:
                        hu_set.add(up_sku)
                    else:
                        hu_set.discard(up_sku)
                    st.toast("商品写真を400px白背景へ自動整形（約20KB）して差し替えました！")
                    st.rerun()

    with right:
        # 複数セットパターン切替（A/B/C）＋ 新規複製 ＋ 数量/諸掛/目標粗利
        rc1, rc2, rc3 = st.columns([2.8, 1.1, 1.6], vertical_alignment="center")
        picked_sk = rc1.segmented_control(
            "セット案",
            list(set_plans.keys()),
            default=ak,
            format_func=lambda k: f"{k}案({len(set_plans[k]['items'])}品目)",
            label_visibility="collapsed",
            key=f"set_pk_seg_{st.session_state['oem3_cart_ver']}",
        )
        if picked_sk and picked_sk != ak:
            st.session_state["oem3_active_set_key"] = picked_sk
            _bump_cart_ver()
            st.rerun()
        with rc2.popover("➕ 新規", use_container_width=True):
            if st.button("今のセットを複製", use_container_width=True):
                nk = next((ch for ch in ("A", "B", "C", "D") if ch not in set_plans), f"S{len(set_plans)+1}")
                set_plans[nk] = copy.deepcopy(cur_plan)
                set_plans[nk]["key"] = nk
                set_plans[nk]["label"] = f"{nk}案：別パターン"
                st.session_state["oem3_active_set_key"] = nk
                _bump_cart_ver()
                st.rerun()
        with rc3.popover("⚙️ 数量・諸掛・目標粗利", use_container_width=True):
            st.session_state["oem3_set_lots"] = int(st.number_input("受注セット数", min_value=50, value=lots, step=100))
            st.session_state["oem3_set_target_margin"] = int(st.slider("目標粗利率(%)", 20, 55, t_mgn))
            st.session_state["oem3_set_pack_cost"] = int(st.number_input("包材費(¥)", min_value=0, value=int(st.session_state["oem3_set_pack_cost"]), step=20))
            st.session_state["oem3_set_labor_cost"] = int(st.number_input("セット工賃(¥)", min_value=0, value=int(st.session_state["oem3_set_labor_cost"]), step=10))
            st.session_state["oem3_set_ship_cost"] = int(st.number_input("送料目安(¥)", min_value=0, value=int(st.session_state["oem3_set_ship_cost"]), step=10))
            if st.button("設定を反映", type="primary", use_container_width=True):
                st.rerun()

        with st.container(border=True):
            n_c1, n_c2 = st.columns([2.3, 1.7])
            cur_plan["label"] = n_c1.text_input("セット名（カタログ表紙見出し）", value=cur_plan["label"], key=f"slbl_{ak}")
            cur_plan["storage_note"] = n_c2.text_input("収納・保管サイズ目安", value=cur_plan["storage_note"], key=f"sstg_{ak}")

            c_rows = [{"_i": i, "区分": x.get("cat", ""), "商品名": x["name"], "個数": int(x["qty"]), "原価¥": float(x["cost"])} for i, x in enumerate(cart)]
            ed_sc = st.data_editor(
                pd.DataFrame(c_rows), hide_index=True, use_container_width=True, height=260,
                column_order=["区分", "商品名", "個数", "原価¥"],
                disabled=["区分", "商品名", "原価¥"],
                column_config={"個数": st.column_config.NumberColumn("個数(0=削除)", min_value=0, step=1, width="small")},
                key=f"set_cart_ed_{ak}_{st.session_state['oem3_cart_ver']}",
            )
            upd = []
            ch = False
            for _, rr in ed_sc.iterrows():
                orig = cart[int(rr["_i"])]
                nq = int(rr["個数"])
                if nq <= 0:
                    ch = True
                    continue
                if nq != int(orig["qty"]):
                    orig["qty"] = nq
                    ch = True
                upd.append(orig)
            if ch:
                cur_plan["items"] = upd
                _bump_cart_ver()
                st.rerun()

            for it in cart:
                if it.get("is_bom") and lots < it.get("base_lot", 0) * 0.5:
                    st.warning(f"⚠️ 『{it['name']}』はBOM基準ロット（{it['base_lot']:,}個）の半分未満（現在{lots:,}セット）：単価再確認が必要です！")

            if st.button("👁️ 写真入りビジュアル中身カタログ（緑帯・お客様モード）を開く →", type="primary", use_container_width=True):
                st.session_state["oem3_is_internal"] = False
                st.rerun()


def _render_history_workspace() -> None:
    mb = st.session_state["oem3_master"]
    pmap = _parts_index(mb)
    props = st.session_state["oem3_proposals"]

    cnt_all = len(props)
    cnt_won = sum(1 for p in props.values() if p["status"] in ("completed", "in_progress"))
    cnt_sub = sum(1 for p in props.values() if p["status"] == "submission_due")
    cnt_lost = sum(1 for p in props.values() if p["status"] == "lost")
    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell"><div class="kpi-lbl">登録・過去提案（総数）</div><div class="kpi-val">{cnt_all} 件</div><div class="kpi-sub">当時の確定スナップショット保存済</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">成約・受注進行中</div><div class="kpi-val" style="color:#065f46;">{cnt_won} 件</div><div class="kpi-sub">勝ちレシピを1クリックで最新単価流用</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">⭐ 提出締切あり商談</div><div class="kpi-val" style="color:#1d4ed8;">{cnt_sub} 件</div><div class="kpi-sub">締切ボードと自動連動</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">📦 見送り（リベンジ候補）</div><div class="kpi-val" style="color:#b45309;">{cnt_lost} 件</div><div class="kpi-sub">価格NG・納期NG等の理由チップから発掘</div></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    f1, f2, f3 = st.columns([2.2, 1.3, 2.5])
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
            c1, c2 = st.columns([4.0, 1.4], vertical_alignment="center")
            c1.markdown(
                f"**{STATUS_LABELS.get(prop['status'], '')} {prop['customer_name']}｜{prop['title']}** (`{pid}`) — 数量 `{prop['target_sets']:,}個` ／ 当時売価 `¥{prop['target_sell_price']:,}` ／ 担当:{prop['staff']}\n\n"
                f"当時の部材原価：**¥{recalc['orig_cost_per_set']:.1f}** → 最新単価再計算：**¥{recalc['latest_cost_per_set']:.1f}**（**{diff_badge}**）"
            )
            for b in recalc["badges"]:
                c1.info(b)
            if prop.get("lost_reasons"):
                c1.warning(f"見送り理由：{', '.join(prop['lost_reasons'])} ／ メモ：{prop.get('lost_memo', '')}")

            if c2.button("📋 最新単価で流用して開く", key=f"clone_{pid}", type="primary", use_container_width=True):
                new_id = f"OEM-{datetime.now().strftime('%Y%m')}-{len(props)+1:03d}"
                cloned = copy.deepcopy(prop)
                cloned["proposal_id"] = new_id
                cloned["status"] = "draft"
                cloned["title"] = f"【流用】{prop['title']}"
                cloned["lost_reasons"] = []
                cloned["lost_memo"] = ""
                for pl in cloned["plans"].values():
                    for ln in pl["lines"]:
                        old_p = pmap.get(ln.get("part_id", ""))
                        if old_p and old_p.get("status") in ("deprecated", "merged") and old_p.get("replaced_by_part_id"):
                            ln["part_id"] = old_p["replaced_by_part_id"]
                props[new_id] = cloned
                st.session_state["oem3_active_prop_id"] = new_id
                st.session_state["_oem3_pending_ws"] = "parts"
                st.session_state["oem3_is_internal"] = True
                _bump_cart_ver()
                st.toast(f"最新単価・後継部材で新規案件 `{new_id}` を作成し、編集画面を開きました！")
                st.rerun()


ASSIGNEE_OPTIONS = ["水原", "佐藤", "高橋", "企画", "発注", "倉庫", "事務", "未定"]
CAL_CAT_OPTIONS = ["完成予定", "緊急", "先方待ち", "通常", "提出締切"]

_MTC_CAL_CSS = """
.mtc-tbl {
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    background: #ffffff;
    font-family: "Yu Gothic UI", "Meiryo", sans-serif;
    border: 1px solid #cbd5e1;
}
.mtc-tbl th {
    padding: 6px 0;
    font-size: 12px;
    font-weight: 700;
    text-align: center;
    color: #475569;
    background: #ffffff;
    border-bottom: 1px solid #cbd5e1;
    border-right: 1px solid #e2e8f0;
}
.mtc-tbl th:last-child { border-right: none; }
.mtc-tbl th.sun { color: #dc2626; }
.mtc-tbl th.sat { color: #2563eb; }

.mtc-td {
    vertical-align: top;
    height: 112px;
    padding: 3px 4px 4px 4px;
    border: 1px solid #d1d5db;
    background: #ffffff;
    cursor: pointer;
    transition: background-color 0.1s;
}
.mtc-td:hover { background: #f8fafc; }
.mtc-td.out { background: #f3f4f6; }
.mtc-td.out .mtc-dnum { color: #94a3b8; }
.mtc-td.today {
    background: #ffffff;
    box-shadow: inset 0 0 0 1.5px #2563eb;
}
.mtc-td.today .mtc-dnum { color: #2563eb; font-weight: 800; }

.mtc-dnum {
    font-size: 12px;
    font-weight: 600;
    color: #475569;
    line-height: 1.25;
    margin: 0 0 2px 2px;
    text-align: left;
    user-select: none;
}
.mtc-ev {
    border-radius: 3px;
    padding: 2px 6px;
    margin-top: 2px;
    font-size: 12px;
    font-weight: 600;
    line-height: 1.35;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    cursor: pointer;
}
.mtc-ev:hover { filter: brightness(0.94); }
.mtc-more {
    font-size: 11px;
    color: #2563eb;
    font-weight: 600;
    margin-top: 3px;
    padding-left: 2px;
    cursor: pointer;
}
.mtc-more:hover { text-decoration: underline; }
@media (max-width: 640px) {
    .mtc-tbl th { padding: 4px 0; font-size: 11px; }
    .mtc-td { height: 62px; padding: 2px 2px 3px 2px; }
    .mtc-dnum { font-size: 11px; margin: 0 0 2px 1px; }
    .mtc-ev { padding: 1px 3px; margin-top: 2px; font-size: 9.5px; line-height: 1.25; border-radius: 2px; }
    .mtc-more { font-size: 9px; margin-top: 1px; padding-left: 1px; }
}
"""

_MTC_CAL_JS = """
export default function(component) {
    const { data, parentElement, setTriggerValue } = component;
    let root = parentElement.querySelector("#mtc-root");
    if (!root) {
        root = document.createElement("div");
        root.id = "mtc-root";
        parentElement.appendChild(root);
    }
    const esc = (s) => String(s ?? "")
        .replace(/&/g, "&amp;").replace(/</g, "&lt;")
        .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");

    const dows = ["日", "月", "火", "水", "木", "金", "土"];
    let h = '<table class="mtc-tbl"><thead><tr>';
    dows.forEach((d, i) => {
        const cls = i === 0 ? "sun" : (i === 6 ? "sat" : "");
        h += `<th class="${cls}">${d}</th>`;
    });
    h += "</tr></thead><tbody>";

    for (const wk of (data?.weeks || [])) {
        h += "<tr>";
        for (const c of wk) {
            const cls = ["mtc-td", c.in_m ? "" : "out", c.is_today ? "today" : ""].filter(Boolean).join(" ");
            h += `<td class="${cls}" data-date="${esc(c.iso)}">`;
            h += `<div class="mtc-dnum">${esc(c.day_label)}</div>`;
            const evs = c.events || [];
            evs.slice(0, 3).forEach((ev) => {
                h += `<div class="mtc-ev" data-date="${esc(c.iso)}" data-pid="${esc(ev.pid || "")}" data-msid="${esc(ev.ms_id || "")}" title="${esc(ev.tooltip)}" style="background:${esc(ev.bg)};color:${esc(ev.tx)};">${esc(ev.label)}</div>`;
            });
            if (evs.length > 3) {
                h += `<div class="mtc-more" data-date="${esc(c.iso)}">さらに ${evs.length - 3} 件表示</div>`;
            }
            h += "</td>";
        }
        h += "</tr>";
    }
    h += "</tbody></table>";
    root.innerHTML = h;

    root.onclick = (e) => {
        const evEl = e.target.closest(".mtc-ev");
        if (evEl) {
            e.stopPropagation();
            setTriggerValue("picked", {
                date: evEl.dataset.date,
                pid: evEl.dataset.pid || "",
                ms_id: evEl.dataset.msid || "",
                ts: Date.now(),
            });
            return;
        }
        const td = e.target.closest("td[data-date]");
        if (td) {
            setTriggerValue("picked", {
                date: td.dataset.date,
                pid: "",
                ms_id: "",
                ts: Date.now(),
            });
        }
    };
}
"""

_mtc_calendar_v2 = (
    st.components.v2.component(
        name="mtc_seamless_calendar",
        html='<div id="mtc-root"></div>',
        css=_MTC_CAL_CSS,
        js=_MTC_CAL_JS,
    )
    if hasattr(getattr(st.components, "v2", None), "component")
    else None
)


def _collect_calendar_events_by_day(
    proposals: dict[str, dict[str, Any]],
    staff_filter: str = "全員",
    base_date: date | None = None,
    cat_filter: set[str] | None = None,
) -> dict[str, list[dict[str, Any]]]:
    """mitoco風パステル横バー＋カテゴリフィルタ対応のイベント収集。"""
    today = base_date or date.today()
    events_by_day: dict[str, list[dict[str, Any]]] = {}

    def _push(d_str: str, ev: dict[str, Any]) -> None:
        if not d_str:
            return
        if cat_filter is not None and ev.get("cat") not in cat_filter:
            return
        events_by_day.setdefault(d_str, []).append(ev)

    def _urgent_style(dl: int) -> tuple[str, str, str, str, str]:
        if dl <= 0:
            return "#e03131", "none", "#ffffff", "急 ", "緊急"
        if dl <= 3:
            return "#ffc9c9", "none", "#991b1b", "急 ", "緊急"
        return "#b2f2bb", "none", "#064e3b", "", "通常"

    for pid, prop in proposals.items():
        st_code = prop.get("status", "draft")
        cust = str(prop.get("customer_name", ""))
        p_staff = str(prop.get("staff", ""))
        if st_code == "submission_due":
            sd = prop.get("submission_due", {})
            if not sd.get("done") and sd.get("date"):
                if staff_filter != "全員" and p_staff != staff_filter:
                    continue
                dl = (date.fromisoformat(sd["date"]) - today).days
                bg = "#e03131" if dl <= 0 else ("#ffe066" if dl <= 3 else "#fff3bf")
                tx = "#ffffff" if dl <= 0 else "#7c2d12"
                _push(
                    sd["date"],
                    {
                        "kind": "submission",
                        "cat": "提出締切",
                        "pid": pid,
                        "ms_id": "",
                        "bg": bg,
                        "bd": "none",
                        "tx": tx,
                        "label": f"★ {cust[:8]} {str(sd.get('note', '提出'))[:10]}",
                        "tooltip": f"★ 提出締切｜{cust}『{prop.get('title', '')}』：{sd.get('note', '')}（担当:{p_staff}）",
                    },
                )
        elif st_code == "in_progress":
            sched = prop.get("schedule", {})
            fin_d = str(sched.get("final_delivery_date", ""))
            if fin_d and (staff_filter == "全員" or p_staff == staff_filter):
                _push(
                    fin_d,
                    {
                        "kind": "delivery",
                        "cat": "完成予定",
                        "pid": pid,
                        "ms_id": "",
                        "bg": "#0b7285",
                        "bd": "none",
                        "tx": "#ffffff",
                        "label": f"完成 {cust[:10]}",
                        "tooltip": f"🏁 完成予定日｜{cust}『{prop.get('title', '')}』（{prop.get('target_sets', 0):,}個・主担当:{p_staff}）",
                    },
                )
            for ms in sched.get("milestones", []):
                if ms.get("done"):
                    continue
                asgn = str(ms.get("assignee") or p_staff or "未定")
                if staff_filter != "全員" and asgn != staff_filter and p_staff != staff_filter:
                    continue
                d_str = str(ms.get("due_date", ""))
                if not d_str:
                    continue
                dl = (date.fromisoformat(d_str) - today).days
                if ms.get("ball") == "client":
                    bg, bd, tx, ico, cat = "#a5d8ff", "none", "#0c4a6e", "待 ", "先方待ち"
                else:
                    bg, bd, tx, ico, cat = _urgent_style(dl)
                _push(
                    d_str,
                    {
                        "kind": "milestone",
                        "cat": cat,
                        "pid": pid,
                        "ms_id": ms.get("ms_id", ""),
                        "bg": bg,
                        "bd": bd,
                        "tx": tx,
                        "label": f"{ico}{str(ms.get('name', ''))[:12]}({asgn})",
                        "tooltip": f"{ms.get('name', '')}｜{cust}（担当:{asgn}／{'先方待ち' if ms.get('ball')=='client' else '自社'}）{(' メモ:' + str(ms.get('comment', ''))) if ms.get('comment') else ''}",
                    },
                )
    return events_by_day


@st.dialog("📅 日付から直接編集・予定追加", width="large")
def _day_schedule_dialog(target_date_iso: str) -> None:
    props = st.session_state["oem3_proposals"]
    target_d = date.fromisoformat(target_date_iso)
    dow_jp = ["月", "火", "水", "木", "金", "土", "日"][target_d.weekday()]
    st.markdown(f"### 📅 {target_d.year}年{target_d.month}月{target_d.day}日（{dow_jp}）の予定・直接編集")

    # 1) この日に紐づく既存予定（進行工程・完成予定日・提出締切）
    found_any = False
    for pid, prop in props.items():
        if prop.get("status") == "in_progress":
            sched = prop.get("schedule", {})
            if sched.get("final_delivery_date") == target_date_iso:
                found_any = True
                with st.container(border=True):
                    st.markdown(f"**🏁 完成予定日：{prop['customer_name']}｜{prop['title']}**（{prop['target_sets']:,}セット・主担当:{prop['staff']}）")
                    dc1, dc2 = st.columns([1.4, 2.6])
                    new_fd = dc1.date_input("完成予定日を変更", value=target_d, key=f"dlg_fd_{pid}_{target_date_iso}")
                    new_pm = dc2.text_input("案件メモ", value=str(sched.get("project_memo", "")), key=f"dlg_pm_{pid}_{target_date_iso}")
                    b_a, b_b = st.columns(2)
                    if b_a.button("💾 完成日・メモを保存", key=f"dlg_save_fd_{pid}", type="primary", use_container_width=True):
                        sched["final_delivery_date"] = new_fd.isoformat()
                        sched["project_memo"] = new_pm
                        st.toast("完成予定日・メモを更新しました！")
                        st.rerun()
                    if b_b.button("📋 この案件の全工程を開く →", key=f"dlg_go_p_{pid}", use_container_width=True):
                        st.session_state["oem3_sched_pid"] = pid
                        st.session_state["_oem3_pending_sv"] = "projects"
                        st.rerun()

            ms_list_day = [(idx_m, ms) for idx_m, ms in enumerate(sched.get("milestones", [])) if ms.get("due_date") == target_date_iso]
            focus_ms = str(st.session_state.get("_oem3_focus_ms_id", ""))
            ms_list_day.sort(key=lambda pair: (0 if pair[1].get("ms_id") == focus_ms and focus_ms else 1, pair[0]))
            for idx_m, ms in ms_list_day:
                found_any = True
                is_focused = bool(focus_ms and ms.get("ms_id") == focus_ms)
                with st.container(border=True):
                    focus_tag = " 👉 `クリックした予定`" if is_focused else ""
                    st.markdown(f"**🚀 {prop['customer_name']}｜{prop['title']}**{focus_tag}")
                    ec1, ec2, ec3, ec4 = st.columns([2.2, 1.1, 1.0, 1.0])
                    nm_v = ec1.text_input("やること・必要事項", value=str(ms.get("name", "")), key=f"dm_n_{pid}_{idx_m}")
                    dt_v = ec2.date_input("期限日", value=target_d, key=f"dm_d_{pid}_{idx_m}")
                    cur_asgn = str(ms.get("assignee") or prop.get("staff") or "未定")
                    as_v = ec3.selectbox("担当者", ASSIGNEE_OPTIONS, index=ASSIGNEE_OPTIONS.index(cur_asgn) if cur_asgn in ASSIGNEE_OPTIONS else 0, key=f"dm_a_{pid}_{idx_m}")
                    bl_v = ec4.selectbox("ボール", ["自社", "先方待ち"], index=1 if ms.get("ball") == "client" else 0, key=f"dm_b_{pid}_{idx_m}")
                    cm_c1, cm_c2 = st.columns([3.5, 1.0], vertical_alignment="center")
                    cm_v = cm_c1.text_input("コメント・メモ", value=str(ms.get("comment", "")), key=f"dm_c_{pid}_{idx_m}")
                    dn_v = cm_c2.checkbox("完了 ✅", value=bool(ms.get("done", False)), key=f"dm_dn_{pid}_{idx_m}")
                    bt1, bt2, bt3 = st.columns([1.4, 1.2, 1.2])
                    if bt1.button("💾 この予定を保存", key=f"dm_sv_{pid}_{idx_m}", type="primary", use_container_width=True):
                        ms["name"] = nm_v.strip() or ms["name"]
                        ms["due_date"] = dt_v.isoformat()
                        ms["assignee"] = as_v
                        ms["ball"] = "client" if bl_v == "先方待ち" else "self"
                        ms["comment"] = cm_v
                        ms["done"] = dn_v
                        sched["milestones"].sort(key=lambda x: x["due_date"])
                        st.toast("予定を更新しました！")
                        st.rerun()
                    if bt2.button("🗑️ この予定を削除", key=f"dm_rm_{pid}_{idx_m}", use_container_width=True):
                        sched["milestones"].pop(idx_m)
                        st.toast("予定を削除しました")
                        st.rerun()
                    if bl_v == "先方待ち":
                        with bt3.popover("📩 催促メール", use_container_width=True):
                            st.code(build_client_nudge_email(prop["customer_name"], prop["title"], nm_v, dt_v.isoformat(), prop["staff"]), language="text")

        elif prop.get("status") == "submission_due":
            sd = prop.get("submission_due", {})
            if sd.get("date") == target_date_iso and not sd.get("done"):
                found_any = True
                with st.container(border=True):
                    st.markdown(f"**⭐ 提出締切：{prop['customer_name']}｜{prop['title']}**（担当:{prop['staff']}）")
                    sc1, sc2 = st.columns([1.4, 2.6])
                    new_sd = sc1.date_input("提出日を変更", value=target_d, key=f"dlg_sd_{pid}")
                    new_sn = sc2.text_input("提出物メモ", value=str(sd.get("note", "")), key=f"dlg_sn_{pid}")
                    sb1, sb2 = st.columns(2)
                    if sb1.button("💾 提出日・メモを保存", key=f"dlg_sv_sd_{pid}", type="primary", use_container_width=True):
                        sd["date"] = new_sd.isoformat()
                        sd["note"] = new_sn
                        st.toast("提出締切を更新しました！")
                        st.rerun()
                    if sb2.button("✅ 提出済にする", key=f"dlg_dn_sd_{pid}", use_container_width=True):
                        sd["done"] = True
                        st.toast("提出済にしました！")
                        st.rerun()

    if not found_any:
        st.info("この日に登録されている予定はまだありません。下からすぐ追加できます！")

    # 2) この日付に新しい予定・締切を直接追加
    st.divider()
    st.markdown(f"#### ➕ {target_d.month}/{target_d.day} に新しい予定・締切を追加")
    in_prog_ids = [pid for pid, p in props.items() if p.get("status") == "in_progress"]
    all_ids = in_prog_ids or list(props.keys())
    ad1, ad2 = st.columns([2.0, 2.0])
    pick_pid = ad1.selectbox("対象案件", all_ids, format_func=lambda pid: f"{props[pid]['customer_name']}｜{props[pid]['title']}", key=f"add_pid_{target_date_iso}")
    new_nm = ad2.text_input("やること・いつまでに何が必要", placeholder="例：抗菌試験成績書を送付／ロゴデータ受領", key=f"add_nm_{target_date_iso}")
    ad3, ad4, ad5 = st.columns([1.2, 1.2, 2.6])
    new_asgn = ad3.selectbox("担当者", ASSIGNEE_OPTIONS, key=f"add_as_{target_date_iso}")
    new_ball = ad4.selectbox("ボール", ["自社", "先方待ち"], key=f"add_bl_{target_date_iso}")
    new_cm = ad5.text_input("コメント・メモ（任意）", placeholder="補足や注意点など", key=f"add_cm_{target_date_iso}")
    if st.button(f"➕ {target_d.month}/{target_d.day} のカレンダーへ追加", type="primary", use_container_width=True):
        if new_nm.strip():
            t_prop = props[pick_pid]
            if t_prop["status"] != "in_progress":
                t_prop["status"] = "in_progress"
            t_prop["schedule"].setdefault("milestones", []).append({
                "ms_id": f"MS-D{len(t_prop['schedule']['milestones'])+1}",
                "name": new_nm.strip(),
                "due_date": target_date_iso,
                "assignee": new_asgn,
                "ball": "client" if new_ball == "先方待ち" else "self",
                "comment": new_cm.strip(),
                "done": False,
                "custom": True,
            })
            t_prop["schedule"]["milestones"].sort(key=lambda x: x["due_date"])
            st.toast(f"{target_d.month}/{target_d.day} に『{new_nm.strip()}』を追加しました！")
            st.rerun()


def render_monthly_schedule_calendar_html(
    proposals: dict[str, dict[str, Any]],
    year: int,
    month: int,
    staff_filter: str = "全員",
    base_date: date | None = None,
) -> str:
    """テスト・HTMLプレビュー用の月間カレンダーHTML生成（3色＋無彩色・1行省略）。"""
    today = base_date or date.today()
    events_by_day = _collect_calendar_events_by_day(proposals, staff_filter=staff_filter, base_date=today)
    cal = calendar.Calendar(firstweekday=0)
    weeks = cal.monthdatescalendar(year, month)
    dow_heads = ["月", "火", "水", "木", "金", "土", "日"]
    th_html = "".join(f"<th style='padding:8px;font-size:13px;font-weight:800;text-align:center;background:#f8fafc;'>{d}</th>" for d in dow_heads)
    tr_list = []
    for wk in weeks:
        tds = []
        for d in wk:
            evs_html = "".join(
                f"<div title='{html.escape(e['tooltip'])}' style='background:{e['bg']};border-left:{e['bd']};color:{e['tx']};padding:3px 6px;margin-top:3px;font-size:12px;font-weight:700;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;'>{html.escape(e['label'])}</div>"
                for e in events_by_day.get(d.isoformat(), [])[:3]
            )
            tds.append(f"<td style='vertical-align:top;padding:6px;border:1px solid #e2e8f0;'><strong>{d.day}</strong>{evs_html}</td>")
        tr_list.append("<tr>" + "".join(tds) + "</tr>")
    return f"<table style='width:100%;border-collapse:collapse;table-layout:fixed;'><thead><tr>{th_html}</tr></thead><tbody>{''.join(tr_list)}</tbody></table>"


def _calc_prop_real_lt(prop: dict[str, Any], pmap: dict[str, dict[str, Any]], evs: list[dict[str, Any]]) -> tuple[int, int]:
    """案件の実BOM構成から最長部材LTと工賃LTを計算する（ハードコード14日バグの解消）。"""
    ak = prop.get("active_plan_key", "B")
    pl = prop.get("plans", {}).get(ak) or next(iter(prop.get("plans", {}).values()), None)
    if not pl or not pl.get("lines"):
        return 14, 7
    c = calc_bom_plan(
        pl["lines"],
        int(prop.get("target_sets", 1000)),
        float(pl.get("sell_price", 1500)),
        pl.get("setup_sell_price"),
        str(prop.get("fixed_fee_mode", "separate")),
        prop.get("delivery", {}),
        pmap,
        evs,
    )
    return max(1, int(c.get("max_material_lt_days", 14))), max(1, int(c.get("labor_lt_days", 7)))


def _render_schedule_workspace() -> None:
    mb = st.session_state["oem3_master"]
    pmap = _parts_index(mb)
    evs = st.session_state["oem3_evidences"]
    props = st.session_state["oem3_proposals"]
    board = build_schedule_board(props)

    # プログラム側からのビュー切替予約をウィジェット描画前に安全反映
    if st.session_state.get("_oem3_pending_sv"):
        _next_sv = st.session_state.pop("_oem3_pending_sv")
        st.session_state["oem3_sched_view"] = _next_sv
        st.session_state["oem3_sv_seg"] = _next_sv

    # 日付クリック直接編集ダイアログ（1回消費型）
    if st.session_state.get("_oem3_open_day_iso"):
        _d_iso = st.session_state.pop("_oem3_open_day_iso")
        _day_schedule_dialog(_d_iso)

    # スリム1行KPIバー（5週カレンダーが1280×768画面へスクロール無しで綺麗に収まる高さ34px）
    wait_cnt = sum(1 for x in board["in_progress"] if x["ball"] == "client")
    st.markdown(
        f"""
        <div style="display:flex;align-items:center;gap:14px;flex-wrap:wrap;background:#ffffff;border:1px solid #e2e8f0;border-radius:10px;padding:7px 14px;margin:2px 0 8px 0;font-size:12.5px;">
          <span>⭐ 提出締切 <strong style="color:#dc2626;">{len(board['submission_active'])}件</strong></span>
          <span style="color:#cbd5e1;">|</span>
          <span>🚀 進行中タスク <strong style="color:#0f172a;">{len(board['in_progress'])}件</strong></span>
          <span style="color:#cbd5e1;">|</span>
          <span>📩 先方待ち <strong style="color:#2563eb;">{wait_cnt}件</strong></span>
          <span style="color:#cbd5e1;">|</span>
          <span style="color:#64748b;">💤 7日超過退避 {len(board['submission_zombie'])}件</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tb1, tb2, tb3 = st.columns([2.8, 1.3, 1.3], vertical_alignment="center")
    cur_sv = st.session_state.get("oem3_sched_view", "calendar")
    sv_sel = tb1.segmented_control(
        "表示切替",
        ["calendar", "projects", "submissions"],
        default=cur_sv,
        format_func=lambda v: {
            "calendar": "📅 カレンダー表示",
            "projects": f"📋 案件別編集・メモ({sum(1 for p in props.values() if p['status']=='in_progress')})",
            "submissions": f"⭐ 提出締切商談({len(board['submission_active'])})",
        }[v],
        label_visibility="collapsed",
        key="oem3_sv_seg",
    )
    if sv_sel and sv_sel != cur_sv:
        st.session_state["oem3_sched_view"] = sv_sel
        st.rerun()

    staff_f = tb2.selectbox("担当者で絞込", ["全員"] + ASSIGNEE_OPTIONS[:-1], label_visibility="collapsed", key="oem3_sched_staff_f")
    with tb3.popover("📋 朝チャット用リマインド", use_container_width=True):
        st.code(build_morning_chat_reminder(board), language="text")

    # =====================================================================
    # ビュー①：左76%「📅 components.v2 mitoco風シームレスカレンダー」 × 右24%「🔥 今すぐ対応 ＋ 🏁 完成予定 ＋ ON/OFFフィルタ」
    # =====================================================================
    if st.session_state["oem3_sched_view"] == "calendar":
        cy = int(st.session_state["oem3_cal_year"])
        cm = int(st.session_state["oem3_cal_month"])
        today = date.today()
        active_cats = set(st.session_state.get("oem3_cal_cats", CAL_CAT_OPTIONS))
        events_by_day = _collect_calendar_events_by_day(props, staff_filter=staff_f, base_date=today, cat_filter=active_cats)

        col_cal, col_right = st.columns([7.6, 2.4], gap="medium")

        with col_cal:
            # スマホ幅(<=768px)時にこのカラムだけ非表示にするマーカー
            st.markdown('<span class="oem-cal-grid"></span>', unsafe_allow_html=True)

            # 画像と同じスッキリ上部カレンダーバー
            n1, n2, n3, n4, n5, n6 = st.columns([2.8, 0.52, 0.52, 0.72, 1.15, 1.35], vertical_alignment="center")
            n1.markdown(
                f"<div style='display:flex;align-items:center;gap:10px;'>"
                f"<span style='display:inline-flex;align-items:center;justify-content:center;width:30px;height:30px;border-radius:8px;background:#8b5cf6;color:#fff;font-size:15px;'>📅</span>"
                f"<div><div style='font-size:11px;color:#64748b;line-height:1;'>スケジュールカレンダー</div>"
                f"<div style='font-size:19px;font-weight:900;color:#0f172a;line-height:1.2;'>{cm}月 {cy}</div></div></div>",
                unsafe_allow_html=True,
            )
            if n2.button("‹", use_container_width=True, help="前月"):
                d_prev = date(cy, cm, 1) - timedelta(days=1)
                st.session_state["oem3_cal_year"], st.session_state["oem3_cal_month"] = d_prev.year, d_prev.month
                st.rerun()
            if n3.button("›", use_container_width=True, help="翌月"):
                d_next = date(cy, cm, 28) + timedelta(days=5)
                st.session_state["oem3_cal_year"], st.session_state["oem3_cal_month"] = d_next.year, d_next.month
                st.rerun()
            if n4.button("今日", use_container_width=True):
                st.session_state["oem3_cal_year"], st.session_state["oem3_cal_month"] = today.year, today.month
                st.rerun()
            with n5.popover("＋ 新規予定", use_container_width=True):
                pick_d_top = st.date_input("追加する日付", value=today, key="cal_top_add_d")
                if st.button("この日の予定を追加", type="primary", use_container_width=True):
                    st.session_state["_oem3_focus_ms_id"] = ""
                    st.session_state["_oem3_open_day_iso"] = pick_d_top.isoformat()
                    st.rerun()
            if n6.button("📋 案件別編集 →", type="primary", use_container_width=True):
                st.session_state["_oem3_pending_sv"] = "projects"
                st.rerun()

            # st.components.v2.component による100%純粋HTML/CSSシームレスカレンダー（隙間0px・日付左上・バー直接クリック対応！）
            cal = calendar.Calendar(firstweekday=6)  # 日曜始まり（日〜土）
            weeks_payload = []
            for w_idx, wk in enumerate(cal.monthdatescalendar(cy, cm)):
                row_cells = []
                for idx, d in enumerate(wk):
                    d_iso = d.isoformat()
                    day_label = f"{d.month}月 {d.day}" if (d.day == 1 or (w_idx == 0 and idx == 0)) else f"{d.day}"
                    row_cells.append({
                        "iso": d_iso,
                        "day_label": day_label,
                        "in_m": (d.month == cm),
                        "is_today": (d == today),
                        "events": events_by_day.get(d_iso, []),
                    })
                weeks_payload.append(row_cells)

            if _mtc_calendar_v2 is not None:
                cal_res = _mtc_calendar_v2(
                    data={"weeks": weeks_payload},
                    key="mtc_cal_main",
                    on_picked_change=lambda: None,
                )
                picked = getattr(cal_res, "picked", None) or (cal_res.get("picked") if isinstance(cal_res, dict) else None)
                if picked and picked.get("date") and picked.get("ts") != st.session_state.get("_oem3_last_cal_ts"):
                    st.session_state["_oem3_last_cal_ts"] = picked["ts"]
                    st.session_state["_oem3_open_day_iso"] = picked["date"]
                    st.session_state["_oem3_focus_ms_id"] = picked.get("ms_id", "")
                    st.rerun()
            else:
                st.markdown(render_monthly_schedule_calendar_html(props, cy, cm, staff_filter=staff_f, base_date=today), unsafe_allow_html=True)

        with col_right:
            rh1, rh2 = st.columns([2.2, 1.4], vertical_alignment="center")
            rh1.markdown("#### 🔥 今すぐ対応")
            with rh2.popover("➕ 予定追加", use_container_width=True):
                pick_d = st.date_input("追加する日付", value=today, key="mob_add_d")
                if st.button("この日の編集画面を開く", type="primary", use_container_width=True):
                    st.session_state["_oem3_focus_ms_id"] = ""
                    st.session_state["_oem3_open_day_iso"] = pick_d.isoformat()
                    st.rerun()

            urgent_items: list[dict[str, Any]] = []
            for it in board["submission_active"]:
                if staff_f != "全員" and it["staff"] != staff_f:
                    continue
                if it["days_left"] <= 3:
                    urgent_items.append({
                        "date": it["due_date"], "dl": it["days_left"], "ico": "★",
                        "bd": "#e03131" if it["days_left"] <= 0 else "#f59e0b",
                        "title": f"{it['customer_name']}｜{it['note']}",
                        "sub": f"提出締切・担当:{it['staff']}", "comment": "", "pid": it["proposal_id"], "ms_id": "",
                    })
            for it in board["in_progress"]:
                prop_ref = props[it["proposal_id"]]
                ms_ref = next((m for m in prop_ref["schedule"]["milestones"] if m["ms_id"] == it["ms_id"]), {})
                asgn = ms_ref.get("assignee") or it["staff"]
                if staff_f != "全員" and asgn != staff_f and it["staff"] != staff_f:
                    continue
                if it["ball"] == "client" or it["days_left"] <= 3:
                    ico = "📩" if it["ball"] == "client" else "🔴"
                    bd = "#2563eb" if it["ball"] == "client" else "#e03131"
                    urgent_items.append({
                        "date": it["due_date"], "dl": it["days_left"], "ico": ico,
                        "bd": bd, "title": f"{it['ms_name']}",
                        "sub": f"{it['customer_name']}・{asgn}",
                        "comment": str(ms_ref.get("comment", "")), "pid": it["proposal_id"], "ms_id": it["ms_id"],
                    })
            urgent_items.sort(key=lambda x: x["dl"])

            if not urgent_items:
                st.caption("3日以内・先方待ちの緊急対応はありません")
            for idx_u, u in enumerate(urgent_items[:5]):
                with st.container(border=True):
                    uc1, uc2 = st.columns([4.2, 0.9], vertical_alignment="top")
                    dl_txt = f"あと{u['dl']}日" if u["dl"] >= 0 else f"{abs(u['dl'])}日超過"
                    cm_html = f"<div style='font-size:11.5px;color:#475569;margin-top:2px;'>📝 {html.escape(u['comment'][:24])}</div>" if u["comment"] else ""
                    uc1.markdown(
                        f"<div style='border-left:4px solid {u['bd']};padding-left:8px;line-height:1.35;'>"
                        f"<div style='font-size:12.5px;font-weight:800;color:#0f172a;'>{u['ico']} {u['date'][5:]}（{dl_txt}）</div>"
                        f"<div style='font-size:13.5px;font-weight:800;color:#1e293b;'>{html.escape(u['title'])}</div>"
                        f"<div style='font-size:11.5px;color:#64748b;'>{html.escape(u['sub'])}</div>{cm_html}</div>",
                        unsafe_allow_html=True,
                    )
                    if uc2.button("✏️", key=f"up_ed_{idx_u}_{u['date']}_{u['pid']}", type="tertiary", help="この日を編集"):
                        st.session_state["_oem3_focus_ms_id"] = u["ms_id"]
                        st.session_state["_oem3_open_day_iso"] = u["date"]
                        st.rerun()

            st.markdown("#### 🏁 直近の完成予定")
            fin_items = []
            for pid, prop_ref in props.items():
                if prop_ref.get("status") == "in_progress" and prop_ref.get("schedule", {}).get("final_delivery_date"):
                    if staff_f != "全員" and prop_ref.get("staff") != staff_f:
                        continue
                    fd_s = prop_ref["schedule"]["final_delivery_date"]
                    fin_items.append({
                        "date": fd_s, "dl": (date.fromisoformat(fd_s) - today).days,
                        "cust": prop_ref["customer_name"], "title": prop_ref["title"],
                        "sets": prop_ref["target_sets"], "staff": prop_ref["staff"], "pid": pid,
                    })
            fin_items.sort(key=lambda x: x["dl"])
            if not fin_items:
                st.caption("進行中の完成予定はありません。")
            for idx_f, fi in enumerate(fin_items[:3]):
                with st.container(border=True):
                    fc1, fc2 = st.columns([4.2, 0.9], vertical_alignment="top")
                    fc1.markdown(
                        f"<div style='border-left:4px solid #0b7285;padding-left:8px;line-height:1.35;'>"
                        f"<div style='font-size:12.5px;font-weight:800;color:#0b7285;'>🏁 {fi['date'][5:]}（あと{fi['dl']}日）</div>"
                        f"<div style='font-size:13.5px;font-weight:800;color:#0f172a;'>{html.escape(fi['cust'])}</div>"
                        f"<div style='font-size:11.5px;color:#475569;'>{html.escape(fi['title'][:16])}・{fi['sets']:,}個（{fi['staff']}）</div></div>",
                        unsafe_allow_html=True,
                    )
                    if fc2.button("✏️", key=f"fin_ed_{idx_f}_{fi['pid']}", type="tertiary", help="完成予定日を編集"):
                        st.session_state["_oem3_focus_ms_id"] = ""
                        st.session_state["_oem3_open_day_iso"] = fi["date"]
                        st.rerun()

            # 画像右下風：表示切替を兼ねるインタラクティブON/OFFフィルタ
            with st.container(border=True):
                st.markdown('<div class="pane-title">🎨 表示カレンダー（ON/OFF切替）</div>', unsafe_allow_html=True)
                cat_meta = [
                    ("完成予定", "#0b7285", "完成予定日（納品）"),
                    ("緊急", "#e03131", "緊急・期限超過"),
                    ("先方待ち", "#a5d8ff", "先方待ち（催促）"),
                    ("通常", "#b2f2bb", "通常工程（自社）"),
                    ("提出締切", "#ffe066", "提出締切（商談）"),
                ]
                new_cats = []
                for c_key, c_hex, c_lbl in cat_meta:
                    cc1, cc2 = st.columns([0.22, 1.78], vertical_alignment="center")
                    cc1.markdown(f"<span style='display:inline-block;width:12px;height:12px;border-radius:3px;background:{c_hex};'></span>", unsafe_allow_html=True)
                    if cc2.checkbox(c_lbl, value=(c_key in active_cats), key=f"cat_chk_{c_key}"):
                        new_cats.append(c_key)
                if set(new_cats) != active_cats:
                    st.session_state["oem3_cal_cats"] = new_cats
                    st.rerun()
        return

    # =====================================================================
    # ビュー②：📋 案件別スッキリ編集・メモ（全案件進捗ミニ一覧＋Dirty自動検知＋信号機廃止統合）
    # =====================================================================
    if st.session_state["oem3_sched_view"] == "projects":
        in_prog_list = [p for p in props.values() if p["status"] == "in_progress"]
        if not in_prog_list:
            st.info("現在、受注・進行中の案件はありません。見積画面または『提出締切商談』から案件を「🚀 受注昇格」してください。")
            return

        # 全進行案件 進捗ミニ一覧（朝会・巡回で複数案件を一望）
        today = date.today()
        mini_rows = []
        for p in in_prog_list:
            ms_all = p.get("schedule", {}).get("milestones", [])
            done_c = sum(1 for m in ms_all if m.get("done"))
            rem = [m for m in ms_all if not m.get("done")]
            rem.sort(key=lambda x: x.get("due_date", "9999-12-31"))
            next_block = "🟢 順調"
            if rem:
                m0 = rem[0]
                dl0 = (date.fromisoformat(m0["due_date"]) - today).days
                next_block = f"📩 先方待ち：{m0['name']}({m0['due_date'][5:]})" if m0.get("ball") == "client" else (f"🔴 {m0['name']}({m0['due_date'][5:]})" if dl0 <= 3 else f"{m0['name']}({m0['due_date'][5:]})")
            fd = p.get("schedule", {}).get("final_delivery_date", "")
            fd_txt = f"{fd}（あと{(date.fromisoformat(fd) - today).days}日）" if fd else "未定"
            mini_rows.append({"顧客・案件": f"{p['customer_name']}｜{p['title']}", "主担当": p.get("staff", ""), "🏁 完成予定": fd_txt, "進捗": f"{done_c}/{len(ms_all)}", "次の詰まり・予定": next_block})
        st.dataframe(pd.DataFrame(mini_rows), hide_index=True, use_container_width=True)

        sel_spid = st.session_state.get("oem3_sched_pid")
        in_prog_ids = [p["proposal_id"] for p in in_prog_list]
        if sel_spid not in in_prog_ids:
            sel_spid = in_prog_ids[0]
            st.session_state["oem3_sched_pid"] = sel_spid

        picked_spid = st.pills(
            "編集する進行案件を選択",
            in_prog_ids,
            default=sel_spid,
            format_func=lambda pid: f"🚀 {props[pid]['customer_name']}｜{props[pid]['title']}",
            label_visibility="collapsed",
        )
        if picked_spid and picked_spid != sel_spid:
            st.session_state["oem3_sched_pid"] = picked_spid
            st.rerun()

        prop = props[sel_spid]
        sched = prop["schedule"]
        real_mat_lt, real_lab_lt = _calc_prop_real_lt(prop, pmap, evs)

        # 上段：案件サマリー（主担当・完成予定日・実LT逆算ボタン下揃え）＋ 案件メモ
        with st.container(border=True):
            p1, p2, p3, p4 = st.columns([2.2, 1.1, 1.3, 1.3], vertical_alignment="bottom")
            p1.markdown(f"<div style='font-size:17px;font-weight:900;color:#0f172a;'>🚀 {html.escape(prop['customer_name'])}｜{html.escape(prop['title'])}</div><div style='font-size:12px;color:#64748b;'>案件ID：`{sel_spid}` ／ {prop['target_sets']:,}セット ／ 実計算LT：{real_mat_lt}日</div>", unsafe_allow_html=True)
            cur_stf = prop.get("staff", "水原")
            prop["staff"] = p2.selectbox("主担当", ASSIGNEE_OPTIONS[:-1], index=ASSIGNEE_OPTIONS[:-1].index(cur_stf) if cur_stf in ASSIGNEE_OPTIONS[:-1] else 0, key=f"sp_stf_{sel_spid}")
            cur_fin = date.fromisoformat(sched["final_delivery_date"]) if sched.get("final_delivery_date") else (date.today() + timedelta(days=28))
            new_fin = p3.date_input("🏁 完成予定日（納品日）", value=cur_fin, key=f"sp_fin_{sel_spid}")
            sched["final_delivery_date"] = new_fin.isoformat()
            if p4.button(f"🔄 完成日から再逆算(LT{real_mat_lt}日)", use_container_width=True, help="案件の実際の最長部材LTを使って未完了の標準工程を再逆算します"):
                recalc_s = calc_reverse_schedule(new_fin, real_mat_lt, real_lab_lt)
                done_custom = [m for m in sched.get("milestones", []) if m.get("done") or m.get("custom")]
                existing_ids = {m["ms_id"] for m in done_custom}
                sched["milestones"] = done_custom + [m for m in recalc_s["milestones"] if m["ms_id"] not in existing_ids]
                sched["milestones"].sort(key=lambda x: x["due_date"])
                st.toast(f"実LT（{real_mat_lt}日）で完成予定日から再逆算しました！")
                st.rerun()

            sched["project_memo"] = st.text_area(
                "📝 案件コメント・申し送りメモ（社内共有）",
                value=str(sched.get("project_memo", "")),
                height=70,
                placeholder="例：箱の色見本は1/8必着。抗菌試験書（黒塗り済）を納品前にメール送付すること。",
                key=f"sp_memo_{sel_spid}",
            )

        # 中段：1枚の超スッキリ工程編集テーブル（Dirty自動検知＋右上保存ボタン・3色信号機はここへ1本化！）
        with st.container(border=True):
            ms_rows = []
            for m in sched.get("milestones", []):
                ms_rows.append({
                    "完": bool(m.get("done", False)),
                    "期限日": date.fromisoformat(m["due_date"]) if m.get("due_date") else date.today(),
                    "必要事項・工程": str(m.get("name", "")),
                    "担当者": str(m.get("assignee") or prop.get("staff") or "未定"),
                    "ボール": "先方待ち" if m.get("ball") == "client" else "自社",
                    "コメント・メモ": str(m.get("comment", "")),
                    "_ms_id": m.get("ms_id", ""),
                    "_custom": bool(m.get("custom", False)),
                })
            orig_df = pd.DataFrame(ms_rows)
            hdr_slot = st.empty()

            ed_ms = st.data_editor(
                orig_df,
                hide_index=True,
                use_container_width=True,
                num_rows="dynamic",
                column_order=["完", "期限日", "必要事項・工程", "担当者", "ボール", "コメント・メモ"],
                column_config={
                    "完": st.column_config.CheckboxColumn("完", width="small"),
                    "期限日": st.column_config.DateColumn("期限日", format="YYYY-MM-DD", width="small"),
                    "必要事項・工程": st.column_config.TextColumn("必要事項・工程（長納期部材の手配確認もここで一括管理）", width="large"),
                    "担当者": st.column_config.SelectboxColumn("担当者", options=ASSIGNEE_OPTIONS, width="small"),
                    "ボール": st.column_config.SelectboxColumn("ボール", options=["自社", "先方待ち"], width="small"),
                    "コメント・メモ": st.column_config.TextColumn("コメント・メモ", width="large"),
                },
                key=f"ms_table_{sel_spid}",
            )

            # Dirty（未保存差分）自動判定
            cmp_cols = ["完", "期限日", "必要事項・工程", "担当者", "ボール", "コメント・メモ"]
            is_dirty = len(ed_ms) != len(orig_df) or any(
                str(ed_ms[c].tolist()) != str(orig_df[c].tolist()) for c in cmp_cols
            )
            client_waiting = [m for m in sched.get("milestones", []) if m.get("ball") == "client" and not m.get("done")]

            with hdr_slot.container():
                th1, th2, th3 = st.columns([2.8, 1.3, 1.3], vertical_alignment="center")
                dirty_html = ' <span style="background:#fef3c7;color:#92400e;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:800;">⚠️ 未保存の変更あり</span>' if is_dirty else ' <span style="color:#065f46;font-size:11px;font-weight:700;">✅ 保存済</span>'
                th1.markdown(f'<div class="pane-title">📋 工程・手配・いつまでに何が必要{dirty_html}</div>', unsafe_allow_html=True)
                if th2.button("💾 変更を保存" if is_dirty else "✅ 保存済", type="primary" if is_dirty else "secondary", disabled=not is_dirty, use_container_width=True, key=f"save_ms_{sel_spid}"):
                    rebuilt = []
                    for idx_r, rr in ed_ms.iterrows():
                        nm = str(rr.get("必要事項・工程") or "").strip()
                        if not nm:
                            continue
                        d_val = rr.get("期限日")
                        d_iso = d_val.strftime("%Y-%m-%d") if hasattr(d_val, "strftime") else str(d_val or date.today().isoformat())[:10]
                        rebuilt.append({
                            "ms_id": str(rr.get("_ms_id") or f"MS-C{idx_r+1}"),
                            "name": nm,
                            "due_date": d_iso,
                            "assignee": str(rr.get("担当者") or prop.get("staff") or "未定"),
                            "ball": "client" if rr.get("ボール") == "先方待ち" else "self",
                            "comment": str(rr.get("コメント・メモ") or ""),
                            "done": bool(rr.get("完", False)),
                            "custom": bool(rr.get("_custom", True)),
                        })
                    rebuilt.sort(key=lambda x: x["due_date"])
                    sched["milestones"] = rebuilt
                    st.toast("工程・担当者・コメントを保存しました（カレンダーへ即反映）！")
                    st.rerun()
                if client_waiting:
                    with th3.popover(f"📩 催促メール({len(client_waiting)})", use_container_width=True):
                        pick_m = st.selectbox("催促する項目", client_waiting, format_func=lambda m: f"{m['due_date']}｜{m['name']}")
                        st.code(build_client_nudge_email(prop["customer_name"], prop["title"], pick_m["name"], pick_m["due_date"], prop["staff"]), language="text")
        return

    # =====================================================================
    # ビュー③：⭐ 提出締切あり商談（＋7日超過自動退避）
    # =====================================================================
    st.markdown(f"#### ⭐ 提出締切あり商談（{len(board['submission_active'])}件）")
    for item in board["submission_active"]:
        pid = item["proposal_id"]
        color = "#dc2626" if item["days_left"] <= 3 else "#64748b"
        with st.container(border=True):
            sc1, sc2 = st.columns([3.8, 2.2], vertical_alignment="center")
            sc1.markdown(
                f"<div style='border-left:5px solid {color}; padding-left:10px;'>"
                f"<strong>{item['due_date']}（あと{item['days_left']}日）</strong>｜{html.escape(item['customer_name'])}『{html.escape(item['title'])}』<br/>"
                f"<span style='color:#475569;font-size:13px;'>提出物：{html.escape(item['note'])}（担当:{html.escape(item['staff'])}）</span></div>",
                unsafe_allow_html=True,
            )
            b1, b2, b3 = sc2.columns(3)
            if b1.button("✅ 提出済", key=f"subdone_{pid}", use_container_width=True):
                props[pid]["submission_due"]["done"] = True
                st.rerun()
            if b2.button("🚀 受注昇格", key=f"subwin_{pid}", type="primary", use_container_width=True):
                r_lt, l_lt = _calc_prop_real_lt(props[pid], pmap, evs)
                sched_n = calc_reverse_schedule(date.today() + timedelta(days=30), r_lt, l_lt)
                merge_proposal_patch(props, pid, {"status": "in_progress", "schedule": {"final_delivery_date": sched_n["final_delivery_date"], "project_memo": "", "milestones": sched_n["milestones"], "part_procurement": []}}, lane="schedule")
                st.session_state["oem3_sched_pid"] = pid
                st.session_state["_oem3_pending_sv"] = "projects"
                st.rerun()
            if b3.button("📦 見送り", key=f"sublost_{pid}", use_container_width=True):
                st.session_state["oem3_lost_dialog_pid"] = pid
                st.rerun()

    if board["submission_zombie"]:
        with st.expander(f"💤 要結果確認：提出日から7日以上超過して自動退避中（{len(board['submission_zombie'])}件）"):
            for z in board["submission_zombie"]:
                zc1, zc2 = st.columns([4.0, 1.4], vertical_alignment="center")
                zc1.markdown(f"- **{z['due_date']}**｜{z['customer_name']}『{z['title']}』：{z['note']}")
                if zc2.button("📦 見送り記録で整理", key=f"zlost_{z['proposal_id']}", use_container_width=True):
                    st.session_state["oem3_lost_dialog_pid"] = z["proposal_id"]
                    st.rerun()


def _render_master_workspace() -> None:
    mb = st.session_state["oem3_master"]
    t1, t2, t3 = st.tabs(["🔩 部材単価マスタ（ライブ連動）", "🏅 試験DB（原本／黒塗り分離）", "🩺 6本JSONヘルスチェック"])
    with t1:
        st.info("💡 ここで部材単価を変更すると、『過去案』タブの「最新単価再計算（±¥〇〇）」と見積画面が即連動します。")
        rows = []
        active_parts = [p for p in mb["parts"] if p["status"] == "active"]
        for p in active_parts:
            bt = p["tier_prices"][1] if len(p["tier_prices"]) > 1 else p["tier_prices"][0]
            rows.append({"part_id": p["part_id"], "部材名": p["name"], "ロール": p["tier_role"], "主力単価¥": float(bt["unit_cost"]), "LT日": int(p["lead_time_days"]), "固定費¥": int(p["setup_cost"]), "MOQ": int(p["moq"]), "特注": bool(p["is_dedicated"])})
        ed_m = st.data_editor(pd.DataFrame(rows), hide_index=True, use_container_width=True, disabled=["part_id", "部材名", "ロール", "特注"])
        for _, rr in ed_m.iterrows():
            target_p = next(p for p in active_parts if p["part_id"] == rr["part_id"])
            bt = target_p["tier_prices"][1] if len(target_p["tier_prices"]) > 1 else target_p["tier_prices"][0]
            bt["unit_cost"] = float(rr["主力単価¥"])
            target_p["lead_time_days"] = int(rr["LT日"])
            target_p["setup_cost"] = int(rr["固定費¥"])
            target_p["moq"] = int(rr["MOQ"])
    with t2:
        for ev in st.session_state["oem3_evidences"]:
            with st.container(border=True):
                c1, c2 = st.columns([3, 2])
                c1.markdown(f"**{ev['title']}** (`{ev['evidence_id']}`) — 範囲:`{ev['evidence_scope']}` / 開示:**`{ev['disclosure_level']}`**")
                ev["file_ref_masked"] = c2.text_input("黒塗り済・社外提出用ファイル参照", value=str(ev.get("file_ref_masked", "")), key=f"evmask_{ev['evidence_id']}")
    with t3:
        st.dataframe(
            pd.DataFrame([
                {"区分": "企画カタログ", "ファイル名": "proposal_ai_catalog.json", "状態": "🟢 接続OK・書込可", "更新方式": "既存file_id上書き専用"},
                {"区分": "企画カタログ", "ファイル名": "rep_catalogs.json", "状態": "🟢 接続OK・書込可", "更新方式": "営業キー部分マージ"},
                {"区分": "企画カタログ", "ファイル名": "catalog_sent_history.json", "状態": "🟢 接続OK・書込可", "更新方式": "追記マージ"},
                {"区分": "OEMパズル", "ファイル名": "oem_parts_and_recipes.json", "状態": "🟢 接続OK・書込可", "更新方式": "セクション別部分マージ"},
                {"区分": "OEMパズル", "ファイル名": "oem_spec_evidence.json", "状態": "🟢 接続OK・書込可", "更新方式": "原本/黒塗り分離管理"},
                {"区分": "OEMパズル", "ファイル名": "oem_proposals.json", "状態": "🟢 接続OK・書込可", "更新方式": "quote_rev/schedule_rev 2系統"},
            ]),
            hide_index=True,
            use_container_width=True,
        )


def main() -> None:
    st.set_page_config(page_title="OEMパズル v3（PCフルワイド・社内編集＆進行管理）", page_icon="🧩", layout="wide")
    _init_state()

    # ?mode=client URL直通：お客様同席・物理ロックモード（URLから外せば通常モードへ自動復帰）
    if str(st.query_params.get("mode", "")).lower() == "client":
        st.session_state["oem3_is_internal"] = False
        st.session_state["oem3_client_locked"] = True
        if st.session_state.get("oem3_workspace") not in ("set", "parts"):
            st.session_state["oem3_workspace"] = "set"
        elif not st.session_state.get("_oem3_client_url_applied"):
            st.session_state["oem3_workspace"] = "set"
            st.session_state["_oem3_client_url_applied"] = True
    elif st.session_state.get("oem3_client_locked"):
        st.session_state["oem3_client_locked"] = False
        st.session_state["oem3_is_internal"] = True
        st.session_state["_oem3_client_url_applied"] = False

    if st.session_state.get("_oem3_pending_ws"):
        _next_ws = st.session_state.pop("_oem3_pending_ws")
        st.session_state["oem3_workspace"] = _next_ws
        st.session_state["oem3_ws_seg"] = _next_ws if _next_ws in ("parts", "set", "history", "schedule") else None

    ws = st.session_state["oem3_workspace"]
    is_internal = bool(st.session_state["oem3_is_internal"])
    top_line_color = "#0f766e" if (not is_internal and ws in ("set", "parts")) else ("#6d28d9" if ws == "master" else "#1e293b")

    st.markdown(
        f"""
        <style>
            .stApp {{ background-color: #f8fafc; }}
            header[data-testid="stHeader"] {{ background: rgba(248, 250, 252, 0.85) !important; height: 2.6rem !important; }}
            .block-container, [data-testid="stMainBlockContainer"] {{
                max-width: 100% !important;
                width: 100% !important;
                background-color: #f8fafc;
                padding-top: 3.1rem !important;
                padding-left: 1.5rem !important;
                padding-right: 1.5rem !important;
                padding-bottom: 2.0rem !important;
            }}
            .top-accent-line {{ height: 4px; background: {top_line_color}; border-radius: 999px; margin: 0 0 10px 0; }}
            .saas-card {{ background: #ffffff; border: 1px solid #e2e8f0; border-radius: 12px; box-shadow: 0 1px 2px rgba(15,23,42,.04); }}
            .kpi-strip {{
                display: grid;
                grid-template-columns: repeat(4, minmax(0, 1fr));
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 12px;
                box-shadow: 0 1px 3px rgba(15,23,42,.04);
                margin: 4px 0 12px 0;
                overflow: hidden;
            }}
            .kpi-cell {{ padding: 11px 15px; border-right: 1px solid #e2e8f0; font-variant-numeric: tabular-nums; }}
            .kpi-cell:last-child {{ border-right: none; }}
            .kpi-lbl {{ font-size: 11px; font-weight: 700; color: #64748b; }}
            .kpi-val {{ font-size: 21px; font-weight: 800; color: #0f172a; line-height: 1.25; margin-top: 2px; }}
            .kpi-sub {{ font-size: 11px; color: #64748b; margin-top: 3px; }}
            @media (max-width: 900px) {{
                .kpi-strip {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
                .kpi-cell {{ border-bottom: 1px solid #e2e8f0; }}
            }}
            @media (max-width: 768px) {{
                .block-container, [data-testid="stMainBlockContainer"] {{
                    padding-left: 0.7rem !important;
                    padding-right: 0.7rem !important;
                }}
                .set-vis-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }}
                .set-gal-grid {{ grid-template-columns: 1fr !important; }}
                .svc-thumb {{ height: 118px !important; }}
                .svc-gal-photo {{ height: 92px !important; }}
                input, select, textarea {{ font-size: 16px !important; }}
            }}
            .pane-title {{ font-size: 13px; font-weight: 800; color: #0f172a; margin-bottom: 6px; }}
            input, select, textarea {{ font-size: 15px !important; }}
        </style>
        <div class="top-accent-line"></div>
        """,
        unsafe_allow_html=True,
    )

    props = st.session_state["oem3_proposals"]
    board = build_schedule_board(props)
    danger_cnt = len(board["submission_active"]) + len([x for x in board["in_progress"] if x["days_left"] <= 3])
    cur_pid = st.session_state["oem3_active_prop_id"]
    if cur_pid not in props:
        cur_pid = next(iter(props))
        st.session_state["oem3_active_prop_id"] = cur_pid
    prop = props[cur_pid]
    is_quote_ws = ws in ("parts", "set")

    # ?mode=client ロック時は社内タブ・マスタ・原価戻しボタンを一切表示しない！
    if st.session_state.get("oem3_client_locked") and not is_internal:
        _cl_title = "スマイルキッズ 商品ご提案カタログ" if st.session_state.get("oem3_catalog_kind") == "single" else "防災セット ご提案カタログ"
        st.markdown(
            f'<div style="display:flex;align-items:center;justify-content:space-between;padding:4px 0 8px;">'
            f'<div style="display:flex;align-items:center;gap:8px;"><span style="font-size:17px;font-weight:900;color:#0f172a;">{_cl_title}</span>'
            f'<span style="background:#ecfdf5;color:#065f46;border:1px solid #6ee7b7;padding:2px 9px;border-radius:999px;font-size:11px;font-weight:700;">お客様専用モード</span></div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        if st.session_state.get("oem3_open_green_edit"):
            st.session_state["oem3_open_green_edit"] = False
            _green_set_edit_dialog()
        if st.session_state.get("oem3_open_single_green_edit"):
            st.session_state["oem3_open_single_green_edit"] = False
            _green_single_edit_dialog()
        _render_set_cockpit()
        return

    # 1行スリム白ヘッダー：中央4択（部材BOM/セット/過去案/締切）＋右端⚙️マスタ、見積系のみ案件操作を表示！
    if is_quote_ws:
        h1, h_ws, h_prop, h_karte, h_cmp, h_mode, h_mst = st.columns([1.05, 2.2, 1.7, 0.85, 0.72, 0.9, 0.72], vertical_alignment="center")
    else:
        h1, h_ws, h_sp, h_mst = st.columns([1.15, 2.6, 3.6, 0.95], vertical_alignment="center")

    with h1:
        badge_bg, badge_tx, badge_bd, badge_lbl = (
            ("#ecfdf5", "#065f46", "#6ee7b7", "ご提案")
            if (not is_internal and is_quote_ws)
            else ("#f5f3ff", "#6d28d9", "#ddd6fe", "マスタ") if ws == "master" else ("#f1f5f9", "#1e293b", "#cbd5e1", "社内編集")
        )
        st.markdown(
            f'<div style="display:flex;align-items:center;gap:6px;">'
            f'<span style="font-size:16px;font-weight:900;color:#0f172a;white-space:nowrap;">OEMパズル</span>'
            f'<span style="background:{badge_bg};color:{badge_tx};border:1px solid {badge_bd};padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;white-space:nowrap;">{badge_lbl}</span>'
            f'</div>',
            unsafe_allow_html=True,
        )
    with h_ws:
        ws_sel = st.segmented_control(
            "ワークスペース",
            ["parts", "set", "history", "schedule"],
            default=ws if ws in ("parts", "set", "history", "schedule") else None,
            format_func=lambda v: {
                "parts": "部材BOM",
                "set": "セット",
                "history": f"過去案({len(props)})",
                "schedule": f"締切({danger_cnt})",
            }[v],
            label_visibility="collapsed",
            key="oem3_ws_seg",
        )
        if ws_sel and ws_sel != ws:
            st.session_state["oem3_workspace"] = ws_sel
            st.rerun()

    if is_quote_ws:
        with h_prop:
            sel_pid = st.selectbox(
                "案件",
                list(props.keys()),
                index=list(props.keys()).index(cur_pid),
                format_func=lambda pid: f"{props[pid]['customer_name']}｜{props[pid]['title']}",
                label_visibility="collapsed",
                key="oem3_hdr_prop",
            )
            if sel_pid != cur_pid:
                st.session_state["oem3_active_prop_id"] = sel_pid
                _bump_cart_ver()
                st.rerun()
        with h_karte:
            with st.popover("案件カルテ", use_container_width=True):
                prop["customer_name"] = st.text_input("提案先会社名", value=prop["customer_name"], key=f"kc_{cur_pid}")
                prop["title"] = st.text_input("案件名", value=prop["title"], key=f"kt_{cur_pid}")
                prop["staff"] = st.selectbox("担当営業", ["水原", "佐藤", "高橋"], index=["水原", "佐藤", "高橋"].index(prop["staff"]) if prop["staff"] in ("水原", "佐藤", "高橋") else 0, key=f"ks_{cur_pid}")
                def_d = date.fromisoformat(prop["schedule"]["final_delivery_date"]) if prop.get("schedule", {}).get("final_delivery_date") else (date.today() + timedelta(days=34))
                fin_d = st.date_input("希望納期", value=def_d, key=f"kd_{cur_pid}")
                prop["schedule"]["final_delivery_date"] = fin_d.isoformat()
                sub_d = st.date_input("提出締切日（⭐ボード連動）", value=date.fromisoformat(prop["submission_due"]["date"]) if prop.get("submission_due", {}).get("date") else (date.today() + timedelta(days=3)), key=f"ksd_{cur_pid}")
                sub_n = st.text_input("提出物メモ", value=prop.get("submission_due", {}).get("note", ""), key=f"ksn_{cur_pid}")
                if st.button("カルテを反映", type="primary", use_container_width=True):
                    prop["submission_due"] = {"date": sub_d.isoformat(), "note": sub_n, "done": False}
                    if prop.get("status") == "draft":
                        prop["status"] = "submission_due"
                    st.toast("カルテを保存しました（提出締切ボードへ連動済）")
                    st.rerun()
        with h_cmp:
            if st.button("⚖️ 見比べ", use_container_width=True, disabled=(ws != "parts")):
                st.session_state["oem3_open_compare"] = True
                st.rerun()
        with h_mode:
            if is_internal:
                if st.button("ご提案画面", type="secondary", use_container_width=True):
                    st.session_state["oem3_is_internal"] = False
                    st.rerun()
            else:
                if st.button("🔒", type="tertiary", use_container_width=True, help="社内編集モード（原価表示）へ戻る"):
                    st.session_state["oem3_open_unlock"] = True
                    st.rerun()

    with h_mst:
        if st.button("⚙️ マスタ", type="primary" if ws == "master" else "secondary", use_container_width=True):
            st.session_state["_oem3_pending_ws"] = "parts" if ws == "master" else "master"
            st.rerun()

    if st.session_state.get("oem3_lost_dialog_pid"):
        _lost_pid = st.session_state["oem3_lost_dialog_pid"]
        st.session_state["oem3_lost_dialog_pid"] = None
        _lost_reason_dialog(_lost_pid)
    if st.session_state.get("oem3_open_compare"):
        st.session_state["oem3_open_compare"] = False
        _compare_plans_dialog()
    if st.session_state.get("oem3_open_green_edit"):
        st.session_state["oem3_open_green_edit"] = False
        _green_set_edit_dialog()
    if st.session_state.get("oem3_open_single_green_edit"):
        st.session_state["oem3_open_single_green_edit"] = False
        _green_single_edit_dialog()
    if st.session_state.get("oem3_open_unlock"):
        st.session_state["oem3_open_unlock"] = False
        _unlock_internal_dialog()

    if ws == "parts":
        _render_bom_cockpit()
    elif ws == "set":
        _render_set_cockpit()
    elif ws == "history":
        _render_history_workspace()
    elif ws == "schedule":
        _render_schedule_workspace()
    else:
        _render_master_workspace()


if __name__ == "__main__":
    main()
