# -*- coding: utf-8 -*-
"""
週刊 アサヒスポーツ × 商機ハンター × シークレット企画カタログ（ダミー1号機）
==========================================================================
100%架空ダミーデータ専用の独立プロトタイプ（本番 app.py・実データ・認証情報とは完全分離）。
起動コマンド:
    python -m streamlit run tests/sports_news_hunter_proto.py
"""
from __future__ import annotations

import base64
import html as _html
import io
import math
import os
from datetime import datetime
from typing import Any

import numpy as np
import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont

# =========================================================================
# 1. 定数・フォント解決（Windows / Linux 共通）
# =========================================================================
PAPER_TITLE = "週刊 アサヒスポーツ"
PAPER_SUBTITLE = "社内データ自動組版 ／ 商機発掘・在庫速報・健康診断 特大号（ダミー試作1号機）"

INTERNAL_ACTION_CHOICES = [
    "🔥 優先提案（営業一斉展開）",
    "🛒 生協・通販ルートへ展開",
    "📦 ECテスト出品へ回す",
    "🔧 原価・仕様ブラッシュアップ",
    "⏸️ 季節待ち（時期を見て再浮上）",
    "🗃️ 見送り確定（アーカイブ）",
    "🕒 未決定（要検討）",
]

PRICE_MODE_LABELS = {
    "retail_only": "参考上代のみ表示（初回お披露目向け）",
    "with_wholesale": "参考上代 ＋ ご提案下代を表示（商談前進向け）",
    "hide_price": "価格非表示（企画・デザイン先行確認向け）",
}

FONT_CANDIDATES_BOLD = [
    r"C:\Windows\Fonts\YuGothB.ttc",
    r"C:\Windows\Fonts\meiryob.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
]
FONT_CANDIDATES_REG = [
    r"C:\Windows\Fonts\YuGothM.ttc",
    r"C:\Windows\Fonts\meiryo.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
]


def _load_jp_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = FONT_CANDIDATES_BOLD if bold else FONT_CANDIDATES_REG
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def _wrap_text(text: str, max_chars: int) -> list[str]:
    lines: list[str] = []
    for para in str(text).split("\n"):
        buf = para
        while len(buf) > max_chars:
            lines.append(buf[:max_chars])
            buf = buf[max_chars:]
        if buf or not lines:
            lines.append(buf)
    return lines


# =========================================================================
# 2. 100%架空ダミーデータ生成（実データ・認証情報ゼロ）
# =========================================================================
def generate_dummy_dataset() -> dict[str, pd.DataFrame]:
    """検証・遊び用の完全架空データセットを再現性ありで生成する。"""
    rng = np.random.default_rng(20261226)

    customers = [
        {"得意先名": "北関東コープ生活協同組合", "業態": "生協", "担当者": "佐藤"},
        {"得意先名": "東海コープ共同購入センター", "業態": "生協", "担当者": "鈴木"},
        {"得意先名": "関西グリーン生協", "業態": "生協", "担当者": "高橋"},
        {"得意先名": "みどりホームセンター", "業態": "ホームセンター", "担当者": "佐藤"},
        {"得意先名": "あさひDIYマート", "業態": "ホームセンター", "担当者": "田中"},
        {"得意先名": "さくら防災ソリューション", "業態": "法人防災", "担当者": "鈴木"},
        {"得意先名": "みなと企業備蓄サービス", "業態": "法人防災", "担当者": "高橋"},
        {"得意先名": "あおばライフECショップ", "業態": "EC通販", "担当者": "田中"},
        {"得意先名": "ほくほくカタログ通販", "業態": "通販", "担当者": "佐藤"},
        {"得意先名": "ひまわりドラッグチェーン", "業態": "ドラッグ", "担当者": "鈴木"},
        {"得意先名": "やまと雑貨ストア", "業態": "バラエティ", "担当者": "高橋"},
        {"得意先名": "ふじみアウトドア企画", "業態": "専門小売", "担当者": "田中"},
    ]
    customers_df = pd.DataFrame(customers)

    products = [
        # 定番エース（隠れ疲労を意図的に1品仕込む）
        {"商品コード": "DUM-101BK", "商品名": "コンパクトLED防災ランタン", "カテゴリ": "防災ライト", "原価": 420, "標準下代": 780, "参考上代": 1650, "現在在庫": 1850, "次回入荷": 1000, "最終出荷経過日": 2, "ピーク月": 3},
        {"商品コード": "DUM-102WH", "商品名": "超薄型アルミ保温ブランケット", "カテゴリ": "防災防寒", "原価": 130, "標準下代": 260, "参考上代": 580, "現在在庫": 4200, "次回入荷": 0, "最終出荷経過日": 4, "ピーク月": 2},
        {"商品コード": "DUM-103GY", "商品名": "非常用トイレ凝固剤50回セット", "カテゴリ": "防災トイレ", "原価": 980, "標準下代": 1680, "参考上代": 3480, "現在在庫": 420, "次回入荷": 800, "最終出荷経過日": 1, "ピーク月": 3},
        {"商品コード": "DUM-104NV", "商品名": "手回し充電ラジオライトDX", "カテゴリ": "防災ライト", "原価": 1150, "標準下代": 1950, "参考上代": 3980, "現在在庫": 310, "次回入荷": 500, "最終出荷経過日": 3, "ピーク月": 3},
        # いぶし銀MVP（値引ゼロ・高粗利・安定）
        {"商品コード": "DUM-201SL", "商品名": "ステンレス製 電池チェッカーPro", "カテゴリ": "生活便利", "原価": 210, "標準下代": 560, "参考上代": 1200, "現在在庫": 1240, "次回入荷": 500, "最終出荷経過日": 5, "ピーク月": 12},
        {"商品コード": "DUM-202BR", "商品名": "静音ドアノブレバー補助グリップ", "カテゴリ": "介護・安全", "原価": 190, "標準下代": 480, "参考上代": 980, "現在在庫": 980, "次回入荷": 0, "最終出荷経過日": 6, "ピーク月": 4},
        # ルーキー急成長
        {"商品コード": "DUM-301BE", "商品名": "折りたたみ段ボールストッカーmini", "カテゴリ": "収納雑貨", "原価": 480, "標準下代": 890, "参考上代": 1980, "現在在庫": 640, "次回入荷": 1200, "最終出荷経過日": 1, "ピーク月": 3},
        {"商品コード": "DUM-302GR", "商品名": "マグネット玄関センサーライト", "カテゴリ": "防災ライト", "原価": 360, "標準下代": 720, "参考上代": 1580, "現在在庫": 280, "次回入荷": 1000, "最終出荷経過日": 2, "ピーク月": 2},
        # 謎の偏愛商品（特定1社がシェア70%超）
        {"商品コード": "DUM-401YE", "商品名": "蛍光反射ベルト付きホイッスル", "カテゴリ": "防犯・安全", "原価": 85, "標準下代": 210, "参考上代": 480, "現在在庫": 1500, "次回入荷": 0, "最終出荷経過日": 8, "ピーク月": 4},
        {"商品コード": "DUM-402OR", "商品名": "防水ドキュメント緊急ポーチA4", "カテゴリ": "防災収納", "原価": 240, "標準下代": 520, "参考上代": 1100, "現在在庫": 780, "次回入荷": 0, "最終出荷経過日": 11, "ピーク月": 9},
        # 倉庫の眠れる大仏（90日以上不動＋高在庫金額）
        {"商品コード": "DUM-501PK", "商品名": "アロマ香る携帯ミニ扇風機（旧型）", "カテゴリ": "季節家電", "原価": 540, "標準下代": 950, "参考上代": 2200, "現在在庫": 1820, "次回入荷": 0, "最終出荷経過日": 148, "ピーク月": 7},
        {"商品コード": "DUM-502BL", "商品名": "大判レジャー保冷トート25L", "カテゴリ": "収納雑貨", "原価": 610, "標準下代": 1100, "参考上代": 2480, "現在在庫": 1260, "次回入荷": 0, "最終出荷経過日": 119, "ピーク月": 5},
        {"商品コード": "DUM-503IV", "商品名": "卓上USB加湿ボトル（陶器調）", "カテゴリ": "季節家電", "原価": 490, "標準下代": 880, "参考上代": 1980, "現在在庫": 1080, "次回入荷": 0, "最終出荷経過日": 103, "ピーク月": 11},
        # 準主力・一般品
        {"商品コード": "DUM-601BK", "商品名": "車中泊エアーマット（ポンプ内蔵）", "カテゴリ": "防災防寒", "原価": 890, "標準下代": 1580, "参考上代": 3280, "現在在庫": 540, "次回入荷": 600, "最終出荷経過日": 5, "ピーク月": 2},
        {"商品コード": "DUM-602WH", "商品名": "キッチン防臭ポリ袋200枚BOX", "カテゴリ": "防災トイレ", "原価": 160, "標準下代": 330, "参考上代": 698, "現在在庫": 3100, "次回入荷": 1000, "最終出荷経過日": 3, "ピーク月": 2},
        {"商品コード": "DUM-603RD", "商品名": "家具転倒防止ジェルマット8枚組", "カテゴリ": "防災防寒", "原価": 220, "標準下代": 450, "参考上代": 980, "現在在庫": 2100, "次回入荷": 0, "最終出荷経過日": 9, "ピーク月": 3},
    ]
    products_df = pd.DataFrame(products)
    prod_map = products_df.set_index("商品コード").to_dict("index")
    cust_map = customers_df.set_index("得意先名").to_dict("index")

    # 24ヶ月（2025-01 〜 2026-12）の月次売上明細を生成
    months = [f"{y}-{m:02d}" for y in (2025, 2026) for m in range(1, 13)]
    rows: list[dict[str, Any]] = []

    # 業態ごとの基本購買親和性（ドッペルゲンガーが綺麗に出るように設計）
    affinity: dict[str, dict[str, float]] = {
        "北関東コープ生活協同組合": {"DUM-101BK": 1.3, "DUM-102WH": 1.2, "DUM-103GY": 1.4, "DUM-201SL": 1.1, "DUM-202BR": 1.2, "DUM-301BE": 1.5, "DUM-602WH": 1.3, "DUM-603RD": 1.1},
        # 東海コープは北関東コープとそっくりだが、DUM-301BE と DUM-202BR が未導入！
        "東海コープ共同購入センター": {"DUM-101BK": 1.2, "DUM-102WH": 1.1, "DUM-103GY": 1.3, "DUM-201SL": 1.0, "DUM-602WH": 1.2, "DUM-603RD": 1.0},
        # 関西グリーン生協もそっくりだが DUM-602WH と DUM-302GR が未導入
        "関西グリーン生協": {"DUM-101BK": 1.0, "DUM-102WH": 1.0, "DUM-103GY": 1.1, "DUM-201SL": 0.9, "DUM-202BR": 1.0, "DUM-301BE": 1.1},
        "みどりホームセンター": {"DUM-101BK": 1.4, "DUM-104NV": 1.2, "DUM-201SL": 1.0, "DUM-301BE": 1.2, "DUM-302GR": 1.3, "DUM-601BK": 1.1, "DUM-603RD": 1.2},
        # あさひDIYマートはみどりHCとそっくりだが DUM-302GR と DUM-601BK 未導入
        "あさひDIYマート": {"DUM-101BK": 1.3, "DUM-104NV": 1.1, "DUM-201SL": 0.9, "DUM-301BE": 1.1, "DUM-603RD": 1.1},
        "さくら防災ソリューション": {"DUM-101BK": 1.1, "DUM-102WH": 1.5, "DUM-103GY": 1.6, "DUM-104NV": 1.1, "DUM-402OR": 2.4, "DUM-601BK": 1.0},
        "みなと企業備蓄サービス": {"DUM-102WH": 1.3, "DUM-103GY": 1.4, "DUM-104NV": 1.0, "DUM-603RD": 1.0},
        "あおばライフECショップ": {"DUM-101BK": 1.1, "DUM-301BE": 1.6, "DUM-302GR": 1.5, "DUM-601BK": 1.4, "DUM-602WH": 1.2},
        "ほくほくカタログ通販": {"DUM-101BK": 0.9, "DUM-201SL": 1.1, "DUM-202BR": 1.3, "DUM-301BE": 1.0, "DUM-602WH": 1.0},
        "ひまわりドラッグチェーン": {"DUM-102WH": 1.0, "DUM-201SL": 0.9, "DUM-602WH": 1.5, "DUM-401YE": 2.8},
        "やまと雑貨ストア": {"DUM-301BE": 1.0, "DUM-302GR": 0.9, "DUM-201SL": 0.7},
        "ふじみアウトドア企画": {"DUM-101BK": 0.8, "DUM-601BK": 1.7, "DUM-302GR": 0.8},
    }

    for m_idx, ym in enumerate(months):
        year = int(ym[:4])
        month = int(ym[5:7])
        for cust_name, skus in affinity.items():
            for sku, weight in skus.items():
                p = prod_map[sku]
                # 季節係数（ピーク月前後に2.1倍跳ねる）
                diff_m = min(abs(month - p["ピーク月"]), 12 - abs(month - p["ピーク月"]))
                season_mult = 2.1 if diff_m == 0 else (1.45 if diff_m == 1 else 0.85)

                # DUM-101BK を「隠れ疲労エース」に演出（後半で導入社数が4社減、残った大口が多めに買って表面売上はほぼ維持）
                if sku == "DUM-101BK" and m_idx >= 18:
                    if cust_name in ("ほくほくカタログ通販", "ふじみアウトドア企画", "あおばライフECショップ", "さくら防災ソリューション"):
                        continue
                    weight = weight * 1.48

                # DUM-301BE / DUM-302GR を「ルーキー急成長」に演出
                if sku in ("DUM-301BE", "DUM-302GR"):
                    if m_idx < 10:
                        continue
                    growth = 0.6 + (m_idx - 10) * 0.14
                    weight = weight * growth

                # DUM-104NV を「要精密検査（単価じわ崩れ＋数量減）」に演出
                price_mult = 1.0
                if sku == "DUM-104NV" and m_idx >= 16:
                    price_mult = 0.87
                    weight = weight * 0.68

                # DUM-201SL は値引ゼロ・高粗利のいぶし銀MVP
                if sku == "DUM-201SL":
                    price_mult = 1.03

                # 謎の偏愛商品（特定1社が圧倒的シェア）
                if sku == "DUM-401YE" and cust_name != "ひまわりドラッグチェーン":
                    continue
                if sku == "DUM-402OR" and cust_name != "さくら防災ソリューション":
                    continue

                base_qty = int(max(10, round(rng.normal(68 * weight * season_mult, 12))))
                unit_price = int(round(p["標準下代"] * price_mult * rng.uniform(0.97, 1.02)))
                sales_amt = base_qty * unit_price
                cost_amt = base_qty * int(p["原価"])
                rows.append(
                    {
                        "年月": ym,
                        "年": year,
                        "月": month,
                        "得意先名": cust_name,
                        "業態": cust_map[cust_name]["業態"],
                        "担当者": cust_map[cust_name]["担当者"],
                        "商品コード": sku,
                        "商品名": p["商品名"],
                        "カテゴリ": p["カテゴリ"],
                        "販売数": base_qty,
                        "販売単価": unit_price,
                        "売上合計金額": sales_amt,
                        "原価合計": cost_amt,
                        "粗利合計": sales_amt - cost_amt,
                    }
                )

        # 偏愛商品に「他社からのちょい買い（シェア20〜25%程度）」を少し混ぜてリアル感を出す
        if m_idx % 2 == 0:
            for minor_sku, minor_cust in [("DUM-401YE", "みどりホームセンター"), ("DUM-402OR", "みなと企業備蓄サービス")]:
                p = prod_map[minor_sku]
                qty = int(rng.integers(18, 35))
                u_price = int(p["標準下代"])
                rows.append(
                    {
                        "年月": ym,
                        "年": year,
                        "月": month,
                        "得意先名": minor_cust,
                        "業態": cust_map[minor_cust]["業態"],
                        "担当者": cust_map[minor_cust]["担当者"],
                        "商品コード": minor_sku,
                        "商品名": p["商品名"],
                        "カテゴリ": p["カテゴリ"],
                        "販売数": qty,
                        "販売単価": u_price,
                        "売上合計金額": qty * u_price,
                        "原価合計": qty * int(p["原価"]),
                        "粗利合計": qty * (u_price - int(p["原価"])),
                    }
                )

    # 倉庫の眠れる大仏（DUM-501PK / 502BL / 503IV）は過去（2025年〜2026年夏前）にだけ少し売れた履歴を入れる
    for old_sku, old_cust, old_ym, old_qty in [
        ("DUM-501PK", "やまと雑貨ストア", "2026-06", 140),
        ("DUM-501PK", "あおばライフECショップ", "2026-07", 95),
        ("DUM-502BL", "みどりホームセンター", "2026-05", 180),
        ("DUM-502BL", "ほくほくカタログ通販", "2026-06", 110),
        ("DUM-503IV", "ほくほくカタログ通販", "2025-11", 160),
        ("DUM-503IV", "関西グリーン生協", "2025-12", 120),
    ]:
        p = prod_map[old_sku]
        u_price = int(p["標準下代"])
        rows.append(
            {
                "年月": old_ym,
                "年": int(old_ym[:4]),
                "月": int(old_ym[5:7]),
                "得意先名": old_cust,
                "業態": cust_map[old_cust]["業態"],
                "担当者": cust_map[old_cust]["担当者"],
                "商品コード": old_sku,
                "商品名": p["商品名"],
                "カテゴリ": p["カテゴリ"],
                "販売数": old_qty,
                "販売単価": u_price,
                "売上合計金額": old_qty * u_price,
                "原価合計": old_qty * int(p["原価"]),
                "粗利合計": old_qty * (u_price - int(p["原価"])),
            }
        )

    sales_df = pd.DataFrame(rows)

    # 眠ってる企画（再審ミュージアム用：架空8件）
    proposals = [
        {
            "企画ID": "PR-2024-018",
            "企画名": "ペット同伴避難コンパクト防災7点セット",
            "提案年月": "2024-09",
            "カテゴリ": "防災セット",
            "ステータス": "1社採用・横展開止まり",
            "採用社数": 1,
            "採用先メモ": "さくら防災ソリューションのみテスト採用（リピート良好）",
            "市場トレンド指数": 94,
            "生協適性": 92,
            "EC適性": 88,
            "想定原価": 1480,
            "目標下代": 2480,
            "想定上代": 4980,
            "改善メモ": "外袋を軽量ジッパー式に変えれば原価-90円でさらに粗利UP",
            "お客様向けキャッチ": "大切な家族（犬・猫）とすぐ逃げられる、玄関に置けるA4サイズ防災ポーチ。",
            "お客様向け特長": "防水A4ポーチ／折りたたみ給水ボウル／消臭マナー袋／迷子札カード／LEDライト／保温シート／反射リード",
            "想定売り場": "生協カタログ・ペット防災特集・ECギフト",
            "カラーテーマ": "#0f766e",
        },
        {
            "企画ID": "PR-2025-004",
            "企画名": "冷蔵庫にピタッと貼れる 停電自動点灯マグネットライト",
            "提案年月": "2025-02",
            "カテゴリ": "防災ライト",
            "ステータス": "早すぎた名作（保留）",
            "採用社数": 0,
            "採用先メモ": "昨年春は紙面枠不足で保留。直近のAmazon検索数が前年比2.4倍に急伸！",
            "市場トレンド指数": 96,
            "生協適性": 95,
            "EC適性": 91,
            "想定原価": 390,
            "目標下代": 740,
            "想定上代": 1580,
            "改善メモ": "既存DUM-302GRの筐体流用＋専用日本語パッケージ帯で初期金型ゼロ",
            "お客様向けキャッチ": "普段はキッチンタイマー横の常夜灯、停電した瞬間にパッと自動点灯。",
            "お客様向け特長": "マグネット固定／停電センサー内蔵／単4乾電池3本対応／取り外して懐中電灯に早変わり",
            "想定売り場": "生協共同購入・シニア暮らし特集・ホームセンター",
            "カラーテーマ": "#1d4ed8",
        },
        {
            "企画ID": "PR-2024-042",
            "企画名": "車中泊・渋滞立ち往生レスキューBOX（座席下スリム）",
            "提案年月": "2024-11",
            "カテゴリ": "車載防災",
            "ステータス": "あと原価50円で化ける組",
            "採用社数": 0,
            "採用先メモ": "下代1,500円切りを狙いあと45円足りず見送り。部材Bへ切替で目標達成圏内！",
            "市場トレンド指数": 89,
            "生協適性": 78,
            "EC適性": 95,
            "想定原価": 840,
            "目標下代": 1450,
            "想定上代": 2980,
            "改善メモ": "凝固剤B＋白無地化粧箱へ変更すると原価785円（-55円）で即ライン乗せ可",
            "お客様向けキャッチ": "大雪・渋滞のもしもに。運転席の下にスッと収まる高さ9cmの車載レスキュー。",
            "お客様向け特長": "携帯トイレ5回分／目隠しポンチョ／静音アルミ毛布／緊急脱出ライト／使い捨てカイロ",
            "想定売り場": "Amazon/楽天 車載特集・ホームセンターカー用品・生協冬号",
            "カラーテーマ": "#b45309",
        },
        {
            "企画ID": "PR-2025-011",
            "企画名": "玄関ドアに掛けて忘れ物ゼロ 介護・見守りキーホルダーライト",
            "提案年月": "2025-04",
            "カテゴリ": "介護・安全",
            "ステータス": "1社採用・横展開止まり",
            "採用社数": 1,
            "採用先メモ": "ほくほくカタログ通販で初回300個完売。他生協・ドラッグへ未案内！",
            "市場トレンド指数": 82,
            "生協適性": 96,
            "EC適性": 70,
            "想定原価": 220,
            "目標下代": 480,
            "想定上代": 1080,
            "改善メモ": "大文字パッケージが高齢層に好評。生協シニア紙面と相性抜群",
            "お客様向けキャッチ": "暗い鍵穴もひと目で照らす。大きな押しボタンと安心ホイッスル付き。",
            "お客様向け特長": "手袋でも押せる大型スイッチ／高輝度白色LED／防犯ホイッスル内蔵／見やすい大型文字取説",
            "想定売り場": "生協くらし企画・ドラッグストア防犯棚・地域自治体ノベルティ",
            "カラーテーマ": "#047857",
        },
        {
            "企画ID": "PR-2025-029",
            "企画名": "一人暮らし女性向け「インテリアに馴染む」くすみカラー防災缶",
            "提案年月": "2025-07",
            "カテゴリ": "防災セット",
            "ステータス": "早すぎた名作（保留）",
            "採用社数": 0,
            "採用先メモ": "新生活シーズン向けに出し遅れ。3月・4月商戦の今から仕込めばドンピシャ！",
            "市場トレンド指数": 91,
            "生協適性": 84,
            "EC適性": 94,
            "想定原価": 680,
            "目標下代": 1280,
            "想定上代": 2680,
            "改善メモ": "中身はすべて自社定番在庫品。くすみベージュ帯＋円筒缶だけで新商品化",
            "お客様向けキャッチ": "いかにも防災グッズに見えない。本棚や玄関にそのまま飾れるおしゃれ防災缶。",
            "お客様向け特長": "くすみベージュ＆グレージュ2色展開／ミニLED／静音シート／携帯トイレ／圧縮タオル／ホイッスル",
            "想定売り場": "新生活ECギフト・バラエティショップ・生協ヤングファミリー欄",
            "カラーテーマ": "#7c3aed",
        },
        {
            "企画ID": "PR-2024-055",
            "企画名": "段ボール＆新聞が10秒でまとまる 省スペース結束ストッカー",
            "提案年月": "2024-12",
            "カテゴリ": "収納雑貨",
            "ステータス": "あと原価50円で化ける組",
            "採用社数": 0,
            "採用先メモ": "DUM-301BEの兄弟案。紐カッター付き仕様が今SNSでバズり中",
            "市場トレンド指数": 90,
            "生協適性": 93,
            "EC適性": 89,
            "想定原価": 560,
            "目標下代": 980,
            "想定上代": 2180,
            "改善メモ": "DUM-301BEの既存工場で相乗り生産すればロットハードル大幅ダウン",
            "お客様向けキャッチ": "置いたまま紐を通せて、そのままカット。ネット通販の空き箱ストレスを解消。",
            "お客様向け特長": "安全カバー付き紐カッター内蔵／キャスター付きで掃除ラクラク／スリム幅16cm設計",
            "想定売り場": "生協生活雑貨・Amazon収納ランキング・ホームセンター",
            "カラーテーマ": "#0369a1",
        },
    ]
    proposals_df = pd.DataFrame(proposals)

    return {
        "customers": customers_df,
        "products": products_df,
        "sales": sales_df,
        "proposals": proposals_df,
    }


# =========================================================================
# 3. 純粋分析エンジン（将来、実データにそのまま接続できる設計）
# =========================================================================
def diagnose_product_health(sales_df: pd.DataFrame, products_df: pd.DataFrame) -> pd.DataFrame:
    """全商品の健康診断（隠れ疲労エース・ルーキー・要精密検査・引退候補）を自動判定する。"""
    if sales_df.empty or products_df.empty:
        return pd.DataFrame()

    all_months = sorted(sales_df["年月"].unique())
    recent_months = set(all_months[-6:])
    # 季節変動の影響を受けないよう、24ヶ月ある場合は前年同6ヶ月と比較する
    if len(all_months) >= 18:
        prev_months = set(all_months[-18:-12])
    elif len(all_months) >= 12:
        prev_months = set(all_months[-12:-6])
    else:
        prev_months = set(all_months[: max(1, len(all_months) - 6)])

    rec = sales_df[sales_df["年月"].isin(recent_months)]
    prv = sales_df[sales_df["年月"].isin(prev_months)]

    rows: list[dict[str, Any]] = []
    for _, p in products_df.iterrows():
        sku = p["商品コード"]
        r_sub = rec[rec["商品コード"] == sku]
        p_sub = prv[prv["商品コード"] == sku]

        rec_sales = int(r_sub["売上合計金額"].sum())
        prv_sales = int(p_sub["売上合計金額"].sum())
        rec_profit = int(r_sub["粗利合計"].sum())
        rec_custs = int(r_sub["得意先名"].nunique())
        prv_custs = int(p_sub["得意先名"].nunique())
        rec_price = float(r_sub["販売単価"].mean()) if not r_sub.empty else float(p["標準下代"])
        prv_price = float(p_sub["販売単価"].mean()) if not p_sub.empty else float(p["標準下代"])

        sales_chg_pct = ((rec_sales - prv_sales) / prv_sales * 100.0) if prv_sales > 0 else (100.0 if rec_sales > 0 else 0.0)
        cust_chg = rec_custs - prv_custs
        price_chg_pct = ((rec_price - prv_price) / prv_price * 100.0) if prv_price > 0 else 0.0
        margin_pct = (rec_profit / rec_sales * 100.0) if rec_sales > 0 else 0.0

        days_idle = int(p["最終出荷経過日"])
        if days_idle >= 90 or rec_sales == 0:
            status = "🪦 静かな引退・大仏候補"
            comment = f"最終出荷から{days_idle}日経過。在庫現金化の優先対象"
        elif sales_chg_pct >= 25.0:
            status = "👶 ルーキー（急成長）"
            comment = f"直近6ヶ月で売上+{sales_chg_pct:.0f}%！欠品前に増産・横展開"
        elif rec_sales >= 1_500_000 and sales_chg_pct >= -15.0 and cust_chg <= -2:
            status = "😮‍💨 隠れ疲労エース"
            comment = f"売上は維持も、導入社数が{prv_custs}社→{rec_custs}社（{cust_chg}社）へジワ減！"
        elif price_chg_pct <= -6.0 or sales_chg_pct <= -20.0:
            status = "🩺 要精密検査（値崩れ・失速）"
            comment = f"単価{price_chg_pct:+.1f}%・売上{sales_chg_pct:+.1f}%。早めの要因チェック推奨"
        else:
            status = "🔥 エース（健康・安定）"
            comment = f"粗利率{margin_pct:.1f}%・導入{rec_custs}社で安定推移"

        rows.append(
            {
                "商品コード": sku,
                "商品名": p["商品名"],
                "カテゴリ": p["カテゴリ"],
                "診断": status,
                "直近6ヶ月売上": rec_sales,
                "前6ヶ月売上": prv_sales,
                "売上増減率(%)": round(sales_chg_pct, 1),
                "導入社数(直近)": rec_custs,
                "導入社数(前6M)": prv_custs,
                "社数増減": cust_chg,
                "平均単価増減(%)": round(price_chg_pct, 1),
                "粗利率(%)": round(margin_pct, 1),
                "在庫金額": int(p["現在在庫"]) * int(p["原価"]),
                "現在在庫": int(p["現在在庫"]),
                "診断コメント": comment,
            }
        )

    return pd.DataFrame(rows).sort_values("直近6ヶ月売上", ascending=False).reset_index(drop=True)


def find_doppelganger_customers(
    sales_df: pd.DataFrame, target_customer: str, top_n: int = 3
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """コサイン類似度で買い方そっくり企業TOP3と、未導入の差分商品を抽出する。"""
    if sales_df.empty or target_customer not in set(sales_df["得意先名"]):
        return pd.DataFrame(), pd.DataFrame()

    # 直近12ヶ月を対象
    recent_12 = sorted(sales_df["年月"].unique())[-12:]
    sub = sales_df[sales_df["年月"].isin(recent_12)]
    pivot = sub.pivot_table(index="得意先名", columns="商品コード", values="売上合計金額", aggfunc="sum", fill_value=0)
    if target_customer not in pivot.index:
        return pd.DataFrame(), pd.DataFrame()

    mat = pivot.to_numpy(dtype=float)
    norms = np.linalg.norm(mat, axis=1, keepdims=True)
    norms[norms == 0] = 1.0
    normed = mat / norms

    t_idx = list(pivot.index).index(target_customer)
    sims = normed @ normed[t_idx]

    sim_rows: list[dict[str, Any]] = []
    target_bought = set(pivot.columns[pivot.loc[target_customer] > 0])
    for idx, other_name in enumerate(pivot.index):
        if other_name == target_customer:
            continue
        other_bought = set(pivot.columns[pivot.loc[other_name] > 0])
        common_skus = target_bought & other_bought
        gap_skus = other_bought - target_bought
        sim_rows.append(
            {
                "そっくり企業名": other_name,
                "類似度(%)": round(float(sims[idx]) * 100.0, 1),
                "共通購入品番数": len(common_skus),
                "未導入チャンス品番数": len(gap_skus),
                "年間売上": int(pivot.loc[other_name].sum()),
            }
        )

    sim_df = pd.DataFrame(sim_rows).sort_values("類似度(%)", ascending=False).head(top_n).reset_index(drop=True)
    if sim_df.empty:
        return sim_df, pd.DataFrame()

    # 類似上位3社が買っているのに target_customer が買っていない商品を集計
    top_others = set(sim_df["そっくり企業名"])
    gap_sub = sub[(sub["得意先名"].isin(top_others)) & (~sub["商品コード"].isin(target_bought))]
    if gap_sub.empty:
        return sim_df, pd.DataFrame()

    gap_df = (
        gap_sub.groupby(["商品コード", "商品名", "カテゴリ"], as_index=False)
        .agg(
            そっくり購入社数=("得意先名", "nunique"),
            そっくり合計個数=("販売数", "sum"),
            そっくり合計売上=("売上合計金額", "sum"),
            平均単価=("販売単価", "mean"),
        )
        .sort_values(["そっくり購入社数", "そっくり合計売上"], ascending=[False, False])
        .reset_index(drop=True)
    )
    gap_df["平均単価"] = gap_df["平均単価"].round(0).astype(int)
    # どのそっくり社が買っているかを添える
    buyers_map = gap_sub.groupby("商品コード")["得意先名"].apply(lambda s: " / ".join(sorted(set(s)))).to_dict()
    gap_df["導入済みのそっくり企業"] = gap_df["商品コード"].map(buyers_map)
    return sim_df, gap_df


def detect_obsession_products(sales_df: pd.DataFrame, min_share: float = 0.55) -> pd.DataFrame:
    """特定1社が全社売上の min_share 以上を占めている『謎の偏愛商品』を検出する。"""
    if sales_df.empty:
        return pd.DataFrame()
    recent_12 = sorted(sales_df["年月"].unique())[-12:]
    sub = sales_df[sales_df["年月"].isin(recent_12)]
    by_sku_cust = sub.groupby(["商品コード", "商品名", "カテゴリ", "得意先名"], as_index=False).agg(
        売上=("売上合計金額", "sum"),
        数量=("販売数", "sum"),
    )
    sku_totals = by_sku_cust.groupby("商品コード")["売上"].transform("sum")
    by_sku_cust["占有率(%)"] = (by_sku_cust["売上"] / sku_totals * 100.0).round(1)
    by_sku_cust["全社売上"] = sku_totals

    top1 = by_sku_cust.sort_values("売上", ascending=False).drop_duplicates("商品コード")
    obs = top1[top1["占有率(%)"] >= min_share * 100.0].copy()
    obs = obs.rename(columns={"得意先名": "偏愛企業", "売上": "偏愛企業売上", "数量": "偏愛企業数量"})
    return obs.sort_values("占有率(%)", ascending=False).reset_index(drop=True)


def detect_sleeping_inventory_matches(
    sales_df: pd.DataFrame, products_df: pd.DataFrame, idle_days_threshold: int = 90
) -> tuple[pd.DataFrame, dict[str, pd.DataFrame]]:
    """倉庫の眠れる大仏（90日以上不動在庫）と、同カテゴリをよく買う未導入先TOP5を逆引きする。"""
    sleeping = products_df[products_df["最終出荷経過日"] >= idle_days_threshold].copy()
    if sleeping.empty:
        return pd.DataFrame(), {}

    sleeping["在庫原価金額"] = sleeping["現在在庫"] * sleeping["原価"]
    sleeping["想定現金化(粗利15%)"] = (sleeping["現在在庫"] * (sleeping["原価"] / 0.85)).round(0).astype(int)
    sleeping = sleeping.sort_values("在庫原価金額", ascending=False).reset_index(drop=True)

    recent_12 = sorted(sales_df["年月"].unique())[-12:]
    sub = sales_df[sales_df["年月"].isin(recent_12)]
    all_cust_sales = sub.groupby(["得意先名", "業態", "担当者"], as_index=False)["売上合計金額"].sum()

    matches: dict[str, pd.DataFrame] = {}
    for _, p in sleeping.iterrows():
        sku = p["商品コード"]
        cat = p["カテゴリ"]
        already_bought = set(sub[sub["商品コード"] == sku]["得意先名"])
        cat_sales = sub[sub["カテゴリ"] == cat].groupby("得意先名")["売上合計金額"].sum().to_dict()

        cand = all_cust_sales[~all_cust_sales["得意先名"].isin(already_bought)].copy()
        cand["同カテゴリ購入額"] = cand["得意先名"].map(lambda c: int(cat_sales.get(c, 0)))
        cand["相性スコア"] = cand.apply(
            lambda r: min(98, 62 + int(math.log1p(r["同カテゴリ購入額"]) * 2.2) + int(math.log1p(r["売上合計金額"]) * 0.8)),
            axis=1,
        )
        cand = cand.sort_values(["同カテゴリ購入額", "売上合計金額"], ascending=False).head(5).reset_index(drop=True)
        matches[sku] = cand

    return sleeping, matches


def forecast_60day_weather(
    sales_df: pd.DataFrame, products_df: pd.DataFrame, current_month: int = 12
) -> pd.DataFrame:
    """2ヶ月後（+2ヶ月・+3ヶ月）に跳ねる商品と在庫余裕度を天気予報形式で算出する。"""
    target_m1 = ((current_month - 1 + 2) % 12) + 1
    target_m2 = ((current_month - 1 + 3) % 12) + 1
    target_months = {target_m1, target_m2}

    rows: list[dict[str, Any]] = []
    for _, p in products_df.iterrows():
        sku = p["商品コード"]
        sub = sales_df[sales_df["商品コード"] == sku]
        if sub.empty:
            continue
        m_avg = sub.groupby("月")["販売数"].mean()
        overall_avg = float(m_avg.mean()) if not m_avg.empty else 1.0
        future_avg = float(m_avg[m_avg.index.isin(target_months)].mean()) if any(m in m_avg.index for m in target_months) else 0.0
        spike_ratio = future_avg / max(1.0, overall_avg)

        # ピーク2ヶ月分の見込み必要数 vs (現在在庫 + 次回入荷)
        need_2m = int(round(future_avg * 2.0))
        supply = int(p["現在在庫"]) + int(p["次回入荷"])
        cover_ratio = supply / max(1, need_2m)

        if spike_ratio >= 1.25:
            if cover_ratio < 0.85:
                weather = "⚡ 欠品警報（要急ぎ手配）"
            elif cover_ratio < 1.15:
                weather = "☂️ 在庫注意報（早め仕込み）"
            else:
                weather = "☀️ 快晴（爆売れ予報・在庫OK）"
        else:
            weather = "⛅ 穏やか（通常ペース）"

        rows.append(
            {
                "商品コード": sku,
                "商品名": p["商品名"],
                "ピーク月": f"{int(p['ピーク月'])}月",
                "天気予報": weather,
                "先読み指数": round(spike_ratio, 2),
                "2ヶ月見込数": need_2m,
                "確保可能数(在庫+入荷)": supply,
                "過不足": supply - need_2m,
            }
        )

    df = pd.DataFrame(rows).sort_values(["先読み指数", "過不足"], ascending=[False, True]).reset_index(drop=True)
    return df


def score_revival_proposals(proposals_df: pd.DataFrame, lens: str = "all") -> pd.DataFrame:
    """再審ミュージアムのレンズ切替（全体／生協／EC）で再審スコアを算出する。"""
    df = proposals_df.copy()
    if lens == "coop":
        df["レンズ総合点"] = (df["生協適性"] * 0.65 + df["市場トレンド指数"] * 0.35).round(1)
    elif lens == "ec":
        df["レンズ総合点"] = (df["EC適性"] * 0.65 + df["市場トレンド指数"] * 0.35).round(1)
    else:
        df["レンズ総合点"] = (df["市場トレンド指数"] * 0.4 + df["生協適性"] * 0.3 + df["EC適性"] * 0.3).round(1)
    df["想定粗利率(%)"] = ((df["目標下代"] - df["想定原価"]) / df["目標下代"] * 100.0).round(1)
    return df.sort_values("レンズ総合点", ascending=False).reset_index(drop=True)


def simulate_stress_test(
    sales_df: pd.DataFrame, stopped_customers: list[str], stopped_skus: list[str]
) -> dict[str, Any]:
    """指定した得意先・商品がゼロになった場合の年間売上・粗利インパクトを算出する。"""
    recent_12 = sorted(sales_df["年月"].unique())[-12:]
    sub = sales_df[sales_df["年月"].isin(recent_12)]
    total_sales = int(sub["売上合計金額"].sum())
    total_profit = int(sub["粗利合計"].sum())

    hit_mask = sub["得意先名"].isin(stopped_customers) | sub["商品コード"].isin(stopped_skus)
    lost_df = sub[hit_mask]
    lost_sales = int(lost_df["売上合計金額"].sum())
    lost_profit = int(lost_df["粗利合計"].sum())

    by_staff = (
        lost_df.groupby("担当者", as_index=False)[["売上合計金額", "粗利合計"]]
        .sum()
        .rename(columns={"売上合計金額": "減少売上", "粗利合計": "減少粗利"})
        .sort_values("減少粗利", ascending=False)
    )
    # 穴埋め目安：1社あたり新規定番導入の平均年間粗利を約45万円として試算
    avg_deal_profit = 450_000
    needed_new_deals = int(math.ceil(lost_profit / avg_deal_profit)) if lost_profit > 0 else 0

    return {
        "total_sales": total_sales,
        "total_profit": total_profit,
        "lost_sales": lost_sales,
        "lost_profit": lost_profit,
        "lost_sales_pct": round(lost_sales / max(1, total_sales) * 100.0, 1),
        "lost_profit_pct": round(lost_profit / max(1, total_profit) * 100.0, 1),
        "by_staff": by_staff,
        "needed_new_deals": needed_new_deals,
    }


def build_secret_catalog_items(
    proposals_df: pd.DataFrame,
    starred_ids: list[str],
    price_mode: str = "retail_only",
) -> list[dict[str, Any]]:
    """
    3段目『お客様提案カタログ』専用の物理的クリーン変換。
    原価・粗利・社内メモ・他社名・採用社数・社内方針を一切含めないホワイトリスト方式。
    """
    if proposals_df.empty or not starred_ids:
        return []
    picked = proposals_df[proposals_df["企画ID"].isin(starred_ids)]
    clean_items: list[dict[str, Any]] = []
    for _, row in picked.iterrows():
        entry: dict[str, Any] = {
            "企画ID": str(row["企画ID"]),
            "企画名": str(row["企画名"]),
            "カテゴリ": str(row["カテゴリ"]),
            "キャッチコピー": str(row["お客様向けキャッチ"]),
            "商品特長": str(row["お客様向け特長"]),
            "想定売り場": str(row["想定売り場"]),
            "カラーテーマ": str(row["カラーテーマ"]),
        }
        if price_mode in ("retail_only", "with_wholesale"):
            entry["想定上代"] = int(row["想定上代"])
        if price_mode == "with_wholesale":
            entry["ご提案下代"] = int(row["目標下代"])
        clean_items.append(entry)
    return clean_items


def build_proposal_sheet_preview_png(item: dict[str, Any]) -> bytes:
    """
    企画提案資料（原本1ページPNG）を模したビジュアルプレビュー画像（640x380px）を生成。
    本番では既存の proposals_view 1ページPNGキャッシュへそのまま差し替え可能な設計。
    原価・粗利・社内メモは一切描画しない。
    """
    W, H = 640, 380
    theme = str(item.get("カラーテーマ", "#047857"))
    img = Image.new("RGB", (W, H), "#ffffff")
    draw = ImageDraw.Draw(img)

    f_badge = _load_jp_font(16, bold=True)
    f_title = _load_jp_font(24, bold=True)
    f_catch = _load_jp_font(17, bold=True)
    f_body = _load_jp_font(15, bold=False)
    f_price = _load_jp_font(22, bold=True)

    # 上部カラーバー（企画書ヘッダー風）
    draw.rectangle([0, 0, W, 54], fill=theme)
    draw.text((18, 15), f"NEW ITEM PROPOSAL  ｜  {item.get('カテゴリ', '')}", font=f_badge, fill="#ffffff")
    draw.text((W - 150, 16), f"#{item.get('企画ID', '')}", font=f_badge, fill="#e2e8f0")

    # 左側：商品ビジュアルモック枠（本番では企画書内の商品写真・原本サムネが入る領域）
    draw.rectangle([18, 72, 232, 300], fill="#f8fafc", outline=theme, width=3)
    draw.rectangle([30, 86, 220, 210], fill="#ecfdf5", outline="#a7f3d0", width=2)
    draw.text((46, 128), "企画提案シート", font=f_catch, fill=theme)
    draw.text((46, 158), "ビジュアル枠", font=f_body, fill="#475569")
    # 想定売り場バッジ
    y_place = 222
    draw.text((28, y_place), "おすすめ売り場：", font=_load_jp_font(13, bold=True), fill="#64748b")
    y_place += 20
    for ln in _wrap_text(str(item.get("想定売り場", "")), 14)[:3]:
        draw.text((28, y_place), ln, font=_load_jp_font(13, bold=False), fill="#1e293b")
        y_place += 18

    # 右側：企画タイトル・キャッチ・特長
    ry = 72
    for ln in _wrap_text(str(item.get("企画名", "")), 15)[:2]:
        draw.text((250, ry), ln, font=f_title, fill="#0f172a")
        ry += 32

    ry += 4
    draw.rectangle([250, ry, W - 18, ry + 54], fill="#f0fdf4", outline="#bbf7d0", width=1)
    cy = ry + 7
    for ln in _wrap_text(f"「{item.get('キャッチコピー', '')}」", 21)[:2]:
        draw.text((258, cy), ln, font=f_catch, fill="#065f46")
        cy += 22

    ry += 66
    draw.text((250, ry), "■ 主な仕様・アピールポイント", font=_load_jp_font(14, bold=True), fill=theme)
    ry += 22
    feats = [f.strip() for f in str(item.get("商品特長", "")).split("／") if f.strip()]
    for feat in feats[:4]:
        for ln in _wrap_text(f"・{feat}", 23)[:1]:
            draw.text((254, ry), ln, font=f_body, fill="#334155")
            ry += 22

    # フッター帯（価格表示ルール対応）
    draw.rectangle([18, 316, W - 18, 364], fill="#f8fafc", outline="#cbd5e1", width=1)
    if "ご提案下代" in item:
        draw.text(
            (32, 326),
            f"ご提案下代目安：¥{int(item['ご提案下代']):,}（税別）  ／  参考上代：¥{int(item.get('想定上代', 0)):,}",
            font=f_price,
            fill="#b91c1c",
        )
    elif "想定上代" in item:
        draw.text(
            (32, 326),
            f"参考上代イメージ：¥{int(item['想定上代']):,}（税別）  ※詳細お見積は別途ご案内",
            font=f_catch,
            fill="#0f172a",
        )
    else:
        draw.text(
            (32, 328),
            "※ご希望のロット・仕様に合わせて個別お見積いたします（サンプル対応可）",
            font=f_body,
            fill="#475569",
        )

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_catalog_digest_png(
    customer_name: str,
    catalog_title: str,
    clean_items: list[dict[str, Any]],
) -> bytes:
    """メール本文・LINEに貼れる『お客様専用 提案カタログ一覧PNG』を生成する。"""
    cols = 2
    rows_cnt = max(1, math.ceil(len(clean_items) / cols))
    card_w, card_h = 460, 274
    margin, gap = 28, 20
    header_h = 136
    footer_h = 56
    W = margin * 2 + card_w * cols + gap * (cols - 1)
    H = header_h + rows_cnt * card_h + (rows_cnt - 1) * gap + margin + footer_h

    img = Image.new("RGB", (W, H), "#f8fafc")
    draw = ImageDraw.Draw(img)

    f_sub = _load_jp_font(20, bold=True)
    f_head = _load_jp_font(34, bold=True)
    f_foot = _load_jp_font(18, bold=False)

    draw.rectangle([0, 0, W, header_h - 14], fill="#047857")
    draw.text((margin, 18), f"{customer_name} 御中  ｜  先行企画ご提案ダイジェスト", font=f_sub, fill="#d1fae5")
    draw.text((margin, 56), catalog_title[:26], font=f_head, fill="#ffffff")

    for idx, item in enumerate(clean_items):
        r = idx // cols
        c = idx % cols
        x = margin + c * (card_w + gap)
        y = header_h + r * (card_h + gap)
        sheet_png = build_proposal_sheet_preview_png(item)
        sheet_img = Image.open(io.BytesIO(sheet_png)).resize((card_w, card_h), Image.Resampling.LANCZOS)
        img.paste(sheet_img, (x, y))
        draw.rectangle([x, y, x + card_w, y + card_h], outline="#cbd5e1", width=2)

    draw.text(
        (margin, H - 38),
        "気になる企画番号をお知らせいただければ、詳細企画書・サンプル・お見積をすぐにお送りします。",
        font=f_foot,
        fill="#475569",
    )
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_customer_catalog_html(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_items: list[dict[str, Any]],
) -> str:
    """
    そのままメール添付できる1ファイル完結の雑誌風デジタルカタログHTMLを生成する。
    ・企画提案シートPNGをBase64で完全埋め込み（相手PC/スマホでオフライン表示OK）
    ・印刷／PDF保存でも綺麗に収まる @media print 対応
    ・原価・粗利・社内メモ・他社名は物理的に一切含まれない
    """
    esc = _html.escape
    today_str = datetime.now().strftime("%Y年%m月%d日")
    cards_html: list[str] = []
    for idx, item in enumerate(clean_items, 1):
        png_b64 = base64.b64encode(build_proposal_sheet_preview_png(item)).decode("ascii")
        price_line = ""
        if "ご提案下代" in item:
            price_line = (
                f"<div class='price-box'><strong>ご提案下代目安：¥{int(item['ご提案下代']):,}（税別）</strong>"
                f" <span>／ 参考上代：¥{int(item.get('想定上代', 0)):,}（税別）</span></div>"
            )
        elif "想定上代" in item:
            price_line = f"<div class='price-box'><strong>参考上代イメージ：¥{int(item['想定上代']):,}（税別）</strong></div>"
        else:
            price_line = "<div class='price-box'><span>価格：ご要望ロットに応じて個別お見積いたします</span></div>"

        feats_li = "".join(
            f"<li>{esc(f.strip())}</li>"
            for f in str(item.get("商品特長", "")).split("／")
            if f.strip()
        )
        cards_html.append(
            f"""
            <section class="item-card" style="border-top: 6px solid {esc(item['カラーテーマ'])};">
              <div class="item-head">
                <span class="badge-num">No.{idx:02d}</span>
                <span class="badge-cat">{esc(item['カテゴリ'])}</span>
                <span class="badge-id">企画番号：{esc(item['企画ID'])}</span>
              </div>
              <h2>{esc(item['企画名'])}</h2>
              <p class="catch">「{esc(item['キャッチコピー'])}」</p>
              <div class="item-grid">
                <div class="sheet-wrap">
                  <img src="data:image/png;base64,{png_b64}" alt="{esc(item['企画名'])}" />
                </div>
                <div class="detail-wrap">
                  <h3>主な特長・仕様</h3>
                  <ul>{feats_li}</ul>
                  <p class="place"><strong>おすすめ売り場：</strong>{esc(item['想定売り場'])}</p>
                  {price_line}
                </div>
              </div>
            </section>
            """
        )

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{esc(catalog_title)} - {esc(customer_name)}様ご提案</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", "Hiragino Kaku Gothic ProN", sans-serif; background: #f1f5f9; color: #0f172a; margin: 0; padding: 24px 14px; }}
  .wrap {{ max-width: 960px; margin: 0 auto; }}
  .cover {{ background: linear-gradient(120deg, #047857 0%, #0f766e 100%); color: #fff; border-radius: 14px; padding: 28px 32px; margin-bottom: 22px; }}
  .cover-meta {{ font-size: 0.9rem; opacity: 0.9; margin-bottom: 8px; }}
  .cover h1 {{ margin: 0 0 10px 0; font-size: 1.85rem; }}
  .cover-to {{ font-size: 1.15rem; font-weight: 700; margin-bottom: 12px; color: #d1fae5; }}
  .cover-msg {{ background: rgba(255,255,255,0.12); padding: 12px 16px; border-radius: 8px; line-height: 1.65; white-space: pre-wrap; font-size: 0.96rem; }}
  .item-card {{ background: #fff; border-radius: 12px; padding: 20px 24px; margin-bottom: 18px; box-shadow: 0 4px 14px rgba(15,23,42,0.06); page-break-inside: avoid; }}
  .item-head {{ display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-bottom: 8px; }}
  .badge-num {{ background: #0f172a; color: #fff; padding: 2px 10px; border-radius: 999px; font-size: 0.82rem; font-weight: 800; }}
  .badge-cat {{ background: #ecfdf5; color: #047857; padding: 2px 10px; border-radius: 999px; font-size: 0.82rem; font-weight: 700; }}
  .badge-id {{ color: #64748b; font-size: 0.82rem; font-weight: 600; }}
  h2 {{ margin: 4px 0 8px 0; font-size: 1.32rem; }}
  .catch {{ color: #065f46; font-weight: 700; margin: 0 0 14px 0; font-size: 0.98rem; }}
  .item-grid {{ display: grid; grid-template-columns: 1.15fr 1fr; gap: 18px; align-items: start; }}
  .sheet-wrap img {{ width: 100%; border-radius: 8px; border: 1px solid #cbd5e1; display: block; }}
  .detail-wrap h3 {{ margin: 0 0 6px 0; font-size: 0.96rem; color: #334155; }}
  .detail-wrap ul {{ margin: 0 0 12px 0; padding-left: 18px; line-height: 1.6; font-size: 0.92rem; }}
  .place {{ font-size: 0.9rem; color: #334155; margin: 0 0 12px 0; }}
  .price-box {{ background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 8px; padding: 10px 12px; font-size: 0.95rem; color: #92400e; }}
  .footer {{ text-align: center; color: #475569; font-size: 0.88rem; margin-top: 24px; padding: 14px; background: #fff; border-radius: 10px; }}
  @media (max-width: 720px) {{ .item-grid {{ grid-template-columns: 1fr; }} }}
  @media print {{ body {{ background: #fff; padding: 0; }} .item-card {{ box-shadow: none; border: 1px solid #cbd5e1; }} }}
</style>
</head>
<body>
  <div class="wrap">
    <header class="cover">
      <div class="cover-meta">先行企画・特別ご提案カタログ ｜ 発行日：{today_str} ｜ 担当：{esc(sales_rep)}</div>
      <h1>{esc(catalog_title)}</h1>
      <div class="cover-to">{esc(customer_name)}　{esc(buyer_name)} 様</div>
      <div class="cover-msg">{esc(greeting)}</div>
    </header>
    {"".join(cards_html)}
    <footer class="footer">
      気になる企画番号をご返信いただければ、詳細仕様・サンプル・正式お見積りを迅速にご用意いたします。（担当：{esc(sales_rep)}）
    </footer>
  </div>
</body>
</html>
"""


def build_proposal_email_text(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_items: list[dict[str, Any]],
) -> tuple[str, str]:
    """そのままメールソフトへコピペできる件名＋本文を生成する（原価・粗利ゼロ）。"""
    subject = f"【先行企画のご提案】{catalog_title}（全{len(clean_items)}企画のご案内）"
    item_lines: list[str] = []
    for idx, item in enumerate(clean_items, 1):
        price_str = ""
        if "ご提案下代" in item:
            price_str = f" ／ ご提案下代目安：¥{int(item['ご提案下代']):,}（参考上代 ¥{int(item.get('想定上代', 0)):,}）"
        elif "想定上代" in item:
            price_str = f" ／ 参考上代イメージ：¥{int(item['想定上代']):,}"
        item_lines.append(
            f"{idx}. 【{item['企画ID']}】{item['企画名']}{price_str}\n"
            f"   ・{item['キャッチコピー']}\n"
            f"   ・おすすめ売り場：{item['想定売り場']}"
        )

    body = (
        f"{customer_name}\n"
        f"{buyer_name} 様\n\n"
        f"いつも大変お世話になっております。{sales_rep}でございます。\n\n"
        f"{greeting}\n\n"
        f"今回、御社向けに厳選いたしました先行企画 {len(clean_items)}点 をまとめた\n"
        f"デジタルカタログ（HTMLファイル）を添付いたしました。\n"
        f"添付ファイルを開いていただくだけで、企画シート付きで一覧をご覧いただけます。\n\n"
        f"━━ 今回ご提案の企画ラインナップ ━━\n"
        + "\n\n".join(item_lines)
        + "\n━━━━━━━━━━━━━━━━━━━━━━━━\n\n"
        f"少しでも気になる企画番号がございましたら、\n"
        f"「No.1とNo.2のサンプル希望」など一言ご返信いただけますと幸いです。\n"
        f"ご検討のほど、よろしくお願いいたします。\n\n"
        f"担当：{sales_rep}"
    )
    return subject, body


# =========================================================================
# 4. 画像ジェネレーター（① スポーツ新聞1面PNG ／ ② 10秒ゲリラ特価チラシPNG）
# =========================================================================
def build_newspaper_png(
    issue_date_str: str,
    headline_title: str,
    headline_sub: str,
    obsession_text: str,
    daibutsu_text: str,
    revival_text: str,
    mvp_text: str,
    weather_lines: list[str],
) -> bytes:
    """赤帯・特大見出しの『週刊 アサヒスポーツ』1面PNG（幅960×高さ1280px）を生成する。"""
    W, H = 960, 1280
    img = Image.new("RGB", (W, H), "#fdfbf5")
    draw = ImageDraw.Draw(img)

    f_title = _load_jp_font(56, bold=True)
    f_sub = _load_jp_font(20, bold=False)
    f_h1 = _load_jp_font(42, bold=True)
    f_h2 = _load_jp_font(26, bold=True)
    f_body = _load_jp_font(21, bold=False)
    f_small = _load_jp_font(18, bold=False)

    # 外枠
    draw.rectangle([16, 16, W - 16, H - 16], outline="#1f2937", width=4)

    # 赤帯マストヘッド
    draw.rectangle([28, 28, W - 28, 138], fill="#c81e1e")
    draw.text((48, 38), PAPER_TITLE, font=f_title, fill="#ffffff")
    draw.text((48, 104), f"{issue_date_str} 発行 ｜ 社内専用・自動組版（ダミー試作号）", font=f_sub, fill="#fee2e2")

    # 一面トップ（黒見出し帯＋特大文字）
    draw.rectangle([28, 154, W - 28, 200], fill="#111827")
    draw.text((44, 162), "【一面トップ特報】隠れ疲労エースを早期発見！", font=f_h2, fill="#facc15")

    y = 214
    for line in _wrap_text(headline_title, 20)[:3]:
        draw.text((40, y), line, font=f_h1, fill="#b91c1c")
        y += 52
    y += 6
    for line in _wrap_text(headline_sub, 38)[:3]:
        draw.text((42, y), line, font=f_body, fill="#1f2937")
        y += 30

    # 区切り線
    draw.line([28, 468, W - 28, 468], fill="#1f2937", width=3)

    # 中段2カラム（左：謎の偏愛 / 右：倉庫の眠れる大仏）
    draw.line([480, 480, 480, 860], fill="#9ca3af", width=2)

    # 左カラム
    draw.rectangle([34, 484, 464, 526], fill="#1e3a8a")
    draw.text((46, 491), "🕵️ 社会面：謎の偏愛スクープ", font=f_h2, fill="#ffffff")
    ly = 542
    for line in _wrap_text(obsession_text, 19)[:9]:
        draw.text((40, ly), line, font=f_body, fill="#111827")
        ly += 32

    # 右カラム
    draw.rectangle([496, 484, W - 34, 526], fill="#c2410c")
    draw.text((508, 491), "🚨 倉庫の『眠れる大仏』速報", font=f_h2, fill="#ffffff")
    ry = 542
    for line in _wrap_text(daibutsu_text, 19)[:9]:
        draw.text((502, ry), line, font=f_body, fill="#111827")
        ry += 32

    draw.line([28, 872, W - 28, 872], fill="#1f2937", width=3)

    # 下段左：再審ミュージアム特集
    draw.rectangle([34, 888, 560, 930], fill="#047857")
    draw.text((46, 895), "💎 再審ミュージアム 今週のイチオシ", font=f_h2, fill="#ffffff")
    by = 944
    for line in _wrap_text(revival_text, 23)[:5]:
        draw.text((40, by), line, font=f_body, fill="#111827")
        by += 32

    # 下段左下：いぶし銀MVP
    draw.rectangle([34, 1118, 560, 1244], fill="#fef3c7", outline="#d97706", width=2)
    draw.text((46, 1128), "🏆 今週の“いぶし銀”MVP", font=f_h2, fill="#92400e")
    my = 1166
    for line in _wrap_text(mvp_text, 25)[:2]:
        draw.text((46, my), line, font=f_small, fill="#78350f")
        my += 28

    # 下段右：60日後売り場天気予報ボックス
    draw.rectangle([578, 888, W - 34, 1244], fill="#eff6ff", outline="#2563eb", width=3)
    draw.rectangle([578, 888, W - 34, 932], fill="#2563eb")
    draw.text((592, 896), "🔮 60日後・売り場天気予報", font=f_h2, fill="#ffffff")
    wy = 948
    for w_line in weather_lines[:8]:
        for sub_line in _wrap_text(w_line, 16)[:2]:
            draw.text((592, wy), sub_line, font=f_small, fill="#1e3a8a")
            wy += 30
        wy += 6

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def build_special_flyer_png(
    customer_name: str,
    sku: str,
    prod_name: str,
    ref_retail_price: int,
    special_price: int,
    stock_qty: int,
    note: str,
) -> bytes:
    """LINE・メールに貼れる縦長ゲリラ特価チラシPNG（原価・粗利は一切記載なし）。"""
    W, H = 800, 1040
    img = Image.new("RGB", (W, H), "#ffffff")
    draw = ImageDraw.Draw(img)

    f_badge = _load_jp_font(24, bold=True)
    f_big = _load_jp_font(40, bold=True)
    f_price = _load_jp_font(74, bold=True)
    f_mid = _load_jp_font(28, bold=True)
    f_body = _load_jp_font(24, bold=False)

    # 上部ヘッダー
    draw.rectangle([0, 0, W, 170], fill="#b91c1c")
    draw.text((36, 26), "【数量限定・在庫限り 特別ご案内】", font=f_badge, fill="#fde047")
    for idx, line in enumerate(_wrap_text(f"{customer_name} 御中", 20)[:2]):
        draw.text((36, 68 + idx * 44), line, font=f_big, fill="#ffffff")

    # 商品ボックス
    draw.rectangle([36, 204, W - 36, 470], fill="#fef2f2", outline="#ef4444", width=3)
    draw.text((60, 228), f"品番：{sku}", font=f_mid, fill="#991b1b")
    y = 276
    for line in _wrap_text(prod_name, 18)[:3]:
        draw.text((60, y), line, font=f_big, fill="#111827")
        y += 50

    # 特価エリア
    draw.rectangle([36, 500, W - 36, 740], fill="#fffbeb", outline="#f59e0b", width=4)
    draw.text((60, 524), f"参考上代：¥{ref_retail_price:,}（税別）", font=f_body, fill="#6b7280")
    draw.text((60, 566), "今回限定 ご奉仕下代（1個あたり）", font=f_mid, fill="#b45309")
    draw.text((60, 618), f"¥{special_price:,}", font=f_price, fill="#dc2626")
    draw.text((390, 656), "（税別・在庫限り）", font=f_mid, fill="#991b1b")

    # 備考・在庫目安
    draw.rectangle([36, 770, W - 36, 976], fill="#f8fafc", outline="#cbd5e1", width=2)
    draw.text((60, 792), f"📦 即納可能目安：約 {stock_qty:,} 個（先着順・無くなり次第終了）", font=f_body, fill="#0f172a")
    ny = 842
    for line in _wrap_text(note, 26)[:3]:
        draw.text((60, ny), line, font=f_body, fill="#334155")
        ny += 36

    draw.text((36, 996), "※ご入用数をご返信いただければ、すぐにお見積・在庫確保いたします。", font=_load_jp_font(20), fill="#64748b")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


# =========================================================================
# 5. Streamlit UI（3段ロケット本体）
# =========================================================================
@st.cache_data
def _get_cached_dummy_data() -> dict[str, pd.DataFrame]:
    return generate_dummy_dataset()


def _init_session_state() -> None:
    defaults = {
        "snh_stage": "news",          # "news" | "hunter" | "catalog"
        "snh_hunter_tab": "doppel",   # "doppel" | "obsession" | "revival" | "health" | "stress"
        "snh_starred_proposals": ["PR-2024-018", "PR-2025-004", "PR-2025-029"],
        "snh_proposal_decisions": {
            "PR-2024-018": {"action": "🔥 優先提案（営業一斉展開）", "owner": "佐藤", "memo": "春号生協・法人防災向けに最優先展開"},
            "PR-2025-004": {"action": "🛒 生協・通販ルートへ展開", "owner": "鈴木", "memo": "停電ライト需要増につき3生協へ一斉案内"},
            "PR-2024-042": {"action": "🔧 原価・仕様ブラッシュアップ", "owner": "高橋", "memo": "部材B見積を取り直し下代1,450円へ調整"},
            "PR-2025-011": {"action": "🛒 生協・通販ルートへ展開", "owner": "佐藤", "memo": "初回完売実績を添えて他生協へ横展開"},
            "PR-2025-029": {"action": "🔥 優先提案（営業一斉展開）", "owner": "田中", "memo": "3月新生活商戦向けにEC＆雑貨店へ先行案内"},
            "PR-2024-055": {"action": "🕒 未決定（要検討）", "owner": "未定", "memo": "来週の企画会議でロット相談"},
        },
        "snh_catalog_submode": "email_builder",  # "email_builder" | "live_showroom"
        "snh_catalog_digest_png": None,
        "snh_buyer_hearts": [],
        "snh_buyer_samples": [],
        "snh_client_lock": False,
        "snh_pinned_notes": [],
        "snh_news_png_bytes": None,
        "snh_flyer_png_bytes": None,
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _jump_to_hunter(tab_key: str) -> None:
    st.session_state["snh_stage"] = "hunter"
    st.session_state["snh_hunter_tab"] = tab_key


def _inject_styles() -> None:
    st.markdown(
        """
        <style>
        .block-container { max-width: 1180px; padding-top: 1.2rem; padding-bottom: 3rem; }
        .news-shell {
            background: #fdfbf5;
            border: 3px solid #1f2937;
            border-radius: 6px;
            padding: 18px 20px;
            box-shadow: 0 8px 24px rgba(15, 23, 42, 0.10);
        }
        .news-masthead {
            background: linear-gradient(90deg, #b91c1c 0%, #dc2626 70%, #991b1b 100%);
            color: #ffffff;
            padding: 14px 20px;
            border-radius: 4px;
            margin-bottom: 14px;
            display: flex;
            justify-content: space-between;
            align-items: baseline;
            flex-wrap: wrap;
            gap: 8px;
        }
        .news-masthead-title {
            font-size: 2.1rem;
            font-weight: 900;
            letter-spacing: 0.08em;
            line-height: 1.1;
        }
        .news-masthead-meta {
            font-size: 0.88rem;
            color: #fee2e2;
            font-weight: 600;
        }
        .news-kicker {
            background: #111827;
            color: #facc15;
            font-weight: 800;
            padding: 5px 12px;
            font-size: 0.95rem;
            letter-spacing: 0.04em;
            margin-bottom: 8px;
        }
        .news-headline {
            color: #b91c1c;
            font-size: 1.85rem;
            font-weight: 900;
            line-height: 1.25;
            margin: 4px 0 8px 0;
        }
        .news-lead {
            color: #1f2937;
            font-size: 1.02rem;
            line-height: 1.55;
            margin-bottom: 10px;
        }
        .news-box {
            background: #ffffff;
            border: 1.5px solid #cbd5e1;
            border-top: 5px solid #1e3a8a;
            border-radius: 4px;
            padding: 12px 14px;
            height: 100%;
        }
        .news-box-orange { border-top-color: #c2410c; }
        .news-box-green { border-top-color: #047857; }
        .news-box-blue { border-top-color: #2563eb; background: #eff6ff; }
        .news-box-gold { border-top-color: #d97706; background: #fffbeb; }
        .news-box-title {
            font-size: 1.08rem;
            font-weight: 800;
            margin-bottom: 6px;
            color: #0f172a;
        }
        .catalog-banner {
            background: linear-gradient(90deg, #047857 0%, #059669 65%, #0f766e 100%);
            color: #ffffff;
            padding: 16px 22px;
            border-radius: 10px;
            margin-bottom: 16px;
        }
        .catalog-card {
            border: 1.5px solid #d1fae5;
            border-radius: 12px;
            padding: 16px;
            background: #ffffff;
            box-shadow: 0 4px 12px rgba(4, 120, 87, 0.08);
            margin-bottom: 14px;
        }
        .tag-pill {
            display: inline-block;
            padding: 2px 10px;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 700;
            margin-right: 6px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_stage_1_newspaper(data: dict[str, pd.DataFrame]) -> None:
    sales_df = data["sales"]
    products_df = data["products"]
    proposals_df = data["proposals"]

    health_df = diagnose_product_health(sales_df, products_df)
    obs_df = detect_obsession_products(sales_df, min_share=0.55)
    sleeping_df, _ = detect_sleeping_inventory_matches(sales_df, products_df)
    weather_df = forecast_60day_weather(sales_df, products_df, current_month=12)
    revival_df = score_revival_proposals(proposals_df, lens="all")

    # 一面トップ（隠れ疲労エース優先）
    tired = health_df[health_df["診断"].str.contains("隠れ疲労")]
    top_row = tired.iloc[0] if not tired.empty else health_df.iloc[0]
    headline_title = (
        f"定番エース『{top_row['商品名']}』に“隠れ疲労”の兆し！ "
        f"売上維持も導入社数が {top_row['導入社数(前6M)']}社 → {top_row['導入社数(直近)']}社 へジワ減"
    )
    headline_sub = (
        f"直近6ヶ月売上 ¥{top_row['直近6ヶ月売上']:,}（増減 {top_row['売上増減率(%)']:+.1f}%）と表面上は堅調ながら、"
        f"取引社数が {abs(int(top_row['社数増減']))}社 減少。残り大口への依存が強まっており、手遅れになる前の再アプローチが急務。"
    )

    # 社会面：謎の偏愛
    obs_row = obs_df.iloc[0]
    obs_text = (
        f"『{obs_row['商品名']}』({obs_row['商品コード']})を "
        f"【{obs_row['偏愛企業']}】1社だけで全社シェア {obs_row['占有率(%)']}%（年間 {int(obs_row['偏愛企業数量']):,}個）爆買い中！ "
        f"他社が気づいていない隠れ用途・売り場がある可能性大。"
    )

    # 倉庫の眠れる大仏
    top_sleep = sleeping_df.iloc[0]
    total_sleep_cost = int(sleeping_df["在庫原価金額"].sum())
    daibutsu_text = (
        f"90日以上不動の在庫が計 {len(sleeping_df)}品番・原価総額 ¥{total_sleep_cost:,}！ "
        f"筆頭は『{top_sleep['商品名']}』（{int(top_sleep['最終出荷経過日'])}日不動・在庫 {int(top_sleep['現在在庫']):,}個）。"
        f"同カテゴリ購入の未導入先へ10秒特価チラシで即現金化へ。"
    )

    # 再審ミュージアム イチオシ
    rev_row = revival_df.iloc[0]
    revival_text = (
        f"『{rev_row['企画名']}』({rev_row['ステータス']})が総合点 {rev_row['レンズ総合点']}点で首位！ "
        f"市場トレンド指数 {rev_row['市場トレンド指数']}／想定粗利率 {rev_row['想定粗利率(%)']}%。{rev_row['採用先メモ']}"
    )

    # いぶし銀MVP（粗利率トップ）
    mvp_row = health_df[health_df["直近6ヶ月売上"] > 500_000].sort_values("粗利率(%)", ascending=False).iloc[0]
    mvp_text = (
        f"『{mvp_row['商品名']}』({mvp_row['商品コード']})：値引ゼロ・粗利率 {mvp_row['粗利率(%)']}%！"
        f"直近6ヶ月も導入 {mvp_row['導入社数(直近)']}社で黙々と利益を稼ぐ職人品番。"
    )

    # 60日後・売り場天気予報
    weather_top = weather_df.head(4)
    weather_lines = [
        f"{r['天気予報'].split('（')[0]} {r['商品名'][:12]} ({r['ピーク月']}ピーク / 過不足 {int(r['過不足']):+,})"
        for _, r in weather_top.iterrows()
    ]

    today_str = datetime.now().strftime("%Y年%m月%d日")

    # 紙面HTMLレンダリング
    st.markdown(
        f"""
        <div class="news-shell">
          <div class="news-masthead">
            <div class="news-masthead-title">🗞️ {PAPER_TITLE}</div>
            <div class="news-masthead-meta">{today_str} 発行 ｜ 第1号（100%ダミー試作版）｜ 社内無料</div>
          </div>
          <div class="news-kicker">【一面トップ特報】数字ランキングでは見逃す“静かな異変”を自動検知</div>
          <div class="news-headline">{headline_title}</div>
          <div class="news-lead">{headline_sub}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_top1, c_top2, c_top3 = st.columns([2, 2, 2])
    with c_top1:
        st.button("🩺 一面トップの裏データ（健康診断）を開く", use_container_width=True, on_click=_jump_to_hunter, args=("health",), type="primary")
    with c_top2:
        st.button("🪞 減った取引先のそっくり企業を探す", use_container_width=True, on_click=_jump_to_hunter, args=("doppel",))
    with c_top3:
        st.button("⚡ もし大口が止まったら？ストレステスト", use_container_width=True, on_click=_jump_to_hunter, args=("stress",))

    st.write("")
    col_l, col_r = st.columns(2)
    with col_l:
        st.markdown(
            f"""
            <div class="news-box">
              <div class="news-box-title">🕵️ 社会面：1社独占『謎の偏愛商品』スクープ</div>
              <p style="margin:0; line-height:1.6;">{obs_text}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.button("🔍 謎の偏愛レーダーを開く", use_container_width=True, on_click=_jump_to_hunter, args=("obsession",))
    with col_r:
        st.markdown(
            f"""
            <div class="news-box news-box-orange">
              <div class="news-box-title">🚨 経済面：倉庫の『眠れる大仏』現金化速報</div>
              <p style="margin:0; line-height:1.6;">{daibutsu_text}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.button("💰 逆引き未導入先TOP5＆10秒特価チラシを作る", use_container_width=True, on_click=_jump_to_hunter, args=("obsession",))

    st.write("")
    col_b1, col_b2 = st.columns([3, 2])
    with col_b1:
        st.markdown(
            f"""
            <div class="news-box news-box-green" style="margin-bottom:10px;">
              <div class="news-box-title">💎 特集：再審ミュージアム 今週の埋蔵企画イチオシ</div>
              <p style="margin:0; line-height:1.6;">{revival_text}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.button("🏛️ 再審ミュージアム（生協・ECレンズ）を開く", use_container_width=True, on_click=_jump_to_hunter, args=("revival",))
        st.markdown(
            f"""
            <div class="news-box news-box-gold" style="margin-top:10px;">
              <div class="news-box-title">🏆 コラム：今週の“いぶし銀”MVP</div>
              <p style="margin:0; line-height:1.55;">{mvp_text}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with col_b2:
        weather_html = "".join(f"<li style='margin-bottom:6px;'>{line}</li>" for line in weather_lines)
        st.markdown(
            f"""
            <div class="news-box news-box-blue">
              <div class="news-box-title">🔮 60日後・売り場天気予報（2〜3月ピーク先読み）</div>
              <ul style="padding-left:18px; margin:8px 0 0 0; line-height:1.55; font-size:0.93rem;">
                {weather_html}
              </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.button("📅 天気予報＆在庫過不足の全リストを見る", use_container_width=True, on_click=_jump_to_hunter, args=("health",))

    st.divider()
    pcol1, pcol2 = st.columns([2, 3])
    with pcol1:
        if st.button("📸 この1面を社内チャット用PNGで書き出す", use_container_width=True):
            st.session_state["snh_news_png_bytes"] = build_newspaper_png(
                issue_date_str=today_str,
                headline_title=headline_title,
                headline_sub=headline_sub,
                obsession_text=obs_text,
                daibutsu_text=daibutsu_text,
                revival_text=revival_text,
                mvp_text=mvp_text,
                weather_lines=weather_lines,
            )
    with pcol2:
        if st.session_state.get("snh_news_png_bytes"):
            st.download_button(
                label="⬇️ 週刊アサヒスポーツ_1面.png をダウンロード",
                data=st.session_state["snh_news_png_bytes"],
                file_name=f"asahi_sports_{datetime.now().strftime('%Y%m%d')}.png",
                mime="image/png",
                use_container_width=True,
            )
    if st.session_state.get("snh_news_png_bytes"):
        with st.expander("🖼️ 生成された1面PNGプレビュー（そのままLINE/チャットへ貼付OK）", expanded=True):
            st.image(st.session_state["snh_news_png_bytes"], width=480)


def _render_stage_2_hunter(data: dict[str, pd.DataFrame]) -> None:
    sales_df = data["sales"]
    products_df = data["products"]
    proposals_df = data["proposals"]
    customers_df = data["customers"]

    st.markdown("### 🔍 2段目：商機ハンター調査ボード（裏データ＆ガチ統計エンジン）")
    tab_labels = {
        "doppel": "🪞 ドッペルゲンガー鏡",
        "obsession": "🕵️ 謎の偏愛 ＆ 倉庫の大仏",
        "revival": "🏛️ 再審ミュージアム",
        "health": "🩺 健康診断 ＆ 60日後予報",
        "stress": "⚡ 取引停止ストレステスト",
    }
    cols = st.columns(len(tab_labels))
    for i, (k, label) in enumerate(tab_labels.items()):
        btn_type = "primary" if st.session_state["snh_hunter_tab"] == k else "secondary"
        if cols[i].button(label, key=f"htab_{k}", use_container_width=True, type=btn_type):
            st.session_state["snh_hunter_tab"] = k
            st.rerun()

    active = st.session_state["snh_hunter_tab"]
    st.divider()

    # ---- タブ1: ドッペルゲンガー比較鏡 ----
    if active == "doppel":
        st.markdown("#### 🪞 得意先ドッペルゲンガー比較鏡（買い方のDNAがそっくりな2社の差分を丸裸）")
        cust_list = customers_df["得意先名"].tolist()
        default_idx = cust_list.index("東海コープ共同購入センター") if "東海コープ共同購入センター" in cust_list else 0
        target_cust = st.selectbox("調査したい得意先を選択（例：東海コープ／あさひDIYマートを選ぶと差分がクッキリ出ます）", cust_list, index=default_idx)

        sim_df, gap_df = find_doppelganger_customers(sales_df, target_cust, top_n=3)
        c1, c2 = st.columns([2, 3])
        with c1:
            st.markdown(f"**🧬『{target_cust}』のそっくりさんTOP3**")
            st.dataframe(sim_df, use_container_width=True, hide_index=True)
        with c2:
            st.markdown(f"**🎯 そっくりさんは買ってるのに『{target_cust}』だけ未導入の商品**")
            if gap_df.empty:
                st.success("そっくり企業との取りこぼしはありません！完璧な導入状況です。")
            else:
                st.dataframe(gap_df, use_container_width=True, hide_index=True)
                top_gap = gap_df.iloc[0]
                talk = (
                    f"【{target_cust}様向け 商談トーク案】\n"
                    f"御社と商品構成が非常に近い他社様で『{top_gap['商品名']}({top_gap['商品コード']})』が年間{int(top_gap['そっくり合計個数']):,}個ペースで動いております。"
                    f"相場目安 ¥{int(top_gap['平均単価']):,} にてサンプルご提案いかがでしょうか？"
                )
                st.info(talk)
                if st.button("📌 この商談ネタをボード下部のメモへピン留め"):
                    if talk not in st.session_state["snh_pinned_notes"]:
                        st.session_state["snh_pinned_notes"].append(talk)
                    st.toast("商談ネタをピン留めしました！")

    # ---- タブ2: 謎の偏愛 ＆ 倉庫の大仏（＋10秒特価チラシ） ----
    elif active == "obsession":
        st.markdown("#### 🕵️ 謎の偏愛レーダー（特定1社が全社シェア55%以上を独占する隠れヒット）")
        obs_df = detect_obsession_products(sales_df, min_share=0.55)
        st.dataframe(
            obs_df[["商品コード", "商品名", "カテゴリ", "偏愛企業", "占有率(%)", "偏愛企業数量", "偏愛企業売上", "全社売上"]],
            use_container_width=True,
            hide_index=True,
        )

        st.divider()
        st.markdown("#### 🚨 倉庫の『眠れる大仏』逆引きマッチング ＆ 10秒ゲリラ特価チラシ")
        sleeping_df, matches = detect_sleeping_inventory_matches(sales_df, products_df)
        st.dataframe(
            sleeping_df[["商品コード", "商品名", "カテゴリ", "最終出荷経過日", "現在在庫", "原価", "在庫原価金額", "想定現金化(粗利15%)"]],
            use_container_width=True,
            hide_index=True,
        )

        sel_sku = st.selectbox(
            "現金化したい滞留在庫を選択",
            sleeping_df["商品コード"].tolist(),
            format_func=lambda s: f"{s} ｜ {sleeping_df.loc[sleeping_df['商品コード'] == s, '商品名'].iloc[0]}",
        )
        p_row = sleeping_df[sleeping_df["商品コード"] == sel_sku].iloc[0]
        cand_df = matches.get(sel_sku, pd.DataFrame())

        mc1, mc2 = st.columns([3, 2])
        with mc1:
            st.markdown(f"**🎯『{p_row['商品名']}』を買ってくれそうな未導入先TOP5（逆引き）**")
            st.dataframe(cand_df, use_container_width=True, hide_index=True)
        with mc2:
            st.markdown("**⚡ 10秒ゲリラ特価チラシPNG作成（原価・粗利は完全非表示）**")
            target_flyer_cust = st.selectbox("宛先企業", cand_df["得意先名"].tolist() if not cand_df.empty else ["御得意先"])
            default_sp = int(round(int(p_row["原価"]) / 0.85))
            sp_price = st.number_input("特別ご奉仕下代（円）", min_value=10, value=default_sp, step=10)
            margin_check = (sp_price - int(p_row["原価"])) / max(1, sp_price) * 100.0
            if sp_price < int(p_row["原価"]):
                st.error(f"⚠️ 原価割れ注意！（原価 ¥{int(p_row['原価']):,} / 粗利率 {margin_check:.1f}%）")
            else:
                st.success(f"社内確認：粗利率 {margin_check:.1f}% ／ 全数完売で現金回収 ¥{sp_price * int(p_row['現在在庫']):,}")
            flyer_note = st.text_input("ひとこと添え書き", value="倉庫棚卸し前の特別ご奉仕価格です。分納・ケース単位のご相談も承ります！")
            if st.button("🎨 10秒特価チラシPNGを生成", use_container_width=True, type="primary"):
                st.session_state["snh_flyer_png_bytes"] = build_special_flyer_png(
                    customer_name=target_flyer_cust,
                    sku=str(p_row["商品コード"]),
                    prod_name=str(p_row["商品名"]),
                    ref_retail_price=int(p_row["参考上代"]),
                    special_price=int(sp_price),
                    stock_qty=int(p_row["現在在庫"]),
                    note=flyer_note,
                )
        if st.session_state.get("snh_flyer_png_bytes"):
            fc1, fc2 = st.columns([2, 3])
            with fc1:
                st.image(st.session_state["snh_flyer_png_bytes"], width=320)
            with fc2:
                st.download_button(
                    "⬇️ 特価チラシPNGを保存（LINE/メール貼付用）",
                    data=st.session_state["snh_flyer_png_bytes"],
                    file_name=f"special_flyer_{sel_sku}.png",
                    mime="image/png",
                )

    # ---- タブ3: 企画提案カタログ＆社内方針決定（トリアージ） ----
    elif active == "revival":
        st.markdown("#### 🏛️ 企画提案カタログ ＆ 社内方針決定（今後どう動かすかトリアージ）")
        decisions = st.session_state["snh_proposal_decisions"]

        # 方針別集計バー
        action_counts = {a: 0 for a in INTERNAL_ACTION_CHOICES}
        for pid in proposals_df["企画ID"].tolist():
            act = decisions.get(pid, {}).get("action", "🕒 未決定（要検討）")
            action_counts[act] = action_counts.get(act, 0) + 1

        mc = st.columns(4)
        mc[0].metric("🔥 優先提案", f"{action_counts['🔥 優先提案（営業一斉展開）']}件")
        mc[1].metric("🛒 生協・📦 EC展開", f"{action_counts['🛒 生協・通販ルートへ展開'] + action_counts['📦 ECテスト出品へ回す']}件")
        mc[2].metric("🔧 改良・⏸️ 季節待ち", f"{action_counts['🔧 原価・仕様ブラッシュアップ'] + action_counts['⏸️ 季節待ち（時期を見て再浮上）']}件")
        mc[3].metric("🕒 未決定／🗃️ 見送り", f"{action_counts['🕒 未決定（要検討）']}件 / {action_counts['🗃️ 見送り確定（アーカイブ）']}件")

        fc1, fc2 = st.columns([2, 2])
        with fc1:
            lens = st.radio(
                "🔎 評価レンズ",
                ["all", "coop", "ec"],
                format_func=lambda x: {"all": "🌐 総合", "coop": "🛒 生協", "ec": "📦 EC"}[x],
                horizontal=True,
            )
        with fc2:
            filter_action = st.selectbox(
                "📋 社内方針で絞り込み",
                ["（すべて表示）"] + INTERNAL_ACTION_CHOICES,
            )

        rev_df = score_revival_proposals(proposals_df, lens=lens)
        if filter_action != "（すべて表示）":
            keep_ids = [
                pid for pid in rev_df["企画ID"].tolist()
                if decisions.get(pid, {}).get("action", "🕒 未決定（要検討）") == filter_action
            ]
            rev_df = rev_df[rev_df["企画ID"].isin(keep_ids)]

        st.caption("左に企画提案資料（1ページPNG）を見ながら、右で『今後の社内方針・担当・次の一手』を即決し、そのままお客様カタログへ送れます。")
        for _, row in rev_df.iterrows():
            pid = row["企画ID"]
            dec = decisions.get(pid, {"action": "🕒 未決定（要検討）", "owner": "未定", "memo": ""})
            is_starred = pid in st.session_state["snh_starred_proposals"]
            preview_item = {
                "企画ID": pid,
                "企画名": row["企画名"],
                "カテゴリ": row["カテゴリ"],
                "キャッチコピー": row["お客様向けキャッチ"],
                "商品特長": row["お客様向け特長"],
                "想定売り場": row["想定売り場"],
                "カラーテーマ": row["カラーテーマ"],
                "想定上代": int(row["想定上代"]),
            }
            with st.container(border=True):
                rc_img, rc_info, rc_act = st.columns([1.4, 2.2, 1.8])
                with rc_img:
                    st.image(build_proposal_sheet_preview_png(preview_item), use_container_width=True)
                with rc_info:
                    st.markdown(f"**{row['企画名']}**　`{pid}`")
                    st.markdown(
                        f"🏷️ **{row['ステータス']}** ｜ レンズ点：**{row['レンズ総合点']}点** ｜ 提案：{row['提案年月']}"
                    )
                    st.markdown(
                        f"💰 社内採算：原価 **¥{int(row['想定原価']):,}** → 下代 **¥{int(row['目標下代']):,}**（粗利率 **{row['想定粗利率(%)']}%**）"
                    )
                    st.caption(f"📝 経緯：{row['採用先メモ']}")
                    st.caption(f"💡 改良案：{row['改善メモ']}")
                with rc_act:
                    cur_idx = INTERNAL_ACTION_CHOICES.index(dec["action"]) if dec["action"] in INTERNAL_ACTION_CHOICES else len(INTERNAL_ACTION_CHOICES) - 1
                    new_act = st.selectbox("今後の社内方針", INTERNAL_ACTION_CHOICES, index=cur_idx, key=f"act_{pid}")
                    new_owner = st.text_input("担当", value=dec.get("owner", ""), key=f"own_{pid}")
                    new_memo = st.text_input("次アクションメモ", value=dec.get("memo", ""), key=f"memo_{pid}")
                    decisions[pid] = {"action": new_act, "owner": new_owner, "memo": new_memo}

                    new_star = st.checkbox("📤 お客様カタログ候補へ入れる", value=is_starred, key=f"star_{pid}")
                    if new_star and pid not in st.session_state["snh_starred_proposals"]:
                        st.session_state["snh_starred_proposals"].append(pid)
                    elif not new_star and pid in st.session_state["snh_starred_proposals"]:
                        st.session_state["snh_starred_proposals"].remove(pid)

        bc1, bc2 = st.columns(2)
        with bc1:
            if st.button("🔥『優先提案・生協/EC展開』の企画を一括でお客様カタログ候補へセット", use_container_width=True):
                auto_ids = [
                    pid for pid, d in decisions.items()
                    if d.get("action") in (
                        "🔥 優先提案（営業一斉展開）",
                        "🛒 生協・通販ルートへ展開",
                        "📦 ECテスト出品へ回す",
                    )
                ]
                st.session_state["snh_starred_proposals"] = auto_ids
                st.toast(f"{len(auto_ids)}件をお客様カタログ候補へセットしました！")
                st.rerun()
        with bc2:
            if st.button("✨ 3段目『お客様提案カタログ＆メール作成』へ進む →", use_container_width=True, type="primary"):
                st.session_state["snh_stage"] = "catalog"
                st.rerun()

    # ---- タブ4: 健康診断 ＆ 60日後天気予報 ----
    elif active == "health":
        st.markdown("#### 🩺 全商品の健康診断＆余命カルテ")
        health_df = diagnose_product_health(sales_df, products_df)
        st.dataframe(
            health_df[["商品コード", "商品名", "診断", "直近6ヶ月売上", "売上増減率(%)", "導入社数(前6M)", "導入社数(直近)", "粗利率(%)", "診断コメント"]],
            use_container_width=True,
            hide_index=True,
        )
        st.divider()
        st.markdown("#### 🔮 60日後・売り場天気予報（2月〜3月ピーク先読み＆在庫チェック）")
        weather_df = forecast_60day_weather(sales_df, products_df, current_month=12)
        st.dataframe(weather_df, use_container_width=True, hide_index=True)

    # ---- タブ5: もしも取引停止ストレステスト ----
    elif active == "stress":
        st.markdown("#### ⚡『もし明日、この会社・この商品がゼロになったら？』会社ストレステスト")
        sc1, sc2 = st.columns(2)
        with sc1:
            stop_custs = st.multiselect(
                "⚡ 取引停止を仮定する得意先（複数選択OK）",
                customers_df["得意先名"].tolist(),
                default=["北関東コープ生活協同組合"],
            )
        with sc2:
            stop_skus = st.multiselect(
                "🚢 長期欠品・販売停止を仮定する商品（複数選択OK）",
                products_df["商品コード"].tolist(),
                format_func=lambda s: f"{s} ({products_df.loc[products_df['商品コード'] == s, '商品名'].iloc[0]})",
            )
        res = simulate_stress_test(sales_df, stop_custs, stop_skus)
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("年間売上インパクト", f"-¥{res['lost_sales']:,}", delta=f"-{res['lost_sales_pct']}%", delta_color="inverse")
        m2.metric("年間粗利インパクト", f"-¥{res['lost_profit']:,}", delta=f"-{res['lost_profit_pct']}%", delta_color="inverse")
        m3.metric("残存年間粗利", f"¥{res['total_profit'] - res['lost_profit']:,}")
        m4.metric("穴埋め目安（新規導入件数）", f"約 {res['needed_new_deals']} 案件")

        if not res["by_staff"].empty:
            st.markdown("**👤 担当者別ダメージ内訳**")
            st.dataframe(res["by_staff"], use_container_width=True, hide_index=True)

    # ボード下部のピン留め商談メモ
    if st.session_state["snh_pinned_notes"]:
        st.divider()
        with st.expander(f"📌 ピン留め済み商談ネタ（{len(st.session_state['snh_pinned_notes'])}件）", expanded=True):
            for idx, memo in enumerate(st.session_state["snh_pinned_notes"], 1):
                st.code(memo, language=None)
            if st.button("🗑️ ピン留めをクリア"):
                st.session_state["snh_pinned_notes"] = []
                st.rerun()


def _render_stage_3_secret_catalog(data: dict[str, pd.DataFrame]) -> None:
    proposals_df = data["proposals"]
    customers_df = data["customers"]
    decisions = st.session_state["snh_proposal_decisions"]

    # お客様ロック中は対面ショーケース固定
    if st.session_state["snh_client_lock"]:
        st.session_state["snh_catalog_submode"] = "live_showroom"
    else:
        sm1, sm2 = st.columns(2)
        if sm1.button(
            "✉️ 営業セレクト：お客様メール送付カタログ作成",
            use_container_width=True,
            type="primary" if st.session_state["snh_catalog_submode"] == "email_builder" else "secondary",
        ):
            st.session_state["snh_catalog_submode"] = "email_builder"
            st.rerun()
        if sm2.button(
            "📱 対面商談：お客様お披露目ビュー（緑帯＆ロック対応）",
            use_container_width=True,
            type="primary" if st.session_state["snh_catalog_submode"] == "live_showroom" else "secondary",
        ):
            st.session_state["snh_catalog_submode"] = "live_showroom"
            st.rerun()

    submode = st.session_state["snh_catalog_submode"]

    # -----------------------------------------------------------------
    # サブモードA: 営業セレクト＆メール送付用カタログスタジオ
    # -----------------------------------------------------------------
    if submode == "email_builder":
        st.markdown(
            """
            <div class="catalog-banner">
              <div style="font-size:0.85rem; letter-spacing:0.10em; opacity:0.9;">SALES CATALOG STUDIO ｜ 営業セレクト ＆ メール送付パック</div>
              <div style="font-size:1.65rem; font-weight:900; margin-top:4px;">✉️ お客様専用・提案カタログ作成スタジオ</div>
              <div style="font-size:0.9rem; margin-top:4px; opacity:0.95;">
                提案したい企画を選ぶだけで、メール添付用HTMLカタログ（印刷PDF対応）・まとめ画像PNG・送信メール文面の3点セットを10秒生成（原価・社内情報ゼロ）。
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # 左：送付先＆設定 ／ 右：企画セレクト
        set_col, pick_col = st.columns([1.25, 1.75])
        with set_col:
            st.markdown("#### 1️⃣ 送付先・価格表示ルール")
            cust_options = customers_df["得意先名"].tolist() + ["（手入力する）"]
            sel_cust = st.selectbox("宛先企業", cust_options, index=0)
            customer_name = (
                st.text_input("宛先企業名（手入力）", value="〇〇商事株式会社")
                if sel_cust == "（手入力する）"
                else sel_cust
            )
            buyer_name = st.text_input("ご担当者様名", value="商品部 バイヤーご担当者")
            sales_rep = st.text_input("自社営業担当", value="旭電機化成 営業部 佐藤")
            catalog_title = st.text_input("カタログ表紙タイトル", value="2027年春 先行・防災＆暮らし便利グッズご提案")
            price_mode = st.radio(
                "💰 お客様への価格表示ルール（原価・粗利は絶対非表示）",
                list(PRICE_MODE_LABELS.keys()),
                format_func=lambda k: PRICE_MODE_LABELS[k],
            )
            greeting = st.text_area(
                "表紙・メール冒頭のひとこと挨拶",
                value="春先の新生活・防災見直しシーズンに向け、御社売り場に合いそうな未発売・先行企画を厳選いたしました。\nまずはビジュアルと企画概要をご一覧いただけますと幸いです。",
                height=90,
            )

        with pick_col:
            st.markdown("#### 2️⃣ 今回お客様へ送る企画を選択")
            q1, q2, q3 = st.columns(3)
            if q1.button("🔥 優先・展開中のみ選択", use_container_width=True):
                st.session_state["snh_starred_proposals"] = [
                    pid for pid, d in decisions.items()
                    if d.get("action") in (
                        "🔥 優先提案（営業一斉展開）",
                        "🛒 生協・通販ルートへ展開",
                        "📦 ECテスト出品へ回す",
                    )
                ]
                st.rerun()
            if q2.button("✅ 全企画を選択", use_container_width=True):
                st.session_state["snh_starred_proposals"] = proposals_df["企画ID"].tolist()
                st.rerun()
            if q3.button("🧹 選択をクリア", use_container_width=True):
                st.session_state["snh_starred_proposals"] = []
                st.rerun()

            for _, row in proposals_df.iterrows():
                pid = row["企画ID"]
                act = decisions.get(pid, {}).get("action", "🕒 未決定（要検討）")
                checked = pid in st.session_state["snh_starred_proposals"]
                label = f"[{pid}] {row['企画名']}  （{act} ／ 上代¥{int(row['想定上代']):,}）"
                new_val = st.checkbox(label, value=checked, key=f"mail_pick_{pid}")
                if new_val and pid not in st.session_state["snh_starred_proposals"]:
                    st.session_state["snh_starred_proposals"].append(pid)
                elif not new_val and pid in st.session_state["snh_starred_proposals"]:
                    st.session_state["snh_starred_proposals"].remove(pid)

        clean_items = build_secret_catalog_items(
            proposals_df, st.session_state["snh_starred_proposals"], price_mode=price_mode
        )

        st.divider()
        if not clean_items:
            st.warning("送付する企画を1件以上チェックしてください。")
            return

        # 3点セット出力エリア
        st.markdown(f"#### 3️⃣ メール送付用 3点セット出力（選択中：{len(clean_items)}企画・原価/社内情報ゼロ検証済）")
        html_str = build_customer_catalog_html(
            customer_name=customer_name,
            buyer_name=buyer_name,
            sales_rep=sales_rep,
            catalog_title=catalog_title,
            greeting=greeting,
            clean_items=clean_items,
        )
        mail_subject, mail_body = build_proposal_email_text(
            customer_name=customer_name,
            buyer_name=buyer_name,
            sales_rep=sales_rep,
            catalog_title=catalog_title,
            greeting=greeting,
            clean_items=clean_items,
        )

        dl1, dl2, dl3 = st.columns(3)
        with dl1:
            st.download_button(
                "📄 ① 添付用HTMLデジタルカタログを保存",
                data=html_str.encode("utf-8"),
                file_name=f"提案カタログ_{customer_name}_{datetime.now().strftime('%Y%m%d')}.html",
                mime="text/html",
                use_container_width=True,
                type="primary",
            )
            st.caption("※1ファイル完結。お客様PC/スマホでそのまま閲覧・PDF印刷OK")
        with dl2:
            if st.button("🖼️ ② 本文/LINE貼付用『まとめPNG』を生成", use_container_width=True):
                st.session_state["snh_catalog_digest_png"] = build_catalog_digest_png(
                    customer_name=customer_name,
                    catalog_title=catalog_title,
                    clean_items=clean_items,
                )
            if st.session_state.get("snh_catalog_digest_png"):
                st.download_button(
                    "⬇️ まとめカタログPNGを保存",
                    data=st.session_state["snh_catalog_digest_png"],
                    file_name=f"提案カタログ一覧_{customer_name}_{datetime.now().strftime('%Y%m%d')}.png",
                    mime="image/png",
                    use_container_width=True,
                )
        with dl3:
            st.info("✉️ ③ 下の件名＆本文をコピーして①を添付すれば10秒で送信完了！")

        if st.session_state.get("snh_catalog_digest_png"):
            with st.expander("🖼️ 生成されたまとめカタログPNGプレビュー", expanded=True):
                st.image(st.session_state["snh_catalog_digest_png"], width=680)

        with st.expander("✉️ ③ そのまま使えるご提案メール（件名・本文コピペ）", expanded=True):
            st.markdown("**件名**")
            st.code(mail_subject, language=None)
            st.markdown("**本文**")
            st.code(mail_body, language=None)

        st.markdown("#### 👀 お客様に届くカタログ内容のプレビュー（企画提案シート画像付き）")
        pcols = st.columns(2)
        for idx, item in enumerate(clean_items):
            with pcols[idx % 2]:
                with st.container(border=True):
                    st.image(build_proposal_sheet_preview_png(item), use_container_width=True)
                    st.markdown(f"**No.{idx + 1:02d}　{item['企画名']}**　`{item['企画ID']}`")
                    st.caption(f"「{item['キャッチコピー']}」")
        return

    # -----------------------------------------------------------------
    # サブモードB: 対面商談・お客様お披露目ビュー（緑帯＆端末ロック）
    # -----------------------------------------------------------------
    clean_items = build_secret_catalog_items(
        proposals_df, st.session_state["snh_starred_proposals"], price_mode="retail_only"
    )

    st.markdown(
        """
        <div class="catalog-banner">
          <div style="font-size:0.85rem; letter-spacing:0.12em; opacity:0.9;">SPECIAL PREVIEW ｜ 未発売・先行企画ご提案カタログ</div>
          <div style="font-size:1.75rem; font-weight:900; margin-top:4px;">✨ シークレット企画カタログ（対面お披露目モード）</div>
          <div style="font-size:0.92rem; margin-top:4px; opacity:0.95;">
            ※本画面はお客様専用クリーンビューです（社内原価・粗利・他社情報は物理的に一切読み込みません）。
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    top_c1, top_c2 = st.columns([3, 2])
    with top_c1:
        guest_name = st.text_input("ご商談先名（お客様表示用）", value="〇〇様（バイヤーご担当者様）")
    with top_c2:
        st.write("")
        lock_now = st.toggle(
            "🔒 お客様端末ロック（上部社内メニューを隠す）",
            value=st.session_state["snh_client_lock"],
            help="iPad等をお客様に手渡す前にONにすると、新聞や裏データ画面への誤タップを防ぎます。",
        )
        if lock_now != st.session_state["snh_client_lock"]:
            st.session_state["snh_client_lock"] = lock_now
            st.rerun()

    if not clean_items:
        st.info("現在カタログに陳列されている企画がありません。社内画面で企画を選択してください。")
        return

    cols = st.columns(2)
    for idx, item in enumerate(clean_items):
        pid = item["企画ID"]
        hearted = pid in st.session_state["snh_buyer_hearts"]
        sampled = pid in st.session_state["snh_buyer_samples"]
        with cols[idx % 2]:
            with st.container(border=True):
                st.image(build_proposal_sheet_preview_png(item), use_container_width=True)
                st.markdown(
                    f"""
                    <div style="margin-top:6px;">
                      <span class="tag-pill" style="background:#ecfdf5; color:#047857;">{item['カテゴリ']}</span>
                      <span class="tag-pill" style="background:#f1f5f9; color:#334155;">先行企画 #{pid}</span>
                    </div>
                    <div style="font-size:1.18rem; font-weight:900; color:#0f172a; margin:6px 0 4px 0;">
                      {item['企画名']}
                    </div>
                    <div style="font-size:0.92rem; color:#065f46; font-weight:700; margin-bottom:6px;">
                      「{item['キャッチコピー']}」
                    </div>
                    <div style="font-size:0.86rem; color:#334155; line-height:1.5; margin-bottom:8px;">
                      <b>おすすめ売り場：</b>{item['想定売り場']}<br>
                      <b>参考上代イメージ：</b>¥{item['想定上代']:,}（税別）
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
                bc1, bc2 = st.columns(2)
                with bc1:
                    if st.button(
                        "❤️ 商品化希望済み" if hearted else "🤍 これ商品化してほしい！",
                        key=f"heart_{pid}",
                        use_container_width=True,
                        type="primary" if hearted else "secondary",
                    ):
                        if hearted:
                            st.session_state["snh_buyer_hearts"].remove(pid)
                        else:
                            st.session_state["snh_buyer_hearts"].append(pid)
                        st.rerun()
                with bc2:
                    if st.button(
                        "📦 サンプル依頼済み" if sampled else "📋 サンプル相談したい",
                        key=f"sample_{pid}",
                        use_container_width=True,
                    ):
                        if sampled:
                            st.session_state["snh_buyer_samples"].remove(pid)
                        else:
                            st.session_state["snh_buyer_samples"].append(pid)
                        st.rerun()

    st.divider()
    st.markdown(f"#### 💌 {guest_name} のリクエスト一覧（そのまま商談後フォローに直結）")
    selected_ids = sorted(set(st.session_state["snh_buyer_hearts"]) | set(st.session_state["snh_buyer_samples"]))
    if not selected_ids:
        st.caption("気になる企画の「🤍 これ商品化してほしい！」または「📋 サンプル相談したい」をタップしてください。")
    else:
        item_map = {x["企画ID"]: x for x in clean_items}
        lines = [f"【シークレット企画カタログ リクエスト控え】 {guest_name} ({datetime.now().strftime('%Y/%m/%d')})"]
        for pid in selected_ids:
            if pid not in item_map:
                continue
            marks = []
            if pid in st.session_state["snh_buyer_hearts"]:
                marks.append("❤️商品化希望")
            if pid in st.session_state["snh_buyer_samples"]:
                marks.append("📦サンプル相談")
            lines.append(f"- [{pid}] {item_map[pid]['企画名']}（参考上代目安 ¥{item_map[pid]['想定上代']:,}） → {' / '.join(marks)}")
        st.code("\n".join(lines), language=None)


def main() -> None:
    st.set_page_config(
        page_title="週刊 アサヒスポーツ × 商機ハンター（ダミー1号機）",
        page_icon="🗞️",
        layout="wide",
    )
    _init_session_state()
    _inject_styles()
    data = _get_cached_dummy_data()

    # お客様端末ロック中は社内ナビを完全非表示にする
    if not st.session_state["snh_client_lock"]:
        st.caption("🧪 100%架空ダミーデータ試作1号機（本番 app.py・実データとは完全独立）")
        nav1, nav2, nav3 = st.columns(3)
        if nav1.button(
            "🗞️ 1段目：週刊 アサヒスポーツ（1面）",
            use_container_width=True,
            type="primary" if st.session_state["snh_stage"] == "news" else "secondary",
        ):
            st.session_state["snh_stage"] = "news"
            st.rerun()
        if nav2.button(
            "🔍 2段目：商機ハンター調査ボード",
            use_container_width=True,
            type="primary" if st.session_state["snh_stage"] == "hunter" else "secondary",
        ):
            st.session_state["snh_stage"] = "hunter"
            st.rerun()
        if nav3.button(
            f"✨ 3段目：シークレット企画カタログ（{len(st.session_state['snh_starred_proposals'])}件）",
            use_container_width=True,
            type="primary" if st.session_state["snh_stage"] == "catalog" else "secondary",
        ):
            st.session_state["snh_stage"] = "catalog"
            st.rerun()
        st.write("")
    else:
        st.session_state["snh_stage"] = "catalog"

    stage = st.session_state["snh_stage"]
    if stage == "news":
        _render_stage_1_newspaper(data)
    elif stage == "hunter":
        _render_stage_2_hunter(data)
    else:
        _render_stage_3_secret_catalog(data)
        if st.session_state["snh_client_lock"]:
            st.write("")
            if st.button("🔓 ロック解除して社内メニューへ戻る", key="unlock_client_mode"):
                st.session_state["snh_client_lock"] = False
                st.rerun()


if __name__ == "__main__":
    main()
