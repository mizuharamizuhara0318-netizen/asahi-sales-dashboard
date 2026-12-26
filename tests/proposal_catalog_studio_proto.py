# -*- coding: utf-8 -*-
"""
セレクトショップ風 企画＆OEM提案カタログスタジオ v2（完全体ダミー試作）
========================================================================
100%架空ダミーデータ専用の独立プロトタイプ（本番 app.py・実データとは完全分離）。
起動コマンド:
    python -m streamlit run tests/proposal_catalog_studio_proto.py --server.port 8506
"""
from __future__ import annotations

import base64
import html as _html
import io
import json
import math
import os
import re
from datetime import datetime
from typing import Any

import pandas as pd
import streamlit as st
from PIL import Image, ImageDraw, ImageFont

# =========================================================================
# 1. 定数・タグ定義・フォント解決
# =========================================================================
DEPT_OPTIONS = ["共通", "1課", "2課"]
CHANNEL_OPTIONS = ["Amazon・EC", "生協", "量販", "法人・防災"]
# 既存 views/proposals_view.py と完全一致するステータス＆ポイント体系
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

FONT_BOLD = [
    r"C:\Windows\Fonts\YuGothB.ttc",
    r"C:\Windows\Fonts\meiryob.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
]
FONT_REG = [
    r"C:\Windows\Fonts\YuGothM.ttc",
    r"C:\Windows\Fonts\meiryo.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
]


def _load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for p in (FONT_BOLD if bold else FONT_REG):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def _wrap(text: str, max_chars: int) -> list[str]:
    out: list[str] = []
    for para in str(text).split("\n"):
        s = para
        while len(s) > max_chars:
            out.append(s[:max_chars])
            s = s[max_chars:]
        if s or not out:
            out.append(s)
    return out


# =========================================================================
# 2. 100%架空ダミーデータ（企画12件・OEM2案・特価3品・得意先4社・送付履歴）
# =========================================================================
def generate_dummy_studio_data() -> dict[str, Any]:
    customers = {
        "北関東コープ生活協同組合": {
            "業態": "生協",
            "掛率": 0.96,
            "担当": "商品部 バイヤー",
            "重点カテゴリ": ["防災セット", "防災ライト", "介護・安全", "収納雑貨"],
            "類似社ヒットID": ["PR-2501", "PR-2502", "PR-2506"],
        },
        "みどりホームセンター": {
            "業態": "量販",
            "掛率": 0.94,
            "担当": "日用品バイヤー",
            "重点カテゴリ": ["防災ライト", "車載防災", "収納雑貨", "防犯・安全"],
            "類似社ヒットID": ["PR-2502", "PR-2503", "PR-2506"],
        },
        "あおばライフECショップ": {
            "業態": "Amazon・EC",
            "掛率": 0.92,
            "担当": "EC企画担当",
            "重点カテゴリ": ["防災セット", "防災ライト", "車載防災", "防災トイレ"],
            "類似社ヒットID": ["PR-2504", "PR-2508", "PR-2509"],
        },
        "さくら防災ソリューション": {
            "業態": "法人・防災",
            "掛率": 0.95,
            "担当": "法人企画部",
            "重点カテゴリ": ["防災セット", "防災トイレ", "防災ライト"],
            "類似社ヒットID": ["PR-2509", "PR-2501", "PR-2508"],
        },
    }

    proposals = [
        {
            "企画ID": "PR-2501", "企画名": "ペット同伴避難コンパクト防災7点セット", "提案年月": "2025-09",
            "提案者": "佐藤", "進捗": "採用・商品化", "原本社外OK": False, "推しポイント": "粗利40%超・法人1社でリピート好調の横展開鉄板",
            "カテゴリ": "防災セット", "区分": "未発売企画", "MOQ目安": "300セット〜",
            "部署": "1課", "販路": ["生協", "法人・防災"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 1480, "標準下代": 2480, "想定上代": 4980, "ピックアップ回数": 7, "最終提案日": "2026-12-20", "更新経過日": 6,
            "社内メモ": "法人1社でテスト好調。生協春号のペット特集に横展開推奨。",
            "キャッチ": "愛犬・愛猫とすぐ逃げられる、玄関A4スリム防災ポーチ。",
            "特長": "防水A4ポーチ／折りたたみ給水ボウル／消臭袋／迷子札カード／LEDライト／保温シート",
            "カラー": "#0f766e", "背景": "#ecfdf5", "アイコン": "PET",
        },
        {
            "企画ID": "PR-2502", "企画名": "冷蔵庫にピタッ！停電自動点灯マグネットライト", "提案年月": "2025-11",
            "提案者": "鈴木", "進捗": "ヒット商品化", "原本社外OK": True, "推しポイント": "既存金型流用で初期費用ゼロ・粗利47%の稼ぎ頭",
            "カテゴリ": "防災ライト", "区分": "定番派生", "MOQ目安": "即納可（定番）",
            "部署": "1課", "販路": ["生協", "量販"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 390, "標準下代": 740, "想定上代": 1580, "ピックアップ回数": 9, "最終提案日": "2026-12-24", "更新経過日": 2,
            "社内メモ": "Amazon検索急伸。既存筐体流用で初期金型ゼロ。",
            "キャッチ": "普段はキッチンの常夜灯、停電した瞬間にパッと自動点灯。",
            "特長": "強力マグネット／停電感知センサー／単4電池3本／取り外して懐中電灯",
            "カラー": "#1d4ed8", "背景": "#eff6ff", "アイコン": "LIGHT",
        },
        {
            "企画ID": "PR-2503", "企画名": "車中泊・渋滞立ち往生レスキューBOX（座席下9cm）", "提案年月": "2025-10",
            "提案者": "高橋", "進捗": "原価・仕様検討", "原本社外OK": False, "推しポイント": "部材B切替で原価-55円、下代1,400円切り圏内",
            "カテゴリ": "車載防災", "区分": "未発売企画", "MOQ目安": "500個〜",
            "部署": "2課", "販路": ["Amazon・EC", "量販"], "動き": "🔧 改良・原価見直し", "再浮上月": None,
            "想定原価": 840, "標準下代": 1450, "想定上代": 2980, "ピックアップ回数": 4, "最終提案日": "2026-10-12", "更新経過日": 75,
            "社内メモ": "凝固剤B＋白無地箱へ切替で原価-55円、下代1,400円切り可能。",
            "キャッチ": "大雪・渋滞のもしもに。運転席の下に収まる高さ9cmの安心。",
            "特長": "携帯トイレ5回／目隠しポンチョ／静音アルミ毛布／緊急脱出ライト／カイロ",
            "カラー": "#b45309", "背景": "#fffbeb", "アイコン": "CAR",
        },
        {
            "企画ID": "PR-2504", "企画名": "くすみカラー「本棚に飾れる」おしゃれ防災缶", "提案年月": "2026-01",
            "提案者": "田中", "進捗": "サンプル確認", "原本社外OK": False, "推しポイント": "中身すべて定番在庫・帯変更だけで3月新生活狙い",
            "カテゴリ": "防災セット", "区分": "未発売企画", "MOQ目安": "200缶〜",
            "部署": "2課", "販路": ["Amazon・EC", "量販", "生協"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 680, "標準下代": 1280, "想定上代": 2680, "ピックアップ回数": 6, "最終提案日": "2026-12-22", "更新経過日": 4,
            "社内メモ": "中身はすべて自社定番在庫。円筒缶＋帯変更だけで3月新生活にドンピシャ。",
            "キャッチ": "いかにも防災に見えない。一人暮らしの玄関・本棚に馴染む防災缶。",
            "特長": "くすみベージュ＆グレージュ／ミニLED／静音シート／携帯トイレ／圧縮タオル",
            "カラー": "#7c3aed", "背景": "#f5f3ff", "アイコン": "STYLE",
        },
        {
            "企画ID": "PR-2505", "企画名": "大文字・押しやすい 介護＆見守りキーホルダーライト", "提案年月": "2025-08",
            "提案者": "佐藤", "進捗": "採用・商品化", "原本社外OK": True, "推しポイント": "通販初回300個即完・粗利54%のシニア向け鉄板",
            "カテゴリ": "介護・安全", "区分": "定番派生", "MOQ目安": "即納可（定番）",
            "部署": "1課", "販路": ["生協", "法人・防災"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 220, "標準下代": 480, "想定上代": 1080, "ピックアップ回数": 5, "最終提案日": "2026-12-10", "更新経過日": 16,
            "社内メモ": "通販1社で初回300個完売。シニア層向け生協カタログ最有力。",
            "キャッチ": "暗い鍵穴もひと目で照らす。手袋でも押せる大型ボタン＆ホイッスル。",
            "特長": "大型押しボタン／高輝度白色LED／防犯ホイッスル内蔵／見やすい大文字台紙",
            "カラー": "#047857", "背景": "#ecfdf5", "アイコン": "CARE",
        },
        {
            "企画ID": "PR-2506", "企画名": "紐カッター内蔵 省スペース段ボールストッカー", "提案年月": "2026-02",
            "提案者": "鈴木", "進捗": "営業預かり", "原本社外OK": False, "推しポイント": "既存工場相乗りで小ロットOK・SNSバズ要素あり",
            "カテゴリ": "収納雑貨", "区分": "未発売企画", "MOQ目安": "300台〜",
            "部署": "共通", "販路": ["Amazon・EC", "生協", "量販"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 560, "標準下代": 980, "想定上代": 2180, "ピックアップ回数": 8, "最終提案日": "2026-12-25", "更新経過日": 1,
            "社内メモ": "既存ストッカー工場で相乗り生産可能。SNSバズ要素あり。",
            "キャッチ": "置いたまま紐を通して10秒結束。通販ダンボールの悩みを一掃。",
            "特長": "安全カバー付き紐カッター／キャスター付き／スリム幅16cm／約15枚収納",
            "カラー": "#0369a1", "背景": "#f0f9ff", "アイコン": "HOME",
        },
        {
            "企画ID": "PR-2507", "企画名": "置くだけ3秒 冷蔵庫の鮮度キープ抗菌トレー", "提案年月": "2025-06",
            "提案者": "高橋", "進捗": "市場調査中", "原本社外OK": False, "推しポイント": "梅雨〜夏前の食中毒対策で5月商戦に毎年刺さる",
            "カテゴリ": "キッチン雑貨", "区分": "未発売企画", "MOQ目安": "1000枚〜",
            "部署": "1課", "販路": ["生協", "量販"], "動き": "⏸️ 季節待ち", "再浮上月": 5,
            "想定原価": 195, "標準下代": 390, "想定上代": 880, "ピックアップ回数": 2, "最終提案日": "2026-10-15", "更新経過日": 72,
            "社内メモ": "梅雨〜夏前の食中毒対策シーズン（5月〜）に向けて3月に再提案予定。",
            "キャッチ": "野菜室・チルド室に敷くだけ。結露を抑えてシャキッと長持ち。",
            "特長": "抗菌加工樹脂／丸洗いOK／カット調整ライン入り／2枚組",
            "カラー": "#0d9488", "背景": "#f0fdfa", "アイコン": "FRESH",
        },
        {
            "企画ID": "PR-2508", "企画名": "ソーラー＆USB両対応 折りたたみランタンMini", "提案年月": "2025-12",
            "提案者": "田中", "進捗": "上長確認", "原本社外OK": False, "推しポイント": "厚さ2.5cmでAmazon小型FBA枠・利益率◎",
            "カテゴリ": "防災ライト", "区分": "未発売企画", "MOQ目安": "500個〜",
            "部署": "2課", "販路": ["Amazon・EC", "法人・防災"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 590, "標準下代": 1120, "想定上代": 2480, "ピックアップ回数": 6, "最終提案日": "2026-12-19", "更新経過日": 7,
            "社内メモ": "厚さ2.5cmに折りたためる。Amazon FBA小型サイズ枠に収まり利益率◎。",
            "キャッチ": "ポケットに入る厚さ2.5cm。太陽でもUSBでも充電できる万能ライト。",
            "特長": "重さ98g超軽量／3段階調光＋点滅SOS／生活防水IPX4／吊り下げフック付",
            "カラー": "#ea580c", "背景": "#fff7ed", "アイコン": "SOLAR",
        },
        {
            "企画ID": "PR-2509", "企画名": "静音タイプ 非常用トイレ凝固剤50回スリムBOX", "提案年月": "2026-03",
            "提案者": "佐藤", "進捗": "ヒット商品化", "原本社外OK": True, "推しポイント": "A4本棚サイズで法人オフィス備蓄の決定版",
            "カテゴリ": "防災トイレ", "区分": "定番派生", "MOQ目安": "即納可（定番）",
            "部署": "共通", "販路": ["法人・防災", "生協", "Amazon・EC"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 920, "標準下代": 1580, "想定上代": 3280, "ピックアップ回数": 11, "最終提案日": "2026-12-26", "更新経過日": 0,
            "社内メモ": "OEM部材パズル最主力。A4本棚サイズで法人オフィス備蓄に大好評。",
            "キャッチ": "A4ファイルサイズで本棚にスッキリ。消臭・抗菌50回分の安心備蓄。",
            "特長": "15年長期保存凝固剤／透けない黒処理袋50枚／防臭外袋付／日本語図解ガイド",
            "カラー": "#334155", "背景": "#f8fafc", "アイコン": "TOILET",
        },
        {
            "企画ID": "PR-2510", "企画名": "ネック冷却＆カイロ 2WAYオールシーズンリング", "提案年月": "2025-05",
            "提案者": "田中", "進捗": "原価・仕様検討", "原本社外OK": False, "推しポイント": "4月猛暑商戦向け・PSE認証クリアで即展開可",
            "カテゴリ": "季節家電", "区分": "未発売企画", "MOQ目安": "1000個〜",
            "部署": "2課", "販路": ["量販", "Amazon・EC"], "動き": "⏸️ 季節待ち", "再浮上月": 4,
            "想定原価": 780, "標準下代": 1380, "想定上代": 2980, "ピックアップ回数": 1, "最終提案日": "2026-08-05", "更新経過日": 143,
            "社内メモ": "猛暑商戦の4月商談向け。バッテリー安全認証の確認待ち。",
            "キャッチ": "夏はひんやり、冬はじんわり。1年中使える首掛け温冷ギア。",
            "特長": "USB-C充電／冷却＆温熱切替／静音設計／軽量160g",
            "カラー": "#0284c7", "背景": "#f0f9ff", "アイコン": "COOL",
        },
        {
            "企画ID": "PR-2511", "企画名": "子ども用 ランドセル側面ワンタッチ防犯ブザー", "提案年月": "2025-11",
            "提案者": "鈴木", "進捗": "サンプル確認", "原本社外OK": False, "推しポイント": "新入学シーズン定番・ピン抜け防止で差別化",
            "カテゴリ": "防犯・安全", "区分": "未発売企画", "MOQ目安": "500個〜",
            "部署": "1課", "販路": ["量販", "生協"], "動き": "🔧 改良・原価見直し", "再浮上月": None,
            "想定原価": 260, "標準下代": 520, "想定上代": 1180, "ピックアップ回数": 3, "最終提案日": "2026-10-18", "更新経過日": 69,
            "社内メモ": "入学シーズン向け。誤作動防止ピンの耐久テスト再実施中。",
            "キャッチ": "ピンが抜け切らない安心設計。夜間も光るLED付き大音量95dB。",
            "特長": "95dB大音量／LED点滅ライト／生活防水／ベルト固定バックル付",
            "カラー": "#db2777", "背景": "#fdf2f8", "アイコン": "SAFE",
        },
        {
            "企画ID": "PR-2512", "企画名": "旧型アロマ卓上ミスト加湿器（花柄限定）", "提案年月": "2024-10",
            "提案者": "高橋", "進捗": "見送り", "原本社外OK": False, "推しポイント": "後継USBモデルへ移行済み（通常非表示）",
            "カテゴリ": "季節家電", "区分": "アーカイブ", "MOQ目安": "生産終了",
            "部署": "2課", "販路": ["量販"], "動き": "🗃️ 見送り", "再浮上月": None,
            "想定原価": 620, "標準下代": 980, "想定上代": 1980, "ピックアップ回数": 0, "最終提案日": "-", "更新経過日": 180,
            "社内メモ": "後継USBモデルへ移行のため見送り確定（通常ギャラリー非表示）。",
            "キャッチ": "デスク周りを優しく潤すコンパクトミスト加湿器。",
            "特長": "USB給電／オートオフ機能／静音超音波式",
            "カラー": "#64748b", "背景": "#f1f5f9", "アイコン": "OLD",
        },
    ]

    oem_sets = [
        {
            "セットID": "OEM-A",
            "セット名": "A案：コスパ重視・基本防災7点セット（A4スリム箱）",
            "コンセプト": "初回導入・大量配布向け。必要最低限をムダなくA4サイズへ凝縮。",
            "セット数量目安": 300,
            "包材工賃送料": 280,
            "構成品": [
                {"品名": "非常用トイレ凝固剤（10回分）", "個数": 1, "原価": 240, "下代": 420},
                {"品名": "アルミ保温ブランケット", "個数": 1, "原価": 130, "下代": 260},
                {"品名": "LEDコンパクトライト", "個数": 1, "原価": 320, "下代": 580},
                {"品名": "反射ベルト付きホイッスル", "個数": 1, "原価": 85, "下代": 190},
            ],
            "保管目安": "A4縦×厚さ6cm（本棚・ロッカー収納可）",
            "想定上代": 3980,
        },
        {
            "セットID": "OEM-B",
            "セット名": "B案：充実ファミリー安心10点セット（持ち出しリュック）",
            "コンセプト": "生協・法人福利厚生向け。明かり・トイレ・防寒の3大不安を完全カバー。",
            "セット数量目安": 100,
            "包材工賃送料": 450,
            "構成品": [
                {"品名": "非常用トイレ凝固剤（30回分）", "個数": 1, "原価": 620, "下代": 1080},
                {"品名": "手回し充電ラジオライトDX", "個数": 1, "原価": 1150, "下代": 1950},
                {"品名": "静音アルミブランケット", "個数": 2, "原価": 150, "下代": 300},
                {"品名": "防水A4緊急ドキュメントポーチ", "個数": 1, "原価": 240, "下代": 520},
            ],
            "保管目安": "撥水デイパック（幅30×高42×奥行14cm）",
            "想定上代": 8980,
        },
    ]

    # Chapter 3：在庫限りシークレット特価（滞留在庫ダミー3品）
    secret_specials = [
        {
            "特価ID": "SPC-501",
            "商品名": "アロマ香る携帯ミニ扇風機（在庫限りモデル）",
            "原価": 540,
            "特価下代": 640,
            "参考上代": 2200,
            "在庫目安": 1800,
            "コメント": "倉庫棚卸し前の数量限定ご奉仕価格。夏前スポット販促や景品に最適！",
        },
        {
            "特価ID": "SPC-502",
            "商品名": "大判レジャー保冷トート25L（ブルー）",
            "原価": 610,
            "特価下代": 720,
            "参考上代": 2480,
            "在庫目安": 1200,
            "コメント": "500mlペット12本収納の大容量。生協・量販の特価チラシ目玉に◎",
        },
        {
            "特価ID": "SPC-503",
            "商品名": "卓上USB加湿ボトル（陶器調・ホワイト）",
            "原価": 490,
            "特価下代": 580,
            "参考上代": 1980,
            "在庫目安": 950,
            "コメント": "デスク周りで人気の静音タイプ。在庫一掃の特別単価です。",
        },
    ]

    # かぶり防止用の初期送付履歴（北関東コープへ12/10にPR-2505を提案済み、というリアル演出）
    initial_sent_history = [
        {"customer": "北関東コープ生活協同組合", "proposal_ids": ["PR-2505"], "date": "2026-12-10"},
        {"customer": "みどりホームセンター", "proposal_ids": ["PR-2502"], "date": "2026-12-15"},
    ]

    return {
        "customers": customers,
        "proposals": proposals,
        "oem_sets": oem_sets,
        "secret_specials": secret_specials,
        "sent_history": initial_sent_history,
    }


# =========================================================================
# 3. 純粋ロジック（おすすめ順・15秒ピッチ・JPEG圧縮・双方向HTML・かぶり防止）
# =========================================================================
def compute_customer_match(item: dict[str, Any], customer_info: dict[str, Any]) -> tuple[int, str]:
    """提案先会社の業態・重点カテゴリ・類似社ヒットから相性スコアと1行理由チップを返す。"""
    score = 50 + min(20, int(item.get("ピックアップ回数", 0)) * 2)
    reason = ""
    pid = item.get("企画ID", "")
    if pid in customer_info.get("類似社ヒットID", []):
        score += 32
        reason = "🎯 類似社ヒット"
    elif customer_info.get("業態") in item.get("販路", []):
        score += 22
        reason = f"🎯 {customer_info.get('業態')}ドンピシャ"
    if item.get("カテゴリ") in customer_info.get("重点カテゴリ", []):
        score += 12
        if not reason:
            reason = "🎯 得意ジャンル一致"
    if item.get("動き") == "🔥 優先提案":
        score += 10
    if not reason and int(item.get("ピックアップ回数", 0)) >= 7:
        reason = "🔥 現場人気上位"
    return score, reason


def get_last_sent_date_map(sent_history: list[dict[str, Any]], customer_name: str) -> dict[str, str]:
    """指定会社へ過去に送付した企画ID -> 最終送付日(MM/DD) の辞書を返す。"""
    out: dict[str, str] = {}
    for rec in sent_history:
        if rec.get("customer") != customer_name:
            continue
        dt = str(rec.get("date", ""))
        short_dt = dt[5:].replace("-", "/") if len(dt) >= 10 else dt
        for pid in rec.get("proposal_ids", []):
            if pid not in out or dt > out[pid]:
                out[pid] = short_dt
    return out


def record_catalog_sent(
    sent_history: list[dict[str, Any]],
    proposals: list[dict[str, Any]],
    customer_name: str,
    picked_ids: list[str],
    today_str: str,
) -> int:
    """送付履歴への追記＋ピックアップ回数加算を同時に行う。"""
    if not picked_ids:
        return 0
    sent_history.append({"customer": customer_name, "proposal_ids": list(picked_ids), "date": today_str})
    updated = 0
    picked_set = set(picked_ids)
    for p in proposals:
        if p["企画ID"] in picked_set:
            p["ピックアップ回数"] = int(p.get("ピックアップ回数", 0)) + 1
            p["最終提案日"] = today_str
            p["更新経過日"] = 0
            updated += 1
    return updated


def build_15sec_pitch(item: dict[str, Any], customer_name: str, customer_info: dict[str, Any]) -> str:
    """他課の企画でもすぐ語れる『バイヤーへの15秒切り出しトーク（3行メモ）』を自動生成する。"""
    biz = customer_info.get("業態", "貴社")
    opener_map = {
        "生協": f"「{customer_name}様のカタログ紙面・組合員様向けに、パッと見て便利さが伝わる先行企画をお持ちしました。」",
        "量販": f"「{customer_name}様の季節エンド棚で回転を取りやすい、パッケージ訴求の強い企画をご案内します。」",
        "Amazon・EC": f"「ECでの検索トレンドが急伸しているジャンルで、サイズ・配送効率まで考え抜いた企画です。」",
        "法人・防災": f"「法人様の備蓄更新・配布ニーズに直結する、省スペース＆実用特化の企画をお持ちしました。」",
    }
    opener = opener_map.get(biz, f"「{customer_name}様の売り場に合いそうな先行企画をご案内します。」")
    return (
        f"① 切り出し：{opener}\n"
        f"② コア訴求：「{item['企画名']}」— {item['キャッチ']}\n"
        f"③ クロージング：「参考上代 ¥{int(item['想定上代']):,}（{item['MOQ目安']}）です。まずは現物サンプルをご覧になりませんか？」"
    )


def build_proposal_visual_png(item: dict[str, Any], width: int = 640, height: int = 400) -> bytes:
    """原本1ページPNG風のビジュアル画像を生成（原価・粗利・社内メモ・推しポイントは一切描画しない）。"""
    img = Image.new("RGB", (width, height), "#ffffff")
    draw = ImageDraw.Draw(img)
    sx, sy = width / 640.0, height / 400.0

    def sc(x: float, y: float) -> tuple[int, int]:
        return int(round(x * sx)), int(round(y * sy))

    theme = str(item.get("カラー", "#047857"))
    bg = str(item.get("背景", "#ecfdf5"))

    f_tag = _load_font(max(11, int(14 * sx)), bold=True)
    f_icon = _load_font(max(16, int(28 * sx)), bold=True)
    f_title = _load_font(max(14, int(23 * sx)), bold=True)
    f_catch = _load_font(max(11, int(16 * sx)), bold=True)
    f_body = _load_font(max(10, int(14 * sx)), bold=False)
    f_price = _load_font(max(12, int(18 * sx)), bold=True)

    draw.rectangle([*sc(0, 0), *sc(220, 400)], fill=bg)
    draw.rectangle([*sc(0, 0), *sc(220, 46)], fill=theme)
    draw.text(sc(16, 13), f"{item.get('カテゴリ', '')}", font=f_tag, fill="#ffffff")

    # 左ビジュアルボックス（抽出実物商品写真があれば白背景で美しく自動合成！）
    draw.rounded_rectangle([*sc(22, 68), *sc(198, 256)], radius=int(14 * sx), fill="#ffffff", outline=theme, width=max(2, int(3 * sx)))
    custom_img_bytes = item.get("カスタム画像bytes")
    pasted_custom = False
    if custom_img_bytes:
        try:
            cim = Image.open(io.BytesIO(custom_img_bytes))
            if cim.mode in ("RGBA", "LA") or (cim.mode == "P" and "transparency" in cim.info):
                cbg = Image.new("RGB", cim.size, (255, 255, 255))
                cim_rgba = cim.convert("RGBA")
                cbg.paste(cim_rgba, mask=cim_rgba.split()[3])
                cim = cbg
            else:
                cim = cim.convert("RGB")
            box_w = max(20, int(round(160 * sx)))
            box_h = max(20, int(round(172 * sy)))
            cim.thumbnail((box_w, box_h), Image.Resampling.LANCZOS)
            px = int(round(22 * sx)) + (int(round(176 * sx)) - cim.width) // 2
            py = int(round(68 * sy)) + (int(round(188 * sy)) - cim.height) // 2
            img.paste(cim, (px, py))
            pasted_custom = True
        except Exception:
            pasted_custom = False
    if not pasted_custom:
        draw.rounded_rectangle([*sc(36, 86), *sc(184, 198)], radius=int(10 * sx), fill=bg)
        draw.text(sc(58, 124), str(item.get("アイコン", "NEW")), font=f_icon, fill=theme)
        draw.text(sc(42, 212), "企画提案シート", font=f_tag, fill=theme)
        draw.text(sc(42, 232), f"#{item.get('企画ID', '')}", font=f_body, fill="#64748b")

    draw.rounded_rectangle([*sc(22, 276), *sc(198, 376)], radius=int(10 * sx), fill="#ffffff", outline="#e2e8f0", width=1)
    draw.text(sc(34, 290), str(item.get("区分", "先行企画")), font=f_tag, fill=theme)
    draw.text(sc(34, 316), "ロット目安：", font=f_body, fill="#64748b")
    draw.text(sc(34, 338), str(item.get("MOQ目安", "応相談"))[:12], font=f_tag, fill="#0f172a")

    draw.text(sc(242, 16), f"PROPOSAL SHEET  ｜  {item.get('企画ID', '')}", font=f_body, fill="#94a3b8")
    ry = 48
    for ln in _wrap(str(item.get("企画名", "")), 16)[:2]:
        draw.text(sc(242, ry), ln, font=f_title, fill="#0f172a")
        ry += 32

    ry += 8
    draw.rounded_rectangle([*sc(242, ry), *sc(618, ry + 56)], radius=int(8 * sx), fill=bg)
    cy = ry + 8
    for ln in _wrap(f"「{item.get('キャッチ', '')}」", 22)[:2]:
        draw.text(sc(254, cy), ln, font=f_catch, fill=theme)
        cy += 22

    ry += 72
    draw.text(sc(242, ry), "FEATURES / 主なポイント", font=f_tag, fill="#475569")
    ry += 24
    feats = [f.strip() for f in str(item.get("特長", "")).split("／") if f.strip()]
    for ft in feats[:4]:
        draw.text(sc(246, ry), f"● {ft[:22]}", font=f_body, fill="#334155")
        ry += 24

    draw.line([*sc(242, 336), *sc(618, 336)], fill="#e2e8f0", width=1)
    if "ご提案下代" in item:
        draw.text(
            sc(242, 350),
            f"御社下代 ¥{int(item['ご提案下代']):,} ／ 上代 ¥{int(item.get('想定上代', 0)):,}",
            font=f_price,
            fill="#b91c1c",
        )
    elif "想定上代" in item:
        draw.text(sc(242, 352), f"参考上代イメージ：¥{int(item['想定上代']):,}（税別）", font=f_price, fill="#0f172a")
    else:
        draw.text(sc(242, 354), "※ご要望ロット・仕様に合わせて個別お見積りいたします", font=f_body, fill="#64748b")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def compress_image_to_jpeg_b64(img_bytes: bytes, max_width: int = 1200, quality: int = 82) -> tuple[str, int]:
    """
    HTMLメール添付軽量化のため幅 max_width 以下・JPEG へ圧縮してBase64返却。
    透過PNG（RGBA / LA / 透過パレットP）は白キャンバスへ合成して黒塗り事故を完全防止する。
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
        new_h = int(round(im.height * (max_width / im.width)))
        im = im.resize((max_width, new_h), Image.Resampling.LANCZOS)
    out = io.BytesIO()
    im.save(out, format="JPEG", quality=quality, optimize=True)
    raw = out.getvalue()
    return base64.b64encode(raw).decode("ascii"), len(raw)


def get_proposal_points(status: str) -> int:
    """既存 views/proposals_view.py と完全一致するポイント（1/10/25/50pt）を返す。"""
    return int(PROPOSAL_POINT_MAP.get(str(status), 1))


# =========================================================================
# 3.5 企画書 Excel / PDF 抽出 ＆ AI風クリーン加工エンジン（社外秘自動検閲）
# =========================================================================
INTERNAL_SECRET_PATTERNS = [
    "原価", "仕入", "粗利", "利益率", "工場", "メーカー名", "中国工場", "見積単価",
    "FOB", "CIF", "EXW", "下代率", "掛率", "社内", "稟議", "歩留", "不良率", "金型代",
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


def _is_secret_line(text: str) -> bool:
    low = str(text or "").strip()
    if not low:
        return True
    return any(pat.lower() in low.lower() for pat in INTERNAL_SECRET_PATTERNS)


def _ai_polish_proposal_fields(
    filename: str,
    raw_lines: list[str],
    extracted_img_bytes: bytes | None,
    proposer: str = "水原",
    seq_no: int = 1,
) -> tuple[dict[str, Any], list[str]]:
    """
    企画書Excel/PDFから抽出した生テキストを、社外秘検閲＋AI風キャッチ・特長・販路自動整形する。
    戻り値: (スタジオ用企画dict, 自動カットした社外秘ログ)
    """
    redacted_logs: list[str] = []
    clean_lines: list[str] = []
    detected_retail = 1980
    detected_cost = 580
    detected_wholesale = 1080
    detected_title = ""

    base_name = os.path.splitext(os.path.basename(filename))[0]
    base_name = re.sub(r"^(商品提案[_\-\s]*|提案書[_\-\s]*|\d{6,8}[_\-\s]*)", "", base_name).strip()

    for ln in raw_lines:
        s = re.sub(r"\s+", " ", str(ln or "")).strip()
        if len(s) < 2:
            continue
        # 上代候補の拾い上げ
        m_ret = re.search(r"(?:参考上代|上代|売価|希望小売)[^0-9]{0,6}([0-9,]{3,6})", s)
        if m_ret:
            try:
                v = int(m_ret.group(1).replace(",", ""))
                if 100 <= v <= 100_000:
                    detected_retail = v
            except Exception:
                pass
        # 原価は社内管理用に内部のみ取り込み、社外テキストからは必ず検閲除外
        if _is_secret_line(s):
            m_cost = re.search(r"(?:原価|仕入)[^0-9]{0,6}([0-9,]{2,6})", s)
            if m_cost:
                try:
                    vc = int(m_cost.group(1).replace(",", ""))
                    if 10 <= vc <= 50_000:
                        detected_cost = vc
                        detected_wholesale = int(round(vc / 0.55 / 10) * 10)
                except Exception:
                    pass
            redacted_logs.append(s[:40])
            continue

        # タイトル候補（見出しラベル付き or 先頭付近のちょうど良い長さの行）
        m_title = re.search(r"(?:商品名|企画名|品名|タイトル)[：:\s]+(.+)", s)
        if m_title and not detected_title:
            detected_title = m_title.group(1).strip()[:32]
            continue
        if not detected_title and 5 <= len(s) <= 28 and not re.match(r"^[\d¥円/,\.\-\s]+$", s):
            detected_title = s
            continue

        if s not in clean_lines and len(s) <= 60:
            clean_lines.append(s)

    title = detected_title or base_name or f"新規企画アイテム #{seq_no}"

    # カテゴリ・販路の自動推論
    joined_all = f"{title} {' '.join(clean_lines)}"
    category = "生活便利"
    for cat_name, kws in CATEGORY_KEYWORDS:
        if any(k in joined_all for k in kws):
            category = cat_name
            break

    channels: list[str] = []
    if any(k in joined_all for k in ["生協", "コープ", "シニア", "介護", "キッチン", "防災"]):
        channels.append("生協")
    if any(k in joined_all for k in ["Amazon", "EC", "通販", "コンパクト", "スリム", "防災"]):
        channels.append("Amazon・EC")
    if any(k in joined_all for k in ["量販", "ホームセンター", "ドラッグ", "エンド", "売場"]):
        channels.append("量販")
    if any(k in joined_all for k in ["法人", "備蓄", "防災", "オフィス", "自治体"]):
        channels.append("法人・防災")
    if not channels:
        channels = ["生協", "量販"]

    # キャッチコピー＆特長4点の自動整形
    if clean_lines:
        catch = clean_lines[0][:44]
        feats_src = clean_lines[1:5] if len(clean_lines) > 1 else clean_lines[:4]
    else:
        catch = f"売り場でパッと伝わる、{category}ジャンルの注目先行企画。"
        feats_src = [f"{category}ニーズに対応", "わかりやすい日本語パッケージ想定", "サンプル確認・仕様調整可"]

    feats_str = "／".join(re.sub(r"^[・●◆■\-\d\.\)\s]+", "", f)[:24] for f in feats_src if f.strip())
    if not feats_str:
        feats_str = f"{category}向け注目企画／仕様・パッケージ調整可"

    theme_map = {
        "防災セット": ("#0f766e", "#ecfdf5", "BOUSAI"),
        "防災ライト": ("#1d4ed8", "#eff6ff", "LIGHT"),
        "防災トイレ": ("#334155", "#f8fafc", "TOILET"),
        "防犯・安全": ("#db2777", "#fdf2f8", "SAFE"),
        "介護・安全": ("#047857", "#ecfdf5", "CARE"),
        "収納雑貨": ("#0369a1", "#f0f9ff", "HOME"),
        "季節家電": ("#0284c7", "#f0f9ff", "SEASON"),
        "キッチン雑貨": ("#0d9488", "#f0fdfa", "KITCH"),
    }
    color_hex, bg_hex, icon_txt = theme_map.get(category, ("#047857", "#ecfdf5", "NEW"))

    item: dict[str, Any] = {
        "企画ID": f"IMP-{datetime.now().strftime('%m%d')}-{seq_no:02d}",
        "企画名": title,
        "提案年月": datetime.now().strftime("%Y-%m"),
        "提案者": proposer,
        "進捗": "提案中" if "提案中" in PROGRESS_OPTIONS else "営業預かり",
        "原本社外OK": False,
        "推しポイント": f"企画書『{os.path.basename(filename)[:14]}』から自動加工・{channels[0]}向け",
        "カテゴリ": category,
        "区分": "企画書取込",
        "MOQ目安": "応相談（サンプル可）",
        "部署": "共通",
        "販路": channels[:3],
        "動き": "🔥 優先提案",
        "再浮上月": None,
        "想定原価": detected_cost,
        "標準下代": detected_wholesale,
        "想定上代": detected_retail,
        "ピックアップ回数": 1,
        "最終提案日": datetime.now().strftime("%Y-%m-%d"),
        "更新経過日": 0,
        "社内メモ": f"元ファイル：{os.path.basename(filename)}（社外秘ワード {len(redacted_logs)}件を自動カット済）",
        "キャッチ": catch,
        "特長": feats_str,
        "カラー": color_hex,
        "背景": bg_hex,
        "アイコン": icon_txt,
        "カスタム画像bytes": extracted_img_bytes,
        "原本プレビューPNG": extracted_img_bytes,
    }
    return item, redacted_logs


def extract_proposal_from_excel_bytes(
    filename: str, file_bytes: bytes, proposer: str = "水原", seq_no: int = 1
) -> tuple[dict[str, Any], list[str]]:
    """openpyxl で企画書Excelから最大面積の商品写真とセルテキストを抽出し、AI風クリーン加工する。"""
    raw_lines: list[str] = []
    best_img_bytes: bytes | None = None
    best_area = 0

    try:
        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        ws = wb.active
        # 1) テキスト抽出（上45行・左20列を走査）
        for row in ws.iter_rows(min_row=1, max_row=45, min_col=1, max_col=20, values_only=True):
            vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
            if not vals:
                continue
            # 「見出し: 値」が横並びの場合は結合して文脈保持
            if len(vals) == 2 and len(vals[0]) <= 10:
                raw_lines.append(f"{vals[0]}: {vals[1]}")
            else:
                raw_lines.extend(vals)

        # 2) 画像抽出（ロゴ等の極小画像を除外し最大面積の商品写真を自動取得）
        for img_obj in getattr(ws, "_images", []):
            try:
                raw_b = img_obj._data()
                pil_im = Image.open(io.BytesIO(raw_b))
                area = pil_im.width * pil_im.height
                if pil_im.width >= 80 and pil_im.height >= 80 and area > best_area:
                    best_area = area
                    best_img_bytes = raw_b
            except Exception:
                continue
    except Exception as exc:
        raw_lines.append(f"Excel読込メモ: {exc}")

    return _ai_polish_proposal_fields(filename, raw_lines, best_img_bytes, proposer=proposer, seq_no=seq_no)


def extract_proposal_from_pdf_bytes(
    filename: str, file_bytes: bytes, proposer: str = "水原", seq_no: int = 1
) -> tuple[dict[str, Any], list[str]]:
    """PDF企画書から1ページ画像（PyMuPDF導入時）およびテキストを抽出し、AI風クリーン加工する。"""
    raw_lines: list[str] = []
    page_png: bytes | None = None

    try:
        import fitz  # PyMuPDF

        doc = fitz.open(stream=file_bytes, filetype="pdf")
        if len(doc) > 0:
            page = doc[0]
            pix = page.get_pixmap(dpi=140)
            page_png = pix.tobytes("png")
            txt = page.get_text("text") or ""
            raw_lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
        doc.close()
    except Exception:
        # PyMuPDF 未導入環境でもフォールバックでファイル名からクリーン枠生成
        raw_lines = []

    return _ai_polish_proposal_fields(filename, raw_lines, page_png, proposer=proposer, seq_no=seq_no)


def build_dummy_raw_excel_sheet_png(item: dict[str, Any], proposer: str = "水原") -> bytes:
    """
    Before比較用：社内でよくある『原価・粗利・工場名・社内メモが混在した提案Excelシート』を
    リアルなExcelグリッド（A〜E列・1〜13行）＆社外秘の赤枠ハイライト付きで描画する。
    """
    W, H = 760, 480
    img = Image.new("RGB", (W, H), "#ffffff")
    draw = ImageDraw.Draw(img)

    f_bar = _load_font(15, bold=True)
    f_hdr = _load_font(13, bold=True)
    f_cell = _load_font(14, bold=False)
    f_bold = _load_font(15, bold=True)
    f_warn = _load_font(12, bold=True)

    # Excel風グリーンタイトルバー
    draw.rectangle([0, 0, W, 34], fill="#1d6f42")
    draw.text((14, 8), f"Excel  ｜  202612_商品提案_{item['企画ID']}_{proposer}.xlsx  [原本・未加工]", font=f_bar, fill="#ffffff")

    # 列ヘッダー A〜E
    col_x = [0, 36, 170, 430, 580, W]
    col_names = ["", "A", "B", "C", "D"]
    draw.rectangle([0, 34, W, 58], fill="#f1f5f9")
    for i in range(1, 5):
        draw.line([col_x[i], 34, col_x[i], H], fill="#cbd5e1", width=1)
        draw.text((col_x[i] + 50, 39), col_names[i], font=f_hdr, fill="#475569")

    # 行グリッド 1〜13
    row_h = 32
    y0 = 58
    for r in range(14):
        y = y0 + r * row_h
        draw.line([0, y, W, y], fill="#cbd5e1", width=1)
        if r < 13:
            draw.rectangle([0, y, 36, y + row_h], fill="#f1f5f9", outline="#cbd5e1")
            draw.text((10, y + 8), str(r + 1), font=f_hdr, fill="#64748b")

    margin = round((int(item["標準下代"]) - int(item["想定原価"])) / max(1, int(item["標準下代"])) * 100.0, 1)
    rows_data = [
        ("企画書タイトル", f"【社内提案書】{item['企画名'][:22]}", False),
        ("起案者 / 年月", f"起案：{proposer}　／　{item['提案年月']}　（{item['進捗']}）", False),
        ("カテゴリ / 販路", f"{item['カテゴリ']}（想定：{' / '.join(item['販路'])}）", False),
        ("参考上代", f"¥{int(item['想定上代']):,}（税別）", False),
        ("想定原価(社外秘)", f"¥{int(item['想定原価']):,}（中国協力工場見積・FOB）", True),
        ("標準下代 / 粗利率", f"下代 ¥{int(item['標準下代']):,}　／　想定粗利率 {margin}%", True),
        ("社内推しメモ", f"{item['推しポイント'][:26]}", True),
        ("社内検討コメント", f"{item['社内メモ'][:26]}", True),
        ("商品キャッチ案", f"{item['キャッチ'][:26]}", False),
        ("仕様・特長メモ", f"{item['特長'][:28]}", False),
        ("ロット目安", f"{item['MOQ目安']}（金型・帯調整は要相談）", False),
    ]

    for idx, (k, v, is_secret) in enumerate(rows_data):
        ry = y0 + idx * row_h
        draw.rectangle([37, ry + 1, 169, ry + row_h - 1], fill="#f8fafc")
        draw.text((44, ry + 8), k, font=f_hdr, fill="#991b1b" if is_secret else "#334155")
        if is_secret:
            # 社外秘セルを淡い赤背景＋赤枠でハイライト
            draw.rectangle([171, ry + 1, 579, ry + row_h - 1], fill="#fef2f2", outline="#ef4444", width=2)
            draw.text((178, ry + 8), v, font=f_cell, fill="#991b1b")
            draw.rectangle([502, ry + 5, 574, ry + 26], fill="#dc2626")
            draw.text((518, ry + 8), "社外秘", font=f_warn, fill="#ffffff")
        else:
            draw.text((178, ry + 8), v, font=f_bold if idx == 0 else f_cell, fill="#0f172a")

    # 右側 D列に雑に貼られたExcel画像枠を再現
    draw.rectangle([590, y0 + 12, W - 12, y0 + 220], fill="#f8fafc", outline="#64748b", width=2)
    draw.rectangle([604, y0 + 28, W - 26, y0 + 160], fill=item.get("背景", "#ecfdf5"), outline=item.get("カラー", "#047857"), width=2)
    draw.text((624, y0 + 76), str(item.get("アイコン", "PHOTO")), font=_load_font(22, bold=True), fill=item.get("カラー", "#047857"))
    draw.text((602, y0 + 174), "貼付商品画像（生）", font=f_hdr, fill="#475569")
    draw.text((602, y0 + 194), "※書式バラバラ", font=f_warn, fill="#64748b")

    # 下部注記
    draw.rectangle([37, y0 + 11 * row_h + 4, W - 10, H - 8], fill="#fffbeb", outline="#f59e0b", width=1)
    draw.text((48, y0 + 11 * row_h + 14), "【注意】原本Excelのまま送ると、赤枠の「原価・工場名・粗利率・社内メモ」がお客様に丸見えになります", font=f_hdr, fill="#92400e")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def calc_oem_set_summary(oem_set: dict[str, Any], customer_rate: float = 1.0) -> dict[str, Any]:
    item_cost = sum(int(x["原価"]) * int(x["個数"]) for x in oem_set["構成品"])
    item_sell = sum(int(round(int(x["下代"]) * customer_rate)) * int(x["個数"]) for x in oem_set["構成品"])
    misc = int(oem_set.get("包材工賃送料", 0))
    total_cost = item_cost + misc
    total_sell = item_sell + misc
    profit = total_sell - total_cost
    margin_pct = round(profit / max(1, total_sell) * 100.0, 1)
    return {
        "total_cost": total_cost,
        "total_sell": total_sell,
        "profit": profit,
        "margin_pct": margin_pct,
        "item_count": sum(int(x["個数"]) for x in oem_set["構成品"]),
    }


def build_clean_hybrid_catalog_payload(
    proposals: list[dict[str, Any]],
    selected_prop_ids: list[str],
    prop_comments: dict[str, str],
    oem_sets: list[dict[str, Any]],
    selected_oem_ids: list[str],
    price_mode: str,
    customer_rate: float = 1.0,
    secret_specials: list[dict[str, Any]] | None = None,
    selected_special_ids: list[str] | None = None,
) -> dict[str, list[dict[str, Any]]]:
    """
    お客様へ渡す3章ハイブリッドカタログ専用の物理的クリーン変換（ホワイトリスト方式）。
    原価・粗利・社内メモ・社内推しポイント・提案者・進捗・部署・動き・ピックアップ回数を一切通さない。
    """
    prop_map = {p["企画ID"]: p for p in proposals}
    clean_props: list[dict[str, Any]] = []
    for pid in selected_prop_ids:
        p = prop_map.get(pid)
        if not p:
            continue
        row: dict[str, Any] = {
            "企画ID": str(p["企画ID"]),
            "企画名": str(p["企画名"]),
            "カテゴリ": str(p["カテゴリ"]),
            "区分": str(p["区分"]),
            "MOQ目安": str(p["MOQ目安"]),
            "キャッチ": str(p["キャッチ"]),
            "特長": str(p["特長"]),
            "カラー": str(p["カラー"]),
            "背景": str(p["背景"]),
            "アイコン": str(p["アイコン"]),
            "カスタム画像bytes": p.get("カスタム画像bytes"),
            "営業コメント": str(prop_comments.get(pid, "")).strip(),
        }
        if price_mode in ("retail_only", "with_wholesale"):
            row["想定上代"] = int(p["想定上代"])
        if price_mode == "with_wholesale":
            row["ご提案下代"] = int(round(int(p["標準下代"]) * customer_rate))
        clean_props.append(row)

    oem_map = {s["セットID"]: s for s in oem_sets}
    clean_oems: list[dict[str, Any]] = []
    for sid in selected_oem_ids:
        s = oem_map.get(sid)
        if not s:
            continue
        summary = calc_oem_set_summary(s, customer_rate=customer_rate)
        o_row: dict[str, Any] = {
            "セットID": str(s["セットID"]),
            "セット名": str(s["セット名"]),
            "コンセプト": str(s["コンセプト"]),
            "セット数量目安": int(s["セット数量目安"]),
            "保管目安": str(s["保管目安"]),
            "構成リスト": [f"{c['品名']} × {int(c['個数'])}" for c in s["構成品"]],
            "点数合計": summary["item_count"],
        }
        if price_mode in ("retail_only", "with_wholesale"):
            o_row["想定上代"] = int(s["想定上代"])
        if price_mode == "with_wholesale":
            o_row["一式ご提案下代"] = summary["total_sell"]
        clean_oems.append(o_row)

    clean_specials: list[dict[str, Any]] = []
    if secret_specials and selected_special_ids:
        sp_map = {x["特価ID"]: x for x in secret_specials}
        for spid in selected_special_ids:
            sp = sp_map.get(spid)
            if not sp:
                continue
            clean_specials.append(
                {
                    "特価ID": str(sp["特価ID"]),
                    "商品名": str(sp["商品名"]),
                    "特価下代": int(sp["特価下代"]),
                    "参考上代": int(sp["参考上代"]),
                    "在庫目安": int(sp["在庫目安"]),
                    "コメント": str(sp["コメント"]),
                }
            )

    return {"proposals": clean_props, "oem_sets": clean_oems, "specials": clean_specials}


def build_hybrid_catalog_html(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_payload: dict[str, list[dict[str, Any]]],
    reply_email: str = "sales@example.co.jp",
    size_limit_bytes: int = 2_000_000,
) -> tuple[str, int]:
    """
    3章ハイブリッドHTMLカタログ（プログレッシブ『📖 縦スクロール ⇄ 📱 ページめくりスライド』切替付）
    ・初期表示は縦スクロール（iPhoneメール/LINE等のJS無効簡易ビューアでも全ページ閲覧100%保証）
    ・Safari/Chromeでは上部ボタンで CSS scroll-snap-type: x mandatory ＋ 100dvh ＋ safe-area スライドへ切替
    ・2MB超過時は max_width=960, quality=75 へ自動1段再圧縮（メール添付セーフティ）
    ・mailto: 改行は Outlook でも崩れない \r\n 統一
    """
    esc = _html.escape
    today = datetime.now().strftime("%Y年%m月%d日")
    clean_props = clean_payload.get("proposals", [])
    clean_oems = clean_payload.get("oem_sets", [])
    clean_specials = clean_payload.get("specials", [])

    def _render_with_quality(img_max_w: int, img_q: int) -> str:
        slides_html: list[str] = []

        # スライド0：表紙
        slides_html.append(
            f"""
            <section class="slide-page">
              <header class="cover">
                <div class="eyebrow">SPECIAL PROPOSAL BOOK ｜ 発行日：{today} ｜ 担当：{esc(sales_rep)}</div>
                <h1>{esc(catalog_title)}</h1>
                <div class="to">{esc(customer_name)}　{esc(buyer_name)} 様</div>
                <div class="msg">{esc(greeting)}</div>
                <div class="cover-toc">
                  収録内容：企画ピックアップ {len(clean_props)}点
                  {" ／ オリジナルセット " + str(len(clean_oems)) + "案" if clean_oems else ""}
                  {" ／ 限定シークレット特価 " + str(len(clean_specials)) + "品" if clean_specials else ""}
                </div>
              </header>
            </section>
            """
        )

        # Chapter 1：各企画を1ページ（スクロール時は自然な縦並び、スライド時は1枚1画面）
        for idx, item in enumerate(clean_props, 1):
            raw_png = build_proposal_visual_png(item, width=960, height=600)
            b64_jpg, _ = compress_image_to_jpeg_b64(raw_png, max_width=img_max_w, quality=img_q)
            if "ご提案下代" in item:
                p_html = f"<div class='price'>御社ご提案下代：<strong>¥{int(item['ご提案下代']):,}</strong>（税別）<span> ／ 参考上代 ¥{int(item.get('想定上代', 0)):,}</span></div>"
            elif "想定上代" in item:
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
                      <span class="pill soft">{esc(item['区分'])} ｜ {esc(item['MOQ目安'])}</span>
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

        # Chapter 2：OEMオリジナルセット案
        for o in clean_oems:
            items_li = "".join(f"<li>{esc(x)}</li>" for x in o["構成リスト"])
            if "一式ご提案下代" in o:
                op_html = f"<div class='price'>一式ご提案下代：<strong>¥{int(o['一式ご提案下代']):,}</strong>（税別）<span> ／ 想定上代 ¥{int(o.get('想定上代', 0)):,}</span></div>"
            elif "想定上代" in o:
                op_html = f"<div class='price'>参考上代イメージ：<strong>¥{int(o['想定上代']):,}</strong>（税別）</div>"
            else:
                op_html = "<div class='price'>一式価格：ご希望セット数に合わせて個別お見積り</div>"
            chk_val = esc(f"[{o['セットID']}] {o['セット名']}")
            slides_html.append(
                f"""
                <section class="slide-page">
                  <article class="oem-card">
                    <div class="ch-head">CHAPTER 02 ｜ 御社専用 オリジナルセットご提案</div>
                    <div class="card-meta">
                      <span class="num green">{esc(o['セットID'])}</span>
                      <span class="pill">オリジナルセット案（計{o['点数合計']}点構成）</span>
                      <span class="code">想定ロット：{o['セット数量目安']}セット〜</span>
                    </div>
                    <h3>{esc(o['セット名'])}</h3>
                    <p class="catch">{esc(o['コンセプト'])}</p>
                    <ul class="oem-list">{items_li}</ul>
                    <p class="storage">📦 保管サイズ目安：{esc(o['保管目安'])}</p>
                    {op_html}
                    <label class="reply-pick">
                      <input type="checkbox" class="pick-chk" value="{chk_val}" onchange="updateReplyBar()" />
                      <span>このセット案で相談・カスタマイズしたい</span>
                    </label>
                  </article>
                </section>
                """
            )

        # Chapter 3：シークレット特価枠
        for sp in clean_specials:
            chk_val = esc(f"[{sp['特価ID']}] {sp['商品名']}（特価¥{int(sp['特価下代']):,}）")
            slides_html.append(
                f"""
                <section class="slide-page">
                  <article class="sp-card">
                    <div class="ch-head red-head">CHAPTER 03 ｜ 今回限り・数量限定シークレット特価</div>
                    <div class="card-meta">
                      <span class="num red">在庫限り特価</span>
                      <span class="code">#{esc(sp['特価ID'])}</span>
                    </div>
                    <h3>{esc(sp['商品名'])}</h3>
                    <p class="feats">{esc(sp['コメント'])}</p>
                    <div class="sp-price">特別ご奉仕下代：<strong>¥{int(sp['特価下代']):,}</strong>（税別）<span> ／ 参考上代 ¥{int(sp['参考上代']):,} ／ 在庫目安 約{int(sp['在庫目安']):,}個</span></div>
                    <label class="reply-pick">
                      <input type="checkbox" class="pick-chk" value="{chk_val}" onchange="updateReplyBar()" />
                      <span>この特価枠について問い合わせる</span>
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

        return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{esc(catalog_title)} - {esc(customer_name)}様</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic UI", "Meiryo", "Hiragino Kaku Gothic ProN", sans-serif; background: #f8fafc; color: #0f172a; margin: 0; padding: 66px 14px calc(108px + env(safe-area-inset-bottom, 0px)) 14px; }}
  .mode-bar {{ position: fixed; top: 0; left: 0; right: 0; height: 52px; background: rgba(255,255,255,0.95); backdrop-filter: blur(8px); border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between; align-items: center; padding: 0 14px; z-index: 98; }}
  .mode-brand {{ font-size: 0.84rem; font-weight: 900; color: #065f46; letter-spacing: 0.04em; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 48%; }}
  .mode-btns {{ display: flex; align-items: center; gap: 6px; }}
  .mbtn {{ border: 1.5px solid #cbd5e1; background: #fff; color: #334155; border-radius: 999px; padding: 6px 12px; font-size: 0.8rem; font-weight: 800; cursor: pointer; }}
  .mbtn.active {{ background: #065f46; color: #fff; border-color: #065f46; }}
  .slide-nav {{ display: none; align-items: center; gap: 6px; }}
  .page-pill {{ font-size: 0.82rem; font-weight: 800; color: #0f172a; min-width: 48px; text-align: center; }}
  .deck {{ max-width: 960px; margin: 0 auto; }}
  .slide-page {{ margin-bottom: 18px; page-break-inside: avoid; }}

  /* 📱 スライドモード（JS有効時のみ body.slide-mode 付与でプログレッシブ起動） */
  body.slide-mode {{ padding: 52px 0 calc(84px + env(safe-area-inset-bottom, 0px)) 0; overflow: hidden; height: 100dvh; }}
  body.slide-mode .slide-nav {{ display: flex; }}
  body.slide-mode .deck {{
    max-width: none; width: 100vw; height: calc(100dvh - 136px - env(safe-area-inset-bottom, 0px));
    display: flex; flex-direction: row; overflow-x: auto; overflow-y: hidden;
    scroll-snap-type: x mandatory; scroll-behavior: smooth; -webkit-overflow-scrolling: touch;
  }}
  body.slide-mode .slide-page {{
    flex: 0 0 100vw; width: 100vw; height: 100%; overflow-y: auto;
    scroll-snap-align: start; scroll-snap-stop: always;
    margin: 0; padding: 14px 16px 24px 16px;
    display: flex; justify-content: center; align-items: flex-start;
  }}
  body.slide-mode .slide-page > * {{ width: 100%; max-width: 900px; }}

  .cover {{ background: linear-gradient(125deg, #065f46 0%, #0f766e 60%, #115e59 100%); color: #fff; border-radius: 16px; padding: 28px 30px; box-shadow: 0 12px 30px rgba(6,95,70,0.18); }}
  .cover .eyebrow {{ font-size: 0.82rem; letter-spacing: 0.12em; color: #a7f3d0; font-weight: 700; margin-bottom: 8px; }}
  .cover h1 {{ margin: 0 0 10px 0; font-size: 1.75rem; line-height: 1.3; }}
  .cover .to {{ font-size: 1.1rem; font-weight: 700; margin-bottom: 12px; color: #ecfdf5; }}
  .cover .msg {{ background: rgba(255,255,255,0.12); padding: 14px 16px; border-radius: 10px; line-height: 1.65; white-space: pre-wrap; font-size: 0.94rem; }}
  .cover-toc {{ margin-top: 14px; font-size: 0.86rem; color: #d1fae5; font-weight: 700; }}
  .ch-head {{ font-size: 0.74rem; font-weight: 900; letter-spacing: 0.14em; color: #047857; margin-bottom: 8px; }}
  .red-head {{ color: #b91c1c; }}
  .card, .oem-card, .sp-card {{ background: #fff; border-radius: 14px; padding: 18px 20px; border: 1px solid #e2e8f0; box-shadow: 0 4px 16px rgba(15,23,42,0.04); }}
  .oem-card {{ border: 1.5px solid #a7f3d0; }}
  .sp-card {{ border: 1.5px solid #fecaca; background: #fffafa; }}
  .card-meta {{ display: flex; gap: 6px; align-items: center; flex-wrap: wrap; margin-bottom: 6px; }}
  .num {{ background: #0f172a; color: #fff; font-size: 0.76rem; font-weight: 800; padding: 2px 10px; border-radius: 999px; }}
  .num.green {{ background: #047857; }}
  .num.red {{ background: #dc2626; }}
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
  .sp-price {{ background: #fef2f2; border: 1.5px solid #ef4444; border-radius: 8px; padding: 9px 12px; font-size: 0.94rem; color: #991b1b; margin-bottom: 10px; }}
  .oem-list {{ margin: 8px 0 10px 0; padding-left: 20px; line-height: 1.6; font-size: 0.9rem; color: #1e293b; }}
  .storage {{ font-size: 0.86rem; color: #475569; margin: 0 0 10px 0; }}
  .reply-pick {{ display: flex; align-items: center; gap: 8px; background: #f8fafc; border: 1.5px solid #cbd5e1; border-radius: 8px; padding: 10px 12px; cursor: pointer; font-weight: 700; font-size: 0.88rem; color: #0f172a; }}
  .reply-pick:hover {{ border-color: #059669; background: #ecfdf5; }}
  .reply-bar {{ position: fixed; left: 0; right: 0; bottom: 0; background: #0f172a; color: #fff; padding: 12px 16px calc(12px + env(safe-area-inset-bottom, 0px)) 16px; box-shadow: 0 -6px 24px rgba(15,23,42,0.22); display: flex; justify-content: center; align-items: center; gap: 10px; flex-wrap: wrap; z-index: 99; }}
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
  <main id="deck" class="deck">
    {"".join(slides_html)}
  </main>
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
      if (isSlide) {{ updatePageIndicator(); }}
    }}
    function updatePageIndicator() {{
      const w = Math.max(1, deckEl.clientWidth);
      const cur = Math.min(TOTAL_PAGES, Math.max(1, Math.round(deckEl.scrollLeft / w) + 1));
      document.getElementById("pageIndicator").textContent = cur + " / " + TOTAL_PAGES;
    }}
    function stepSlide(delta) {{
      const w = Math.max(1, deckEl.clientWidth);
      deckEl.scrollBy({{ left: delta * w, behavior: "smooth" }});
    }}
    deckEl.addEventListener("scroll", () => {{
      if (document.body.classList.contains("slide-mode")) {{ updatePageIndicator(); }}
    }}, {{ passive: true }});
    document.addEventListener("keydown", (e) => {{
      if (!document.body.classList.contains("slide-mode")) return;
      if (e.key === "ArrowRight") stepSlide(1);
      if (e.key === "ArrowLeft") stepSlide(-1);
    }});

    function buildBody(items) {{
      const NL = "\\r\\n";
      const lines = items.length ? items.map((x, i) => (i + 1) + ". " + x).join(NL) : "（全般的にお話を聞きたいです）";
      return CFG.salesRep + " 様" + NL + NL +
        "ご提案カタログ『" + CFG.title + "』を拝見しました。" + NL +
        "以下の企画について、サンプル・詳細お見積りをご相談希望です。" + NL + NL +
        lines + NL + NL +
        "よろしくお願いいたします。" + NL + CFG.customer + " " + CFG.buyer;
    }}
    function updateReplyBar() {{
      const checked = Array.from(document.querySelectorAll(".pick-chk:checked")).map(el => el.value);
      document.getElementById("pickCount").textContent = "選択中：" + checked.length + "件";
      const subj = "【ご返信・サンプル/見積相談】" + CFG.title + "（" + checked.length + "件希望）";
      const body = buildBody(checked);
      document.getElementById("mailtoLink").href =
        "mailto:" + encodeURIComponent(CFG.email) +
        "?subject=" + encodeURIComponent(subj) +
        "&body=" + encodeURIComponent(body);
    }}
    function copyReplyText() {{
      const checked = Array.from(document.querySelectorAll(".pick-chk:checked")).map(el => el.value);
      const body = buildBody(checked);
      if (navigator.clipboard) {{
        navigator.clipboard.writeText(body).then(() => alert("返信文をコピーしました！そのままメールやLINEへ貼り付けできます。"));
      }}
    }}
    updateReplyBar();
  </script>
</body>
</html>
"""

    html_doc = _render_with_quality(1200, 82)
    size_bytes = len(html_doc.encode("utf-8"))
    # 2MB超過セーフティ：自動で1段軽量圧縮（幅960px・品質75）
    if size_bytes > size_limit_bytes:
        html_doc = _render_with_quality(960, 75)
        size_bytes = len(html_doc.encode("utf-8"))
    return html_doc, size_bytes


def build_flipbook_catalog_html(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_payload: dict[str, list[dict[str, Any]]],
    reply_email: str = "sales@example.co.jp",
) -> str:
    """
    スマホ・タブレット商談に特化した『紙のカタログめくり専用ビューアHTML』。
    ・余分なUI・細かい文字を徹底削減（ビジュアル画像＋タイトル＋キャッチ1行＋価格＋♡のみ）
    ・指に吸い付く左右スワイプ（縦誤操作防止の角度判定＋軽いページターン演出）
    ・下部に親指で押しやすい ◀ ／ ドットインジケータ ／ ▶
    ・最終ページに ♡ 選択済みまとめ＆1タップ返信
    """
    esc = _html.escape
    today = datetime.now().strftime("%Y.%m.%d")
    clean_props = clean_payload.get("proposals", [])
    clean_oems = clean_payload.get("oem_sets", [])
    clean_specials = clean_payload.get("specials", [])

    pages: list[str] = []

    # Page 1: 表紙
    toc_parts = [f"厳選企画 {len(clean_props)}点"]
    if clean_oems:
        toc_parts.append(f"オリジナルセット {len(clean_oems)}案")
    if clean_specials:
        toc_parts.append(f"限定特価 {len(clean_specials)}品")
    pages.append(
        f"""
        <div class="page cover-page">
          <div class="cover-inner">
            <div class="c-eyebrow">SPECIAL CATALOG ｜ {today}</div>
            <div class="c-to">{esc(customer_name)} 様</div>
            <h1 class="c-title">{esc(catalog_title)}</h1>
            <p class="c-msg">{esc(greeting)}</p>
            <div class="c-toc">{" ／ ".join(toc_parts)}</div>
            <div class="c-swipe-hint">👈 左へスワイプ、または下の ▶ でページをめくる</div>
          </div>
        </div>
        """
    )

    # Chapter 1: 企画ページ（1枚＝1企画・超ミニマル）
    for idx, item in enumerate(clean_props, 1):
        raw_png = build_proposal_visual_png(item, width=960, height=600)
        b64_jpg, _ = compress_image_to_jpeg_b64(raw_png, max_width=1000, quality=80)
        if "ご提案下代" in item:
            p_chip = f"<div class='p-price'>御社下代 <strong>¥{int(item['ご提案下代']):,}</strong><span>（上代 ¥{int(item.get('想定上代', 0)):,}）</span></div>"
        elif "想定上代" in item:
            p_chip = f"<div class='p-price'>参考上代 <strong>¥{int(item['想定上代']):,}</strong><span>（税別）</span></div>"
        else:
            p_chip = "<div class='p-price soft'>ロットに応じて個別お見積り</div>"

        heart_label = esc(f"[{item['企画ID']}] {item['企画名']}")
        note_line = (
            f"<div class='p-note'>💬 {esc(item['営業コメント'])}</div>"
            if item.get("営業コメント")
            else ""
        )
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
                <div class="p-visual">
                  <img src="data:image/jpeg;base64,{b64_jpg}" alt="{esc(item['企画名'])}" draggable="false" />
                </div>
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

    # Chapter 2: OEMセットページ
    for o in clean_oems:
        items_li = "".join(f"<li>{esc(x)}</li>" for x in o["構成リスト"])
        if "一式ご提案下代" in o:
            op_chip = f"<div class='p-price'>一式下代 <strong>¥{int(o['一式ご提案下代']):,}</strong><span>（上代 ¥{int(o.get('想定上代', 0)):,}）</span></div>"
        elif "想定上代" in o:
            op_chip = f"<div class='p-price'>参考上代 <strong>¥{int(o['想定上代']):,}</strong><span>（税別）</span></div>"
        else:
            op_chip = "<div class='p-price soft'>ご希望セット数で個別お見積り</div>"
        heart_label = esc(f"[{o['セットID']}] {o['セット名']}")
        pages.append(
            f"""
            <div class="page item-page oem-theme">
              <div class="p-top">
                <div class="p-badges">
                  <span class="b-num green">{esc(o['セットID'])}</span>
                  <span class="b-cat">オリジナルセット（{o['点数合計']}点）</span>
                </div>
                <button type="button" class="heart-btn" data-label="{heart_label}" onclick="toggleHeart(this)" aria-label="気になる">♡</button>
              </div>
              <div class="oem-body">
                <h2 class="p-name">{esc(o['セット名'])}</h2>
                <p class="p-catch">{esc(o['コンセプト'])}</p>
                <ul class="oem-ul">{items_li}</ul>
                <div class="p-note">📦 保管目安：{esc(o['保管目安'])} ／ 想定ロット {o['セット数量目安']}セット〜</div>
              </div>
              <div class="p-info">{op_chip}</div>
            </div>
            """
        )

    # Chapter 3: シークレット特価ページ
    for sp in clean_specials:
        heart_label = esc(f"[{sp['特価ID']}] {sp['商品名']}（特価¥{int(sp['特価下代']):,}）")
        pages.append(
            f"""
            <div class="page item-page sp-theme">
              <div class="p-top">
                <div class="p-badges">
                  <span class="b-num red">限定特価</span>
                  <span class="b-cat">在庫約{int(sp['在庫目安']):,}個</span>
                </div>
                <button type="button" class="heart-btn" data-label="{heart_label}" onclick="toggleHeart(this)" aria-label="気になる">♡</button>
              </div>
              <div class="oem-body">
                <h2 class="p-name">{esc(sp['商品名'])}</h2>
                <p class="p-catch">{esc(sp['コメント'])}</p>
              </div>
              <div class="p-info">
                <div class="p-price red-price">特別下代 <strong>¥{int(sp['特価下代']):,}</strong><span>（参考上代 ¥{int(sp['参考上代']):,}）</span></div>
              </div>
            </div>
            """
        )

    # 最終ページ: ♡ピックアップまとめ＆1タップ返信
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
        f"<button type='button' class='dot{' active' if i == 0 else ''}' onclick='goTo({i})' aria-label='ページ{i+1}'></button>"
        for i in range(total)
    )
    js_cfg = json.dumps(
        {
            "email": reply_email,
            "customer": customer_name,
            "buyer": buyer_name,
            "salesRep": sales_rep,
            "title": catalog_title,
            "total": total,
        },
        ensure_ascii=False,
    )

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<style>
  * {{ box-sizing: border-box; -webkit-tap-highlight-color: transparent; }}
  html, body {{
    margin: 0; padding: 0; width: 100%; height: 100%;
    background: #0f172a; color: #0f172a;
    font-family: "Yu Gothic UI", "Meiryo", "Hiragino Kaku Gothic ProN", sans-serif;
    overflow: hidden; user-select: none;
  }}
  .stage {{
    width: 100%; height: calc(100% - 62px);
    display: flex; align-items: stretch; justify-content: center;
    padding: 8px 10px 4px 10px; position: relative; overflow: hidden;
  }}
  .track {{
    display: flex; width: 100%; height: 100%;
    transition: transform 0.34s cubic-bezier(0.22, 1, 0.36, 1);
    will-change: transform;
  }}
  .track.dragging {{ transition: none; }}
  .slide-slot {{
    flex: 0 0 100%; width: 100%; height: 100%;
    display: flex; align-items: stretch; justify-content: center;
    padding: 0 4px;
  }}
  /* 📱 スマホ既定：1ページにピタッと綺麗にまとまり、絶対にTOPが見切れない */
  .page {{
    width: 100%; max-width: 520px; height: 100%;
    background: #ffffff; border-radius: 16px;
    box-shadow: 0 14px 36px rgba(0,0,0,0.40), 0 0 0 1px rgba(255,255,255,0.08);
    display: flex; flex-direction: column; justify-content: flex-start;
    overflow-y: auto; overflow-x: hidden;
  }}
  .cover-page {{
    background: linear-gradient(145deg, #064e3b 0%, #0f766e 60%, #115e59 100%);
    color: #fff; justify-content: flex-start; padding: 24px 22px;
  }}
  .cover-inner, .sum-inner {{ margin-top: auto; margin-bottom: auto; width: 100%; }}
  .p-body-grid {{
    flex: 1 1 0; min-height: 0; display: flex; flex-direction: column; gap: 8px; overflow: hidden;
  }}
  .p-feats-pc {{ display: none; font-size: 1.02rem; color: #334155; line-height: 1.7; margin-bottom: 14px; }}

  /* 🖥️ PC大画面（860px以上）：PowerPoint 全画面スライドショー級（TOP見切れ絶対ゼロ） */
  @media (min-width: 860px) {{
    .stage {{ padding: 10px 20px 6px 20px; }}
    .page {{
      width: 97vw; max-width: 1580px; height: 100%;
      padding: 22px 34px !important; border-radius: 18px;
      overflow: hidden !important;
    }}
    .cover-page {{ padding: 40px 64px !important; overflow-y: auto !important; }}
    .c-eyebrow {{ font-size: 0.92rem !important; }}
    .c-to {{ font-size: 1.45rem !important; }}
    .c-title {{ font-size: 2.5rem !important; margin-bottom: 16px !important; }}
    .c-msg {{ font-size: 1.12rem !important; max-width: 880px; padding: 16px 20px !important; }}
    .c-toc {{ font-size: 1.0rem !important; }}
    .p-top {{ flex: 0 0 auto; margin-bottom: 12px !important; }}
    .b-num, .b-cat, .b-moq {{ font-size: 0.86rem !important; padding: 4px 13px !important; }}
    .heart-btn {{ width: 44px !important; height: 44px !important; font-size: 1.45rem !important; }}
    .p-body-grid {{
      flex: 1 1 0; min-height: 0; overflow: hidden;
      display: grid !important; grid-template-columns: 1.52fr 1fr; gap: 32px; align-items: center;
    }}
    .p-visual {{ width: 100%; height: 100%; min-height: 0; max-height: 100%; overflow: hidden; margin-bottom: 0 !important; }}
    .p-visual img {{ max-width: 100%; max-height: 100%; width: auto; height: auto; object-fit: contain; }}
    .p-info {{ max-height: 100%; overflow-y: auto; padding-right: 4px; }}
    .p-name {{ font-size: 1.78rem !important; margin-bottom: 10px !important; }}
    .p-catch {{ font-size: 1.14rem !important; margin-bottom: 14px !important; }}
    .p-feats-pc {{ display: block !important; }}
    .p-note {{ font-size: 0.94rem !important; padding: 9px 13px !important; }}
    .p-price {{ font-size: 1.18rem !important; padding: 12px 16px !important; }}
    .p-price strong {{ font-size: 1.55rem !important; }}
  }}
  .c-eyebrow {{ font-size: 0.78rem; letter-spacing: 0.16em; color: #a7f3d0; font-weight: 800; margin-bottom: 12px; }}
  .c-to {{ font-size: 1.05rem; font-weight: 700; color: #d1fae5; margin-bottom: 8px; }}
  .c-title {{ font-size: 1.65rem; font-weight: 900; line-height: 1.3; margin: 0 0 16px 0; }}
  .c-msg {{ background: rgba(255,255,255,0.12); padding: 14px 16px; border-radius: 12px; font-size: 0.92rem; line-height: 1.65; margin: 0 0 18px 0; white-space: pre-wrap; }}
  .c-toc {{ font-size: 0.86rem; font-weight: 700; color: #ecfdf5; margin-bottom: 24px; }}
  .c-swipe-hint {{ display: inline-block; background: rgba(255,255,255,0.18); padding: 8px 14px; border-radius: 999px; font-size: 0.82rem; font-weight: 700; }}

  .item-page {{ padding: 12px 14px 12px 14px; justify-content: space-between; }}
  .oem-theme {{ border-top: 6px solid #059669; }}
  .sp-theme {{ border-top: 6px solid #dc2626; background: #fffafa; }}
  .p-top {{ display: flex; justify-content: space-between; align-items: center; gap: 6px; flex-shrink: 0; margin-bottom: 6px; }}
  .p-badges {{ display: flex; align-items: center; gap: 5px; flex-wrap: wrap; }}
  .b-num {{ background: #0f172a; color: #fff; font-size: 0.72rem; font-weight: 900; padding: 2px 9px; border-radius: 999px; }}
  .b-num.green {{ background: #047857; }}
  .b-num.red {{ background: #dc2626; }}
  .b-cat {{ background: #ecfdf5; color: #047857; font-size: 0.72rem; font-weight: 800; padding: 2px 9px; border-radius: 999px; }}
  .b-moq {{ background: #f1f5f9; color: #475569; font-size: 0.70rem; font-weight: 700; padding: 2px 8px; border-radius: 999px; }}
  .heart-btn {{
    width: 38px; height: 38px; border-radius: 50%; border: 1.5px solid #cbd5e1;
    background: #fff; font-size: 1.25rem; line-height: 1; cursor: pointer;
    display: flex; align-items: center; justify-content: center; flex-shrink: 0;
    transition: transform 0.15s ease, background 0.15s ease;
  }}
  .heart-btn.on {{ background: #fef2f2; border-color: #ef4444; color: #ef4444; transform: scale(1.08); }}
  .p-visual {{
    flex: 1 1 0; min-height: 110px; display: flex; align-items: center; justify-content: center;
    background: #f8fafc; border-radius: 12px; overflow: hidden; margin-bottom: 4px; border: 1px solid #e2e8f0;
  }}
  .p-visual img {{ max-width: 100%; max-height: 100%; width: auto; height: auto; object-fit: contain; display: block; }}
  .p-info {{ flex-shrink: 0; }}
  .p-name {{ margin: 0 0 4px 0; font-size: 1.04rem; font-weight: 900; color: #0f172a; line-height: 1.25; }}
  .p-catch {{ margin: 0 0 6px 0; font-size: 0.84rem; color: #065f46; font-weight: 700; line-height: 1.38; }}
  .p-note {{ background: #f0fdf4; border-left: 3px solid #10b981; padding: 5px 9px; font-size: 0.78rem; color: #065f46; border-radius: 4px; margin-bottom: 6px; }}
  .p-price {{ background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 10px; padding: 7px 10px; font-size: 0.90rem; color: #92400e; text-align: center; }}
  .p-price strong {{ font-size: 1.12rem; }}
  .p-price span {{ font-size: 0.74rem; margin-left: 4px; }}
  .p-price.soft {{ background: #f8fafc; border-color: #cbd5e1; color: #475569; font-size: 0.84rem; }}
  .p-price.red-price {{ background: #fef2f2; border-color: #ef4444; color: #991b1b; }}
  .oem-body {{ flex: 1 1 auto; overflow-y: auto; padding: 4px 2px; min-height: 0; }}
  .oem-ul {{ margin: 8px 0 10px 0; padding-left: 20px; line-height: 1.6; font-size: 0.88rem; color: #1e293b; }}

  .summary-page {{ padding: 20px 18px; justify-content: center; }}
  .sum-ul {{ padding-left: 20px; margin: 10px 0 14px 0; line-height: 1.7; font-size: 0.9rem; color: #0f172a; max-height: 220px; overflow-y: auto; }}
  .sum-actions {{ display: flex; flex-direction: column; gap: 8px; }}
  .sum-btn {{ display: block; width: 100%; text-align: center; padding: 12px; border-radius: 12px; border: 1.5px solid #cbd5e1; background: #fff; color: #0f172a; font-size: 0.94rem; font-weight: 800; text-decoration: none; cursor: pointer; }}
  .sum-btn.primary {{ background: #059669; border-color: #059669; color: #fff; }}
  .sum-foot {{ margin-top: 12px; text-align: center; font-size: 0.8rem; color: #64748b; }}

  .nav-bar {{
    height: 60px; width: 100%; background: #0f172a;
    display: flex; align-items: center; justify-content: space-between;
    padding: 0 12px; gap: 8px;
  }}
  .nav-btn {{
    background: #1e293b; color: #fff; border: 1px solid #334155;
    border-radius: 999px; height: 40px; padding: 0 16px;
    font-size: 0.88rem; font-weight: 800; cursor: pointer; min-width: 78px;
  }}
  .nav-btn:disabled {{ opacity: 0.35; cursor: default; }}
  .nav-center {{ display: flex; flex-direction: column; align-items: center; gap: 5px; }}
  .page-num {{ color: #e2e8f0; font-size: 0.8rem; font-weight: 800; letter-spacing: 0.08em; }}
  .dots {{ display: flex; gap: 6px; align-items: center; }}
  .dot {{ width: 8px; height: 8px; border-radius: 50%; border: none; padding: 0; background: #475569; cursor: pointer; transition: all 0.2s; }}
  .dot.active {{ width: 20px; border-radius: 999px; background: #10b981; }}
</style>
</head>
<body>
  <div id="stage" class="stage">
    <div id="track" class="track">
      {"".join(f'<div class="slide-slot">{p}</div>' for p in pages)}
    </div>
  </div>
  <div class="nav-bar">
    <button id="prevBtn" class="nav-btn" type="button" onclick="goTo(curIdx - 1)">◀ 前へ</button>
    <div class="nav-center">
      <div id="pageLabel" class="page-num">1 / {total}</div>
      <div id="dots" class="dots">{dots_html}</div>
    </div>
    <button id="nextBtn" class="nav-btn" type="button" onclick="goTo(curIdx + 1)">次へ ▶</button>
  </div>
  <script>
    const CFG = {js_cfg};
    const track = document.getElementById("track");
    const stage = document.getElementById("stage");
    const prevBtn = document.getElementById("prevBtn");
    const nextBtn = document.getElementById("nextBtn");
    const pageLabel = document.getElementById("pageLabel");
    const dots = Array.from(document.querySelectorAll(".dot"));
    const hearted = new Set();
    let curIdx = 0;

    function goTo(idx) {{
      curIdx = Math.max(0, Math.min(CFG.total - 1, idx));
      track.classList.remove("dragging");
      track.style.transform = "translate3d(" + (-curIdx * 100) + "%, 0, 0)";
      pageLabel.textContent = (curIdx + 1) + " / " + CFG.total;
      prevBtn.disabled = (curIdx === 0);
      nextBtn.disabled = (curIdx === CFG.total - 1);
      dots.forEach((d, i) => d.classList.toggle("active", i === curIdx));
    }}

    // 指に吸い付くスワイプ＋縦誤操作防止
    let startX = 0, startY = 0, dx = 0, lockedAxis = null;
    stage.addEventListener("touchstart", (e) => {{
      if (e.touches.length !== 1) return;
      startX = e.touches[0].clientX;
      startY = e.touches[0].clientY;
      dx = 0;
      lockedAxis = null;
    }}, {{ passive: true }});

    stage.addEventListener("touchmove", (e) => {{
      if (e.touches.length !== 1) return;
      const cx = e.touches[0].clientX - startX;
      const cy = e.touches[0].clientY - startY;
      if (!lockedAxis && (Math.abs(cx) > 8 || Math.abs(cy) > 8)) {{
        lockedAxis = Math.abs(cx) > Math.abs(cy) ? "x" : "y";
      }}
      if (lockedAxis === "x") {{
        dx = cx;
        track.classList.add("dragging");
        const pct = (dx / Math.max(1, stage.clientWidth)) * 100;
        track.style.transform = "translate3d(" + (-curIdx * 100 + pct) + "%, 0, 0)";
      }}
    }}, {{ passive: true }});

    stage.addEventListener("touchend", () => {{
      if (lockedAxis === "x") {{
        const threshold = Math.min(80, stage.clientWidth * 0.18);
        if (dx < -threshold && curIdx < CFG.total - 1) goTo(curIdx + 1);
        else if (dx > threshold && curIdx > 0) goTo(curIdx - 1);
        else goTo(curIdx);
      }}
      dx = 0; lockedAxis = null;
    }});

    document.addEventListener("keydown", (e) => {{
      if (e.key === "ArrowRight") goTo(curIdx + 1);
      if (e.key === "ArrowLeft") goTo(curIdx - 1);
    }});

    function toggleHeart(btn) {{
      const label = btn.getAttribute("data-label");
      if (hearted.has(label)) {{
        hearted.delete(label);
        btn.classList.remove("on");
        btn.textContent = "♡";
      }} else {{
        hearted.add(label);
        btn.classList.add("on");
        btn.textContent = "❤️";
      }}
      refreshSummary();
    }}

    function buildFbBody() {{
      const NL = "\\r\\n";
      const arr = Array.from(hearted);
      const lines = arr.length ? arr.map((x, i) => (i + 1) + ". " + x).join(NL) : "（カタログ全般について相談希望）";
      return CFG.salesRep + " 様" + NL + NL +
        "『" + CFG.title + "』を拝見しました。" + NL +
        "以下の企画についてサンプル・詳細をご相談希望です。" + NL + NL +
        lines + NL + NL + CFG.customer + " " + CFG.buyer;
    }}

    function refreshSummary() {{
      const arr = Array.from(hearted);
      document.getElementById("sumEmpty").style.display = arr.length ? "none" : "block";
      document.getElementById("sumList").innerHTML = arr.map(x => "<li>" + x + "</li>").join("");
      const subj = "【ご相談】" + CFG.title + "（" + arr.length + "件）";
      document.getElementById("fbMailto").href =
        "mailto:" + encodeURIComponent(CFG.email) +
        "?subject=" + encodeURIComponent(subj) +
        "&body=" + encodeURIComponent(buildFbBody());
    }}

    function copyFbText() {{
      if (navigator.clipboard) {{
        navigator.clipboard.writeText(buildFbBody()).then(() => alert("リストをコピーしました！"));
      }}
    }}

    goTo(0);
    refreshSummary();
  </script>
</body>
</html>
"""


def build_digest_summary_png(
    customer_name: str,
    catalog_title: str,
    clean_payload: dict[str, list[dict[str, Any]]],
) -> bytes:
    """メール本文やLINEにそのまま貼れるダイジェスト一覧PNGを生成する。"""
    items = clean_payload.get("proposals", [])
    oems = clean_payload.get("oem_sets", [])
    specials = clean_payload.get("specials", [])
    cols = 2
    rows = max(1, math.ceil(max(1, len(items)) / cols))
    card_w, card_h = 440, 275
    margin, gap = 24, 18
    header_h = 124
    extra_h = (96 if oems else 0) + (84 if specials else 0)
    footer_h = 48
    W = margin * 2 + card_w * cols + gap
    H = header_h + rows * card_h + (rows - 1) * gap + extra_h + margin + footer_h

    img = Image.new("RGB", (W, H), "#f8fafc")
    draw = ImageDraw.Draw(img)
    f_eyebrow = _load_font(18, bold=True)
    f_title = _load_font(30, bold=True)
    f_oem = _load_font(20, bold=True)
    f_foot = _load_font(16, bold=False)

    draw.rectangle([0, 0, W, header_h - 12], fill="#065f46")
    draw.text((margin, 16), f"{customer_name} 御中 ｜ 厳選ご提案ダイジェスト", font=f_eyebrow, fill="#a7f3d0")
    draw.text((margin, 50), catalog_title[:26], font=f_title, fill="#ffffff")

    for idx, item in enumerate(items):
        r, c = divmod(idx, cols)
        x = margin + c * (card_w + gap)
        y = header_h + r * (card_h + gap)
        raw = build_proposal_visual_png(item, width=640, height=400)
        tile = Image.open(io.BytesIO(raw)).resize((card_w, card_h), Image.Resampling.LANCZOS)
        img.paste(tile, (x, y))
        draw.rectangle([x, y, x + card_w, y + card_h], outline="#cbd5e1", width=2)

    cur_y = header_h + rows * card_h + (rows - 1) * gap + 12
    if oems:
        draw.rounded_rectangle([margin, cur_y, W - margin, cur_y + 82], radius=10, fill="#ecfdf5", outline="#10b981", width=2)
        names = " ／ ".join(o["セット名"][:24] for o in oems[:2])
        draw.text((margin + 18, cur_y + 12), f"🧩 御社専用 オリジナルセット案も同時収録（全{len(oems)}案）", font=f_oem, fill="#065f46")
        draw.text((margin + 18, cur_y + 46), names, font=f_foot, fill="#047857")
        cur_y += 94

    if specials:
        draw.rounded_rectangle([margin, cur_y, W - margin, cur_y + 72], radius=10, fill="#fef2f2", outline="#ef4444", width=2)
        sp_names = " ／ ".join(f"{s['商品名'][:16]}(¥{s['特価下代']:,})" for s in specials[:2])
        draw.text((margin + 18, cur_y + 10), f"🏷️ 今回限り・シークレット特価枠も同梱（全{len(specials)}品）", font=f_oem, fill="#991b1b")
        draw.text((margin + 18, cur_y + 40), sp_names, font=f_foot, fill="#b91c1c")

    draw.text(
        (margin, H - 34),
        "詳細は添付のデジタルカタログ（HTMLファイル）をご覧ください（1タップ返信ボタン付き）。",
        font=f_foot,
        fill="#475569",
    )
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
    specials = clean_payload.get("specials", [])
    total_cnt = len(props) + len(oems) + len(specials)
    subject = f"【ご提案カタログ】{catalog_title}（全{total_cnt}案のご案内）"

    lines: list[str] = []
    if props:
        lines.append("■ おすすめ企画ピックアップ")
        for idx, p in enumerate(props, 1):
            ps = (
                f" ／ 御社下代目安 ¥{int(p['ご提案下代']):,}"
                if "ご提案下代" in p
                else (f" ／ 参考上代 ¥{int(p['想定上代']):,}" if "想定上代" in p else "")
            )
            lines.append(f"  {idx}. [{p['企画ID']}] {p['企画名']}{ps}")
    if oems:
        lines.append("\n■ 御社専用 オリジナルセット案")
        for o in oems:
            os_str = (
                f" ／ 一式下代目安 ¥{int(o['一式ご提案下代']):,}"
                if "一式ご提案下代" in o
                else (f" ／ 参考上代 ¥{int(o['想定上代']):,}" if "想定上代" in o else "")
            )
            lines.append(f"  ・[{o['セットID']}] {o['セット名']}{os_str}")
    if specials:
        lines.append("\n■ 今回限り・数量限定シークレット特価")
        for sp in specials:
            lines.append(f"  ・[{sp['特価ID']}] {sp['商品名']}（特別下代 ¥{int(sp['特価下代']):,}）")

    body = (
        f"{customer_name}\n"
        f"{buyer_name} 様\n\n"
        f"いつも大変お世話になっております。{sales_rep}でございます。\n\n"
        f"{greeting}\n\n"
        f"御社向けに厳選したデジタルカタログ（HTMLファイル）を添付いたしました。\n"
        f"ファイル内の気になる企画にチェックを入れて最下部のボタンを押していただくと、そのままご返信いただけます。\n\n"
        + "\n".join(lines)
        + "\n\nサンプル手配・詳細お見積りとも迅速にご対応いたします。よろしくお願いいたします。\n\n"
        f"担当：{sales_rep}"
    )
    return subject, body


# =========================================================================
# 4. Streamlit UI（左30%トレイ × 右70%ギャラリー ＋ 🏆インサイト隔離）
# =========================================================================
SALES_REPS_DEFAULT = ["佐藤", "鈴木", "高橋", "田中", "水原"]


def _get_active_rep() -> str:
    rep = str(st.session_state.get("pcs_active_rep", "佐藤"))
    reps_map: dict[str, list[str]] = st.session_state.setdefault("pcs_rep_catalogs", {})
    if rep not in reps_map:
        reps_map[rep] = []
    return rep


def _sync_active_rep_tray(rep_name: str | None = None) -> list[str]:
    """現在選択中の営業のマイカタログ配列を pcs_tray_props と同一参照で同期する。"""
    if rep_name:
        st.session_state["pcs_active_rep"] = rep_name
    rep = _get_active_rep()
    reps_map: dict[str, list[str]] = st.session_state["pcs_rep_catalogs"]
    st.session_state["pcs_tray_props"] = reps_map[rep]
    st.session_state["pcs_sales_rep"] = f"旭電機化成 営業部 {rep}"
    return reps_map[rep]


def _init_state() -> None:
    if "pcs_v2_initialized" not in st.session_state:
        d = generate_dummy_studio_data()
        st.session_state["pcs_customers"] = d["customers"]
        st.session_state["pcs_proposals"] = d["proposals"]
        st.session_state["pcs_oem_sets"] = d["oem_sets"]
        st.session_state["pcs_secret_specials"] = d["secret_specials"]
        st.session_state["pcs_sent_history"] = d["sent_history"]
        st.session_state["pcs_mode"] = "gallery"
        st.session_state["pcs_active_customer"] = "北関東コープ生活協同組合"
        st.session_state["pcs_active_rep"] = "佐藤"
        st.session_state["pcs_rep_catalogs"] = {
            "佐藤": ["PR-2501", "PR-2502"],
            "鈴木": ["PR-2502", "PR-2506", "PR-2511"],
            "高橋": ["PR-2503", "PR-2507"],
            "田中": ["PR-2504", "PR-2508"],
            "水原": ["PR-2501", "PR-2502", "PR-2509"],
        }
        st.session_state["pcs_tray_props"] = st.session_state["pcs_rep_catalogs"]["佐藤"]
        st.session_state["pcs_tray_oems"] = ["OEM-A"]
        st.session_state["pcs_enable_specials"] = False
        st.session_state["pcs_tray_specials"] = ["SPC-502"]
        st.session_state["pcs_prop_comments"] = {
            "PR-2501": "春のペット防災特集にドンピシャのスリム設計です。",
        }
        st.session_state["pcs_speed_idx"] = 0
        st.session_state["pcs_list_dept"] = "すべて"
        st.session_state["pcs_list_staff"] = "全員"
        st.session_state["pcs_list_ym"] = "すべての年月"
        st.session_state["pcs_digest_png"] = None
        st.session_state["pcs_page"] = 1
        st.session_state["pcs_buyer_name"] = "商品部 バイヤー"
        st.session_state["pcs_sales_rep"] = "旭電機化成 営業部 佐藤"
        st.session_state["pcs_reply_email"] = "sato@example.co.jp"
        st.session_state["pcs_cat_title"] = "2027年春 先行企画＆オリジナル防災ご提案"
        st.session_state["pcs_price_mode"] = "retail_only"
        st.session_state["pcs_greeting"] = "御社売り場に合わせて厳選した先行企画を1冊のデジタルカタログにまとめました。"
        st.session_state["pcs_v2_initialized"] = True
    # 既存セッション互換（v2.6→v2.7移行時にキーが無くても安全補完）
    if "pcs_rep_catalogs" not in st.session_state:
        st.session_state["pcs_active_rep"] = "佐藤"
        st.session_state["pcs_rep_catalogs"] = {
            "佐藤": list(st.session_state.get("pcs_tray_props", ["PR-2501", "PR-2502"])),
            "鈴木": ["PR-2502", "PR-2506", "PR-2511"],
            "高橋": ["PR-2503", "PR-2507"],
            "田中": ["PR-2504", "PR-2508"],
            "水原": ["PR-2501", "PR-2502", "PR-2509"],
        }
        st.session_state["pcs_tray_props"] = st.session_state["pcs_rep_catalogs"]["佐藤"]


def _inject_studio_css() -> None:
    st.markdown(
        """
        <style>
        .stApp { background-color: #f8fafc; }
        .block-container, [data-testid="stMainBlockContainer"] {
            max-width: 1420px;
            padding-top: 3.8rem !important;
            padding-bottom: 3rem;
        }
        .studio-logo { font-size: 1.22rem; font-weight: 900; letter-spacing: 0.05em; color: #065f46; }
        .studio-sub { font-size: 0.78rem; color: #64748b; font-weight: 600; }
        .card-title-1line {
            font-size: 0.90rem; font-weight: 800; color: #0f172a;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            margin: 5px 0 3px 0;
        }
        .card-point-1line {
            font-size: 0.76rem; color: #475569;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            margin: 2px 0 6px 0;
        }
        .mini-badge {
            display: inline-block; padding: 1px 7px; border-radius: 999px;
            font-size: 0.70rem; font-weight: 700; margin-right: 4px;
        }
        .badge-prog { background: #ecfdf5; color: #047857; }
        .badge-hot { background: #fef2f2; color: #b91c1c; }
        .badge-sent { background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }
        .badge-match { background: #eff6ff; color: #1d4ed8; }
        .by-owner { font-size: 0.72rem; color: #64748b; font-weight: 600; float: right; }
        .tray-header {
            background: linear-gradient(120deg, #065f46 0%, #0f766e 100%);
            color: #ffffff; border-radius: 12px; padding: 12px 16px; margin-bottom: 10px;
        }
        .empty-guide {
            background: #ffffff; border: 1.5px dashed #94a3b8; border-radius: 10px;
            padding: 14px; font-size: 0.84rem; color: #334155; line-height: 1.7; margin-bottom: 12px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


@st.dialog("🏆 社内インサイト（提案者MVP ＆ 60日放置企画アラート）", width="large")
def _open_insights_dialog() -> None:
    props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    history: list[dict[str, Any]] = st.session_state["pcs_sent_history"]

    st.markdown("#### 🏅 提案者別ヒットランキング（既存提案ポイント 1/10/25/50pt × 営業ピックアップ数）")
    df_p = pd.DataFrame(props)
    df_p["獲得ポイント"] = df_p["進捗"].map(get_proposal_points)
    mvp_df = (
        df_p.groupby("提案者", as_index=False)
        .agg(
            企画数=("企画ID", "count"),
            累計獲得ポイント=("獲得ポイント", "sum"),
            累計お客様提案ピックアップ数=("ピックアップ回数", "sum"),
            優先提案件数=("動き", lambda s: int((s == "🔥 優先提案").sum())),
        )
        .sort_values(["累計獲得ポイント", "累計お客様提案ピックアップ数"], ascending=False)
    )
    st.dataframe(mvp_df, use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("#### ⏰ 60日以上動いていない『放置企画』アラート（見送り除く）")
    stale = df_p[(df_p["更新経過日"] >= 60) & (df_p["動き"] != "🗃️ 見送り")].sort_values("更新経過日", ascending=False)
    if stale.empty:
        st.success("60日以上放置されている企画はありません！")
    else:
        st.dataframe(
            stale[["企画ID", "企画名", "提案者", "進捗", "動き", "更新経過日", "推しポイント"]],
            use_container_width=True,
            hide_index=True,
        )

    st.divider()
    st.markdown("#### 📨 最近のカタログ送付履歴（かぶり防止の元データ）")
    if history:
        st.dataframe(
            pd.DataFrame(
                [
                    {"送付日": h["date"], "送付先会社": h["customer"], "送付企画": ", ".join(h["proposal_ids"])}
                    for h in reversed(history[-10:])
                ]
            ),
            use_container_width=True,
            hide_index=True,
        )


@st.dialog("🔍 企画詳細・社内編集 ＆ 15秒ピッチ", width="large")
def _open_proposal_detail_dialog(pid: str) -> None:
    props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    item = next((p for p in props if p["企画ID"] == pid), None)
    if not item:
        st.error("企画が見つかりませんでした。")
        return
    cust_name = st.session_state["pcs_active_customer"]
    cust_info = st.session_state["pcs_customers"][cust_name]

    c_img, c_form = st.columns([1.2, 1.05])
    with c_img:
        st.image(build_proposal_visual_png(item, width=800, height=500), use_container_width=True)
        margin = round((item["標準下代"] - item["想定原価"]) / max(1, item["標準下代"]) * 100.0, 1)
        pt_val = get_proposal_points(item["進捗"])
        st.info(
            f"💰 社内採算：原価 **¥{item['想定原価']:,}** → 標準下代 **¥{item['標準下代']:,}**（粗利率 **{margin}%**）\n\n"
            f"👤 提案者：**{item['提案者']}** ｜ 進捗：**{item['進捗']}（{pt_val}pt）** ｜ ピックアップ：**{item['ピックアップ回数']}回**"
        )
        st.markdown(f"**🎤 {cust_name} 向け「15秒ひとことピッチ」（他課の企画でも即語れる3行トーク）**")
        st.code(build_15sec_pitch(item, cust_name, cust_info), language=None)

    with c_form:
        st.markdown(f"#### {item['企画名']}")
        st.caption(f"企画ID：`{pid}` ｜ 提案年月：{item['提案年月']} ｜ 区分：{item['区分']}")

        r1, r2 = st.columns(2)
        new_owner = r1.text_input("提案者", value=item["提案者"], key=f"dlg_own_{pid}")
        new_prog = r2.selectbox(
            "進捗ステータス",
            PROGRESS_OPTIONS,
            index=PROGRESS_OPTIONS.index(item["進捗"]) if item["進捗"] in PROGRESS_OPTIONS else 0,
            key=f"dlg_prg_{pid}",
        )
        new_point = st.text_input(
            "社内推しポイント（一覧に25字表示・お客様出力時は自動カット）",
            value=item["推しポイント"],
            key=f"dlg_pt_{pid}",
        )
        new_dept = st.radio(
            "部署",
            DEPT_OPTIONS,
            index=DEPT_OPTIONS.index(item["部署"]) if item["部署"] in DEPT_OPTIONS else 0,
            horizontal=True,
            key=f"dlg_dept_{pid}",
        )
        new_channels = st.multiselect(
            "販路タグ（複数選択OK）",
            CHANNEL_OPTIONS,
            default=[c for c in item["販路"] if c in CHANNEL_OPTIONS],
            key=f"dlg_ch_{pid}",
        )
        new_action = st.selectbox(
            "今後の動き",
            ACTION_OPTIONS,
            index=ACTION_OPTIONS.index(item["動き"]) if item["動き"] in ACTION_OPTIONS else 0,
            key=f"dlg_act_{pid}",
        )
        new_reopen_m = item.get("再浮上月")
        if new_action == "⏸️ 季節待ち":
            new_reopen_m = st.selectbox(
                "再浮上月（60日前に自動注目）",
                list(range(1, 13)),
                index=(int(new_reopen_m) - 1) if new_reopen_m else 2,
                format_func=lambda m: f"{m}月",
                key=f"dlg_m_{pid}",
            )
        else:
            new_reopen_m = None
        new_memo = st.text_area("社内方針・改良メモ（社外秘）", value=item["社内メモ"], height=64, key=f"dlg_memo_{pid}")
        new_ext_ok = st.checkbox(
            "✅ 原本シート社外OK（原価・仕入先の記載なしを確認済 → 原本そのまま出力可）",
            value=bool(item.get("原本社外OK", False)),
            key=f"dlg_extok_{pid}",
        )

        bc1, bc2 = st.columns(2)
        if bc1.button("💾 保存する", type="primary", use_container_width=True):
            item["提案者"] = new_owner
            item["進捗"] = new_prog
            item["推しポイント"] = new_point
            item["部署"] = new_dept
            item["販路"] = new_channels or ["生協"]
            item["動き"] = new_action
            item["再浮上月"] = new_reopen_m
            item["社内メモ"] = new_memo
            item["原本社外OK"] = new_ext_ok
            item["更新経過日"] = 0
            st.toast(f"『{item['企画名']}』を更新しました！")
            st.rerun()

        oem_names = [s["セット名"] for s in st.session_state["pcs_oem_sets"]]
        target_oem_idx = st.selectbox("OEMセット仮投入先", range(len(oem_names)), format_func=lambda i: oem_names[i], key=f"dlg_oem_sel_{pid}")
        if bc2.button("🧩 OEMセットへ仮投入", use_container_width=True):
            target_set = st.session_state["pcs_oem_sets"][target_oem_idx]
            target_set["構成品"].append(
                {"品名": f"【仮】{item['企画名'][:18]}", "個数": 1, "原価": int(item["想定原価"]), "下代": int(item["標準下代"])}
            )
            st.toast(f"『{target_set['セットID']}』へ仮商品として投入しました！")
            st.rerun()


def _render_gallery_and_tray() -> None:
    props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    oem_sets: list[dict[str, Any]] = st.session_state["pcs_oem_sets"]
    specials: list[dict[str, Any]] = st.session_state["pcs_secret_specials"]
    cust_name = st.session_state["pcs_active_customer"]
    cust_info = st.session_state["pcs_customers"][cust_name]
    sent_map = get_last_sent_date_map(st.session_state["pcs_sent_history"], cust_name)

    # 左30%『CATALOG TRAY』 × 右70%『ビジュアルギャラリー』
    left_tray, right_gallery = st.columns([3, 7], gap="large")

    # ================================================================
    # 左ペイン（30%）：常時固定「CATALOG TRAY ｜ お客様送付トレイ」
    # ================================================================
    with left_tray:
        active_rep = _get_active_rep()
        reps_map: dict[str, list[str]] = st.session_state["pcs_rep_catalogs"]
        rep_names = list(reps_map.keys())
        sel_rep = st.selectbox(
            "👤 営業別マイカタログ切替",
            rep_names,
            index=rep_names.index(active_rep),
            format_func=lambda r: f"👤 {r} の提案カタログ（{len(reps_map.get(r, []))}点）",
            key="tray_rep_switcher",
        )
        if sel_rep != active_rep:
            _sync_active_rep_tray(sel_rep)
            st.rerun()

        tray_p_ids: list[str] = _sync_active_rep_tray(sel_rep)
        tray_o_ids: list[str] = st.session_state["pcs_tray_oems"]
        tray_sp_ids: list[str] = st.session_state["pcs_tray_specials"] if st.session_state["pcs_enable_specials"] else []
        prop_map = {p["企画ID"]: p for p in props}

        st.markdown(
            f"""
            <div class="tray-header">
              <div style="font-size:0.74rem; color:#a7f3d0; font-weight:700;">CATALOG TRAY ｜ {_html.escape(sel_rep)} の提案カタログ</div>
              <div style="font-size:1.10rem; font-weight:900; margin-top:2px;">
                🛍️ 企画 {len(tray_p_ids)}点 ＋ OEM {len(tray_o_ids)}案{" ＋ 特価 " + str(len(tray_sp_ids)) + "品" if tray_sp_ids else ""}
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # 全画面カタログを最上部（一番目立つ位置）へ配置！
        if st.button(
            f"📖 {sel_rep} の提案カタログを開く（全画面）",
            key="top_open_proposal_catalog",
            use_container_width=True,
            type="primary",
            disabled=not (tray_p_ids or tray_o_ids or tray_sp_ids),
        ):
            st.session_state["pcs_mode"] = "slide"
            st.rerun()

        if not tray_p_ids and not tray_o_ids and not tray_sp_ids:
            st.markdown(
                """
                <div class="empty-guide">
                  <b>✨ 3ステップで10秒カタログ作成</b><br>
                  ① 右のギャラリーから企画を <b>＋トレイ</b><br>
                  ② 必要ならOEMセット・特価枠を添える<br>
                  ③ 下のボタンで双方向HTMLカタログを出力！
                </div>
                """,
                unsafe_allow_html=True,
            )

        if tray_p_ids:
            st.caption("Chapter 1：選んだ企画（バイヤー様向けひとこと）")
            for idx, pid in enumerate(list(tray_p_ids)):
                p = prop_map.get(pid)
                if not p:
                    continue
                with st.container(border=True):
                    tc1, tc2 = st.columns([3.4, 1.0])
                    tc1.markdown(f"**{idx + 1}. {p['企画名'][:15]}**")
                    if tc2.button("✕", key=f"rm_p_{pid}", use_container_width=True):
                        st.session_state["pcs_tray_props"].remove(pid)
                        st.rerun()
                    cm = st.text_input(
                        "お客様へのひとこと",
                        value=st.session_state["pcs_prop_comments"].get(pid, ""),
                        placeholder="バイヤー様へのひとこと（任意）",
                        key=f"cmt_{pid}",
                        label_visibility="collapsed",
                    )
                    st.session_state["pcs_prop_comments"][pid] = cm

        st.caption("Chapter 2：合体するOEMセット案")
        for s in oem_sets:
            sid = s["セットID"]
            checked = sid in tray_o_ids
            nv = st.checkbox(f"🧩 {s['セット名'][:20]}", value=checked, key=f"tray_oem_chk_{sid}")
            if nv and sid not in tray_o_ids:
                tray_o_ids.append(sid)
            elif not nv and sid in tray_o_ids:
                tray_o_ids.remove(sid)

        # Chapter 3：任意ONのシークレット特価枠
        en_sp = st.toggle("🏷️ ＋ シークレット特価枠を添える", value=st.session_state["pcs_enable_specials"])
        if en_sp != st.session_state["pcs_enable_specials"]:
            st.session_state["pcs_enable_specials"] = en_sp
            st.rerun()
        if st.session_state["pcs_enable_specials"]:
            for sp in specials:
                spid = sp["特価ID"]
                sc = spid in st.session_state["pcs_tray_specials"]
                nsv = st.checkbox(f"🔖 {sp['商品名'][:16]}（¥{sp['特価下代']:,}）", value=sc, key=f"sp_chk_{spid}")
                if nsv and spid not in st.session_state["pcs_tray_specials"]:
                    st.session_state["pcs_tray_specials"].append(spid)
                elif not nsv and spid in st.session_state["pcs_tray_specials"]:
                    st.session_state["pcs_tray_specials"].remove(spid)
            tray_sp_ids = st.session_state["pcs_tray_specials"]

        st.divider()
        buyer_name = st.text_input("ご担当者様名", value=st.session_state.get("pcs_buyer_name", cust_info["担当"]))
        sales_rep = st.text_input("自社営業担当", value=st.session_state.get("pcs_sales_rep", "旭電機化成 営業部 佐藤"))
        reply_email = st.text_input("返信先メールアドレス（1タップ返信ボタン用）", value=st.session_state.get("pcs_reply_email", "sato@example.co.jp"))
        cat_title = st.text_input("カタログ表紙タイトル", value=st.session_state.get("pcs_cat_title", "2027年春 先行企画＆オリジナル防災ご提案"))
        price_mode = st.selectbox(
            "価格表示ルール",
            list(PRICE_MODES.keys()),
            index=list(PRICE_MODES.keys()).index(st.session_state.get("pcs_price_mode", "retail_only")),
            format_func=lambda k: PRICE_MODES[k],
        )
        greeting = st.text_area(
            "挨拶文",
            value=st.session_state.get("pcs_greeting", "御社売り場に合わせて厳選した先行企画を1冊のデジタルカタログにまとめました。"),
            height=64,
        )
        st.session_state["pcs_buyer_name"] = buyer_name
        st.session_state["pcs_sales_rep"] = sales_rep
        st.session_state["pcs_reply_email"] = reply_email
        st.session_state["pcs_cat_title"] = cat_title
        st.session_state["pcs_price_mode"] = price_mode
        st.session_state["pcs_greeting"] = greeting

        clean_payload = build_clean_hybrid_catalog_payload(
            proposals=props,
            selected_prop_ids=tray_p_ids,
            prop_comments=st.session_state["pcs_prop_comments"],
            oem_sets=oem_sets,
            selected_oem_ids=tray_o_ids,
            price_mode=price_mode,
            customer_rate=float(cust_info["掛率"]),
            secret_specials=specials,
            selected_special_ids=tray_sp_ids,
        )

        has_any = bool(clean_payload["proposals"] or clean_payload["oem_sets"] or clean_payload["specials"])
        if has_any:
            html_doc, html_bytes_len = build_hybrid_catalog_html(
                customer_name=cust_name,
                buyer_name=buyer_name,
                sales_rep=sales_rep,
                catalog_title=cat_title,
                greeting=greeting,
                clean_payload=clean_payload,
                reply_email=reply_email,
            )
            mail_subj, mail_body = build_sales_email_draft(
                customer_name=cust_name,
                buyer_name=buyer_name,
                sales_rep=sales_rep,
                catalog_title=cat_title,
                greeting=greeting,
                clean_payload=clean_payload,
            )
            st.success(f"📎 JPEG自動圧縮済：**約 {html_bytes_len / 1024:.0f} KB**（1タップ返信付・社外秘ゼロ）")
            if st.download_button(
                "📄 ① 双方向HTMLカタログ保存",
                data=html_doc.encode("utf-8"),
                file_name=f"提案カタログ_{cust_name}_{datetime.now().strftime('%Y%m%d')}.html",
                mime="text/html",
                use_container_width=True,
                type="primary",
            ):
                record_catalog_sent(
                    st.session_state["pcs_sent_history"],
                    props,
                    cust_name,
                    tray_p_ids,
                    datetime.now().strftime("%Y-%m-%d"),
                )
                st.toast(f"{cust_name} への送付履歴＆ピックアップ回数を自動記録しました！")

            if st.button("🖼️ ② まとめPNG作成（本文貼付用）", use_container_width=True):
                st.session_state["pcs_digest_png"] = build_digest_summary_png(cust_name, cat_title, clean_payload)
                record_catalog_sent(
                    st.session_state["pcs_sent_history"],
                    props,
                    cust_name,
                    tray_p_ids,
                    datetime.now().strftime("%Y-%m-%d"),
                )
            if st.session_state.get("pcs_digest_png"):
                st.image(st.session_state["pcs_digest_png"], use_container_width=True)
                st.download_button(
                    "⬇️ まとめPNGを保存",
                    data=st.session_state["pcs_digest_png"],
                    file_name=f"ダイジェスト_{cust_name}.png",
                    mime="image/png",
                    use_container_width=True,
                )
            with st.expander("✉️ ③ そのまま送れるメール文面", expanded=False):
                st.code(mail_subj, language=None)
                st.code(mail_body, language=None)

    # ================================================================
    # 右ペイン（70%）：3列ビジュアルギャラリー（引き算＋社内3要素）
    # ================================================================
    with right_gallery:
        f1, f2, f3, f4, f5 = st.columns([2.2, 1.0, 1.2, 1.0, 1.1])
        kw = f1.text_input(
            "検索",
            placeholder="🔍 スペースAND検索（例：生協 防災 佐藤）",
            label_visibility="collapsed",
        )
        f_dept = f2.selectbox("部署", ["全部署"] + DEPT_OPTIONS, label_visibility="collapsed")
        f_ch = f3.selectbox("販路", ["全販路"] + CHANNEL_OPTIONS, label_visibility="collapsed")
        only_hot = f4.toggle("🔥 優先のみ", value=False)
        show_archived = f5.toggle("🗃️ 見送り", value=False)

        # 絞り込み＆おすすめスコア算出
        filtered: list[tuple[int, str, dict[str, Any]]] = []
        for p in props:
            if not show_archived and p["動き"] == "🗃️ 見送り":
                continue
            if only_hot and p["動き"] != "🔥 優先提案":
                continue
            if f_dept != "全部署" and p["部署"] != f_dept:
                continue
            if f_ch != "全販路" and f_ch not in p["販路"]:
                continue
            if kw.strip():
                blob = (
                    f"{p['企画ID']} {p['企画名']} {p['カテゴリ']} {p['提案者']} {p['進捗']} "
                    f"{p['部署']} {' '.join(p['販路'])} {p['動き']} {p['推しポイント']} {p['キャッチ']}"
                )
                if any(tok not in blob for tok in kw.strip().split()):
                    continue
            m_score, m_reason = compute_customer_match(p, cust_info)
            filtered.append((m_score, m_reason, p))

        bar1, bar2, bar3 = st.columns([2.4, 1.4, 1.6])
        with bar1:
            st.caption(f"展示中：**{len(filtered)}企画**（提案先：**{cust_name}** に合わせておすすめ表示）")
        with bar2:
            sort_by = st.selectbox(
                "並び順",
                ["🎯 御社おすすめ順", "🔥 現場ピックアップ順", "📅 新着順"],
                label_visibility="collapsed",
            )
        if sort_by == "🎯 御社おすすめ順":
            filtered.sort(key=lambda x: (-x[0], -int(x[2]["ピックアップ回数"])))
        elif sort_by == "🔥 現場ピックアップ順":
            filtered.sort(key=lambda x: (-int(x[2]["ピックアップ回数"]), x[2]["企画ID"]))
        else:
            filtered.sort(key=lambda x: x[2]["提案年月"], reverse=True)

        with bar3:
            if st.button("⚡ 表示中の上位4件を一括追加", use_container_width=True):
                added = 0
                for _, _, p in filtered[:4]:
                    if p["企画ID"] not in st.session_state["pcs_tray_props"]:
                        st.session_state["pcs_tray_props"].append(p["企画ID"])
                        added += 1
                st.toast(f"上位から {added}件 を左トレイへ追加しました！")
                st.rerun()

        if not filtered:
            st.info("条件に合う企画がありません。検索条件を緩めてみてください。")
        else:
            per_page = 18
            page_items = filtered[:per_page]
            for row_start in range(0, len(page_items), 3):
                row_slice = page_items[row_start : row_start + 3]
                gcols = st.columns(3, gap="medium")
                for c_idx, (_, reason_chip, item) in enumerate(row_slice):
                    pid = item["企画ID"]
                    in_tray = pid in st.session_state["pcs_tray_props"]
                    sent_dt = sent_map.get(pid)
                    point_short = str(item["推しポイント"])[:25] + ("…" if len(str(item["推しポイント"])) > 25 else "")

                    top_chips = []
                    if reason_chip:
                        top_chips.append(f"<span class='mini-badge badge-match'>{_html.escape(reason_chip)}</span>")
                    if sent_dt:
                        top_chips.append(f"<span class='mini-badge badge-sent'>✓ {_html.escape(sent_dt)} 提案済</span>")

                    pt_num = get_proposal_points(item["進捗"])
                    with gcols[c_idx]:
                        with st.container(border=True):
                            st.image(build_proposal_visual_png(item, width=420, height=262), use_container_width=True)
                            st.markdown(
                                f"""
                                <div class="card-title-1line" title="{_html.escape(item['企画名'])}">{_html.escape(item['企画名'])}</div>
                                <div style="margin-bottom:2px;">
                                  <span class="mini-badge badge-prog">{_html.escape(item['進捗'])} {pt_num}pt</span>
                                  {"".join(top_chips)}
                                  <span class="by-owner">by {_html.escape(item['提案者'])}</span>
                                </div>
                                <div class="card-point-1line" title="{_html.escape(item['推しポイント'])}">💡 {_html.escape(point_short)}</div>
                                """,
                                unsafe_allow_html=True,
                            )
                            b1, b2 = st.columns([1, 1.35])
                            if b1.button("🔍 詳細", key=f"open_{pid}", use_container_width=True):
                                _open_proposal_detail_dialog(pid)
                            if b2.button(
                                "✓ 追加済" if in_tray else "＋ トレイ",
                                key=f"tray_{pid}",
                                use_container_width=True,
                                type="primary" if in_tray else "secondary",
                            ):
                                if in_tray:
                                    st.session_state["pcs_tray_props"].remove(pid)
                                else:
                                    st.session_state["pcs_tray_props"].append(pid)
                                st.rerun()


def _render_speed_triage_mode() -> None:
    """📋 企画提案リスト（1課/2課・各営業・提案年月絞り込み ＋ 原本Excel確認 ＋ 営業別マイカタログ選択）。"""
    all_props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    active_rep = _get_active_rep()
    reps_map: dict[str, list[str]] = st.session_state["pcs_rep_catalogs"]

    st.markdown("### 📋 企画提案リスト（原本Excel確認 ＆ 営業別マイカタログ編成）")

    # 営業別マイカタログ選択バー（どの営業の商談カタログへ追加するか1タップ切替）
    with st.container(border=True):
        rep_names = list(reps_map.keys())
        rc = st.columns([1.8] + [1.0] * len(rep_names) + [1.5])
        rc[0].markdown("<div style='padding-top:7px; font-weight:800; font-size:0.86rem; color:#065f46;'>📂 編集中カタログ：</div>", unsafe_allow_html=True)
        for i, rname in enumerate(rep_names):
            rcnt = len(reps_map.get(rname, []))
            if rc[i + 1].button(
                f"{rname} ({rcnt})",
                key=f"pick_rep_cat_{rname}",
                use_container_width=True,
                type="primary" if active_rep == rname else "secondary",
            ):
                _sync_active_rep_tray(rname)
                st.rerun()
        if rc[-1].button(
            f"📖 {active_rep}のカタログを開く",
            key="list_open_rep_catalog",
            use_container_width=True,
            type="primary",
            disabled=(len(reps_map.get(active_rep, [])) == 0 and len(st.session_state["pcs_tray_oems"]) == 0),
        ):
            _sync_active_rep_tray(active_rep)
            st.session_state["pcs_mode"] = "slide"
            st.rerun()

    active_tray = _sync_active_rep_tray(active_rep)

    # ① 部署ワンクリックボタン（すべて / 1課 / 2課 / 共通）＋ ③ 提案年月フィルタ
    dept_choices = ["すべて", "1課", "2課", "共通"]
    cur_dept = st.session_state.get("pcs_list_dept", "すべて")
    cur_staff = st.session_state.get("pcs_list_staff", "全員")
    cur_ym = st.session_state.get("pcs_list_ym", "すべての年月")

    f_row1 = st.columns([0.9, 1.0, 1.0, 1.0, 0.4, 2.2])
    for i, d_lbl in enumerate(dept_choices):
        cnt = len(all_props) if d_lbl == "すべて" else sum(1 for p in all_props if p["部署"] == d_lbl)
        btn_lbl = f"{d_lbl} ({cnt})" if d_lbl == "すべて" else f"{d_lbl}の提案 ({cnt})"
        if f_row1[i].button(
            btn_lbl,
            key=f"lst_dept_{d_lbl}",
            use_container_width=True,
            type="primary" if cur_dept == d_lbl else "secondary",
        ):
            st.session_state["pcs_list_dept"] = d_lbl
            st.session_state["pcs_speed_idx"] = 0
            st.rerun()

    ym_counts: dict[str, int] = {}
    for p in all_props:
        ym_val = str(p.get("提案年月", "") or "年月不明")
        ym_counts[ym_val] = ym_counts.get(ym_val, 0) + 1
    ym_options = ["すべての年月"] + sorted(ym_counts.keys(), reverse=True)
    if cur_ym not in ym_options:
        cur_ym = "すべての年月"
    with f_row1[5]:
        def _fmt_ym(v: str) -> str:
            if v == "すべての年月":
                return f"📅 すべての年月（{len(all_props)}件）"
            parts = v.split("-")
            if len(parts) == 2:
                return f"📅 {parts[0]}年{int(parts[1])}月の提案（{ym_counts.get(v, 0)}件）"
            return f"📅 {v}（{ym_counts.get(v, 0)}件）"

        sel_ym = st.selectbox(
            "提案年月",
            ym_options,
            index=ym_options.index(cur_ym),
            format_func=_fmt_ym,
            label_visibility="collapsed",
            key="lst_ym_sel",
        )
        if sel_ym != cur_ym:
            st.session_state["pcs_list_ym"] = sel_ym
            st.session_state["pcs_speed_idx"] = 0
            st.rerun()

    # ② 各営業（提案者）ワンクリックボタン
    staff_list = ["全員"] + sorted({str(p.get("提案者", "") or "未設定") for p in all_props})
    if cur_staff not in staff_list:
        cur_staff = "全員"
    s_cols = st.columns(min(8, len(staff_list)))
    for i, s_name in enumerate(staff_list[:8]):
        scnt = len(all_props) if s_name == "全員" else sum(1 for p in all_props if p.get("提案者") == s_name)
        s_lbl = f"👥 全員 ({scnt})" if s_name == "全員" else f"👤 {s_name} ({scnt})"
        if s_cols[i].button(
            s_lbl,
            key=f"lst_staff_{s_name}",
            use_container_width=True,
            type="primary" if cur_staff == s_name else "secondary",
        ):
            st.session_state["pcs_list_staff"] = s_name
            st.session_state["pcs_speed_idx"] = 0
            st.rerun()

    # 絞り込み適用
    props = [
        p for p in all_props
        if (cur_dept == "すべて" or p.get("部署") == cur_dept)
        and (cur_staff == "全員" or p.get("提案者") == cur_staff)
        and (cur_ym == "すべての年月" or str(p.get("提案年月", "")) == cur_ym)
    ]

    if not props:
        st.info(f"選択中の条件（部署：{cur_dept} ／ 営業：{cur_staff} ／ 提案年月：{cur_ym}）に一致する企画がありません。")
        if st.button("🔄 絞り込みをリセット"):
            st.session_state["pcs_list_dept"] = "すべて"
            st.session_state["pcs_list_staff"] = "全員"
            st.session_state["pcs_list_ym"] = "すべての年月"
            st.session_state["pcs_speed_idx"] = 0
            st.rerun()
        return

    idx = st.session_state["pcs_speed_idx"] % len(props)
    item = props[idx]
    pid_key = item["企画ID"]

    pt_val = get_proposal_points(item["進捗"])
    st.progress(
        (idx + 1) / len(props),
        text=(
            f"表示中：{idx + 1} / {len(props)} 件目（`{item['企画ID']}` ／ 提案年月：{item['提案年月']} ／ "
            f"部署：{item['部署']} ／ 提案者：{item['提案者']} ／ {item['進捗']} {pt_val}pt）"
        ),
    )

    c_img, c_ctrl = st.columns([1.38, 1.0], gap="large")
    with c_img:
        view_doc = st.radio(
            "表示シート切替",
            ["excel", "ai_catalog"],
            format_func=lambda x: "📄 元の提案Excel（社内原本・原価入り）" if x == "excel" else "✨ AI調整カタログ版（お客様向け）",
            horizontal=True,
            key=f"sp_doc_{pid_key}",
            label_visibility="collapsed",
        )
        if view_doc == "excel":
            st.image(build_dummy_raw_excel_sheet_png(item, proposer=item["提案者"]), use_container_width=True)
            st.caption(f"📄 元の社内提案Excel（起案：{item['提案者']} ／ {item['提案年月']}）を見ながら、右側で今後の動きを決定できます。")
        else:
            st.image(build_proposal_visual_png(item, width=800, height=500), use_container_width=True)
            st.caption("✨ AI調整後のお客様向けカタログイメージ（社外秘自動カット済）")
        st.caption(f"💡 社内推しポイント：{item['推しポイント']} ／ 📝 {item['社内メモ']}")
    with c_ctrl:
        st.markdown(f"#### {item['企画名']}")
        margin = round((item["標準下代"] - item["想定原価"]) / max(1, item["標準下代"]) * 100.0, 1)
        st.markdown(f"💰 原価 **¥{item['想定原価']:,}** → 下代 **¥{item['標準下代']:,}**（粗利率 **{margin}%**）")

        # 営業別マイカタログへ1タップ追加／解除
        in_rep_cat = pid_key in active_tray
        if st.button(
            f"✓ {active_rep} の提案カタログに追加済（クリックで解除）" if in_rep_cat else f"⭐ この企画を『{active_rep}』の提案カタログへ追加",
            key=f"add_rep_cat_{active_rep}_{pid_key}",
            use_container_width=True,
            type="primary" if not in_rep_cat else "secondary",
        ):
            if in_rep_cat:
                active_tray.remove(pid_key)
                st.toast(f"{active_rep} の提案カタログから外しました")
            else:
                active_tray.append(pid_key)
                st.toast(f"『{item['企画名']}』を {active_rep} の提案カタログへ追加しました！")
            st.rerun()

        st.divider()

        sel_prog = st.selectbox("進捗ステータス", PROGRESS_OPTIONS, index=PROGRESS_OPTIONS.index(item["進捗"]) if item["進捗"] in PROGRESS_OPTIONS else 0, key=f"sp_p_{pid_key}")
        sel_dept = st.radio("部署", DEPT_OPTIONS, index=DEPT_OPTIONS.index(item["部署"]), horizontal=True, key=f"sp_d_{pid_key}")
        sel_ch = st.multiselect("販路（複数OK）", CHANNEL_OPTIONS, default=item["販路"], key=f"sp_c_{pid_key}")
        reopen_m = st.selectbox(
            "⏸️ 季節待ちの場合の再浮上月",
            list(range(1, 13)),
            index=(int(item["再浮上月"]) - 1) if item.get("再浮上月") else 2,
            format_func=lambda m: f"{m}月",
            key=f"sp_m_{pid_key}",
        )

        st.markdown("**今後の動きを決定（押した瞬間に保存して次の企画へ！）**")
        b1, b2 = st.columns(2)
        b3, b4 = st.columns(2)

        def _commit_and_next(action_label: str) -> None:
            item["進捗"] = sel_prog
            item["部署"] = sel_dept
            item["販路"] = sel_ch or ["生協"]
            item["動き"] = action_label
            item["再浮上月"] = reopen_m if action_label == "⏸️ 季節待ち" else None
            item["更新経過日"] = 0
            st.session_state["pcs_speed_idx"] = (idx + 1) % max(1, len(props))
            st.toast(f"{item['企画ID']} → {action_label} にして次へ！")
            st.rerun()

        if b1.button("🔥 優先提案 → 次へ", type="primary", use_container_width=True):
            _commit_and_next("🔥 優先提案")
        if b2.button("🔧 改良見直し → 次へ", use_container_width=True):
            _commit_and_next("🔧 改良・原価見直し")
        if b3.button("⏸️ 季節待ち → 次へ", use_container_width=True):
            _commit_and_next("⏸️ 季節待ち")
        if b4.button("🗃️ 見送り → 次へ", use_container_width=True):
            _commit_and_next("🗃️ 見送り")

        n1, n2 = st.columns(2)
        if n1.button("◀ 前の企画へ", use_container_width=True):
            st.session_state["pcs_speed_idx"] = (idx - 1) % max(1, len(props))
            st.rerun()
        if n2.button("スキップして次へ ▶", use_container_width=True):
            st.session_state["pcs_speed_idx"] = (idx + 1) % max(1, len(props))
            st.rerun()


def _render_oem_bridge_mode() -> None:
    oem_sets: list[dict[str, Any]] = st.session_state["pcs_oem_sets"]
    cust_name = st.session_state["pcs_active_customer"]
    rate = float(st.session_state["pcs_customers"][cust_name]["掛率"])

    st.markdown(f"### 🧩 OEMセット連携ボード（提案先：{cust_name} ／ 掛率 {int(rate * 100)}%）")
    st.caption("ギャラリーの詳細モーダルから『🧩 OEMセットへ仮投入』した未発売企画が即座に採算反映されます。")

    cols = st.columns(len(oem_sets), gap="large")
    for idx, s in enumerate(oem_sets):
        sid = s["セットID"]
        sm = calc_oem_set_summary(s, customer_rate=rate)
        in_tray = sid in st.session_state["pcs_tray_oems"]
        with cols[idx]:
            with st.container(border=True):
                st.markdown(f"#### {s['セット名']}")
                st.caption(f"{s['コンセプト']} ｜ 📦 {s['保管目安']}")
                m1, m2, m3 = st.columns(3)
                m1.metric("一式ご提案下代", f"¥{sm['total_sell']:,}")
                m2.metric("社内原価計", f"¥{sm['total_cost']:,}")
                m3.metric("粗利率", f"{sm['margin_pct']}%")
                st.dataframe(pd.DataFrame(s["構成品"]), use_container_width=True, hide_index=True)

                if st.button(
                    "✓ 左トレイ（Chapter 2）に追加済" if in_tray else "🛍️ 左トレイ（Chapter 2）へ追加",
                    key=f"oem_add_{sid}",
                    use_container_width=True,
                    type="primary" if in_tray else "secondary",
                ):
                    if in_tray:
                        st.session_state["pcs_tray_oems"].remove(sid)
                    else:
                        st.session_state["pcs_tray_oems"].append(sid)
                    st.rerun()


def _render_dashboard_demo_mode() -> None:
    """今のダッシュボードへの組み込み完成イメージ ＋ 水原ダミー企画書3点の『Before Excel vs After AI調整版』見比べ。"""
    st.markdown("### 🖥️ 今のダッシュボード組込イメージ ＆ 提案Excel → AI調整ビフォー・アフター（水原・3点デモ）")

    # 1) 既存ダッシュボードへの組み込み完成イメージ（サイドバー導線モック）
    with st.container(border=True):
        st.markdown("#### 1️⃣ 今の『売上ダッシュボード（app.py）』に組み込んだ時の見え方")
        m_side, m_main = st.columns([1.15, 2.85], gap="large")
        with m_side:
            st.markdown(
                """
                <div style="background:#0f172a; color:#e2e8f0; border-radius:12px; padding:14px 16px; font-size:0.86rem; line-height:1.9;">
                  <div style="font-weight:900; color:#fff; border-bottom:1px solid #334155; padding-bottom:6px; margin-bottom:8px;">
                    📊 売上ダッシュボード（既存）
                  </div>
                  <div>🤖 AI営業アシスタント</div>
                  <div>📈 売上分析・ランキング</div>
                  <div>🧮 簡易見積シミュレーター</div>
                  <div>⚡ 楽楽B2B・在庫アラート</div>
                  <div style="margin:10px 0 4px 0; background:#059669; color:#fff; font-weight:800; padding:7px 10px; border-radius:8px;">
                    ✦ 企画カタログ＆OEMスタジオ ↗
                  </div>
                  <div style="font-size:0.74rem; color:#94a3b8;">※1クリックで独立スタジオを起動（メインの1GBメモリ圧迫ゼロ）</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        with m_main:
            st.markdown(
                """
                **🏗️ 2本柱アーキテクチャのメリット**
                - **メイン（`app.py`）は一切重くならない**：サイドバーに直通リンク1本を置くだけ。
                - **既存の企画データ（380件・`saved_proposals.json`）は100%そのまま継承**：進捗ステータス・`1/10/25/50pt`・提案者名をそのまま引き継ぎ、朝バッチでExcelを自動加工して0.2秒表示。
                - **独立スタジオ（今の `oem_puzzle_app` へ合体）**：最上段で **`🖼️ 企画カタログ`** と **`🧩 OEMパズル`** をシームレスに行き来でき、両方を混ぜた **お客様向けスライド＆メールHTML** が10秒で作れます。
                """
            )

    st.divider()

    # 2) 水原さんダミー企画書3点の「Before: 社内Excel原本 vs After: AI調整カタログ版」比較
    st.markdown("#### 2️⃣ 水原さんの提案Excel（Before）→ AIで綺麗に調整したカタログ版（After）見比べ（3点デモ）")
    props = st.session_state["pcs_proposals"]
    demo_ids = ["PR-2502", "PR-2501", "PR-2506"]
    demo_items = [p for p in props if p["企画ID"] in demo_ids]
    if not demo_items:
        demo_items = props[:3]

    sel_idx = st.radio(
        "比較したい企画書を選択（水原起案・ダミー3点）",
        range(len(demo_items)),
        format_func=lambda i: f"企画書 {i + 1}：{demo_items[i]['企画名']}（{demo_items[i]['進捗']} {get_proposal_points(demo_items[i]['進捗'])}pt）",
        horizontal=True,
    )
    target_item = demo_items[sel_idx]

    col_before, col_after = st.columns(2, gap="large")
    with col_before:
        st.markdown("##### 📄 Before：社内の提案Excel（そのままの状態）")
        st.image(build_dummy_raw_excel_sheet_png(target_item, proposer="水原"), use_container_width=True)
        st.warning(
            "**このままの課題**：原価・中国工場名・粗利率・社内メモが混在しており、書式も作成者ごとにバラバラ。"
            "お客様に送るたびに手作業で別シートへ作り直す必要がありました。"
        )
    with col_after:
        st.markdown("##### ✨ After：AIで社外秘カット＆スタイリッシュ調整済み")
        clean_preview = {
            "企画ID": target_item["企画ID"],
            "企画名": target_item["企画名"],
            "カテゴリ": target_item["カテゴリ"],
            "区分": target_item["区分"],
            "MOQ目安": target_item["MOQ目安"],
            "キャッチ": target_item["キャッチ"],
            "特長": target_item["特長"],
            "カラー": target_item["カラー"],
            "背景": target_item["背景"],
            "アイコン": target_item["アイコン"],
            "想定上代": target_item["想定上代"],
            "カスタム画像bytes": target_item.get("カスタム画像bytes"),
        }
        st.image(build_proposal_visual_png(clean_preview, width=800, height=500), use_container_width=True)
        st.success(
            "**AI自動調整ポイント**：①赤枠の原価・工場名・粗利・社内メモを自動検閲カット → "
            "②埋め込み商品写真を自動抽出 → ③キャッチコピー＆特長を統一ブランドデザインへ自動整形！"
        )

    b1, b2 = st.columns(2)
    if b1.button("📱 この3点を『PC全画面パワポ風・スマホ1ページ』スライドで今すぐめくる →", type="primary", use_container_width=True):
        st.session_state["pcs_tray_props"] = [x["企画ID"] for x in demo_items]
        st.session_state["pcs_mode"] = "slide"
        st.rerun()
    if b2.button("📥 実際の手元のExcel / PDFをドロップして試してみる →", use_container_width=True):
        st.session_state["pcs_mode"] = "import"
        st.rerun()


def _render_excel_pdf_import_mode() -> None:
    """実物の企画書Excel/PDFをメモリ上だけでAI風クリーン加工し、そのままスライド確認できる試遊モード。"""
    st.markdown("### 📥 企画書Excel / PDF お試しAI加工 ＆ カタログ変換プレビュー")
    st.caption(
        "お手元の企画書ファイル（.xlsx / .pdf）を1〜3点ドロップすると、**保存やGitコミットを一切行わずメモリ上だけで** "
        "商品写真抽出・原価/仕入先ワード自動カット・キャッチ＆販路タグ整形を実行し、そのままカタログ＆スライドへ投入して見た目を確認できます！"
    )

    c_up, c_opt = st.columns([2.5, 1.2])
    with c_up:
        uploaded_files = st.file_uploader(
            "水原さんの企画書Excel（.xlsx）またはPDF（.pdf）を1〜3点選択",
            type=["xlsx", "pdf"],
            accept_multiple_files=True,
            key="pcs_uploader",
        )
    with c_opt:
        proposer_name = st.text_input("提案者名", value="水原")
        auto_add_tray = st.checkbox("変換後すぐ左トレイ＆スライドへ追加", value=True)

    if uploaded_files and st.button("✨ AI風クリーン加工してカタログへ反映する", type="primary"):
        imported_logs: list[tuple[str, dict[str, Any], list[str]]] = []
        base_seq = len(st.session_state["pcs_proposals"]) + 1
        for i, uf in enumerate(uploaded_files[:5], 1):
            raw_b = uf.getvalue()
            if uf.name.lower().endswith(".xlsx"):
                new_item, redacted = extract_proposal_from_excel_bytes(
                    uf.name, raw_b, proposer=proposer_name, seq_no=base_seq + i
                )
            else:
                new_item, redacted = extract_proposal_from_pdf_bytes(
                    uf.name, raw_b, proposer=proposer_name, seq_no=base_seq + i
                )
            # 先頭へ追加してすぐ目立つようにする
            st.session_state["pcs_proposals"].insert(0, new_item)
            if auto_add_tray and new_item["企画ID"] not in st.session_state["pcs_tray_props"]:
                st.session_state["pcs_tray_props"].insert(0, new_item["企画ID"])
            imported_logs.append((uf.name, new_item, redacted))
        st.session_state["pcs_last_imported"] = imported_logs
        st.toast(f"{len(imported_logs)}点の企画書をクリーン加工してカタログへ追加しました！")

    last_imp = st.session_state.get("pcs_last_imported", [])
    if last_imp:
        st.divider()
        st.markdown("#### ✨ 変換ビフォー・アフター確認（そのままスライド商談で確認OK！）")
        ac1, ac2 = st.columns(2)
        if ac1.button("📱 取り込んだ企画を『全画面ページめくりスライド』で見る →", type="primary", use_container_width=True):
            st.session_state["pcs_mode"] = "slide"
            st.rerun()
        if ac2.button("🛍️ ギャラリー画面で並びを確認する", use_container_width=True):
            st.session_state["pcs_mode"] = "gallery"
            st.rerun()

        for fname, item, redacted in last_imp:
            with st.container(border=True):
                rc1, rc2 = st.columns([1.15, 1.35])
                with rc1:
                    st.markdown(f"**📄 元ファイル：`{fname}`**")
                    st.markdown(
                        f"- 自動生成タイトル：**{item['企画名']}**\n"
                        f"- 推論カテゴリ：`{item['カテゴリ']}` ／ 販路：`{', '.join(item['販路'])}`\n"
                        f"- 自動抽出画像：{'✅ 商品写真を抽出済' if item.get('カスタム画像bytes') else 'ℹ️ 画像なし（統一デザイン枠を自動適用）'}\n"
                        f"- 社外秘自動カット：**{len(redacted)}件**（原価・仕入・粗利・工場等の行を除去）"
                    )
                    if redacted:
                        with st.expander(f"🛡️ 自動カットされた社外秘行（{len(redacted)}件）"):
                            for r in redacted[:10]:
                                st.caption(f"・{r}")
                with rc2:
                    st.image(build_proposal_visual_png(item, width=800, height=500), use_container_width=True)
    else:
        st.info("👆 ここに手元の `.xlsx` または `.pdf` をドラッグ＆ドロップして「✨ AI風クリーン加工」を押すと、右側に仕上がりが即表示されます！")


def _render_fullscreen_flipbook_mode() -> None:
    """余分なUIとTOP見切れを100%排除した『全画面・カタログめくり商談モード』（PCパワポ全画面＆スマホ1ページ最適）。"""
    st.markdown(
        """
        <style>
        header[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDecoration"], footer { display: none !important; }
        html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
            background-color: #0f172a !important;
        }
        .block-container, [data-testid="stMainBlockContainer"] {
            max-width: 100% !important;
            padding: 12px 14px 4px 14px !important;
            margin: 0 !important;
        }
        [data-testid="stVerticalBlock"] { gap: 6px !important; }
        iframe {
            width: 100% !important;
            height: calc(100dvh - 76px) !important;
            min-height: 520px !important;
            border: none !important;
            display: block !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    active_rep = _get_active_rep()
    cust_name = st.session_state["pcs_active_customer"]
    cust_info = st.session_state["pcs_customers"][cust_name]
    props = st.session_state["pcs_proposals"]
    oem_sets = st.session_state["pcs_oem_sets"]
    specials = st.session_state["pcs_secret_specials"]
    tray_p_ids = _sync_active_rep_tray(active_rep)
    tray_o_ids = st.session_state["pcs_tray_oems"]
    tray_sp_ids = st.session_state["pcs_tray_specials"] if st.session_state["pcs_enable_specials"] else []

    clean_payload = build_clean_hybrid_catalog_payload(
        proposals=props,
        selected_prop_ids=tray_p_ids,
        prop_comments=st.session_state["pcs_prop_comments"],
        oem_sets=oem_sets,
        selected_oem_ids=tray_o_ids,
        price_mode=st.session_state.get("pcs_price_mode", "retail_only"),
        customer_rate=float(cust_info["掛率"]),
        secret_specials=specials,
        selected_special_ids=tray_sp_ids,
    )

    c_back, c_title = st.columns([0.9, 5.1])
    with c_back:
        if st.button("← TOPへ", key="fb_back_btn", use_container_width=True):
            st.session_state["pcs_mode"] = "gallery"
            st.rerun()
    with c_title:
        st.markdown(
            f"<div style='color:#e2e8f0; font-size:0.9rem; font-weight:700; padding-top:7px; text-align:right;'>"
            f"✦ {_html.escape(cust_name)} 様 ｜ {_html.escape(active_rep)} の提案カタログ</div>",
            unsafe_allow_html=True,
        )

    flip_html = build_flipbook_catalog_html(
        customer_name=cust_name,
        buyer_name=st.session_state.get("pcs_buyer_name", cust_info["担当"]),
        sales_rep=st.session_state.get("pcs_sales_rep", "旭電機化成 営業部 佐藤"),
        catalog_title=st.session_state.get("pcs_cat_title", "2027年春 先行企画＆オリジナル防災ご提案"),
        greeting=st.session_state.get("pcs_greeting", "厳選した先行企画をまとめました。"),
        clean_payload=clean_payload,
        reply_email=st.session_state.get("pcs_reply_email", "sato@example.co.jp"),
    )
    st.components.v1.html(flip_html, height=820, scrolling=False)


def main() -> None:
    st.set_page_config(
        page_title="PROPOSAL & OEM STUDIO v2.4（ダミー試作）",
        page_icon="✦",
        layout="wide",
    )
    _init_state()

    # URL直通 ?mode=slide / ?staff=佐藤 で開いた場合はその営業の提案カタログを即表示
    qp_staff = st.query_params.get("staff")
    if qp_staff and not st.session_state.get("_pcs_qp_staff_applied"):
        if qp_staff in st.session_state["pcs_rep_catalogs"]:
            _sync_active_rep_tray(qp_staff)
        st.session_state["_pcs_qp_staff_applied"] = True
    if st.query_params.get("mode") == "slide" and not st.session_state.get("_pcs_qp_applied"):
        st.session_state["pcs_mode"] = "slide"
        st.session_state["_pcs_qp_applied"] = True

    if st.session_state["pcs_mode"] == "slide":
        _render_fullscreen_flipbook_mode()
        return

    _inject_studio_css()

    # 上部1行バー（TOP / 企画提案リスト / 提案カタログ / OEM / 組込＆AI加工 / 成績）
    t1, t2, t3, t4, t5, t6, t7, t8 = st.columns([1.75, 1.25, 0.82, 1.25, 1.25, 0.78, 1.2, 0.78])
    with t1:
        st.markdown(
            "<div class='studio-logo'>✦ PROPOSAL & OEM STUDIO</div>"
            "<div class='studio-sub'>企画カタログ × OEM × 営業別提案 v2.7</div>",
            unsafe_allow_html=True,
        )
    with t2:
        cust_names = list(st.session_state["pcs_customers"].keys())
        cur_c = st.session_state["pcs_active_customer"]
        st.session_state["pcs_active_customer"] = st.selectbox(
            "提案先会社",
            cust_names,
            index=cust_names.index(cur_c),
            label_visibility="collapsed",
        )
    with t3:
        if st.button(
            "🏠 TOP",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] == "gallery" else "secondary",
        ):
            st.session_state["pcs_mode"] = "gallery"
            st.rerun()
    with t4:
        if st.button(
            "📋 企画提案リスト",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] == "speed" else "secondary",
        ):
            st.session_state["pcs_mode"] = "speed"
            st.rerun()
    with t5:
        if st.button("📖 提案カタログ", use_container_width=True, type="primary"):
            st.session_state["pcs_mode"] = "slide"
            st.rerun()
    with t6:
        if st.button(
            "🧩 OEM",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] == "oem" else "secondary",
        ):
            st.session_state["pcs_mode"] = "oem"
            st.rerun()
    with t7:
        if st.button(
            "🖥️ 組込＆AI加工",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] in ("demo", "import") else "secondary",
        ):
            st.session_state["pcs_mode"] = "demo"
            st.rerun()
    with t8:
        if st.button("🏆 成績", use_container_width=True):
            _open_insights_dialog()

    st.divider()
    mode = st.session_state["pcs_mode"]
    if mode == "gallery":
        _render_gallery_and_tray()
    elif mode == "speed":
        _render_speed_triage_mode()
    elif mode == "oem":
        _render_oem_bridge_mode()
    elif mode == "demo":
        _render_dashboard_demo_mode()
    else:
        _render_excel_pdf_import_mode()


if __name__ == "__main__":
    main()
