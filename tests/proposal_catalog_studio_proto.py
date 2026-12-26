# -*- coding: utf-8 -*-
"""
セレクトショップ風 企画＆OEM提案カタログスタジオ（ダミー試作）
================================================================
100%架空ダミーデータ専用の独立プロトタイプ（本番 app.py・実データとは完全分離）。
起動コマンド:
    python -m streamlit run tests/proposal_catalog_studio_proto.py --server.port 8506
"""
from __future__ import annotations

import base64
import html as _html
import io
import math
import os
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
# 2. 100%架空ダミーデータ（企画12件 ＋ OEM防災セット2案 ＋ 得意先4社）
# =========================================================================
def generate_dummy_studio_data() -> dict[str, Any]:
    customers = {
        "北関東コープ生活協同組合": {"業態": "生協", "掛率": 0.96, "担当": "商品部 バイヤー"},
        "みどりホームセンター": {"業態": "量販", "掛率": 0.94, "担当": "日用品バイヤー"},
        "あおばライフECショップ": {"業態": "Amazon・EC", "掛率": 0.92, "担当": "EC企画担当"},
        "さくら防災ソリューション": {"業態": "法人・防災", "掛率": 0.95, "担当": "法人企画部"},
    }

    proposals = [
        {
            "企画ID": "PR-2501", "企画名": "ペット同伴避難コンパクト防災7点セット", "提案年月": "2025-09",
            "カテゴリ": "防災セット", "区分": "未発売企画", "MOQ目安": "300セット〜",
            "部署": "1課", "販路": ["生協", "法人・防災"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 1480, "標準下代": 2480, "想定上代": 4980, "ピックアップ回数": 7, "最終提案日": "2026-12-20",
            "社内メモ": "法人1社でテスト好調。生協春号のペット特集に横展開推奨。",
            "キャッチ": "愛犬・愛猫とすぐ逃げられる、玄関A4スリム防災ポーチ。",
            "特長": "防水A4ポーチ／折りたたみ給水ボウル／消臭袋／迷子札カード／LEDライト／保温シート",
            "カラー": "#0f766e", "背景": "#ecfdf5", "アイコン": "PET",
        },
        {
            "企画ID": "PR-2502", "企画名": "冷蔵庫にピタッ！停電自動点灯マグネットライト", "提案年月": "2025-11",
            "カテゴリ": "防災ライト", "区分": "定番派生", "MOQ目安": "即納可（定番）",
            "部署": "1課", "販路": ["生協", "量販"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 390, "標準下代": 740, "想定上代": 1580, "ピックアップ回数": 9, "最終提案日": "2026-12-24",
            "社内メモ": "Amazon検索急伸。既存筐体流用で初期金型ゼロ。",
            "キャッチ": "普段はキッチンの常夜灯、停電した瞬間にパッと自動点灯。",
            "特長": "強力マグネット／停電感知センサー／単4電池3本／取り外して懐中電灯",
            "カラー": "#1d4ed8", "背景": "#eff6ff", "アイコン": "LIGHT",
        },
        {
            "企画ID": "PR-2503", "企画名": "車中泊・渋滞立ち往生レスキューBOX（座席下9cm）", "提案年月": "2025-10",
            "カテゴリ": "車載防災", "区分": "未発売企画", "MOQ目安": "500個〜",
            "部署": "2課", "販路": ["Amazon・EC", "量販"], "動き": "🔧 改良・原価見直し", "再浮上月": None,
            "想定原価": 840, "標準下代": 1450, "想定上代": 2980, "ピックアップ回数": 4, "最終提案日": "2026-12-10",
            "社内メモ": "凝固剤B＋白無地箱へ切替で原価-55円、下代1,400円切り可能。",
            "キャッチ": "大雪・渋滞のもしもに。運転席の下に収まる高さ9cmの安心。",
            "特長": "携帯トイレ5回／目隠しポンチョ／静音アルミ毛布／緊急脱出ライト／カイロ",
            "カラー": "#b45309", "背景": "#fffbeb", "アイコン": "CAR",
        },
        {
            "企画ID": "PR-2504", "企画名": "くすみカラー「本棚に飾れる」おしゃれ防災缶", "提案年月": "2026-01",
            "カテゴリ": "防災セット", "区分": "未発売企画", "MOQ目安": "200缶〜",
            "部署": "2課", "販路": ["Amazon・EC", "量販", "生協"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 680, "標準下代": 1280, "想定上代": 2680, "ピックアップ回数": 6, "最終提案日": "2026-12-22",
            "社内メモ": "中身はすべて自社定番在庫。円筒缶＋帯変更だけで3月新生活にドンピシャ。",
            "キャッチ": "いかにも防災に見えない。一人暮らしの玄関・本棚に馴染む防災缶。",
            "特長": "くすみベージュ＆グレージュ／ミニLED／静音シート／携帯トイレ／圧縮タオル",
            "カラー": "#7c3aed", "背景": "#f5f3ff", "アイコン": "STYLE",
        },
        {
            "企画ID": "PR-2505", "企画名": "大文字・押しやすい 介護＆見守りキーホルダーライト", "提案年月": "2025-08",
            "カテゴリ": "介護・安全", "区分": "定番派生", "MOQ目安": "即納可（定番）",
            "部署": "1課", "販路": ["生協", "法人・防災"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 220, "標準下代": 480, "想定上代": 1080, "ピックアップ回数": 5, "最終提案日": "2026-12-18",
            "社内メモ": "通販1社で初回300個完売。シニア層向け生協カタログ最有力。",
            "キャッチ": "暗い鍵穴もひと目で照らす。手袋でも押せる大型ボタン＆ホイッスル。",
            "特長": "大型押しボタン／高輝度白色LED／防犯ホイッスル内蔵／見やすい大文字台紙",
            "カラー": "#047857", "背景": "#ecfdf5", "アイコン": "CARE",
        },
        {
            "企画ID": "PR-2506", "企画名": "紐カッター内蔵 省スペース段ボールストッカー", "提案年月": "2026-02",
            "カテゴリ": "収納雑貨", "区分": "未発売企画", "MOQ目安": "300台〜",
            "部署": "共通", "販路": ["Amazon・EC", "生協", "量販"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 560, "標準下代": 980, "想定上代": 2180, "ピックアップ回数": 8, "最終提案日": "2026-12-25",
            "社内メモ": "既存ストッカー工場で相乗り生産可能。SNSバズ要素あり。",
            "キャッチ": "置いたまま紐を通して10秒結束。通販ダンボールの悩みを一掃。",
            "特長": "安全カバー付き紐カッター／キャスター付き／スリム幅16cm／約15枚収納",
            "カラー": "#0369a1", "背景": "#f0f9ff", "アイコン": "HOME",
        },
        {
            "企画ID": "PR-2507", "企画名": "置くだけ3秒 冷蔵庫の鮮度キープ抗菌トレー", "提案年月": "2025-06",
            "カテゴリ": "キッチン雑貨", "区分": "未発売企画", "MOQ目安": "1000枚〜",
            "部署": "1課", "販路": ["生協", "量販"], "動き": "⏸️ 季節待ち", "再浮上月": 5,
            "想定原価": 195, "標準下代": 390, "想定上代": 880, "ピックアップ回数": 2, "最終提案日": "2026-10-15",
            "社内メモ": "梅雨〜夏前の食中毒対策シーズン（5月〜）に向けて3月に再提案予定。",
            "キャッチ": "野菜室・チルド室に敷くだけ。結露を抑えてシャキッと長持ち。",
            "特長": "抗菌加工樹脂／丸洗いOK／カット調整ライン入り／2枚組",
            "カラー": "#0d9488", "背景": "#f0fdfa", "アイコン": "FRESH",
        },
        {
            "企画ID": "PR-2508", "企画名": "ソーラー＆USB両対応 折りたたみランタンMini", "提案年月": "2025-12",
            "カテゴリ": "防災ライト", "区分": "未発売企画", "MOQ目安": "500個〜",
            "部署": "2課", "販路": ["Amazon・EC", "法人・防災"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 590, "標準下代": 1120, "想定上代": 2480, "ピックアップ回数": 6, "最終提案日": "2026-12-19",
            "社内メモ": "厚さ2.5cmに折りたためる。Amazon FBA小型サイズ枠に収まり利益率◎。",
            "キャッチ": "ポケットに入る厚さ2.5cm。太陽でもUSBでも充電できる万能ライト。",
            "特長": "重さ98g超軽量／3段階調光＋点滅SOS／生活防水IPX4／吊り下げフック付",
            "カラー": "#ea580c", "背景": "#fff7ed", "アイコン": "SOLAR",
        },
        {
            "企画ID": "PR-2509", "企画名": "静音タイプ 非常用トイレ凝固剤50回スリムBOX", "提案年月": "2026-03",
            "カテゴリ": "防災トイレ", "区分": "定番派生", "MOQ目安": "即納可（定番）",
            "部署": "共通", "販路": ["法人・防災", "生協", "Amazon・EC"], "動き": "🔥 優先提案", "再浮上月": None,
            "想定原価": 920, "標準下代": 1580, "想定上代": 3280, "ピックアップ回数": 11, "最終提案日": "2026-12-26",
            "社内メモ": "OEM部材パズル最主力。A4本棚サイズで法人オフィス備蓄に大好評。",
            "キャッチ": "A4ファイルサイズで本棚にスッキリ。消臭・抗菌50回分の安心備蓄。",
            "特長": "15年長期保存凝固剤／透けない黒処理袋50枚／防臭外袋付／日本語図解ガイド",
            "カラー": "#334155", "背景": "#f8fafc", "アイコン": "TOILET",
        },
        {
            "企画ID": "PR-2510", "企画名": "ネック冷却＆カイロ 2WAYオールシーズンリング", "提案年月": "2025-05",
            "カテゴリ": "季節家電", "区分": "未発売企画", "MOQ目安": "1000個〜",
            "部署": "2課", "販路": ["量販", "Amazon・EC"], "動き": "⏸️ 季節待ち", "再浮上月": 4,
            "想定原価": 780, "標準下代": 1380, "想定上代": 2980, "ピックアップ回数": 1, "最終提案日": "2026-08-05",
            "社内メモ": "猛暑商戦の4月商談向け。バッテリー安全認証の確認待ち。",
            "キャッチ": "夏はひんやり、冬はじんわり。1年中使える首掛け温冷ギア。",
            "特長": "USB-C充電／冷却＆温熱切替／静音設計／軽量160g",
            "カラー": "#0284c7", "背景": "#f0f9ff", "アイコン": "COOL",
        },
        {
            "企画ID": "PR-2511", "企画名": "子ども用 ランドセル側面ワンタッチ防犯ブザー", "提案年月": "2025-11",
            "カテゴリ": "防犯・安全", "区分": "未発売企画", "MOQ目安": "500個〜",
            "部署": "1課", "販路": ["量販", "生協"], "動き": "🔧 改良・原価見直し", "再浮上月": None,
            "想定原価": 260, "標準下代": 520, "想定上代": 1180, "ピックアップ回数": 3, "最終提案日": "2026-11-30",
            "社内メモ": "入学シーズン向け。誤作動防止ピンの耐久テスト再実施中。",
            "キャッチ": "ピンが抜け切らない安心設計。夜間も光るLED付き大音量95dB。",
            "特長": "95dB大音量／LED点滅ライト／生活防水／ベルト固定バックル付",
            "カラー": "#db2777", "背景": "#fdf2f8", "アイコン": "SAFE",
        },
        {
            "企画ID": "PR-2512", "企画名": "旧型アロマ卓上ミスト加湿器（花柄限定）", "提案年月": "2024-10",
            "カテゴリ": "季節家電", "区分": "アーカイブ", "MOQ目安": "生産終了",
            "部署": "2課", "販路": ["量販"], "動き": "🗃️ 見送り", "再浮上月": None,
            "想定原価": 620, "標準下代": 980, "想定上代": 1980, "ピックアップ回数": 0, "最終提案日": "-",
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
    return {"customers": customers, "proposals": proposals, "oem_sets": oem_sets}


# =========================================================================
# 3. 純粋ロジック（画像生成・JPEG圧縮・クリーン抽出・ハイブリッドHTML）
# =========================================================================
def build_proposal_visual_png(item: dict[str, Any], width: int = 640, height: int = 400) -> bytes:
    """
    企画提案資料（原本1ページPNG）を模したスタイリッシュなビジュアル画像を生成。
    一覧用は軽量サイズ、モーダル・出力用は高精細サイズで描画できる2段構え。
    原価・粗利・社内メモは一切描画しない。
    """
    img = Image.new("RGB", (width, height), "#ffffff")
    draw = ImageDraw.Draw(img)
    sx = width / 640.0
    sy = height / 400.0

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

    # 左カラー帯（雑誌レイアウト風）
    draw.rectangle([*sc(0, 0), *sc(220, 400)], fill=bg)
    draw.rectangle([*sc(0, 0), *sc(220, 46)], fill=theme)
    draw.text(sc(16, 13), f"{item.get('カテゴリ', '')}", font=f_tag, fill="#ffffff")

    # 左ビジュアルボックス（本番では原本1ページPNGや商品写真が入る領域）
    draw.rounded_rectangle([*sc(22, 68), *sc(198, 256)], radius=int(14 * sx), fill="#ffffff", outline=theme, width=max(2, int(3 * sx)))
    draw.rounded_rectangle([*sc(36, 86), *sc(184, 198)], radius=int(10 * sx), fill=bg)
    draw.text(sc(58, 124), str(item.get("アイコン", "NEW")), font=f_icon, fill=theme)
    draw.text(sc(42, 212), "企画提案シート", font=f_tag, fill=theme)
    draw.text(sc(42, 232), f"#{item.get('企画ID', '')}", font=f_body, fill="#64748b")

    # 左下：区分＆MOQ
    draw.rounded_rectangle([*sc(22, 276), *sc(198, 376)], radius=int(10 * sx), fill="#ffffff", outline="#e2e8f0", width=1)
    draw.text(sc(34, 290), str(item.get("区分", "先行企画")), font=f_tag, fill=theme)
    draw.text(sc(34, 316), f"ロット目安：", font=f_body, fill="#64748b")
    draw.text(sc(34, 338), str(item.get("MOQ目安", "応相談"))[:12], font=f_tag, fill="#0f172a")

    # 右メインエリア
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

    # 右下価格フッター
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
    メール添付サイズ爆発を防ぐため、画像を max_width 以下・JPEG(quality=82)へ自動圧縮してBase64返却。
    戻り値: (base64_str, 圧縮後バイト数)
    """
    im = Image.open(io.BytesIO(img_bytes)).convert("RGB")
    if im.width > max_width:
        new_h = int(round(im.height * (max_width / im.width)))
        im = im.resize((max_width, new_h), Image.Resampling.LANCZOS)
    out = io.BytesIO()
    im.save(out, format="JPEG", quality=quality, optimize=True)
    raw = out.getvalue()
    return base64.b64encode(raw).decode("ascii"), len(raw)


def calc_oem_set_summary(oem_set: dict[str, Any], customer_rate: float = 1.0) -> dict[str, Any]:
    """OEMセットの社内採算と社外提示価格（原価分離）を算出する。"""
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
) -> dict[str, list[dict[str, Any]]]:
    """
    お客様へ渡すハイブリッドカタログ（Chapter1 企画 ＋ Chapter2 OEMセット）専用の物理的クリーン変換。
    原価・粗利・社内メモ・部署・社内方針・ピックアップ回数を一切含めないホワイトリスト方式。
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

    return {"proposals": clean_props, "oem_sets": clean_oems}


def build_hybrid_catalog_html(
    customer_name: str,
    buyer_name: str,
    sales_rep: str,
    catalog_title: str,
    greeting: str,
    clean_payload: dict[str, list[dict[str, Any]]],
) -> tuple[str, int]:
    """
    Chapter 1（企画ピックアップ）＋ Chapter 2（御社専用OEMセット比較）の
    1ファイル完結・JPEG自動圧縮ハイブリッドHTMLカタログを生成する。
    """
    esc = _html.escape
    today = datetime.now().strftime("%Y年%m月%d日")
    clean_props = clean_payload.get("proposals", [])
    clean_oems = clean_payload.get("oem_sets", [])

    ch1_blocks: list[str] = []
    for idx, item in enumerate(clean_props, 1):
        raw_png = build_proposal_visual_png(item, width=960, height=600)
        b64_jpg, _ = compress_image_to_jpeg_b64(raw_png, max_width=1200, quality=82)
        if "ご提案下代" in item:
            p_html = f"<div class='price'>御社ご提案下代：<strong>¥{int(item['ご提案下代']):,}</strong>（税別）<span> ／ 参考上代 ¥{int(item.get('想定上代', 0)):,}</span></div>"
        elif "想定上代" in item:
            p_html = f"<div class='price'>参考上代イメージ：<strong>¥{int(item['想定上代']):,}</strong>（税別）</div>"
        else:
            p_html = "<div class='price'>価格：ご要望ロットに応じて個別お見積りいたします</div>"

        note_html = (
            f"<div class='rep-note'>💬 営業おすすめポイント：{esc(item['営業コメント'])}</div>"
            if item.get("営業コメント")
            else ""
        )
        ch1_blocks.append(
            f"""
            <article class="card">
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
                </div>
              </div>
            </article>
            """
        )

    ch2_blocks: list[str] = []
    for o in clean_oems:
        items_li = "".join(f"<li>{esc(x)}</li>" for x in o["構成リスト"])
        if "一式ご提案下代" in o:
            op_html = f"<div class='price'>一式ご提案下代：<strong>¥{int(o['一式ご提案下代']):,}</strong>（税別）<span> ／ 想定上代 ¥{int(o.get('想定上代', 0)):,}</span></div>"
        elif "想定上代" in o:
            op_html = f"<div class='price'>参考上代イメージ：<strong>¥{int(o['想定上代']):,}</strong>（税別）</div>"
        else:
            op_html = "<div class='price'>一式価格：ご希望セット数に合わせて個別お見積り</div>"
        ch2_blocks.append(
            f"""
            <article class="oem-card">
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
            </article>
            """
        )

    ch1_section = (
        f"<section class='chapter'><div class='ch-head'>CHAPTER 01</div><h2>厳選・おすすめ企画ピックアップ（{len(clean_props)}点）</h2>{''.join(ch1_blocks)}</section>"
        if clean_props
        else ""
    )
    ch2_section = (
        f"<section class='chapter'><div class='ch-head'>CHAPTER 02</div><h2>御社専用 オリジナルセットご提案（{len(clean_oems)}案比較）</h2><div class='oem-grid'>{''.join(ch2_blocks)}</div></section>"
        if clean_oems
        else ""
    )

    html_doc = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{esc(catalog_title)} - {esc(customer_name)}様</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", "Hiragino Kaku Gothic ProN", sans-serif; background: #f8fafc; color: #0f172a; margin: 0; padding: 28px 16px; }}
  .wrap {{ max-width: 980px; margin: 0 auto; }}
  .cover {{ background: linear-gradient(125deg, #065f46 0%, #0f766e 60%, #115e59 100%); color: #fff; border-radius: 16px; padding: 32px 36px; margin-bottom: 28px; box-shadow: 0 12px 30px rgba(6,95,70,0.18); }}
  .cover .eyebrow {{ font-size: 0.84rem; letter-spacing: 0.14em; color: #a7f3d0; font-weight: 700; margin-bottom: 8px; }}
  .cover h1 {{ margin: 0 0 10px 0; font-size: 1.95rem; letter-spacing: 0.02em; }}
  .cover .to {{ font-size: 1.15rem; font-weight: 700; margin-bottom: 14px; color: #ecfdf5; }}
  .cover .msg {{ background: rgba(255,255,255,0.12); padding: 14px 18px; border-radius: 10px; line-height: 1.7; white-space: pre-wrap; font-size: 0.96rem; }}
  .chapter {{ margin-bottom: 30px; }}
  .ch-head {{ font-size: 0.78rem; font-weight: 900; letter-spacing: 0.18em; color: #047857; }}
  .chapter > h2 {{ margin: 4px 0 16px 0; font-size: 1.4rem; border-bottom: 2px solid #047857; padding-bottom: 6px; }}
  .card {{ background: #fff; border-radius: 14px; padding: 20px 24px; margin-bottom: 18px; border: 1px solid #e2e8f0; box-shadow: 0 4px 16px rgba(15,23,42,0.04); page-break-inside: avoid; }}
  .card-meta {{ display: flex; gap: 8px; align-items: center; flex-wrap: wrap; margin-bottom: 8px; }}
  .num {{ background: #0f172a; color: #fff; font-size: 0.78rem; font-weight: 800; padding: 2px 10px; border-radius: 999px; }}
  .num.green {{ background: #047857; }}
  .pill {{ background: #ecfdf5; color: #047857; font-size: 0.78rem; font-weight: 700; padding: 2px 10px; border-radius: 999px; }}
  .pill.soft {{ background: #f1f5f9; color: #334155; }}
  .code {{ color: #64748b; font-size: 0.8rem; font-weight: 600; }}
  h3 {{ margin: 4px 0 12px 0; font-size: 1.24rem; }}
  .grid-2 {{ display: grid; grid-template-columns: 1.25fr 1fr; gap: 20px; align-items: start; }}
  .sheet-img {{ width: 100%; border-radius: 10px; border: 1px solid #e2e8f0; display: block; }}
  .catch {{ color: #065f46; font-weight: 700; margin: 0 0 10px 0; line-height: 1.5; }}
  .feats {{ font-size: 0.9rem; color: #334155; line-height: 1.65; margin: 0 0 12px 0; }}
  .rep-note {{ background: #f0fdf4; border-left: 4px solid #10b981; padding: 8px 12px; font-size: 0.88rem; color: #065f46; margin-bottom: 12px; border-radius: 4px; }}
  .price {{ background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 8px; padding: 10px 12px; font-size: 0.94rem; color: #92400e; }}
  .oem-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap: 16px; }}
  .oem-card {{ background: #fff; border-radius: 14px; padding: 20px 22px; border: 1.5px solid #a7f3d0; box-shadow: 0 4px 16px rgba(4,120,87,0.06); page-break-inside: avoid; }}
  .oem-list {{ margin: 8px 0 12px 0; padding-left: 20px; line-height: 1.65; font-size: 0.92rem; color: #1e293b; }}
  .storage {{ font-size: 0.88rem; color: #475569; margin: 0 0 12px 0; }}
  footer {{ text-align: center; color: #475569; font-size: 0.88rem; padding: 16px; background: #fff; border-radius: 12px; border: 1px solid #e2e8f0; }}
  @media (max-width: 720px) {{ .grid-2 {{ grid-template-columns: 1fr; }} }}
  @media print {{ body {{ background: #fff; padding: 0; }} .card, .oem-card {{ box-shadow: none; }} }}
</style>
</head>
<body>
  <div class="wrap">
    <header class="cover">
      <div class="eyebrow">SPECIAL PROPOSAL BOOK ｜ 発行日：{today} ｜ 担当：{esc(sales_rep)}</div>
      <h1>{esc(catalog_title)}</h1>
      <div class="to">{esc(customer_name)}　{esc(buyer_name)} 様</div>
      <div class="msg">{esc(greeting)}</div>
    </header>
    {ch1_section}
    {ch2_section}
    <footer>
      気になる企画番号・セット案をお知らせいただければ、サンプル・詳細仕様・正式お見積りを迅速にご用意いたします。（担当：{esc(sales_rep)}）
    </footer>
  </div>
</body>
</html>
"""
    return html_doc, len(html_doc.encode("utf-8"))


def build_digest_summary_png(
    customer_name: str,
    catalog_title: str,
    clean_payload: dict[str, list[dict[str, Any]]],
) -> bytes:
    """メール本文やLINEにそのまま貼れるダイジェスト一覧PNGを生成する。"""
    items = clean_payload.get("proposals", [])
    oems = clean_payload.get("oem_sets", [])
    cols = 2
    rows = max(1, math.ceil(max(1, len(items)) / cols))
    card_w, card_h = 440, 275
    margin, gap = 24, 18
    header_h = 124
    oem_h = 110 if oems else 0
    footer_h = 48
    W = margin * 2 + card_w * cols + gap
    H = header_h + rows * card_h + (rows - 1) * gap + oem_h + margin + footer_h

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

    if oems:
        oy = header_h + rows * card_h + (rows - 1) * gap + 12
        draw.rounded_rectangle([margin, oy, W - margin, oy + 86], radius=10, fill="#ecfdf5", outline="#10b981", width=2)
        names = " ／ ".join(o["セット名"][:24] for o in oems[:2])
        draw.text((margin + 18, oy + 14), f"🧩 御社専用 オリジナルセット案も同時収録（全{len(oems)}案）", font=f_oem, fill="#065f46")
        draw.text((margin + 18, oy + 48), names, font=f_foot, fill="#047857")

    draw.text(
        (margin, H - 34),
        "詳細は添付のデジタルカタログ（HTMLファイル）をご覧ください。",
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
    """宛名・選んだ企画・OEMセットが自動反映されたメール件名＆本文を生成する。"""
    props = clean_payload.get("proposals", [])
    oems = clean_payload.get("oem_sets", [])
    total_cnt = len(props) + len(oems)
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

    body = (
        f"{customer_name}\n"
        f"{buyer_name} 様\n\n"
        f"いつも大変お世話になっております。{sales_rep}でございます。\n\n"
        f"{greeting}\n\n"
        f"今回、御社向けに厳選した企画を1冊にまとめたデジタルカタログ（HTMLファイル）を添付いたしました。\n"
        f"（一覧が一目でわかるダイジェスト画像もあわせてお送りいたします）\n\n"
        + "\n".join(lines)
        + "\n\n気になる企画番号・セット案がございましたら、ぜひお気軽にご返信ください。\n"
        f"サンプル手配・詳細お見積りとも迅速にご対応いたします。\n\n"
        f"担当：{sales_rep}"
    )
    return subject, body


def increment_pickup_counts(proposals: list[dict[str, Any]], picked_ids: list[str], today_str: str) -> int:
    """カタログ出力した企画の裏カウント『ピックアップ回数＋1』『最終提案日』を自動更新する。"""
    updated = 0
    picked_set = set(picked_ids)
    for p in proposals:
        if p["企画ID"] in picked_set:
            p["ピックアップ回数"] = int(p.get("ピックアップ回数", 0)) + 1
            p["最終提案日"] = today_str
            updated += 1
    return updated


# =========================================================================
# 4. Streamlit UI（セレクトショップ風 70%ギャラリー × 30%常時トレイ）
# =========================================================================
def _init_state() -> None:
    if "pcs_initialized" not in st.session_state:
        d = generate_dummy_studio_data()
        st.session_state["pcs_customers"] = d["customers"]
        st.session_state["pcs_proposals"] = d["proposals"]
        st.session_state["pcs_oem_sets"] = d["oem_sets"]
        st.session_state["pcs_mode"] = "gallery"  # "gallery" | "speed" | "oem"
        st.session_state["pcs_active_customer"] = "北関東コープ生活協同組合"
        st.session_state["pcs_tray_props"] = ["PR-2501", "PR-2502", "PR-2504"]
        st.session_state["pcs_tray_oems"] = ["OEM-A"]
        st.session_state["pcs_prop_comments"] = {
            "PR-2501": "春のペット防災特集にドンピシャのスリム設計です。",
        }
        st.session_state["pcs_speed_idx"] = 0
        st.session_state["pcs_digest_png"] = None
        st.session_state["pcs_page"] = 1
        st.session_state["pcs_initialized"] = True


def _inject_studio_css() -> None:
    st.markdown(
        """
        <style>
        .stApp { background-color: #f8fafc; }
        .block-container { max-width: 1380px; padding-top: 1.0rem; padding-bottom: 3rem; }
        .studio-topbar {
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 14px;
            padding: 12px 20px;
            margin-bottom: 14px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            box-shadow: 0 2px 10px rgba(15,23,42,0.03);
        }
        .studio-logo { font-size: 1.25rem; font-weight: 900; letter-spacing: 0.06em; color: #065f46; }
        .studio-sub { font-size: 0.8rem; color: #64748b; font-weight: 600; }
        .card-title-1line {
            font-size: 0.92rem; font-weight: 800; color: #0f172a;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            margin: 6px 0 4px 0;
        }
        .mini-badge {
            display: inline-block; padding: 2px 8px; border-radius: 999px;
            font-size: 0.72rem; font-weight: 700; margin-right: 4px;
        }
        .badge-ch { background: #ecfdf5; color: #047857; }
        .badge-hot { background: #fef2f2; color: #b91c1c; }
        .badge-wait { background: #eff6ff; color: #1d4ed8; }
        .badge-fix { background: #fffbeb; color: #b45309; }
        .badge-pick { float: right; color: #64748b; font-size: 0.74rem; font-weight: 700; }
        .tray-header {
            background: linear-gradient(120deg, #065f46 0%, #0f766e 100%);
            color: #ffffff; border-radius: 12px; padding: 12px 16px; margin-bottom: 12px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


@st.dialog("🔍 企画詳細・社内振り分け ＆ OEMセット仮投入", width="large")
def _open_proposal_detail_dialog(pid: str) -> None:
    props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    item = next((p for p in props if p["企画ID"] == pid), None)
    if not item:
        st.error("企画が見つかりませんでした。")
        return

    c_img, c_form = st.columns([1.25, 1.0])
    with c_img:
        st.image(build_proposal_visual_png(item, width=800, height=500), use_container_width=True)
        margin = round((item["標準下代"] - item["想定原価"]) / max(1, item["標準下代"]) * 100.0, 1)
        st.info(
            f"💰 社内採算：原価 **¥{item['想定原価']:,}** → 標準下代 **¥{item['標準下代']:,}**（粗利率 **{margin}%**）\n\n"
            f"📈 現場ピックアップ回数：**{item['ピックアップ回数']}回**（最終：{item['最終提案日']}）"
        )
    with c_form:
        st.markdown(f"#### {item['企画名']}")
        st.caption(f"企画ID：`{pid}` ｜ 当初提案：{item['提案年月']} ｜ 区分：{item['区分']}（{item['MOQ目安']}）")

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
            "今後の動き（方針）",
            ACTION_OPTIONS,
            index=ACTION_OPTIONS.index(item["動き"]) if item["動き"] in ACTION_OPTIONS else 0,
            key=f"dlg_act_{pid}",
        )
        new_reopen_m = item.get("再浮上月")
        if new_action == "⏸️ 季節待ち":
            new_reopen_m = st.selectbox(
                "再浮上させる月（60日前に自動注目）",
                list(range(1, 13)),
                index=(int(new_reopen_m) - 1) if new_reopen_m else 2,
                format_func=lambda m: f"{m}月（{((m - 3) % 12) + 1}月に再浮上）",
                key=f"dlg_m_{pid}",
            )
        else:
            new_reopen_m = None

        new_memo = st.text_area("社内方針・改良メモ（お客様カタログには一切出ません）", value=item["社内メモ"], height=76, key=f"dlg_memo_{pid}")

        bc1, bc2 = st.columns(2)
        if bc1.button("💾 振り分けを保存", type="primary", use_container_width=True):
            item["部署"] = new_dept
            item["販路"] = new_channels or ["生協"]
            item["動き"] = new_action
            item["再浮上月"] = new_reopen_m
            item["社内メモ"] = new_memo
            st.toast(f"『{item['企画名']}』の振り分けを保存しました！")
            st.rerun()

        oem_names = [s["セット名"] for s in st.session_state["pcs_oem_sets"]]
        target_oem_idx = st.selectbox("逆流投入先のOEMセット案", range(len(oem_names)), format_func=lambda i: oem_names[i], key=f"dlg_oem_sel_{pid}")
        if bc2.button("🧩 OEMセットの仮商品へ投入", use_container_width=True):
            target_set = st.session_state["pcs_oem_sets"][target_oem_idx]
            target_set["構成品"].append(
                {"品名": f"【仮】{item['企画名'][:18]}", "個数": 1, "原価": int(item["想定原価"]), "下代": int(item["標準下代"])}
            )
            st.toast(f"『{target_set['セットID']}』へ仮商品として投入しました！")
            st.rerun()


def _render_gallery_and_tray() -> None:
    props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    oem_sets: list[dict[str, Any]] = st.session_state["pcs_oem_sets"]
    cust_name = st.session_state["pcs_active_customer"]
    cust_info = st.session_state["pcs_customers"][cust_name]

    left_col, right_col = st.columns([7, 3], gap="large")

    # ================================================================
    # 左ペイン（70%）：セレクトショップ風 3列ビジュアルギャラリー
    # ================================================================
    with left_col:
        # 引き算の1行フィルターバー
        f1, f2, f3, f4, f5 = st.columns([2.1, 1.0, 1.3, 1.1, 1.1])
        kw = f1.text_input("検索", placeholder="🔍 キーワード（防災・トイレ・ライト等）", label_visibility="collapsed")
        f_dept = f2.selectbox("部署", ["全部署"] + DEPT_OPTIONS, label_visibility="collapsed")
        f_ch = f3.selectbox("販路", ["全販路"] + CHANNEL_OPTIONS, label_visibility="collapsed")
        only_hot = f4.toggle("🔥 優先のみ", value=False)
        show_archived = f5.toggle("🗃️ 見送り表示", value=False)

        # 絞り込み
        filtered = []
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
                blob = f"{p['企画ID']} {p['企画名']} {p['カテゴリ']} {p['キャッチ']} {p['特長']}"
                if any(tok not in blob for tok in kw.strip().split()):
                    continue
            filtered.append(p)

        s1, s2 = st.columns([3, 1.3])
        with s1:
            st.caption(f"展示中：**{len(filtered)}企画**（見送り非表示で粒ぞろい表示 ／ カードクリックで社内編集・OEM投入）")
        with s2:
            sort_by = st.selectbox("並び順", ["🔥 現場ピックアップ順", "📅 新着順"], label_visibility="collapsed")

        if sort_by == "🔥 現場ピックアップ順":
            filtered.sort(key=lambda x: (-int(x["ピックアップ回数"]), x["企画ID"]))
        else:
            filtered.sort(key=lambda x: x["提案年月"], reverse=True)

        # 18件ページング（380件になってもサクサク）
        per_page = 18
        total_pages = max(1, math.ceil(len(filtered) / per_page))
        page = min(st.session_state["pcs_page"], total_pages)
        page_items = filtered[(page - 1) * per_page : page * per_page]

        if not page_items:
            st.info("条件に合う企画がありません。フィルタを緩めてみてください。")
        else:
            # 3列ビジュアルカード（表面は最小3要素のみ！）
            for row_start in range(0, len(page_items), 3):
                row_slice = page_items[row_start : row_start + 3]
                gcols = st.columns(3, gap="medium")
                for c_idx, item in enumerate(row_slice):
                    pid = item["企画ID"]
                    in_tray = pid in st.session_state["pcs_tray_props"]
                    primary_ch = item["販路"][0] if item["販路"] else "共通"
                    act_short = item["動き"].split(" ")[0]
                    act_cls = "badge-hot" if "🔥" in item["動き"] else ("badge-fix" if "🔧" in item["動き"] else "badge-wait")
                    with gcols[c_idx]:
                        with st.container(border=True):
                            # ① 軽量サムネ画像（幅420px・カード面積の約75%）
                            st.image(build_proposal_visual_png(item, width=420, height=262), use_container_width=True)
                            # ② 1行タイトル ＋ 最小バッジ最大2個 ＋ ピック回数
                            st.markdown(
                                f"""
                                <div class="card-title-1line" title="{_html.escape(item['企画名'])}">{_html.escape(item['企画名'])}</div>
                                <div style="margin-bottom:8px;">
                                  <span class="mini-badge badge-ch">{_html.escape(primary_ch)}</span>
                                  <span class="mini-badge {act_cls}">{_html.escape(act_short)}</span>
                                  <span class="badge-pick">★{int(item['ピックアップ回数'])}</span>
                                </div>
                                """,
                                unsafe_allow_html=True,
                            )
                            # ③ 下部アクション（詳細モーダル ／ トレイ追加反転）
                            b1, b2 = st.columns([1, 1.3])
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

    # ================================================================
    # 右ペイン（30%）：常時固定「お客様専用カタログ・トレイ」
    # ================================================================
    with right_col:
        tray_p_ids: list[str] = st.session_state["pcs_tray_props"]
        tray_o_ids: list[str] = st.session_state["pcs_tray_oems"]
        prop_map = {p["企画ID"]: p for p in props}
        oem_map = {s["セットID"]: s for s in oem_sets}

        st.markdown(
            f"""
            <div class="tray-header">
              <div style="font-size:0.76rem; color:#a7f3d0; font-weight:700;">CATALOG TRAY ｜ お客様送付トレイ</div>
              <div style="font-size:1.15rem; font-weight:900; margin-top:2px;">🛍️ 企画 {len(tray_p_ids)}点 ＋ OEM {len(tray_o_ids)}案</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        # トレイ内の企画リスト（並び替え・削除・ひとことコメント）
        if tray_p_ids:
            st.caption("Chapter 1：選んだ企画（並び順＆営業コメント）")
            for idx, pid in enumerate(list(tray_p_ids)):
                p = prop_map.get(pid)
                if not p:
                    continue
                with st.container(border=True):
                    tc1, tc2 = st.columns([3.2, 1.2])
                    tc1.markdown(f"**{idx + 1}. {p['企画名'][:16]}**")
                    if tc2.button("✕", key=f"rm_p_{pid}", use_container_width=True):
                        st.session_state["pcs_tray_props"].remove(pid)
                        st.rerun()
                    cm = st.text_input(
                        "ひとこと",
                        value=st.session_state["pcs_prop_comments"].get(pid, ""),
                        placeholder="例：春の防災特集におすすめ！",
                        key=f"cmt_{pid}",
                        label_visibility="collapsed",
                    )
                    st.session_state["pcs_prop_comments"][pid] = cm

        # トレイ内のOEMセット（Chapter 2）
        st.caption("Chapter 2：合体するOEMセット案")
        for s in oem_sets:
            sid = s["セットID"]
            checked = sid in tray_o_ids
            nv = st.checkbox(f"🧩 {s['セット名'][:22]}", value=checked, key=f"tray_oem_chk_{sid}")
            if nv and sid not in tray_o_ids:
                tray_o_ids.append(sid)
            elif not nv and sid in tray_o_ids:
                tray_o_ids.remove(sid)

        st.divider()
        buyer_name = st.text_input("ご担当者様名", value=cust_info["担当"])
        sales_rep = st.text_input("自社担当", value="旭電機化成 営業部 佐藤")
        cat_title = st.text_input("カタログ表紙名", value="2027年春 先行企画＆オリジナル防災ご提案")
        price_mode = st.selectbox("価格表示ルール", list(PRICE_MODES.keys()), format_func=lambda k: PRICE_MODES[k])
        greeting = st.text_area(
            "挨拶文",
            value="御社売り場に合わせて厳選した先行企画と、オリジナル防災セット案を1冊のカタログにまとめました。",
            height=68,
        )

        clean_payload = build_clean_hybrid_catalog_payload(
            proposals=props,
            selected_prop_ids=tray_p_ids,
            prop_comments=st.session_state["pcs_prop_comments"],
            oem_sets=oem_sets,
            selected_oem_ids=tray_o_ids,
            price_mode=price_mode,
            customer_rate=float(cust_info["掛率"]),
        )

        if not clean_payload["proposals"] and not clean_payload["oem_sets"]:
            st.warning("左のギャラリーから企画を1点以上追加してください。")
            return

        html_doc, html_bytes_len = build_hybrid_catalog_html(
            customer_name=cust_name,
            buyer_name=buyer_name,
            sales_rep=sales_rep,
            catalog_title=cat_title,
            greeting=greeting,
            clean_payload=clean_payload,
        )
        mail_subj, mail_body = build_sales_email_draft(
            customer_name=cust_name,
            buyer_name=buyer_name,
            sales_rep=sales_rep,
            catalog_title=cat_title,
            greeting=greeting,
            clean_payload=clean_payload,
        )

        st.success(f"📎 JPEG自動圧縮済：**約 {html_bytes_len / 1024:.0f} KB**（メール添付OK・原価ゼロ）")
        if st.download_button(
            "📄 ① ハイブリッドHTMLカタログ保存",
            data=html_doc.encode("utf-8"),
            file_name=f"提案カタログ_{cust_name}_{datetime.now().strftime('%Y%m%d')}.html",
            mime="text/html",
            use_container_width=True,
            type="primary",
        ):
            increment_pickup_counts(props, tray_p_ids, datetime.now().strftime("%Y-%m-%d"))
            st.toast("ピックアップ回数を自動カウントしました！")

        if st.button("🖼️ ② 本文/LINE貼付用『まとめPNG』作成", use_container_width=True):
            st.session_state["pcs_digest_png"] = build_digest_summary_png(cust_name, cat_title, clean_payload)
            increment_pickup_counts(props, tray_p_ids, datetime.now().strftime("%Y-%m-%d"))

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


def _render_speed_triage_mode() -> None:
    props: list[dict[str, Any]] = st.session_state["pcs_proposals"]
    idx = st.session_state["pcs_speed_idx"] % len(props)
    item = props[idx]

    st.markdown("### ⚡ スピード仕分けモード（1枚ずつポチポチ押すだけで次へ！）")
    st.progress((idx + 1) / len(props), text=f"表示中：{idx + 1} / {len(props)} 件目（`{item['企画ID']}`）")

    c_img, c_ctrl = st.columns([1.3, 1.0], gap="large")
    with c_img:
        st.image(build_proposal_visual_png(item, width=800, height=500), use_container_width=True)
        st.caption(f"📝 現在の社内メモ：{item['社内メモ']}")
    with c_ctrl:
        st.markdown(f"#### {item['企画名']}")
        margin = round((item["標準下代"] - item["想定原価"]) / max(1, item["標準下代"]) * 100.0, 1)
        st.markdown(f"💰 原価 **¥{item['想定原価']:,}** → 下代 **¥{item['標準下代']:,}**（粗利率 **{margin}%**）")

        st.markdown("**① 部署を選ぶ**")
        sel_dept = st.radio("部署", DEPT_OPTIONS, index=DEPT_OPTIONS.index(item["部署"]), horizontal=True, label_visibility="collapsed", key=f"sp_d_{idx}")
        st.markdown("**② 販路を選ぶ（複数OK）**")
        sel_ch = st.multiselect("販路", CHANNEL_OPTIONS, default=item["販路"], label_visibility="collapsed", key=f"sp_c_{idx}")
        reopen_m = st.selectbox(
            "⏸️ 季節待ちの場合の再浮上月",
            list(range(1, 13)),
            index=(int(item["再浮上月"]) - 1) if item.get("再浮上月") else 2,
            format_func=lambda m: f"{m}月（60日前に自動注目）",
            key=f"sp_m_{idx}",
        )

        st.markdown("**③ 動きを決定（押した瞬間に保存して次へ！）**")
        b1, b2 = st.columns(2)
        b3, b4 = st.columns(2)

        def _commit_and_next(action_label: str) -> None:
            item["部署"] = sel_dept
            item["販路"] = sel_ch or ["生協"]
            item["動き"] = action_label
            item["再浮上月"] = reopen_m if action_label == "⏸️ 季節待ち" else None
            st.session_state["pcs_speed_idx"] = (idx + 1) % len(props)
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

        st.write("")
        n1, n2 = st.columns(2)
        if n1.button("◀ 前の1枚へ", use_container_width=True):
            st.session_state["pcs_speed_idx"] = (idx - 1) % len(props)
            st.rerun()
        if n2.button("スキップして次へ ▶", use_container_width=True):
            st.session_state["pcs_speed_idx"] = (idx + 1) % len(props)
            st.rerun()


def _render_oem_bridge_mode() -> None:
    oem_sets: list[dict[str, Any]] = st.session_state["pcs_oem_sets"]
    cust_name = st.session_state["pcs_active_customer"]
    rate = float(st.session_state["pcs_customers"][cust_name]["掛率"])

    st.markdown(f"### 🧩 OEMセット連携ボード（提案先：{cust_name} ／ 掛率 {int(rate * 100)}%）")
    st.caption("ギャラリーの詳細モーダルから『🧩 OEMセットの仮商品へ投入』した未発売企画が、ここに即座に組み込まれて採算計算されます。")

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

                df_parts = pd.DataFrame(s["構成品"])
                st.dataframe(df_parts, use_container_width=True, hide_index=True)

                if st.button(
                    "✓ ハイブリッドカタログに追加済" if in_tray else "🛍️ ハイブリッドカタログ（Chapter 2）へ追加",
                    key=f"oem_add_{sid}",
                    use_container_width=True,
                    type="primary" if in_tray else "secondary",
                ):
                    if in_tray:
                        st.session_state["pcs_tray_oems"].remove(sid)
                    else:
                        st.session_state["pcs_tray_oems"].append(sid)
                    st.rerun()


def main() -> None:
    st.set_page_config(
        page_title="PROPOSAL & OEM STUDIO（セレクトショップ風ダミー試作）",
        page_icon="✦",
        layout="wide",
    )
    _init_state()
    _inject_studio_css()

    # 上部スタイリッシュ1行バー
    t1, t2, t3, t4, t5 = st.columns([2.2, 1.8, 1.3, 1.2, 1.2])
    with t1:
        st.markdown(
            "<div class='studio-logo'>✦ PROPOSAL & OEM STUDIO</div>"
            "<div class='studio-sub'>企画カタログ × OEMセット × メール送付（ダミー試作）</div>",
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
            "🛍️ ギャラリー＆作成",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] == "gallery" else "secondary",
        ):
            st.session_state["pcs_mode"] = "gallery"
            st.rerun()
    with t4:
        if st.button(
            "⚡ スピード仕分け",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] == "speed" else "secondary",
        ):
            st.session_state["pcs_mode"] = "speed"
            st.rerun()
    with t5:
        if st.button(
            "🧩 OEMセット連携",
            use_container_width=True,
            type="primary" if st.session_state["pcs_mode"] == "oem" else "secondary",
        ):
            st.session_state["pcs_mode"] = "oem"
            st.rerun()

    st.divider()

    mode = st.session_state["pcs_mode"]
    if mode == "gallery":
        _render_gallery_and_tray()
    elif mode == "speed":
        _render_speed_triage_mode()
    else:
        _render_oem_bridge_mode()


if __name__ == "__main__":
    main()
