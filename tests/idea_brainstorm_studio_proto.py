# -*- coding: utf-8 -*-
"""
新商品ブレスト・アイデア工房（ダミー試作）
================================================================
・入口① 🧬 強制掛け算ガチャ（EC急上昇のお悩み × 自社の得意技）
・入口② 🔄 Amazon / Makuake「生協・量販向け翻訳機」
・入口③ 📚 過去の企画提案から発展（リメイク会議）
・💬 言葉で意見交換しながら、右側の新商品企画シートをリアルタイム進化
・📄 1枚企画提案シートPNG出力 ＆ 企画候補リストへ保存

100%ダミーデータ専用の独立プロトタイプ（本番 app.py・実データとは完全分離）。
起動コマンド:
    python -m streamlit run tests/idea_brainstorm_studio_proto.py --server.port 8507
"""
from __future__ import annotations

import io
import os
import random
import re
from datetime import datetime
from typing import Any

import streamlit as st
from PIL import Image, ImageDraw, ImageFont

# =========================================================================
# 1. 定数・マスタ・フォント解決
# =========================================================================
EC_TREND_PAINS = [
    {"id": "car", "label": "🚗 車中泊・大雪渋滞の不安", "tag": "車載防災", "need": "狭い車内で電源やトイレ・明かりに困る", "price_band": 2480},
    {"id": "pet", "label": "🐶 ペット同伴避難・お散歩", "tag": "ペット防災", "need": "愛犬・愛猫とすぐ逃げられるコンパクト用品がない", "price_band": 2980},
    {"id": "senior", "label": "👵 高齢の親の一人暮らし見守り", "tag": "シニア安心", "need": "細かい文字や複雑な充電操作が難しく使われない", "price_band": 1680},
    {"id": "entry", "label": "📦 玄関の置き配・段ボール山積み", "tag": "玄関収納", "need": "通販の空き箱やハサミが玄関で散らかる", "price_band": 1980},
    {"id": "blackout", "label": "⚡ 夜の停電・足元の暗闇ストレス", "tag": "停電対策", "need": "いざ停電した時に懐中電灯の場所が分からない", "price_band": 1780},
    {"id": "smallroom", "label": "🏠 ワンルーム・省スペース備蓄", "tag": "省スペース", "need": "防災グッズはダサくて場所を取るので部屋に置けない", "price_band": 2280},
    {"id": "summer", "label": "☀️ 猛暑・梅雨の衛生＆熱中症", "tag": "季節快適", "need": "夏のキッチン・外出先の暑さとニオイが不快", "price_band": 1580},
]

COMPANY_STRENGTHS = [
    {"id": "led", "label": "💡 LEDライト・停電自動点灯", "tech": "高輝度LED＋自動点灯センサー", "cost_base": 410},
    {"id": "magnet", "label": "🧲 強力マグネット壁面固定", "tech": "冷蔵庫・玄関ドアにピタッと貼れる構造", "cost_base": 320},
    {"id": "toilet", "label": "🚽 消臭・長期保存トイレ凝固剤", "tech": "15年保存凝固剤＋透けない防臭袋", "cost_base": 620},
    {"id": "bigbtn", "label": "🔘 大文字・手袋でも押せる大型ボタン", "tech": "シニア配慮のユニバーサル大型スイッチ", "cost_base": 290},
    {"id": "fold", "label": "📐 折りたたみ・A4スリム設計", "tech": "本棚や隙間にスッと収まる薄型成形", "cost_base": 460},
    {"id": "battery", "label": "🔋 乾電池式（充電劣化ゼロ）", "tech": "どこでも手に入る単3/単4乾電池駆動", "cost_base": 340},
    {"id": "cutter", "label": "✂️ 安全カバー付きカッター・便利刃", "tech": "指を切らない安心設計の生活便利ツール", "cost_base": 360},
]

BUZZ_SAMPLES = {
    "Makuake：高機能アウトドアLED（¥6,800）": {
        "url": "https://www.makuake.com/project/dummy-outdoor-led/",
        "title": "極薄アルミ削り出し・無段階調光＆モバイルバッテリー内蔵キャンプLEDランタン",
        "desc": "クラウドファンディングで1,800万円突破。USB-C急速充電、防水IP67、専用アプリ連携、アルミボディで高耐久。価格6,800円。キャンプ好きの30〜40代男性に大ヒット中。",
        "orig_price": 6800,
    },
    "Amazon：電動ダンボールカッター（¥3,980）": {
        "url": "https://www.amazon.co.jp/dp/B0DUMMY001",
        "title": "コードレス充電式 電動ダンボールカッター（DIY・梱包解体用）",
        "desc": "月間3,000個販売。通販ダンボールの解体がラクとSNSでバズり中。ただしレビューでは『重い』『充電が切れると使えない』『高齢者には少し怖い』という★2〜★3不満が多数。価格3,980円。",
        "orig_price": 3980,
    },
    "SNSバズ：おしゃれペット防災リュック（¥7,480）": {
        "url": "https://www.amazon.co.jp/dp/B0DUMMY002",
        "title": "インテリアに馴染む北欧風ペット用非常持出12点リュック",
        "desc": "インスタで話題。犬猫用の折りたたみ皿・リード・トイレシート・保温毛布入り。見た目は最高だが『価格が高くて手が出ない』『大きすぎて玄関に置けない』との声あり。価格7,480円。",
        "orig_price": 7480,
    },
}

PAST_PROPOSALS = [
    {
        "id": "PAST-01",
        "title": "コンパクトLED防災ランタン",
        "ym": "2025-09",
        "status": "採用・商品化",
        "catch": "停電時にサッと照らせる定番乾電池ランタン",
        "msrp": 1650,
        "features": ["乾電池式", "持ち運びハンドル", "連続点灯24時間"],
    },
    {
        "id": "PAST-02",
        "title": "折りたたみ段ボールストッカー",
        "ym": "2026-01",
        "status": "提案中",
        "catch": "玄関の通販ダンボールをスリムに15枚収納",
        "msrp": 1980,
        "features": ["幅16cmスリム", "キャスター付き", "置いたまま紐通し可"],
    },
    {
        "id": "PAST-03",
        "title": "非常用トイレ凝固剤50回セット",
        "ym": "2025-11",
        "status": "ヒット商品化",
        "catch": "A4サイズで本棚に収まる長期保存トイレ",
        "msrp": 3480,
        "features": ["15年保存", "黒色防臭袋", "A4スリム箱"],
    },
    {
        "id": "PAST-04",
        "title": "電池チェッカーPro",
        "ym": "2024-12",
        "status": "ヒット商品化",
        "catch": "家中の電池残量をひと目で判定するロングセラー",
        "msrp": 1200,
        "features": ["単1〜単5・ボタン電池対応", "電池不要で測定", "コンパクト設計"],
    },
]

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
# 2. 純粋アイデア生成・翻訳・壁打ちエンジン（API不要で即動作）
# =========================================================================
def generate_gacha_ideas(
    pain_id: str, strength_id: str, target_channel: str = "生協"
) -> list[dict[str, Any]]:
    """『EC急上昇のお悩み × 自社の得意技』から方向性の異なる3つの新商品アイデアを生成する。"""
    pain = next((p for p in EC_TREND_PAINS if p["id"] == pain_id), EC_TREND_PAINS[0])
    stren = next((s for s in COMPANY_STRENGTHS if s["id"] == strength_id), COMPANY_STRENGTHS[0])

    base_msrp = int(pain["price_band"])
    base_cost = int(stren["cost_base"])
    short_pain = pain["tag"]
    short_tech = stren["label"].split(" ", 1)[-1]

    ideas = [
        {
            "idea_id": f"GACHA-{pain_id[:3].upper()}-{strength_id[:3].upper()}-1",
            "source_badge": f"掛け算：{short_pain} × {short_tech}",
            "title": f"{short_pain}専用 {short_tech}プラス（王道モデル）",
            "target": f"{target_channel}のファミリー・実用重視層",
            "channels": [target_channel, "量販"],
            "msrp": base_msrp,
            "target_cost": int(round(base_msrp * 0.28 / 10) * 10),
            "catch": f"『{pain['need']}』を、{stren['tech']}で一発解決！",
            "features": [
                f"{stren['tech']}を採用し毎日迷わず使える",
                f"{short_pain}シーンを想定した省スペース設計",
                "日本語大文字パッケージで売り場視認性◎",
            ],
            "diff_point": "高価な専門品より機能を絞り、買いやすい上代と安心操作を実現",
        },
        {
            "idea_id": f"GACHA-{pain_id[:3].upper()}-{strength_id[:3].upper()}-2",
            "source_badge": f"掛け算：{short_pain} × シニア/生協特化",
            "title": f"あんしん大文字 {short_pain}サポート（{short_tech}）",
            "target": "生協組合員・シニア世帯・親へのプレゼント層",
            "channels": ["生協", "法人・防災"],
            "msrp": max(1280, base_msrp - 300),
            "target_cost": int(round(max(1280, base_msrp - 300) * 0.27 / 10) * 10),
            "catch": "説明書を読まなくても使える。シニアにも優しい安心設計。",
            "features": [
                "大きな押しボタン＆ひと目で分かる日本語表記",
                "充電忘れの心配がない乾電池・シンプル構造",
                f"{stren['tech']}で『いざという時』も迷わない",
            ],
            "diff_point": "Amazonの海外製にはない『高齢者の使いやすさ・日本語安心感』で独占",
        },
        {
            "idea_id": f"GACHA-{pain_id[:3].upper()}-{strength_id[:3].upper()}-3",
            "source_badge": f"掛け算：{short_pain} × インテリア/EC映え",
            "title": f"部屋に馴染むくすみカラー {short_pain}スマート（{short_tech}）",
            "target": "Amazon・楽天の一人暮らし・30代女性層",
            "channels": ["Amazon・EC", "量販"],
            "msrp": base_msrp + 300,
            "target_cost": max(base_cost, int(round((base_msrp + 300) * 0.26 / 10) * 10)),
            "catch": "出しっぱなしでもおしゃれ。普段使いからもしもまでシームレス。",
            "features": [
                "くすみベージュ＆グレージュの2色展開",
                f"{stren['tech']}を生活感の出ないスリム筐体へ凝縮",
                "Amazon小型FBAサイズ枠に収まる高粗利パッケージ",
            ],
            "diff_point": "既存の無骨な防災/雑貨デザインと差別化し、SNS・ギフト需要を獲得",
        },
    ]
    return ideas


def translate_buzz_product(url: str, title: str, desc: str, orig_price: int = 4980) -> list[dict[str, Any]]:
    """Amazon / クラファン（Makuake等）のバズ商品を『生協／量販／EC改良』の3販路へ自動翻訳する。"""
    clean_t = re.sub(r"\s+", " ", str(title or "")).strip()[:28] or "注目トレンド商品"
    base_p = max(1200, int(orig_price or 4980))

    coop_msrp = min(2480, max(1280, int(round(base_p * 0.35 / 100) * 100 - 20)))
    retail_msrp = min(1980, max(980, int(round(base_p * 0.30 / 100) * 100 - 20)))
    ec_msrp = min(3280, max(1680, int(round(base_p * 0.52 / 100) * 100 - 20)))

    # 不満キーワードを拾って改良ポイントへ反映
    pain_fixes: list[str] = []
    if any(k in desc for k in ["重い", "大きい", "場所"]):
        pain_fixes.append("軽量＆コンパクト設計へスリム化")
    if any(k in desc for k in ["充電", "アプリ", "複雑"]):
        pain_fixes.append("充電劣化ゼロの乾電池＆ワンタッチ操作へ簡略化")
    if any(k in desc for k in ["高い", "価格", "手が出ない"]):
        pain_fixes.append("過剰機能を削ぎ落とし手に取りやすい価格帯へ圧縮")
    if any(k in desc for k in ["怖い", "高齢者", "シニア"]):
        pain_fixes.append("安全カバー＆大文字表示でシニアも安心")
    if not pain_fixes:
        pain_fixes.append("過剰スペックを省いて日常で本当に使う機能だけ厳選")

    return [
        {
            "idea_id": "TRANS-COOP-01",
            "source_badge": f"🔄 生協カタログ翻訳（元価格 ¥{base_p:,} → ¥{coop_msrp:,}）",
            "title": f"【生協翻訳版】かんたん安心 {clean_t[:16]}",
            "target": "生協組合員・シニア＆ファミリー層",
            "channels": ["生協", "法人・防災"],
            "msrp": coop_msrp,
            "target_cost": int(round(coop_msrp * 0.27 / 10) * 10),
            "catch": f"話題の便利さを、ご家庭で毎日迷わず使える安心価格（¥{coop_msrp:,}）に。",
            "features": [
                pain_fixes[0],
                "アプリや難しい設定一切なし・大文字日本語ガイド付",
                "カタログ1枠で機能が伝わるわかりやすいビジュアル構成",
            ],
            "diff_point": f"元商品（¥{base_p:,}）のオーバースペックを削ぎ落とし、生協の売れ筋帯へ着地",
            "ref_url": url,
        },
        {
            "idea_id": "TRANS-RETAIL-01",
            "source_badge": f"🔄 量販・ホムセン翻訳（元価格 ¥{base_p:,} → ¥{retail_msrp:,}）",
            "title": f"【量販エンド棚版】パッと使える {clean_t[:16]}",
            "target": "ホームセンター・ドラッグストアのついで買い層",
            "channels": ["量販"],
            "msrp": retail_msrp,
            "target_cost": int(round(retail_msrp * 0.28 / 10) * 10),
            "catch": "店頭で3秒で良さが伝わる！手に取りやすいエントリー価格モデル。",
            "features": [
                "フック掛け＆自立両対応のアイキャッチ台紙パッケージ",
                pain_fixes[-1],
                "既存工場・定番パーツ流用で初期金型コストを最小化",
            ],
            "diff_point": "衝動買いしやすい¥1,000〜¥1,980帯で回転数を狙う設計",
            "ref_url": url,
        },
        {
            "idea_id": "TRANS-EC-01",
            "source_badge": f"🔄 Amazon/EC不満解消版（元価格 ¥{base_p:,} → ¥{ec_msrp:,}）",
            "title": f"【EC改良版】弱点克服 {clean_t[:16]}",
            "target": "Amazon・楽天のレビュー重視・失敗したくない購入層",
            "channels": ["Amazon・EC", "法人・防災"],
            "msrp": ec_msrp,
            "target_cost": int(round(ec_msrp * 0.25 / 10) * 10),
            "catch": "競合レビューの不満を徹底解消。日本メーカー企画の安心クオリティ。",
            "features": [
                " / ".join(pain_fixes[:2]),
                "日本メーカーの品質検品＆わかりやすい図解取説",
                "FBA配送サイズ最適化で広告をかけても粗利が残る設計",
            ],
            "diff_point": "元商品の★2〜★3不満を正面から潰してサブ画像比較表で勝つ",
            "ref_url": url,
        },
    ]


def remix_past_proposal(past_item: dict[str, Any]) -> list[dict[str, Any]]:
    """過去の自社企画から『省コスト／シニア特化／防災＆普段使い兼用』の3発展案を生成する。"""
    t = past_item["title"]
    m = int(past_item["msrp"])
    return [
        {
            "idea_id": f"REMIX-{past_item['id']}-1",
            "source_badge": f"📚 過去企画リメイク：{past_item['id']} → 普段使い兼用進化",
            "title": f"玄関に飾れる {t}（マグネット・くすみカラー版）",
            "target": "一人暮らし・新生活・生協ヤングファミリー層",
            "channels": ["生協", "Amazon・EC"],
            "msrp": m + 200,
            "target_cost": int(round((m + 200) * 0.27 / 10) * 10),
            "catch": f"名作『{t}』を、しまい込まずに毎日使えるおしゃれ仕様へアップデート。",
            "features": [
                "既存金型ベースで色変更＋マグネット固定を追加",
                "インテリアに馴染むくすみカラー＆専用帯パッケージ",
                f"過去実績あり（{past_item['status']}）のため企画通りやすい",
            ],
            "diff_point": "ゼロから作らず既存資産のアップデートで開発期間を半分以下に短縮",
        },
        {
            "idea_id": f"REMIX-{past_item['id']}-2",
            "source_badge": f"📚 過去企画リメイク：{past_item['id']} → シニア・介護特化",
            "title": f"大きな文字＆ワンタッチ {t}（あんしんシニア版）",
            "target": "生協シニア層・ドラッグストア・自治体配布",
            "channels": ["生協", "法人・防災"],
            "msrp": m,
            "target_cost": int(round(m * 0.27 / 10) * 10),
            "catch": f"『{t}』の使いやすさをさらに磨き、高齢の方でも迷わず使える安心版に。",
            "features": [
                "操作ボタンの大型化＆視認性の高いコントラスト配色",
                "文字サイズ1.5倍の見やすい取説＆パッケージ",
                "敬老の日・親へのプレゼント特集にも展開可能",
            ],
            "diff_point": "生協カタログで圧倒的に強い『シニア配慮』へ切り口を特化",
        },
        {
            "idea_id": f"REMIX-{past_item['id']}-3",
            "source_badge": f"📚 過去企画リメイク：{past_item['id']} → 法人・セット組込版",
            "title": f"スリム備蓄・ノベルティ対応 {t}（法人・OEM版）",
            "target": "法人備蓄・企業ノベルティ・防災セット組込先",
            "channels": ["法人・防災", "量販"],
            "msrp": max(980, m - 200),
            "target_cost": int(round(max(980, m - 200) * 0.28 / 10) * 10),
            "catch": f"白無地箱＆名入れスペース付きで、企業配布・防災セットへそのまま組込OK。",
            "features": [
                "名入れシールやオリジナル帯が映えるシンプル筐体",
                "OEM防災セットパズルの1パーツとしても即流用可能",
                "簡易包装化でコストダウン＆大量ロット対応",
            ],
            "diff_point": "単品売りだけでなくOEMセット案件の差別化パーツとして二重に売れる",
        },
    ]


def apply_brainstorm_feedback(
    draft: dict[str, Any], user_msg: str
) -> tuple[dict[str, Any], str]:
    """
    ユーザーの言葉での意見・ツッコミを解釈し、企画シート（draft）をリアルタイム更新＋パートナー返答を生成。
    """
    updated = {
        **draft,
        "features": list(draft.get("features", [])),
        "channels": list(draft.get("channels", [])),
    }
    msg = str(user_msg or "").strip()
    reply_parts: list[str] = []

    # 1) 価格・値下げ要望（例：「1500円以下にしたい」「安くしたい」）
    m_price = re.search(r"([0-9,]{3,5})\s*円", msg)
    if m_price:
        new_p = int(m_price.group(1).replace(",", ""))
        if 300 <= new_p <= 50_000:
            updated["msrp"] = new_p
            updated["target_cost"] = int(round(new_p * 0.27 / 10) * 10)
            reply_parts.append(
                f"上代目標を **¥{new_p:,}** へ調整しました！卸・EC両方で粗利を残すための目標原価目安は **¥{updated['target_cost']:,}以内** に自動逆算しています。"
            )
    elif any(k in msg for k in ["安く", "下げ", "コスパ", "コスト"]):
        new_p = max(780, int(round((int(updated["msrp"]) - 300) / 100) * 100 - 20))
        updated["msrp"] = new_p
        updated["target_cost"] = int(round(new_p * 0.27 / 10) * 10)
        reply_parts.append(f"手に取りやすい価格帯として上代を **¥{new_p:,}**（目標原価 **¥{updated['target_cost']:,}**）へ引き下げました！")

    # 2) 乾電池式
    if any(k in msg for k in ["乾電池", "電池式", "電池"]):
        ft = "充電劣化の心配ゼロ！市販の単3/単4乾電池駆動"
        if ft not in updated["features"]:
            updated["features"] = [ft] + updated["features"][:3]
        reply_parts.append("乾電池式への変更、長期備蓄＆シニア層にめちゃくちゃ効きます！特長トップへ反映しました。")

    # 3) マグネット・壁掛け
    if any(k in msg for k in ["マグネット", "磁石", "玄関", "冷蔵庫", "貼れる"]):
        ft = "冷蔵庫・玄関ドアにピタッと貼れる強力マグネット内蔵"
        if ft not in updated["features"]:
            updated["features"] = [ft] + updated["features"][:3]
        if "マグネット" not in updated["title"]:
            updated["title"] = f"マグネット付 {updated['title']}"
        reply_parts.append("玄関や冷蔵庫に貼れると『しまい込まない防災』になって一気に売れますね！商品名と特長に追加しました。")

    # 4) 高齢者・シニア・生協
    if any(k in msg for k in ["高齢", "シニア", "生協", "大文字", "簡単"]):
        if "生協" not in updated["channels"]:
            updated["channels"].insert(0, "生協")
        ft = "手袋でも押せる大型スイッチ＆大文字日本語ガイド"
        if ft not in updated["features"]:
            updated["features"] = [ft] + updated["features"][:3]
        updated["target"] = "生協組合員・シニア世帯・親へのギフト層"
        reply_parts.append("生協＆シニア配慮へ寄せました！『迷わず押せる大型スイッチ＋大文字日本語』は海外製に勝てる最強の差別化です。")

    # 5) 色・デザイン・くすみカラー
    if any(k in msg for k in ["くすみ", "おしゃれ", "色", "カラー", "インテリア", "女性"]):
        ft = "部屋に馴染むくすみカラー（ベージュ／グレージュ）展開"
        if ft not in updated["features"]:
            updated["features"] = [ft] + updated["features"][:3]
        if "Amazon・EC" not in updated["channels"]:
            updated["channels"].append("Amazon・EC")
        reply_parts.append("インテリアに馴染むくすみカラー、ECでも生協でも写真映えが段違いになります！特長へ反映しました。")

    # 6) 法人・ノベルティ・防災セット兼用
    if any(k in msg for k in ["法人", "ノベルティ", "名入れ", "防災セット", "OEM"]):
        if "法人・防災" not in updated["channels"]:
            updated["channels"].append("法人・防災")
        ft = "名入れスペース確保＆OEM防災セット組込にも対応"
        if ft not in updated["features"]:
            updated["features"] = [ft] + updated["features"][:3]
        reply_parts.append("法人ノベルティ＆OEM防災セット組込にも回せると、初回ロットのハードルが一気に下がりますね！")

    # 7) 軽く・小さく・スリム
    if any(k in msg for k in ["軽く", "軽量", "小さく", "コンパクト", "スリム", "薄く"]):
        ft = "ポケットや隙間に収まる軽量・スリム設計"
        if ft not in updated["features"]:
            updated["features"] = [ft] + updated["features"][:3]
        reply_parts.append("軽量スリム化は配送コスト削減（EC送料圧縮）にも直結して一石二鳥です！特長へ反映しました。")

    if not reply_parts:
        # 自由意見も特長・差別化メモへ柔軟に反映
        short_note = msg[:32]
        updated["features"] = [f"改良ポイント：{short_note}"] + updated["features"][:3]
        updated["diff_point"] = f"{updated.get('diff_point', '')} ／ 追加アイデア：{short_note}"
        reply_parts.append(
            f"なるほど、『{short_note}』という切り口、すごく面白いですね！企画シートの特長＆差別化ポイントへ即反映しました。"
            "さらに『価格帯』『色展開』『生協向けかEC向けか』など遠慮なくツッコミを入れてみてください！"
        )

    updated["features"] = updated["features"][:4]
    return updated, "\n".join(reply_parts)


def build_idea_proposal_sheet_png(draft: dict[str, Any], proposer: str = "水原") -> bytes:
    """壁打ちで生まれた新商品アイデアを1枚の企画提案シートPNG（960x600px・豆腐文字ゼロ）として出力する。"""
    W, H = 960, 600
    img = Image.new("RGB", (W, H), "#ffffff")
    draw = ImageDraw.Draw(img)

    f_eyebrow = _load_font(18, bold=True)
    f_title = _load_font(34, bold=True)
    f_h2 = _load_font(20, bold=True)
    f_body = _load_font(19, bold=False)
    f_price = _load_font(30, bold=True)

    # 上部エメラルドヘッダー
    draw.rectangle([0, 0, W, 92], fill="#065f46")
    draw.text((28, 16), f"NEW PRODUCT IDEA SHEET  ｜  起案：{proposer}  ｜  {datetime.now().strftime('%Y/%m/%d')}", font=f_eyebrow, fill="#a7f3d0")
    draw.text((28, 44), str(draft.get("title", "新商品アイデア"))[:26], font=f_title, fill="#ffffff")

    # 左カラム：ターゲット・キャッチ・差別化
    draw.rounded_rectangle([24, 114, 596, 214], radius=12, fill="#ecfdf5", outline="#10b981", width=2)
    draw.text((40, 126), "キャッチコピー", font=f_eyebrow, fill="#047857")
    cy = 152
    for ln in _wrap(f"「{draft.get('catch', '')}」", 26)[:2]:
        draw.text((40, cy), ln, font=f_h2, fill="#064e3b")
        cy += 28

    draw.text((28, 234), "■ 主な仕様・アピールポイント", font=f_h2, fill="#0f172a")
    fy = 270
    for idx, ft in enumerate(draft.get("features", [])[:4], 1):
        for ln in _wrap(f"{idx}. {ft}", 28)[:2]:
            draw.text((34, fy), ln, font=f_body, fill="#334155")
            fy += 28
        fy += 6

    draw.rounded_rectangle([24, 480, 596, 574], radius=10, fill="#f8fafc", outline="#cbd5e1", width=2)
    draw.text((40, 492), "■ 競合との差別化・勝ち筋", font=f_eyebrow, fill="#1e3a8a")
    dy = 518
    for ln in _wrap(str(draft.get("diff_point", "")), 30)[:2]:
        draw.text((40, dy), ln, font=_load_font(16), fill="#334155")
        dy += 24

    # 右カラム：想定売価・目標原価・狙う販路・ターゲット
    draw.rounded_rectangle([620, 114, W - 24, 326], radius=12, fill="#fffbeb", outline="#f59e0b", width=3)
    draw.text((642, 130), "想定上代（税別）", font=f_eyebrow, fill="#92400e")
    draw.text((642, 158), f"¥{int(draft.get('msrp', 1980)):,}", font=f_price, fill="#b91c1c")
    draw.line([642, 212, W - 46, 212], fill="#fde68a", width=2)
    draw.text((642, 224), "目標原価目安（粗利確保ライン）", font=_load_font(15, bold=True), fill="#92400e")
    draw.text((642, 250), f"¥{int(draft.get('target_cost', 540)):,} 以内", font=_load_font(26, bold=True), fill="#0f172a")
    draw.text((642, 290), "※卸・EC両対応の目安ライン", font=_load_font(14), fill="#78350f")

    draw.rounded_rectangle([620, 344, W - 24, 574], radius=12, fill="#f8fafc", outline="#cbd5e1", width=2)
    draw.text((642, 360), "■ 狙う販路", font=f_eyebrow, fill="#065f46")
    ch_str = " ／ ".join(draft.get("channels", ["生協", "量販"]))
    draw.text((642, 388), ch_str[:18], font=f_h2, fill="#047857")
    draw.text((642, 430), "■ 想定ターゲット", font=f_eyebrow, fill="#334155")
    ty = 458
    for ln in _wrap(str(draft.get("target", "")), 16)[:3]:
        draw.text((642, ty), ln, font=_load_font(17), fill="#1e293b")
        ty += 26

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


# =========================================================================
# 3. Streamlit UI
# =========================================================================
def _init_state() -> None:
    if "ibs_init" not in st.session_state:
        init_ideas = generate_gacha_ideas("blackout", "magnet", "生協")
        st.session_state["ibs_candidates"] = init_ideas
        st.session_state["ibs_active_draft"] = dict(init_ideas[0])
        st.session_state["ibs_chat_log"] = [
            {
                "role": "partner",
                "text": "企画会議スタート！左の『ガチャ』『Amazon/クラファン翻訳』『過去企画リメイク』からタネを選ぶか、下のチャットで自由に「もっと安くしたい」「乾電池式にしたい」とツッコミを入れてみてください！",
            }
        ]
        st.session_state["ibs_saved_ideas"] = []
        st.session_state["ibs_pain_id"] = "blackout"
        st.session_state["ibs_strength_id"] = "magnet"
        st.session_state["ibs_trans_url"] = BUZZ_SAMPLES["Makuake：高機能アウトドアLED（¥6,800）"]["url"]
        st.session_state["ibs_trans_title"] = BUZZ_SAMPLES["Makuake：高機能アウトドアLED（¥6,800）"]["title"]
        st.session_state["ibs_trans_desc"] = BUZZ_SAMPLES["Makuake：高機能アウトドアLED（¥6,800）"]["desc"]
        st.session_state["ibs_trans_price"] = BUZZ_SAMPLES["Makuake：高機能アウトドアLED（¥6,800）"]["orig_price"]
        st.session_state["ibs_sheet_png"] = None
        st.session_state["ibs_init"] = True


def _select_draft_for_meeting(idea: dict[str, Any]) -> None:
    st.session_state["ibs_active_draft"] = {**idea, "features": list(idea["features"]), "channels": list(idea["channels"])}
    st.session_state["ibs_sheet_png"] = None
    st.session_state["ibs_chat_log"] = [
        {
            "role": "partner",
            "text": f"『{idea['title']}』を企画テーブルに載せました！\nここから「上代を1,500円以下に」「乾電池式に」「くすみカラーに」「シニア向けに」など、自由に意見を出してブラッシュアップしましょう！",
        }
    ]


def main() -> None:
    st.set_page_config(
        page_title="新商品ブレスト・アイデア工房（ダミー試作）",
        page_icon="🧪",
        layout="wide",
    )
    _init_state()

    st.markdown(
        """
        <style>
        .stApp { background-color: #f8fafc; }
        .block-container, [data-testid="stMainBlockContainer"] {
            max-width: 1420px;
            padding-top: 3.6rem !important;
            padding-bottom: 3rem;
        }
        .hero-bar {
            background: linear-gradient(120deg, #065f46 0%, #0f766e 65%, #1d4ed8 100%);
            color: #fff; border-radius: 14px; padding: 16px 22px; margin-bottom: 16px;
        }
        .idea-card {
            background: #fff; border: 1.5px solid #e2e8f0; border-radius: 12px;
            padding: 12px 14px; margin-bottom: 10px;
        }
        .badge-src {
            display: inline-block; background: #ecfdf5; color: #047857;
            font-size: 0.74rem; font-weight: 800; padding: 2px 9px; border-radius: 999px; margin-bottom: 4px;
        }
        .chat-user {
            background: #eff6ff; border-left: 4px solid #2563eb; border-radius: 8px;
            padding: 8px 12px; margin-bottom: 8px; font-size: 0.9rem;
        }
        .chat-partner {
            background: #f0fdf4; border-left: 4px solid #10b981; border-radius: 8px;
            padding: 8px 12px; margin-bottom: 8px; font-size: 0.9rem; white-space: pre-wrap;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="hero-bar">
          <div style="font-size:0.8rem; color:#a7f3d0; font-weight:700; letter-spacing:0.1em;">NEW PRODUCT IDEA LAB（ダミー試作）</div>
          <div style="font-size:1.55rem; font-weight:900; margin-top:2px;">🧪 新商品ブレスト・アイデア工房</div>
          <div style="font-size:0.88rem; opacity:0.94; margin-top:4px;">
            強制掛け算ガチャ × Amazon/クラファン翻訳機 × 過去企画リメイク → 言葉で意見交換して1枚企画書へ！
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    left_col, right_col = st.columns([1.05, 1.25], gap="large")

    # ================================================================
    # 左ペイン：3つのアイデア発掘入口
    # ================================================================
    with left_col:
        t_gacha, t_trans, t_past = st.tabs(
            ["🧬 強制掛け算ガチャ", "🔄 Amazon/クラファン翻訳", "📚 過去企画から発展"]
        )

        # 入口①：強制掛け算ガチャ
        with t_gacha:
            st.caption("ECで急上昇している『お悩み』×『自社の得意技』を掛け合わせてアイデアを一発量産！")
            g1, g2 = st.columns(2)
            pain_ids = [p["id"] for p in EC_TREND_PAINS]
            pain_labels = {p["id"]: p["label"] for p in EC_TREND_PAINS}
            str_ids = [s["id"] for s in COMPANY_STRENGTHS]
            str_labels = {s["id"]: s["label"] for s in COMPANY_STRENGTHS}

            sel_pain = g1.selectbox(
                "① EC急上昇のお悩み",
                pain_ids,
                index=pain_ids.index(st.session_state["ibs_pain_id"]),
                format_func=lambda k: pain_labels[k],
            )
            sel_str = g2.selectbox(
                "② 自社の得意技",
                str_ids,
                index=str_ids.index(st.session_state["ibs_strength_id"]),
                format_func=lambda k: str_labels[k],
            )
            sel_ch = st.radio("③ メインで狙う販路", ["生協", "Amazon・EC", "量販", "法人・防災"], horizontal=True)

            b1, b2 = st.columns(2)
            if b1.button("🎰 ランダム掛け算ガチャを回す！", type="primary", use_container_width=True):
                rp = random.choice(pain_ids)
                rs = random.choice(str_ids)
                st.session_state["ibs_pain_id"] = rp
                st.session_state["ibs_strength_id"] = rs
                st.session_state["ibs_candidates"] = generate_gacha_ideas(rp, rs, sel_ch)
                st.rerun()
            if b2.button("✨ この組み合わせで3案生成", use_container_width=True):
                st.session_state["ibs_pain_id"] = sel_pain
                st.session_state["ibs_strength_id"] = sel_str
                st.session_state["ibs_candidates"] = generate_gacha_ideas(sel_pain, sel_str, sel_ch)
                st.rerun()

        # 入口②：Amazon / クラファン翻訳機
        with t_trans:
            st.caption("売れているAmazon商品やMakuakeのバズ商品を貼って『生協・量販・自社価格帯』へ自動翻訳！")
            scols = st.columns(len(BUZZ_SAMPLES))
            for i, (sname, sdata) in enumerate(BUZZ_SAMPLES.items()):
                if scols[i].button(f"📌 {sname[:14]}…", key=f"buzz_{i}", use_container_width=True):
                    st.session_state["ibs_trans_url"] = sdata["url"]
                    st.session_state["ibs_trans_title"] = sdata["title"]
                    st.session_state["ibs_trans_desc"] = sdata["desc"]
                    st.session_state["ibs_trans_price"] = sdata["orig_price"]
                    st.rerun()

            t_url = st.text_input("参考商品URL（Amazon / Makuake / 楽天など）", value=st.session_state["ibs_trans_url"])
            t_title = st.text_input("参考商品名", value=st.session_state["ibs_trans_title"])
            t_price = st.number_input("参考商品の売価（円）", min_value=300, max_value=100000, value=int(st.session_state["ibs_trans_price"]), step=100)
            t_desc = st.text_area("商品説明・気になるポイント・レビューの不満（コピペOK）", value=st.session_state["ibs_trans_desc"], height=88)

            if st.button("🔄 生協・量販・ECの3販路へ翻訳する！", type="primary", use_container_width=True):
                st.session_state["ibs_trans_url"] = t_url
                st.session_state["ibs_trans_title"] = t_title
                st.session_state["ibs_trans_desc"] = t_desc
                st.session_state["ibs_trans_price"] = int(t_price)
                st.session_state["ibs_candidates"] = translate_buzz_product(t_url, t_title, t_desc, int(t_price))
                st.rerun()

        # 入口③：過去企画リメイク
        with t_past:
            st.caption("今まで社内で出た企画提案をベースに『今風アレンジ・別販路展開』を発想！")
            p_idx = st.selectbox(
                "ベースにする過去企画を選択",
                range(len(PAST_PROPOSALS)),
                format_func=lambda i: f"[{PAST_PROPOSALS[i]['id']}] {PAST_PROPOSALS[i]['title']}（{PAST_PROPOSALS[i]['status']} / 上代¥{PAST_PROPOSALS[i]['msrp']:,}）",
            )
            if st.button("🚀 この過去企画から発展3案を出す", type="primary", use_container_width=True):
                st.session_state["ibs_candidates"] = remix_past_proposal(PAST_PROPOSALS[p_idx])
                st.rerun()

        st.divider()
        st.markdown("#### 💡 生成されたアイデア候補（クリックして右の会議テーブルへ）")
        for idx, cand in enumerate(st.session_state["ibs_candidates"]):
            with st.container(border=True):
                st.markdown(f"<span class='badge-src'>{cand['source_badge']}</span>", unsafe_allow_html=True)
                st.markdown(f"**{cand['title']}**　｜　想定上代 **¥{int(cand['msrp']):,}**")
                st.caption(f"「{cand['catch']}」 ／ 販路：{'・'.join(cand['channels'])}")
                if st.button("💬 この案で意見交換を始める →", key=f"pick_cand_{idx}_{cand['idea_id']}", use_container_width=True):
                    _select_draft_for_meeting(cand)
                    st.rerun()

    # ================================================================
    # 右ペイン：作成中の新商品企画シート ＋ 言葉で意見交換ボード
    # ================================================================
    with right_col:
        draft = st.session_state["ibs_active_draft"]
        st.markdown("#### 📋 作成中の新商品企画シート（意見交換でリアルタイム進化）")

        with st.container(border=True):
            st.markdown(f"<span class='badge-src'>{draft.get('source_badge', 'ブレスト中')}</span>", unsafe_allow_html=True)
            st.markdown(f"### {draft['title']}")
            st.markdown(f"**キャッチ：**「{draft['catch']}」")

            m1, m2, m3 = st.columns(3)
            m1.metric("想定上代（税別）", f"¥{int(draft['msrp']):,}")
            m2.metric("目標原価目安", f"¥{int(draft['target_cost']):,} 以内")
            m3.metric("狙う販路", " / ".join(draft.get("channels", [])))

            st.markdown("**主な特長・仕様**")
            for ft in draft.get("features", []):
                st.markdown(f"- {ft}")
            st.caption(f"🎯 ターゲット：{draft.get('target', '')} ／ 💡 差別化：{draft.get('diff_point', '')}")

            act1, act2 = st.columns(2)
            if act1.button("⭐ 企画提案リスト候補へ保存", type="primary", use_container_width=True):
                snap = {**draft, "saved_at": datetime.now().strftime("%H:%M:%S")}
                st.session_state["ibs_saved_ideas"].insert(0, snap)
                st.toast(f"『{draft['title']}』を企画候補ボックスへ保存しました！")
            if act2.button("📄 1枚企画シートPNGを作成", use_container_width=True):
                st.session_state["ibs_sheet_png"] = build_idea_proposal_sheet_png(draft, proposer="水原")

            if st.session_state.get("ibs_sheet_png"):
                st.image(st.session_state["ibs_sheet_png"], use_container_width=True)
                st.download_button(
                    "⬇️ 企画提案シートPNGを保存",
                    data=st.session_state["ibs_sheet_png"],
                    file_name=f"新商品企画_{draft['idea_id']}.png",
                    mime="image/png",
                    use_container_width=True,
                )

        st.markdown("#### 💬 言葉で意見交換（ツッコミを入れると上の企画シートが進化します）")
        quick_prompts = [
            "💰 上代1,500円以下にしたい",
            "🔋 充電じゃなく乾電池式に",
            "🧲 玄関にマグネットで貼れるように",
            "👵 生協シニア向けに大文字＆簡単操作",
            "🎨 くすみカラーでおしゃれに",
            "🎁 法人ノベルティ・OEM兼用にも",
        ]
        qcols = st.columns(3)
        for qi, qp in enumerate(quick_prompts):
            if qcols[qi % 3].button(qp, key=f"qp_{qi}", use_container_width=True):
                new_d, rep_txt = apply_brainstorm_feedback(draft, qp)
                st.session_state["ibs_active_draft"] = new_d
                st.session_state["ibs_sheet_png"] = None
                st.session_state["ibs_chat_log"].append({"role": "user", "text": qp})
                st.session_state["ibs_chat_log"].append({"role": "partner", "text": rep_txt})
                st.rerun()

        with st.form("ibs_chat_form", clear_on_submit=True):
            fc1, fc2 = st.columns([4, 1.1])
            user_input = fc1.text_input(
                "意見を入力",
                placeholder="例：もっと軽くして1,280円くらいにしたい／ペットのお散歩にも使えるようにしたい",
                label_visibility="collapsed",
            )
            submitted = fc2.form_submit_button("送信 💬", type="primary", use_container_width=True)
            if submitted and user_input.strip():
                new_d, rep_txt = apply_brainstorm_feedback(draft, user_input.strip())
                st.session_state["ibs_active_draft"] = new_d
                st.session_state["ibs_sheet_png"] = None
                st.session_state["ibs_chat_log"].append({"role": "user", "text": user_input.strip()})
                st.session_state["ibs_chat_log"].append({"role": "partner", "text": rep_txt})
                st.rerun()

        for turn in reversed(st.session_state["ibs_chat_log"][-6:]):
            if turn["role"] == "user":
                st.markdown(f"<div class='chat-user'><b>あなた：</b>{turn['text']}</div>", unsafe_allow_html=True)
            else:
                st.markdown(f"<div class='chat-partner'><b>🧪 企画パートナー：</b>\n{turn['text']}</div>", unsafe_allow_html=True)

    # 下部：今夜生まれた新商品アイデア候補ボックス
    if st.session_state["ibs_saved_ideas"]:
        st.divider()
        st.markdown(f"#### 🗂️ 今夜生まれた企画候補ボックス（{len(st.session_state['ibs_saved_ideas'])}件 — そのまま『企画提案リスト』へ連携想定）")
        scols = st.columns(3)
        for i, sv in enumerate(st.session_state["ibs_saved_ideas"][:6]):
            with scols[i % 3]:
                with st.container(border=True):
                    st.markdown(f"**{sv['title']}**")
                    st.caption(f"上代 ¥{int(sv['msrp']):,} ／ 目標原価 ¥{int(sv['target_cost']):,} ／ {'・'.join(sv['channels'])}（{sv['saved_at']}保存）")


if __name__ == "__main__":
    main()
