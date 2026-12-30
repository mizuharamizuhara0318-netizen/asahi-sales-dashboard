# -*- coding: utf-8 -*-
"""
独立試作アプリ①：🌐 スマイルキッズ「パートナー＆法人提案ポータル」
====================================================================
特徴：
  - 社内の原価・卸値・売上データを1バイトも読み込まない完全クリーン外向き構成。
  - タブ1 🤝 代理店名義カタログ工房：代理店の社名・担当者・ロゴ＋価格3択（非表示／参考上代／代理店手入力）で、
    スマイルキッズ実写真（被りゼロ1.35:1:1）＆黒塗り済試験書つきのオフラインHTML／1枚チラシPNGを10秒生成。
  - タブ2 🧭 1分BCP防災備蓄診断＆稟議書：従業員数・男女比・想定日数・保管場所・予算の5問から、
    条例基準の必要数を自動算出し、総務がそのままハンコをもらえる「診断カルテ＋社内稟議書＋スマイルキッズ見積HTML」を生成。
  - タブ3 🎁 10秒「正面ロゴ帯モック＆A5同梱チェックカード」：社名・標語・緊急連絡先・ロゴから、
    真正面2Dの白無地箱＋名入れ帯モックPNGと、受注後そのまま印刷・箱同梱できるA5中身写真チェックカード（PNG／印刷HTML）を生成。

起動コマンド:
    python -m streamlit run tests/partner_bcp_portal_proto.py --server.port 8509
"""
from __future__ import annotations

import base64
import copy
import functools
import html
import io
import json
import math
import os
from datetime import date
from typing import Any

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import streamlit as st

# 既存のスマイルキッズ公式実写真インデックス＆軽量ヘルパーを再利用（社外秘・原価は一切参照しない）
_THUMB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "smilekids_thumbs")
_INDEX_PATH = os.path.join(_THUMB_DIR, "catalog_image_index.json")

_PIL_FONT_BOLD = [
    r"C:\Windows\Fonts\YuGothB.ttc",
    r"C:\Windows\Fonts\meiryob.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
]
_PIL_FONT_REG = [
    r"C:\Windows\Fonts\YuGothM.ttc",
    r"C:\Windows\Fonts\meiryo.ttc",
    r"C:\Windows\Fonts\msgothic.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
]

# 完全クリーン・公開カタログマスタ（原価・仕入・粗利・社内在庫は一切持たない！）
PUBLIC_SMILEKIDS_CATALOG: list[dict[str, Any]] = [
    {"sku": "ADL-006", "name": "手回し・ソーラー充電式ライト（ADL-006）", "cat": "💡 明かり", "bal": "light", "msrp": 3300, "feature": "電池切れでも手回し＆ソーラー充電で点灯。スマホ充電対応。", "expiry": "点検推奨：年1回", "evidence": ["PSE・仕様書（公開版）"]},
    {"sku": "KLA-3404SA", "name": "LEDランタンライト 電池付（KLA-3404SA）", "cat": "💡 明かり", "bal": "light", "msrp": 1980, "feature": "届いてすぐ使える乾電池付きコンパクトランタン。", "expiry": "付属電池：約3年", "evidence": ["仕様書（公開版）"]},
    {"sku": "ATP-20", "name": "地震ポンライトⅡ（ATP-20）", "cat": "💡 明かり", "bal": "light", "msrp": 2200, "feature": "揺れや衝撃で自動点灯。寝室やオフィスの常備灯に。", "expiry": "点検推奨：年1回", "evidence": ["仕様書（公開版）"]},
    {"sku": "ACA-4307", "name": "スーパーワイドCOBヘッドライト（ACA-4307）", "cat": "💡 明かり", "bal": "light", "msrp": 2400, "feature": "両手が空いて広範囲を明るく照らすワイド照射ヘッドライト。", "expiry": "点検推奨：年1回", "evidence": ["仕様書（公開版）"]},
    {"sku": "ABO-3410", "name": "すぐに固まる災害時の緊急トイレ 10回分（ABO-3410）", "cat": "🚽 トイレ", "bal": "toilet", "msrp": 1480, "feature": "W抗菌・消臭凝固剤＋防臭袋。省スペース備蓄に最適。", "expiry": "保存目安：10年", "evidence": ["抗菌試験成績書（黒塗り済）", "消臭試験成績書（黒塗り済）"]},
    {"sku": "ABO-3430", "name": "すぐに固まる災害時の緊急トイレ 30回分（ABO-3430）", "cat": "🚽 トイレ", "bal": "toilet", "msrp": 2980, "feature": "W抗菌・消臭タイプ。家族・小規模オフィスの3日備蓄に。", "expiry": "保存目安：10年", "evidence": ["抗菌試験成績書（黒塗り済）", "消臭試験成績書（黒塗り済）"]},
    {"sku": "ABO-7010", "name": "水で洗える組立式簡易トイレ 10回分（ABO-7010）", "cat": "🚽 トイレ", "bal": "toilet", "msrp": 3980, "feature": "耐荷重設計の組立便座付き。断水時の仮設トイレに安心。", "expiry": "凝固剤保存：10年", "evidence": ["耐荷重試験書（公開版）", "抗菌試験成績書（黒塗り済）"]},
    {"sku": "ABO-1906", "name": "背負えるウォーターバッグ 6L（ABO-1906）", "cat": "🍙 水・給水", "bal": "food", "msrp": 980, "feature": "給水所から両手フリーで運べるリュック型6L給水袋。", "expiry": "使用前確認", "evidence": ["食品衛生法適合書（黒塗り済）"]},
    {"sku": "ABO-19", "name": "防災用薄型ウォーターバッグ 9L（ABO-19）", "cat": "🍙 水・給水", "bal": "food", "msrp": 780, "feature": "折り畳んで薄く保管できる大容量9L非常用給水バッグ。", "expiry": "使用前確認", "evidence": ["食品衛生法適合書（黒塗り済）"]},
    {"sku": "ABO-094", "name": "静音アルミブランケット（ABO-094）", "cat": "🛏️ 防寒", "bal": "warm", "msrp": 680, "feature": "避難所でも周囲を気にせず使えるカサカサ音軽減タイプ。", "expiry": "長期保管可", "evidence": ["仕様書（公開版）"]},
    {"sku": "ABO-099", "name": "厚手あったかブランケット（ABO-099）", "cat": "🛏️ 防寒", "bal": "warm", "msrp": 1680, "feature": "底冷えする冬場の避難所・オフィス待機向けの厚手保温毛布。", "expiry": "長期保管可", "evidence": ["仕様書（公開版）"]},
    {"sku": "ABO-181", "name": "コンパクト防災エアマット（ABO-181）", "cat": "🛏️ 防寒", "bal": "warm", "msrp": 1980, "feature": "床冷えと硬さを和らげる避難所・オフィス待機用マット。", "expiry": "長期保管可", "evidence": ["耐荷重仕様書（公開版）"]},
    {"sku": "ABO-097", "name": "静音アルミポンチョ（ABO-097）", "cat": "🛏️ 防寒", "bal": "warm", "msrp": 880, "feature": "着替え・非常用トイレ時の目隠しと防寒を1枚で両立。", "expiry": "長期保管可", "evidence": ["仕様書（公開版）"]},
    {"sku": "ABO-1100", "name": "メディカル救急セット（ABO-1100）", "cat": "🚨 衛生・連絡", "bal": "hygiene", "msrp": 1380, "feature": "応急処置の基本をスリムポーチにまとめた携行救急セット。", "expiry": "期限目安：3年", "evidence": ["内容物仕様書（公開版）"]},
    {"sku": "ABO-4030", "name": "防臭処理袋 30枚入（ABO-4030）", "cat": "🚨 衛生・連絡", "bal": "hygiene", "msrp": 820, "feature": "断水時のゴミ・衛生処理の臭い漏れを抑える高防臭袋。", "expiry": "長期保管可", "evidence": ["防臭試験成績書（黒塗り済）"]},
    {"sku": "ASK-14", "name": "巻きつく安全反射バンドⅡ（ASK-14）", "cat": "🚨 衛生・連絡", "bal": "hygiene", "msrp": 480, "feature": "夜間避難や停電時の視認性を高めるワンタッチ反射バンド。", "expiry": "長期保管可", "evidence": ["仕様書（公開版）"]},
    {"sku": "ADH-100", "name": "車脱出用ハンマーⅢ（ADH-100）", "cat": "🚨 衛生・連絡", "bal": "hygiene", "msrp": 1580, "feature": "冠水・閉じ込め時のガラス破砕＆シートベルトカッター。", "expiry": "長期保管可", "evidence": ["仕様書（公開版）"]},
    {"sku": "ABO-3504", "name": "避難用防災リュック 防水タイプ（ABO-3504）", "cat": "🎒 収納", "bal": "storage", "msrp": 3480, "feature": "雨天時の避難でも中身を守る防水仕様の大容量リュック。", "expiry": "長期保管可", "evidence": ["撥水仕様書（公開版）"]},
    {"sku": "KBO-3530", "name": "スツールにもなる防災缶（KBO-3530）", "cat": "🎒 収納", "bal": "storage", "msrp": 3980, "feature": "普段は腰掛け・非常時は備蓄庫として使える2Way防災缶。", "expiry": "長期保管可", "evidence": ["耐荷重試験書（公開版）"]},
]

PUBLIC_SKU_MAP: dict[str, dict[str, Any]] = {x["sku"]: x for x in PUBLIC_SMILEKIDS_CATALOG}


def _pil_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    for p in (_PIL_FONT_BOLD if bold else _PIL_FONT_REG):
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size=size)
            except Exception:
                continue
    return ImageFont.load_default()


def _wrap_text(draw: ImageDraw.ImageDraw, text: str, font: Any, max_w: int, max_lines: int = 2) -> list[str]:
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


@functools.lru_cache(maxsize=1)
def _load_img_index() -> dict[str, dict[str, Any]]:
    if os.path.exists(_INDEX_PATH):
        try:
            with open(_INDEX_PATH, "r", encoding="utf-8") as fp:
                return json.load(fp).get("items", {})
        except Exception:
            pass
    return {}


@functools.lru_cache(maxsize=80)
def _load_thumb_b64(sku: str) -> str:
    idx = _load_img_index().get(sku, {})
    p = os.path.join(_THUMB_DIR, str(idx.get("thumb") or f"{sku}.jpg"))
    if os.path.exists(p):
        with open(p, "rb") as fp:
            return base64.b64encode(fp.read()).decode("ascii")
    img = Image.new("RGB", (240, 240), "#f8fafc")
    d = ImageDraw.Draw(img)
    d.rounded_rectangle([20, 20, 220, 220], radius=16, fill="#e2e8f0")
    d.text((55, 105), sku, font=_pil_font(22, bold=True), fill="#334155")
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=78)
    return base64.b64encode(buf.getvalue()).decode("ascii")


@functools.lru_cache(maxsize=80)
def _load_usage_b64s(sku: str) -> tuple[str, ...]:
    idx = _load_img_index().get(sku, {})
    res: list[str] = []
    for fname in list(idx.get("usage", []))[:2]:
        p = os.path.join(_THUMB_DIR, fname)
        if os.path.exists(p):
            with open(p, "rb") as fp:
                res.append(base64.b64encode(fp.read()).decode("ascii"))
    return tuple(res)


def _get_product_url(sku: str) -> str:
    return str(_load_img_index().get(sku, {}).get("product_url", ""))


def _normalize_honorific(name: str) -> str:
    s = str(name or "").strip()
    if not s:
        return "御中"
    return s if s.endswith(("様", "御中", "殿")) else f"{s} 御中"


# =========================================================================
# 1. 代理店名義カタログ（価格3択：hidden / msrp / custom）
# =========================================================================
def build_partner_catalog_payload(
    partner_company: str,
    partner_rep: str,
    partner_contact: str,
    client_company: str,
    catalog_title: str,
    price_mode: str,
    selected_skus: list[str],
    custom_prices: dict[str, int] | None = None,
    custom_notes: dict[str, str] | None = None,
    logo_b64: str = "",
) -> dict[str, Any]:
    """
    代理店営業マンが自社名義で出力できる完全クリーンPayload。
    価格表示は 'hidden'（非表示）／ 'msrp'（参考上代）／ 'custom'（代理店手入力単価）の3択のみ。
    """
    c_prices = custom_prices or {}
    c_notes = custom_notes or {}
    mode = price_mode if price_mode in ("hidden", "msrp", "custom") else "hidden"
    cards: list[dict[str, Any]] = []
    for sku in selected_skus:
        src = PUBLIC_SKU_MAP.get(sku)
        if not src:
            continue
        if mode == "msrp":
            price_txt = f"参考上代 ¥{int(src['msrp']):,}（税別）"
        elif mode == "custom":
            val = int(c_prices.get(sku, src["msrp"]))
            price_txt = f"ご提案単価 ¥{val:,}（税別）" if val > 0 else "お見積り別途"
        else:
            price_txt = ""
        cards.append({
            "sku": sku,
            "name": src["name"],
            "cat": src["cat"].split(" ", 1)[-1],
            "feature": src["feature"],
            "expiry": src["expiry"],
            "evidence": list(src["evidence"]),
            "price_text": price_txt,
            "partner_note": str(c_notes.get(sku, "")).strip(),
            "thumb_b64": _load_thumb_b64(sku),
            "usage_b64s": list(_load_usage_b64s(sku)),
            "product_url": _get_product_url(sku),
        })
    return {
        "partner_company": str(partner_company or "〇〇商事株式会社").strip(),
        "partner_rep": str(partner_rep or "担当").strip(),
        "partner_contact": str(partner_contact or "").strip(),
        "client_display": _normalize_honorific(client_company),
        "catalog_title": str(catalog_title or "防災・備蓄おすすめ商品ご提案カタログ").strip(),
        "price_mode": mode,
        "proposal_date": date.today().strftime("%Y年%m月%d日"),
        "logo_b64": logo_b64,
        "cards": cards,
    }


def render_partner_catalog_html(payload: dict[str, Any]) -> str:
    """代理店名義・オフライン完結A4横HTMLカタログ（1.35:1:1被りゼロ写真＋黒塗り試験書一覧）。"""
    esc = html.escape
    logo_html = (
        f"<img src='data:image/png;base64,{payload['logo_b64']}' style='height:34px;max-width:140px;object-fit:contain;' alt='logo' />"
        if payload.get("logo_b64")
        else ""
    )
    cards_html = ""
    for cd in payload["cards"]:
        gals = cd["usage_b64s"]
        ev_badges = "".join(f"<span class='ev-b'>📄 {esc(e)}</span>" for e in cd["evidence"])
        p_html = f"<div class='p-val'>{esc(cd['price_text'])}</div>" if cd["price_text"] else ""
        n_html = f"<div class='p-note'>💡 {esc(cd['partner_note'])}</div>" if cd["partner_note"] else ""
        lnk = f"<a class='c-lnk' href='{esc(cd['product_url'])}' target='_blank' rel='noopener noreferrer'>↗ 商品詳細</a>" if cd["product_url"] else ""
        if gals:
            cols = "1.35fr 1fr 1fr" if len(gals) >= 2 else "1.35fr 1fr"
            imgs = f"<div class='ph ph-m'><img src='data:image/jpeg;base64,{cd['thumb_b64']}' /></div>"
            for gb in gals[:2]:
                imgs += f"<div class='ph'><img src='data:image/jpeg;base64,{gb}' /></div>"
            cards_html += f"""
            <div class="card">
              <div class="strip" style="grid-template-columns:{cols};">{imgs}</div>
              <div class="meta-row"><span class="cat">{esc(cd['cat'])}</span>{lnk}</div>
              <div class="cname">{esc(cd['name'])}</div>
              <div class="cfeat">{esc(cd['feature'])}</div>
              {n_html}{p_html}
              <div class="ev-row">{ev_badges}</div>
            </div>"""
        else:
            cards_html += f"""
            <div class="card single">
              <div class="ph ph-m" style="height:124px;"><img src="data:image/jpeg;base64,{cd['thumb_b64']}" /></div>
              <div style="display:flex;flex-direction:column;">
                <div class="meta-row"><span class="cat">{esc(cd['cat'])}</span>{lnk}</div>
                <div class="cname">{esc(cd['name'])}</div>
                <div class="cfeat">{esc(cd['feature'])}</div>
                {n_html}{p_html}
                <div class="ev-row" style="margin-top:auto;">{ev_badges}</div>
              </div>
            </div>"""

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{esc(payload['client_display'])} {esc(payload['catalog_title'])}</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; color: #0f172a; margin: 0; padding: 14px; background: #f1f5f9; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .bar {{ max-width: 1120px; margin: 0 auto 12px; display: flex; justify-content: space-between; align-items: center; background: #0f172a; color: #fff; padding: 10px 16px; border-radius: 8px; font-size: 13px; }}
  .btn {{ background: #0f766e; color: #fff; border: none; padding: 7px 14px; border-radius: 6px; font-weight: 700; cursor: pointer; }}
  .sheet {{ max-width: 1120px; margin: 0 auto; background: #fff; border-top: 6px solid #0f766e; border-radius: 10px; padding: 20px 24px; box-shadow: 0 2px 10px rgba(15,23,42,.06); }}
  .head {{ display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid #e2e8f0; padding-bottom: 12px; margin-bottom: 14px; flex-wrap: wrap; gap: 12px; }}
  .partner-box {{ text-align: right; font-size: 12px; color: #334155; }}
  .partner-name {{ font-size: 15px; font-weight: 900; color: #0f172a; }}
  .grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; }}
  .card {{ border: 1px solid #e2e8f0; border-radius: 9px; padding: 10px; display: flex; flex-direction: column; gap: 6px; break-inside: avoid; }}
  .single {{ display: grid; grid-template-columns: 130px 1fr; gap: 10px; }}
  .strip {{ display: grid; gap: 6px; }}
  .ph {{ height: 110px; background: #fff; border: 1px solid #e2e8f0; border-radius: 6px; padding: 4px; display: flex; align-items: center; justify-content: center; overflow: hidden; }}
  .ph-m {{ border-color: #cbd5e1; }}
  .ph img {{ max-width: 100%; max-height: 100%; object-fit: contain; }}
  .meta-row {{ display: flex; justify-content: space-between; align-items: center; }}
  .cat {{ font-size: 10.5px; color: #0f766e; font-weight: 800; }}
  .c-lnk {{ font-size: 10px; color: #0f766e; background: #f0fdfa; border: 1px solid #99f6e4; padding: 1px 7px; border-radius: 999px; text-decoration: none; font-weight: 700; }}
  .cname {{ font-size: 13.5px; font-weight: 800; color: #0f172a; }}
  .cfeat {{ font-size: 11.5px; color: #475569; }}
  .p-val {{ font-size: 14px; font-weight: 900; color: #0f766e; }}
  .p-note {{ font-size: 11px; color: #065f46; background: #ecfdf5; padding: 3px 8px; border-radius: 5px; font-weight: 700; }}
  .ev-row {{ display: flex; flex-wrap: wrap; gap: 4px; margin-top: 2px; }}
  .ev-b {{ font-size: 10px; color: #334155; background: #f1f5f9; border: 1px solid #cbd5e1; padding: 1px 6px; border-radius: 4px; }}
  .foot {{ margin-top: 14px; padding-top: 8px; border-top: 1px solid #e2e8f0; font-size: 11px; color: #64748b; text-align: right; }}
  @media (max-width: 768px) {{ .grid {{ grid-template-columns: 1fr; }} }}
  @media print {{
    @page {{ size: A4 landscape; margin: 8mm; }}
    body {{ background: #fff; padding: 0; }}
    .bar, .c-lnk {{ display: none; }}
    .sheet {{ box-shadow: none; padding: 10px; max-width: 100%; }}
  }}
</style>
</head>
<body>
<div class="bar">
  <span>🤝 {esc(payload['partner_company'])} 様名義 ご提案カタログ（オフライン完結）</span>
  <button class="btn" onclick="window.print()">🖨️ A4横 PDF印刷</button>
</div>
<div class="sheet">
  <div class="head">
    <div>
      <div style="font-size:12px;color:#0f766e;font-weight:800;">{esc(payload['client_display'])}</div>
      <h1 style="margin:3px 0 0;font-size:21px;">{esc(payload['catalog_title'])}</h1>
      <div style="font-size:11.5px;color:#64748b;margin-top:2px;">掲載 {len(payload['cards'])} 品番 ／ ご提案日：{esc(payload['proposal_date'])}</div>
    </div>
    <div class="partner-box">
      {logo_html}
      <div class="partner-name">{esc(payload['partner_company'])}</div>
      <div>担当：{esc(payload['partner_rep'])} ／ {esc(payload['partner_contact'])}</div>
    </div>
  </div>
  <div class="grid">{cards_html}</div>
  <div class="foot">お問い合わせ・サンプル手配・試験成績書ご提出は {esc(payload['partner_company'])}（{esc(payload['partner_rep'])}）までご連絡ください。</div>
</div>
</body>
</html>"""


def render_partner_flyer_png(payload: dict[str, Any]) -> bytes:
    """代理店名義の1枚チラシPNG（横1200px・Pillow日本語）。"""
    cards = payload.get("cards", [])
    cols = 4 if len(cards) >= 4 else max(1, len(cards))
    rows = max(1, math.ceil(max(1, len(cards)) / cols))
    W = 1200
    gap = 16
    card_w = (W - 60 - (cols - 1) * gap) // cols
    card_h = 264
    thumb_box = 134
    top_h = 160
    foot_h = 56
    H = top_h + rows * (card_h + gap) + foot_h

    img = Image.new("RGB", (W, H), "#f8fafc")
    d = ImageDraw.Draw(img)
    f_ey = _pil_font(18, bold=True)
    f_ti = _pil_font(30, bold=True)
    f_ct = _pil_font(15, bold=True)
    f_sm = _pil_font(13, bold=False)

    d.rectangle([0, 0, W, 134], fill="#0f766e")
    d.text((28, 16), f"{payload['client_display']} ご提案用", font=f_ey, fill="#ccfbf1")
    d.text((28, 48), str(payload["catalog_title"])[:30], font=f_ti, fill="#ffffff")
    p_right = f"ご提案元：{payload['partner_company']}（担当：{payload['partner_rep']}）"
    rw = d.textlength(p_right, font=f_ey)
    d.text((W - rw - 28, 96), p_right, font=f_ey, fill="#a7f3d0")

    sx = (W - (cols * card_w + (cols - 1) * gap)) // 2
    for idx, cd in enumerate(cards):
        r, c = divmod(idx, cols)
        x0 = sx + c * (card_w + gap)
        y0 = top_h + r * (card_h + gap)
        d.rounded_rectangle([x0, y0, x0 + card_w, y0 + card_h], radius=10, fill="#ffffff", outline="#cbd5e1", width=2)
        try:
            with Image.open(io.BytesIO(base64.b64decode(cd["thumb_b64"]))) as th:
                th_r = th.convert("RGB")
                th_r.thumbnail((thumb_box, thumb_box))
                img.paste(th_r, (x0 + (card_w - th_r.width) // 2, y0 + 10 + (thumb_box - th_r.height) // 2))
        except Exception:
            pass
        d.text((x0 + 10, y0 + thumb_box + 14), f"[{cd['cat']}]", font=f_sm, fill="#0f766e")
        ty = y0 + thumb_box + 34
        for ln in _wrap_text(d, cd["name"], f_ct, card_w - 20, max_lines=2):
            d.text((x0 + 10, ty), ln, font=f_ct, fill="#0f172a")
            ty += 20
        if cd["price_text"]:
            d.text((x0 + 10, y0 + card_h - 26), cd["price_text"][:22], font=f_ct, fill="#0f766e")

    d.text((28, H - 34), f"お問い合わせ：{payload['partner_company']} {payload['partner_contact']} ／ ご提案日：{payload['proposal_date']}", font=f_sm, fill="#64748b")
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


# =========================================================================
# 2. 1分BCP防災備蓄診断＆稟議書ジェネレーター（条例基準の純粋計算）
# =========================================================================
def calc_bcp_diagnosis(
    company_name: str,
    employees: int,
    female_ratio_pct: int,
    stay_days: int,
    storage_place: str,
    budget_per_person: int,
) -> dict[str, Any]:
    """
    東京都帰宅困難者対策条例等の標準基準（1人1日あたりトイレ5回・水3L等）から、
    必要備蓄数・スマイルキッズ推奨構成・そのまま上司へ出せる稟議書たたき台を自動生成する。
    """
    emp = max(1, int(employees))
    days = 3 if int(stay_days) >= 3 else 1
    f_cnt = int(round(emp * max(0, min(100, int(female_ratio_pct))) / 100.0))

    # 条例・ガイドライン準拠の必要数量
    req_toilet_uses = emp * days * 5
    req_toilet_30_boxes = math.ceil(req_toilet_uses / 30)
    req_light_sets = max(1, math.ceil(emp / 3))  # 3名に1台＋共用
    req_water_bags = max(2, math.ceil(emp / 5))
    req_blankets = emp
    req_ponchos = max(2, f_cnt)  # 女性・目隠し配慮
    req_med_kits = max(1, math.ceil(emp / 15))
    req_odor_packs = max(1, math.ceil(req_toilet_uses / 50))

    # 保管場所に応じた収納・最適ラインナップ選定
    rec_lines: list[dict[str, Any]] = []
    if storage_place == "営業車・車両常備":
        rec_lines = [
            {"sku": "ADH-100", "qty": emp, "reason": "冠水・閉じ込め時の車脱出用（1台1本）"},
            {"sku": "ATP-20", "qty": emp, "reason": "衝撃で自動点灯・車載停電ライト"},
            {"sku": "ABO-3410", "qty": max(emp, math.ceil(req_toilet_uses / 10)), "reason": "大雪渋滞・立ち往生時の緊急トイレ"},
            {"sku": "ABO-094", "qty": emp, "reason": "エンジン停止時の車中防寒"},
            {"sku": "ABO-097", "qty": req_ponchos, "reason": "車内での着替え・トイレ目隠し兼防寒"},
        ]
    else:
        storage_sku = "KBO-3530" if storage_place == "デスク周り・オフィス常設" else "ABO-3504"
        storage_qty = max(1, math.ceil(emp / 5))
        rec_lines = [
            {"sku": "ABO-3430", "qty": req_toilet_30_boxes, "reason": f"条例目安 {req_toilet_uses:,}回分（{emp}名×{days}日×5回）を充足"},
            {"sku": "ADL-006", "qty": req_light_sets, "reason": "電池切れ不要の手回し・ソーラー共用ライト"},
            {"sku": "ABO-099" if budget_per_person >= 4500 else "ABO-094", "qty": req_blankets, "reason": f"全従業員 {emp}名分の防寒確保"},
            {"sku": "ABO-097", "qty": req_ponchos, "reason": f"女性従業員（約{f_cnt}名）の着替え・トイレ目隠し配慮"},
            {"sku": "ABO-1906", "qty": req_water_bags, "reason": "断水時の応急給水運搬（6L背負い式）"},
            {"sku": "ABO-1100", "qty": req_med_kits, "reason": "フロア応急処置用（15名に1セット目安）"},
            {"sku": "ABO-4030", "qty": req_odor_packs, "reason": "断水時のトイレ・衛生ゴミ臭気対策"},
            {"sku": storage_sku, "qty": storage_qty, "reason": f"保管場所（{storage_place}）に最適化した収納"},
        ]

    enriched: list[dict[str, Any]] = []
    msrp_total = 0
    for ln in rec_lines:
        s = PUBLIC_SKU_MAP[ln["sku"]]
        sub_msrp = int(s["msrp"]) * int(ln["qty"])
        msrp_total += sub_msrp
        enriched.append({
            "sku": s["sku"],
            "name": s["name"],
            "cat": s["cat"],
            "qty": int(ln["qty"]),
            "msrp_unit": int(s["msrp"]),
            "msrp_sub": sub_msrp,
            "reason": ln["reason"],
            "thumb_b64": _load_thumb_b64(s["sku"]),
            "product_url": _get_product_url(s["sku"]),
        })

    est_budget_total = emp * int(budget_per_person)
    est_per_person = int(round(msrp_total / emp))
    ringi_text = (
        f"【稟議書（案）】従業員向け 防災備蓄品（{days}日分・{emp}名想定）導入の件\n\n"
        f"1. 目的・背景\n"
        f"   首都直下地震・大型台風等による帰宅困難発生時、従業員{emp}名（うち女性約{f_cnt}名）が\n"
        f"   社内で安全に{days}日間待機できる体制を整えるため（東京都帰宅困難者対策条例ガイドライン準拠）。\n\n"
        f"2. 算出根拠（必要備蓄数）\n"
        f"   ・非常用トイレ：{emp}名 × {days}日 × 5回/日 ＝ 計{req_toilet_uses:,}回分（W抗菌・消臭タイプ）\n"
        f"   ・停電時照明・防寒・衛生：手回し/ソーラー灯、静音ブランケット、女性配慮目隠しポンチョ、救急セット\n"
        f"   ・保管場所：{storage_place}（省スペース運用）\n\n"
        f"3. 予算目安（メーカー参考上代ベース）\n"
        f"   ・参考上代合計：¥{msrp_total:,}（税別）／ 1名あたり約¥{est_per_person:,}\n"
        f"   ※上記はメーカー参考上代です。法人一括導入の正式お見積り（特別価格）は別途添付いたします。\n"
    )
    return {
        "company_display": _normalize_honorific(company_name),
        "employees": emp,
        "female_count": f_cnt,
        "stay_days": days,
        "storage_place": storage_place,
        "budget_per_person": int(budget_per_person),
        "budget_total": est_budget_total,
        "req_toilet_uses": req_toilet_uses,
        "msrp_total": msrp_total,
        "msrp_per_person": est_per_person,
        "within_budget": (est_per_person <= int(budget_per_person) * 1.25),
        "lines": enriched,
        "ringi_text": ringi_text,
        "diag_date": date.today().strftime("%Y年%m月%d日"),
    }


def render_bcp_report_html(diag: dict[str, Any]) -> str:
    """総務がそのまま社内稟議へ添付できる『BCP防災備蓄 診断カルテ＆稟議書HTML』。"""
    esc = html.escape
    rows = ""
    for ln in diag["lines"]:
        rows += f"""
        <tr>
          <td style="width:54px;text-align:center;"><img src="data:image/jpeg;base64,{ln['thumb_b64']}" style="width:44px;height:44px;object-fit:contain;" /></td>
          <td><strong>{esc(ln['name'])}</strong><br/><span style="font-size:11px;color:#475569;">{esc(ln['reason'])}</span></td>
          <td style="text-align:right;font-weight:800;">{ln['qty']:,}</td>
          <td style="text-align:right;">¥{ln['msrp_unit']:,}</td>
          <td style="text-align:right;font-weight:800;">¥{ln['msrp_sub']:,}</td>
        </tr>"""
    return f"""<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8" /><title>{esc(diag['company_display'])} 防災備蓄診断カルテ</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; color: #0f172a; background: #f1f5f9; padding: 14px; margin: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
  .sheet {{ max-width: 980px; margin: 0 auto; background: #fff; border-top: 6px solid #0f766e; border-radius: 10px; padding: 20px 24px; }}
  .kpi {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin: 12px 0; }}
  .k {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 10px; }}
  .kl {{ font-size: 11px; color: #64748b; font-weight: 700; }}
  .kv {{ font-size: 20px; font-weight: 900; color: #0f766e; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 12.5px; margin-top: 10px; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 7px 8px; }}
  th {{ background: #f1f5f9; text-align: left; }}
  pre {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 8px; padding: 12px; font-family: inherit; font-size: 12px; white-space: pre-wrap; line-height: 1.55; }}
  @media print {{ body {{ background: #fff; padding: 0; }} .sheet {{ padding: 8px; }} }}
</style></head><body>
<div class="sheet">
  <div style="font-size:12px;color:#0f766e;font-weight:800;">{esc(diag['company_display'])} 向け BCP防災備蓄 診断カルテ（{esc(diag['diag_date'])}）</div>
  <h1 style="margin:3px 0 6px;font-size:21px;">従業員 {diag['employees']}名・{diag['stay_days']}日間待機 推奨備蓄プラン</h1>
  <div class="kpi">
    <div class="k"><div class="kl">対象人数（うち女性）</div><div class="kv">{diag['employees']}名 <span style="font-size:12px;">({diag['female_count']}名)</span></div></div>
    <div class="k"><div class="kl">必要トイレ回数（条例目安）</div><div class="kv">{diag['req_toilet_uses']:,}回</div></div>
    <div class="k"><div class="kl">参考上代合計（税別）</div><div class="kv">¥{diag['msrp_total']:,}</div></div>
    <div class="k"><div class="kl">1名あたり目安</div><div class="kv">¥{diag['msrp_per_person']:,}</div></div>
  </div>
  <table>
    <thead><tr><th>写真</th><th>推奨アイテム・選定根拠</th><th style="text-align:right;">推奨数</th><th style="text-align:right;">参考上代</th><th style="text-align:right;">小計(上代)</th></tr></thead>
    <tbody>{rows}</tbody>
  </table>
  <h3 style="margin:16px 0 6px;font-size:15px;">■ そのまま使える社内稟議書（たたき台）</h3>
  <pre>{esc(diag['ringi_text'])}</pre>
</div></body></html>"""


# =========================================================================
# 3. 10秒「真正面2Dロゴ帯モック」＆「A5同梱チェックリストカード」（Pillow・課金ゼロ）
# =========================================================================
def render_front_obi_mock_png(
    client_name: str,
    set_title: str,
    slogan: str,
    emergency_contact: str,
    obi_color_hex: str = "#0f766e",
    logo_bytes: bytes | None = None,
) -> bytes:
    """
    真正面2Dの清潔な白無地化粧箱＋オリジナル名入れ帯モック画像PNG（960×640）。
    3D合成のチープさを避け、清潔な正面パッケージデザイン案として商談で即提示できる品質。
    """
    W, H = 960, 640
    img = Image.new("RGB", (W, H), "#f1f5f9")
    d = ImageDraw.Draw(img)

    # 背景タイトル
    d.text((34, 22), "オリジナル白無地箱＋御社名入れ帯 仕上がりイメージ（真正面2Dモック）", font=_pil_font(18, bold=True), fill="#475569")

    # 影付き白無地化粧箱（A4ファイル箱比率）
    bx0, by0, bx1, by1 = 190, 76, 770, 566
    d.rounded_rectangle([bx0 + 10, by0 + 12, bx1 + 10, by1 + 12], radius=10, fill="#cbd5e1")
    d.rounded_rectangle([bx0, by0, bx1, by1], radius=8, fill="#ffffff", outline="#94a3b8", width=2)
    # 箱上部の差し込みフタ線
    d.line([bx0 + 24, by0 + 44, bx1 - 24, by0 + 44], fill="#e2e8f0", width=2)
    d.arc([440, by0 + 28, 520, by0 + 60], 0, 180, fill="#cbd5e1", width=2)

    # 右上に控えめな「EMERGENCY KIT」印字
    d.text((bx0 + 34, by0 + 70), "EMERGENCY PREPAREDNESS KIT", font=_pil_font(15, bold=True), fill="#94a3b8")

    # 中央を巻くオリジナル名入れ帯（フルカラー帯）
    oy0, oy1 = 216, 434
    d.rectangle([bx0 - 4, oy0, bx1 + 4, oy1], fill=obi_color_hex)
    d.rectangle([bx0 - 4, oy0, bx1 + 4, oy0 + 8], fill="#ffffff")
    d.rectangle([bx0 - 4, oy1 - 8, bx1 + 4, oy1], fill="#ffffff")

    # 任意ロゴを帯の左上へ綺麗に合成
    tx_left = bx0 + 34
    if logo_bytes:
        try:
            with Image.open(io.BytesIO(logo_bytes)) as lg:
                lg_rgba = lg.convert("RGBA")
                lg_rgba.thumbnail((110, 62))
                badge_bg = Image.new("RGB", (lg_rgba.width + 16, lg_rgba.height + 12), "#ffffff")
                badge_bg.paste(lg_rgba, (8, 6), mask=lg_rgba.split()[3])
                img.paste(badge_bg, (bx0 + 32, oy0 + 24))
                tx_left = bx0 + 56 + badge_bg.width
        except Exception:
            pass

    d.text((tx_left, oy0 + 30), str(client_name or "〇〇株式会社")[:22], font=_pil_font(22, bold=True), fill="#e2e8f0")
    d.text((tx_left, oy0 + 62), str(set_title or "オリジナル防災セット")[:20], font=_pil_font(30, bold=True), fill="#ffffff")
    d.text((bx0 + 34, oy0 + 126), str(slogan or "もしもの時も、社員と家族を守る備えを。")[:34], font=_pil_font(18, bold=False), fill="#f8fafc")
    if emergency_contact:
        d.rounded_rectangle([bx0 + 34, oy0 + 164, bx1 - 34, oy0 + 198], radius=6, fill="#ffffff")
        d.text((bx0 + 48, oy0 + 172), f"緊急連絡先：{emergency_contact[:34]}", font=_pil_font(16, bold=True), fill="#0f172a")

    # 箱下部の備蓄管理メモ枠
    d.rounded_rectangle([bx0 + 34, by1 - 88, bx1 - 34, by1 - 24], radius=6, fill="#f8fafc", outline="#cbd5e1", width=1)
    d.text((bx0 + 48, by1 - 74), "保管部署：＿＿＿＿＿＿＿＿　　次回点検日：20＿＿年＿＿月", font=_pil_font(15, bold=False), fill="#475569")
    d.text((bx0 + 48, by1 - 46), "※帯デザイン・ロゴ位置・記載内容は受注後に無料微調整いたします。", font=_pil_font(13, bold=False), fill="#64748b")

    d.text((34, H - 34), "※本イメージは商談確認用モックです。白無地箱＋オリジナル帯は小ロットから版代を抑えて製作可能です。", font=_pil_font(14, bold=False), fill="#64748b")
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def render_a5_insert_card_png(
    client_name: str,
    set_title: str,
    emergency_contact: str,
    skus: list[str],
    accent_hex: str = "#0f766e",
) -> bytes:
    """
    そのまま印刷して箱へ同梱できる『A5 中身写真チェックリスト＆使用期限カード』PNG（1050×1485 / A5縦比率）。
    """
    W, H = 1050, 1485
    img = Image.new("RGB", (W, H), "#ffffff")
    d = ImageDraw.Draw(img)

    # 上部カラー帯
    d.rectangle([0, 0, W, 172], fill=accent_hex)
    d.text((42, 24), f"{client_name or '〇〇株式会社'} ｜ 防災備蓄セット 同梱内容一覧カード（A5）", font=_pil_font(22, bold=True), fill="#ccfbf1")
    d.text((42, 66), str(set_title or "オリジナル防災セット")[:22], font=_pil_font(38, bold=True), fill="#ffffff")
    d.text((42, 124), f"全 {len(skus)} 品目同梱 ／ 開封時に中身と使用期限をご確認ください", font=_pil_font(20, bold=False), fill="#e2e8f0")

    # 緊急連絡先＆点検日記入ボックス
    d.rounded_rectangle([40, 194, W - 40, 294], radius=10, fill="#f8fafc", outline="#cbd5e1", width=2)
    d.text((62, 212), f"■ 社内緊急連絡先・集合場所：{emergency_contact or '総務部（03-XXXX-XXXX） ／ 避難場所：＿＿＿＿＿＿'}", font=_pil_font(20, bold=True), fill="#0f172a")
    d.text((62, 252), "■ 配布日：20＿＿年＿＿月＿＿日　　■ 次回点検予定：20＿＿年＿＿月　　■ 氏名：＿＿＿＿＿＿＿＿", font=_pil_font(19, bold=False), fill="#334155")

    # 2列写真チェックリスト（最大10品目を1枚A5に綺麗に収納）
    items = [PUBLIC_SKU_MAP[s] for s in skus if s in PUBLIC_SKU_MAP][:10]
    cols = 2
    col_w = 472
    row_h = 198
    gap_x, gap_y = 26, 16
    start_x, start_y = 40, 316

    f_name = _pil_font(20, bold=True)
    f_feat = _pil_font(15, bold=False)
    f_exp = _pil_font(16, bold=True)

    for idx, it in enumerate(items):
        r, c = divmod(idx, cols)
        x0 = start_x + c * (col_w + gap_x)
        y0 = start_y + r * (row_h + gap_y)
        d.rounded_rectangle([x0, y0, x0 + col_w, y0 + row_h], radius=10, fill="#ffffff", outline="#cbd5e1", width=2)
        # 左サムネ（130×130）
        d.rounded_rectangle([x0 + 12, y0 + 16, x0 + 148, y0 + 152], radius=8, fill="#ffffff", outline="#e2e8f0", width=1)
        try:
            with Image.open(io.BytesIO(base64.b64decode(_load_thumb_b64(it["sku"])))) as th:
                th_r = th.convert("RGB")
                th_r.thumbnail((126, 126))
                img.paste(th_r, (x0 + 12 + (136 - th_r.width) // 2, y0 + 16 + (136 - th_r.height) // 2))
        except Exception:
            pass
        # 右側：チェック枠＋商品名＋特長＋期限メモ欄
        d.rectangle([x0 + 164, y0 + 20, x0 + 186, y0 + 42], outline=accent_hex, width=3)
        d.text((x0 + 196, y0 + 18), f"No.{idx+1:02d}  [{it['cat'].split(' ', 1)[-1]}]", font=f_exp, fill=accent_hex)
        ty = y0 + 50
        for ln in _wrap_text(d, it["name"], f_name, col_w - 180, max_lines=2):
            d.text((x0 + 164, ty), ln, font=f_name, fill="#0f172a")
            ty += 25
        for ln in _wrap_text(d, it["feature"], f_feat, col_w - 180, max_lines=2):
            d.text((x0 + 164, ty + 4), ln, font=f_feat, fill="#475569")
            ty += 20
        d.rounded_rectangle([x0 + 164, y0 + row_h - 36, x0 + col_w - 14, y0 + row_h - 10], radius=5, fill="#f1f5f9")
        d.text((x0 + 174, y0 + row_h - 32), f"{it['expiry']} ／ 確認欄：[　]", font=f_feat, fill="#334155")

    d.line([40, H - 68, W - 40, H - 68], fill="#cbd5e1", width=2)
    d.text((42, H - 52), "※本カードはA5サイズ（148×210mm）でそのまま印刷・セット箱へ同梱いただけます。", font=_pil_font(17, bold=False), fill="#64748b")
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


# =========================================================================
# 4. Streamlit UI（PCフルワイド・スリム白ヘッダー・1画面一望レイアウト）
# =========================================================================
def main() -> None:
    st.set_page_config(page_title="スマイルキッズ パートナー＆法人提案ポータル", page_icon="🌐", layout="wide")
    st.session_state.setdefault("pt1_mode", "partner")

    st.markdown(
        """
        <style>
          .stApp { background-color: #f8fafc; }
          header[data-testid="stHeader"] { background: rgba(248, 250, 252, 0.85) !important; height: 2.5rem !important; }
          .block-container, [data-testid="stMainBlockContainer"] {
              max-width: 100% !important;
              width: 100% !important;
              padding-top: 2.9rem !important;
              padding-left: 1.4rem !important;
              padding-right: 1.4rem !important;
              padding-bottom: 1.5rem !important;
          }
          .top-accent { height: 4px; background: #0f766e; border-radius: 999px; margin: 0 0 10px 0; }
          .kpi-strip {
              display: grid; grid-template-columns: repeat(4, minmax(0, 1fr));
              background: #fff; border: 1px solid #e2e8f0; border-radius: 10px;
              margin: 4px 0 12px 0; overflow: hidden;
          }
          .kpi-cell { padding: 10px 14px; border-right: 1px solid #e2e8f0; }
          .kpi-cell:last-child { border-right: none; }
          .kpi-lbl { font-size: 11px; font-weight: 700; color: #64748b; }
          .kpi-val { font-size: 20px; font-weight: 800; color: #0f172a; margin-top: 2px; }
          .kpi-sub { font-size: 11px; color: #64748b; margin-top: 2px; }
          @media (max-width: 900px) {
              .kpi-strip { grid-template-columns: repeat(2, minmax(0, 1fr)); }
              .block-container, [data-testid="stMainBlockContainer"] { padding-left: 0.7rem !important; padding-right: 0.7rem !important; }
          }
        </style>
        <div class="top-accent"></div>
        """,
        unsafe_allow_html=True,
    )

    # スリム1行白ヘッダー（PCで縦幅を食わないSaaS構成）
    h1, h2, h3 = st.columns([2.2, 3.6, 1.8], vertical_alignment="center")
    h1.markdown(
        '<div style="display:flex;align-items:center;gap:8px;">'
        '<span style="font-size:17px;font-weight:900;color:#0f172a;white-space:nowrap;">🌐 パートナー＆法人提案ポータル</span>'
        '<span style="background:#ecfdf5;color:#065f46;border:1px solid #6ee7b7;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;white-space:nowrap;">原価物理ゼロ</span>'
        '</div>',
        unsafe_allow_html=True,
    )
    mode_sel = h2.segmented_control(
        "機能切替",
        ["partner", "bcp", "mock"],
        default=st.session_state["pt1_mode"],
        format_func=lambda v: {
            "partner": "🤝 代理店名義カタログ",
            "bcp": "🧭 1分BCP診断＆稟議書",
            "mock": "🎁 正面ロゴ帯＆A5同梱カード",
        }[v],
        label_visibility="collapsed",
        key="pt1_mode_seg",
    )
    if mode_sel and mode_sel != st.session_state["pt1_mode"]:
        st.session_state["pt1_mode"] = mode_sel
    h3.markdown('<div style="text-align:right;font-size:11.5px;color:#64748b;">SMILE KIDS 社外公開クリーン版</div>', unsafe_allow_html=True)

    cur_mode = st.session_state["pt1_mode"]

    # --- モード1：代理店名義カタログ工房（左3.8：名義＆商品選定 × 右6.2：ワイドライブプレビュー） ---
    if cur_mode == "partner":
        c_left, c_right = st.columns([3.8, 6.2], gap="medium")
        with c_left:
            with st.container(border=True):
                st.markdown("**① ご提案元（代理店・商社）＆ 価格3択**")
                r1a, r1b = st.columns(2)
                p_comp = r1a.text_input("御社名（提案元）", value="株式会社〇〇商事 防災営業部")
                p_rep = r1b.text_input("ご担当者名", value="山田 太郎")
                r2a, r2b = st.columns(2)
                p_tel = r2a.text_input("連絡先", value="TEL: 03-1234-5678")
                c_comp = r2b.text_input("ご提案先の会社名", value="〇〇生協 共同購入部")
                c_title = st.text_input("カタログタイトル", value="2026年 法人・防災備蓄おすすめ商品ご提案")
                r3a, r3b = st.columns([1.6, 1.0], vertical_alignment="bottom")
                p_mode = r3a.segmented_control(
                    "価格表示",
                    ["hidden", "msrp", "custom"],
                    default="msrp",
                    format_func=lambda v: {"hidden": "非表示", "msrp": "参考上代", "custom": "自社単価入力"}[v],
                ) or "hidden"
                with r3b.popover("🖼️ 御社ロゴ", use_container_width=True):
                    p_logo = st.file_uploader("ロゴ画像（PNG/JPG）", type=["png", "jpg", "jpeg"], key="pt_logo")

            with st.container(border=True):
                st.markdown("**② 掲載商品を選択（スマイルキッズ実写真19品番）**")
                default_skus = ["ADL-006", "ABO-3410", "ABO-1906", "ABO-094", "ABO-1100", "KBO-3530"]
                rows = [
                    {
                        "掲載": (x["sku"] in default_skus),
                        "区分": x["cat"],
                        "品番": x["sku"],
                        "商品名": x["name"],
                        "提案単価¥": x["msrp"],
                        "おすすめメモ": "",
                    }
                    for x in PUBLIC_SMILEKIDS_CATALOG
                ]
                ed = st.data_editor(
                    pd.DataFrame(rows),
                    hide_index=True,
                    use_container_width=True,
                    height=330,
                    column_order=["掲載", "区分", "商品名", "提案単価¥", "おすすめメモ"] if p_mode == "custom" else ["掲載", "区分", "商品名", "おすすめメモ"],
                    disabled=["区分", "商品名"],
                )
                sel_df = ed[ed["掲載"] == True]  # noqa: E712
                sel_skus = sel_df["品番"].tolist()
                c_prices = {r["品番"]: int(r["提案単価¥"] or 0) for _, r in sel_df.iterrows()}
                c_notes = {r["品番"]: str(r["おすすめメモ"] or "") for _, r in sel_df.iterrows()}

        logo_b64 = base64.b64encode(p_logo.getvalue()).decode("ascii") if p_logo is not None else ""
        payload = build_partner_catalog_payload(
            partner_company=p_comp, partner_rep=p_rep, partner_contact=p_tel,
            client_company=c_comp, catalog_title=c_title, price_mode=p_mode,
            selected_skus=sel_skus or default_skus[:4], custom_prices=c_prices,
            custom_notes=c_notes, logo_b64=logo_b64,
        )
        html_str = render_partner_catalog_html(payload)
        png_bytes = render_partner_flyer_png(payload)

        with c_right:
            dl1, dl2, dl3 = st.columns([1.8, 1.5, 1.7], vertical_alignment="center")
            dl1.download_button("📄 代理店名義 A4 HTMLを保存", data=html_str.encode("utf-8"), file_name="代理店名義_ご提案カタログ.html", mime="text/html", type="primary", use_container_width=True)
            dl2.download_button("📸 1枚チラシPNGを保存", data=png_bytes, file_name="代理店名義_1枚チラシ.png", mime="image/png", use_container_width=True)
            dl3.caption(f"📦 {len(html_str.encode('utf-8')) / 1024:.1f} KB（オフライン完結・原価ゼロ）")
            st.components.v1.html(html_str, height=710, scrolling=True)

    # --- モード2：1分BCP診断＆稟議書（左2.6：5問フォーム × 右7.4：KPI帯＋診断カルテ＆稟議書横並び） ---
    elif cur_mode == "bcp":
        b_left, b_right = st.columns([2.6, 7.4], gap="medium")
        with b_left:
            with st.container(border=True):
                st.markdown("**🧭 5問で完了！BCP備蓄診断**")
                b_comp = st.text_input("貴社名（任意）", value="株式会社〇〇テクノロジー")
                b_emp = st.number_input("① 従業員数（名）", min_value=5, max_value=5000, value=80, step=10)
                b_fem = st.slider("② 女性比率（目隠し配慮）", 0, 100, 40, format="%d%%")
                b_days = st.segmented_control("③ 想定待機日数", [1, 3], default=3, format_func=lambda v: f"{v}日間待機") or 3
                b_place = st.selectbox("④ 主な保管場所", ["デスク周り・オフィス常設", "防災倉庫・キャビネット一括", "営業車・車両常備"])
                b_bud = st.number_input("⑤ 1名あたり予算目安(上代¥)", min_value=1500, max_value=20000, value=5000, step=500)

        diag = calc_bcp_diagnosis(b_comp, int(b_emp), int(b_fem), int(b_days), b_place, int(b_bud))
        bcp_html = render_bcp_report_html(diag)

        with b_right:
            st.markdown(
                f"""
                <div class="kpi-strip">
                  <div class="kpi-cell"><div class="kpi-lbl">必要トイレ回数（条例目安）</div><div class="kpi-val" style="color:#0f766e;">{diag['req_toilet_uses']:,} 回</div><div class="kpi-sub">{diag['employees']}名 × {diag['stay_days']}日 × 5回/日</div></div>
                  <div class="kpi-cell"><div class="kpi-lbl">推奨アイテム数</div><div class="kpi-val">{len(diag['lines'])} 品目</div><div class="kpi-sub">{html.escape(diag['storage_place'])}</div></div>
                  <div class="kpi-cell"><div class="kpi-lbl">参考上代合計（税別）</div><div class="kpi-val">¥{diag['msrp_total']:,}</div><div class="kpi-sub">法人一括の特別見積は別途提示</div></div>
                  <div class="kpi-cell"><div class="kpi-lbl">1名あたり上代目安</div><div class="kpi-val">¥{diag['msrp_per_person']:,}</div><div class="kpi-sub">{'予算レンジ内 🟢' if diag['within_budget'] else '上代目安（法人値引前）🟠'}</div></div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            br1, br2 = st.columns([5.6, 4.4], gap="medium")
            with br1:
                st.download_button("📄 診断カルテ＆稟議書HTML（そのまま印刷OK）", data=bcp_html.encode("utf-8"), file_name="BCP防災備蓄診断カルテ_稟議書付.html", mime="text/html", type="primary", use_container_width=True)
                st.components.v1.html(bcp_html, height=580, scrolling=True)
            with br2:
                with st.container(border=True):
                    st.markdown("**📋 そのまま上司へ回せる「社内稟議書（たたき台）」**")
                    st.caption("右上のコピーボタンでWordやワークフローへそのまま貼れます。")
                    st.code(diag["ringi_text"], language="text")

    # --- モード3：正面ロゴ帯モック＆A5同梱カード（PC 3カラム一望レイアウト！） ---
    else:
        m_cfg, m_obi, m_a5 = st.columns([2.8, 3.8, 3.4], gap="medium")
        with m_cfg:
            with st.container(border=True):
                st.markdown("**🎁 オリジナル帯＆A5カード設定**")
                m_comp = st.text_input("貴社名・団体名", value="株式会社〇〇ホールディングス", key="mk_comp")
                m_title = st.text_input("セット名（帯の中央見出し）", value="オフィス帰宅困難 防災7点セット", key="mk_title")
                m_slogan = st.text_input("防災標語・メッセージ", value="もしもの時も、社員と家族の安心を守る。", key="mk_slo")
                m_tel = st.text_input("緊急連絡先・避難場所", value="総務部 03-0000-1111 ／ 〇〇公園", key="mk_tel")
                c_col, c_lg = st.columns([1.0, 1.8], vertical_alignment="center")
                m_col = c_col.color_picker("帯カラー", value="#0f766e")
                with c_lg.popover("🖼️ 貴社ロゴを合成", use_container_width=True):
                    m_logo = st.file_uploader("ロゴ（PNG推奨）", type=["png", "jpg", "jpeg"], key="mk_logo")
                m_skus = st.multiselect(
                    "A5同梱カードへ載せる中身（最大10品目）",
                    [x["sku"] for x in PUBLIC_SMILEKIDS_CATALOG],
                    default=["KBO-3530", "ADL-006", "ABO-3410", "ABO-1906", "ABO-094", "ABO-1100", "ASK-14"],
                    format_func=lambda k: PUBLIC_SKU_MAP[k]["name"],
                )

        obi_png = render_front_obi_mock_png(
            client_name=m_comp, set_title=m_title, slogan=m_slogan, emergency_contact=m_tel,
            obi_color_hex=m_col, logo_bytes=(m_logo.getvalue() if m_logo is not None else None),
        )
        a5_png = render_a5_insert_card_png(
            client_name=m_comp, set_title=m_title, emergency_contact=m_tel,
            skus=m_skus or ["ADL-006", "ABO-3410"], accent_hex=m_col,
        )

        with m_obi:
            with st.container(border=True):
                o1, o2 = st.columns([2.2, 1.4], vertical_alignment="center")
                o1.markdown("**📦 ① 真正面2D 白無地箱＋名入れ帯モック**")
                o2.download_button("📸 帯モックPNG保存", data=obi_png, file_name="オリジナル名入れ帯モック.png", mime="image/png", type="primary", use_container_width=True)
                st.image(obi_png, use_container_width=True)
        with m_a5:
            with st.container(border=True):
                a1, a2 = st.columns([2.2, 1.4], vertical_alignment="center")
                a1.markdown("**📋 ② A5同梱チェックリストカード（入稿可）**")
                a2.download_button("🖨️ A5カードPNG保存", data=a5_png, file_name="A5同梱中身チェックリストカード.png", mime="image/png", type="primary", use_container_width=True)
                st.image(a5_png, use_container_width=True)


if __name__ == "__main__":
    main()
