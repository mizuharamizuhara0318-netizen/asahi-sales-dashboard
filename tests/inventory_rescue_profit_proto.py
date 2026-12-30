# -*- coding: utf-8 -*-
"""
独立試作アプリ②：🔥「在庫レスキュー＆利益防衛コックピット」
==============================================================
100%ダミーデータ専用（スマイルキッズ公開実写真をテスト表示に流用）。
30万行の売上履歴 × 発注検討表（在庫・入庫・原価）× 得意先特値を「キャッシュと粗利」へ直結させる司令室。

搭載機能（3タブ）：
  - タブ1 🔥 滞留在庫レスキュー ＆ 欠品ガード
      ・滞留・過剰在庫を「OEMセット組み込み現金化試算」＋「同カテゴリ購入・未導入先TOP5逆引き」＋「10秒限定特価チラシPNG」
      ・14日以内欠品予報の「もったいない推定粗利カウンター」＋「即納代替品お詫び＆提案HTML/メール」
  - タブ2 🛡️ ゾンビ特値パトロール（粗利防衛）
      ・仕入原価上昇で粗利率が危険ラインを割った特値を自動検知
      ・単純値上げだけでなく「切り返し3択（ケース増／代替スライド／高粗利品セット化）」の粗利回復試算＆商談文面
  - タブ3 🕵️ サイレント離脱見張り番（発注周期アラート）
      ・平均注文間隔（例：45日）から大きく沈黙（75日超）している定番リピート品を自動検知
      ・「そろそろ補充時期では？＋ついで買い2品」の1枚PNGチラシ＆フォローメール生成

起動コマンド:
    python -m streamlit run tests/inventory_rescue_profit_proto.py --server.port 8510
"""
from __future__ import annotations

import base64
import functools
import html
import io
import json
import math
import os
from datetime import date, timedelta
from typing import Any

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
import streamlit as st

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


@functools.lru_cache(maxsize=80)
def _load_thumb_b64(sku: str) -> str:
    p = os.path.join(_THUMB_DIR, f"{sku}.jpg")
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


# =========================================================================
# 1. ダミーデータ＆純粋計算エンジン（滞留現金化・欠品損失・ゾンビ特値・サイレント離脱）
# =========================================================================
def build_dummy_stagnant_items() -> list[dict[str, Any]]:
    return [
        {
            "sku": "KBO-3530", "name": "スツールにもなる防災缶（KBO-3530）", "cat": "防災収納",
            "free_stock": 820, "idle_days": 142, "unit_cost": 1120, "std_wholesale": 1850,
            "stock_value": 820 * 1120, "reason": "法人大口見送りにより倉庫滞留中",
            "prospects": [
                {"customer": "株式会社〇〇総務サービス", "staff": "水原", "cat_annual_sales": 4200000, "match_reason": "オフィス備蓄・トイレを年12回購入、収納缶のみ未導入"},
                {"customer": "〇〇生協 共同購入部", "staff": "佐藤", "cat_annual_sales": 6800000, "match_reason": "防災特集で単価3,000円帯が好調"},
                {"customer": "△△ホームセンター本部", "staff": "高橋", "cat_annual_sales": 5100000, "match_reason": "スツール系・座れるバケツ売場あり"},
                {"customer": "□□マンション管理組合連合", "staff": "水原", "cat_annual_sales": 2100000, "match_reason": "エレベーター内備蓄用途にドンピシャ"},
                {"customer": "◇◇オフィス通販", "staff": "佐藤", "cat_annual_sales": 3400000, "match_reason": "備蓄セット新規拡充シーズン"},
            ],
        },
        {
            "sku": "ABO-19", "name": "防災用薄型ウォーターバッグ 9L（ABO-19）", "cat": "給水用品",
            "free_stock": 2400, "idle_days": 118, "unit_cost": 210, "std_wholesale": 390,
            "stock_value": 2400 * 210, "reason": "6L背負えるタイプへ需要シフトし余剰",
            "prospects": [
                {"customer": "〇〇自治体 危機管理課", "staff": "水原", "cat_annual_sales": 3900000, "match_reason": "備蓄倉庫の省スペース給水袋ニーズ高"},
                {"customer": "△△ドラッグストア本部", "staff": "高橋", "cat_annual_sales": 4600000, "match_reason": "梅雨・台風エンド棚のワンコイン商材に最適"},
                {"customer": "〇〇商事 法人特販", "staff": "佐藤", "cat_annual_sales": 2900000, "match_reason": "OEM防災セットの点数かさ増し材として好相性"},
                {"customer": "□□生協 宅配事業部", "staff": "佐藤", "cat_annual_sales": 5200000, "match_reason": "300円台防災サブ企画の穴埋め枠"},
                {"customer": "◇◇カー用品チェーン", "staff": "高橋", "cat_annual_sales": 1800000, "match_reason": "車載セット同梱パーツ未導入"},
            ],
        },
        {
            "sku": "ACA-4307", "name": "スーパーワイドCOBヘッドライト（ACA-4307）", "cat": "防災ライト",
            "free_stock": 680, "idle_days": 96, "unit_cost": 680, "std_wholesale": 1180,
            "stock_value": 680 * 680, "reason": "秋口コンテナ過入荷分",
            "prospects": [
                {"customer": "△△金物・プロショップ", "staff": "高橋", "cat_annual_sales": 5500000, "match_reason": "現場用LEDライト常連・ワイドCOB未導入"},
                {"customer": "〇〇ホームセンター", "staff": "佐藤", "cat_annual_sales": 4100000, "match_reason": "防災ライト売場の上位価格帯が空席"},
                {"customer": "□□アウトドア卸", "staff": "水原", "cat_annual_sales": 2600000, "match_reason": "春キャンプ前の特価仕入れ時期"},
                {"customer": "◇◇設備メンテナンス会社", "staff": "水原", "cat_annual_sales": 1950000, "match_reason": "作業員ヘルメット配布用のまとめ買い実績あり"},
                {"customer": "〇〇通販モール店", "staff": "高橋", "cat_annual_sales": 3300000, "match_reason": "目玉特価枠で即消化見込み"},
            ],
        },
    ]


def build_dummy_stockout_risks() -> list[dict[str, Any]]:
    today = date.today()
    return [
        {
            "sku": "ABO-3410", "name": "すぐに固まる災害時の緊急トイレ 10回分（ABO-3410）",
            "free_stock": 260, "daily_avg_qty": 29.0, "days_left": 9,
            "next_inbound_date": (today + timedelta(days=21)).isoformat(), "next_inbound_qty": 3000,
            "unit_margin": 310,
            "alt_sku": "ABO-3430", "alt_name": "すぐに固まる災害時の緊急トイレ 30回分（ABO-3430）", "alt_stock": 1350,
            "alt_pitch": "同じW抗菌消臭シリーズ！1回あたり単価がお得な30回分で即納対応可能です。",
        },
        {
            "sku": "ADL-006", "name": "手回し・ソーラー充電式ライト（ADL-006）",
            "free_stock": 115, "daily_avg_qty": 11.5, "days_left": 10,
            "next_inbound_date": (today + timedelta(days=26)).isoformat(), "next_inbound_qty": 1500,
            "unit_margin": 640,
            "alt_sku": "KLA-3404SA", "alt_name": "LEDランタンライト 電池付（KLA-3404SA）", "alt_stock": 1820,
            "alt_pitch": "電池付きで届いてすぐ点灯！価格帯も抑えられ即納1,820個確保可能です。",
        },
        {
            "sku": "ABO-094", "name": "静音アルミブランケット（ABO-094）",
            "free_stock": 380, "daily_avg_qty": 32.0, "days_left": 12,
            "next_inbound_date": (today + timedelta(days=19)).isoformat(), "next_inbound_qty": 5000,
            "unit_margin": 145,
            "alt_sku": "ABO-097", "alt_name": "静音アルミポンチョ（ABO-097）", "alt_stock": 1750,
            "alt_pitch": "静音素材そのまま＋着替え目隠し機能付きの上位品で即納可能です。",
        },
    ]


def calc_stockout_opportunity_loss(item: dict[str, Any]) -> dict[str, Any]:
    """次回入庫までの欠品空白日数と、逃しそうな推定粗利（もったいない額）を算出。"""
    today = date.today()
    inbound_days = max(0, (date.fromisoformat(item["next_inbound_date"]) - today).days)
    gap_days = max(0, inbound_days - int(item["days_left"]))
    lost_qty = int(round(gap_days * float(item["daily_avg_qty"])))
    lost_margin = lost_qty * int(item["unit_margin"])
    return {"inbound_days": inbound_days, "gap_days": gap_days, "lost_qty": lost_qty, "lost_margin": lost_margin}


def calc_stagnant_set_rescue(item: dict[str, Any], qty_per_set: int, rescue_unit_price: int) -> dict[str, Any]:
    """滞留在庫をOEM防災セットへ組み込んだときの消化セット数・キャッシュ回収額を試算。"""
    qps = max(1, int(qty_per_set))
    stock = int(item["free_stock"])
    sets_needed = math.ceil(stock / qps)
    cash_recovered = stock * int(rescue_unit_price)
    book_cost = stock * int(item["unit_cost"])
    gross_profit = cash_recovered - book_cost
    margin_pct = (gross_profit / cash_recovered * 100.0) if cash_recovered > 0 else 0.0
    return {
        "sets_needed": sets_needed,
        "cash_recovered": cash_recovered,
        "book_cost": book_cost,
        "gross_profit": gross_profit,
        "margin_pct": round(margin_pct, 1),
    }


def build_dummy_zombie_prices() -> list[dict[str, Any]]:
    return [
        {
            "id": "ZMB-01", "customer": "〇〇商事株式会社", "staff": "水原",
            "sku": "ABO-3430", "name": "緊急トイレ 30回分（ABO-3430）",
            "special_price": 1120, "old_cost": 810, "current_cost": 945, "annual_qty": 2400,
            "alt_sku": "ABO-3410", "alt_name": "緊急トイレ 10回分（ABO-3410）", "alt_margin_pct": 33.5,
            "bundle_sku": "ABO-4030", "bundle_name": "防臭処理袋 30枚入（ABO-4030）", "bundle_add_profit": 210,
        },
        {
            "id": "ZMB-02", "customer": "△△ホームセンター本部", "staff": "高橋",
            "sku": "ABO-3504", "name": "避難用防災リュック 防水（ABO-3504）",
            "special_price": 1240, "old_cost": 890, "current_cost": 1030, "annual_qty": 1500,
            "alt_sku": "KBO-3530", "alt_name": "スツールにもなる防災缶（KBO-3530）", "alt_margin_pct": 34.0,
            "bundle_sku": "ASK-14", "bundle_name": "安全反射バンドⅡ（ASK-14）", "bundle_add_profit": 165,
        },
        {
            "id": "ZMB-03", "customer": "□□生協 共同購入部", "staff": "佐藤",
            "sku": "ADL-006", "name": "手回し・ソーラー充電式ライト（ADL-006）",
            "special_price": 1220, "old_cost": 860, "current_cost": 990, "annual_qty": 1800,
            "alt_sku": "KLA-3404SA", "alt_name": "LEDランタンライト 電池付（KLA-3404SA）", "alt_margin_pct": 36.2,
            "bundle_sku": "ABO-094", "bundle_name": "静音アルミブランケット（ABO-094）", "bundle_add_profit": 180,
        },
    ]


def evaluate_zombie_price(z: dict[str, Any], target_margin_pct: float = 28.0) -> dict[str, Any]:
    """ゾンビ特値の現在粗利率・旧粗利率・年間粗利毀損額と切り返し3択の回復額を計算。"""
    sp = float(z["special_price"])
    old_m = (sp - float(z["old_cost"])) / sp * 100.0
    cur_m = (sp - float(z["current_cost"])) / sp * 100.0
    annual_erosion = int(round((float(z["current_cost"]) - float(z["old_cost"])) * int(z["annual_qty"])))
    needed_price = int(round(float(z["current_cost"]) / (1.0 - target_margin_pct / 100.0) / 10.0) * 10)
    # 3択切り返し試算
    opt1_case_margin = round(((sp * 1.05) - (float(z["current_cost"]) - 35)) / (sp * 1.05) * 100.0, 1)  # ケース増で物流費-35円＆微改定+5%
    opt3_bundle_price = int(sp + 420)
    opt3_bundle_cost = float(z["current_cost"]) + (420 - float(z["bundle_add_profit"]))
    opt3_bundle_margin = round((opt3_bundle_price - opt3_bundle_cost) / opt3_bundle_price * 100.0, 1)
    return {
        "old_margin_pct": round(old_m, 1),
        "cur_margin_pct": round(cur_m, 1),
        "margin_drop_pt": round(old_m - cur_m, 1),
        "annual_erosion": annual_erosion,
        "needed_price": needed_price,
        "opt1_case_margin": opt1_case_margin,
        "opt2_alt_margin": float(z["alt_margin_pct"]),
        "opt3_bundle_price": opt3_bundle_price,
        "opt3_bundle_margin": opt3_bundle_margin,
    }


def build_dummy_silent_churns() -> list[dict[str, Any]]:
    return [
        {
            "customer": "△△ホームセンター本部", "staff": "高橋",
            "sku": "ATP-20", "name": "地震ポンライトⅡ（ATP-20）",
            "avg_cycle_days": 35, "elapsed_days": 74, "avg_order_qty": 180, "annual_sales": 1620000,
            "addon_skus": ["ADL-006", "ASK-14"],
        },
        {
            "customer": "〇〇法人備蓄サービス", "staff": "水原",
            "sku": "ABO-3410", "name": "災害時の緊急トイレ 10回分（ABO-3410）",
            "avg_cycle_days": 45, "elapsed_days": 86, "avg_order_qty": 320, "annual_sales": 2480000,
            "addon_skus": ["ABO-4030", "ABO-097"],
        },
        {
            "customer": "□□ドラッグストア中部", "staff": "佐藤",
            "sku": "ABO-1100", "name": "メディカル救急セット（ABO-1100）",
            "avg_cycle_days": 60, "elapsed_days": 112, "avg_order_qty": 150, "annual_sales": 1180000,
            "addon_skus": ["ABO-094", "ABO-1906"],
        },
    ]


def calc_churn_delay_ratio(row: dict[str, Any]) -> float:
    return round(float(row["elapsed_days"]) / max(1.0, float(row["avg_cycle_days"])), 2)


# =========================================================================
# 2. 10秒チラシPNG（滞留特価 ／ サイレント離脱フォロー）＆代替提案HTML
# =========================================================================
def render_guerrilla_flyer_png(
    customer_name: str,
    headline: str,
    subline: str,
    items: list[dict[str, Any]],
    staff: str,
    banner_hex: str = "#b91c1c",
) -> bytes:
    """LINE・メール本文へそのまま貼れる10秒限定チラシPNG（横1200px・Pillow日本語）。"""
    W = 1200
    cols = max(1, min(3, len(items)))
    card_w = (W - 80 - (cols - 1) * 20) // cols
    card_h = 330
    H = 210 + card_h + 74

    img = Image.new("RGB", (W, H), "#f8fafc")
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, W, 152], fill=banner_hex)
    d.text((34, 18), f"{customer_name} 様 限定ご案内", font=_pil_font(22, bold=True), fill="#fef08a")
    d.text((34, 54), headline[:28], font=_pil_font(36, bold=True), fill="#ffffff")
    d.text((34, 108), subline[:48], font=_pil_font(18, bold=False), fill="#fee2e2")

    sx = (W - (cols * card_w + (cols - 1) * 20)) // 2
    for idx, it in enumerate(items[:3]):
        x0 = sx + idx * (card_w + 20)
        y0 = 182
        d.rounded_rectangle([x0, y0, x0 + card_w, y0 + card_h], radius=12, fill="#ffffff", outline="#cbd5e1", width=2)
        try:
            with Image.open(io.BytesIO(base64.b64decode(_load_thumb_b64(it["sku"])))) as th:
                th_r = th.convert("RGB")
                th_r.thumbnail((170, 170))
                img.paste(th_r, (x0 + (card_w - th_r.width) // 2, y0 + 14 + (170 - th_r.height) // 2))
        except Exception:
            pass
        ty = y0 + 196
        for ln in _wrap_text(d, it["name"], _pil_font(19, bold=True), card_w - 28, max_lines=2):
            d.text((x0 + 14, ty), ln, font=_pil_font(19, bold=True), fill="#0f172a")
            ty += 24
        if it.get("badge"):
            d.rounded_rectangle([x0 + 14, y0 + card_h - 68, x0 + card_w - 14, y0 + card_h - 16], radius=8, fill="#fef2f2", outline=banner_hex, width=2)
            d.text((x0 + 26, y0 + card_h - 54), it["badge"][:24], font=_pil_font(22, bold=True), fill=banner_hex)

    d.text((34, H - 42), f"※在庫限り・先着順となります。数量・納期はお気軽にご返信ください。 ／ 担当：{staff}（{date.today().strftime('%Y/%m/%d')}）", font=_pil_font(16, bold=False), fill="#475569")
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def render_stockout_alt_html(risk: dict[str, Any], customer_name: str, staff: str) -> str:
    """欠品お詫び＆即納代替品ご提案HTML（客先送付用・原価ゼロ）。"""
    esc = html.escape
    return f"""<!DOCTYPE html>
<html lang="ja"><head><meta charset="utf-8" /><title>納期ご案内・即納代替品のご提案</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; background: #f1f5f9; color: #0f172a; padding: 14px; margin: 0; }}
  .card {{ max-width: 760px; margin: 0 auto; background: #fff; border-top: 6px solid #0f766e; border-radius: 10px; padding: 22px; }}
  .cmp {{ display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-top: 14px; }}
  .box {{ border: 1px solid #cbd5e1; border-radius: 8px; padding: 12px; }}
  .box.ok {{ border: 2px solid #0f766e; background: #f0fdfa; }}
  img {{ width: 130px; height: 130px; object-fit: contain; display: block; margin: 6px auto; background: #fff; padding: 4px; border-radius: 6px; }}
</style></head><body>
<div class="card">
  <div style="font-size:12px;color:#0f766e;font-weight:800;">{esc(customer_name)} 御中（ご提案日：{date.today().strftime('%Y年%m月%d日')}）</div>
  <h2 style="margin:4px 0 8px;">次回入庫予定のご案内 ＆ 即納代替品のご提案</h2>
  <p style="font-size:13px;color:#334155;">いつも大変お世話になっております。ご好評につき現在在庫が僅少となっております品番につきまして、次回入庫予定と即納可能な代替品をご案内申し上げます。</p>
  <div class="cmp">
    <div class="box">
      <div style="font-size:11px;color:#dc2626;font-weight:800;">現在在庫僅少（次回入庫：{esc(risk['next_inbound_date'])}）</div>
      <img src="data:image/jpeg;base64,{_load_thumb_b64(risk['sku'])}" />
      <div style="font-weight:800;font-size:13.5px;">{esc(risk['name'])}</div>
    </div>
    <div class="box ok">
      <div style="font-size:11px;color:#0f766e;font-weight:800;">✅ 即納おすすめ代替品（在庫潤沢）</div>
      <img src="data:image/jpeg;base64,{_load_thumb_b64(risk['alt_sku'])}" />
      <div style="font-weight:800;font-size:13.5px;">{esc(risk['alt_name'])}</div>
      <div style="font-size:12px;color:#134e4a;margin-top:6px;">💡 {esc(risk['alt_pitch'])}</div>
    </div>
  </div>
  <div style="margin-top:14px;font-size:12px;color:#64748b;text-align:right;">ご入用数をお知らせいただけましたら即座に確保手配いたします。 ／ 担当：{esc(staff)}</div>
</div></body></html>"""


# =========================================================================
# 3. Streamlit UI
# =========================================================================
def main() -> None:
    st.set_page_config(page_title="在庫レスキュー＆利益防衛コックピット", page_icon="🔥", layout="wide")
    st.markdown(
        """
        <style>
          .stApp { background-color: #f8fafc; }
          .block-container { max-width: 1320px; padding-top: 2.2rem !important; }
          .hero-bar { background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%); color: #fff; padding: 15px 22px; border-radius: 12px; margin-bottom: 12px; }
        </style>
        """,
        unsafe_allow_html=True,
    )
    stagnants = build_dummy_stagnant_items()
    risks = build_dummy_stockout_risks()
    zombies = build_dummy_zombie_prices()
    churns = build_dummy_silent_churns()

    tot_stag_val = sum(x["stock_value"] for x in stagnants)
    tot_opp_loss = sum(calc_stockout_opportunity_loss(r)["lost_margin"] for r in risks)
    tot_zmb_erosion = sum(evaluate_zombie_price(z)["annual_erosion"] for z in zombies)
    tot_churn_sales = sum(c["annual_sales"] for c in churns)

    st.markdown(
        """
        <div class="hero-bar">
          <div style="font-size:12px;color:#fca5a5;font-weight:700;">社内経営・仕入・営業司令室（ダミーデータ試作）</div>
          <div style="font-size:22px;font-weight:900;margin-top:2px;">🔥 在庫レスキュー ＆ 利益防衛コックピット</div>
          <div style="font-size:12.5px;color:#cbd5e1;margin-top:3px;">発注検討表 × 売上30万行 × 得意先特値 × OEMセットを「キャッシュと粗利」へ直結させる司令塔</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("倉庫の滞留在庫（現金化対象）", f"¥{tot_stag_val:,}", f"{len(stagnants)}品番・90日以上不動")
    k2.metric("欠品もったいない推定粗利", f"¥{tot_opp_loss:,}", f"{len(risks)}品番が14日以内欠品予報", delta_color="inverse")
    k3.metric("ゾンビ特値 年間粗利毀損", f"-¥{tot_zmb_erosion:,}", f"{len(zombies)}社が粗利率22%割れ", delta_color="inverse")
    k4.metric("サイレント離脱 防衛対象売上", f"¥{tot_churn_sales:,}", f"{len(churns)}件が平均周期の1.8倍超沈黙")

    t1, t2, t3 = st.tabs([
        "🔥 滞留在庫レスキュー ＆ 欠品ガード",
        "🛡️ ゾンビ特値パトロール（切り返し3択）",
        "🕵️ サイレント離脱見張り番（周期アラート）",
    ])

    # --- タブ1：滞留現金化 ＆ 欠品ガード ---
    with t1:
        c_left, c_right = st.columns([5.3, 4.7], gap="medium")
        with c_left:
            with st.container(border=True):
                st.markdown("#### 💰 滞留在庫「逆引きマッチング」＆ OEM現金化")
                st_pick = st.selectbox("動かしたい滞留在庫を選択", stagnants, format_func=lambda x: f"{x['name']}（残{x['free_stock']:,}個 ／ 滞留{x['idle_days']}日 ／ 在庫額¥{x['stock_value']:,}）")
                ic1, ic2 = st.columns([1.2, 2.8], vertical_alignment="center")
                ic1.image(base64.b64decode(_load_thumb_b64(st_pick["sku"])), width=120)
                ic2.markdown(
                    f"**{st_pick['name']}**\n\n"
                    f"在庫数：**{st_pick['free_stock']:,}個** ／ 原価：`¥{st_pick['unit_cost']:,}` ／ 通常下代：`¥{st_pick['std_wholesale']:,}`\n\n"
                    f"滞留理由：{st_pick['reason']}"
                )
                s1, s2 = st.columns(2)
                rescue_p = s1.number_input("在庫一掃・特価下代（¥）", min_value=50, value=int(round(st_pick["std_wholesale"] * 0.78 / 10) * 10), step=20)
                q_set = s2.number_input("OEM防災セット組込（1セット入数）", min_value=1, max_value=5, value=1)
                rcalc = calc_stagnant_set_rescue(st_pick, int(q_set), int(rescue_p))
                st.success(
                    f"🧩 **OEMセット現金化試算**：**{rcalc['sets_needed']:,}セット**で倉庫ゼロ！ "
                    f"回収キャッシュ **¥{rcalc['cash_recovered']:,}**（粗利 ¥{rcalc['gross_profit']:,} ／ 粗利率 {rcalc['margin_pct']}%）"
                )
                st.markdown("**🎯 同カテゴリ購入・未導入先 TOP5（逆引きマッチング）**")
                st.dataframe(pd.DataFrame(st_pick["prospects"]), hide_index=True, use_container_width=True, height=205)
                target_cust = st.selectbox("10秒特価チラシを作る得意先", [p["customer"] for p in st_pick["prospects"]])
                flyer_png = render_guerrilla_flyer_png(
                    customer_name=target_cust,
                    headline="在庫限り・特別ご奉仕のご案内",
                    subline=f"通常下代 ¥{st_pick['std_wholesale']:,} → 在庫一掃・特別ご提供価格！",
                    items=[{"sku": st_pick["sku"], "name": st_pick["name"], "badge": f"特価 ¥{int(rescue_p):,}（税別）"}],
                    staff="水原",
                    banner_hex="#b91c1c",
                )
                st.download_button("📸 10秒特価チラシPNGを保存（LINE/メール貼付用）", data=flyer_png, file_name=f"限定特価チラシ_{st_pick['sku']}.png", mime="image/png", type="primary", use_container_width=True)
                with st.expander("📸 生成した特価チラシプレビュー"):
                    st.image(flyer_png, width=680)

        with c_right:
            with st.container(border=True):
                st.markdown("#### ⏳ 14日以内欠品ガード ＆ 代替品ご提案")
                for r in risks:
                    loss = calc_stockout_opportunity_loss(r)
                    with st.container(border=True):
                        st.markdown(
                            f"**🔴 {r['name']}** — 残 **{r['free_stock']:,}個（あと{r['days_left']}日）** ／ 次回入庫 `{r['next_inbound_date']}`\n\n"
                            f"💸 欠品空白 **{loss['gap_days']}日** → もったいない推定粗利：**¥{loss['lost_margin']:,}**（推定{loss['lost_qty']:,}個機会損失）"
                        )
                        st.info(f"✅ 即納代替品：**{r['alt_name']}**（在庫 {r['alt_stock']:,}個）\n\n{r['alt_pitch']}")
                        alt_html = render_stockout_alt_html(r, "〇〇様", "水原")
                        st.download_button(
                            f"📄 『{r['sku']}』欠品お詫び＆代替品ご提案HTML",
                            data=alt_html.encode("utf-8"),
                            file_name=f"代替品ご提案_{r['sku']}_to_{r['alt_sku']}.html",
                            mime="text/html",
                            key=f"dl_alt_{r['sku']}",
                            use_container_width=True,
                        )

    # --- タブ2：ゾンビ特値パトロール ---
    with t2:
        st.caption("仕入原価上昇により、過去の特値がそのまま放置されて粗利率が危険水域（22%未満）へ落ちている案件を自動検知します。")
        for z in zombies:
            ev = evaluate_zombie_price(z)
            with st.container(border=True):
                z1, z2 = st.columns([1.1, 4.9], vertical_alignment="center")
                z1.image(base64.b64decode(_load_thumb_b64(z["sku"])), width=105)
                with z2:
                    st.markdown(
                        f"#### ⚠️ {z['customer']}（担当:{z['staff']}）｜{z['name']}\n"
                        f"特値：**¥{z['special_price']:,}** ／ 原価 `¥{z['old_cost']:,} → ¥{z['current_cost']:,}` ／ "
                        f"粗利率：**{ev['old_margin_pct']}% → :red[{ev['cur_margin_pct']}%]**（-{ev['margin_drop_pt']}pt）／ 年間粗利毀損 **-¥{ev['annual_erosion']:,}**"
                    )
                    o1, o2, o3 = st.columns(3)
                    o1.success(f"**① ケース増・物流費圧縮**\n\n発注単位アップ＋5%調整\n→ 粗利率 **{ev['opt1_case_margin']}%** へ回復")
                    o2.info(f"**② 同区分・代替品スライド**\n\n{z['alt_name']}へ切替\n→ 粗利率 **{ev['opt2_alt_margin']}%**")
                    o3.warning(f"**③ 高粗利品と抱き合わせ**\n\n+{z['bundle_name']}で ¥{ev['opt3_bundle_price']:,}\n→ 合算粗利率 **{ev['opt3_bundle_margin']}%**")

    # --- タブ3：サイレント離脱見張り番 ---
    with t3:
        st.caption("失注ではなく「気づいたら注文が止まっている（平均周期の1.6倍以上経過）」リピート定番を自動検知し、1枚チラシで即フォローします。")
        c_rows = [
            {
                "得意先": c["customer"], "担当": c["staff"], "止まっている定番": c["name"],
                "平均周期": f"{c['avg_cycle_days']}日", "経過日数": f"🔴 {c['elapsed_days']}日（{calc_churn_delay_ratio(c)}倍）",
                "年間実績": f"¥{c['annual_sales']:,}",
            }
            for c in churns
        ]
        st.dataframe(pd.DataFrame(c_rows), hide_index=True, use_container_width=True)
        ch_pick = st.selectbox("フォローチラシを作るサイレント離脱案件", churns, format_func=lambda x: f"{x['customer']}｜{x['name']}（{x['elapsed_days']}日無注文）")
        sku_names = {
            "ATP-20": "地震ポンライトⅡ（ATP-20）", "ADL-006": "手回し・ソーラー充電式ライト（ADL-006）",
            "ASK-14": "巻きつく安全反射バンドⅡ（ASK-14）", "ABO-3410": "緊急トイレ 10回分（ABO-3410）",
            "ABO-4030": "防臭処理袋 30枚入（ABO-4030）", "ABO-097": "静音アルミポンチョ（ABO-097）",
            "ABO-1100": "メディカル救急セット（ABO-1100）", "ABO-094": "静音アルミブランケット（ABO-094）",
            "ABO-1906": "背負えるウォーターバッグ 6L（ABO-1906）",
        }
        fly_items = [{"sku": ch_pick["sku"], "name": ch_pick["name"], "badge": "定番・即納確保OK"}] + [
            {"sku": s, "name": sku_names.get(s, s), "badge": "ついで買いおすすめ"} for s in ch_pick["addon_skus"]
        ]
        ch_png = render_guerrilla_flyer_png(
            customer_name=ch_pick["customer"],
            headline="そろそろ補充の時期ではございませんか？",
            subline="定番品の即納在庫＋一緒に売れているおすすめ2品をご案内します",
            items=fly_items,
            staff=ch_pick["staff"],
            banner_hex="#0f766e",
        )
        fc1, fc2 = st.columns([1.2, 1.8])
        with fc1:
            st.download_button("📸 補充ご提案チラシPNGを保存", data=ch_png, file_name=f"補充ご提案_{ch_pick['sku']}.png", mime="image/png", type="primary", use_container_width=True)
            st.code(
                f"{ch_pick['customer']} 御中\n\nいつも大変お世話になっております。{ch_pick['staff']}です。\n"
                f"定番でお取り扱いいただいております『{ch_pick['name']}』ですが、前回納品から約{ch_pick['elapsed_days']}日経過しており、"
                f"そろそろ在庫補充のタイミングかと存じご連絡いたしました。\n"
                f"即納可能な在庫を確保しておりますので、添付のついで買いおすすめ2品とあわせぜひご検討ください。",
                language="text",
            )
        with fc2:
            st.image(ch_png, use_container_width=True)


if __name__ == "__main__":
    main()
