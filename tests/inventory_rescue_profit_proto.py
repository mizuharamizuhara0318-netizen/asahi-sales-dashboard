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
# 3. Streamlit UI（PCフルワイド・スリム白ヘッダー・1行KPIストリップ・横3カラム一望）
# =========================================================================
def main() -> None:
    st.set_page_config(page_title="在庫レスキュー＆利益防衛コックピット", page_icon="🔥", layout="wide")
    st.session_state.setdefault("ir2_mode", "rescue")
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
          .top-accent { height: 4px; background: #1e293b; border-radius: 999px; margin: 0 0 10px 0; }
          .kpi-strip {
              display: grid; grid-template-columns: repeat(4, minmax(0, 1fr));
              background: #fff; border: 1px solid #e2e8f0; border-radius: 10px;
              margin: 4px 0 12px 0; overflow: hidden;
          }
          .kpi-cell { padding: 10px 14px; border-right: 1px solid #e2e8f0; font-variant-numeric: tabular-nums; }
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
    stagnants = build_dummy_stagnant_items()
    risks = build_dummy_stockout_risks()
    zombies = build_dummy_zombie_prices()
    churns = build_dummy_silent_churns()

    tot_stag_val = sum(x["stock_value"] for x in stagnants)
    tot_opp_loss = sum(calc_stockout_opportunity_loss(r)["lost_margin"] for r in risks)
    tot_zmb_erosion = sum(evaluate_zombie_price(z)["annual_erosion"] for z in zombies)
    tot_churn_sales = sum(c["annual_sales"] for c in churns)

    # スリム1行白ヘッダー
    h1, h2, h3 = st.columns([2.3, 3.8, 1.5], vertical_alignment="center")
    h1.markdown(
        '<div style="display:flex;align-items:center;gap:8px;">'
        '<span style="font-size:17px;font-weight:900;color:#0f172a;white-space:nowrap;">🔥 在庫レスキュー＆利益防衛</span>'
        '<span style="background:#fef2f2;color:#b91c1c;border:1px solid #fecaca;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;white-space:nowrap;">キャッシュ司令室</span>'
        '</div>',
        unsafe_allow_html=True,
    )
    m_sel = h2.segmented_control(
        "切替",
        ["rescue", "zombie", "churn"],
        default=st.session_state["ir2_mode"],
        format_func=lambda v: {
            "rescue": f"🔥 滞留現金化＆欠品({len(stagnants)+len(risks)})",
            "zombie": f"🛡️ ゾンビ特値({len(zombies)})",
            "churn": f"🕵️ サイレント離脱({len(churns)})",
        }[v],
        label_visibility="collapsed",
        key="ir2_mode_seg",
    )
    if m_sel and m_sel != st.session_state["ir2_mode"]:
        st.session_state["ir2_mode"] = m_sel
    h3.markdown('<div style="text-align:right;font-size:11.5px;color:#64748b;">発注検討表 × 売上30万行</div>', unsafe_allow_html=True)

    # 1行4連コンパクトKPIストリップ
    st.markdown(
        f"""
        <div class="kpi-strip">
          <div class="kpi-cell"><div class="kpi-lbl">倉庫の滞留在庫（現金化対象）</div><div class="kpi-val">¥{tot_stag_val:,}</div><div class="kpi-sub">{len(stagnants)}品番・90日以上不動</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">欠品もったいない推定粗利</div><div class="kpi-val" style="color:#dc2626;">¥{tot_opp_loss:,}</div><div class="kpi-sub">{len(risks)}品番が14日以内欠品予報</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">ゾンビ特値 年間粗利毀損</div><div class="kpi-val" style="color:#dc2626;">-¥{tot_zmb_erosion:,}</div><div class="kpi-sub">{len(zombies)}社が粗利率22%割れ</div></div>
          <div class="kpi-cell"><div class="kpi-lbl">サイレント離脱 防衛対象売上</div><div class="kpi-val" style="color:#0f766e;">¥{tot_churn_sales:,}</div><div class="kpi-sub">{len(churns)}件が平均周期1.8倍超沈黙</div></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    cur_m = st.session_state["ir2_mode"]

    # --- モード1：滞留現金化（左3.4：対象＆試算 ＋ 中3.3：未導入TOP5＆10秒チラシ） × 欠品ガード（右3.3）のPC3カラム一望！ ---
    if cur_m == "rescue":
        col_a, col_b, col_c = st.columns([3.3, 3.4, 3.3], gap="medium")
        with col_a:
            with st.container(border=True):
                st.markdown("**💰 ① 滞留在庫選択 ＆ OEM現金化試算**")
                st_pick = st.selectbox(
                    "動かす滞留品",
                    stagnants,
                    format_func=lambda x: f"{x['sku']}｜{x['free_stock']:,}個・{x['idle_days']}日不動（¥{x['stock_value']:,}）",
                    label_visibility="collapsed",
                )
                ia1, ia2 = st.columns([1.0, 2.2], vertical_alignment="center")
                ia1.image(base64.b64decode(_load_thumb_b64(st_pick["sku"])), width=95)
                ia2.markdown(
                    f"**{st_pick['name']}**\n\n在庫 **{st_pick['free_stock']:,}個** ／ 原価 `¥{st_pick['unit_cost']:,}` ／ 通常下代 `¥{st_pick['std_wholesale']:,}`\n\n_{st_pick['reason']}_"
                )
                s1, s2 = st.columns(2)
                rescue_p = s1.number_input("在庫一掃・特価下代(¥)", min_value=50, value=int(round(st_pick["std_wholesale"] * 0.78 / 10) * 10), step=20)
                q_set = s2.number_input("OEMセット組込(個)", min_value=1, max_value=5, value=1)
                rcalc = calc_stagnant_set_rescue(st_pick, int(q_set), int(rescue_p))
                st.success(
                    f"🧩 **{rcalc['sets_needed']:,}セット**で倉庫ゼロ！\n\n"
                    f"回収キャッシュ **¥{rcalc['cash_recovered']:,}**（粗利 ¥{rcalc['gross_profit']:,} ／ {rcalc['margin_pct']}%）"
                )
                st.markdown("**🎯 同カテゴリ購入・未導入先 TOP5**")
                st.dataframe(
                    pd.DataFrame([{"得意先": p["customer"], "担当": p["staff"], "相性理由": p["match_reason"]} for p in st_pick["prospects"]]),
                    hide_index=True, use_container_width=True, height=210,
                )

        with col_b:
            with st.container(border=True):
                st.markdown("**📸 ② 10秒ゲリラ特価チラシ（LINE・メール即送付）**")
                target_cust = st.selectbox("チラシを作る得意先", [p["customer"] for p in st_pick["prospects"]])
                flyer_png = render_guerrilla_flyer_png(
                    customer_name=target_cust,
                    headline="在庫限り・特別ご奉仕のご案内",
                    subline=f"通常下代 ¥{st_pick['std_wholesale']:,} → 在庫一掃・特別ご提供価格！",
                    items=[{"sku": st_pick["sku"], "name": st_pick["name"], "badge": f"特価 ¥{int(rescue_p):,}（税別）"}],
                    staff="水原",
                    banner_hex="#b91c1c",
                )
                st.download_button("📸 10秒特価チラシPNGを保存", data=flyer_png, file_name=f"限定特価チラシ_{st_pick['sku']}.png", mime="image/png", type="primary", use_container_width=True)
                st.image(flyer_png, use_container_width=True)

        with col_c:
            with st.container(border=True):
                st.markdown("**⏳ ③ 14日以内欠品ガード ＆ 代替品ご提案**")
                for r in risks:
                    loss = calc_stockout_opportunity_loss(r)
                    with st.container(border=True):
                        rc1, rc2 = st.columns([0.85, 2.5], vertical_alignment="center")
                        rc1.image(base64.b64decode(_load_thumb_b64(r["sku"])), width=72)
                        rc2.markdown(
                            f"**🔴 {r['sku']}** 残 **{r['free_stock']:,}個（あと{r['days_left']}日）**\n\n"
                            f"入庫 `{r['next_inbound_date'][5:]}` ／ 機会損失 **¥{loss['lost_margin']:,}**\n\n"
                            f"➡️ 即納代替：**`{r['alt_sku']}`**（在庫{r['alt_stock']:,}）"
                        )
                        alt_html = render_stockout_alt_html(r, "〇〇様", "水原")
                        st.download_button(
                            f"📄 代替品ご提案HTML（{r['sku']}→{r['alt_sku']}）",
                            data=alt_html.encode("utf-8"),
                            file_name=f"代替品ご提案_{r['sku']}_to_{r['alt_sku']}.html",
                            mime="text/html",
                            key=f"dl_alt_{r['sku']}",
                            use_container_width=True,
                        )

    # --- モード2：ゾンビ特値パトロール（上段ワイド一覧テーブル＋下段切り返し3択＆交渉文面） ---
    elif cur_m == "zombie":
        z_rows = []
        for z in zombies:
            ev = evaluate_zombie_price(z)
            z_rows.append({
                "ID": z["id"], "得意先": z["customer"], "担当": z["staff"], "品番・商品名": z["name"],
                "現行特値": f"¥{z['special_price']:,}", "原価推移": f"¥{z['old_cost']:,}→¥{z['current_cost']:,}",
                "粗利率変化": f"{ev['old_margin_pct']}% → 🔴 {ev['cur_margin_pct']}%", "年間粗利毀損": f"-¥{ev['annual_erosion']:,}",
            })
        st.dataframe(pd.DataFrame(z_rows), hide_index=True, use_container_width=True)

        z_pick = st.selectbox("切り返し3択を詳しく見る案件", zombies, format_func=lambda x: f"{x['customer']}｜{x['name']}（特値¥{x['special_price']:,}）")
        ev = evaluate_zombie_price(z_pick)
        zl, zr = st.columns([5.8, 4.2], gap="medium")
        with zl:
            with st.container(border=True):
                st.markdown(f"**🛡️ {z_pick['customer']}（担当:{z_pick['staff']}）｜粗利回復の切り返し3択**")
                o1, o2, o3 = st.columns(3)
                o1.success(f"**① ケース増・物流費圧縮**\n\n発注単位アップ＋5%調整\n→ 粗利率 **{ev['opt1_case_margin']}%**")
                o2.info(f"**② 同区分・代替スライド**\n\n{z_pick['alt_name']}へ切替\n→ 粗利率 **{ev['opt2_alt_margin']}%**")
                o3.warning(f"**③ 高粗利品とセット化**\n\n+{z_pick['bundle_name']}\n→ 合算 **{ev['opt3_bundle_margin']}%**")
        with zr:
            with st.container(border=True):
                st.markdown("**📋 訪問・メール交渉トーク（コピー可）**")
                st.code(
                    f"{z_pick['customer']} 御中\nいつもお世話になっております。{z_pick['staff']}です。\n"
                    f"ご愛顧いただいております『{z_pick['name']}』につきまして、原材料・物流費高騰に伴い現行条件の維持が難しくなっております。\n"
                    f"単純値上げではなく、①ケース単位おまとめによる物流効率化、または②『{z_pick['alt_name']}』／③セット企画でのご提案をご用意いたしましたので、ぜひご相談させてください。",
                    language="text",
                )

    # --- モード3：サイレント離脱見張り番（上段ワイド一覧＋下段左右2ペイン） ---
    else:
        c_rows = [
            {
                "得意先": c["customer"], "担当": c["staff"], "止まっている定番": c["name"],
                "平均周期": f"{c['avg_cycle_days']}日", "無注文経過": f"🔴 {c['elapsed_days']}日（{calc_churn_delay_ratio(c)}倍）",
                "平均発注数": f"{c['avg_order_qty']:,}個", "年間実績": f"¥{c['annual_sales']:,}",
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
        fc1, fc2 = st.columns([4.2, 5.8], gap="medium")
        with fc1:
            with st.container(border=True):
                st.download_button("📸 補充ご提案チラシPNGを保存", data=ch_png, file_name=f"補充ご提案_{ch_pick['sku']}.png", mime="image/png", type="primary", use_container_width=True)
                st.markdown("**📋 フォローメール文面（そのまま送信OK）**")
                st.code(
                    f"{ch_pick['customer']} 御中\n\nいつも大変お世話になっております。{ch_pick['staff']}です。\n"
                    f"定番でお取り扱いいただいております『{ch_pick['name']}』ですが、前回納品から約{ch_pick['elapsed_days']}日経過しており、"
                    f"そろそろ在庫補充のタイミングかと存じご連絡いたしました。\n"
                    f"即納可能な在庫を確保しておりますので、添付のついで買いおすすめ2品とあわせぜひご検討ください。",
                    language="text",
                )
        with fc2:
            with st.container(border=True):
                st.image(ch_png, use_container_width=True)


if __name__ == "__main__":
    main()
