# -*- coding: utf-8 -*-
"""
独立試作アプリ③：☎️「電話口 3秒即答カウンター ＆ 📦確保商品・発送スケジュールカレンダー」
========================================================================================
100%ダミーデータ専用（スマイルキッズ公開実写真を使用）。
営業事務・倉庫・新人・外回り営業の全員が毎日ブックマークして開く社内インフラ試作。

搭載機能（2大ワークスペース）：
  - タブ1 ☎️ 電話口 3秒即答カウンター（＋切り返しFAQ ＋ 1クリック確保予約）
      ・品番・商品名・JAN・キーワードの検索窓1本だけで、
        ①拠点別フリー在庫（東大阪／関東） ②現在の確保中（取り置き）内訳（誰が何社へ何個・いつ発送予定か）
        ③次回入庫予定日 ④ケース入数・サイズ・リードタイム ⑤即納代替品 ⑥黒塗り試験書有無
        ⑦よくあるツッコミ＆鉄壁切り返しFAQ ⑧公式写真＆商品ページURL を3秒表示！
      ・そのまま「📦 この商品を客先向けに確保＆発送日予約」でタブ2の発送カレンダーへ即追加！
  - タブ2 📦 確保商品・発送スケジュール ＆ 全社タイムマシン（mitoco風シームレスカレンダー・PC＆スマホ両対応）
      ・レーンON/OFF切替：
        📦 確保商品の発送予定（分納・ケース数・出荷ステータス［確保済／ピッキング／出荷済］）
        ⚠️ 確保期限切れ・長期取り置きアラート（営業へ解除・出荷確認メッセージ1クリックコピー）
        🚢 入庫予定・欠品予測日（発注検討表連動）
        🌊 60日先読み 季節商戦仕込み
        🧩 OEM納品締切
      ・日付や予定バーを直接クリック／タップすると「その日の確保・発送編集ダイアログ」が開き、
        出荷ステータス更新・発送日変更・新規確保追加・日別合計ケース数確認がその場で完結！

起動コマンド:
    python -m streamlit run tests/quick_counter_calendar_proto.py --server.port 8511
"""
from __future__ import annotations

import base64
import calendar
import copy
import functools
import html
import json
import math
import os
import sys
import unicodedata
from datetime import date, timedelta
from typing import Any

_PROJ_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJ_ROOT not in sys.path:
    sys.path.insert(0, _PROJ_ROOT)

import pandas as pd
import streamlit as st

from core.ai_concierge import ConciergeApplyItem, FactCard, NextChip
from views.shared_concierge import (
    apply_concierge_bundle_safe,
    consume_concierge_apply,
    render_concierge_apply_feedback,
    render_concierge_bar,
)

_THUMB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "smilekids_thumbs")
_INDEX_PATH = os.path.join(_THUMB_DIR, "catalog_image_index.json")

# =========================================================================
# 1. mitoco風シームレスカレンダー（st.components.v2.component・PC＆スマホ両対応）
# =========================================================================
_SHIP_CAL_CSS = """
.scal-tbl {
    width: 100%;
    border-collapse: collapse;
    table-layout: fixed;
    background: #ffffff;
    font-family: "Yu Gothic UI", "Meiryo", sans-serif;
    border: 1px solid #cbd5e1;
}
.scal-tbl th {
    padding: 6px 0;
    font-size: 12px;
    font-weight: 700;
    text-align: center;
    color: #475569;
    background: #ffffff;
    border-bottom: 1px solid #cbd5e1;
    border-right: 1px solid #e2e8f0;
}
.scal-tbl th:last-child { border-right: none; }
.scal-tbl th.sun { color: #dc2626; }
.scal-tbl th.sat { color: #2563eb; }
.scal-td {
    vertical-align: top;
    height: 112px;
    padding: 3px 4px 4px 4px;
    border: 1px solid #d1d5db;
    background: #ffffff;
    cursor: pointer;
}
.scal-td:hover { background: #f8fafc; }
.scal-td.out { background: #f3f4f6; }
.scal-td.out .scal-dnum { color: #94a3b8; }
.scal-td.today { box-shadow: inset 0 0 0 1.5px #2563eb; }
.scal-td.today .scal-dnum { color: #2563eb; font-weight: 800; }
.scal-head { display: flex; justify-content: space-between; align-items: center; margin: 0 2px 2px 2px; }
.scal-dnum { font-size: 12px; font-weight: 600; color: #475569; user-select: none; }
.scal-cs { font-size: 10px; font-weight: 800; color: #0f766e; background: #f0fdfa; border: 1px solid #99f6e4; border-radius: 4px; padding: 0 4px; }
.scal-ev {
    border-radius: 3px;
    padding: 2px 5px;
    margin-top: 2px;
    font-size: 11.5px;
    font-weight: 600;
    line-height: 1.3;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    cursor: pointer;
}
.scal-ev:hover { filter: brightness(0.94); }
.scal-more { font-size: 10.5px; color: #2563eb; font-weight: 600; margin-top: 2px; padding-left: 2px; }
@media (max-width: 640px) {
    .scal-tbl th { padding: 4px 0; font-size: 11px; }
    .scal-td { height: 64px; padding: 2px; }
    .scal-dnum { font-size: 11px; }
    .scal-cs { display: none; }
    .scal-ev { padding: 1px 2px; margin-top: 2px; font-size: 9px; line-height: 1.2; }
    .scal-more { font-size: 8.5px; }
}
"""

_SHIP_CAL_JS = """
export default function(component) {
    const { data, parentElement, setTriggerValue } = component;
    let root = parentElement.querySelector("#scal-root");
    if (!root) {
        root = document.createElement("div");
        root.id = "scal-root";
        parentElement.appendChild(root);
    }
    const esc = (s) => String(s ?? "")
        .replace(/&/g, "&amp;").replace(/</g, "&lt;")
        .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");

    const dows = ["日", "月", "火", "水", "木", "金", "土"];
    let h = '<table class="scal-tbl"><thead><tr>';
    dows.forEach((d, i) => {
        const cls = i === 0 ? "sun" : (i === 6 ? "sat" : "");
        h += `<th class="${cls}">${d}</th>`;
    });
    h += "</tr></thead><tbody>";
    for (const wk of (data?.weeks || [])) {
        h += "<tr>";
        for (const c of wk) {
            const cls = ["scal-td", c.in_m ? "" : "out", c.is_today ? "today" : ""].filter(Boolean).join(" ");
            const csBadge = c.cartons > 0 ? `<span class="scal-cs">${c.cartons}c/s</span>` : "";
            h += `<td class="${cls}" data-date="${esc(c.iso)}">`;
            h += `<div class="scal-head"><span class="scal-dnum">${esc(c.day_label)}</span>${csBadge}</div>`;
            const evs = c.events || [];
            evs.slice(0, 3).forEach((ev) => {
                h += `<div class="scal-ev" data-date="${esc(c.iso)}" data-id="${esc(ev.id || "")}" title="${esc(ev.tooltip)}" style="background:${esc(ev.bg)};color:${esc(ev.tx)};">${esc(ev.label)}</div>`;
            });
            if (evs.length > 3) {
                h += `<div class="scal-more" data-date="${esc(c.iso)}">さらに ${evs.length - 3} 件</div>`;
            }
            h += "</td>";
        }
        h += "</tr>";
    }
    h += "</tbody></table>";
    root.innerHTML = h;

    root.onclick = (e) => {
        const evEl = e.target.closest(".scal-ev");
        if (evEl) {
            e.stopPropagation();
            setTriggerValue("picked", { date: evEl.dataset.date, id: evEl.dataset.id || "", ts: Date.now() });
            return;
        }
        const td = e.target.closest("td[data-date]");
        if (td) {
            setTriggerValue("picked", { date: td.dataset.date, id: "", ts: Date.now() });
        }
    };
}
"""

_ship_calendar_v2 = (
    st.components.v2.component(
        name="asahi_ship_schedule_calendar",
        html='<div id="scal-root"></div>',
        css=_SHIP_CAL_CSS,
        js=_SHIP_CAL_JS,
    )
    if hasattr(getattr(st.components, "v2", None), "component")
    else None
)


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
    p = os.path.join(_THUMB_DIR, f"{sku}.jpg")
    if os.path.exists(p):
        with open(p, "rb") as fp:
            return base64.b64encode(fp.read()).decode("ascii")
    return ""


# =========================================================================
# 2. ダミーマスタ（電話口3秒即答＋切り返しFAQ）＆確保発送スケジュールデータ
# =========================================================================
def build_dummy_quick_catalog() -> list[dict[str, Any]]:
    today = date.today()
    return [
        {
            "sku": "ABO-3410", "jan": "4962644943410", "name": "すぐに固まる災害時の緊急トイレ 10回分（W抗菌消臭）",
            "cat": "🚽 トイレ", "free_osaka": 1240, "free_kanto": 620,
            "case_qty": 24, "size_mm": "W135×D45×H205mm", "weight_g": 320, "lt_days": 2,
            "next_inbound": (today + timedelta(days=14)).isoformat(), "inbound_qty": 3000,
            "alt_sku": "ABO-3430", "alt_note": "30回分（在庫1,350個・同W抗菌消臭）",
            "evidences": ["✅ 抗菌試験成績書（黒塗り済・即提出可）", "✅ 消臭試験成績書（黒塗り済・即提出可）"],
            "faqs": [
                ("Q. 何年保存できますか？", "A. 凝固剤は未開封で約10年保存目安です。試験成績書（黒塗り済）も即日PDF提出できます。"),
                ("Q. 本当に臭いは漏れませんか？", "A. W抗菌・消臭凝固剤＋専用防臭袋の2重対策です。さらに厳格な用途には防臭袋（ABO-4030）併用をおすすめします。"),
                ("Q. 洋式便器以外でも使えますか？", "A. バケツや段ボール等にも袋を被せて使えます。便座が必要な現場には組立便座付 ABO-7010 をご案内ください。"),
            ],
        },
        {
            "sku": "ABO-3430", "jan": "4962644943434", "name": "すぐに固まる災害時の緊急トイレ 30回分（W抗菌消臭）",
            "cat": "🚽 トイレ", "free_osaka": 950, "free_kanto": 400,
            "case_qty": 12, "size_mm": "W175×D85×H230mm", "weight_g": 890, "lt_days": 2,
            "next_inbound": (today + timedelta(days=22)).isoformat(), "inbound_qty": 2000,
            "alt_sku": "ABO-3410", "alt_note": "10回分（在庫1,860個・3個組で代替可）",
            "evidences": ["✅ 抗菌試験成績書（黒塗り済・即提出可）", "✅ 消臭試験成績書（黒塗り済・即提出可）"],
            "faqs": [
                ("Q. 1ケース何個入り？法人直送の送料は？", "A. 1ケース12個入りです。2ケース以上なら混載便手配が割安になります。"),
                ("Q. 50回分のOEMオリジナル箱にもできますか？", "A. 1,000セット〜白無地箱＋オリジナル帯なら版代1万円で最短25日納品可能です。"),
            ],
        },
        {
            "sku": "ADL-006", "jan": "4962644940068", "name": "手回し・ソーラー充電式ライト",
            "cat": "💡 明かり", "free_osaka": 540, "free_kanto": 310,
            "case_qty": 20, "size_mm": "W142×D52×H68mm", "weight_g": 245, "lt_days": 2,
            "next_inbound": (today + timedelta(days=18)).isoformat(), "inbound_qty": 1500,
            "alt_sku": "KLA-3404SA", "alt_note": "LEDランタン電池付（在庫1,820個・即納）",
            "evidences": ["✅ 製品仕様書（公開版）", "⚠️ バッテリー安全シート（要確認・担当へ確認）"],
            "faqs": [
                ("Q. 乾電池は別売りですか？", "A. 内蔵充電池へ手回し・ソーラー・USBで充電できます（乾電池不要で長期備蓄に最適）。"),
                ("Q. スマホ充電はiPhoneでも使えますか？", "A. USB出力ポート搭載のため、お手持ちの充電ケーブルを挿せば非常用充電が可能です。"),
            ],
        },
        {
            "sku": "KBO-3530", "jan": "4962644943533", "name": "あると安心！スツールにもなる防災缶",
            "cat": "🎒 収納", "free_osaka": 620, "free_kanto": 200,
            "case_qty": 4, "size_mm": "Φ305×H370mm", "weight_g": 1280, "lt_days": 3,
            "next_inbound": "在庫潤沢（予定なし）", "inbound_qty": 0,
            "alt_sku": "ABO-3504", "alt_note": "防水防災リュック（在庫820個）",
            "evidences": ["✅ 耐荷重試験仕様書（公開版）"],
            "faqs": [
                ("Q. 耐荷重は何kgまで座れますか？", "A. 成人男性でも安心してお座りいただける耐荷重設計です（公式仕様書を即提出可）。"),
                ("Q. 中身入りのオリジナル防災セットにできますか？", "A. 定番ライト・トイレ・給水袋を入れたオリジナル防災缶セットも50セット〜対応可能です。"),
            ],
        },
        {
            "sku": "ATP-20", "jan": "4962644940204", "name": "地震ポンライトⅡ",
            "cat": "💡 明かり", "free_osaka": 680, "free_kanto": 300,
            "case_qty": 30, "size_mm": "W64×D64×H142mm", "weight_g": 140, "lt_days": 2,
            "next_inbound": (today + timedelta(days=25)).isoformat(), "inbound_qty": 2400,
            "alt_sku": "KLA-3404SA", "alt_note": "LEDランタン電池付（在庫1,820個）",
            "evidences": ["✅ 製品仕様書（公開版）"],
            "faqs": [
                ("Q. どのくらいの揺れで点灯しますか？", "A. 震度4相当の揺れや衝撃で自動点灯し、停電時の暗闇でもすぐ位置が分かります。"),
            ],
        },
        {
            "sku": "ABO-094", "jan": "4962644940945", "name": "静音アルミブランケット",
            "cat": "🛏️ 防寒", "free_osaka": 2100, "free_kanto": 1100,
            "case_qty": 100, "size_mm": "W1300×H2100mm（展開時）", "weight_g": 65, "lt_days": 1,
            "next_inbound": (today + timedelta(days=19)).isoformat(), "inbound_qty": 5000,
            "alt_sku": "ABO-097", "alt_note": "静音アルミポンチョ（在庫1,750個）",
            "evidences": ["✅ 製品仕様書（公開版）"],
            "faqs": [
                ("Q. 通常のアルミシートとの違いは？", "A. 避難所の夜間でクレームになりやすい「カサカサ音」を抑えた静音素材です。"),
            ],
        },
        {
            "sku": "ABO-3504", "jan": "4962644943502", "name": "避難用防災リュック 防水タイプ",
            "cat": "🎒 収納", "free_osaka": 520, "free_kanto": 300,
            "case_qty": 10, "size_mm": "W320×D160×H450mm", "weight_g": 480, "lt_days": 2,
            "next_inbound": (today + timedelta(days=30)).isoformat(), "inbound_qty": 1000,
            "alt_sku": "KBO-3530", "alt_note": "スツール防災缶（在庫820個）",
            "evidences": ["✅ 撥水・防水仕様書（公開版）"],
            "faqs": [
                ("Q. 企業ロゴの名入れ印刷はできますか？", "A. シルク印刷1色名入れ（100個〜）またはオリジナルタグ付けで対応可能です。"),
            ],
        },
    ]


def build_dummy_reservations() -> list[dict[str, Any]]:
    """確保商品（取り置き）の発送スケジュール初期データ（分納・確保期限切れ含む）。"""
    today = date.today()
    return [
        {
            "res_id": "RSV-001", "customer": "〇〇自治体 危機管理課", "staff": "水原",
            "sku": "ABO-3410", "item_name": "緊急トイレ 10回分（ABO-3410）",
            "qty": 480, "case_qty": 24, "warehouse": "東大阪",
            "ship_date": (today + timedelta(days=1)).isoformat(),
            "hold_until": (today + timedelta(days=3)).isoformat(),
            "status": "ピッキング中", "split_note": "第1回分納（全2回）", "memo": "4t車チャーター・午前必着",
        },
        {
            "res_id": "RSV-002", "customer": "〇〇生協 共同購入部", "staff": "佐藤",
            "sku": "ADL-006", "item_name": "手回し・ソーラー充電式ライト（ADL-006）",
            "qty": 200, "case_qty": 20, "warehouse": "関東",
            "ship_date": (today + timedelta(days=2)).isoformat(),
            "hold_until": (today + timedelta(days=5)).isoformat(),
            "status": "確保済", "split_note": "一括納品", "memo": "生協専用バーコード貼付済確認",
        },
        {
            "res_id": "RSV-003", "customer": "△△ホームセンター本部", "staff": "高橋",
            "sku": "KBO-3530", "item_name": "スツールにもなる防災缶（KBO-3530）",
            "qty": 120, "case_qty": 4, "warehouse": "東大阪",
            "ship_date": (today + timedelta(days=4)).isoformat(),
            "hold_until": (today - timedelta(days=3)).isoformat(),  # 確保期限切れデモ！
            "status": "確保期限超過", "split_note": "納品日未確定・長期取り置き", "memo": "先方センター受入枠待ちで2週間滞留",
        },
        {
            "res_id": "RSV-004", "customer": "〇〇自治体 危機管理課", "staff": "水原",
            "sku": "ABO-3410", "item_name": "緊急トイレ 10回分（ABO-3410）",
            "qty": 480, "case_qty": 24, "warehouse": "東大阪",
            "ship_date": (today + timedelta(days=8)).isoformat(),
            "hold_until": (today + timedelta(days=10)).isoformat(),
            "status": "確保済", "split_note": "第2回分納（完納）", "memo": "試験成績書（黒塗り済）同梱",
        },
        {
            "res_id": "RSV-005", "customer": "□□オフィス備蓄サービス", "staff": "佐藤",
            "sku": "ABO-094", "item_name": "静音アルミブランケット（ABO-094）",
            "qty": 600, "case_qty": 100, "warehouse": "関東",
            "ship_date": today.isoformat(),
            "hold_until": (today + timedelta(days=1)).isoformat(),
            "status": "出荷完了", "split_note": "一括納品", "memo": "路線便発送済・送り状通知済",
        },
    ]


def build_dummy_company_events() -> list[dict[str, Any]]:
    """全社タイムマシン（入庫予定・季節仕込み・OEM締切）。"""
    today = date.today()
    return [
        {"id": "EV-IN1", "cat": "入庫・欠品", "date": (today + timedelta(days=14)).isoformat(), "label": "🚢 入庫 ABO-3410(3,000)", "bg": "#dbeafe", "tx": "#1e3a8a", "tooltip": "コンテナ入庫予定：ABO-3410 緊急トイレ10回分 3,000個（東大阪）"},
        {"id": "EV-IN2", "cat": "入庫・欠品", "date": (today + timedelta(days=9)).isoformat(), "label": "⚠️ 欠品予測 ABO-3410", "bg": "#fee2e2", "tx": "#991b1b", "tooltip": "発注検討表アラート：ABO-3410 がこの日頃にフリー在庫切れ予測"},
        {"id": "EV-SEA1", "cat": "季節仕込み", "date": (today + timedelta(days=5)).isoformat(), "label": "🌊 60日先読み：春新生活・防災仕込", "bg": "#fef3c7", "tx": "#78350f", "tooltip": "過去3年売上トレンド：2ヶ月後の防災・新生活需要向け商談開始目安"},
        {"id": "EV-OEM1", "cat": "OEM締切", "date": (today + timedelta(days=6)).isoformat(), "label": "🧩 OEM版下確定（〇〇自治体）", "bg": "#e0e7ff", "tx": "#312e81", "tooltip": "OEMパズル連動：〇〇自治体 50回トイレ専用帯データ確定締切"},
    ]


def search_quick_catalog(catalog: list[dict[str, Any]], query: str) -> list[dict[str, Any]]:
    q = unicodedata.normalize("NFKC", str(query or "")).strip().lower()
    if not q:
        return catalog
    tokens = q.split()
    out = []
    for item in catalog:
        blob = unicodedata.normalize(
            "NFKC",
            f"{item['sku']} {item['jan']} {item['name']} {item['cat']} {item['alt_note']}",
        ).lower()
        if all(t in blob for t in tokens):
            out.append(item)
    return out


def calc_reserved_qty_by_sku(reservations: list[dict[str, Any]]) -> dict[str, int]:
    """出荷完了を除く『現在確保中（取り置き中）』の合計数量をSKU別に算出。"""
    totals: dict[str, int] = {}
    for r in reservations:
        if r.get("status") == "出荷完了":
            continue
        sku = str(r["sku"])
        totals[sku] = totals.get(sku, 0) + int(r.get("qty", 0))
    return totals


def find_expired_holds(reservations: list[dict[str, Any]], base_date: date | None = None) -> list[dict[str, Any]]:
    """確保期限（hold_until）を超過している未出荷取り置きを抽出する。"""
    today = base_date or date.today()
    out = []
    for r in reservations:
        if r.get("status") == "出荷完了":
            continue
        hu = str(r.get("hold_until", ""))
        if hu and date.fromisoformat(hu) < today:
            out.append(r)
    return out


def build_hold_nudge_message(r: dict[str, Any]) -> str:
    return (
        f"【📦 確保商品の期限確認】{r['staff']}さん\n"
        f"・得意先：{r['customer']}\n"
        f"・確保品番：{r['item_name']}（{r['qty']:,}個 ／ {r['warehouse']}倉庫）\n"
        f"・確保期限：{r['hold_until']}（期限超過中）\n"
        f"・予定発送日：{r['ship_date']}（{r.get('split_note', '')}）\n"
        f"出荷確定日または確保解除のご連絡をお願いいたします！"
    )


# =========================================================================
# 3. Streamlit UI
# =========================================================================
def _init_state() -> None:
    if "qc3_init" not in st.session_state:
        st.session_state["qc3_catalog"] = build_dummy_quick_catalog()
        st.session_state["qc3_reservations"] = build_dummy_reservations()
        st.session_state["qc3_company_events"] = build_dummy_company_events()
        st.session_state["qc3_cal_year"] = date.today().year
        st.session_state["qc3_cal_month"] = date.today().month
        st.session_state["qc3_cal_cats"] = ["確保発送", "期限超過", "入庫・欠品", "季節仕込み", "OEM締切"]
        st.session_state["qc3_open_day_iso"] = ""
        st.session_state["qc3_last_ts"] = 0
        st.session_state["qc3_init"] = True


@st.dialog("📦 この日の確保商品・発送スケジュール編集", width="large")
def _day_ship_dialog(target_iso: str) -> None:
    res_list = st.session_state["qc3_reservations"]
    cat_list = st.session_state["qc3_catalog"]
    td = date.fromisoformat(target_iso)
    dow = ["月", "火", "水", "木", "金", "土", "日"][td.weekday()]
    st.markdown(f"### 📅 {td.year}年{td.month}月{td.day}日（{dow}）の確保・発送一覧")

    day_items = [r for r in res_list if r["ship_date"] == target_iso]
    if day_items:
        tot_cs = sum(math.ceil(int(r["qty"]) / max(1, int(r.get("case_qty", 10)))) for r in day_items if r["status"] != "出荷完了")
        st.info(f"この日の未出荷 合計：**{len([x for x in day_items if x['status'] != '出荷完了'])}件 ／ 約 {tot_cs} ケース**")
        for r in day_items:
            with st.container(border=True):
                c1, c2, c3 = st.columns([2.2, 1.3, 1.3])
                c1.markdown(f"**{r['customer']}**（担当:{r['staff']}）\n\n`{r['sku']}` {r['item_name']} — **{r['qty']:,}個**（{r['warehouse']}）")
                new_st = c2.selectbox(
                    "出荷ステータス",
                    ["確保済", "ピッキング中", "出荷完了", "確保期限超過"],
                    index=["確保済", "ピッキング中", "出荷完了", "確保期限超過"].index(r["status"]) if r["status"] in ("確保済", "ピッキング中", "出荷完了", "確保期限超過") else 0,
                    key=f"dst_{r['res_id']}_{target_iso}",
                )
                new_dt = c3.date_input("発送予定日変更", value=date.fromisoformat(r["ship_date"]), key=f"ddt_{r['res_id']}_{target_iso}")
                new_memo = st.text_input("倉庫・配送メモ", value=r.get("memo", ""), key=f"dmm_{r['res_id']}_{target_iso}")
                if st.button("💾 更新", key=f"dsave_{r['res_id']}_{target_iso}", type="primary"):
                    r["status"] = new_st
                    r["ship_date"] = new_dt.isoformat()
                    r["memo"] = new_memo
                    st.toast(f"{r['res_id']} を更新しました！")
                    st.rerun()
    else:
        st.caption("この日に予定されている確保商品の発送はありません。")

    st.divider()
    st.markdown("**➕ この日に新しい『確保商品・発送予定』を追加**")
    with st.form(f"add_rsv_{target_iso}"):
        f1, f2, f3 = st.columns([1.8, 1.0, 1.0])
        n_cust = f1.text_input("得意先名", placeholder="例：〇〇商事株式会社")
        n_staff = f2.selectbox("担当営業", ["水原", "佐藤", "高橋"])
        n_wh = f3.selectbox("出荷倉庫", ["東大阪", "関東"])
        f4, f5, f6 = st.columns([2.2, 0.9, 1.1])
        n_item = f4.selectbox("確保する商品", cat_list, format_func=lambda x: f"{x['sku']}｜{x['name']}")
        n_qty = f5.number_input("確保数量", min_value=1, value=100, step=10)
        n_split = f6.text_input("分納・備考", value="一括納品")
        n_memo = st.text_input("倉庫・送り状メモ", placeholder="例：午前着指定・試験書同梱")
        if st.form_submit_button("📦 確保＆発送予定を登録", type="primary", use_container_width=True):
            if n_cust.strip():
                res_list.append({
                    "res_id": f"RSV-{len(res_list)+1:03d}",
                    "customer": n_cust.strip(),
                    "staff": n_staff,
                    "sku": n_item["sku"],
                    "item_name": n_item["name"],
                    "qty": int(n_qty),
                    "case_qty": int(n_item["case_qty"]),
                    "warehouse": n_wh,
                    "ship_date": target_iso,
                    "hold_until": (td + timedelta(days=3)).isoformat(),
                    "status": "確保済",
                    "split_note": n_split,
                    "memo": n_memo,
                })
                st.toast("確保商品の発送予定をカレンダーへ追加しました！")
                st.rerun()


def _build_ops_concierge_context_and_tools(
    catalog: list[dict[str, Any]],
    res_list: list[dict[str, Any]],
    rsv_by_sku: dict[str, int],
    expired_holds: list[dict[str, Any]],
) -> tuple[dict[str, Any], list[dict[str, Any]], dict[str, Any]]:
    """試作③（電話口3秒即答＆確保カレンダー）用のDIツールとコンテキストを構築する。"""
    cat_by_sku = {str(x["sku"]).upper(): x for x in catalog}
    cat_items_for_cng = [
        {
            "sku": x["sku"],
            "name": x["name"],
            "cat": x["cat"],
            "short_feature": x.get("alt_note", ""),
            "case_qty": int(x.get("case_qty", 0)),
            "thumb_b64": _load_thumb_b64(x["sku"]),
        }
        for x in catalog
    ]
    cust_names = list(dict.fromkeys([r["customer"] for r in res_list] + ["関西生協", "〇〇生協", "〇〇自治体", "△△ホームセンター", "〇〇商事"]))

    def _lookup_stock(sku: str) -> dict[str, Any]:
        it = cat_by_sku.get(str(sku or "").upper())
        if not it:
            return {"answer_md": f"🔍 品番 `{sku}` はマスタに見つかりませんでした。", "fact_cards": [], "next_chips": []}
        sk = it["sku"]
        tot_free = int(it["free_osaka"]) + int(it["free_kanto"])
        tot_rsv = int(rsv_by_sku.get(sk, 0))
        sku_rsvs = [r for r in res_list if r["sku"] == sk and r["status"] != "出荷完了"]
        rsv_note = " ／ ".join(f"{r['customer']}({r['qty']}個・{r['ship_date'][5:]})" for r in sku_rsvs) or "現在取り置きなし"
        card = FactCard(
            title=f"📦 {sk}｜{it['name']}",
            tone="warn" if tot_free < 500 else "ok",
            metrics=[
                ("即納フリー計", f"{tot_free:,}個"),
                ("大阪 / 関東", f"{it['free_osaka']:,} / {it['free_kanto']:,}"),
                ("現在確保中", f"{tot_rsv:,}個（{len(sku_rsvs)}件）"),
                ("次回入庫予定", f"{it['next_inbound']} (+{it['inbound_qty']:,})"),
            ],
            footnote=f"1c/s={it['case_qty']}入 ／ 代替品：{it['alt_sku']}（{it['alt_note']}） ／ 確保内訳：{rsv_note}",
        )
        return {
            "answer_md": f"☎️ **{sk}（{it['name']}）** の即答データです。このまま確保予約や代替確認へ進めます。",
            "fact_cards": [card],
            "next_chips": [
                NextChip("📦 この商品を確保予約する", "create_reserve_draft", {"sku": sk, "item_name": it["name"]}),
                NextChip(f"🔄 代替品 {it['alt_sku']} を見る", "lookup_stock_sku", {"sku": it["alt_sku"]}),
                NextChip("✉️ 欠品・代替案内メール(AI)", "open_bridge_email", {"extra_note": f"{it['name']}の在庫・代替案内"}),
            ],
        }

    cross_signals = {
        "overdue_items": [
            {"id": r["res_id"], "label": f"確保期限超過：{r['customer']} {r['sku']}({r['qty']}個)", "due_date": r["hold_until"]}
            for r in expired_holds
        ],
        "stockout_risks": [
            {"sku": "ABO-3410", "name": "緊急トイレ10回分", "days_left": 9, "free_stock": 1860, "reserved_qty": rsv_by_sku.get("ABO-3410", 0), "has_recent_or_reserved": True}
        ],
    }
    ctx = {
        "screen_key": "ops_counter",
        "staff": "水原",
        "item_category_label": "防災用品（在庫・確保確認）",
        "catalog_items": cat_items_for_cng,
        "customer_names": cust_names,
        "cross_signals": cross_signals,
        "nda_strict": False,
    }
    chips = [
        {"label": "📝 LINEから確保予約", "action_id": "memo_intake_prompt"},
        {"label": "🔍 ABO-3410 在庫3秒確認", "action_id": "lookup_stock_sku", "params": {"sku": "ABO-3410"}},
        {"label": "✉️ 欠品お詫び＆代替案内(AI)", "action_id": "open_bridge_email"} if expired_holds else {"label": "🔄 代替・仕様をすぐ聞く", "action_id": "lookup_stock_sku", "params": {"sku": "ADL-006"}},
    ]
    return ctx, chips, {"lookup_stock": _lookup_stock}


def main() -> None:
    st.set_page_config(page_title="3秒即答＆確保商品・発送カレンダー", page_icon="☎️", layout="wide")
    _init_state()
    st.markdown(
        """
        <style>
          .stApp { background-color: #f8fafc; }
          .block-container { max-width: 100% !important; padding-top: 2.2rem !important; padding-left: 1.2rem !important; padding-right: 1.2rem !important; }
          .hero-top { background: linear-gradient(135deg, #1e293b 0%, #0f766e 100%); color: #fff; padding: 14px 20px; border-radius: 12px; margin-bottom: 12px; }
          @media (max-width: 768px) {
            .block-container { padding-left: 0.6rem !important; padding-right: 0.6rem !important; }
          }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if st.session_state.get("qc3_open_day_iso"):
        _iso = st.session_state.pop("qc3_open_day_iso")
        _day_ship_dialog(_iso)

    catalog = st.session_state["qc3_catalog"]
    res_list = st.session_state["qc3_reservations"]
    comp_evs = st.session_state["qc3_company_events"]
    rsv_by_sku = calc_reserved_qty_by_sku(res_list)
    expired_holds = find_expired_holds(res_list)

    # 🧭 3秒ナビ＆AI相談（3行接続：①Apply消費＆反映 ②フィードバック ③文脈バー）
    ops_ctx, ops_chips, ops_tools = _build_ops_concierge_context_and_tools(catalog, res_list, rsv_by_sku, expired_holds)
    _cat_by_sku_apply = {str(x["sku"]).upper(): x for x in catalog}

    def _apply_reserve_stock(item: ConciergeApplyItem) -> None:
        f = item.fields
        cust = str(f.get("customer") or "").strip()
        sku = str(f.get("sku") or "").strip().upper()
        qty = int(f.get("qty") or 0)
        ship_d = str(f.get("ship_date") or "").strip()
        if not cust or not sku or qty <= 0 or not ship_d:
            raise ValueError("得意先・品番・数量・発送日のいずれかが未入力です")
        m_item = _cat_by_sku_apply.get(sku, {})
        sd_obj = date.fromisoformat(ship_d)
        res_list.append({
            "res_id": f"RSV-{len(res_list)+1:03d}",
            "customer": cust,
            "staff": "水原",
            "sku": sku,
            "item_name": str(m_item.get("name") or f.get("item_name") or sku),
            "qty": qty,
            "case_qty": int(m_item.get("case_qty", 12)),
            "warehouse": "東大阪",
            "ship_date": ship_d,
            "hold_until": (sd_obj + timedelta(days=2)).isoformat(),
            "status": "確保済",
            "split_note": "3秒ナビ登録",
            "memo": str(f.get("memo") or ""),
        })

    _cng_bundle = consume_concierge_apply("ops_counter")
    _cng_report = apply_concierge_bundle_safe(_cng_bundle, {"reserve_stock": _apply_reserve_stock})
    if _cng_report and _cng_report.applied_items:
        rsv_by_sku = calc_reserved_qty_by_sku(res_list)
        expired_holds = find_expired_holds(res_list)
        ops_ctx, ops_chips, ops_tools = _build_ops_concierge_context_and_tools(catalog, res_list, rsv_by_sku, expired_holds)

    active_rsv_cnt = sum(1 for r in res_list if r["status"] != "出荷完了")

    st.markdown(
        """
        <div class="hero-top">
          <div style="font-size:12px;color:#ccfbf1;font-weight:700;">事務・倉庫・新人・外回り営業 毎日ブックマーク用インフラ（ダミー試作）</div>
          <div style="font-size:21px;font-weight:900;margin-top:2px;">☎️ 電話口 3秒即答カウンター ＆ 📦 確保商品・発送カレンダー</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    render_concierge_apply_feedback(_cng_report, "ops_counter", ops_ctx)
    render_concierge_bar("ops_counter", ops_ctx, ops_chips, tool_registry=ops_tools)

    t1, t2 = st.tabs([
        "☎️ 電話口 3秒即答カウンター（在庫・確保内訳・代替・FAQ）",
        f"📦 確保商品・発送カレンダー ＆ 全社タイムマシン（未出荷{active_rsv_cnt}件 ／ 期限超過{len(expired_holds)}件）",
    ])

    # =====================================================================
    # タブ1：☎️ 電話口 3秒即答カウンター
    # =====================================================================
    with t1:
        q = st.text_input(
            "🔍 品番・商品名・JAN・キーワードを1秒検索（例：ABO-3410 / トイレ / 充電 / 4962644）",
            placeholder="電話口で聞いた品番やキーワードをそのまま打ってください...",
        )
        hits = search_quick_catalog(catalog, q)
        st.caption(f"ヒット件数：**{len(hits)} 品番**（拠点フリー在庫・確保中内訳・入庫・代替・試験書・切り返しFAQを1画面表示）")

        for item in hits:
            sku = item["sku"]
            tot_free = int(item["free_osaka"]) + int(item["free_kanto"])
            tot_rsv = int(rsv_by_sku.get(sku, 0))
            sku_rsvs = [r for r in res_list if r["sku"] == sku and r["status"] != "出荷完了"]
            b64 = _load_thumb_b64(sku)
            purl = str(_load_img_index().get(sku, {}).get("product_url", ""))

            with st.container(border=True):
                c_img, c_info, c_act = st.columns([1.0, 3.8, 1.4], vertical_alignment="top")
                if b64:
                    c_img.image(base64.b64decode(b64), width=115)
                if purl:
                    c_img.link_button("↗ 公式ページ", purl, use_container_width=True)

                with c_info:
                    st.markdown(f"#### `{sku}` {item['name']}  `{item['cat']}`")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("即納フリー在庫", f"{tot_free:,}個", f"大阪{item['free_osaka']:,} / 関東{item['free_kanto']:,}")
                    m2.metric("現在確保中（取置）", f"{tot_rsv:,}個", f"{len(sku_rsvs)}件発送待ち")
                    m3.metric("1ケース入数 / LT", f"{item['case_qty']}個入", f"出荷目安 {item['lt_days']}営業日")
                    m4.metric("次回入庫予定", str(item["next_inbound"]), f"+{item['inbound_qty']:,}個" if item["inbound_qty"] else "潤沢")

                    st.caption(f"JAN: `{item['jan']}` ／ サイズ: {item['size_mm']} ／ 重量: {item['weight_g']}g ／ 🔄 欠品時代替：`{item['alt_sku']}` {item['alt_note']}")
                    st.markdown("　".join(item["evidences"]))

                    if sku_rsvs:
                        r_txt = " ／ ".join(f"**{r['customer']}**({r['qty']}個・発送`{r['ship_date'][5:]}`・{r['staff']})" for r in sku_rsvs)
                        st.warning(f"📦 **確保中内訳**：{r_txt}")

                    with st.expander("🛡️ よくあるツッコミ＆鉄壁の切り返しFAQ（クリックで即確認）"):
                        for fq, fa in item["faqs"]:
                            st.markdown(f"**{fq}**\n\n{fa}")

                with c_act:
                    with st.popover("📦 確保＆発送予約", use_container_width=True):
                        p_cust = st.text_input("確保する得意先", placeholder="例：〇〇商事", key=f"qc_c_{sku}")
                        p_staff = st.selectbox("担当", ["水原", "佐藤", "高橋"], key=f"qc_s_{sku}")
                        p_wh = st.selectbox("倉庫", ["東大阪", "関東"], key=f"qc_w_{sku}")
                        p_qty = st.number_input("確保数", min_value=1, value=item["case_qty"] * 2, step=item["case_qty"], key=f"qc_q_{sku}")
                        p_dt = st.date_input("発送予定日", value=date.today() + timedelta(days=3), key=f"qc_d_{sku}")
                        p_memo = st.text_input("メモ（分納・着時間等）", key=f"qc_m_{sku}")
                        if st.button("カレンダーへ登録", key=f"qc_go_{sku}", type="primary", use_container_width=True):
                            if p_cust.strip():
                                res_list.append({
                                    "res_id": f"RSV-{len(res_list)+1:03d}",
                                    "customer": p_cust.strip(), "staff": p_staff,
                                    "sku": sku, "item_name": item["name"],
                                    "qty": int(p_qty), "case_qty": int(item["case_qty"]), "warehouse": p_wh,
                                    "ship_date": p_dt.isoformat(), "hold_until": (p_dt + timedelta(days=2)).isoformat(),
                                    "status": "確保済", "split_note": "一括納品", "memo": p_memo,
                                })
                                st.toast(f"{p_cust} 様向け {sku}×{p_qty}個 を発送カレンダーへ登録しました！")
                                st.rerun()

    # =====================================================================
    # タブ2：📦 確保商品・発送スケジュール ＆ 全社タイムマシン
    # =====================================================================
    with t2:
        cy = int(st.session_state["qc3_cal_year"])
        cm = int(st.session_state["qc3_cal_month"])
        today = date.today()
        active_cats = set(st.session_state["qc3_cal_cats"])

        col_cal, col_side = st.columns([7.5, 2.5], gap="medium")

        with col_cal:
            n1, n2, n3, n4, n5 = st.columns([3.0, 0.55, 0.55, 0.8, 1.3], vertical_alignment="center")
            n1.markdown(f"### 📅 {cy}年 {cm}月 確保商品・発送＆全社カレンダー")
            if n2.button("‹", use_container_width=True):
                dp = date(cy, cm, 1) - timedelta(days=1)
                st.session_state["qc3_cal_year"], st.session_state["qc3_cal_month"] = dp.year, dp.month
                st.rerun()
            if n3.button("›", use_container_width=True):
                dn = date(cy, cm, 28) + timedelta(days=5)
                st.session_state["qc3_cal_year"], st.session_state["qc3_cal_month"] = dn.year, dn.month
                st.rerun()
            if n4.button("今日", use_container_width=True):
                st.session_state["qc3_cal_year"], st.session_state["qc3_cal_month"] = today.year, today.month
                st.rerun()
            with n5.popover("＋ 確保発送を追加", use_container_width=True):
                add_d = st.date_input("発送予定日を選択", value=today + timedelta(days=2), key="scal_add_d")
                if st.button("この日の登録画面を開く", type="primary", use_container_width=True):
                    st.session_state["qc3_open_day_iso"] = add_d.isoformat()
                    st.rerun()

            # イベント収集（日別ケース数も自動集計）
            ev_by_day: dict[str, list[dict[str, Any]]] = {}
            cs_by_day: dict[str, int] = {}
            for r in res_list:
                is_exp = (r["status"] == "確保期限超過") or (r["status"] != "出荷完了" and date.fromisoformat(r["hold_until"]) < today)
                cat_k = "期限超過" if is_exp else "確保発送"
                if cat_k not in active_cats:
                    continue
                if r["status"] != "出荷完了":
                    cs = math.ceil(int(r["qty"]) / max(1, int(r.get("case_qty", 10))))
                    cs_by_day[r["ship_date"]] = cs_by_day.get(r["ship_date"], 0) + cs
                if r["status"] == "出荷完了":
                    bg, tx, ico = "#e2e8f0", "#475569", "✅ "
                elif is_exp:
                    bg, tx, ico = "#e03131", "#ffffff", "⚠️ "
                elif r["status"] == "ピッキング中":
                    bg, tx, ico = "#0f766e", "#ffffff", "📦 "
                else:
                    bg, tx, ico = "#ccfbf1", "#134e4a", "📦 "
                ev_by_day.setdefault(r["ship_date"], []).append({
                    "id": r["res_id"],
                    "label": f"{ico}{r['customer'][:7]} {r['sku']}×{r['qty']}",
                    "bg": bg, "tx": tx,
                    "tooltip": f"{r['customer']}｜{r['item_name']}×{r['qty']}個（{r['warehouse']}・{r['status']}・{r['split_note']}・担当:{r['staff']}）",
                })
            for ce in comp_evs:
                if ce["cat"] in active_cats:
                    ev_by_day.setdefault(ce["date"], []).append(ce)

            cal = calendar.Calendar(firstweekday=6)
            weeks_payload = []
            for wi, wk in enumerate(cal.monthdatescalendar(cy, cm)):
                row_c = []
                for di, d in enumerate(wk):
                    iso = d.isoformat()
                    dlbl = f"{d.month}/{d.day}" if (d.day == 1 or (wi == 0 and di == 0)) else str(d.day)
                    row_c.append({
                        "iso": iso, "day_label": dlbl, "in_m": (d.month == cm),
                        "is_today": (d == today), "cartons": cs_by_day.get(iso, 0),
                        "events": ev_by_day.get(iso, []),
                    })
                weeks_payload.append(row_c)

            if _ship_calendar_v2 is not None:
                res_cal = _ship_calendar_v2(data={"weeks": weeks_payload}, key="asahi_ship_cal_main", on_picked_change=lambda: None)
                picked = getattr(res_cal, "picked", None) or (res_cal.get("picked") if isinstance(res_cal, dict) else None)
                if picked and picked.get("date") and picked.get("ts") != st.session_state.get("qc3_last_ts"):
                    st.session_state["qc3_last_ts"] = picked["ts"]
                    st.session_state["qc3_open_day_iso"] = picked["date"]
                    st.rerun()

        with col_side:
            st.markdown("#### ⚠️ 確保期限切れ・長期取り置き")
            if not expired_holds:
                st.success("期限超過の長期取り置きはありません")
            for er in expired_holds:
                with st.container(border=True):
                    st.markdown(f"**🔴 {er['customer']}**（担当:{er['staff']}）\n\n`{er['sku']}` **{er['qty']:,}個**（期限 `{er['hold_until']}` 超過）")
                    with st.popover("📩 担当営業へ確認催促文コピー", use_container_width=True):
                        st.code(build_hold_nudge_message(er), language="text")

            st.markdown("#### 📦 直近の発送予定（未出荷）")
            upcoming = sorted([r for r in res_list if r["status"] != "出荷完了"], key=lambda x: x["ship_date"])
            for ur in upcoming[:5]:
                with st.container(border=True):
                    u1, u2 = st.columns([3.8, 0.9], vertical_alignment="top")
                    cs_u = math.ceil(int(ur["qty"]) / max(1, int(ur.get("case_qty", 10))))
                    u1.markdown(f"**{ur['ship_date'][5:]}** `{ur['status']}`\n\n**{ur['customer']}**（{ur['sku']}×{ur['qty']:,} / 約{cs_u}c/s）")
                    if u2.button("✏️", key=f"side_ed_{ur['res_id']}", type="tertiary"):
                        st.session_state["qc3_open_day_iso"] = ur["ship_date"]
                        st.rerun()

            with st.container(border=True):
                st.markdown("**🎨 表示レーン（ON/OFF）**")
                lanes = [
                    ("確保発送", "#0f766e", "📦 確保商品の発送予定"),
                    ("期限超過", "#e03131", "⚠️ 確保期限切れアラート"),
                    ("入庫・欠品", "#2563eb", "🚢 入庫予定・欠品予報"),
                    ("季節仕込み", "#d97706", "🌊 60日先読み季節仕込み"),
                    ("OEM締切", "#4f46e5", "🧩 OEM納品・版下締切"),
                ]
                new_lanes = []
                for lk, lcol, llbl in lanes:
                    lc1, lc2 = st.columns([0.2, 1.8], vertical_alignment="center")
                    lc1.markdown(f"<span style='display:inline-block;width:12px;height:12px;border-radius:3px;background:{lcol};'></span>", unsafe_allow_html=True)
                    if lc2.checkbox(llbl, value=(lk in active_cats), key=f"lane_chk_{lk}"):
                        new_lanes.append(lk)
                if set(new_lanes) != active_cats:
                    st.session_state["qc3_cal_cats"] = new_lanes
                    st.rerun()


if __name__ == "__main__":
    main()
