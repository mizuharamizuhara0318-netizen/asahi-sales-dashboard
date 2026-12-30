# -*- coding: utf-8 -*-
"""
既存ダッシュボード × チャット進化（Before / After）ダミー検証環境
========================================================================
100%ダミーデータ専用・本番 app.py / main ブランチ / 実データとは完全分離。
「既存の売上ダッシュボードのチャットが、完全無料コンシェルジュ（🧭 3秒ナビ＆AI相談）＋
 別アプリ頭脳の横断呼び出しによってどう変わるか」を1クリック比較＆実操作で体感するための試作。

起動コマンド:
    python -m streamlit run tests/dashboard_chat_upgrade_proto.py --server.port 8512
"""
from __future__ import annotations

import copy
import os
import sys
from datetime import date, timedelta
from typing import Any

_PROJ_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _PROJ_ROOT not in sys.path:
    sys.path.insert(0, _PROJ_ROOT)

import pandas as pd
import streamlit as st

from core.ai_concierge import (
    ConciergeApplyItem,
    DraftAction,
    FactCard,
    NextChip,
    route_concierge_turn,
)
from views.shared_concierge import (
    apply_concierge_bundle_safe,
    consume_concierge_apply,
    render_concierge_apply_feedback,
    render_concierge_bar,
    render_concierge_home,
)

# =========================================================================
# 1. 100% ダミーデータ（既存ダッシュボード＋別アプリ3本分の横断データ）
# =========================================================================
def _build_dummy_state() -> dict[str, Any]:
    today = date.today()
    sales_df = pd.DataFrame([
        {"年月": "2026-10", "得意先": "関西生協", "担当": "水原", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "売上": 2840000, "粗利": 1022400, "数量": 2200, "特値": 1290},
        {"年月": "2026-11", "得意先": "関西生協", "担当": "水原", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "売上": 3120000, "粗利": 1092000, "数量": 2400, "特値": 1290},
        {"年月": "2026-12", "得意先": "関西生協", "担当": "水原", "品番": "ADL-006", "商品名": "手回しソーラーライト", "売上": 1960000, "粗利": 313600, "数量": 1400, "特値": 1400},
        {"年月": "2026-10", "得意先": "〇〇自治体 危機管理課", "担当": "水原", "品番": "ABO-3430", "商品名": "緊急トイレ30回分", "売上": 4100000, "粗利": 1599000, "数量": 1600, "特値": 2560},
        {"年月": "2026-12", "得意先": "〇〇自治体 危機管理課", "担当": "水原", "品番": "KBO-3530", "商品名": "スツール防災缶", "売上": 1880000, "粗利": 733200, "数量": 500, "特値": 3760},
        {"年月": "2026-10", "得意先": "△△ホームセンター", "担当": "高橋", "品番": "ATP-20", "商品名": "地震ポンライトⅡ", "売上": 1450000, "粗利": 522000, "数量": 1200, "特値": 1210},
        {"年月": "2026-11", "得意先": "△△ホームセンター", "担当": "高橋", "品番": "ABO-094", "商品名": "静音アルミブランケット", "売上": 920000, "粗利": 349600, "数量": 2000, "特値": 460},
        {"年月": "2026-12", "得意先": "□□オフィス備蓄サービス", "担当": "佐藤", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "売上": 1650000, "粗利": 610500, "数量": 1200, "特値": 1375},
    ])

    inventory_items = [
        {
            "sku": "ABO-3410", "name": "緊急トイレ10回分（W抗菌消臭）", "cat": "🚽 トイレ",
            "free_osaka": 260, "free_kanto": 120, "reserved": 480, "case_qty": 24,
            "days_left": 9, "idle_days": 8, "stock_months": 0.4, "unit_cost": 790, "sell_price": 1290,
            "next_inbound": (today + timedelta(days=14)).isoformat(), "inbound_qty": 3000,
            "alt_sku": "ABO-3430", "alt_note": "30回分（在庫1,350個・同W抗菌）",
            "short_feature": "10年保存・W抗菌消臭・省スペース",
        },
        {
            "sku": "ABO-3430", "name": "緊急トイレ30回分（W抗菌消臭）", "cat": "🚽 トイレ",
            "free_osaka": 950, "free_kanto": 400, "reserved": 120, "case_qty": 12,
            "days_left": 48, "idle_days": 14, "stock_months": 1.6, "unit_cost": 1520, "sell_price": 2560,
            "next_inbound": (today + timedelta(days=22)).isoformat(), "inbound_qty": 2000,
            "alt_sku": "ABO-3410", "alt_note": "10回分（3個組代替可）",
            "short_feature": "家族・法人定番30回・黒塗り試験書あり",
        },
        {
            "sku": "ADL-006", "name": "手回し・ソーラー充電式ライト", "cat": "💡 明かり",
            "free_osaka": 540, "free_kanto": 310, "reserved": 200, "case_qty": 20,
            "days_left": 28, "idle_days": 22, "stock_months": 1.2, "unit_cost": 1176, "sell_price": 1400,
            "next_inbound": (today + timedelta(days=18)).isoformat(), "inbound_qty": 1500,
            "alt_sku": "ALA-4308", "alt_note": "丸型センサーライト（滞留特価・即納）",
            "short_feature": "電池不要・USBスマホ充電対応",
        },
        {
            "sku": "ALA-4308", "name": "スマイルキッズ 丸型センサーライト（滞留レスキュー対象）", "cat": "💡 明かり",
            "free_osaka": 1420, "free_kanto": 460, "reserved": 0, "case_qty": 24,
            "days_left": 220, "idle_days": 142, "stock_months": 8.4, "unit_cost": 620, "sell_price": 1150,
            "next_inbound": "予定なし（滞留消化優先）", "inbound_qty": 0,
            "alt_sku": "ATP-20", "alt_note": "地震ポンライトⅡ",
            "short_feature": "丸くて光る常夜灯・停電自動点灯・セット組込で原価-85円",
        },
        {
            "sku": "ATP-20", "name": "地震ポンライトⅡ（丸型・自動点灯）", "cat": "💡 明かり",
            "free_osaka": 680, "free_kanto": 300, "reserved": 0, "case_qty": 30,
            "days_left": 41, "idle_days": 19, "stock_months": 1.5, "unit_cost": 740, "sell_price": 1210,
            "next_inbound": (today + timedelta(days=25)).isoformat(), "inbound_qty": 2400,
            "alt_sku": "ALA-4308", "alt_note": "丸型センサーライト（滞留在庫あり）",
            "short_feature": "丸くて光る・震度4相当で自動点灯",
        },
        {
            "sku": "KBO-3530", "name": "あると安心！スツールにもなる防災缶", "cat": "🎒 収納",
            "free_osaka": 620, "free_kanto": 200, "reserved": 120, "case_qty": 4,
            "days_left": 55, "idle_days": 30, "stock_months": 2.1, "unit_cost": 2250, "sell_price": 3760,
            "next_inbound": "在庫潤沢", "inbound_qty": 0,
            "alt_sku": "ABO-3504", "alt_note": "防水防災リュック",
            "short_feature": "座れる収納スツール・法人オフィス急増",
        },
    ]

    customer_profiles = {
        "関西生協": {
            "staff": "水原", "rank": "特A", "ytd_sales": 18400000, "yoy_pct": -6.4,
            "zombie": {"id": "ZB-01", "customer": "関西生協", "sku": "ADL-006", "cur_margin_pct": 16.0, "margin_drop_pt": 6.2, "note": "仕入高騰後も3年前特値¥1,400のまま（目標比-6.2pt）"},
            "churn": {"customer": "関西生協", "sku": "ABO-3410", "elapsed_days": 62, "delay_ratio": 1.9, "avg_cycle": 32},
            "past_lost": None,
            "nda_strict": False,
        },
        "〇〇自治体 危機管理課": {
            "staff": "水原", "rank": "A", "ytd_sales": 12600000, "yoy_pct": 14.2,
            "zombie": None,
            "churn": None,
            "past_lost": {"proposal_id": "OEM-202609-005", "customer": "〇〇自治体 危機管理課", "months_ago": 3, "lost_reasons": ["価格NG", "納期NG"], "lost_memo": "特注箱MOQ3,000買切で¥1,600届かず。白無地箱＋帯¥1,450なら再提案可"},
            "nda_strict": False,
        },
        "△△ホームセンター": {
            "staff": "高橋", "rank": "A", "ytd_sales": 9800000, "yoy_pct": -11.8,
            "zombie": None,
            "churn": {"customer": "△△ホームセンター", "sku": "ATP-20", "elapsed_days": 78, "delay_ratio": 2.1, "avg_cycle": 37},
            "past_lost": None,
            "nda_strict": False,
        },
        "□□オフィス備蓄サービス": {
            "staff": "佐藤", "rank": "B", "ytd_sales": 6200000, "yoy_pct": 8.5,
            "zombie": None,
            "churn": None,
            "past_lost": None,
            "nda_strict": True,  # NDA物理ロックの体感デモ用！
        },
    }

    reservations = [
        {"res_id": "RSV-001", "customer": "〇〇自治体 危機管理課", "sku": "ABO-3410", "qty": 480, "ship_date": (today + timedelta(days=2)).isoformat(), "status": "ピッキング中", "source": "初期データ"},
        {"res_id": "RSV-002", "customer": "△△ホームセンター", "sku": "KBO-3530", "qty": 120, "ship_date": (today - timedelta(days=2)).isoformat(), "status": "確保期限超過", "source": "初期データ"},
    ]
    deadlines = [
        {"id": "DUE-001", "customer": "〇〇自治体 危機管理課", "due_date": (today + timedelta(days=2)).isoformat(), "note": "防災トイレ50回 3案見積＆抗菌試験書提出", "source": "OEMパズル連動"},
    ]
    tips = [
        {"id": "TIP-001", "text": "防災トイレ50回×1,000個は白無地箱＋オリジナル帯で原価-110円＆LT11日短縮", "source": "OEMパズル連動"},
    ]

    return {
        "sales_df": sales_df,
        "inventory": inventory_items,
        "customers": customer_profiles,
        "reservations": reservations,
        "deadlines": deadlines,
        "tips": tips,
        "legacy_history": [],
    }


def _init_state() -> None:
    if "dbc_init" not in st.session_state:
        st.session_state["dbc_data"] = _build_dummy_state()
        st.session_state["dbc_mode"] = "after"  # "after" | "before"
        st.session_state["dbc_page"] = "home"   # "home" | "sales" | "order" | "logs"
        st.session_state["dbc_selected_cust"] = "関西生協"
        st.session_state["dbc_selected_sku"] = "ABO-3410"
        st.session_state["dbc_init"] = True


# =========================================================================
# 2. 横断DIツール群（ダッシュボードから別アプリ3本の頭脳を呼び出す！）
# =========================================================================
def build_dashboard_concierge_bundle(
    screen_key: str,
    selected_cust: str = "関西生協",
    selected_sku: str = "ABO-3410",
) -> tuple[dict[str, Any], list[dict[str, Any]], dict[str, Any]]:
    data = st.session_state["dbc_data"]
    inv_list = data["inventory"]
    inv_by_sku = {x["sku"].upper(): x for x in inv_list}
    cust_map = data["customers"]
    cprof = cust_map.get(selected_cust, cust_map["関西生協"])
    sales_df: pd.DataFrame = data["sales_df"]

    # ① 別アプリ②（電話口3秒即答＆確保カレンダー）の頭脳をDI注入
    def _tool_lookup_stock(sku: str) -> dict[str, Any]:
        it = inv_by_sku.get(str(sku or "").upper())
        if not it:
            return {"answer_md": f"🔍 品番 `{sku}` は見つかりませんでした。", "fact_cards": [], "next_chips": []}
        tot_free = it["free_osaka"] + it["free_kanto"]
        tone = "danger" if it["days_left"] <= 14 else ("info" if it["idle_days"] >= 90 else "ok")
        fc = FactCard(
            title=f"☎️ [別アプリ連動：3秒即答] {it['sku']}｜{it['name']}",
            tone=tone,
            metrics=[
                ("即納フリー計", f"{tot_free:,}個 (残{it['days_left']}日)"),
                ("大阪 / 関東", f"{it['free_osaka']:,} / {it['free_kanto']:,}"),
                ("現在確保中", f"{it['reserved']:,}個"),
                ("次回入庫予定", f"{it['next_inbound']} (+{it['inbound_qty']:,})"),
            ],
            footnote=f"1c/s={it['case_qty']}入 ／ 代替品：{it['alt_sku']}（{it['alt_note']}）",
        )
        return {
            "answer_md": f"☎️ **電話口3秒即答エンジンの回答**：`{it['sku']}` のフリー在庫は **{tot_free:,}個（予測残{it['days_left']}日）** です。",
            "fact_cards": [fc],
            "next_chips": [
                NextChip("📦 この品番を確保予約する", "create_reserve_draft", {"sku": it["sku"], "item_name": it["name"], "customer": selected_cust}),
                NextChip(f"🔄 代替品 {it['alt_sku']} を確認", "lookup_stock_sku", {"sku": it["alt_sku"]}),
                NextChip("✉️ 欠品・代替案内メール(AI)", "open_bridge_email", {"extra_note": f"{it['name']}の在庫・代替品のご案内"}),
            ],
        }

    # ② 別アプリ③（OEMパズル v3）の頭脳をDI注入
    def _tool_oem_diagnose(_ctx: dict[str, Any]) -> dict[str, Any]:
        fc = FactCard(
            title="🧩 [別アプリ連動：OEMパズル v3] 防災トイレ50回×1,000個 3案概算",
            tone="warn",
            metrics=[
                ("A案（特注箱）", "売価¥1,600 / 原価¥1,114 (粗利30.4%・MOQ買切警告)"),
                ("B案（白無地＋帯）", "売価¥1,480 / 原価¥948 (粗利35.9%・LT14日◎)"),
                ("C案（10年抗菌UP）", "売価¥1,950 / 原価¥1,210 (粗利37.9%・試験書2件◎)"),
                ("おすすめ一手", "白無地箱＋帯で -¥166/個 ＆ 納期11日短縮"),
            ],
            footnote="※ダッシュボード上からOEMパズル計算エンジンを直接呼び出しています",
        )
        drf = DraftAction(
            draft_id="drf_oem_tip_dash",
            action_type="add_tip",
            target_app="oem_studio",
            title="💡 OEMパズルへ3秒ワザ・提案メモを連携保存",
            fields={"tip_text": f"{selected_cust}向け50回トイレは白無地箱＋帯(¥1,480)で予算＆納期クリア"},
            missing_fields=[],
            checked_default=True,
        )
        return {
            "answer_md": "🧩 **OEMパズル計算エンジンの回答**：特注箱（A案）はMOQ3,000買切で粗利30.4%に落ちますが、**B案（白無地箱＋帯）** なら売価¥1,480でも粗利35.9%・LT14日で即提案できます。",
            "fact_cards": [fc],
            "draft_actions": [drf],
            "next_chips": [
                NextChip("🛡️ バイヤー予想ツッコミ3選", "buyer_pushback_3", {}),
                NextChip("✉️ 3案フォローメール(AI)", "open_bridge_email", {"extra_note": "白無地箱＋帯によるコスト＆短納期提案"}),
            ],
        }

    # ③ 既存ダッシュボード（売上・得意先・在庫レスキュー・利益防衛）の統合診断ツール
    def _tool_dashboard_briefing(_ctx: dict[str, Any]) -> dict[str, Any]:
        tot_sales = int(sales_df["売上"].sum())
        tot_gp = int(sales_df["粗利"].sum())
        gp_pct = (tot_gp / max(1, tot_sales)) * 100.0
        fc1 = FactCard(
            title="🔥 今日の最優先アラート（3アプリ横断サマリー）",
            tone="danger",
            metrics=[
                ("① 欠品危機", "ABO-3410 残9日（フリー380 / 確保480）"),
                ("② ゾンビ特値", "関西生協×ADL-006 粗利16.0% (-6.2pt)"),
                ("③ 滞留レスキュー", "ALA-4308 142日滞留（1,880個・現金化¥116万）"),
                ("直近3ヶ月売上", f"¥{tot_sales/10000:,.0f}万（粗利率 {gp_pct:.1f}%）"),
            ],
            footnote="※売上DF・発注検討表・確保カレンダー・OEMパズルを1画面へ統合診断",
        )
        return {
            "answer_md": "☀️ **本日の最優先3件（全アプリ横断）** です。気になるところを1タップすると、そのまま別アプリの頭脳へ深掘りします。",
            "fact_cards": [fc1],
            "next_chips": [
                NextChip("☎️ ABO-3410 在庫・代替を見る", "lookup_stock_sku", {"sku": "ABO-3410"}),
                NextChip("💰 ゾンビ特値の切り返し3択", "buyer_pushback_3", {}),
                NextChip("🧩 OEM50回トイレ3案を試算", "oem_improve_cost_lt", {}),
            ],
        }

    def _tool_buyer_pushback(_ctx: dict[str, Any]) -> dict[str, Any]:
        if cprof.get("zombie"):
            z = cprof["zombie"]
            fc = FactCard(
                title=f"💰 [利益防衛] {z['customer']} × {z['sku']} ゾンビ特値の切り返し3択",
                tone="warn",
                metrics=[
                    ("① 段階改定", "現行¥1,400 → 次回¥1,520（粗利22.6%へ回復）"),
                    ("② 代替品切替", "滞留ALA-4308へ切替で売価下げつつ粗利46%確保"),
                    ("③ 条件付き維持", "1ケース→5ケース一括納品条件で物流費を圧縮"),
                ],
                footnote=z["note"],
            )
            return {
                "answer_md": f"💰 **{z['customer']}** のゾンビ特値（粗利 {z['cur_margin_pct']:.1f}%）に対する3つの交渉カードです。角の立たない値上げ案内文も無料Geminiで作れます。",
                "fact_cards": [fc],
                "next_chips": [
                    NextChip("☎️ 代替ALA-4308の在庫を見る", "lookup_stock_sku", {"sku": "ALA-4308"}),
                    NextChip("✉️ 柔らかい改定案内メール(AI)", "open_bridge_email", {"extra_note": "価格改定または代替品切替の丁寧なご案内"}),
                ],
            }
        fc = FactCard(
            title=f"🛡️ {selected_cust} 商談直前：想定ツッコミ3選＆切り返し",
            tone="info",
            metrics=[
                ("① 予算オーバー", "白無地箱＋オリジナル帯へ切替で-110円/個＆初期費圧縮"),
                ("② 納期がタイト", "国内在庫品＋帯仕様なら最短14日出荷が可能"),
                ("③ 品質エビデンス", "抗菌・消臭試験成績書（黒塗り済）を即日メール提出可能"),
            ],
        )
        return {
            "answer_md": f"🛡️ **{selected_cust}** 向け商談の想定ツッコミ3選です。",
            "fact_cards": [fc],
            "next_chips": [NextChip("✉️ 提案フォローメール(AI)", "open_bridge_email", {})],
        }

    # ④ 既存18本汎用ラッパー（自然文売上照会・OEM相談などを拾う）
    def _legacy_18_wrapper(q: str) -> str:
        if any(k in q for k in ("売上", "ランキング", "推移", "得意先")):
            grp = sales_df.groupby("得意先", as_index=False)[["売上", "粗利"]].sum().sort_values("売上", ascending=False)
            lines = ["📊 **既存18本エンジン（売上確定集計）**"]
            for _, r in grp.iterrows():
                m_pct = (r["粗利"] / max(1, r["売上"])) * 100.0
                lines.append(f"- **{r['得意先']}**：売上 ¥{int(r['売上']):,} ／ 粗利 ¥{int(r['粗利']):,}（{m_pct:.1f}%）")
            return "\n".join(lines)
        if any(k in q for k in ("OEM", "oem", "トイレ", "50回", "3案", "1000個", "1,000個")):
            return "🧩 OEMパズル連携：防災トイレ50回×1,000個は **A案¥1,600 / B案¥1,480(白無地+帯・粗利35.9%) / C案¥1,950(10年抗菌)** が即試算可能です。上の『🧩 OEM50回トイレ3案』チップで詳細カードを確認できます。"
        return ""

    # 横断お節介シグナル（画面の文脈に応じて自動構築！）
    cross_signals: dict[str, Any] = {
        "stockout_risks": [
            {"sku": "ABO-3410", "name": "緊急トイレ10回分", "days_left": 9, "free_stock": 380, "reserved_qty": 480, "has_recent_or_reserved": True}
        ],
        "overdue_items": [
            {"id": "RSV-002", "label": "確保期限超過：△△ホームセンター KBO-3530(120個)", "due_date": (date.today() - timedelta(days=2)).isoformat()}
        ],
        "stagnant_matches": [
            {"sku": "ALA-4308", "name": "丸型センサーライト", "idle_days": 142, "stock_months": 8.4, "cost_delta": -85}
        ],
        "seasonal_peaks": [
            {"id": "SP-SPRING", "label": "春の新生活・法人防災見直し特集", "months_ahead": 3}
        ],
    }
    if cprof.get("zombie"):
        cross_signals["zombie_prices"] = [cprof["zombie"]]
    if cprof.get("churn"):
        cross_signals["silent_churns"] = [cprof["churn"]]
    if cprof.get("past_lost"):
        cross_signals["past_lost_hits"] = [cprof["past_lost"]]

    ctx = {
        "screen_key": screen_key,
        "customer_name": selected_cust,
        "staff": cprof["staff"],
        "item_category_label": f"{inv_by_sku.get(selected_sku, inv_list[0])['name']}",
        "target_sell_price": int(inv_by_sku.get(selected_sku, inv_list[0])["sell_price"]),
        "target_sets": 1000,
        "issue_tags": [t for t in [
            "ゾンビ特値改善" if cprof.get("zombie") else "",
            "サイレント離脱フォロー" if cprof.get("churn") else "",
            "欠品・代替案内" if inv_by_sku.get(selected_sku, {}).get("days_left", 99) <= 14 else "",
        ] if t] or ["提案・売上アップ"],
        "channel_hint": "生協・法人・ホームセンター向け",
        "catalog_items": inv_list,
        "customer_names": list(cust_map.keys()) + ["〇〇生協", "〇〇自治体", "△△ホームセンター"],
        "cross_signals": cross_signals,
        "nda_strict": bool(cprof.get("nda_strict", False)),
    }

    # 画面別＋危険状態による動的チップ差し替え（最大3個）
    if screen_key == "dashboard_sales":
        chips = [
            {"label": "💰 ゾンビ特値の切り返し3択", "action_id": "buyer_pushback_3"} if cprof.get("zombie") else {"label": "🛡️ この得意先の商談カンペ", "action_id": "buyer_pushback_3"},
            {"label": "📝 商談メモから一発仕分け", "action_id": "memo_intake_prompt"},
            {"label": "✉️ 離脱・提案フォロー文(AI)", "action_id": "open_bridge_email"},
        ]
    elif screen_key == "dashboard_order":
        chips = [
            {"label": f"☎️ {selected_sku} 在庫・代替3秒確認", "action_id": "lookup_stock_sku", "params": {"sku": selected_sku}},
            {"label": "🧩 OEM50回トイレ3案を即試算", "action_id": "oem_improve_cost_lt"},
            {"label": "✉️ 欠品お詫び＆代替案内(AI)", "action_id": "open_bridge_email"},
        ]
    else:
        chips = [
            {"label": "🚨 本日の最優先3件（全アプリ横断）", "action_id": "sim_oem_swap"},
            {"label": "📝 LINE・雑メモから8割先入れ", "action_id": "memo_intake_prompt"},
            {"label": "🧩 OEM50回トイレ3案を即試算", "action_id": "oem_improve_cost_lt"},
        ]

    tools = {
        "lookup_stock": _tool_lookup_stock,
        "oem_diagnose": _tool_oem_diagnose,
        "oem_sim_swap": lambda c, _p: _tool_dashboard_briefing(c),
        "buyer_pushback": _tool_buyer_pushback,
        "legacy_18_wrapper": _legacy_18_wrapper,
    }
    return ctx, chips, tools


def _handle_dashboard_applies(screen_key: str, ctx: dict[str, Any]) -> None:
    data = st.session_state["dbc_data"]
    bundle = consume_concierge_apply(screen_key)
    if bundle is None:
        return

    def _h_rsv(item: ConciergeApplyItem) -> None:
        f = item.fields
        if not f.get("customer") or not f.get("sku") or int(f.get("qty") or 0) <= 0:
            raise ValueError("得意先・品番・数量が必要です")
        data["reservations"].append({
            "res_id": f"RSV-{len(data['reservations'])+1:03d}",
            "customer": str(f["customer"]),
            "sku": str(f["sku"]).upper(),
            "qty": int(f["qty"]),
            "ship_date": str(f.get("ship_date") or date.today().isoformat()),
            "status": "確保済",
            "source": "🧭 ダッシュボード3秒ナビから登録",
        })

    def _h_due(item: ConciergeApplyItem) -> None:
        f = item.fields
        data["deadlines"].append({
            "id": f"DUE-{len(data['deadlines'])+1:03d}",
            "customer": str(f.get("customer") or ctx.get("customer_name") or ""),
            "due_date": str(f.get("due_date") or ""),
            "note": str(f.get("note") or "3秒ナビ登録"),
            "source": "🧭 ダッシュボード3秒ナビから登録",
        })

    def _h_tip(item: ConciergeApplyItem) -> None:
        data["tips"].append({
            "id": f"TIP-{len(data['tips'])+1:03d}",
            "text": str(item.fields.get("tip_text") or ""),
            "source": "🧭 ダッシュボード3秒ナビから登録",
        })

    def _h_noop(_item: ConciergeApplyItem) -> None:
        pass

    rep = apply_concierge_bundle_safe(
        bundle,
        {
            "reserve_stock": _h_rsv,
            "add_deadline": _h_due,
            "add_tip": _h_tip,
            "check_evidence": _h_noop,
            "log_lost": _h_noop,
        },
    )
    render_concierge_apply_feedback(rep, screen_key, ctx)


# =========================================================================
# 3. Before（旧AIチャット）の再現ビュー（変化を1目で体感するため）
# =========================================================================
def _render_legacy_chat_view() -> None:
    data = st.session_state["dbc_data"]
    sales_df: pd.DataFrame = data["sales_df"]
    st.warning("🕰️ **Before：これまでの既存ダッシュボードのチャットイメージ**（1画面に18個のボタン・1問1答・他アプリ連動や雑メモ仕分けなし・相談は定型テンプレ止まり）")

    # 既存チャット風の18個ボタン群（圧迫感・迷子感をそのまま再現）
    legacy_btns = [
        "📊 売上集計", "🏢 得意先別売上", "📦 品番別売上", "💰 社別特値照会", "📉 低粗利監査", "📅 朝ブリーフィング",
        "🔍 在庫照会", "📌 確保在庫一覧", "⚠️ 欠品リスク復旧", "🔄 リピート途絶", "🚀 急上昇/急落", "🆕 新商品推移",
        "📄 企画書検索", "🧺 併売バスケット", "⚖️ 単価ばらつき", "🌸 季節先読み", "🧑‍💼 担当者サマリー", "❓ 使い方ガイド",
    ]
    st.caption("👇 既存チャット：機能が多すぎて「どれを押せばいいか分からない」「1回返答して終わり」になりがち")
    bcols = st.columns(6)
    picked_q = ""
    for i, lbl in enumerate(legacy_btns):
        if bcols[i % 6].button(lbl, key=f"leg_btn_{i}", use_container_width=True):
            picked_q = lbl

    with st.form("legacy_chat_form", clear_on_submit=True):
        c1, c2 = st.columns([5, 1])
        user_q = c1.text_input("質問を入力してください（例：関西生協の売上、ABO-3410 在庫、50回トイレの相談）", label_visibility="collapsed", placeholder="質問を入力（旧チャット：1問1答・定型返答）")
        if c2.form_submit_button("送信", use_container_width=True) and user_q.strip():
            picked_q = user_q.strip()

    if picked_q:
        if "売上" in picked_q or "関西生協" in picked_q:
            ans = f"【旧チャット確定集計】関西生協の直近売上は ¥7,920,000（粗利 ¥2,428,000）です。（※ここで会話終了。次の一手や確保予約・メール作成への連動なし）"
        elif "在庫" in picked_q or "ABO-3410" in picked_q:
            ans = "【旧チャット在庫照会】ABO-3410 の在庫は380個です。（※確保中内訳の編集・カレンダー予約・代替案内メールは別画面へ移動が必要）"
        else:
            ans = f"【旧チャット定型アドバイス】『{picked_q}』について：まずは主力商品の提案と在庫確認を行い、粗利率改善を検討してください。（※定型文止まり・雑メモ自動仕分けやOEM試算は未対応）"
        data["legacy_history"].append((picked_q, ans))

    for q_txt, a_txt in reversed(data["legacy_history"][-4:]):
        with st.container(border=True):
            st.markdown(f"**👤 あなた**：{q_txt}")
            st.markdown(f"**🤖 旧AIチャット**：{a_txt}")


# =========================================================================
# 4. メインアプリ（既存ダッシュボード風サイドバー＋Before/After比較）
# =========================================================================
def main() -> None:
    st.set_page_config(page_title="既存ダッシュボード × チャット進化 比較テスト", page_icon="🧭", layout="wide")
    _init_state()
    data = st.session_state["dbc_data"]

    st.markdown(
        """
        <style>
          .stApp { background-color: #f8fafc; }
          .block-container { max-width: 100% !important; padding-top: 2.0rem !important; padding-left: 1.4rem !important; padding-right: 1.4rem !important; }
          .dash-hero { background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 100%); color: #fff; padding: 14px 20px; border-radius: 12px; margin-bottom: 10px; }
          .diff-pill { display:inline-block; background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.35); border-radius: 999px; padding: 2px 10px; font-size: 11.5px; font-weight: 700; margin-right: 6px; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # 左サイドバー（既存ダッシュボード風の画面メニュー＋Before/After切替）
    with st.sidebar:
        st.markdown("### 📊 旭電機化成 売上ダッシュボード")
        st.caption("🧪 チャット進化 検証用ダミー環境（本番app.py無改変）")
        st.divider()

        mode = st.radio(
            "🔄 チャットのBefore / After切替",
            ["after", "before"],
            index=0 if st.session_state["dbc_mode"] == "after" else 1,
            format_func=lambda x: "🆕 After：新 3秒ナビ＆AI相談（横断・0円）" if x == "after" else "🕰️ Before：旧 AIチャット（18ボタン・1問1答）",
            key="dbc_mode_radio",
        )
        st.session_state["dbc_mode"] = mode
        st.divider()

        page = st.radio(
            "📂 ダッシュボード画面",
            ["home", "sales", "order", "logs"],
            index=["home", "sales", "order", "logs"].index(st.session_state["dbc_page"]),
            format_func=lambda x: {
                "home": "🏠 総合玄関（AIチャット比較）",
                "sales": "📊 売上＆得意先分析（文脈連動）",
                "order": "📦 発注検討表（欠品・滞留連動）",
                "logs": f"📋 反映結果モニター（確保{len(data['reservations'])} / 締切{len(data['deadlines'])} / ワザ{len(data['tips'])}）",
            }[x],
            key="dbc_page_radio",
        )
        st.session_state["dbc_page"] = page

        st.divider()
        st.markdown("##### 🧪 試してほしい1行入力例")
        st.code("来週金曜に関西生協へABO-3410を2ケース確保しといて、抗菌試験書いるかも", language="text")
        st.code("丸くて光るやつ2ケース、△△ホームセンターへ確保", language="text")
        st.caption("💡 得意先を『□□オフィス備蓄サービス』にすると NDA物理ロック（無料Gemini非表示）も体感できます。")

    # ヘッダーバナー
    mode_badge = "🆕 After：新『🧭 3秒ナビ＆AI相談』ON（全アプリ頭脳を横断呼び出し）" if mode == "after" else "🕰️ Before：旧AIチャット表示中（右上のラジオでAfterへ戻せます）"
    st.markdown(
        f"""
        <div class="dash-hero">
          <div style="margin-bottom:4px;">
            <span class="diff-pill">100%ダミーデータ</span>
            <span class="diff-pill">月額0円・API課金ゼロ</span>
            <span class="diff-pill">{mode_badge}</span>
          </div>
          <div style="font-size:20px;font-weight:900;">📊 既存ダッシュボード × チャット進化 体感テスト環境</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # =====================================================================
    # 画面①：🏠 総合玄関（旧チャット vs 新コンシェルジュの一番分かりやすい比較）
    # =====================================================================
    if page == "home":
        ctx, chips, tools = build_dashboard_concierge_bundle("dashboard_home", st.session_state["dbc_selected_cust"], st.session_state["dbc_selected_sku"])
        _handle_dashboard_applies("dashboard_home", ctx)

        # 上段KPI（既存ダッシュボードの朝イチ雰囲気）
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("今月売上（ダミー）", "¥5,490,000", "+8.4% 前月比")
        k2.metric("🔴 欠品残14日以内", "1品番 (ABO-3410)", "残9日・確保480個")
        k3.metric("🟠 ゾンビ特値アラート", "1件 (関西生協)", "粗利16.0% (-6.2pt)")
        k4.metric("📦 滞留レスキュー候補", "1,880個 (ALA-4308)", "142日滞留・現金化¥116万")

        st.divider()
        if mode == "before":
            _render_legacy_chat_view()
        else:
            st.success("🆕 **After：新『🧭 3秒ナビ＆AI相談』** — 18個のボタンを4大カードへ集約。どのボタンから入っても **電話口3秒即答／OEMパズル／利益防衛／無料Gemini安全往復** を2〜3往復で横断操作できます！")
            with st.expander("ℹ️ 裏で動いている既存18本＋別アプリ連携エンジン一覧（ふだんは隠してスッキリ）", expanded=False):
                st.caption("既存18本（売上・得意先・特値・低粗利・リピート途絶・併売・季節先読み等）＋ 新連携3本（☎️ 3秒即答＆確保カレンダー ／ 🧩 OEMパズル3案計算 ／ ✨ 無料Gemini安全往復）")
            render_concierge_home(
                "dashboard_home",
                ctx,
                tool_registry=tools,
                chips=chips,
                header_label="🔥 今日の画面状況に合わせた「押すだけ1タップ」チップ（最大3個・動的差し替え）",
            )

    # =====================================================================
    # 画面②：📊 売上＆得意先分析（開いている得意先にチャットが自動連動！）
    # =====================================================================
    elif page == "sales":
        custs = list(data["customers"].keys())
        sel_c = st.selectbox("🏢 分析する得意先を選択（選んだ瞬間にコンシェルジュの文脈＆警告が切り替わります）", custs, index=custs.index(st.session_state["dbc_selected_cust"]))
        st.session_state["dbc_selected_cust"] = sel_c
        cprof = data["customers"][sel_c]

        ctx, chips, tools = build_dashboard_concierge_bundle("dashboard_sales", sel_c, st.session_state["dbc_selected_sku"])
        _handle_dashboard_applies("dashboard_sales", ctx)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("得意先 / ランク", f"{sel_c}", f"ランク {cprof['rank']} ／ 担当:{cprof['staff']}")
        m2.metric("累計売上（ダミー）", f"¥{cprof['ytd_sales']:,}", f"{cprof['yoy_pct']:+.1f}% 前年比")
        m3.metric("ゾンビ特値", "⚠️ 1件あり" if cprof.get("zombie") else "✅ 正常", cprof["zombie"]["sku"] if cprof.get("zombie") else "粗利基準内")
        m4.metric("NDA厳格フラグ", "🔒 ON（外部AIロック）" if cprof.get("nda_strict") else "🟢 通常（仮名マスク可）")

        if mode == "after":
            render_concierge_bar(
                "dashboard_sales", ctx, chips, tool_registry=tools,
                header_label=f"🧭 {sel_c} に連動中（ゾンビ特値・離脱・過去見送りを自動裏読み）",
            )
        else:
            st.info("🕰️ Before（旧チャット）では、売上画面を見ながらチャットへ文脈を引き継げませんでした（AIチャットタブへ移動して社名を手打ちする必要あり）。")

        st.markdown(f"#### 📊 {sel_c} の売上明細（ダミー）")
        sub_df = data["sales_df"][data["sales_df"]["得意先"] == sel_c]
        st.dataframe(sub_df, hide_index=True, use_container_width=True)

    # =====================================================================
    # 画面③：📦 発注検討表（欠品・滞留を見ながら別アプリ頭脳を即呼び出し！）
    # =====================================================================
    elif page == "order":
        inv_df = pd.DataFrame(data["inventory"])
        sku_opts = [x["sku"] for x in data["inventory"]]
        sel_s = st.selectbox("📦 確認する品番を選択（選んだ品番の在庫・代替・欠品お詫びメールがチャットへ自動連動）", sku_opts, index=sku_opts.index(st.session_state["dbc_selected_sku"]), format_func=lambda sk: f"{sk}｜{next(x['name'] for x in data['inventory'] if x['sku']==sk)}")
        st.session_state["dbc_selected_sku"] = sel_s

        ctx, chips, tools = build_dashboard_concierge_bundle("dashboard_order", st.session_state["dbc_selected_cust"], sel_s)
        _handle_dashboard_applies("dashboard_order", ctx)

        if mode == "after":
            render_concierge_bar(
                "dashboard_order", ctx, chips, tool_registry=tools,
                header_label=f"🧭 発注検討表 × {sel_s} に連動中（3秒即答＆OEMパズル＆メール作成を1タップ呼出）",
            )
        else:
            st.info("🕰️ Before（旧チャット）では、発注検討表から直接 確保予約・代替案内メール・OEM試算へ飛べませんでした。")

        st.markdown("#### 📦 発注検討表（大阪/関東フリー在庫・予測残日数・滞留日数）")
        disp_df = inv_df[["sku", "name", "free_osaka", "free_kanto", "reserved", "days_left", "idle_days", "next_inbound", "alt_sku"]].rename(columns={
            "sku": "品番", "name": "商品名", "free_osaka": "大阪フリー", "free_kanto": "関東フリー",
            "reserved": "確保中", "days_left": "予測残日", "idle_days": "滞留日", "next_inbound": "次回入庫", "alt_sku": "代替品番",
        })
        st.dataframe(disp_df, hide_index=True, use_container_width=True)

    # =====================================================================
    # 画面④：📋 反映結果モニター（チャットから他アプリ領域へ書き込まれた実績）
    # =====================================================================
    else:
        st.markdown("### 📋 ダッシュボードの『🧭 3秒ナビ』から別アプリ領域へ反映されたデータ一覧")
        st.caption("総合玄関・売上画面・発注検討表のチャットから登録した『確保予約』『提出締切』『3秒ワザ』がここにリアルタイム反映されます。")
        c1, c2 = st.columns(2)
        with c1:
            st.markdown(f"#### 📦 確保予約・発送カレンダー側（{len(data['reservations'])}件）")
            st.dataframe(pd.DataFrame(data["reservations"]), hide_index=True, use_container_width=True)
        with c2:
            st.markdown(f"#### ⭐ OEM締切 ＆ 💡 3秒ワザ側（締切{len(data['deadlines'])}件 ／ ワザ{len(data['tips'])}件）")
            st.dataframe(pd.DataFrame(data["deadlines"]), hide_index=True, use_container_width=True)
            st.dataframe(pd.DataFrame(data["tips"]), hide_index=True, use_container_width=True)


if __name__ == "__main__":
    main()
