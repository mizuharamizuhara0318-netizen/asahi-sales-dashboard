# -*- coding: utf-8 -*-
"""
既存ダッシュボード（案B：調べる専用）× OEM・企画スタジオ（案A：相談チャット）
PCフルワイド 2ペインSaaS UI版（100%ダミーデータ・月額0円・本番app.py無改変）
==========================================================================
PCモニターでスクロール最小限・ひと目で全体が見える2ペイン設計：
  - タブ①（既存ダッシュボード用＝案B：調べる専用）
      左28%：1行まとめて検索 ＋ 打たずに「選ぶだけ」パネル（得意先／品番／企画書）
      右72%：横長4区画KPIストリップ ＋ 登録単価＆売上／在庫＆確保内訳をワイドに一望
  - タブ②（OEM・企画スタジオ用＝案A：相談＆メール作成チャット）
      左30%：相談先の前提（得意先・担当・NDAロック）＋ ワンクリック質問ボタン
      右70%：スクロール枠付きワイド会話エリア ＋ 常時表示の下部入力バー

起動コマンド:
    python -m streamlit run tests/dashboard_chat_upgrade_proto.py --server.port 8512
"""
from __future__ import annotations

import html
import json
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
import streamlit.components.v1 as components

from core.ai_concierge import (
    build_gemini_bridge_seed,
    fuzzy_search_catalog,
    parse_gemini_response,
)

# =========================================================================
# 1. 100% ダミーデータ（売上・登録単価・在庫/確保・過去企画書）
# =========================================================================
def _build_dummy_db() -> dict[str, Any]:
    today = date.today()
    sales_df = pd.DataFrame([
        {"年月": "2026-10", "得意先": "関西生協", "担当": "水原", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "数量": 2200, "単価": 1290, "売上": 2838000, "粗利率%": 38.8},
        {"年月": "2026-11", "得意先": "関西生協", "担当": "水原", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "数量": 2400, "単価": 1290, "売上": 3096000, "粗利率%": 38.8},
        {"年月": "2026-12", "得意先": "関西生協", "担当": "水原", "品番": "ADL-006", "商品名": "手回し・ソーラー充電式ライト", "数量": 1400, "単価": 1520, "売上": 2128000, "粗利率%": 31.2},
        {"年月": "2026-10", "得意先": "〇〇自治体 危機管理課", "担当": "水原", "品番": "ABO-3430", "商品名": "緊急トイレ30回分", "数量": 1600, "単価": 2560, "売上": 4096000, "粗利率%": 40.6},
        {"年月": "2026-12", "得意先": "〇〇自治体 危機管理課", "担当": "水原", "品番": "KBO-3530", "商品名": "スツールにもなる防災缶", "数量": 500, "単価": 3760, "売上": 1880000, "粗利率%": 40.2},
        {"年月": "2026-10", "得意先": "△△ホームセンター", "担当": "高橋", "品番": "ATP-20", "商品名": "地震ポンライトⅡ", "数量": 1200, "単価": 1210, "売上": 1452000, "粗利率%": 38.8},
        {"年月": "2026-11", "得意先": "△△ホームセンター", "担当": "高橋", "品番": "ABO-094", "商品名": "静音アルミブランケット", "数量": 2000, "単価": 460, "売上": 920000, "粗利率%": 41.3},
        {"年月": "2026-12", "得意先": "□□オフィス備蓄サービス", "担当": "佐藤", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "数量": 1200, "単価": 1350, "売上": 1620000, "粗利率%": 41.5},
    ])

    unit_prices_df = pd.DataFrame([
        {"得意先": "関西生協", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "登録単価": 1290, "参考上代": 2200, "備考": "生協定番（24入）"},
        {"得意先": "関西生協", "品番": "ADL-006", "商品名": "手回し・ソーラー充電式ライト", "登録単価": 1520, "参考上代": 2980, "備考": "春・秋チラシ採用"},
        {"得意先": "関西生協", "品番": "ABO-3430", "商品名": "緊急トイレ30回分", "登録単価": 2480, "参考上代": 4500, "備考": "共同購入定番"},
        {"得意先": "〇〇自治体 危機管理課", "品番": "ABO-3430", "商品名": "緊急トイレ30回分", "登録単価": 2560, "参考上代": 4500, "備考": "黒塗り試験書提出済"},
        {"得意先": "〇〇自治体 危機管理課", "品番": "KBO-3530", "商品名": "スツールにもなる防災缶", "登録単価": 3760, "参考上代": 6500, "備考": "備蓄倉庫納入"},
        {"得意先": "△△ホームセンター", "品番": "ATP-20", "商品名": "地震ポンライトⅡ", "登録単価": 1210, "参考上代": 2200, "備考": "定番エンド棚"},
        {"得意先": "△△ホームセンター", "品番": "ABO-094", "商品名": "静音アルミブランケット", "登録単価": 460, "参考上代": 880, "備考": "100入ケース"},
        {"得意先": "□□オフィス備蓄サービス", "品番": "ABO-3410", "商品名": "緊急トイレ10回分", "登録単価": 1350, "参考上代": 2200, "備考": "法人セット組込"},
    ])

    inventory = [
        {
            "sku": "ABO-3410", "name": "緊急トイレ10回分（W抗菌消臭）", "cat": "トイレ",
            "free_osaka": 1240, "free_kanto": 620, "case_qty": 24, "lt_days": 2,
            "next_inbound": (today + timedelta(days=14)).isoformat(), "inbound_qty": 3000,
            "alt_sku": "ABO-3430", "alt_note": "緊急トイレ30回分（在庫1,350個・同W抗菌）",
            "evidences": "抗菌試験書（提出可）／ 消臭試験書（提出可）",
            "short_feature": "10年保存・W抗菌消臭・省スペース",
            "holds": [
                {"得意先": "〇〇自治体 危機管理課", "担当": "水原", "確保数": 480, "発送予定日": (today + timedelta(days=2)).isoformat(), "状態": "ピッキング中"},
                {"得意先": "□□オフィス備蓄サービス", "担当": "佐藤", "確保数": 240, "発送予定日": (today + timedelta(days=6)).isoformat(), "状態": "確保済"},
            ],
        },
        {
            "sku": "ABO-3430", "name": "緊急トイレ30回分（W抗菌消臭）", "cat": "トイレ",
            "free_osaka": 950, "free_kanto": 400, "case_qty": 12, "lt_days": 2,
            "next_inbound": (today + timedelta(days=22)).isoformat(), "inbound_qty": 2000,
            "alt_sku": "ABO-3410", "alt_note": "緊急トイレ10回分（在庫1,860個）",
            "evidences": "抗菌試験書（提出可）／ 消臭試験書（提出可）",
            "short_feature": "家族・法人定番30回・10年保存",
            "holds": [
                {"得意先": "関西生協", "担当": "水原", "確保数": 120, "発送予定日": (today + timedelta(days=4)).isoformat(), "状態": "確保済"},
            ],
        },
        {
            "sku": "ADL-006", "name": "手回し・ソーラー充電式ライト", "cat": "ライト",
            "free_osaka": 540, "free_kanto": 310, "case_qty": 20, "lt_days": 2,
            "next_inbound": (today + timedelta(days=18)).isoformat(), "inbound_qty": 1500,
            "alt_sku": "ATP-20", "alt_note": "地震ポンライトⅡ（在庫980個）",
            "evidences": "製品仕様書（提出可）",
            "short_feature": "電池不要・手回し＋ソーラー・USBスマホ充電",
            "holds": [
                {"得意先": "関西生協", "担当": "水原", "確保数": 200, "発送予定日": (today + timedelta(days=3)).isoformat(), "状態": "確保済"},
            ],
        },
        {
            "sku": "ATP-20", "name": "地震ポンライトⅡ（丸型・自動点灯）", "cat": "ライト",
            "free_osaka": 680, "free_kanto": 300, "case_qty": 30, "lt_days": 2,
            "next_inbound": (today + timedelta(days=25)).isoformat(), "inbound_qty": 2400,
            "alt_sku": "ADL-006", "alt_note": "手回しソーラーライト（在庫850個）",
            "evidences": "製品仕様書（提出可）",
            "short_feature": "丸くて光る・震度4相当で自動点灯",
            "holds": [],
        },
        {
            "sku": "KBO-3530", "name": "あると安心！スツールにもなる防災缶", "cat": "収納",
            "free_osaka": 620, "free_kanto": 200, "case_qty": 4, "lt_days": 3,
            "next_inbound": "在庫潤沢（予定なし）", "inbound_qty": 0,
            "alt_sku": "ABO-3504", "alt_note": "防水防災リュック",
            "evidences": "耐荷重試験仕様書（提出可）",
            "short_feature": "普段はイス・非常時は防災備蓄庫",
            "holds": [
                {"得意先": "△△ホームセンター", "担当": "高橋", "確保数": 120, "発送予定日": (today + timedelta(days=5)).isoformat(), "状態": "確保済"},
            ],
        },
        {
            "sku": "ABO-094", "name": "静音アルミブランケット", "cat": "防寒",
            "free_osaka": 2100, "free_kanto": 1100, "case_qty": 100, "lt_days": 1,
            "next_inbound": (today + timedelta(days=19)).isoformat(), "inbound_qty": 5000,
            "alt_sku": "ABO-097", "alt_note": "静音アルミポンチョ",
            "evidences": "製品仕様書（提出可）",
            "short_feature": "カサカサ音が少ない静音タイプ・避難所向け",
            "holds": [],
        },
    ]

    proposals = [
        {"企画ID": "PR-2501", "年月": "2026-09", "部署": "1課", "起案者": "佐藤", "タイトル": "ペット同伴避難コンパクト防災7点セット", "カテゴリ": "防災セット", "想定販路": "生協・法人", "参考上代": "¥4,980", "特長": "防水A4ポーチ／給水ボウル／消臭袋入り"},
        {"企画ID": "PR-2504", "年月": "2026-10", "部署": "1課", "起案者": "水原", "タイトル": "車載・立ち往生対策コンパクト防災5点セット", "カテゴリ": "車載・トイレ", "想定販路": "量販・法人", "参考上代": "¥3,480", "特長": "緊急トイレ10回＋静音ポンチョ＋脱出ハンマー"},
        {"企画ID": "PR-2508", "年月": "2026-11", "部署": "2課", "起案者": "水原", "タイトル": "オリジナル防災トイレ50回分（白無地箱＋専用帯）", "カテゴリ": "トイレ", "想定販路": "自治体・生協", "参考上代": "¥2,980", "特長": "1,000個〜版代1万円・最短14日出荷・10年保存"},
        {"企画ID": "PR-2512", "年月": "2026-12", "部署": "2課", "起案者": "高橋", "タイトル": "玄関に置ける停電安心ライト＆スツール防災缶", "カテゴリ": "ライト・収納", "想定販路": "生協・HC", "参考上代": "¥6,980", "特長": "普段は腰掛けスツール＋自動点灯ライト内蔵"},
    ]

    return {
        "sales_df": sales_df,
        "unit_prices_df": unit_prices_df,
        "inventory": inventory,
        "proposals": proposals,
    }


def _init_state() -> None:
    if "simple_db_init" not in st.session_state:
        st.session_state["simple_db"] = _build_dummy_db()
        st.session_state["plan_a_messages"] = []
        st.session_state["plan_a_nda"] = False
        st.session_state["plan_a_customer"] = "関西生協"
        st.session_state["plan_a_staff"] = "水原"
        st.session_state["active_ws"] = "plan_b"  # "plan_b" | "plan_a"
        st.session_state["simple_db_init"] = True
    st.session_state.setdefault("active_ws", "plan_b")


def _norm(s: str) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).strip().lower()


def _kpi_strip_html(cells: list[tuple[str, str, str]]) -> str:
    inner = "".join(
        f"<div class='kpi-cell'>"
        f"<div class='kpi-lbl'>{html.escape(k)}</div>"
        f"<div class='kpi-val'>{html.escape(v)}</div>"
        f"<div class='kpi-sub'>{html.escape(sub)}</div>"
        f"</div>"
        for k, v, sub in cells
    )
    return f"<div class='kpi-strip' style='grid-template-columns:repeat({len(cells)},minmax(0,1fr));'>{inner}</div>"


def _render_copy_btn(text: str, label: str, key_id: str) -> None:
    js_txt = json.dumps(text, ensure_ascii=False)
    safe_lbl = html.escape(label)
    safe_id = html.escape(key_id)
    components.html(
        f"""
        <div style="margin:0;padding:0;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;">
          <button id="{safe_id}" style="
            width:100%;height:38px;border:none;border-radius:8px;cursor:pointer;
            background:#0f766e;color:#fff;font-weight:700;font-size:13.5px;
          ">{safe_lbl}</button>
        </div>
        <script>
        (function(){{
          const b = document.getElementById("{safe_id}");
          const t = {js_txt};
          b.onclick = async () => {{
            try {{ await navigator.clipboard.writeText(t); }}
            catch(e) {{
              const ta = document.createElement("textarea");
              ta.value = t; document.body.appendChild(ta); ta.select();
              document.execCommand("copy"); document.body.removeChild(ta);
            }}
            b.textContent = "✅ コピーしました！右のGeminiへ貼り付けてください";
            b.style.background = "#15803d";
            setTimeout(() => {{ b.textContent = "{safe_lbl}"; b.style.background = "#0f766e"; }}, 2500);
          }};
        }})();
        </script>
        """,
        height=46,
    )


# =========================================================================
# 2. ワークスペース①：案B（既存ダッシュボード用・調べる専用 / PC左右2ペイン）
# =========================================================================
def _render_inventory_wide_panel(item: dict[str, Any]) -> None:
    tot_free = int(item["free_osaka"]) + int(item["free_kanto"])
    holds = item.get("holds", [])
    tot_hold = sum(int(h["確保数"]) for h in holds)

    st.markdown(f"#### 📦 `{item['sku']}` {item['name']}  `{item['cat']}`")
    st.markdown(
        _kpi_strip_html([
            ("即納フリー在庫（計）", f"{tot_free:,}個", f"大阪 {item['free_osaka']:,} ／ 関東 {item['free_kanto']:,}"),
            ("現在確保中（取置）", f"{tot_hold:,}個", f"{len(holds)}件 発送予定あり" if holds else "取り置きなし"),
            ("1ケース入数 ／ 出荷目安", f"{item['case_qty']}個入", f"出荷目安 {item['lt_days']}営業日"),
            ("次回入庫予定", str(item["next_inbound"]), f"+{item['inbound_qty']:,}個" if item["inbound_qty"] else "在庫潤沢"),
        ]),
        unsafe_allow_html=True,
    )

    c_left, c_right = st.columns([1.05, 1.35], gap="medium")
    with c_left:
        with st.container(border=True):
            st.markdown("<div class='pane-title'>📄 商品ポイント・代替品・試験書</div>", unsafe_allow_html=True)
            st.markdown(f"- **特長**：{item['short_feature']}")
            st.markdown(f"- **🔄 代替品**：`{item['alt_sku']}` {item['alt_note']}")
            st.markdown(f"- **🏅 試験書・仕様書**：{item['evidences']}")
    with c_right:
        with st.container(border=True):
            st.markdown(f"<div class='pane-title'>📌 現在の確保内訳（{len(holds)}件）</div>", unsafe_allow_html=True)
            if holds:
                st.dataframe(pd.DataFrame(holds), hide_index=True, use_container_width=True)
            else:
                st.caption("現在、取り置き（確保）中の案件はありません。フリー在庫から即出荷可能です。")


def _render_plan_b_pc_workspace() -> None:
    db = st.session_state["simple_db"]
    sales_df: pd.DataFrame = db["sales_df"]
    prices_df: pd.DataFrame = db["unit_prices_df"]
    inv_list: list[dict[str, Any]] = db["inventory"]
    prop_list: list[dict[str, Any]] = db["proposals"]

    # PCワイド 左右2ペイン（左28%：検索＆選ぶだけ ／ 右72%：結果を一望）
    col_l, col_r = st.columns([2.8, 7.2], gap="medium", vertical_alignment="top")

    with col_l:
        # 1) 1行まとめて検索（慣れた人向け）
        with st.container(border=True):
            st.markdown("<div class='pane-title'>🔎 キーワードでまとめて調べる</div>", unsafe_allow_html=True)
            q_raw = st.text_input(
                "検索キーワード",
                placeholder="例：関西生協 ／ ABO-3410 ／ 丸くて光る",
                label_visibility="collapsed",
                key="plan_b_query",
            )
            qb1, qb2 = st.columns([1.6, 1.0])
            qb1.button("🔍 調べる", type="primary", use_container_width=True, key="plan_b_go")
            qb2.button(
                "クリア",
                use_container_width=True,
                key="plan_b_clr",
                on_click=lambda: st.session_state.__setitem__("plan_b_query", ""),
            )
            st.caption("💡 入力すると右側へ「在庫・単価・売上・企画書」をまとめて表示します。")

        # 2) 打たずに「選ぶだけ」パネル（IT苦手な社員向け）
        with st.container(border=True):
            st.markdown("<div class='pane-title'>👇 打たずに「選ぶだけ」で調べる</div>", unsafe_allow_html=True)
            lookup_kind = st.radio(
                "何を調べますか？",
                ["sales", "stock", "proposals"],
                format_func=lambda x: {
                    "sales": "📊 得意先の売上・登録単価",
                    "stock": "📦 品番の在庫・入庫・確保",
                    "proposals": "📄 過去の企画書",
                }[x],
                key="plan_b_kind",
            )
            st.divider()
            sel_c = None
            sel_sku = None
            sel_cat = "すべて"
            if lookup_kind == "sales":
                custs = sorted(sales_df["得意先"].unique().tolist())
                sel_c = st.selectbox("得意先を選択", custs, key="plan_b_sel_cust")
            elif lookup_kind == "stock":
                sel_sku = st.selectbox(
                    "商品（品番）を選択",
                    [x["sku"] for x in inv_list],
                    format_func=lambda sk: f"{sk}｜{next(x['name'] for x in inv_list if x['sku']==sk)}",
                    key="plan_b_sel_sku",
                )
            else:
                cats = ["すべて"] + sorted(list({p["カテゴリ"] for p in prop_list}))
                sel_cat = st.selectbox("カテゴリで絞り込む", cats, key="plan_b_sel_pcat")

    with col_r:
        q = _norm(q_raw)
        if q:
            # --- 1行まとめて検索の結果ボード（ワイド表示） ---
            sales_hit = sales_df[
                sales_df.apply(lambda r: q in _norm(f"{r['得意先']} {r['品番']} {r['商品名']} {r['担当']}"), axis=1)
            ]
            price_hit = prices_df[
                prices_df.apply(lambda r: q in _norm(f"{r['得意先']} {r['品番']} {r['商品名']}"), axis=1)
            ]
            inv_hits = [it for it, _sc in fuzzy_search_catalog(q_raw, inv_list, max_results=4)]
            prop_hits = [
                p for p in prop_list
                if q in _norm(f"{p['企画ID']} {p['タイトル']} {p['カテゴリ']} {p['想定販路']} {p['特長']} {p['起案者']}")
            ]

            if sales_hit.empty and price_hit.empty and not inv_hits and not prop_hits:
                st.warning(f"「{q_raw}」に一致するデータが見つかりませんでした。左の『選ぶだけ』メニューからも探せます。")
                return

            st.markdown(
                _kpi_strip_html([
                    (f"検索ワード『{q_raw}』", f"計 {len(inv_hits)+len(sales_hit)+len(price_hit)+len(prop_hits)} 件ヒット", "社内データ横断結果"),
                    ("📦 在庫・確保", f"{len(inv_hits)} 品番", "大阪/関東フリー＋取置"),
                    ("💴 登録単価 ／ 売上", f"{len(price_hit)}件 ／ {len(sales_hit)}件", f"売上計 ¥{int(sales_hit['売上'].sum()):,}" if not sales_hit.empty else "該当なし"),
                    ("📄 過去の企画書", f"{len(prop_hits)} 件", "生協・法人・量販"),
                ]),
                unsafe_allow_html=True,
            )

            for it in inv_hits:
                _render_inventory_wide_panel(it)

            if not price_hit.empty or not sales_hit.empty:
                t_l, t_r = st.columns(2, gap="medium")
                with t_l:
                    with st.container(border=True):
                        st.markdown(f"<div class='pane-title'>💴 登録単価（{len(price_hit)}件）</div>", unsafe_allow_html=True)
                        if not price_hit.empty:
                            st.dataframe(price_hit, hide_index=True, use_container_width=True)
                        else:
                            st.caption("該当する登録単価はありません。")
                with t_r:
                    with st.container(border=True):
                        st.markdown(f"<div class='pane-title'>📊 売上明細（{len(sales_hit)}件）</div>", unsafe_allow_html=True)
                        if not sales_hit.empty:
                            st.dataframe(sales_hit[["年月", "得意先", "品番", "数量", "単価", "売上"]], hide_index=True, use_container_width=True)
                        else:
                            st.caption("該当する売上明細はありません。")

            if prop_hits:
                with st.container(border=True):
                    st.markdown(f"<div class='pane-title'>📄 関連する過去の企画書（{len(prop_hits)}件）</div>", unsafe_allow_html=True)
                    st.dataframe(pd.DataFrame(prop_hits), hide_index=True, use_container_width=True)
            return

        # --- 打たずに「選ぶだけ」の結果ボード（ワイド表示） ---
        if lookup_kind == "sales" and sel_c:
            c_sales = sales_df[sales_df["得意先"] == sel_c]
            c_prices = prices_df[prices_df["得意先"] == sel_c]
            st.markdown(f"#### 📊 {sel_c} — 売上実績 ＆ 登録単価")
            st.markdown(
                _kpi_strip_html([
                    ("直近3ヶ月 売上合計", f"¥{int(c_sales['売上'].sum()):,}", f"担当：{c_sales['担当'].iloc[0]}"),
                    ("出荷数量 合計", f"{int(c_sales['数量'].sum()):,}個", f"明細 {len(c_sales)}件"),
                    ("平均粗利率", f"{c_sales['粗利率%'].mean():.1f}%", "直近3ヶ月平均"),
                    ("登録単価 品番数", f"{len(c_prices)} 品番", "現行マスタ登録済"),
                ]),
                unsafe_allow_html=True,
            )
            r_l, r_r = st.columns(2, gap="medium")
            with r_l:
                with st.container(border=True):
                    st.markdown(f"<div class='pane-title'>💴 {sel_c} の登録単価一覧</div>", unsafe_allow_html=True)
                    st.dataframe(c_prices[["品番", "商品名", "登録単価", "参考上代", "備考"]], hide_index=True, use_container_width=True, height=280)
            with r_r:
                with st.container(border=True):
                    st.markdown(f"<div class='pane-title'>📊 {sel_c} の直近売上明細</div>", unsafe_allow_html=True)
                    st.dataframe(c_sales[["年月", "品番", "商品名", "数量", "単価", "売上"]], hide_index=True, use_container_width=True, height=280)

        elif lookup_kind == "stock" and sel_sku:
            target_item = next(x for x in inv_list if x["sku"] == sel_sku)
            _render_inventory_wide_panel(target_item)
            with st.container(border=True):
                st.markdown("<div class='pane-title'>📋 全品番フリー在庫クイック一覧（比較用）</div>", unsafe_allow_html=True)
                ov_df = pd.DataFrame([
                    {
                        "品番": x["sku"], "商品名": x["name"], "カテゴリ": x["cat"],
                        "大阪フリー": x["free_osaka"], "関東フリー": x["free_kanto"],
                        "確保中": sum(int(h["確保数"]) for h in x.get("holds", [])),
                        "入数": x["case_qty"], "次回入庫": x["next_inbound"],
                    }
                    for x in inv_list
                ])
                st.dataframe(ov_df, hide_index=True, use_container_width=True)

        else:
            show_p = prop_list if sel_cat == "すべて" else [p for p in prop_list if p["カテゴリ"] == sel_cat]
            st.markdown(f"#### 📄 過去の企画書一覧（{sel_cat}：{len(show_p)}件）")
            st.markdown(
                _kpi_strip_html([
                    ("該当企画書", f"{len(show_p)} 件", f"カテゴリ：{sel_cat}"),
                    ("1課 / 2課", f"{sum(1 for p in show_p if p['部署']=='1課')}件 / {sum(1 for p in show_p if p['部署']=='2課')}件", "部署内訳"),
                    ("主な販路", "生協・自治体・法人・量販", "社外提案ベース"),
                    ("データ状態", "原価カット済", "そのまま提案検討可"),
                ]),
                unsafe_allow_html=True,
            )
            with st.container(border=True):
                st.dataframe(pd.DataFrame(show_p), hide_index=True, use_container_width=True, height=340)


# =========================================================================
# 3. ワークスペース②：案A（OEM・企画スタジオ用・PC左右2ペイン相談チャット）
# =========================================================================
def _answer_plan_a_chat(user_text: str, customer: str, staff: str, nda_strict: bool) -> dict[str, Any]:
    q = str(user_text or "").strip()
    ctx = {
        "customer_name": customer,
        "staff": staff,
        "item_category_label": "防災トイレ50回分・オリジナル防災セット",
        "target_sell_price": 1500,
        "target_sets": 1000,
        "issue_tags": ["予算と納期のバランス", "提案力アップ"],
        "channel_hint": "生協・自治体・法人向け",
        "nda_strict": nda_strict,
    }

    if any(k in q for k in ("3案", "1,500", "1500", "1,000", "1000", "トイレ", "見積", "原価", "安く", "予算")):
        tbl = pd.DataFrame([
            {"案": "A：王道バランス（オリジナル箱）", "提案売価": "¥1,600", "1個原価": "¥1,114", "粗利率": "30.4%", "納期目安": "約25日（箱MOQ3,000買切注意）"},
            {"案": "★ B：コスト攻め（白無地箱＋専用帯）", "提案売価": "¥1,480", "1個原価": "¥948", "粗利率": "35.9%", "納期目安": "約14日（おすすめ・予算クリア）"},
            {"案": "C：品質UP（10年抗菌＋消臭袋）", "提案売価": "¥1,950", "1個原価": "¥1,210", "粗利率": "37.9%", "納期目安": "約25日（生協・自治体入札向け）"},
        ])
        return {
            "role": "assistant",
            "text": (
                f"🧩 **防災トイレ50回分 × 1,000個（目標 ¥1,500）の3案** です。\n\n"
                f"特注の化粧箱（A案）はMOQ 3,000個の買切で原価が上がりますが、**B案（白無地箱＋オリジナル帯）** に切り替えると **売価¥1,480・粗利率35.9%・最短14日出荷** で予算と納期を両方クリアできます。"
            ),
            "table": tbl,
            "nda_blocked": False,
            "bridge_seed": None,
        }

    if any(k in q for k in ("質問", "ツッコミ", "切り返し", "商談", "反論")):
        tbl = pd.DataFrame([
            {"バイヤーからの想定質問": "① もう少し安くならないか？（¥1,500以内）", "おすすめの切り返し": "化粧箱を白無地箱＋オリジナル帯に変えるだけで初期版代を5万円→1万円へ圧縮し、¥1,480でご提案できます。"},
            {"バイヤーからの想定質問": "② 納期は来月に間に合うか？", "おすすめの切り返し": "白無地箱＋帯仕様なら国内在庫部材で組めるため、ご発注から最短14営業日で出荷可能です。"},
            {"バイヤーからの想定質問": "③ 10年保存や抗菌の根拠はあるか？", "おすすめの切り返し": "第三者機関の抗菌・消臭試験成績書（社外提出用・黒塗り済）を本日中にPDFでお送りできます。"},
        ])
        return {
            "role": "assistant",
            "text": f"🛡️ **{customer}** との商談前に想定される質問3つと、そのまま使える切り返し案です。",
            "table": tbl,
            "nda_blocked": False,
            "bridge_seed": None,
        }

    b_mode = "client_email" if any(k in q for k in ("メール", "案内", "お詫び", "フォロー", "返信")) else (
        "copywriting" if any(k in q for k in ("キャッチ", "コピー", "POP", "見出し")) else "ideation"
    )
    nda_blk, seed = build_gemini_bridge_seed(b_mode, ctx, user_extra_note=q)
    if nda_blk:
        return {
            "role": "assistant",
            "text": "🔒 **社外秘（NDA）案件がON** になっているため、外部の無料Geminiへ送る機能は自動でロックしています（社内データ内の試算のみ利用できます）。",
            "table": None,
            "nda_blocked": True,
            "bridge_seed": None,
        }
    return {
        "role": "assistant",
        "text": (
            "✉️ **無料Geminiで自然な文章を作る準備ができました**（社名・担当名・原価は自動で隠しています）。\n"
            "下の **①文章をコピー → ②無料Geminiを開く** で貼り付けるだけで、そのまま使える文章が作れます。"
        ),
        "table": None,
        "nda_blocked": False,
        "bridge_seed": seed,
    }


def _render_plan_a_pc_workspace() -> None:
    # PCワイド 左右2ペイン（左30%：前提＆質問ボタン ／ 右70%：固定高さチャット＋下部入力欄）
    col_l, col_r = st.columns([3.0, 7.0], gap="medium", vertical_alignment="top")
    clicked_prompt = ""

    with col_l:
        with st.container(border=True):
            st.markdown("<div class='pane-title'>⚙️ 相談の前提（社名・担当）</div>", unsafe_allow_html=True)
            st.session_state["plan_a_customer"] = st.selectbox(
                "相談している得意先",
                ["関西生協", "〇〇自治体 危機管理課", "△△ホームセンター", "□□オフィス備蓄サービス"],
                index=["関西生協", "〇〇自治体 危機管理課", "△△ホームセンター", "□□オフィス備蓄サービス"].index(st.session_state["plan_a_customer"]),
                key="pa_cust_sel",
            )
            st.session_state["plan_a_staff"] = st.selectbox("担当営業", ["水原", "佐藤", "高橋"], key="pa_staff_sel")
            st.session_state["plan_a_nda"] = st.checkbox(
                "🔒 社外秘(NDA)案件（外部AIを止める）",
                value=st.session_state["plan_a_nda"],
                key="pa_nda_chk",
            )

        with st.container(border=True):
            st.markdown("<div class='pane-title'>💬 ワンクリックで質問する</div>", unsafe_allow_html=True)
            st.caption("押すだけで右のチャットへ質問が送られます。")
            if st.button("🧩 防災トイレ50回を1,500円で1,000個の3案", use_container_width=True, key="pa_ex1"):
                clicked_prompt = "防災トイレ50回を1,500円で1,000個作りたい。3案出して"
            if st.button("🛡️ 商談前にバイヤーから突っ込まれる質問3つ", use_container_width=True, key="pa_ex2"):
                clicked_prompt = "商談前にバイヤーから突っ込まれそうな質問を3つ教えて"
            if st.button("✉️ 白無地箱＋帯の提案フォローメールを作る", use_container_width=True, key="pa_ex3"):
                clicked_prompt = "白無地箱＋オリジナル帯でのコスト・短納期提案のフォローメールを作って"
            if st.button("💡 生協・法人向けの新企画アイデアを3案", use_container_width=True, key="pa_ex4"):
                clicked_prompt = "生協・法人向けの新企画アイデアを3案出して"
            st.divider()
            if st.button("🧹 会話履歴をクリア", use_container_width=True, key="pa_clear"):
                st.session_state["plan_a_messages"] = []
                st.rerun()

    with col_r:
        # 固定高さスクロール会話枠（PCモニターで入力欄が常に画面内に収まる！）
        chat_box = st.container(height=510, border=True)
        with chat_box:
            msgs = st.session_state["plan_a_messages"]
            if not msgs:
                st.markdown(
                    "<div style='padding:40px 20px;text-align:center;color:#64748b;'>"
                    "<div style='font-size:28px;margin-bottom:8px;'>💬</div>"
                    "<div style='font-size:15px;font-weight:700;color:#0f172a;'>OEM見積・企画・メール作成の相談スペース</div>"
                    "<div style='font-size:13px;margin-top:6px;'>左の「ワンクリック質問」を押すか、下の入力欄から話しかけてください。</div>"
                    "</div>",
                    unsafe_allow_html=True,
                )
            for idx, m in enumerate(msgs):
                with st.chat_message("user" if m["role"] == "user" else "assistant"):
                    st.markdown(m["text"])
                    if m.get("table") is not None:
                        st.dataframe(m["table"], hide_index=True, use_container_width=True)
                    seed = m.get("bridge_seed")
                    if seed is not None:
                        if seed.blocked_reasons:
                            st.error(
                                "🚫 社外秘の言葉が含まれているためコピーを止めました："
                                + "・".join(seed.blocked_reasons)
                                + "（原価や工場名を外してもう一度送ってください）"
                            )
                        else:
                            with st.expander("🔍 Geminiに送る文章を確認する（社名・原価は自動で隠しています）", expanded=False):
                                st.code(seed.masked_prompt, language="text")
                            bc1, bc2 = st.columns(2, vertical_alignment="center")
                            with bc1:
                                _render_copy_btn(seed.masked_prompt, "📋 ① 文章をコピー", f"pa_cp_{idx}")
                            with bc2:
                                st.link_button("✨ ② 無料Geminiを開く", "https://gemini.google.com/app", use_container_width=True)

                            with st.expander("📥 ③ Geminiの返答を貼って社名を自動でもどす（任意）", expanded=False):
                                pasted = st.text_area(
                                    "Geminiの返答を貼り付け",
                                    height=100,
                                    placeholder="Geminiの返答をそのまま貼ってください（{{CLIENT_A}} が自動で得意先名に戻ります）",
                                    key=f"pa_paste_{idx}",
                                    label_visibility="collapsed",
                                )
                                if st.button("社名をもどして表示する", key=f"pa_rest_{idx}", type="primary"):
                                    parsed = parse_gemini_response(pasted, seed.mode, seed.mask_map)
                                    st.session_state[f"pa_parsed_{idx}"] = parsed
                                parsed_res = st.session_state.get(f"pa_parsed_{idx}")
                                if parsed_res and parsed_res.get("items"):
                                    for it in parsed_res["items"]:
                                        if seed.mode == "client_email":
                                            st.code(f"件名: {it.get('subject','')}\n\n{it.get('body','')}", language="text")
                                        else:
                                            st.code(it.get("body") or it.get("copy", ""), language="text")

        # 下部常時表示の入力バー
        with st.form("plan_a_input_form", clear_on_submit=True):
            fi1, fi2 = st.columns([5.6, 1.0], vertical_alignment="bottom")
            typed = fi1.text_input(
                "相談内容",
                placeholder="相談内容を入力してEnter（例：防災トイレ50回を1,500円で1,000個 ／ この提案のフォローメールを作って）",
                label_visibility="collapsed",
                key="pa_typed",
            )
            if fi2.form_submit_button("送信", type="primary", use_container_width=True) and typed.strip():
                clicked_prompt = typed.strip()

    if clicked_prompt:
        st.session_state["plan_a_messages"].append({"role": "user", "text": clicked_prompt})
        reply = _answer_plan_a_chat(
            clicked_prompt,
            customer=st.session_state["plan_a_customer"],
            staff=st.session_state["plan_a_staff"],
            nda_strict=bool(st.session_state["plan_a_nda"]),
        )
        st.session_state["plan_a_messages"].append(reply)
        st.rerun()


# =========================================================================
# 4. メイン（PCフルワイド・スリム1行白ヘッダー）
# =========================================================================
def main() -> None:
    st.set_page_config(page_title="調べる専用（案B）× 相談チャット（案A）PC版", page_icon="🔍", layout="wide")
    _init_state()

    st.markdown(
        """
        <style>
          .stApp { background-color: #f8fafc; }
          header[data-testid="stHeader"] { background: rgba(248, 250, 252, 0.85) !important; height: 2.4rem !important; }
          .block-container, [data-testid="stMainBlockContainer"] {
              max-width: 100% !important;
              width: 100% !important;
              padding-top: 2.8rem !important;
              padding-left: 1.5rem !important;
              padding-right: 1.5rem !important;
              padding-bottom: 1.5rem !important;
          }
          .top-accent { height: 4px; background: #0f766e; border-radius: 999px; margin-bottom: 8px; }
          .pane-title { font-size: 13px; font-weight: 800; color: #0f172a; margin-bottom: 6px; }
          .kpi-strip {
              display: grid;
              background: #ffffff;
              border: 1px solid #e2e8f0;
              border-radius: 10px;
              box-shadow: 0 1px 2px rgba(15,23,42,.04);
              margin: 0 0 12px 0;
              overflow: hidden;
          }
          .kpi-cell { padding: 10px 14px; border-right: 1px solid #e2e8f0; font-variant-numeric: tabular-nums; }
          .kpi-cell:last-child { border-right: none; }
          .kpi-lbl { font-size: 11px; font-weight: 700; color: #64748b; }
          .kpi-val { font-size: 20px; font-weight: 800; color: #0f172a; line-height: 1.25; margin-top: 2px; }
          .kpi-sub { font-size: 11px; color: #64748b; margin-top: 2px; }
          @media (max-width: 900px) {
              .kpi-strip { grid-template-columns: repeat(2, minmax(0, 1fr)) !important; }
              .kpi-cell { border-bottom: 1px solid #e2e8f0; }
          }
          @media (max-width: 640px) {
              .block-container, [data-testid="stMainBlockContainer"] { padding-left: 0.7rem !important; padding-right: 0.7rem !important; }
              input, select, textarea { font-size: 16px !important; }
          }
        </style>
        <div class="top-accent"></div>
        """,
        unsafe_allow_html=True,
    )

    # スリム1行ヘッダー（左：タイトル＆バッジ ／ 右：案B ⇄ 案A 切替）
    h1, h2 = st.columns([2.6, 3.4], vertical_alignment="center")
    with h1:
        st.markdown(
            "<div style='display:flex;align-items:center;gap:8px;flex-wrap:wrap;'>"
            "<span style='font-size:18px;font-weight:900;color:#0f172a;'>🔍 調べる専用（案B）× 💬 相談チャット（案A）</span>"
            "<span style='background:#f0fdfa;color:#0f766e;border:1px solid #99f6e4;padding:2px 8px;border-radius:999px;font-size:11px;font-weight:700;'>PCワイド版・ダミー</span>"
            "</div>",
            unsafe_allow_html=True,
        )
    with h2:
        ws = st.segmented_control(
            "画面切替",
            ["plan_b", "plan_a"],
            default=st.session_state["active_ws"],
            format_func=lambda v: "🔍 既存ダッシュボード用：調べる専用（案B）" if v == "plan_b" else "💬 OEM・企画用：相談＆メールチャット（案A）",
            label_visibility="collapsed",
            key="ws_seg_pc",
        )
        if ws and ws != st.session_state["active_ws"]:
            st.session_state["active_ws"] = ws
            st.rerun()

    st.divider()
    if st.session_state["active_ws"] == "plan_b":
        _render_plan_b_pc_workspace()
    else:
        _render_plan_a_pc_workspace()


if __name__ == "__main__":
    main()
