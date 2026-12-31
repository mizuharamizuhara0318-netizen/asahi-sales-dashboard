# -*- coding: utf-8 -*-
"""
既存ダッシュボード（案B：調べる専用）× OEM・企画スタジオ（案A：相談チャット）
超シンプル比較テスト環境（100%ダミーデータ・月額0円・本番app.py無改変）
==========================================================================
IT・チャット入力が苦手な社員でも「何をする場所か」が0.5秒で分かる設計：
  - タブ①（既存ダッシュボード用＝案B：調べる専用）
      ・ゾンビ特値・離脱・ポップアップ・専門用語を全廃
      ・「1行入力」でも「打たずに選ぶだけ」でも、
        ①得意先の売上・登録単価 ②品番の在庫・入庫・確保 ③過去の企画書
        の確定数字だけをパッと表示する。
  - タブ②（OEM・企画スタジオ用＝案A：相談＆メール作成チャット）
      ・ポップアップに隠さず、画面内にChatGPT型の1本チャット欄を常時表示
      ・具体的な質問ボタン3つ（3案試算／想定質問／メール下書き）から1タップで会話開始
      ・文章・企画相談は社名・原価を自動マスクして無料Geminiへ安全連携＆貼戻し自動復元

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
        st.session_state["simple_db_init"] = True


def _norm(s: str) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).strip().lower()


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
# 2. タブ①：案B（既存ダッシュボード用・調べる専用）
# =========================================================================
def _render_inventory_card(item: dict[str, Any]) -> None:
    tot_free = int(item["free_osaka"]) + int(item["free_kanto"])
    holds = item.get("holds", [])
    tot_hold = sum(int(h["確保数"]) for h in holds)
    with st.container(border=True):
        st.markdown(f"#### `{item['sku']}` {item['name']}  `{item['cat']}`")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("即納フリー在庫（計）", f"{tot_free:,}個", f"大阪 {item['free_osaka']:,} ／ 関東 {item['free_kanto']:,}")
        c2.metric("現在確保中（取置）", f"{tot_hold:,}個", f"{len(holds)}件 予定あり" if holds else "取り置きなし")
        c3.metric("1ケース入数 ／ 出荷目安", f"{item['case_qty']}個入", f"{item['lt_days']}営業日")
        c4.metric("次回入庫予定", str(item["next_inbound"]), f"+{item['inbound_qty']:,}個" if item["inbound_qty"] else "潤沢")
        st.caption(f"🔄 代替品：`{item['alt_sku']}` {item['alt_note']}　｜　📄 試験書・仕様書：{item['evidences']}")
        if holds:
            st.markdown("**📌 現在の確保内訳**")
            st.dataframe(pd.DataFrame(holds), hide_index=True, use_container_width=True)


def _render_plan_b_lookup_tab() -> None:
    db = st.session_state["simple_db"]
    sales_df: pd.DataFrame = db["sales_df"]
    prices_df: pd.DataFrame = db["unit_prices_df"]
    inv_list: list[dict[str, Any]] = db["inventory"]
    prop_list: list[dict[str, Any]] = db["proposals"]

    st.markdown("### 🔍 売上・単価・在庫・企画書を調べる（調べる専用）")
    st.caption("調べたいことを **1行打つ** か、下の **選ぶだけメニュー** から選ぶと、正確な数字と一覧がすぐ出ます。")

    # --- ① 1行まとめて検索（慣れた人向け） ---
    with st.container(border=True):
        s_col1, s_col2 = st.columns([5.0, 1.1], vertical_alignment="bottom")
        q_raw = s_col1.text_input(
            "🔎 キーワード・品番・得意先名でまとめて調べる",
            placeholder="例：関西生協 ／ ABO-3410 ／ トイレ ／ 丸くて光る",
            key="plan_b_query",
        )
        s_col2.button("調べる", type="primary", use_container_width=True, key="plan_b_go")

    q = _norm(q_raw)
    if q:
        # 1行検索ヒット：売上・単価・在庫・企画書を1画面にスッキリ出す
        sales_hit = sales_df[
            sales_df.apply(lambda r: q in _norm(f"{r['得意先']} {r['品番']} {r['商品名']} {r['担当']}"), axis=1)
        ]
        price_hit = prices_df[
            prices_df.apply(lambda r: q in _norm(f"{r['得意先']} {r['品番']} {r['商品名']}"), axis=1)
        ]
        inv_hits = [it for it, _sc in fuzzy_search_catalog(q_raw, inv_list, max_results=5)]
        prop_hits = [
            p for p in prop_list
            if q in _norm(f"{p['企画ID']} {p['タイトル']} {p['カテゴリ']} {p['想定販路']} {p['特長']} {p['起案者']}")
        ]

        if sales_hit.empty and price_hit.empty and not inv_hits and not prop_hits:
            st.warning(f"「{q_raw}」に一致するデータが見つかりませんでした。下の『選ぶだけメニュー』からも探せます。")
        else:
            st.success(f"🔎 「**{q_raw}**」の検索結果：在庫 **{len(inv_hits)}件** ／ 売上明細 **{len(sales_hit)}件** ／ 登録単価 **{len(price_hit)}件** ／ 過去企画書 **{len(prop_hits)}件**")
            if inv_hits:
                st.markdown("#### 📦 在庫・入庫・確保")
                for it in inv_hits:
                    _render_inventory_card(it)
            if not price_hit.empty:
                st.markdown("#### 💴 登録単価")
                st.dataframe(price_hit, hide_index=True, use_container_width=True)
            if not sales_hit.empty:
                tot_s = int(sales_hit["売上"].sum())
                tot_q = int(sales_hit["数量"].sum())
                st.markdown(f"#### 📊 売上実績（合計：**¥{tot_s:,}** ／ 数量：**{tot_q:,}個**）")
                st.dataframe(sales_hit, hide_index=True, use_container_width=True)
            if prop_hits:
                st.markdown("#### 📄 関連する過去の企画書")
                st.dataframe(pd.DataFrame(prop_hits), hide_index=True, use_container_width=True)
        st.divider()

    # --- ② 打たずに「選ぶだけ」メニュー（IT苦手な社員向け・1文字も打たなくてOK！） ---
    st.markdown("#### 👇 文字を打たずに「選ぶだけ」で調べる")
    lookup_kind = st.segmented_control(
        "調べたい項目",
        ["sales", "stock", "proposals"],
        default="sales",
        format_func=lambda x: {
            "sales": "📊 得意先の売上・登録単価",
            "stock": "📦 品番の在庫・入庫・確保",
            "proposals": "📄 過去の企画書を探す",
        }[x],
        label_visibility="collapsed",
        key="plan_b_kind",
    )

    if lookup_kind == "sales":
        custs = sorted(sales_df["得意先"].unique().tolist())
        sel_c = st.selectbox("得意先を選んでください", custs, key="plan_b_sel_cust")
        c_sales = sales_df[sales_df["得意先"] == sel_c]
        c_prices = prices_df[prices_df["得意先"] == sel_c]
        k1, k2, k3 = st.columns(3)
        k1.metric("直近3ヶ月 売上合計", f"¥{int(c_sales['売上'].sum()):,}")
        k2.metric("出荷数量 合計", f"{int(c_sales['数量'].sum()):,}個")
        k3.metric("平均粗利率", f"{c_sales['粗利率%'].mean():.1f}%")
        col_l, col_r = st.columns(2, gap="medium")
        with col_l:
            st.markdown(f"**💴 {sel_c} の登録単価一覧**")
            st.dataframe(c_prices[["品番", "商品名", "登録単価", "参考上代", "備考"]], hide_index=True, use_container_width=True)
        with col_r:
            st.markdown(f"**📊 {sel_c} の直近売上明細**")
            st.dataframe(c_sales[["年月", "品番", "商品名", "数量", "単価", "売上"]], hide_index=True, use_container_width=True)

    elif lookup_kind == "stock":
        sel_sku = st.selectbox(
            "商品（品番）を選んでください",
            [x["sku"] for x in inv_list],
            format_func=lambda sk: f"{sk}｜{next(x['name'] for x in inv_list if x['sku']==sk)}",
            key="plan_b_sel_sku",
        )
        target_item = next(x for x in inv_list if x["sku"] == sel_sku)
        _render_inventory_card(target_item)

    else:
        cats = ["すべて"] + sorted(list({p["カテゴリ"] for p in prop_list}))
        sel_cat = st.selectbox("カテゴリで絞り込む", cats, key="plan_b_sel_pcat")
        show_p = prop_list if sel_cat == "すべて" else [p for p in prop_list if p["カテゴリ"] == sel_cat]
        st.dataframe(pd.DataFrame(show_p), hide_index=True, use_container_width=True)


# =========================================================================
# 3. タブ②：案A（OEM・企画スタジオ用・ChatGPT型の1本相談チャット）
# =========================================================================
def _answer_plan_a_chat(user_text: str, customer: str, staff: str, nda_strict: bool) -> dict[str, Any]:
    """OEM・企画の相談チャット応答（確定試算は0円0.2秒・文章作成は無料Geminiへ安全連携）。"""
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

    # 1) OEM 3案試算・原価/数量の相談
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
                f"特注の化粧箱（A案）だとMOQ 3,000個の買切で原価が上がりますが、**B案（白無地箱＋オリジナル帯）** に切り替えると **売価¥1,480・粗利率35.9%・最短14日出荷** で予算と納期を両方クリアできます。"
            ),
            "table": tbl,
            "bridge_mode": None,
            "nda_blocked": False,
            "bridge_seed": None,
        }

    # 2) 商談前の想定質問・切り返し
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
            "bridge_mode": None,
            "nda_blocked": False,
            "bridge_seed": None,
        }

    # 3) メール作成・企画アイデア・キャッチコピー → 無料Geminiへ安全連携
    b_mode = "client_email" if any(k in q for k in ("メール", "案内", "お詫び", "フォロー", "返信")) else (
        "copywriting" if any(k in q for k in ("キャッチ", "コピー", "POP", "見出し")) else "ideation"
    )
    nda_blk, seed = build_gemini_bridge_seed(b_mode, ctx, user_extra_note=q)
    if nda_blk:
        return {
            "role": "assistant",
            "text": "🔒 **社外秘（NDA）案件がON** になっているため、外部の無料Geminiへ送る機能は自動でロックしています（社内データ内の試算のみ利用できます）。",
            "table": None,
            "bridge_mode": b_mode,
            "nda_blocked": True,
            "bridge_seed": None,
        }
    return {
        "role": "assistant",
        "text": (
            "✉️ **無料Geminiで自然な文章を作る準備ができました**（社名・担当名・原価は自動で隠しています）。\n"
            "下の **①コピー → ②無料Geminiを開く** で貼り付けるだけで、そのまま使える文章が作れます。"
        ),
        "table": None,
        "bridge_mode": b_mode,
        "nda_blocked": False,
        "bridge_seed": seed,
    }


def _render_plan_a_chat_tab() -> None:
    st.markdown("### 💬 OEM・企画の相談 ＆ メール下書きチャット（相談専用）")
    st.caption("見積の相談・商談の想定質問・お客様向けメールの下書きを、ポップアップなしでそのまま会話しながら作れます。")

    # 上部：対象案件の前提だけスリムに1行設定
    p1, p2, p3, p4 = st.columns([1.8, 1.2, 1.6, 1.0], vertical_alignment="center")
    st.session_state["plan_a_customer"] = p1.selectbox(
        "相談している得意先",
        ["関西生協", "〇〇自治体 危機管理課", "△△ホームセンター", "□□オフィス備蓄サービス"],
        index=["関西生協", "〇〇自治体 危機管理課", "△△ホームセンター", "□□オフィス備蓄サービス"].index(st.session_state["plan_a_customer"]),
        key="pa_cust_sel",
    )
    st.session_state["plan_a_staff"] = p2.selectbox("担当", ["水原", "佐藤", "高橋"], key="pa_staff_sel")
    st.session_state["plan_a_nda"] = p3.checkbox("🔒 社外秘(NDA)案件として外部AIを止める", value=st.session_state["plan_a_nda"], key="pa_nda_chk")
    if p4.button("🧹 会話を消す", use_container_width=True, key="pa_clear"):
        st.session_state["plan_a_messages"] = []
        st.rerun()

    # 押すだけで会話が始まる「具体的な質問例」3つだけ
    st.caption("👇 最初は下のボタンを1つ押すだけで試せます（自分で下の入力欄に打ってもOK）")
    ex1, ex2, ex3 = st.columns(3, gap="small")
    clicked_prompt = ""
    if ex1.button("🧩 防災トイレ50回を1,500円で1,000個の3案を出して", use_container_width=True, key="pa_ex1"):
        clicked_prompt = "防災トイレ50回を1,500円で1,000個作りたい。3案出して"
    if ex2.button("🛡️ 商談前にバイヤーから突っ込まれそうな質問を3つ教えて", use_container_width=True, key="pa_ex2"):
        clicked_prompt = "商談前にバイヤーから突っ込まれそうな質問を3つ教えて"
    if ex3.button("✉️ 白無地箱＋帯の提案フォローメールを作って", use_container_width=True, key="pa_ex3"):
        clicked_prompt = "白無地箱＋オリジナル帯でのコスト・短納期提案のフォローメールを作って"

    # チャット入力欄（画面内に常時表示・ポップアップなし！）
    with st.form("plan_a_input_form", clear_on_submit=True):
        fi1, fi2 = st.columns([5.2, 1.0], vertical_alignment="bottom")
        typed = fi1.text_input(
            "相談内容を入力してください",
            placeholder="例：防災トイレ50回を1,500円で1,000個 ／ この提案のフォローメールを作って ／ 新商品の企画案を3つ",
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

    # 会話ログ表示（ChatGPTと同じ自然な縦流れ）
    msgs = st.session_state["plan_a_messages"]
    if not msgs:
        st.info("💬 上の3つの質問例を押すか、入力欄へ相談したいことを書いて送信してください。")
        return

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
                            height=110,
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


# =========================================================================
# 4. メイン画面（超スッキリ2タブ構成）
# =========================================================================
def main() -> None:
    st.set_page_config(page_title="調べる専用（案B）× 相談チャット（案A）比較", page_icon="🔍", layout="wide")
    _init_state()

    st.markdown(
        """
        <style>
          .stApp { background-color: #f8fafc; }
          .block-container { max-width: 1180px !important; padding-top: 2.0rem !important; }
          .top-banner {
            background: linear-gradient(135deg, #0f172a 0%, #0f766e 100%);
            color: #ffffff;
            padding: 14px 20px;
            border-radius: 12px;
            margin-bottom: 12px;
          }
          @media (max-width: 640px) {
            input, select, textarea { font-size: 16px !important; }
          }
        </style>
        <div class="top-banner">
          <div style="font-size:12px;color:#ccfbf1;font-weight:700;">ITが苦手な社員でも0.5秒で分かる役割分担テスト（100%ダミーデータ・月額0円）</div>
          <div style="font-size:20px;font-weight:900;margin-top:2px;">🔍 数字は「調べる専用（案B）」 ／ 企画・メールは「相談チャット（案A）」</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tab_b, tab_a = st.tabs([
        "🔍 既存ダッシュボード用：売上・単価・在庫を調べる（案B）",
        "💬 OEM・企画スタジオ用：相談 ＆ メール下書きチャット（案A）",
    ])

    with tab_b:
        _render_plan_b_lookup_tab()

    with tab_a:
        _render_plan_a_chat_tab()


if __name__ == "__main__":
    main()
