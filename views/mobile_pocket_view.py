# -*- coding: utf-8 -*-
"""
スマホ版メインダッシュボード「外出営業ポケット（?mobile=2）」独立ビュー
- app.py のログイン認証通過直後にアーリーリターン分岐で呼ばれる独立モジュール。
- PC用の30万行売上DF・サイドバー・PC用CSSを一切実行せず、0.3秒起動・省メモリで動作する。
- 構成：
    * 社内モード 4タブ ：即答 / 客先 / 売上 / カタログ
    * 🌿 お客様モード  ：見積 / カタログ の2タブへ鉄壁ロック（原価・粗利・他社・在庫内訳を完全遮断）
    * Spotlight検索   ：会社候補（最大3件）＋ 商品候補（最大5件）を誤爆ゼロ表示
    * 全タブ共通 見積カゴ：幅1000px Retina見積PNG（長押しコピー→LINE貼付）＋ LINE文面 ＋ 確保依頼コピー
"""
from __future__ import annotations

from datetime import datetime
import html as _html
import json
import os
import re
import unicodedata

import streamlit as st

from core.mobile_pocket_builder import (
    build_mobile_reply_texts,
    calc_mobile_stock_status,
    extract_color_family_map,
    format_client_price_text,
    generate_mobile_quote_png_bytes,
    get_color_short_label,
    is_brief_json_stale,
    sanitize_client_price,
)
from core.oem_data_loader import (
    build_real_oem_dataset,
    get_company_unit_price,
    load_json_safe,
)


@st.cache_resource(show_spinner=False, max_entries=1)
def _load_mobile_master_cached(search_dirs_tuple: tuple[str, ...], reload_nonce: int):
    _ = reload_nonce
    ds = build_real_oem_dataset(search_dirs=list(search_dirs_tuple))
    skus = [it["sku"] for it in ds["catalog"]]
    ds["color_family_map"] = extract_color_family_map(skus)
    return ds


def _load_mobile_brief_files(search_dirs: list[str]) -> tuple[dict | None, dict | None]:
    cust_data, sales_data = None, None
    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        if cust_data is None:
            p1 = os.path.join(d, "mobile_customer_brief.json")
            if os.path.exists(p1):
                cust_data = load_json_safe(p1, None)
        if sales_data is None:
            p2 = os.path.join(d, "mobile_sales_summary.json")
            if os.path.exists(p2):
                sales_data = load_json_safe(p2, None)
    return cust_data, sales_data


def _read_today_b2b_summary(search_dirs: list[str]) -> dict:
    """日中RTキャッシュ（b2b_orders_cache.json）から本日受注件数と最終更新時刻を軽量取得"""
    today_ymd = datetime.now().strftime("%Y-%m-%d")
    for d in search_dirs:
        p = os.path.join(d, "b2b_orders_cache.json")
        if os.path.exists(p):
            try:
                if os.path.getsize(p) > 40 * 1024 * 1024:
                    return {"today_count": 0, "updated_at": "（サイズ上限スキップ）", "found": False}
                with open(p, "r", encoding="utf-8") as f:
                    payload = json.load(f)
                orders = payload.get("orders", []) if isinstance(payload, dict) else []
                upd = str(payload.get("updated_at", "") or "") if isinstance(payload, dict) else ""
                cnt = sum(1 for od in orders if str(od.get("create_date") or od.get("order_date") or "").startswith(today_ymd))
                return {"today_count": cnt, "updated_at": upd[:16], "found": True}
            except Exception:
                pass
    return {"today_count": 0, "updated_at": "", "found": False}


def render_mobile_pocket_view(
    *,
    is_admin_role: bool = False,
    local_meeting_mode: bool = False,
    base_share: str = "",
    base_dir: str = "",
):
    """?mobile=2 専用：iPhone 375px 最適化「外出営業ポケット」全体を描画"""
    _ = (is_admin_role, local_meeting_mode)

    # PC用サイドバー・横広がりを完全に打ち消し、480pxモバイル幅＋横揺れ防止CSSを適用
    st.markdown(
        """
        <style>
            [data-testid="stSidebar"], [data-testid="collapsedControl"] { display: none !important; }
            html, body { overflow-x: hidden !important; }
            .block-container {
                max-width: 480px !important;
                margin: 0 auto !important;
                padding: 0.7rem 0.75rem 2.2rem 0.75rem !important;
            }
            .stButton > button {
                min-height: 42px !important;
                font-size: 14px !important;
                font-weight: 700 !important;
                border-radius: 10px !important;
            }
            input, select, textarea { font-size: 16px !important; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    search_dirs = [
        d for d in (
            base_share,
            os.path.join(base_dir, "_gdrive_sync_cache") if base_dir else "",
            base_dir,
        ) if d
    ]

    st.session_state.setdefault("mp_reload_nonce", 0)
    st.session_state.setdefault("mp_client_mode", False)
    st.session_state.setdefault("mp_tab", "quick")  # "quick" | "cust" | "sales" | "catalog"
    st.session_state.setdefault("mp_cart", [])  # [{"sku": str, "qty": int}]
    st.session_state.setdefault("mp_req_qty", 100)

    qp_staff = st.query_params.get("staff", "")
    qp_staff = qp_staff[0] if isinstance(qp_staff, list) else str(qp_staff or "")

    ds = _load_mobile_master_cached(tuple(search_dirs), int(st.session_state["mp_reload_nonce"]))
    catalog = ds["catalog"]
    catalog_map = {it["sku"]: it for it in catalog}
    companies = ds["companies"]
    company_map = {c["id"]: c for c in companies}
    rank_price_map = ds["rank_price_map"]
    color_fam_map = ds.get("color_family_map", {})

    cust_brief, sales_summary = _load_mobile_brief_files(search_dirs)
    b2b_rt = _read_today_b2b_summary(search_dirs)

    if st.session_state.get("mp_company_id") not in company_map:
        st.session_state["mp_company_id"] = companies[0]["id"]
    if st.session_state.get("mp_active_sku") not in catalog_map and catalog:
        st.session_state["mp_active_sku"] = catalog[0]["sku"]

    is_client = bool(st.session_state["mp_client_mode"])
    active_company = company_map[st.session_state["mp_company_id"]]

    # 🌿 お客様モード ON時は 客先・売上タブから強制退避
    if is_client and st.session_state["mp_tab"] in ("cust", "sales"):
        st.session_state["mp_tab"] = "quick"

    # 上部ヘッダー帯（お客様モード＝緑帯、社内モード＝スレート紺）
    hdr_bg = "#0f766e" if is_client else "#0f172a"
    hdr_sub = "🌿 お客様ご提示モード（原価・在庫内訳・他社情報 非表示）" if is_client else f"📱 外出営業ポケット（?mobile=2｜{'実データ' if ds['source']=='real' else 'ダミー'}）"
    st.markdown(
        f'<div style="background:{hdr_bg}; color:#fff; padding:10px 12px; border-radius:12px; margin-bottom:8px;">'
        f'<div style="font-size:15px; font-weight:900;">{hdr_sub}</div>'
        f'<div style="font-size:12px; opacity:0.9; margin-top:2px;">提出先：{_html.escape(active_company["client_label"] if is_client else active_company["name"])}</div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    # 1行モード切替（お客様モードトグル ＋ 見積カゴ件数）
    hc1, hc2 = st.columns([1.3, 0.9], vertical_alignment="center")
    with hc1:
        new_cli = st.toggle("🌿 お客様モード", value=is_client, key="mp_cli_tog")
        if new_cli != is_client:
            st.session_state["mp_client_mode"] = new_cli
            st.rerun()
    with hc2:
        cart_cnt = len(st.session_state["mp_cart"])
        st.markdown(
            f'<div style="text-align:right; font-size:13px; font-weight:800; color:#0f766e;">🛍️ 見積カゴ {cart_cnt}品</div>',
            unsafe_allow_html=True,
        )

    # 4タブ（お客様モード時は 見積 / カタログ の2タブへ鉄壁ロック）
    if is_client:
        tab_opts = ["quick", "catalog"]
        tab_labels = {"quick": "見積", "catalog": "カタログ"}
    else:
        tab_opts = ["quick", "cust", "sales", "catalog"]
        tab_labels = {"quick": "即答", "cust": "客先", "sales": "売上", "catalog": "カタログ"}

    picked_tab = st.segmented_control(
        "メニュー",
        tab_opts,
        default=st.session_state["mp_tab"] if st.session_state["mp_tab"] in tab_opts else "quick",
        format_func=lambda k: tab_labels[k],
        label_visibility="collapsed",
        key="mp_tab_seg",
    )
    if picked_tab is not None and picked_tab != st.session_state["mp_tab"]:
        st.session_state["mp_tab"] = picked_tab
        st.rerun()

    # iPhone Spotlight 方式ユニバーサル検索（お客様モード時は会社候補を完全遮断）
    q_spot = st.text_input(
        "検索",
        placeholder="品番・商品名・JANで検索" if is_client else "会社名・品番・商品名・JANで検索（Spotlight）",
        label_visibility="collapsed",
        key="mp_spot_q",
    )
    q_norm = unicodedata.normalize("NFKC", str(q_spot or "")).strip().lower()
    if q_norm:
        toks = [t for t in re.split(r"[\s\u3000]+", q_norm) if t]
        if not is_client:
            c_hits = [
                c for c in companies
                if c["id"] != "STD" and all(t in f"{c['name']} {c['rank']}".lower() for t in toks)
            ][:3]
            if c_hits:
                st.caption("🏢 会社候補（タップで選択）")
                for ch in c_hits:
                    if st.button(f"🏢 {ch['name']}【{ch['rank']}】", key=f"mp_sp_c_{ch['id']}", use_container_width=True):
                        st.session_state["mp_company_id"] = ch["id"]
                        st.rerun()
        p_scored = []
        for it in catalog:
            hay = f"{it['sku']} {it['name']} {it.get('jan', '')}".lower()
            if all(t in hay for t in toks):
                sc = 100 if q_norm in it["sku"].lower() else 50
                p_scored.append((-sc, it["sku"], it))
        p_scored.sort(key=lambda x: (x[0], x[1]))
        p_hits = [x[2] for x in p_scored[:5]]
        if p_hits:
            st.caption("📦 商品候補（タップで即答カードへ）")
            for ph in p_hits:
                if st.button(f"📦 {ph['sku']}｜{ph['name'][:22]}", key=f"mp_sp_p_{ph['sku']}", use_container_width=True):
                    st.session_state["mp_active_sku"] = ph["sku"]
                    st.session_state["mp_tab"] = "quick"
                    st.rerun()

    # ==========================================================
    # タブ1：即答（お客様モード時は「見積」）
    # ==========================================================
    cur_tab = st.session_state["mp_tab"]
    if cur_tab == "quick":
        act_sku = st.session_state.get("mp_active_sku")
        prod = catalog_map.get(act_sku)
        if not prod:
            st.info("上の検索欄から品番または商品名を検索してください。")
        else:
            unit_p, p_basis = get_company_unit_price(prod, active_company, rank_price_map=rank_price_map)
            safe_up, p_ok = sanitize_client_price(unit_p)
            req_q = int(st.number_input("希望数量（個）", min_value=1, max_value=100000, value=int(st.session_state["mp_req_qty"]), step=10, key="mp_req_qty_in"))
            st.session_state["mp_req_qty"] = req_q
            st_info = calc_mobile_stock_status(free_now=int(prod.get("stock") or 0), req_qty=req_q)

            # 商品メインカード（大文字17px・単価/在庫22px）
            price_txt = format_client_price_text(safe_up)
            sub_txt = f"¥{safe_up * req_q:,}" if p_ok else "別途お見積"
            cost_line = ""
            if not is_client:
                c_u = int(prod.get("cost", 0) or 0)
                mgn = round((safe_up - c_u) / safe_up * 100.0, 1) if (p_ok and safe_up > 0) else 0.0
                cost_line = (
                    f'<div style="margin-top:8px; padding-top:8px; border-top:1px dashed #cbd5e1; font-size:13px; color:#475569;">'
                    f'社内情報：原価 <b>¥{c_u:,}</b> ／ 粗利率 <b>{mgn:.1f}%</b>（{p_basis}） ／ 実フリー在庫 <b>{st_info["free_now"]:,}個</b></div>'
                )
            st.markdown(
                f'<div style="background:#fff; border:2px solid {st_info["bd"]}; border-radius:14px; padding:14px; margin:8px 0;">'
                f'<div style="font-size:12.5px; color:#64748b; font-weight:700;">{prod["sku"]} ／ JAN:{prod.get("jan") or "-"}</div>'
                f'<div style="font-size:17px; font-weight:900; color:#0f172a; margin:4px 0 10px 0;">{_html.escape(prod["name"])}</div>'
                f'<div style="display:grid; grid-template-columns:1fr 1fr; gap:8px;">'
                f'<div style="background:#f0fdfa; border:1px solid #99f6e4; border-radius:10px; padding:10px;">'
                f'<div style="font-size:11.5px; color:#0f766e; font-weight:700;">ご提供単価（税別）</div>'
                f'<div style="font-size:22px; font-weight:900; color:#0f172a;">{price_txt}</div>'
                f'<div style="font-size:12px; color:#475569;">{req_q:,}個 計 {sub_txt}</div></div>'
                f'<div style="background:{st_info["bg"]}; border:1px solid {st_info["bd"]}; border-radius:10px; padding:10px;">'
                f'<div style="font-size:11.5px; color:{st_info["fg"]}; font-weight:700;">納期・在庫目安</div>'
                f'<div style="font-size:20px; font-weight:900; color:{st_info["fg"]};">{st_info["badge"]}</div>'
                f'<div style="font-size:12px; color:#0f172a;">{st_info["client_eta"]}</div></div>'
                f'</div>'
                f'{cost_line}'
                f'</div>',
                unsafe_allow_html=True,
            )

            # 色違い・姉妹品横並びチップ（取り混ぜ対応）
            siblings = color_fam_map.get(prod["sku"], [])
            if len(siblings) >= 2:
                st.caption("🎨 色違い・姉妹品（タップで切替）")
                s_cols = st.columns(min(len(siblings), 4))
                for si, s_sku in enumerate(siblings[:8]):
                    with s_cols[si % len(s_cols)]:
                        if st.button(
                            f"{get_color_short_label(s_sku)}",
                            key=f"mp_sib_{s_sku}",
                            type="primary" if s_sku == prod["sku"] else "secondary",
                            use_container_width=True,
                        ):
                            st.session_state["mp_active_sku"] = s_sku
                            st.rerun()

            # 見積カゴへ追加ボタン
            if st.button(f"🛍️ この商品を {req_q:,}個 で見積カゴへ追加", type="primary", use_container_width=True, key="mp_add_cart_btn"):
                cart = st.session_state["mp_cart"]
                hit = next((x for x in cart if x["sku"] == prod["sku"]), None)
                if hit:
                    hit["qty"] = req_q
                else:
                    cart.append({"sku": prod["sku"], "qty": req_q})
                st.rerun()

        # 共通見積カゴ → Retina 1000px 見積PNG ＋ LINE返信 ＋ 確保依頼コピー
        if st.session_state["mp_cart"]:
            st.markdown("---")
            st.markdown(f"#### 🛍️ 見積カゴ（{len(st.session_state['mp_cart'])}品目）")
            enriched = []
            for idx_c, item in enumerate(list(st.session_state["mp_cart"])):
                p_it = catalog_map.get(item["sku"])
                if not p_it:
                    continue
                up, _ = get_company_unit_price(p_it, active_company, rank_price_map=rank_price_map)
                safe_p, p_ok = sanitize_client_price(up)
                si = calc_mobile_stock_status(free_now=int(p_it.get("stock") or 0), req_qty=int(item["qty"]))
                enriched.append({
                    "sku": p_it["sku"], "jan": p_it.get("jan", ""), "name": p_it["name"],
                    "qty": int(item["qty"]), "unit_price": safe_p, "msrp": int(p_it.get("list_price", 0) or 0),
                    "subtotal": safe_p * int(item["qty"]) if p_ok else 0,
                    "level": si["level"], "badge": si["badge"], "client_eta": si["client_eta"],
                    "free_now": si["free_now"],
                })
                r1, r2 = st.columns([3.0, 0.8], vertical_alignment="center")
                with r1:
                    st.markdown(f"**{p_it['sku']}** {p_it['name'][:18]} × {item['qty']:,}個（{format_client_price_text(safe_p)}）")
                with r2:
                    if st.button("削除", key=f"mp_rm_cart_{idx_c}", use_container_width=True):
                        st.session_state["mp_cart"].pop(idx_c)
                        st.rerun()

            if enriched:
                png_bytes = generate_mobile_quote_png_bytes(active_company["name"], enriched)
                st.caption("📸 下の画像を長押しコピー → LINEへそのまま貼付できます（原価・社内情報ゼロ）")
                st.image(png_bytes, use_container_width=True)
                cli_txt, int_txt = build_mobile_reply_texts(active_company["name"], qp_staff, enriched)
                with st.expander("✉️ LINE・メール返信文をコピー", expanded=False):
                    st.code(cli_txt, language="text")
                if not is_client:
                    with st.expander("📋 事務へ在庫確保依頼をコピー（社内用）", expanded=False):
                        st.code(int_txt, language="text")
                if st.button("カゴを空にする", use_container_width=True, key="mp_clear_cart"):
                    st.session_state["mp_cart"] = []
                    st.rerun()

    # ==========================================================
    # タブ2：客先（社内モード専用）
    # ==========================================================
    elif cur_tab == "cust" and not is_client:
        if not cust_brief or not cust_brief.get("customers"):
            st.info(
                "朝バッチ事前集計JSON（`mobile_customer_brief.json`）がまだ生成されていません。\n\n"
                "会社PCで `python scripts/build_mobile_pocket_json.py` を1回実行すると得意先カルテが表示されます。"
            )
        else:
            if is_brief_json_stale(cust_brief.get("generated_at", "")):
                st.warning(f"⚠️ 事前集計が24時間以上前のデータです（生成：{cust_brief.get('generated_at')}）")
            c_dict = cust_brief["customers"]
            # ?staff= で担当の上位5社クイックチップ表示
            if qp_staff:
                my_top5 = [v for v in c_dict.values() if qp_staff in str(v.get("staff", ""))]
                my_top5.sort(key=lambda x: x.get("rank_order", 9999))
                if my_top5:
                    st.caption(f"👤 {qp_staff} 担当の上位得意先")
                    for mc in my_top5[:5]:
                        if st.button(f"{mc['name']}（当月 ¥{mc['month_sales']:,}）", key=f"mp_my_c_{mc['name']}", use_container_width=True):
                            st.session_state["mp_brief_cname"] = mc["name"]
                            st.rerun()

            c_names = sorted(c_dict.keys(), key=lambda k: c_dict[k].get("rank_order", 9999))
            sel_cn = st.selectbox("得意先を選択", c_names, index=c_names.index(st.session_state["mp_brief_cname"]) if st.session_state.get("mp_brief_cname") in c_names else 0, key="mp_brief_sel")
            st.session_state["mp_brief_cname"] = sel_cn
            cb = c_dict[sel_cn]
            yoy_s = f"{cb['yoy_pct']:.1f}%" if cb.get("yoy_pct") is not None else "—"
            st.markdown(
                f'<div style="background:#fff; border:1px solid #cbd5e1; border-radius:12px; padding:14px; margin:8px 0;">'
                f'<div style="font-size:17px; font-weight:900;">{_html.escape(cb["name"])}</div>'
                f'<div style="font-size:12px; color:#64748b;">担当：{cb.get("staff") or "-"} ／ 最終受注：{cb.get("last_order_date") or "-"} ／ 平均粗利率 {cb.get("avg_margin_pct", 0):.1f}%</div>'
                f'<div style="display:grid; grid-template-columns:1fr 1fr; gap:8px; margin-top:10px;">'
                f'<div style="background:#f8fafc; padding:10px; border-radius:8px;"><div style="font-size:11px; color:#64748b;">当月売上（{cust_brief.get("target_month")}）</div><div style="font-size:20px; font-weight:900;">¥{cb["month_sales"]:,}</div></div>'
                f'<div style="background:#f8fafc; padding:10px; border-radius:8px;"><div style="font-size:11px; color:#64748b;">前年同月比</div><div style="font-size:20px; font-weight:900; color:{"#047857" if (cb.get("yoy_pct") or 0) >= 100 else "#dc2626"};">{yoy_s}</div></div>'
                f'</div></div>',
                unsafe_allow_html=True,
            )
            if cb.get("stopped_items"):
                st.markdown("###### ⏸️ 最近止まっている購入品（フォロー候補）")
                for si in cb["stopped_items"]:
                    st.write(f"・`{si['sku']}` {si['name']}（最終：{si['last_month']}）")
            if cb.get("unadopted_items"):
                st.markdown("###### ✨ 他社人気・未導入おすすめ")
                for ui in cb["unadopted_items"]:
                    if st.button(f"📦 {ui['sku']}｜{ui['name']}（{ui['adopted_companies']}社導入）", key=f"mp_unad_{ui['sku']}", use_container_width=True):
                        if ui["sku"] in catalog_map:
                            st.session_state["mp_active_sku"] = ui["sku"]
                            st.session_state["mp_tab"] = "quick"
                            st.rerun()

    # ==========================================================
    # タブ3：売上（社内モード専用＋PC版直リンク）
    # ==========================================================
    elif cur_tab == "sales" and not is_client:
        # 日中RTキャッシュ（本日の受注速報：0件時は静かに表示）
        st.markdown(
            f'<div style="background:#eff6ff; border:1px solid #bfdbfe; border-radius:10px; padding:10px 12px; margin-bottom:8px; font-size:13px;">'
            f'⚡ <b>本日B2B受注速報</b>：<b>{b2b_rt["today_count"]}件</b>'
            f' <span style="font-size:11.5px; color:#475569;">（更新：{b2b_rt["updated_at"] or "未取得"}）</span></div>',
            unsafe_allow_html=True,
        )
        if not sales_summary:
            st.info("朝バッチ事前集計JSON（`mobile_sales_summary.json`）がまだ生成されていません。")
        else:
            if is_brief_json_stale(sales_summary.get("generated_at", "")):
                st.warning(f"⚠️ 事前集計が24時間以上前です（生成：{sales_summary.get('generated_at')}）")
            ct = sales_summary["company_total"]
            pace_diff = round(ct["ach_pct"] - float(sales_summary.get("bizday_progress_pct", 0)), 1)
            st.markdown(
                f'<div style="background:#fff; border:1px solid #cbd5e1; border-radius:12px; padding:14px; margin-bottom:10px;">'
                f'<div style="font-size:12px; color:#64748b;">全社確定売上（{sales_summary["target_month"]}／計上日〜{sales_summary.get("sales_max_date") or "-"}）</div>'
                f'<div style="font-size:24px; font-weight:900; color:#0f172a;">¥{ct["sales"]:,}</div>'
                f'<div style="font-size:13px; color:#334155;">目標達成 <b>{ct["ach_pct"]:.1f}%</b>（営業日進捗 {sales_summary.get("bizday_progress_pct")}% 比 {"+" if pace_diff >= 0 else ""}{pace_diff}pt） ／ 粗利率 <b>{ct["margin_pct"]:.1f}%</b></div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            if sales_summary.get("by_staff"):
                st.markdown("###### 👤 担当者別 当月進捗")
                for row_s in sales_summary["by_staff"][:8]:
                    ach_t = f"{row_s['ach_pct']:.1f}%" if row_s.get("ach_pct") is not None else "—"
                    st.write(f"・**{row_s['staff']}**：¥{row_s['sales']:,}（達成 {ach_t} ／ 粗利 {row_s['margin_pct']:.1f}%）")
            if sales_summary.get("down_customers"):
                st.markdown("###### ⚠️ 前年比ダウン 要フォローTOP5")
                for dc in sales_summary["down_customers"][:5]:
                    st.write(f"・**{dc['name']}**（{dc['staff']}）：¥{dc['month_sales']:,}（前年比 {dc['yoy_pct'] or 0:.0f}%）")

        st.markdown("---")
        if st.button("🖥️ PC版（発注検討・全メニュー）へ切替", use_container_width=True, key="mp_go_pc_btn"):
            st.query_params.pop("mobile", None)
            st.rerun()

    # ==========================================================
    # タブ4：カタログ（お客様モード・社内モード共通）
    # ==========================================================
    elif cur_tab == "catalog":
        st.caption("防災・OEM主力品カタログ（タップで即答・見積カゴへ）")
        core_items = [it for it in catalog if it.get("is_core_oem") and not it.get("price_unconfirmed")][:24]
        if not core_items:
            core_items = catalog[:20]
        for it in core_items:
            up, _ = get_company_unit_price(it, active_company, rank_price_map=rank_price_map)
            safe_p, _ = sanitize_client_price(up)
            with st.container(border=True):
                st.markdown(f"**{it['name']}**<br><span style='font-size:12px;color:#64748b;'>`{it['sku']}` ／ 単価 **{format_client_price_text(safe_p)}**</span>", unsafe_allow_html=True)
                cc1, cc2 = st.columns(2)
                with cc1:
                    if st.button("詳細を見る", key=f"mp_cat_v_{it['sku']}", use_container_width=True):
                        st.session_state["mp_active_sku"] = it["sku"]
                        st.session_state["mp_tab"] = "quick"
                        st.rerun()
                with cc2:
                    if st.button("♡ 見積カゴへ", type="primary", key=f"mp_cat_a_{it['sku']}", use_container_width=True):
                        cart = st.session_state["mp_cart"]
                        if not any(x["sku"] == it["sku"] for x in cart):
                            cart.append({"sku": it["sku"], "qty": int(st.session_state["mp_req_qty"])})
                        st.session_state["mp_active_sku"] = it["sku"]
                        st.session_state["mp_tab"] = "quick"
                        st.rerun()
