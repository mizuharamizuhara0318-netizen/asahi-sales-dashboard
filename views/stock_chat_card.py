# -*- coding: utf-8 -*-
"""
外出先スマホ「5秒即答 在庫チャット」専用即答カードUI
- スクロールゼロの1画面凝縮レイアウト（PC / モバイル両対応）
- 大口4段階判定（確信度C時は🟢即納OK強制ロック）
- 青山／名古屋別の即納在庫・未検品・確保（誰の確保か折りたたみ）・次回入荷日＆個数・計算根拠1行
- 画面をゴチャつかせない4気配り：
  1. 色違い・同シリーズ1タップ切替
  2. 不足／処分品時のみ自動「分納提案＆即納代替品」表示
  3. 社名付き質問時の「御社確定単価＆JAN即答＋1タップ見積転送」
  4. 1タップ返信文（社外秘マスク済み）＆社内確保依頼メモコピー
"""
import html as _html
import re
import pandas as pd
import streamlit as st

from core.inventory_calc import (
    build_stock_quick_reply_and_internal_memo,
    compute_pseudo_rt_sku_stock,
    find_instock_alternative_skus,
    find_same_series_skus,
)
from core.normalizers import clean_code_str, clean_num


def _esc_1line(val):
    """HTMLブロック内での改行によるCommonMarkコードブロック化を完全防止"""
    s = re.sub(r'[\r\n]+', ' ', str(val or "")).strip()
    return _html.escape(s)


def render_instant_stock_chat_card(
    target_skus,
    *,
    req_qty=1,
    customer_name="",
    staff_name="",
    act_idx=0,
    all_skus=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    yayoi_kakuho_df=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    jan_master_dict=None,
    member_cust_sku_map=None,
    member_default_min_map=None,
    est_cust_rank_map=None,
    rank_price_master_map=None,
    rank_multipliers=None,
    norm_comp_fn=None,
    normalize_rank_fn=None,
    b2b_rt_summary=None,
    freshness_info=None,
    render_universal_table_fn=None,
    is_mobile_view=False,
):
    """
    指定SKU群（1品番〜複数品番）の「5秒即答 在庫チャットカード」を描画する。
    """
    skus = list(dict.fromkeys(
        clean_code_str(s) for s in (target_skus or [])
        if clean_code_str(s) and clean_code_str(s) not in ("nan", "None")
    ))
    if not skus:
        return

    # 4ソース鮮度バー（最上段1行）
    fresh = freshness_info or {"grade": "B", "grade_label": "🟡 確信度B（通常）", "lock_immediate_ok": False, "summary_line": "", "reasons": []}
    f_bg = "#ecfdf5" if fresh["grade"] == "A" else ("#fffbeb" if fresh["grade"] == "B" else "#fef2f2")
    f_bd = "#6ee7b7" if fresh["grade"] == "A" else ("#fcd34d" if fresh["grade"] == "B" else "#fca5a5")
    f_tx = "#065f46" if fresh["grade"] == "A" else ("#92400e" if fresh["grade"] == "B" else "#991b1b")
    st.markdown(
        f"<div style='background:{f_bg}; border:1px solid {f_bd}; border-radius:8px; padding:6px 11px; "
        f"font-size:12px; color:{f_tx}; font-weight:700; margin-bottom:8px;'>"
        f"📡 {_esc_1line(fresh.get('summary_line') or fresh.get('grade_label', ''))}"
        f"</div>",
        unsafe_allow_html=True,
    )
    if fresh.get("grade") == "C" and fresh.get("reasons"):
        st.warning("⚠️ " + " ／ ".join(fresh["reasons"]) + "（誤回答防止のため「🟢即納OK」を自動ロックしています）")

    # 複数品番がヒットした場合：上部チップで即切替（モバイルは2列折り返しで縦積み・潰れ防止）
    sel_sk_key = f"_ai_stk_card_sku_{act_idx}"
    if st.session_state.get(sel_sk_key) not in skus:
        st.session_state[sel_sk_key] = skus[0]
    active_sk = st.session_state[sel_sk_key]

    if len(skus) > 1:
        top_sw = skus[:6]
        per_row = 2 if is_mobile_view else len(top_sw)
        for row_s in range(0, len(top_sw), per_row):
            chunk = top_sw[row_s:row_s + per_row]
            sw_cols = st.columns(len(chunk))
            for ci_s, s_opt in enumerate(chunk):
                si = row_s + ci_s
                with sw_cols[ci_s]:
                    is_cur = (s_opt == active_sk)
                    if st.button(
                        f"{'▶ ' if is_cur else '📦 '}{s_opt}",
                        key=f"ai_stk_sw_{act_idx}_{si}_{s_opt}",
                        type="primary" if is_cur else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state[sel_sk_key] = s_opt
                        st.rerun()

    info = compute_pseudo_rt_sku_stock(
        active_sk,
        req_qty=req_qty,
        logi_inv_map=logi_inv_map,
        yayoi_kakuho_map=yayoi_kakuho_map,
        hacchu_master_map=hacchu_master_map,
        jan_title_dict=jan_title_dict,
        b2b_rt_summary=b2b_rt_summary,
        freshness_info=fresh,
    )

    # 社名付き質問時の確定単価＆JAN解決
    unit_price = None
    price_basis = ""
    jan_cd = str((jan_master_dict or {}).get(active_sk, "") or "")
    if customer_name:
        lot_map = member_cust_sku_map or {}
        c_lot = int(clean_num(lot_map.get((customer_name, active_sk), 0)))
        if c_lot <= 0 and norm_comp_fn:
            cn = norm_comp_fn(customer_name)
            for (mc, ms), mp in lot_map.items():
                if ms == active_sk and norm_comp_fn(mc) == cn and clean_num(mp) > 0:
                    c_lot = int(clean_num(mp))
                    break
        if c_lot > 0 and c_lot != 99999:
            unit_price = c_lot
            price_basis = "ロット単価"
        else:
            c_rk = (est_cust_rank_map or {}).get(customer_name, "")
            if not c_rk and norm_comp_fn:
                cn = norm_comp_fn(customer_name)
                for ek, ev in (est_cust_rank_map or {}).items():
                    if norm_comp_fn(ek) == cn:
                        c_rk = ev
                        break
            if c_rk and normalize_rank_fn:
                rk_n = normalize_rank_fn(c_rk)
                rp = int(clean_num((rank_price_master_map or {}).get((active_sk, rk_n), 0)))
                if rp <= 0 and rank_multipliers and rk_n in rank_multipliers:
                    mp_min = int(clean_num((member_default_min_map or {}).get(active_sk, 0)))
                    if mp_min > 0:
                        rp = int(round(mp_min * rank_multipliers[rk_n]))
                if rp > 0 and rp != 99999:
                    unit_price = rp
                    price_basis = f"ランク({rk_n})"

    # ==========================================================
    # スクロールゼロ 専用在庫即答ヒーローカード（インデントゼロ結合＆改行無害化でコードブロック化を完全防止！）
    # ==========================================================
    disc_badge = (
        " <span style='background:#dc2626; color:#fff; padding:2px 7px; border-radius:4px; font-size:11px;'>処分品</span>"
        if info["is_discontinued"] else ""
    )
    req_txt = f"ご希望 {info['req_qty']:,}個 → " if info["req_qty"] > 1 else ""
    memo_suffix = f" ｜ 📝 {_esc_1line(str(info.get('decision_memo') or '')[:35])}" if info.get("decision_memo") else ""
    b2b_lbl = _esc_1line(str(info.get("b2b_shipped_label") or "B2B当日済"))
    hero_html = "".join([
        f'<div style="background:#ffffff; border:2px solid {info["status_color"]}; border-radius:12px; padding:13px 16px; margin-bottom:10px; box-shadow:0 2px 6px rgba(15,23,42,0.08);">',
        '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">',
        '<div>',
        f'<span style="font-size:18px; font-weight:900; color:#0f172a;">📦 {_esc_1line(info["sku"])}</span>',
        f'<span style="font-size:14px; font-weight:700; color:#334155; margin-left:6px;">{_esc_1line(info["name"])}</span>',
        disc_badge,
        f'<div style="font-size:11.5px; color:#64748b; margin-top:2px;">JAN: {_esc_1line(jan_cd or "-")} ｜ 倉庫: {_esc_1line(info["wh_str"])}</div>',
        '</div>',
        f'<div style="background:{info["status_color"]}; color:#ffffff; font-size:15px; font-weight:900; padding:6px 14px; border-radius:999px; max-width:100%; word-break:break-word;">{_esc_1line(req_txt + info["status_label"])}</div>',
        '</div>',
        '<div style="display:flex; flex-wrap:wrap; gap:8px; margin-top:10px;">',
        '<div style="flex:1; min-width:130px; background:#f0fdf4; border:1px solid #bbf7d0; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#166534; font-weight:700;">⚡ 疑似RT即納可能</div>',
        f'<div style="font-size:20px; font-weight:900; color:#15803d;">{info["rt_imm_free"]:,} 個</div>',
        f'<div style="font-size:11px; color:#166534;">朝出荷可能 青山 {info["aoyama_avail"]:,} / 名古屋 {info["nagoya_avail"]:,}</div>',
        '</div>',
        '<div style="flex:1; min-width:120px; background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#92400e; font-weight:700;">🔍 未検品在庫</div>',
        f'<div style="font-size:20px; font-weight:900; color:#b45309;">{info["uninspected_qty"]:,} 個</div>',
        f'<div style="font-size:11px; color:#92400e;">検品後計 {info["after_uninsp"]:,}個</div>',
        '</div>',
        '<div style="flex:1; min-width:120px; background:#fef2f2; border:1px solid #fecaca; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#991b1b; font-weight:700;">🔒 弥生確保 / B2B差引</div>',
        f'<div style="font-size:19px; font-weight:900; color:#dc2626; word-break:break-word;">{info["yayoi_res"]:,} / {info["b2b_net_deduct"]:,}</div>',
        f'<div style="font-size:11px; color:#991b1b;">{b2b_lbl}{info["b2b_shipped_today"]:,}・未出荷{info["b2b_unshipped"]:,}</div>',
        '</div>',
        '<div style="flex:1; min-width:130px; background:#eff6ff; border:1px solid #bfdbfe; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#1e40af; font-weight:700;">🚢 次回入荷予定</div>',
        f'<div style="font-size:20px; font-weight:900; color:#1d4ed8;">{info["incoming_qty"]:,} 個</div>',
        f'<div style="font-size:11px; color:#1e40af;">予定日: {_esc_1line(info["incoming_date"] or "未定")}</div>',
        '</div>',
        '</div>',
        '<div style="margin-top:8px; padding:5px 9px; background:#f8fafc; border-radius:6px; font-size:11.5px; color:#475569; word-break:break-word;">',
        f'📐 <b>計算根拠：</b>{_esc_1line(info["formula_line"])}{memo_suffix}',
        '</div>',
        '</div>',
    ])
    st.markdown(hero_html, unsafe_allow_html=True)

    # 気配り③：社名付き質問時の「御社確定単価＆JAN即答＋1タップ見積転送」
    if customer_name:
        pc1, pc2 = st.columns([2.6, 1.4])
        with pc1:
            if unit_price:
                st.success(f"🏷️ **{customer_name}** 様 確定単価：**¥{unit_price:,}**（{price_basis}） ｜ JAN：`{jan_cd or '-'}`")
            else:
                st.info(f"🏷️ **{customer_name}** 様：単価未登録（見積画面で過去見積ガイドを確認できます） ｜ JAN：`{jan_cd or '-'}`")
        with pc2:
            if st.button("📝 この条件で見積画面へ1タップ転送", type="primary", use_container_width=True, key=f"ai_stk_to_q_{act_idx}_{active_sk}"):
                st.session_state["_ai_transfer_to_quote"] = {
                    "tab": "quote",
                    "company": customer_name,
                    "items": [{"sku": active_sk, "qty": info["req_qty"], "price": None}],
                }
                st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
                st.rerun()

    # 気配り②：不足／処分品時のみ自動「分納提案＆即納代替品」表示
    if info["split_plan"]:
        st.info(f"📦 {info['split_plan']}")
    if info["status_code"] in ("SHORT", "INCOMING") or info["is_discontinued"]:
        alts = find_instock_alternative_skus(
            active_sk,
            all_skus=all_skus or [],
            jan_title_dict=jan_title_dict,
            logi_inv_map=logi_inv_map,
            yayoi_kakuho_map=yayoi_kakuho_map,
            hacchu_master_map=hacchu_master_map,
            b2b_rt_summary=b2b_rt_summary,
            freshness_info=fresh,
            min_free=1,
            max_items=4,
        )
        if alts:
            st.caption("💡 **即納できる代替候補（1タップで在庫確認へ切替）**：")
            a_per = 2 if is_mobile_view else len(alts)
            for ar_s in range(0, len(alts), a_per):
                a_chunk = alts[ar_s:ar_s + a_per]
                acols = st.columns(len(a_chunk))
                for ac_i, alt in enumerate(a_chunk):
                    ai_idx = ar_s + ac_i
                    with acols[ac_i]:
                        if st.button(
                            f"✨ {alt['sku']} (即納{alt['free_qty']:,})",
                            key=f"ai_stk_alt_{act_idx}_{active_sk}_{ai_idx}",
                            use_container_width=True,
                            help=alt["name"],
                        ):
                            st.session_state["_ai_pending_prompt"] = f"{customer_name} {alt['sku']} {info['req_qty']}個いける？".strip()
                            st.session_state["_ai_pending_fresh"] = True
                            st.rerun()

    # 気配り①：色違い・同シリーズ1タップ切替チップ
    sibs = find_same_series_skus(active_sk, all_skus or [], max_items=6)
    if sibs:
        st.caption("🎨 **色違い・同シリーズを1タップで確認**：")
        s_per = 2 if is_mobile_view else min(len(sibs), 6)
        for sr_s in range(0, len(sibs), s_per):
            s_chunk = sibs[sr_s:sr_s + s_per]
            scols = st.columns(len(s_chunk))
            for sc_i, sib_sk in enumerate(s_chunk):
                sib_i = sr_s + sc_i
                with scols[sc_i]:
                    if st.button(
                        f"🔄 {sib_sk}",
                        key=f"ai_stk_sib_{act_idx}_{active_sk}_{sib_i}",
                        use_container_width=True,
                        help=str((jan_title_dict or {}).get(sib_sk, sib_sk)),
                    ):
                        st.session_state["_ai_pending_prompt"] = f"{customer_name} {sib_sk} {info['req_qty']}個いける？".strip()
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

    # 気配り④：1タップ返信文（社外秘マスク済み）＆ 社内確保依頼メモ ＆ 誰の確保か明細（複数ヒット時は全ヒット品番を商品コード付きで一覧表示！）
    cust_reply, int_memo = build_stock_quick_reply_and_internal_memo(
        info, customer_name=customer_name, unit_price=unit_price, staff_name=staff_name
    )
    kakuho_cols_with_sku = ["商品コード", "商品名", "受注日", "受注番号", "得意先名", "担当者", "倉庫", "確保残数", "納入期日", "備考"]
    if yayoi_kakuho_df is not None and not yayoi_kakuho_df.empty and "商品コード" in yayoi_kakuho_df.columns:
        sub_k_raw = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str).isin(skus)].copy()
        if not sub_k_raw.empty:
            def _safe_kakuho_name(r):
                v_raw = r.get("商品名", "")
                if v_raw is not None and not (isinstance(v_raw, float) and pd.isna(v_raw)):
                    s_v = str(v_raw).strip()
                    if s_v and s_v.lower() not in ("nan", "none"):
                        return s_v
                return str((jan_title_dict or {}).get(clean_code_str(r.get("商品コード", "")), ""))

            if "商品名" not in sub_k_raw.columns:
                sub_k_raw["商品名"] = sub_k_raw["商品コード"].map(lambda s: str((jan_title_dict or {}).get(clean_code_str(s), "")))
            else:
                sub_k_raw["商品名"] = sub_k_raw.apply(_safe_kakuho_name, axis=1)
            sort_cols = [c for c in ("商品コード", "受注日", "受注番号") if c in sub_k_raw.columns]
            sort_asc = [True if c == "商品コード" else False for c in sort_cols]
            sub_k_df = sub_k_raw.sort_values(by=sort_cols, ascending=sort_asc).reset_index(drop=True)
            sub_k_df = sub_k_df[[c for c in kakuho_cols_with_sku if c in sub_k_df.columns]]
        else:
            sub_k_df = pd.DataFrame(columns=kakuho_cols_with_sku)
    else:
        sub_k_df = pd.DataFrame(columns=kakuho_cols_with_sku)

    kakuho_tab_lbl = (
        f"🔒 誰の確保か？（全{len(skus)}品番・{len(sub_k_df)}件）" if len(skus) > 1
        else f"🔒 誰の確保か？（{len(sub_k_df)}件）"
    )
    ex1, ex2, ex3 = st.tabs([
        "✉️ お客様返信文（社外秘マスク済）",
        "📌 社内確保依頼メモ",
        kakuho_tab_lbl,
    ])
    with ex1:
        st.code(cust_reply, language="text")
    with ex2:
        st.code(int_memo, language="text")
    with ex3:
        if not sub_k_df.empty:
            if render_universal_table_fn:
                render_universal_table_fn(sub_k_df, max_h=240)
            else:
                st.dataframe(sub_k_df, use_container_width=True, hide_index=True)
        else:
            st.info(f"現在該当品番（{', '.join(skus[:5])}）の弥生・在庫確保明細はありません。")
