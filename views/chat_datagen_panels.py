# -*- coding: utf-8 -*-
"""
見積・価格変更CSV・特価リスト・バイヤー提出用商品提案リストのUIパネル群
(views/quotation_view.py から呼び出して使用)
"""
from datetime import datetime
import hashlib
import math
import re

import pandas as pd
import streamlit as st

from core.chat_datagen import (
    build_bulk_stock_check_df,
    build_buyer_proposal_list_df,
    build_clearance_special_price_df,
    build_price_change_preview_rows,
    generate_buyer_proposal_excel_bytes,
    generate_clearance_excel_bytes,
    lookup_historical_price_guides,
    parse_natural_order_or_price_text,
)
from core.normalizers import _now_jst_safe, clean_num


def _apply_customer_info_to_quote_state(
    selected_comp,
    cust_lookup,
    *,
    k_sel_c,
    k_comp,
    k_person,
    k_post,
    k_addr,
    k_s_comp,
    k_s_person,
    k_s_post,
    k_s_addr,
    k_s_tel,
):
    """特定した取引先の宛先・お届け先情報をセッションへ安全反映する（ウィジェット描画前またはrerun前提）"""
    if not selected_comp:
        return
    if selected_comp in (cust_lookup or {}):
        row_c = cust_lookup[selected_comp]

        def _gv(col_nm):
            v = row_c.get(col_nm, "")
            if v is None or (isinstance(v, float) and math.isnan(v)):
                return ""
            s = str(v).strip()
            return "" if s.lower() == "nan" else s

        sei, mei = _gv("責任者姓"), _gv("責任者名")
        p_name = f"{sei} {mei}".strip()
        if p_name and "様" not in p_name:
            p_name += " 様"
        p_code = _gv("郵便番号").replace(".0", "")
        pref, a1, a2 = _gv("都道府県"), _gv("住所１"), _gv("住所２")
        full_addr = f"{pref}{a1} {a2}".strip()
        tel = _gv("電話番号")
        st.session_state[k_sel_c] = selected_comp
        st.session_state[k_comp] = st.session_state[k_s_comp] = selected_comp
        st.session_state[k_person] = st.session_state[k_s_person] = p_name
        st.session_state[k_post] = st.session_state[k_s_post] = p_code
        st.session_state[k_addr] = st.session_state[k_s_addr] = full_addr
        st.session_state[k_s_tel] = tel
    else:
        st.session_state[k_sel_c] = "（手動入力）"
        st.session_state[k_comp] = st.session_state[k_s_comp] = selected_comp


def render_quote_natural_input_bar(
    *,
    s_key,
    all_calc_codes,
    est_cust_options,
    cust_lookup,
    jan_master_dict,
    jan_title_dict,
    logi_inv_map,
    yayoi_kakuho_map,
    hacchu_master_map,
    excluded_skus,
    norm_comp_fn,
    get_sku_details_fn,
    render_universal_table_fn,
    k_items,
    k_ver,
    current_comp="",
):
    """
    📝 新規見積タブ上部：
    『💬 言葉入力 ＆ メール／LINE丸ごとコピペ → 見積一括セット ＆ 一括在庫チェック』バー
    """
    txt_key = f"quote_nat_txt_{s_key}"
    pending_txt_key = f"_pending_quote_nat_txt_{s_key}"
    if pending_txt_key in st.session_state:
        st.session_state[txt_key] = st.session_state.pop(pending_txt_key)

    with st.container(border=True):
        st.markdown(
            "##### 💬 言葉入力 ＆ メール／LINE「丸ごとコピペ」一括変換"
            "&nbsp;<span style='font-size:12px; color:#0f766e;'>（会社名・品番・数量・単価を自動分解 → 打ち込みゼロで見積セット＆一括在庫チェック）</span>",
            unsafe_allow_html=True,
        )
        raw_txt = st.text_area(
            "メールやLINEの見積・在庫依頼文をそのまま貼り付け、または言葉で入力してください",
            key=txt_key,
            height=96,
            placeholder=(
                "例（メール/LINE丸ごとコピペOK）：\n"
                "株式会社ナスコム様 見積お願いします\n"
                "ABO-2830A 100個\n"
                "ABO-2710A × 50\n"
                "08PK 30個 450円"
            ),
            label_visibility="collapsed",
        )
        c1, c2, c3, c4 = st.columns([1.8, 1.8, 1.1, 0.9])
        with c1:
            btn_set_replace = st.button("⚡ 見積フォームへ一括セット（入替）", type="primary", use_container_width=True, key=f"qnat_set_rep_{s_key}")
        with c2:
            btn_set_append = st.button("➕ 今の明細に追加セット", use_container_width=True, key=f"qnat_set_add_{s_key}")
        with c3:
            btn_stock_chk = st.button("📦 一括在庫チェック", use_container_width=True, key=f"qnat_stk_{s_key}")
        with c4:
            if st.button("クリア", use_container_width=True, key=f"qnat_clr_{s_key}"):
                st.session_state[pending_txt_key] = ""
                st.session_state.pop(f"_qnat_stock_res_{s_key}", None)
                st.session_state.pop(f"_qnat_last_msg_{s_key}", None)
                st.session_state.pop(f"_qnat_variants_{s_key}", None)
                st.rerun()

        if btn_set_replace or btn_set_append or btn_stock_chk:
            parsed = parse_natural_order_or_price_text(
                raw_txt,
                all_skus=all_calc_codes,
                company_candidates=est_cust_options,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=excluded_skus,
                norm_comp_fn=norm_comp_fn,
                mode="quote",
            )
            p_comp = parsed["company"]
            p_items = parsed["items"]
            p_variants = parsed.get("variant_choices") or []
            p_unres = parsed["unresolved_lines"]

            if not p_items and not p_variants:
                st.warning("品番または商品名を読み取れませんでした。品番（例：`ABO-2830A 50個` やカラー選択用の `ABO-08 50個`）を含めてお試しください。")
            else:
                if p_variants:
                    st.session_state[f"_qnat_variants_{s_key}"] = {
                        "company": p_comp,
                        "mode": "stock" if btn_stock_chk else ("replace" if btn_set_replace else "append"),
                        "base_items": list(p_items),
                        "replaced_done": bool(p_items and btn_set_replace),
                        "variants": p_variants,
                        "unresolved": p_unres,
                    }
                else:
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)

                if p_items and btn_stock_chk:
                    stk_df, reply_txt = build_bulk_stock_check_df(
                        p_items,
                        logi_inv_map=logi_inv_map,
                        yayoi_kakuho_map=yayoi_kakuho_map,
                        hacchu_master_map=hacchu_master_map,
                        jan_title_dict=jan_title_dict,
                    )
                    st.session_state[f"_qnat_stock_res_{s_key}"] = {
                        "company": p_comp,
                        "df": stk_df,
                        "reply": reply_txt,
                        "unresolved": p_unres,
                    }
                elif p_items:
                    tgt_comp = p_comp or current_comp
                    new_rows = []
                    for it in p_items:
                        sk = it["sku"]
                        qty_v = max(1, int(it["qty"]))
                        p_name, p_jan, p_price, p_cost, p_min, p_rank = get_sku_details_fn(sk, "AUTO", tgt_comp)
                        if it.get("price") is not None and int(it["price"]) > 0:
                            p_price = int(it["price"])
                            p_rank = "手動入力"
                        tot_v = qty_v * int(p_price)
                        prof_v = tot_v - (qty_v * int(p_cost))
                        new_rows.append({
                            "選択": False,
                            "商品コード": sk,
                            "商品名": p_name,
                            "JANコード": str(p_jan or ""),
                            "最低下代": int(p_min),
                            "適用ランク": p_rank,
                            "数量": qty_v,
                            "見積単価": int(p_price),
                            "合計金額": tot_v,
                            "単価原価": int(p_cost),
                            "粗利額": prof_v,
                            "粗利率": f"{(prof_v / tot_v * 100):.1f}%" if tot_v > 0 else "-",
                        })
                    if p_comp:
                        st.session_state[f"_pending_quote_comp_{s_key}"] = p_comp
                    if btn_set_replace:
                        st.session_state[k_items] = new_rows
                    else:
                        st.session_state[k_items] = list(st.session_state.get(k_items) or []) + new_rows
                    st.session_state[k_ver] = int(st.session_state.get(k_ver, 0)) + 1
                    st.session_state[f"_qnat_last_msg_{s_key}"] = {
                        "count": len(new_rows),
                        "company": p_comp,
                        "unresolved": p_unres,
                    }
                    st.rerun()
                elif p_comp:
                    st.session_state[f"_pending_quote_comp_{s_key}"] = p_comp
                    st.rerun()

        # 🎨 カラー・バリエーション選択パネル（例：ABO-08 → ABO-08PK / ABO-08BL 等を選んで見積・在庫チェックへ追加！）
        var_state = st.session_state.get(f"_qnat_variants_{s_key}")
        if var_state and var_state.get("variants"):
            st.info("🎨 **カラー・バリエーション展開のある商品が見つかりました！** ご希望のカラーを選んでセットしてください（複数色同時選択OK）：")
            chosen_variant_items = []
            for vi, vc in enumerate(var_state["variants"]):
                b_code = vc["base_code"]
                cands = vc["candidates"]
                def_q = max(1, int(vc.get("qty") or 1))
                def_p = vc.get("price")

                def _fmt_var(sk_v):
                    nm_v = str((jan_title_dict or {}).get(sk_v, "") or "")[:24]
                    li_v = (logi_inv_map or {}).get(sk_v, {})
                    raw_av = li_v.get("avail_qty") if (li_v.get("has_avail_col") or li_v.get("avail_qty") is not None) else li_v.get("good_qty", 0)
                    y_v = (yayoi_kakuho_map or {}).get(sk_v, (hacchu_master_map or {}).get(sk_v, {}).get("sheet_yayoi_res", 0))
                    av_v = int(clean_num(raw_av)) - int(clean_num(y_v))
                    stk_s = f"（即納目安:{av_v:,}個）" if logi_inv_map else ""
                    return f"{sk_v} ｜ {nm_v}{stk_s}"

                vc1, vc2 = st.columns([3.0, 1.0])
                with vc1:
                    picked_skus = st.multiselect(
                        f"🎨 `{b_code}` のカラー・仕様を選択（候補 {len(cands)}色）",
                        cands,
                        default=[cands[0]],
                        format_func=_fmt_var,
                        key=f"qnat_var_pick_{s_key}_{vi}_{b_code}",
                    )
                with vc2:
                    picked_qty = st.number_input(
                        f"各色の数量",
                        min_value=1,
                        value=def_q,
                        step=1,
                        key=f"qnat_var_qty_{s_key}_{vi}_{b_code}",
                    )
                for psk in picked_skus:
                    chosen_variant_items.append({"sku": psk, "qty": int(picked_qty), "price": def_p})

            vb1, vb2, vb3 = st.columns([1.8, 1.4, 0.8])
            _do_replace_var = (var_state.get("mode") == "replace") and (not var_state.get("replaced_done"))
            _btn_lbl_var = (
                f"⚡ 選択した {len(chosen_variant_items)}色 を見積フォームへセット（入替）"
                if _do_replace_var
                else f"⚡ 選択した {len(chosen_variant_items)}色 を見積フォームへ追加セット"
            )
            with vb1:
                if st.button(_btn_lbl_var, type="primary", use_container_width=True, key=f"qnat_var_apply_{s_key}", disabled=not chosen_variant_items):
                    tgt_c_v = var_state.get("company") or current_comp
                    add_rows = []
                    for vit in chosen_variant_items:
                        sk = vit["sku"]
                        qv = max(1, int(vit["qty"]))
                        pn, pj, pp, pc, pm, pr = get_sku_details_fn(sk, "AUTO", tgt_c_v)
                        if vit.get("price") is not None and int(vit["price"]) > 0:
                            pp = int(vit["price"])
                            pr = "手動入力"
                        tv = qv * int(pp)
                        pf = tv - (qv * int(pc))
                        add_rows.append({
                            "選択": False, "商品コード": sk, "商品名": pn, "JANコード": str(pj or ""),
                            "最低下代": int(pm), "適用ランク": pr, "数量": qv, "見積単価": int(pp),
                            "合計金額": tv, "単価原価": int(pc), "粗利額": pf,
                            "粗利率": f"{(pf / tv * 100):.1f}%" if tv > 0 else "-",
                        })
                    if var_state.get("company"):
                        st.session_state[f"_pending_quote_comp_{s_key}"] = var_state["company"]
                    if _do_replace_var:
                        st.session_state[k_items] = add_rows
                    else:
                        st.session_state[k_items] = list(st.session_state.get(k_items) or []) + add_rows
                    st.session_state[k_ver] = int(st.session_state.get(k_ver, 0)) + 1
                    st.session_state[f"_qnat_last_msg_{s_key}"] = {"count": len(add_rows), "company": var_state.get("company", ""), "unresolved": []}
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)
                    st.rerun()
            with vb2:
                if st.button("📦 選択カラーを一括在庫チェック", use_container_width=True, key=f"qnat_var_stk_{s_key}", disabled=not chosen_variant_items):
                    combined_stk_items = list(var_state.get("base_items") or []) + list(chosen_variant_items)
                    stk_df_v, rep_v = build_bulk_stock_check_df(
                        combined_stk_items,
                        logi_inv_map=logi_inv_map,
                        yayoi_kakuho_map=yayoi_kakuho_map,
                        hacchu_master_map=hacchu_master_map,
                        jan_title_dict=jan_title_dict,
                    )
                    st.session_state[f"_qnat_stock_res_{s_key}"] = {"company": var_state.get("company", ""), "df": stk_df_v, "reply": rep_v, "unresolved": var_state.get("unresolved") or []}
            with vb3:
                if st.button("閉じる", use_container_width=True, key=f"qnat_var_close_{s_key}"):
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)
                    st.rerun()

        last_msg = st.session_state.get(f"_qnat_last_msg_{s_key}")
        if last_msg:
            comp_note = f" ／ 提出先：**{last_msg['company']}** を自動セット" if last_msg.get("company") else ""
            st.success(f"✅ **{last_msg['count']} 品目** を下の見積リストへ自動セットしました！{comp_note}")
            if last_msg.get("unresolved"):
                st.warning("⚠️ 読み取れなかった行（手動でご確認ください）：" + " / ".join(last_msg["unresolved"][:5]))

        stk_res = st.session_state.get(f"_qnat_stock_res_{s_key}")
        if stk_res and isinstance(stk_res.get("df"), pd.DataFrame) and not stk_res["df"].empty:
            st.markdown("###### 📦 一括在庫チェック結果（即納・青山/名古屋別・未検品・弥生確保・次回入荷）")
            if render_universal_table_fn:
                render_universal_table_fn(stk_res["df"], max_h=300)
            else:
                st.dataframe(stk_res["df"], use_container_width=True, hide_index=True)
            with st.expander("✉️ お客様への回答テキスト（社外秘マスク済み・コピー用）", expanded=False):
                st.code(stk_res["reply"], language="text")
            if stk_res.get("unresolved"):
                st.warning("⚠️ 在庫チェックで品番特定できなかった行：" + " / ".join(stk_res["unresolved"][:5]))


def render_parent_sku_color_replace_panel(
    *,
    s_key,
    target_comp,
    updated_records,
    all_calc_codes,
    jan_master_dict,
    jan_title_dict,
    logi_inv_map,
    yayoi_kakuho_map,
    get_sku_details_fn,
    k_items,
    k_ver,
    is_lot_mode=False,
    resolve_lot_price_fn=None,
):
    """
    見積表・価格変更CSV表の中に「JANなしの親品番（例：ADS-001 / ABO-08）」が入っている場合、
    その場でカラー・仕様品番（例：ADS-001BK/WH、ABO-08PK/BL 等）を選んで1クリック置換できるパネル。
    """
    from core.chat_datagen import _strict_prefix_match

    jmap = jan_master_dict or {}
    parent_hits = []
    for r_idx, rec in enumerate(updated_records or []):
        sk = str(rec.get("商品コード", "")).strip()
        if not sk or str(jmap.get(sk, "") or "").strip():
            continue
        sk_up = sk.upper()
        children = sorted({
            c for c in (all_calc_codes or [])
            if c != sk and _strict_prefix_match(str(c).upper(), sk_up)
        })
        if len(children) >= 1:
            parent_hits.append((r_idx, sk, max(1, int(clean_num(rec.get("数量", 1)))), children, rec))

    if not parent_hits:
        return

    mode_pfx = "lot" if is_lot_mode else "quote"
    with st.container(border=True):
        st.markdown(
            f"###### 🎨 カラー未選択（JAN無し）の親品番が {len(parent_hits)} 件あります（`{', '.join(p[1] for p in parent_hits)}`）"
            " — ここでカラーを選んで正式品番へ置き換えられます"
        )
        replace_map = {}
        for p_idx, (r_idx, p_sk, p_qty, children, orig_rec) in enumerate(parent_hits):
            def _fmt_c(sk_c):
                nm_c = str((jan_title_dict or {}).get(sk_c, "") or "")[:24]
                li_c = (logi_inv_map or {}).get(sk_c, {})
                raw_av = li_c.get("avail_qty") if (li_c.get("has_avail_col") or li_c.get("avail_qty") is not None) else li_c.get("good_qty", 0)
                av_c = int(clean_num(raw_av)) - int(clean_num((yayoi_kakuho_map or {}).get(sk_c, 0)))
                return f"{sk_c} ｜ {nm_c}（即納目安:{av_c:,}個）" if logi_inv_map else f"{sk_c} ｜ {nm_c}"

            lbl_hint = f"（登録単価 ¥{int(clean_num(orig_rec.get('登録単価', 0))):,}）" if is_lot_mode else f"（数量 {p_qty}個）"
            sel_cs = st.multiselect(
                f"🎨 `{p_sk}`{lbl_hint} をどのカラー品番に置き換えますか？（複数色選択OK）",
                children,
                default=children if is_lot_mode else [children[0]],
                format_func=_fmt_c,
                key=f"{mode_pfx}_parent_rep_{s_key}_{p_idx}_{p_sk}",
            )
            if sel_cs:
                replace_map[r_idx] = (p_qty, sel_cs, orig_rec)

        if replace_map and st.button("⚡ 選択したカラー品番へ一括置き換え", type="primary", use_container_width=True, key=f"{mode_pfx}_parent_rep_go_{s_key}"):
            new_all = []
            for idx_o, rec_o in enumerate(st.session_state.get(k_items) or []):
                if idx_o in replace_map:
                    pq_v, c_skus, orig_r = replace_map[idx_o]
                    for c_sk in c_skus:
                        pn, pj, pp, pc, pm, pr = get_sku_details_fn(c_sk, "AUTO", target_comp)
                        if is_lot_mode:
                            man_p = int(clean_num(orig_r.get("登録単価", 0)))
                            use_p = man_p if (man_p > 0 and man_p != 99999) else int(pp)
                            cur_lot_p = int(clean_num(resolve_lot_price_fn(target_comp, c_sk))) if resolve_lot_price_fn else 0
                            reg_t = "更新 (u)" if cur_lot_p > 0 else "新規 (n)"
                            u_pf = use_p - int(pc)
                            new_all.append({
                                "選択": False, "登録区分": reg_t, "商品コード": c_sk, "商品名": pn,
                                "最低下代": int(pm), "適用ランク": "手動入力" if (man_p > 0 and man_p != 99999) else pr,
                                "登録単価": use_p, "単価原価": int(pc), "粗利額": u_pf,
                                "粗利率": f"{(u_pf / use_p * 100):.1f}%" if use_p > 0 else "-",
                            })
                        else:
                            tv = pq_v * int(pp)
                            pf = tv - (pq_v * int(pc))
                            new_all.append({
                                "選択": False, "商品コード": c_sk, "商品名": pn, "JANコード": str(pj or ""),
                                "最低下代": int(pm), "適用ランク": pr, "数量": pq_v, "見積単価": int(pp),
                                "合計金額": tv, "単価原価": int(pc), "粗利額": pf,
                                "粗利率": f"{(pf / tv * 100):.1f}%" if tv > 0 else "-",
                            })
                else:
                    new_all.append(rec_o)
            st.session_state[k_items] = new_all
            st.session_state[k_ver] = int(st.session_state.get(k_ver, 0)) + 1
            st.toast("✅ 選択したカラー品番へ置き換えました！")
            st.rerun()


def render_unregistered_99999_price_guide(
    *,
    s_key,
    target_comp,
    unreg_skus,
    saved_estimates,
    df,
    cost_master_dict,
    member_default_min_map,
    norm_comp_fn,
    k_items,
    k_ver,
    render_universal_table_fn=None,
    unregistered_price=99999,
):
    """
    見積で『登録無し (¥99,999)』になった行に対し、
    過去見積単価（saved_estimates）＆過去売上単価を参考表示し、1クリック採用できるパネル。
    """
    if not unreg_skus:
        return
    guides = lookup_historical_price_guides(
        target_comp,
        unreg_skus,
        saved_estimates=saved_estimates,
        df=df,
        cost_master_dict=cost_master_dict,
        member_default_min_map=member_default_min_map,
        norm_comp_fn=norm_comp_fn,
        unregistered_price=unregistered_price,
    )
    if not guides:
        return

    with st.container(border=True):
        h1, h2 = st.columns([2.6, 1.4])
        with h1:
            st.markdown(f"###### 💡 `¥99,999` 未登録品（{len(guides)}品目）の過去見積・過去売上 参考単価ガイド")
        adoptable = {g["商品コード"]: int(g["推奨参考単価"]) for g in guides if int(g.get("推奨参考単価", 0)) > 0}
        with h2:
            if adoptable and st.button(
                f"⚡ 推奨参考単価を全{len(adoptable)}品目へ一括採用",
                type="primary",
                use_container_width=True,
                key=f"adopt_all_hist_99999_{s_key}",
            ):
                for itm in st.session_state.get(k_items, []):
                    sk_i = str(itm.get("商品コード", "")).strip()
                    if sk_i in adoptable and (itm.get("適用ランク") == "登録無し" or int(clean_num(itm.get("見積単価", 0))) == int(unregistered_price)):
                        new_p = adoptable[sk_i]
                        q_i = max(1, int(clean_num(itm.get("数量", 1))))
                        c_i = int(clean_num(itm.get("単価原価", 0)))
                        tot_i = q_i * new_p
                        prof_i = tot_i - (q_i * c_i)
                        itm["適用ランク"] = "手動入力"
                        itm["見積単価"] = new_p
                        itm["合計金額"] = tot_i
                        itm["粗利額"] = prof_i
                        itm["粗利率"] = f"{(prof_i / tot_i * 100):.1f}%" if tot_i > 0 else "-"
                st.session_state[k_ver] = int(st.session_state.get(k_ver, 0)) + 1
                st.toast(f"✅ {len(adoptable)}品目の過去参考単価を採用しました！")
                st.rerun()

        g_df = pd.DataFrame(guides)
        if render_universal_table_fn:
            render_universal_table_fn(g_df, max_h=220)
        else:
            st.dataframe(g_df, use_container_width=True, hide_index=True)

        # 個別1クリック採用ボタン（最大6件）
        ind_list = [g for g in guides if int(g.get("推奨参考単価", 0)) > 0][:6]
        if ind_list:
            bcols = st.columns(min(len(ind_list), 3))
            for idx_b, g in enumerate(ind_list):
                sk_b = g["商品コード"]
                pr_b = int(g["推奨参考単価"])
                with bcols[idx_b % 3]:
                    if st.button(f"▶ {sk_b} に ¥{pr_b:,} を採用", key=f"adopt_one_99999_{s_key}_{sk_b}_{idx_b}", use_container_width=True):
                        for itm in st.session_state.get(k_items, []):
                            if str(itm.get("商品コード", "")).strip() == sk_b:
                                q_i = max(1, int(clean_num(itm.get("数量", 1))))
                                c_i = int(clean_num(itm.get("単価原価", 0)))
                                tot_i = q_i * pr_b
                                prof_i = tot_i - (q_i * c_i)
                                itm["適用ランク"] = "手動入力"
                                itm["見積単価"] = pr_b
                                itm["合計金額"] = tot_i
                                itm["粗利額"] = prof_i
                                itm["粗利率"] = f"{(prof_i / tot_i * 100):.1f}%" if tot_i > 0 else "-"
                        st.session_state[k_ver] = int(st.session_state.get(k_ver, 0)) + 1
                        st.rerun()


def render_lotmember_natural_input_bar(
    *,
    s_key,
    sel_lot_comp,
    grp_comp_list,
    all_calc_codes,
    jan_master_dict,
    jan_title_dict,
    member_cust_sku_map,
    cost_master_dict,
    member_default_min_map,
    excluded_skus,
    norm_comp_fn,
    resolve_lot_price_fn,
    resolve_sku_details_fn=None,
    render_universal_table_fn=None,
    lot_items_key="",
    lot_ver_key="",
):
    """
    🏷️ 加盟店価格登録CSVタブ上部：
    『💬 言葉入力＆コピペで価格変更CSV一括セット（新規n/更新u自動判定＋原価割れ・±30%桁ミス警告）』バー
    """
    txt_key = f"lot_nat_txt_{s_key}"
    pending_lot_txt_key = f"_pending_lot_nat_txt_{s_key}"
    if pending_lot_txt_key in st.session_state:
        st.session_state[txt_key] = st.session_state.pop(pending_lot_txt_key)
    prev_key = f"_lot_nat_preview_{s_key}"

    with st.container(border=True):
        st.markdown(
            "##### 💬 言葉入力 ＆ コピペで価格変更CSV一括作成"
            "&nbsp;<span style='font-size:12px; color:#2563eb;'>（新規n / 更新u 自動判定・新旧ビフォーアフター・原価割れ＆±30%桁ミス警告付き）</span>",
            unsafe_allow_html=True,
        )
        raw_txt = st.text_area(
            "会社名・品番・新しい単価を言葉またはコピペで入力",
            key=txt_key,
            height=82,
            placeholder=(
                "例：株式会社ナスコム ABO-2830Aを1200円、ABO-2710Aを480円に変更\n"
                "（複数行コピペもOK：品番 と 新単価 を並べて貼り付け）"
            ),
            label_visibility="collapsed",
        )
        b1, b2, b3 = st.columns([1.8, 1.8, 0.9])
        with b1:
            btn_preview = st.button("🔍 変更内容をチェック（n/u判定・桁ミス確認）", type="primary", use_container_width=True, key=f"lot_nat_chk_{s_key}")
        with b2:
            btn_direct = st.button("⚡ チェックしてそのまま下の表へ反映", use_container_width=True, key=f"lot_nat_go_{s_key}")
        with b3:
            if st.button("クリア", use_container_width=True, key=f"lot_nat_clr_{s_key}"):
                st.session_state[pending_lot_txt_key] = ""
                st.session_state.pop(prev_key, None)
                st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
                st.rerun()

        if btn_preview or btn_direct:
            parsed = parse_natural_order_or_price_text(
                raw_txt,
                all_skus=all_calc_codes,
                company_candidates=grp_comp_list,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=excluded_skus,
                norm_comp_fn=norm_comp_fn,
                mode="price",
            )
            tgt_comp = parsed["company"] or sel_lot_comp
            p_items = parsed["items"]
            p_vars_lot = parsed.get("variant_choices") or []
            if not p_items and not p_vars_lot:
                st.warning("品番と単価を読み取れませんでした。例：`株式会社ナスコム ABO-2830Aを1200円に変更`")
            else:
                if p_vars_lot:
                    st.session_state[f"_lot_nat_variants_{s_key}"] = {
                        "company": tgt_comp,
                        "base_items": list(p_items),
                        "variants": p_vars_lot,
                        "unresolved": parsed["unresolved_lines"],
                    }
                else:
                    st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
                if p_items:
                    prev_df, lot_recs, warn_cnt = build_price_change_preview_rows(
                        tgt_comp,
                        p_items,
                        member_cust_sku_map=member_cust_sku_map,
                        cost_master_dict=cost_master_dict,
                        member_default_min_map=member_default_min_map,
                        jan_title_dict=jan_title_dict,
                        resolve_lot_price_fn=resolve_lot_price_fn,
                        resolve_sku_details_fn=resolve_sku_details_fn,
                        norm_comp_fn=norm_comp_fn,
                    )
                    st.session_state[prev_key] = {
                        "company": tgt_comp,
                        "preview_df": prev_df,
                        "records": lot_recs,
                        "warn_cnt": warn_cnt,
                        "unresolved": parsed["unresolved_lines"],
                    }
                    if btn_direct and not p_vars_lot:
                        if tgt_comp and tgt_comp in grp_comp_list:
                            st.session_state[f"_pending_lot_comp_{s_key}"] = tgt_comp
                        st.session_state[lot_items_key] = lot_recs
                        st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1
                        st.toast(f"✅ {tgt_comp} 向けに {len(lot_recs)}品目を反映しました（要確認 {warn_cnt}件）")
                        st.rerun()

        # 🎨 価格変更CSVのカラー選択パネル（例：ABO-08を450円に変更 → 対象カラーを選択！）
        lot_var_st = st.session_state.get(f"_lot_nat_variants_{s_key}")
        if lot_var_st and lot_var_st.get("variants"):
            st.info("🎨 **カラー展開のある品番が指定されました！** 価格変更を適用するカラーを選択してください（全色まとめもOK）：")
            picked_lot_items = []
            for lvi, lvc in enumerate(lot_var_st["variants"]):
                b_cd = lvc["base_code"]
                lcands = lvc["candidates"]
                lp_val = lvc.get("price")
                sel_lc = st.multiselect(
                    f"🎨 `{b_cd}` の対象カラー（指定単価：{f'¥{lp_val:,}' if lp_val else '未指定'}）",
                    lcands,
                    default=lcands,
                    format_func=lambda sk_l: f"{sk_l} ｜ {str((jan_title_dict or {}).get(sk_l, ''))[:24]}",
                    key=f"lot_var_pick_{s_key}_{lvi}_{b_cd}",
                )
                for sl_sk in sel_lc:
                    picked_lot_items.append({"sku": sl_sk, "price": lp_val})
            lvb1, lvb2 = st.columns([2.4, 1.0])
            with lvb1:
                if st.button(f"🔍 選択した {len(picked_lot_items)}色 の価格変更をチェック", type="primary", use_container_width=True, key=f"lot_var_go_{s_key}", disabled=not picked_lot_items):
                    tc_l = lot_var_st.get("company") or sel_lot_comp
                    combined_lot_items = list(lot_var_st.get("base_items") or []) + list(picked_lot_items)
                    p_df_v, l_recs_v, w_cnt_v = build_price_change_preview_rows(
                        tc_l, combined_lot_items,
                        member_cust_sku_map=member_cust_sku_map, cost_master_dict=cost_master_dict,
                        member_default_min_map=member_default_min_map, jan_title_dict=jan_title_dict,
                        resolve_lot_price_fn=resolve_lot_price_fn, resolve_sku_details_fn=resolve_sku_details_fn,
                        norm_comp_fn=norm_comp_fn,
                    )
                    st.session_state[prev_key] = {"company": tc_l, "preview_df": p_df_v, "records": l_recs_v, "warn_cnt": w_cnt_v, "unresolved": lot_var_st.get("unresolved") or []}
                    st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
                    st.rerun()
            with lvb2:
                if st.button("閉じる", use_container_width=True, key=f"lot_var_clr_{s_key}"):
                    st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
                    st.rerun()

        prev_obj = st.session_state.get(prev_key)
        if prev_obj and isinstance(prev_obj.get("preview_df"), pd.DataFrame) and not prev_obj["preview_df"].empty:
            p_comp = prev_obj["company"]
            w_cnt = int(prev_obj.get("warn_cnt", 0))
            if w_cnt > 0:
                st.error(f"🚨 **安全アラートが {w_cnt} 件あります！**（原価割れ・±30%以上の桁ミス疑い等）下のビフォーアフターを確認してください。")
            else:
                st.success(f"✅ **{p_comp}** 向け {len(prev_obj['records'])}品目：原価割れ・桁ミスなし（`新規 n / 更新 u` 自動判定済み）")

            if render_universal_table_fn:
                render_universal_table_fn(prev_obj["preview_df"], max_h=240)
            else:
                st.dataframe(prev_obj["preview_df"], use_container_width=True, hide_index=True)

            if prev_obj.get("unresolved"):
                st.warning("⚠️ 読み取れなかった行：" + " / ".join(prev_obj["unresolved"][:5]))

            ac1, ac2 = st.columns([2.0, 2.0])
            with ac1:
                if st.button(f"📥 この {len(prev_obj['records'])}品目 を下のCSV表へ反映（入替）", type="primary", use_container_width=True, key=f"lot_apply_rep_{s_key}"):
                    if p_comp and p_comp in grp_comp_list:
                        st.session_state[f"_pending_lot_comp_{s_key}"] = p_comp
                    st.session_state[lot_items_key] = list(prev_obj["records"])
                    st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1
                    st.rerun()
            with ac2:
                if st.button("➕ 下のCSV表へ追記", use_container_width=True, key=f"lot_apply_add_{s_key}"):
                    if p_comp and p_comp in grp_comp_list:
                        st.session_state[f"_pending_lot_comp_{s_key}"] = p_comp
                    st.session_state[lot_items_key] = list(st.session_state.get(lot_items_key) or []) + list(prev_obj["records"])
                    st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1
                    st.rerun()


def render_clearance_and_proposal_studio(
    *,
    s_key,
    est_staff,
    df,
    max_date,
    all_calc_codes,
    est_cust_options,
    grp_comp_list,
    member_group_master_dict,
    cost_master_dict,
    jan_master_dict,
    jan_title_dict,
    jan_std_price_dict,
    member_cust_sku_map,
    member_default_min_map,
    lotmember_sku_meta_dict,
    logi_inv_map,
    yayoi_kakuho_map,
    hacchu_master_map,
    excluded_skus,
    norm_comp_fn,
    lookup_group_info_by_comp,
    resolve_lot_price_fn,
    get_sku_details_fn,
    create_lotmember_csv_bytes_fn,
    render_universal_table_fn,
    lot_items_key,
    lot_ver_key,
):
    """
    🏷️ 特価リスト（処分品・3ヶ月不動在庫）＆ 📊 バイヤー提出用商品提案リスト（原価自動カット）スタジオ
    """
    today_fn = _now_jst_safe().strftime("%Y%m%d")
    sub_t1, sub_t2 = st.tabs([
        "🏷️ 処分品＆3ヶ月不動在庫「特価リストExcel＆特価CSV」一括作成",
        "📊 バイヤー提出用「商品提案リストExcel（原価自動カット）」（試作）",
    ])

    # =========================================================================
    # サブタブ1：🏷️ 処分品 ＆ 3ヶ月以上不動在庫（新商品除く）特価リスト一括作成
    # =========================================================================
    with sub_t1:
        st.markdown(
            f"##### 🏷️ 処分品 ＆ 3ヶ月以上不動在庫（新商品除く）特価リスト一括作成 "
            f"&nbsp;<span style='font-size:13px; color:#dc2626;'>［作業担当: {est_staff}］</span>",
            unsafe_allow_html=True,
        )
        fc1, fc2, fc3, fc4 = st.columns([1.1, 1.3, 1.2, 1.4])
        with fc1:
            inc_disc = st.checkbox("🔴 処分品を含める", value=True, key=f"clr_inc_disc_{s_key}")
            inc_stag = st.checkbox("🟠 3ヶ月不動在庫を含める", value=True, key=f"clr_inc_stag_{s_key}")
        with fc2:
            stag_days = st.selectbox("不動判定期間（出荷ゼロ）", [90, 120, 180], index=0, format_func=lambda d: f"直近 {d}日（約{d//30}ヶ月）出荷0", key=f"clr_stag_d_{s_key}")
            inc_never = st.checkbox("過去売上履歴ゼロ品も含める（通常OFF：新商品保護）", value=False, key=f"clr_inc_never_{s_key}")
        with fc3:
            p_mode_lbl = st.selectbox(
                "💰 特価計算ルール（1発算出）",
                ["利益率を指定して算出", "最低下代と同一", "原価トントン（在庫現金化）", "最低下代から割引(%)"],
                index=0,
                key=f"clr_pmode_{s_key}",
            )
        with fc4:
            if p_mode_lbl == "利益率を指定して算出":
                tgt_mgn = st.number_input("目標利益率（%）", min_value=0.0, max_value=60.0, value=10.0, step=5.0, key=f"clr_mgn_{s_key}")
                disc_pct = 20.0
                p_mode = "margin"
            elif p_mode_lbl == "最低下代から割引(%)":
                disc_pct = st.number_input("最低下代からの割引率（%）", min_value=5.0, max_value=70.0, value=20.0, step=5.0, key=f"clr_disc_{s_key}")
                tgt_mgn = 10.0
                p_mode = "discount_pct"
            elif p_mode_lbl == "最低下代と同一":
                tgt_mgn, disc_pct, p_mode = 10.0, 0.0, "min_wholesale"
            else:
                tgt_mgn, disc_pct, p_mode = 0.0, 0.0, "breakeven"

        clr_df = build_clearance_special_price_df(
            df,
            max_date=max_date,
            logi_inv_map=logi_inv_map,
            yayoi_kakuho_map=yayoi_kakuho_map,
            hacchu_master_map=hacchu_master_map,
            cost_master_dict=cost_master_dict,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            jan_std_price_dict=jan_std_price_dict,
            member_default_min_map=member_default_min_map,
            pricing_mode=p_mode,
            target_margin_pct=tgt_mgn,
            discount_pct=disc_pct,
            stagnant_days=stag_days,
            include_never_sold=inc_never,
            include_discontinued=inc_disc,
            include_stagnant=inc_stag,
        )

        if clr_df.empty:
            st.info("該当する処分品・不動在庫はありません（在庫マスタ未読込または条件に一致する在庫がありません）。")
        else:
            kw_clr = st.text_input("🔍 品番・商品名で絞り込み（任意）", placeholder="例: ABO- / ライト / トイレ...", key=f"clr_kw_{s_key}")
            if kw_clr and kw_clr.strip():
                kw_s = kw_clr.strip()
                clr_df = clr_df[
                    clr_df["商品コード"].str.contains(kw_s, case=False, na=False)
                    | clr_df["商品名"].str.contains(kw_s, case=False, na=False)
                ].reset_index(drop=True)

            st.caption("👇 **「採用」チェック** と **「特価単価」** は表の中で直接手動修正できます（在庫原価金額が大きい順に並んでいます）。")
            _clr_sku_hash = hashlib.md5(",".join(clr_df["商品コード"].head(300).astype(str).tolist()).encode("utf-8")).hexdigest()[:8]
            ed_sig = f"{p_mode}_{tgt_mgn}_{disc_pct}_{stag_days}_{inc_disc}_{inc_stag}_{inc_never}_{_clr_sku_hash}"
            edited_clr = st.data_editor(
                clr_df.head(300),
                column_config={
                    "採用": st.column_config.CheckboxColumn("採用", default=True, width="small"),
                    "対象区分": st.column_config.TextColumn("区分", disabled=True, width="small"),
                    "商品コード": st.column_config.TextColumn("商品コード", disabled=True, width="small"),
                    "商品名": st.column_config.TextColumn("商品名", disabled=True, width="medium"),
                    "JANコード": st.column_config.TextColumn("JAN", disabled=True, width="small"),
                    "参考上代": st.column_config.NumberColumn("上代", disabled=True, format="¥%d"),
                    "最低下代": st.column_config.NumberColumn("最低下代", disabled=True, format="¥%d"),
                    "有効在庫数": st.column_config.NumberColumn("有効在庫", disabled=True, format="%d"),
                    "単価原価": st.column_config.NumberColumn("原価", disabled=True, format="¥%d"),
                    "在庫原価金額": st.column_config.NumberColumn("在庫原価額", disabled=True, format="¥%d"),
                    "特価単価": st.column_config.NumberColumn("✏️ 特価単価(税抜)", min_value=0, step=10, format="¥%d"),
                    "回収見込額": st.column_config.NumberColumn("回収見込", disabled=True, format="¥%d"),
                    "見込粗利額": st.column_config.NumberColumn("見込粗利", disabled=True, format="¥%d"),
                    "見込粗利率": st.column_config.TextColumn("粗利率", disabled=True),
                    "原価判定": st.column_config.TextColumn("判定", disabled=True),
                    "最終売上日": st.column_config.TextColumn("最終売上日", disabled=True),
                    "過去購入先（提案候補）": st.column_config.TextColumn("過去購入先", disabled=True, width="medium"),
                },
                use_container_width=True,
                hide_index=True,
                key=f"clr_editor_{s_key}_{ed_sig}",
            )

            # 手動修正後の回収見込・粗利・原価割れを再集計
            sel_clr = edited_clr[edited_clr["採用"] == True].copy()
            if not sel_clr.empty:
                sel_clr["特価単価"] = sel_clr["特価単価"].apply(lambda x: int(clean_num(x)))
                sel_clr["回収見込額"] = sel_clr["有効在庫数"] * sel_clr["特価単価"]
                sel_clr["見込粗利額"] = sel_clr["回収見込額"] - sel_clr["在庫原価金額"]
                loss_cnt = int(((sel_clr["単価原価"] > 0) & (sel_clr["特価単価"] < sel_clr["単価原価"])).sum())
                tot_inv_cost = int(sel_clr["在庫原価金額"].sum())
                tot_recover = int(sel_clr["回収見込額"].sum())
                tot_prof = int(sel_clr["見込粗利額"].sum())
                tot_mgn = (tot_prof / tot_recover * 100.0) if tot_recover > 0 else 0.0

                if loss_cnt > 0:
                    st.error(f"🚨 **原価割れの商品が {loss_cnt} 品目あります！** そのまま現金化するか、上の表で特価単価を修正してください。")

                st.markdown(
                    f"<div class='total-card' style='margin:8px 0;'>"
                    f"<b>採用品目:</b> <span style='color:#1a73e8; font-weight:bold;'>{len(sel_clr):,} 品番</span>（計 {int(sel_clr['有効在庫数'].sum()):,}個） &nbsp;|&nbsp; "
                    f"<b>在庫原価総額:</b> ¥{tot_inv_cost:,} &nbsp;|&nbsp; "
                    f"<b>回収キャッシュ見込:</b> <span style='color:#0f766e; font-size:16px; font-weight:bold;'>¥{tot_recover:,}</span> &nbsp;|&nbsp; "
                    f"<b>見込粗利総額:</b> <span style='color:{'#dc2626' if tot_prof < 0 else '#188038'}; font-size:16px; font-weight:bold;'>¥{tot_prof:+,}</span>（粗利率 {tot_mgn:.1f}%）"
                    f"</div>",
                    unsafe_allow_html=True,
                )

                out_c1, out_c2 = st.columns(2)
                with out_c1:
                    st.markdown("###### ① 社外配布用『特価セールご案内Excel』（原価・粗利・他社名 自動カット）")
                    ex_cust_name = st.text_input("表紙の宛先会社名（空欄なら共通版）", placeholder="例: 株式会社ナスコム", key=f"clr_ex_cust_{s_key}")
                    ex_bytes = generate_clearance_excel_bytes(
                        sel_clr,
                        title_text="在庫限り 特価セールのご案内",
                        customer_name=ex_cust_name.strip(),
                        include_std_price=True,
                    )
                    st.download_button(
                        f"📥 社外配布用 特価セールExcelを保存（{len(sel_clr)}品目）",
                        data=ex_bytes,
                        file_name=f"特価セールのご案内_{today_fn}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                        key=f"clr_dl_xlsx_{s_key}",
                    )
                with out_c2:
                    st.markdown("###### ② 特定得意先向け『特価 item_class_lotmember.csv』（n/u 自動判定）")
                    csv_comp = st.selectbox(
                        "CSV登録対象の得意先を選択",
                        grp_comp_list if grp_comp_list else ["（マスタ未検出）"],
                        key=f"clr_csv_comp_{s_key}",
                    )
                    g_inf = lookup_group_info_by_comp(csv_comp, member_group_master_dict)
                    clr_parsed_for_csv = [
                        {"sku": str(r["商品コード"]), "price": int(r["特価単価"])}
                        for _, r in sel_clr.iterrows()
                        if int(r["特価単価"]) > 0
                    ]
                    zero_p_cnt = len(sel_clr) - len(clr_parsed_for_csv)
                    if zero_p_cnt > 0:
                        st.warning(f"⚠️ 特価単価が ¥0 の {zero_p_cnt} 品目は誤登録防止のためCSV出力対象から除外しました（上の表で単価を入力すると出力されます）。")
                    _, clr_lot_recs, _ = build_price_change_preview_rows(
                        csv_comp,
                        clr_parsed_for_csv,
                        member_cust_sku_map=member_cust_sku_map,
                        cost_master_dict=cost_master_dict,
                        member_default_min_map=member_default_min_map,
                        jan_title_dict=jan_title_dict,
                        resolve_lot_price_fn=resolve_lot_price_fn,
                        resolve_sku_details_fn=get_sku_details_fn,
                        norm_comp_fn=norm_comp_fn,
                    )
                    clr_csv_bytes = create_lotmember_csv_bytes_fn(
                        clr_lot_recs, g_inf.get("group_no", ""), g_inf.get("member_code", ""), lotmember_sku_meta_dict
                    )
                    cb_a, cb_b = st.columns(2)
                    with cb_a:
                        st.download_button(
                            f"📥 特価CSVを直接DL（{len(clr_lot_recs)}品目）",
                            data=clr_csv_bytes,
                            file_name=f"item_class_lotmember_特価_{today_fn}.csv",
                            mime="text/csv",
                            use_container_width=True,
                            key=f"clr_dl_csv_{s_key}",
                        )
                    with cb_b:
                        if st.button("🏷️ 価格登録CSVタブへ転送", use_container_width=True, key=f"clr_send_lot_{s_key}"):
                            if csv_comp in grp_comp_list:
                                st.session_state[f"_pending_lot_comp_{s_key}"] = csv_comp
                            st.session_state[lot_items_key] = clr_lot_recs
                            st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1
                            st.session_state["_pending_est_active_tab_v3"] = "🏷️ 加盟店価格登録CSV作成（item_class_lotmember）"
                            st.rerun()

    # =========================================================================
    # サブタブ2：📊 バイヤー提出用「商品提案リストExcel（原価自動カット）」（試作）
    # =========================================================================
    with sub_t2:
        st.markdown(
            "##### 📊 バイヤー提出用『商品提案リストExcel（自社原価・粗利 完全自動カット）』"
            "&nbsp;<span style='font-size:12px; color:#0f766e;'>［試作テスト版］</span>",
            unsafe_allow_html=True,
        )
        bp1, bp2 = st.columns([1.8, 2.2])
        with bp1:
            bp_comp = st.selectbox(
                "🏢 提出先の得意先名（御社確定下代を自動計算）",
                est_cust_options,
                key=f"bp_comp_{s_key}",
            )
            bp_comp_clean = "" if bp_comp == "（手動入力）" else bp_comp
        with bp2:
            bp_kw = st.text_input(
                "🔍 提案したいカテゴリ・商品名・品番を入力（スペース区切り／品番複数OK）",
                placeholder="例: 緊急トイレ / 電池チェッカー / ABO-2830A ABO-2710A",
                key=f"bp_kw_{s_key}",
            )

        bp_b1, bp_b2 = st.columns([1.5, 1.5])
        with bp_b1:
            btn_bp_search = st.button("🔍 キーワード・品番から抽出", type="primary", use_container_width=True, key=f"bp_go_kw_{s_key}")
        with bp_b2:
            btn_bp_unprop = st.button("💡 この会社の『未導入×在庫あり売れ筋TOP20』を自動抽出", use_container_width=True, key=f"bp_go_unprop_{s_key}", disabled=not bp_comp_clean)

        bp_skus_key = f"_bp_target_skus_{s_key}"
        if btn_bp_search and bp_kw.strip():
            # 1) まず品番・コピペ解析
            p_res = parse_natural_order_or_price_text(
                bp_kw,
                all_skus=all_calc_codes,
                company_candidates=est_cust_options,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=excluded_skus,
                norm_comp_fn=norm_comp_fn,
                mode="quote",
            )
            found_skus = [it["sku"] for it in p_res["items"]]
            for _vc_bp in (p_res.get("variant_choices") or []):
                for _c_sk in _vc_bp["candidates"]:
                    if _c_sk not in found_skus:
                        found_skus.append(_c_sk)
            # 2) 品番直接ヒットが少なければ商品名・品番横断AND検索
            if not found_skus:
                kws = [k.strip().lower() for k in re.split(r'[\s\u3000,、]+', bp_kw.strip()) if k.strip()]
                for sk in all_calc_codes:
                    blob = f"{sk} {(jan_title_dict or {}).get(sk, '')}".lower()
                    if all(k in blob for k in kws):
                        found_skus.append(sk)
                        if len(found_skus) >= 40:
                            break
            st.session_state[bp_skus_key] = found_skus
        elif btn_bp_unprop and bp_comp_clean and df is not None and not df.empty:
            c_norm = norm_comp_fn(bp_comp_clean) if norm_comp_fn else bp_comp_clean
            bought_set = set(df[df["得意先名"].map(lambda x: norm_comp_fn(x) == c_norm if norm_comp_fn else x == bp_comp_clean)]["商品コード"].astype(str).unique().tolist())
            top_all = df.groupby("商品コード")["金額"].sum().sort_values(ascending=False).index.tolist()
            picked = []
            for sk in top_all:
                if sk in bought_set or sk in excluded_skus:
                    continue
                l_inf = (logi_inv_map or {}).get(sk, {})
                y_r = int(clean_num((yayoi_kakuho_map or {}).get(sk, 0)))
                if int(clean_num(l_inf.get("good_qty", 0))) - y_r > 0 or not logi_inv_map:
                    picked.append(sk)
                if len(picked) >= 20:
                    break
            st.session_state[bp_skus_key] = picked

        cur_bp_skus = st.session_state.get(bp_skus_key) or []
        if cur_bp_skus:
            int_df, ext_df = build_buyer_proposal_list_df(
                bp_comp_clean,
                cur_bp_skus,
                resolve_sku_details_fn=get_sku_details_fn,
                jan_std_price_dict=jan_std_price_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
            )
            st.caption("👇 **社内確認表**（チェックを入れた商品だけが社外提出Excelに出力されます。単価原価・粗利率は自動で完全カットされます）")
            _bp_hash = hashlib.md5(",".join(str(x) for x in cur_bp_skus).encode("utf-8")).hexdigest()[:8]
            ed_bp = st.data_editor(
                int_df,
                column_config={
                    "採用": st.column_config.CheckboxColumn("採用", default=True, width="small"),
                    "商品コード": st.column_config.TextColumn("商品コード", disabled=True),
                    "商品名": st.column_config.TextColumn("商品名", disabled=True, width="large"),
                    "JANコード": st.column_config.TextColumn("JANコード", disabled=True),
                    "参考上代": st.column_config.NumberColumn("参考上代", disabled=True, format="¥%d"),
                    "適用区分": st.column_config.TextColumn("適用区分", disabled=True),
                    "御社ご提供単価": st.column_config.NumberColumn("✏️ 御社ご提供単価", min_value=0, step=10, format="¥%d"),
                    "単価原価": st.column_config.NumberColumn("単価原価(社内用)", disabled=True, format="¥%d"),
                    "粗利率": st.column_config.TextColumn("粗利率(社内用)", disabled=True),
                    "即納可能数": st.column_config.NumberColumn("即納可能数(社内用)", disabled=True, format="%d"),
                    "即納可否": st.column_config.TextColumn("即納可否(社外表示)", disabled=True),
                },
                use_container_width=True,
                hide_index=True,
                key=f"bp_ed_{s_key}_{bp_comp_clean}_{_bp_hash}",
            )
            sel_bp = ed_bp[ed_bp["採用"] == True].copy()
            if not sel_bp.empty:
                safe_ext_rows = []
                for _, r in sel_bp.iterrows():
                    up_v = int(clean_num(r["御社ご提供単価"]))
                    std_v = int(clean_num(r["参考上代"]))
                    safe_ext_rows.append({
                        "商品コード": str(r["商品コード"]),
                        "商品名": str(r["商品名"]),
                        "JANコード": str(r["JANコード"]),
                        "参考上代(税抜)": std_v if std_v > 0 else "-",
                        "御社ご提供単価(税抜)": up_v if (up_v > 0 and up_v != 99999) else "要お見積り",
                        "即納可否": str(r["即納可否"]),
                        "備考": "",
                    })
                safe_ext_df = pd.DataFrame(safe_ext_rows)
                bp_xlsx = generate_buyer_proposal_excel_bytes(
                    safe_ext_df,
                    customer_name=bp_comp_clean,
                    title_text="商品ご提案リスト",
                )
                dl_col1, dl_col2 = st.columns([2.2, 1.8])
                with dl_col1:
                    st.download_button(
                        f"📥 バイヤー提出用『商品提案リストExcel』を保存（{len(safe_ext_df)}品目・原価カット済）",
                        data=bp_xlsx,
                        file_name=f"商品ご提案リスト_{bp_comp_clean[:12] or '共通'}_{today_fn}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True,
                        key=f"bp_dl_xlsx_{s_key}",
                    )
                with dl_col2:
                    with st.expander("👀 社外提出用プレビュー（原価・粗利なし）", expanded=False):
                        if render_universal_table_fn:
                            render_universal_table_fn(safe_ext_df, max_h=240)
                        else:
                            st.dataframe(safe_ext_df, use_container_width=True, hide_index=True)
        else:
            st.info("提出先の会社名を選び、キーワード・品番を入力して「抽出」するか、「未導入×在庫あり売れ筋TOP20」を押してください。")
