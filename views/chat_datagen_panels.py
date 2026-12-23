# -*- coding: utf-8 -*-
"""
見積・価格変更CSV・特価リスト・バイヤー提出用商品提案リストのUIパネル群
(views/quotation_view.py から呼び出して使用)
"""
from datetime import datetime
import hashlib
import html as _html
import inspect
import math
import re

import pandas as pd
import streamlit as st

from core.chat_datagen import (
    build_bulk_stock_check_df,
    build_buyer_proposal_list_df,
    build_clearance_special_price_df,
    build_price_change_preview_rows,
    build_quote_copilot_response,
    evaluate_quote_stock_shortage,
    format_customer_candidate_label,
    generate_buyer_proposal_excel_bytes,
    generate_clearance_excel_bytes,
    lookup_historical_price_guides,
    parse_natural_order_or_price_text,
    search_skus_for_buyer_proposal,
)
from core.inventory_calc import (
    evaluate_four_source_freshness,
    sanitize_b2b_orders_for_rt_stock,
)
from core.quote_excel_import import (
    _cell_to_clean_str,
    build_column_select_options,
    col_index_to_excel_letter,
    detect_sheet_and_columns,
    extract_quote_items_from_sheet,
    read_uploaded_spreadsheet_sheets,
)
from core.normalizers import _now_jst_safe, clean_num


try:
    _DIALOG_SUPPORTS_ON_DISMISS = "on_dismiss" in inspect.signature(st.dialog).parameters
except Exception:
    _DIALOG_SUPPORTS_ON_DISMISS = False


def _make_dismissible_dialog(title, *, width="medium", on_dismiss_fn=None):
    """利用中のStreamlitバージョンに応じて on_dismiss 付き @st.dialog を安全に生成する互換デコレータ"""
    if _DIALOG_SUPPORTS_ON_DISMISS and on_dismiss_fn is not None:
        return st.dialog(title, width=width, on_dismiss=on_dismiss_fn)
    return st.dialog(title, width=width)


def dismiss_quote_company_modal_state(state_dict, s_key):
    """得意先候補POPを『×』や枠外クリックで閉じた際に _open_modal を False へ落とす状態ヘルパー"""
    st_obj = state_dict.get(f"_qnat_comp_choices_{s_key}")
    if isinstance(st_obj, dict):
        st_obj["_open_modal"] = False


def dismiss_quote_variant_modal_state(state_dict, s_key):
    """カラー選択POPを『×』や枠外クリックで閉じた際に _open_modal を False へ落とす状態ヘルパー"""
    st_obj = state_dict.get(f"_qnat_variants_{s_key}")
    if isinstance(st_obj, dict):
        st_obj["_open_modal"] = False


def dismiss_lot_variant_modal_state(state_dict, s_key):
    """価格変更CSVのカラー選択POPを『×』や枠外クリックで閉じた際に _open_modal を False へ落とす状態ヘルパー"""
    st_obj = state_dict.get(f"_lot_nat_variants_{s_key}")
    if isinstance(st_obj, dict):
        st_obj["_open_modal"] = False


def apply_quote_natural_parse_to_state(
    state_dict,
    *,
    s_key,
    parsed,
    action_mode,
    current_comp,
    k_items,
    k_ver,
    build_rows_fn,
    build_stock_fn=None,
):
    """
    丸ごとコピペ解析結果を session_state へ反映し、次に取るべき画面遷移アクションを返す純粋状態遷移関数。
    - 複数得意先候補がある場合は _qnat_comp_choices_{s_key}['_open_modal'] = True を保持して即リラン要求を返す。
    - 得意先POPとカラー選択POPが両方ある場合は先に得意先POPを開き、確定後にカラーPOPへ連続遷移させる。
    - 0件一致時も無反応にせず unmatched_company 案内を保持する。
    """
    p_comp = parsed.get("company") or ""
    p_comp_matches = list(parsed.get("company_matches") or [])
    p_comp_hint = str(parsed.get("company_hint") or "").strip()
    p_items = list(parsed.get("items") or [])
    p_variants = list(parsed.get("variant_choices") or [])
    p_unres = list(parsed.get("unresolved_lines") or [])
    unmatched_hint = p_comp_hint if (not p_comp_matches and p_comp_hint) else ""

    if not p_items and not p_variants:
        if len(p_comp_matches) >= 2 and action_mode != "stock":
            state_dict.pop(f"_qnat_variants_{s_key}", None)
            state_dict[f"_qnat_comp_choices_{s_key}"] = {
                "matches": p_comp_matches,
                "mode": action_mode,
                "items": [],
                "variants": [],
                "unresolved": p_unres,
                "_open_modal": True,
            }
            return {"action": "open_company_modal", "needs_rerun": True}
        if p_comp and action_mode != "stock":
            state_dict.pop(f"_qnat_comp_choices_{s_key}", None)
            state_dict[f"_pending_quote_comp_{s_key}"] = p_comp
            state_dict[f"_pending_quote_recalc_{s_key}"] = True
            state_dict[f"_qnat_last_msg_{s_key}"] = {
                "count": 0,
                "company": p_comp,
                "unmatched_company": "",
                "unresolved": p_unres,
            }
            return {"action": "applied_company_only", "needs_rerun": True}
        if unmatched_hint and action_mode != "stock":
            state_dict.pop(f"_qnat_comp_choices_{s_key}", None)
            state_dict[f"_pending_quote_comp_manual_{s_key}"] = unmatched_hint
            state_dict[f"_qnat_last_msg_{s_key}"] = {
                "count": 0,
                "company": "",
                "unmatched_company": unmatched_hint,
                "unresolved": p_unres,
            }
            return {"action": "unmatched_company_only", "needs_rerun": True}
        return {"action": "no_items", "needs_rerun": False}

    # 1) 複数得意先候補がヒットした場合は、まず得意先選択POPを開く（カラー選択がある場合は確定後に連続表示）
    if len(p_comp_matches) >= 2 and action_mode != "stock":
        state_dict.pop(f"_qnat_variants_{s_key}", None)
        state_dict[f"_qnat_comp_choices_{s_key}"] = {
            "matches": p_comp_matches,
            "mode": action_mode,
            "items": p_items,
            "variants": p_variants,
            "unresolved": p_unres,
            "_open_modal": True,
        }
        return {"action": "open_company_modal", "needs_rerun": True}

    state_dict.pop(f"_qnat_comp_choices_{s_key}", None)

    # 2) 一括在庫チェックモード
    if action_mode == "stock":
        if p_variants:
            for _vi_old, _vc_old in enumerate(p_variants):
                for _sk_old in _vc_old.get("candidates", []):
                    state_dict.pop(f"qnat_vchk_{s_key}_{_vi_old}_{_sk_old}", None)
                    state_dict.pop(f"qnat_vqty_{s_key}_{_vi_old}_{_sk_old}", None)
            state_dict[f"_qnat_variants_{s_key}"] = {
                "company": p_comp,
                "company_hint": unmatched_hint,
                "mode": "stock",
                "base_items": p_items,
                "replaced_done": False,
                "variants": p_variants,
                "unresolved": p_unres,
                "_open_modal": True,
            }
            if p_items and build_stock_fn is not None:
                stk_df, reply_txt = build_stock_fn(p_items)
                state_dict[f"_qnat_stock_res_{s_key}"] = {
                    "company": p_comp or (p_comp_matches[0] if len(p_comp_matches) == 1 else ""),
                    "df": stk_df,
                    "reply": reply_txt,
                    "unresolved": p_unres,
                }
            return {"action": "open_variant_modal", "needs_rerun": True}

        state_dict.pop(f"_qnat_variants_{s_key}", None)
        if p_items and build_stock_fn is not None:
            stk_df, reply_txt = build_stock_fn(p_items)
            state_dict[f"_qnat_stock_res_{s_key}"] = {
                "company": p_comp or (p_comp_matches[0] if len(p_comp_matches) == 1 else ""),
                "df": stk_df,
                "reply": reply_txt,
                "unresolved": p_unres,
            }
        return {"action": "stock_checked", "needs_rerun": False}

    # 3) 見積セットモード（replace / append）：単一得意先 または 0件未一致 または 社名指定なし
    tgt_comp = p_comp or ("" if unmatched_hint else current_comp)
    if p_comp:
        state_dict[f"_pending_quote_comp_{s_key}"] = p_comp
        if not p_items:
            state_dict[f"_pending_quote_recalc_{s_key}"] = True
    elif unmatched_hint:
        state_dict[f"_pending_quote_comp_manual_{s_key}"] = unmatched_hint

    replaced_done = False
    if p_items:
        new_rows = build_rows_fn(p_items, tgt_comp)
        if action_mode == "replace":
            state_dict[k_items] = new_rows
            replaced_done = True
        else:
            state_dict[k_items] = list(state_dict.get(k_items) or []) + new_rows
        state_dict[k_ver] = int(state_dict.get(k_ver, 0)) + 1
        state_dict[f"_qnat_last_msg_{s_key}"] = {
            "count": len(new_rows),
            "company": p_comp,
            "unmatched_company": unmatched_hint,
            "unresolved": p_unres,
        }
    elif unmatched_hint:
        state_dict[f"_qnat_last_msg_{s_key}"] = {
            "count": 0,
            "company": "",
            "unmatched_company": unmatched_hint,
            "unresolved": p_unres,
        }

    if p_variants:
        for _vi_old, _vc_old in enumerate(p_variants):
            for _sk_old in _vc_old.get("candidates", []):
                state_dict.pop(f"qnat_vchk_{s_key}_{_vi_old}_{_sk_old}", None)
                state_dict.pop(f"qnat_vqty_{s_key}_{_vi_old}_{_sk_old}", None)
        state_dict[f"_qnat_variants_{s_key}"] = {
            "company": p_comp,
            "company_hint": unmatched_hint,
            "mode": action_mode,
            "base_items": p_items,
            "replaced_done": replaced_done,
            "variants": p_variants,
            "unresolved": p_unres,
            "_open_modal": True,
        }
        return {"action": "open_variant_modal", "needs_rerun": True}

    state_dict.pop(f"_qnat_variants_{s_key}", None)
    return {"action": "applied_items", "needs_rerun": True}


def confirm_quote_company_modal_state(
    state_dict,
    *,
    s_key,
    picked_comp,
    k_items,
    k_ver,
    build_rows_fn,
):
    """
    得意先候補POPで1社確定した際の状態反映ヘルパー。
    - 提出先を予約し、確定品番があれば選んだ得意先の単価で即セット。
    - カラー選択候補（ABO-08等）がある場合は続けてカラー選択POP（_open_modal=True）へバトンタッチする。
    """
    comp_ch_state = state_dict.get(f"_qnat_comp_choices_{s_key}") or {}
    c_items = list(comp_ch_state.get("items") or [])
    c_vars = list(comp_ch_state.get("variants") or [])
    c_mode = comp_ch_state.get("mode", "replace")
    c_unres = list(comp_ch_state.get("unresolved") or [])

    state_dict[f"_pending_quote_comp_{s_key}"] = picked_comp
    if c_items:
        rows_c = build_rows_fn(c_items, picked_comp)
        if c_mode == "replace":
            state_dict[k_items] = rows_c
        else:
            state_dict[k_items] = list(state_dict.get(k_items) or []) + rows_c
        state_dict[k_ver] = int(state_dict.get(k_ver, 0)) + 1
        state_dict[f"_qnat_last_msg_{s_key}"] = {
            "count": len(rows_c),
            "company": picked_comp,
            "unmatched_company": "",
            "unresolved": c_unres,
        }
    else:
        state_dict[f"_pending_quote_recalc_{s_key}"] = True
        if not c_vars:
            state_dict[f"_qnat_last_msg_{s_key}"] = {
                "count": 0,
                "company": picked_comp,
                "unmatched_company": "",
                "unresolved": c_unres,
            }

    if c_vars:
        for _vi_c, _vc_c in enumerate(c_vars):
            for _sk_c in _vc_c.get("candidates", []):
                state_dict.pop(f"qnat_vchk_{s_key}_{_vi_c}_{_sk_c}", None)
                state_dict.pop(f"qnat_vqty_{s_key}_{_vi_c}_{_sk_c}", None)
        state_dict[f"_qnat_variants_{s_key}"] = {
            "company": picked_comp,
            "company_hint": "",
            "mode": c_mode,
            "base_items": c_items,
            "replaced_done": bool(c_items and c_mode == "replace"),
            "variants": c_vars,
            "unresolved": c_unres,
            "_open_modal": True,
        }

    state_dict.pop(f"_qnat_comp_choices_{s_key}", None)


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
    """特定した取引先（拠点キー対応）の宛先・お届け先情報をセッションへ安全反映する（ウィジェット描画前またはrerun前提）"""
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

        raw_cn = _gv("_raw_comp_name") or selected_comp
        ext_br = _gv("_ext_branch_name")
        disp_comp = f"{raw_cn} {ext_br}".strip() if (ext_br and ext_br not in raw_cn) else raw_cn

        sei, mei = _gv("責任者姓"), _gv("責任者名")
        p_name = f"{sei} {mei}".strip()
        if p_name and "様" not in p_name:
            p_name += " 様"
        p_code = _gv("郵便番号").replace(".0", "")
        pref, a1, a2 = _gv("都道府県"), _gv("住所１") or _gv("住所1"), _gv("住所２") or _gv("住所2")
        full_addr = f"{pref}{a1} {a2}".strip()
        tel = _gv("電話番号")
        st.session_state[k_sel_c] = selected_comp
        st.session_state[k_comp] = st.session_state[k_s_comp] = disp_comp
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
                st.session_state.pop(f"_qnat_comp_choices_{s_key}", None)
                st.rerun()

        def _build_quote_rows_for_comp(src_items, tgt_comp_name):
            rows_built = []
            for it in (src_items or []):
                sk = it["sku"]
                qty_v = max(1, int(it["qty"]))
                p_name, p_jan, p_price, p_cost, p_min, p_rank = get_sku_details_fn(sk, "AUTO", tgt_comp_name)
                if it.get("price") is not None and int(it["price"]) > 0:
                    p_price = int(it["price"])
                    p_rank = "手動入力"
                tot_v = qty_v * int(p_price)
                prof_v = tot_v - (qty_v * int(p_cost))
                rows_built.append({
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
            return rows_built

        if btn_set_replace or btn_set_append or btn_stock_chk:
            parsed = parse_natural_order_or_price_text(
                raw_txt,
                all_skus=all_calc_codes,
                company_candidates=est_cust_options,
                cust_lookup=cust_lookup,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=excluded_skus,
                norm_comp_fn=norm_comp_fn,
                mode="quote",
            )
            action_mode = "stock" if btn_stock_chk else ("replace" if btn_set_replace else "append")
            trans = apply_quote_natural_parse_to_state(
                st.session_state,
                s_key=s_key,
                parsed=parsed,
                action_mode=action_mode,
                current_comp=current_comp,
                k_items=k_items,
                k_ver=k_ver,
                build_rows_fn=_build_quote_rows_for_comp,
                build_stock_fn=lambda items_in: build_bulk_stock_check_df(
                    items_in,
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    hacchu_master_map=hacchu_master_map,
                    jan_title_dict=jan_title_dict,
                ),
            )
            if trans["action"] == "no_items":
                st.warning("品番または商品名を読み取れませんでした。品番（例：`ABO-2830A 50個` やカラー選択用の `ABO-08 50個`）を含めてお試しください。")
            elif trans["needs_rerun"]:
                st.rerun()

        last_msg = st.session_state.get(f"_qnat_last_msg_{s_key}")
        if last_msg:
            _m_cnt = int(last_msg.get("count") or 0)
            _m_comp = str(last_msg.get("company") or "").strip()
            _m_comp_disp = format_customer_candidate_label(_m_comp, cust_lookup) if _m_comp else ""
            if _m_cnt > 0:
                comp_note = f" ／ 提出先：**{_m_comp_disp}** を自動セット" if _m_comp_disp else ""
                st.success(f"✅ **{_m_cnt} 品目** を下の見積リストへ自動セットしました！{comp_note}")
            elif _m_comp_disp:
                st.success(f"✅ 提出先：**{_m_comp_disp}** を選択・反映しました！")
            if last_msg.get("unmatched_company"):
                st.info(
                    f"ℹ️ 「**{last_msg['unmatched_company']}**」は得意先マスタに一致しなかったため "
                    "`（手動入力）` のまま宛先会社名に仮セットしました。必要に応じて下の「提出先（得意先）の選択」から得意先を選択してください。"
                )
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

    # ==========================================================
    # 🏢 得意先 複数候補選択ポップアップ（例：アスクル → NB/PB、和気産業・丸藤 → 拠点選択）
    # ==========================================================
    comp_ch_state = st.session_state.get(f"_qnat_comp_choices_{s_key}")
    if comp_ch_state and comp_ch_state.get("matches"):
        @_make_dismissible_dialog(
            "🏢 提出先（得意先・拠点）を選択してください",
            width="large",
            on_dismiss_fn=lambda: dismiss_quote_company_modal_state(st.session_state, s_key),
        )
        def _open_quote_company_modal():
            matches_c = list(comp_ch_state["matches"])
            has_next_vars = bool(comp_ch_state.get("variants"))
            next_var_note = "（確定後、続けて商品のカラー・仕様選択ポップアップが開きます）" if has_next_vars else ""
            st.markdown(
                "".join([
                    '<div style="background:#eff6ff; border:1px solid #93c5fd; border-left:5px solid #2563eb; border-radius:8px; padding:9px 13px; font-size:13px; color:#1e3a8a; margin-bottom:10px;">',
                    f'該当する得意先・拠点候補が <b>{len(matches_c)}件</b> 見つかりました。見積を作成する提出先を1件選択してください（選択した拠点の宛先・登録単価・ランクを一括反映します）{next_var_note}。',
                    '</div>',
                ]),
                unsafe_allow_html=True,
            )

            def _fmt_comp_opt(c_nm):
                return format_customer_candidate_label(c_nm, cust_lookup)

            picked_comp = st.radio(
                "提出先候補",
                matches_c,
                format_func=_fmt_comp_opt,
                key=f"qnat_comp_pick_{s_key}",
                label_visibility="collapsed",
            )
            cb1, cb2 = st.columns([2.2, 1.0])
            with cb1:
                if st.button("✅ この得意先・拠点で確定する", type="primary", use_container_width=True, key=f"qnat_comp_apply_{s_key}"):
                    confirm_quote_company_modal_state(
                        st.session_state,
                        s_key=s_key,
                        picked_comp=picked_comp,
                        k_items=k_items,
                        k_ver=k_ver,
                        build_rows_fn=_build_quote_rows_for_comp,
                    )
                    st.rerun()
            with cb2:
                if st.button("キャンセル", use_container_width=True, key=f"qnat_comp_cancel_{s_key}"):
                    st.session_state.pop(f"_qnat_comp_choices_{s_key}", None)
                    st.rerun()

        if comp_ch_state.get("_open_modal"):
            if not _DIALOG_SUPPORTS_ON_DISMISS:
                comp_ch_state["_open_modal"] = False
            _open_quote_company_modal()
        else:
            cr1, cr2, cr3 = st.columns([2.8, 1.4, 0.8])
            with cr1:
                st.warning(f"🏢 提出先（得意先・拠点）の選択が保留中です（候補 {len(comp_ch_state['matches'])}件）— まだ見積リストへ反映されていません。")
            with cr2:
                if st.button("🏢 得意先選択ポップアップを開く", type="primary", use_container_width=True, key=f"qnat_reopen_comp_{s_key}"):
                    comp_ch_state["_open_modal"] = True
                    st.rerun()
            with cr3:
                if st.button("破棄", use_container_width=True, key=f"qnat_discard_comp_{s_key}"):
                    st.session_state.pop(f"_qnat_comp_choices_{s_key}", None)
                    st.rerun()

    # ==========================================================
    # 🎨 案1：カラー・バリエーション選択ポップアップ（モーダル）＆ 閉じた後の再表示バー
    # ==========================================================
    var_state = st.session_state.get(f"_qnat_variants_{s_key}")
    if var_state and var_state.get("variants") and not st.session_state.get(f"_qnat_comp_choices_{s_key}"):
        @_make_dismissible_dialog(
            "🎨 カラー・バリエーションを選択してください",
            width="large",
            on_dismiss_fn=lambda: dismiss_quote_variant_modal_state(st.session_state, s_key),
        )
        def _open_quote_variant_modal():
            tgt_c_v = var_state.get("company") or ("" if var_state.get("company_hint") else current_comp)
            tgt_c_lbl = format_customer_candidate_label(tgt_c_v, cust_lookup) if tgt_c_v else ""
            comp_badge = f"🏢 提出先：<b>{_html.escape(str(tgt_c_lbl))}</b> ／ " if tgt_c_lbl else ""
            if var_state.get("company_hint"):
                st.info(
                    f"ℹ️ 「**{var_state['company_hint']}**」は得意先マスタに未一致のため `（手動入力）` として仮セットしています（後から下のプルダウンで変更可能）。"
                )
            st.markdown(
                "".join([
                    '<div style="background:#fffbeb; border:1px solid #f59e0b; border-left:5px solid #d97706; border-radius:8px; padding:9px 13px; font-size:13px; color:#78350f; margin-bottom:10px;">',
                    f'{comp_badge}カラー展開のある商品が見つかりました。<b>ご希望のカラーにチェック</b>を入れ、数量を確認して確定してください（色ごとに数量変更もOK）。',
                    '</div>',
                ]),
                unsafe_allow_html=True,
            )

            chosen_variant_items = []
            for vi, vc in enumerate(var_state["variants"]):
                b_code = vc["base_code"]
                cands = vc["candidates"]
                def_q = max(1, int(vc.get("qty") or 1))
                def_p = vc.get("price")

                def _set_all_chks(vi_t=vi, cands_t=cands, flag=True):
                    for _sk_t in cands_t:
                        st.session_state[f"qnat_vchk_{s_key}_{vi_t}_{_sk_t}"] = flag

                with st.container(border=True):
                    hd1, hd2, hd3 = st.columns([3.2, 0.95, 0.75])
                    with hd1:
                        st.markdown(f"**📦 `{b_code}` のカラー・仕様候補（全 {len(cands)} 色 ／ ご指定：{def_q:,}個）**")
                    with hd2:
                        st.button(
                            "✅ 全色を選択",
                            key=f"qnat_vall_on_{s_key}_{vi}_{b_code}",
                            use_container_width=True,
                            on_click=_set_all_chks,
                            kwargs={"vi_t": vi, "cands_t": cands, "flag": True},
                        )
                    with hd3:
                        st.button(
                            "解除",
                            key=f"qnat_vall_off_{s_key}_{vi}_{b_code}",
                            use_container_width=True,
                            on_click=_set_all_chks,
                            kwargs={"vi_t": vi, "cands_t": cands, "flag": False},
                        )

                    h_c1, h_c2, h_c3 = st.columns([2.5, 1.5, 1.0])
                    h_c1.caption("☑ カラー品番・商品名")
                    h_c2.caption("📦 即納在庫目安 ／ 単価目安")
                    h_c3.caption("🔢 数量（個）")

                    for sk_v in cands:
                        chk_k = f"qnat_vchk_{s_key}_{vi}_{sk_v}"
                        qty_k = f"qnat_vqty_{s_key}_{vi}_{sk_v}"
                        if chk_k not in st.session_state:
                            st.session_state[chk_k] = False
                        if qty_k not in st.session_state:
                            st.session_state[qty_k] = def_q

                        nm_v = str((jan_title_dict or {}).get(sk_v, "") or sk_v)
                        li_v = (logi_inv_map or {}).get(sk_v, {})
                        raw_av = li_v.get("avail_qty") if (li_v.get("has_avail_col") or li_v.get("avail_qty") is not None) else li_v.get("good_qty", 0)
                        y_v = (yayoi_kakuho_map or {}).get(sk_v, (hacchu_master_map or {}).get(sk_v, {}).get("sheet_yayoi_res", 0))
                        av_v = int(clean_num(raw_av)) - int(clean_num(y_v))
                        _, _, est_p_v, _, _, _ = get_sku_details_fn(sk_v, "AUTO", tgt_c_v)
                        disp_p_v = f"¥{int(def_p):,}" if (def_p and int(def_p) > 0) else (
                            "未登録(¥99,999)" if int(est_p_v) == 99999 else f"¥{int(est_p_v):,}"
                        )

                        rc1, rc2, rc3 = st.columns([2.5, 1.5, 1.0])
                        with rc1:
                            is_chk = st.checkbox(f"**{sk_v}** ｜ {nm_v[:24]}", key=chk_k)
                        with rc3:
                            q_val = st.number_input("数量", min_value=1, step=1, key=qty_k, label_visibility="collapsed")
                        with rc2:
                            if logi_inv_map:
                                stk_icon = "🟢" if av_v >= int(q_val) else ("🟡" if av_v > 0 else "🔴")
                                stk_col = "#15803d" if av_v >= int(q_val) else ("#b45309" if av_v > 0 else "#dc2626")
                                stk_txt = f"{stk_icon} 即納 <b>{av_v:,}</b>個"
                            else:
                                stk_col = "#475569"
                                stk_txt = "在庫未読込"
                            st.markdown(
                                f"<div style='font-size:12.5px; color:{stk_col}; padding-top:6px;'>{stk_txt} <span style='color:#64748b;'>／ {disp_p_v}</span></div>",
                                unsafe_allow_html=True,
                            )
                        if is_chk:
                            chosen_variant_items.append({"sku": sk_v, "qty": int(q_val), "price": def_p})

            tot_sel_qty = sum(int(x["qty"]) for x in chosen_variant_items)
            if not chosen_variant_items:
                st.caption("👆 上の一覧からセットしたいカラーにチェックを入れてください（複数色同時OK）。")

            _do_replace_var = (var_state.get("mode") == "replace") and (not var_state.get("replaced_done"))
            _btn_lbl_var = (
                f"⚡ 選択した {len(chosen_variant_items)}色（計 {tot_sel_qty:,}個）を見積フォームへセット（入替）"
                if _do_replace_var
                else f"⚡ 選択した {len(chosen_variant_items)}色（計 {tot_sel_qty:,}個）を見積フォームへ追加セット"
            )
            vb1, vb2, vb3 = st.columns([2.1, 1.35, 0.75])
            with vb1:
                if st.button(_btn_lbl_var, type="primary", use_container_width=True, key=f"qnat_var_apply_{s_key}", disabled=not chosen_variant_items):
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
                    elif var_state.get("company_hint"):
                        st.session_state[f"_pending_quote_comp_manual_{s_key}"] = var_state["company_hint"]
                    if _do_replace_var:
                        st.session_state[k_items] = add_rows
                    else:
                        st.session_state[k_items] = list(st.session_state.get(k_items) or []) + add_rows
                    st.session_state[k_ver] = int(st.session_state.get(k_ver, 0)) + 1
                    _base_cnt_done = len(var_state.get("base_items") or []) if var_state.get("replaced_done") else 0
                    st.session_state[f"_qnat_last_msg_{s_key}"] = {
                        "count": len(add_rows) + _base_cnt_done,
                        "company": var_state.get("company", ""),
                        "unmatched_company": var_state.get("company_hint", ""),
                        "unresolved": var_state.get("unresolved") or [],
                    }
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)
                    st.rerun()
            with vb2:
                if st.button("📦 選択カラーを在庫チェック", use_container_width=True, key=f"qnat_var_stk_{s_key}", disabled=not chosen_variant_items):
                    combined_stk_items = list(var_state.get("base_items") or []) + list(chosen_variant_items)
                    stk_df_v, rep_v = build_bulk_stock_check_df(
                        combined_stk_items,
                        logi_inv_map=logi_inv_map,
                        yayoi_kakuho_map=yayoi_kakuho_map,
                        hacchu_master_map=hacchu_master_map,
                        jan_title_dict=jan_title_dict,
                    )
                    st.session_state[f"_qnat_stock_res_{s_key}"] = {"company": var_state.get("company", ""), "df": stk_df_v, "reply": rep_v, "unresolved": var_state.get("unresolved") or []}
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)
                    st.rerun()
            with vb3:
                if st.button("キャンセル", use_container_width=True, key=f"qnat_var_close_{s_key}"):
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)
                    st.rerun()

        if var_state.get("_open_modal"):
            if not _DIALOG_SUPPORTS_ON_DISMISS:
                var_state["_open_modal"] = False
            _open_quote_variant_modal()
        else:
            # 右上の「×」でポップアップを閉じた場合でも迷子にならない目立つ再表示バー
            _pend_codes = ", ".join(str(v.get("base_code", "")) for v in var_state["variants"])
            rb1, rb2, rb3 = st.columns([2.8, 1.4, 0.8])
            with rb1:
                st.warning(f"🎨 カラー未選択の商品が保留中です（`{_pend_codes}`）— まだ見積リストに入っていません。")
            with rb2:
                if st.button("🎨 カラー選択ポップアップを開く", type="primary", use_container_width=True, key=f"qnat_reopen_modal_{s_key}"):
                    var_state["_open_modal"] = True
                    st.rerun()
            with rb3:
                if st.button("破棄", use_container_width=True, key=f"qnat_discard_modal_{s_key}"):
                    st.session_state.pop(f"_qnat_variants_{s_key}", None)
                    st.rerun()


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
                                "JANコード": re.sub(r"\.0+$", "", str(pj or "").strip()),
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
    jan_master_dict=None,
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
        jan_master_dict=jan_master_dict,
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
                "例：株式会社ナスコム ABO-2830Aを1200円、4962644942107を480円に変更\n"
                "（複数行コピペもOK：品番／JANコード と 新単価 を並べて貼り付け）"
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
            p_lot_cands = parsed.get("company_matches") or []
            tgt_comp = parsed["company"] or sel_lot_comp
            if len(p_lot_cands) >= 2:
                st.warning(
                    "🏢 該当する加盟店候補が複数見つかりました（"
                    + " / ".join(p_lot_cands[:5])
                    + "）。上の「登録対象の会社名」プルダウンで対象会社を選択してください。"
                )
            p_items = parsed["items"]
            p_vars_lot = parsed.get("variant_choices") or []
            if not p_items and not p_vars_lot:
                st.warning("品番と単価を読み取れませんでした。例：`株式会社ナスコム ABO-2830Aを1200円に変更`")
            else:
                if p_vars_lot:
                    for _lvi_old, _lvc_old in enumerate(p_vars_lot):
                        for _lsk_old in _lvc_old.get("candidates", []):
                            st.session_state.pop(f"lot_vchk_{s_key}_{_lvi_old}_{_lsk_old}", None)
                    st.session_state[f"_lot_nat_variants_{s_key}"] = {
                        "company": tgt_comp,
                        "base_items": list(p_items),
                        "variants": p_vars_lot,
                        "unresolved": parsed["unresolved_lines"],
                        "direct": bool(btn_direct),
                        "_open_modal": True,
                    }
                    if not p_items:
                        st.rerun()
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
                        jan_master_dict=jan_master_dict,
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

    # 🎨 価格変更CSVのカラー選択ポップアップ（モーダル）＆ 閉じた後の再表示バー
    lot_var_st = st.session_state.get(f"_lot_nat_variants_{s_key}")
    if lot_var_st and lot_var_st.get("variants"):
        @_make_dismissible_dialog(
            "🎨 価格変更の対象カラーを選択してください",
            width="large",
            on_dismiss_fn=lambda: dismiss_lot_variant_modal_state(st.session_state, s_key),
        )
        def _open_lot_variant_modal():
            tc_l = lot_var_st.get("company") or sel_lot_comp
            st.markdown(
                "".join([
                    '<div style="background:#eff6ff; border:1px solid #93c5fd; border-left:5px solid #2563eb; border-radius:8px; padding:9px 13px; font-size:13px; color:#1e3a8a; margin-bottom:10px;">',
                    f'🏢 対象会社：<b>{_html.escape(str(tc_l))}</b> ／ カラー展開のある品番が指定されました。価格変更を適用するカラーにチェックを入れて確定してください。',
                    '</div>',
                ]),
                unsafe_allow_html=True,
            )
            picked_lot_items = []
            for lvi, lvc in enumerate(lot_var_st["variants"]):
                b_cd = lvc["base_code"]
                lcands = lvc["candidates"]
                lp_val = lvc.get("price")

                def _set_all_lot_chks(lvi_t=lvi, lcands_t=lcands, flag=True):
                    for _lsk_t in lcands_t:
                        st.session_state[f"lot_vchk_{s_key}_{lvi_t}_{_lsk_t}"] = flag

                with st.container(border=True):
                    lh1, lh2, lh3 = st.columns([3.2, 0.95, 0.75])
                    with lh1:
                        p_lbl = f"¥{int(lp_val):,}" if lp_val else "単価未指定"
                        st.markdown(f"**🏷️ `{b_cd}` の対象カラー（全 {len(lcands)} 色 ／ 変更後単価：{p_lbl}）**")
                    with lh2:
                        st.button(
                            "✅ 全色を選択",
                            key=f"lot_vall_on_{s_key}_{lvi}_{b_cd}",
                            use_container_width=True,
                            on_click=_set_all_lot_chks,
                            kwargs={"lvi_t": lvi, "lcands_t": lcands, "flag": True},
                        )
                    with lh3:
                        st.button(
                            "解除",
                            key=f"lot_vall_off_{s_key}_{lvi}_{b_cd}",
                            use_container_width=True,
                            on_click=_set_all_lot_chks,
                            kwargs={"lvi_t": lvi, "lcands_t": lcands, "flag": False},
                        )

                    for sk_l in lcands:
                        lchk_k = f"lot_vchk_{s_key}_{lvi}_{sk_l}"
                        if lchk_k not in st.session_state:
                            # 価格変更は全色同額変更が多いため初期ON（不要色は1クリックで外せる）
                            st.session_state[lchk_k] = True
                        nm_l = str((jan_title_dict or {}).get(sk_l, "") or sk_l)
                        cur_lp = int(clean_num(resolve_lot_price_fn(tc_l, sk_l))) if resolve_lot_price_fn else 0
                        reg_badge = f"🔄 更新(u) 現行ロット ¥{cur_lp:,}" if cur_lp > 0 else "🆕 新規(n) ロット未登録"
                        lc1, lc2 = st.columns([2.6, 1.6])
                        with lc1:
                            if st.checkbox(f"**{sk_l}** ｜ {nm_l[:26]}", key=lchk_k):
                                picked_lot_items.append({"sku": sk_l, "price": lp_val})
                        with lc2:
                            st.markdown(f"<div style='font-size:12.5px; color:#334155; padding-top:6px;'>{reg_badge}</div>", unsafe_allow_html=True)

            lvb1, lvb2 = st.columns([2.6, 0.9])
            with lvb1:
                _lot_btn_txt = (
                    f"⚡ 選択した {len(picked_lot_items)}色 をチェックして下のCSV表へ反映"
                    if lot_var_st.get("direct")
                    else f"🔍 選択した {len(picked_lot_items)}色 の価格変更をチェック（n/u・桁ミス確認）"
                )
                if st.button(_lot_btn_txt, type="primary", use_container_width=True, key=f"lot_var_go_{s_key}", disabled=not picked_lot_items):
                    combined_lot_items = list(lot_var_st.get("base_items") or []) + list(picked_lot_items)
                    p_df_v, l_recs_v, w_cnt_v = build_price_change_preview_rows(
                        tc_l, combined_lot_items,
                        member_cust_sku_map=member_cust_sku_map, cost_master_dict=cost_master_dict,
                        member_default_min_map=member_default_min_map, jan_title_dict=jan_title_dict,
                        jan_master_dict=jan_master_dict,
                        resolve_lot_price_fn=resolve_lot_price_fn, resolve_sku_details_fn=resolve_sku_details_fn,
                        norm_comp_fn=norm_comp_fn,
                    )
                    st.session_state[prev_key] = {"company": tc_l, "preview_df": p_df_v, "records": l_recs_v, "warn_cnt": w_cnt_v, "unresolved": lot_var_st.get("unresolved") or []}
                    if lot_var_st.get("direct"):
                        if tc_l and tc_l in grp_comp_list:
                            st.session_state[f"_pending_lot_comp_{s_key}"] = tc_l
                        if lot_var_st.get("append_mode"):
                            st.session_state[lot_items_key] = list(st.session_state.get(lot_items_key) or []) + l_recs_v
                        else:
                            st.session_state[lot_items_key] = l_recs_v
                        st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1
                    st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
                    st.rerun()
            with lvb2:
                if st.button("キャンセル", use_container_width=True, key=f"lot_var_clr_{s_key}"):
                    st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
                    st.rerun()

        if lot_var_st.get("_open_modal"):
            if not _DIALOG_SUPPORTS_ON_DISMISS:
                lot_var_st["_open_modal"] = False
            _open_lot_variant_modal()
        else:
            _l_pend = ", ".join(str(v.get("base_code", "")) for v in lot_var_st["variants"])
            lrb1, lrb2, lrb3 = st.columns([2.8, 1.4, 0.8])
            with lrb1:
                st.warning(f"🎨 カラー未確定の価格変更が保留中です（`{_l_pend}`）")
            with lrb2:
                if st.button("🎨 カラー選択ポップアップを開く", type="primary", use_container_width=True, key=f"lot_reopen_modal_{s_key}"):
                    lot_var_st["_open_modal"] = True
                    st.rerun()
            with lrb3:
                if st.button("破棄", use_container_width=True, key=f"lot_discard_modal_{s_key}"):
                    st.session_state.pop(f"_lot_nat_variants_{s_key}", None)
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
    code_to_name_map=None,
    raw_prod_title_map=None,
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
                        jan_master_dict=jan_master_dict,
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
            "&nbsp;<span style='font-size:12px; color:#0f766e;'>［あいまい・複数カテゴリ検索対応］</span>",
            unsafe_allow_html=True,
        )
        bp1, bp2 = st.columns([1.6, 2.4])
        with bp1:
            bp_comp = st.selectbox(
                "🏢 提出先の得意先名（御社確定下代を自動計算）",
                est_cust_options,
                key=f"bp_comp_{s_key}",
            )
            bp_comp_clean = "" if bp_comp == "（手動入力）" else bp_comp
            btn_bp_unprop = st.button(
                "💡 この会社の『未導入×在庫あり売れ筋TOP20』を自動抽出",
                use_container_width=True,
                key=f"bp_go_unprop_{s_key}",
                disabled=not bp_comp_clean,
            )
        with bp2:
            # st.form 化により、テキスト入力直後の1クリック目空振り（blur rerun競合）を完全に防止（Enterキー送信にも対応）
            with st.form(key=f"bp_kw_search_form_{s_key}", border=False):
                bp_kw = st.text_input(
                    "🔍 提案したいカテゴリ・商品名・品番を入力（スペース区切りで複数OK／あいまい検索対応）",
                    placeholder="例: 防災 防犯 トイレ / ダンボールストッカー / ABO-2830A ABO-08",
                    key=f"bp_kw_{s_key}",
                )
                f_c1, f_c2 = st.columns([1.35, 1.45])
                with f_c1:
                    btn_bp_search = st.form_submit_button(
                        "🔍 キーワード・品番から抽出",
                        type="primary",
                        use_container_width=True,
                    )
                with f_c2:
                    bp_comb_lbl = st.radio(
                        "複数ワード入力時の検索方法",
                        ["まとめて抽出（OR）", "すべて含む（AND）"],
                        index=0,
                        horizontal=True,
                        key=f"bp_comb_mode_{s_key}",
                        label_visibility="collapsed",
                    )
                bp_combine_mode = "and" if "AND" in bp_comb_lbl else "or"

        bp_skus_key = f"_bp_target_skus_{s_key}"
        bp_meta_key = f"_bp_search_meta_{s_key}"
        if btn_bp_search:
            if not bp_kw.strip():
                st.warning("提案したいカテゴリ名・商品名または品番を入力してから「抽出」を押してください。")
            else:
                s_res = search_skus_for_buyer_proposal(
                    bp_kw,
                    all_skus=all_calc_codes,
                    jan_title_dict=jan_title_dict,
                    code_to_name_map=code_to_name_map,
                    raw_prod_title_map=raw_prod_title_map,
                    jan_master_dict=jan_master_dict,
                    hacchu_master_map=hacchu_master_map,
                    logi_inv_map=logi_inv_map,
                    excluded_skus=excluded_skus,
                    combine_mode=bp_combine_mode,
                    max_results=150,
                )
                st.session_state[bp_skus_key] = s_res["skus"]
                st.session_state[bp_meta_key] = {
                    "type": "kw",
                    "query": bp_kw.strip(),
                    "combine_mode": bp_combine_mode,
                    "token_hits": [(tk, len(sks)) for tk, sks in s_res["token_hits"]],
                    "unresolved": s_res["unresolved_tokens"],
                }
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
            st.session_state[bp_meta_key] = {"type": "unprop", "company": bp_comp_clean}

        cur_bp_skus = st.session_state.get(bp_skus_key) or []
        bp_meta = st.session_state.get(bp_meta_key) or {}
        if cur_bp_skus:
            if bp_meta.get("type") == "kw" and bp_meta.get("token_hits"):
                hit_parts = " ／ ".join(f"「{tk}」({cnt}件)" for tk, cnt in bp_meta["token_hits"])
                mode_tag = "AND絞り込み" if bp_meta.get("combine_mode") == "and" else "複数まとめて抽出"
                st.success(f"✅ **{len(cur_bp_skus)} 品目** を抽出しました（{mode_tag}：{hit_parts}）")
                if bp_meta.get("unresolved"):
                    st.caption("⚠️ 一致する商品が見つからなかったキーワード：" + " / ".join(bp_meta["unresolved"]))
            elif bp_meta.get("type") == "unprop":
                st.success(f"✅ **{bp_meta.get('company', '')}** の未導入×在庫あり売れ筋 **{len(cur_bp_skus)} 品目** を自動抽出しました。")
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
            if bp_meta.get("type") == "kw" and bp_meta.get("query"):
                mode_hint = "（「まとめて抽出（OR）」に切り替えるとヒットする場合があります）" if bp_meta.get("combine_mode") == "and" else ""
                st.warning(f"⚠️ 「{bp_meta['query']}」に一致する商品が見つかりませんでした。別のカテゴリ名・商品名・品番でお試しください。{mode_hint}")
            else:
                st.info("提出先の会社名を選び、キーワード・品番を入力して「抽出」するか、「未導入×在庫あり売れ筋TOP20」を押してください。")


def render_quote_copilot_assistant_panel(
    *,
    s_key,
    quote_ctx,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    inv_files_meta=None,
    b2b_cache_dict=None,
    render_universal_table_fn=None,
):
    """
    🧮 簡易見積＆利益シミュレーター画面内で完結する
    『🤖 見積アシスタント（その場で確認・作成）』パネル。
    - 画面表示時の負荷はゼロ（4ボタンのいずれかが押された瞬間のみ在庫突合・回答生成を実行）。
    - 結果は同じ画面内のすぐ下に折りたたみ表示＆「✕ 結果を閉じる」ボタンでいつでも格納可能。
    """
    res_key = f"_quote_copilot_res_{s_key}"
    ctx_now = quote_ctx or {}
    items_now = [
        it for it in (ctx_now.get("items") or [])
        if str(it.get("商品コード", "") or "").strip() not in ("", "nan", "None")
    ]
    saved_obj = st.session_state.get(res_key)
    cur_act = saved_obj.get("action") if isinstance(saved_obj, dict) else ""

    with st.container(border=True):
        st.markdown(
            "##### 🤖 見積アシスタント（その場で確認・作成）"
            "&nbsp;<span style='font-size:12px; color:#0f766e;'>（画面移動なし・Python確定在庫突合＆社外秘自動カット）</span>",
            unsafe_allow_html=True,
        )

        clicked_action = None
        clicked_label = ""
        b1, b2, b3, b4 = st.columns(4)
        with b1:
            if st.button(
                "📦 在庫・欠品チェック",
                type="primary" if cur_act == "stock_check" else "secondary",
                use_container_width=True,
                key=f"qcop_btn_stock_{s_key}",
            ):
                clicked_action = "stock_check"
                clicked_label = "📦 在庫・欠品チェック"
        with b2:
            if st.button(
                "✉️ 見積案内メール作成",
                type="primary" if cur_act == "quote_mail" else "secondary",
                use_container_width=True,
                key=f"qcop_btn_mail_{s_key}",
            ):
                clicked_action = "quote_mail"
                clicked_label = "✉️ 見積案内メール作成"
        with b3:
            if st.button(
                "💰 粗利アップ改善案",
                type="primary" if cur_act == "margin_improve" else "secondary",
                use_container_width=True,
                key=f"qcop_btn_margin_{s_key}",
            ):
                clicked_action = "margin_improve"
                clicked_label = "💰 粗利アップ改善案"
        with b4:
            if st.button(
                "🗣️ 商談トーク・想定Q&A",
                type="primary" if cur_act == "sales_talk" else "secondary",
                use_container_width=True,
                key=f"qcop_btn_talk_{s_key}",
            ):
                clicked_action = "sales_talk"
                clicked_label = "🗣️ 商談トーク・想定Q&A"

        if clicked_action:
            if not items_now:
                st.warning("先に見積明細を入力してください。")
            else:
                # 押下時のみキャッシュ済みデータから鮮度・B2B集計・在庫突合を実行（表示時コスト0）
                _im = inv_files_meta or {}
                _b2b = b2b_cache_dict or {}
                freshness_info = evaluate_four_source_freshness(
                    aoyama_ts=_im.get("aoyama_ts"),
                    nagoya_ts=_im.get("nagoya_ts"),
                    b2b_updated_at=_b2b.get("updated_at"),
                    kakuho_ts=_im.get("kakuho_ts"),
                    hacchu_ts=_im.get("hacchu_ts"),
                )
                b2b_rt_summary = sanitize_b2b_orders_for_rt_stock(
                    _b2b.get("orders_map") or {},
                    anchor_dt=freshness_info.get("anchor_dt"),
                )
                stock_eval = evaluate_quote_stock_shortage(
                    ctx_now,
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    hacchu_master_map=hacchu_master_map,
                    jan_title_dict=jan_title_dict,
                    b2b_rt_summary=b2b_rt_summary,
                    freshness_info=freshness_info,
                )
                res_obj = build_quote_copilot_response(
                    clicked_action,
                    ctx_now,
                    stock_eval=stock_eval,
                )
                st.session_state[res_key] = {
                    "action": clicked_action,
                    "label": clicked_label,
                    "ts": _now_jst_safe().strftime("%H:%M:%S"),
                    "item_count": len(items_now),
                    "res": res_obj,
                }
                saved_obj = st.session_state[res_key]

        if isinstance(saved_obj, dict) and saved_obj.get("res") and items_now:
            res_d = saved_obj["res"]
            exp_title = f"{saved_obj.get('label', '結果')}（{saved_obj.get('ts', '')} 実行 ／ {saved_obj.get('item_count', len(items_now))}行対象）"
            with st.expander(exp_title, expanded=True):
                _c_sp, _c_cl = st.columns([4.2, 1.0])
                with _c_cl:
                    if st.button("✕ 結果を閉じる", use_container_width=True, key=f"qcop_close_{s_key}"):
                        st.session_state.pop(res_key, None)
                        st.rerun()
                kpis = res_d.get("kpis") or []
                if kpis:
                    k_colors = ["#2563eb", "#0f766e", "#d97706", "#dc2626"]
                    cards = []
                    for ki, kp in enumerate(kpis[:4]):
                        ac = k_colors[ki % len(k_colors)]
                        lbl_k = _html.escape(str(kp.get("label", "")))
                        val_k = _html.escape(str(kp.get("value", "-")))
                        sub_k = _html.escape(str(kp.get("sub", "")))
                        cards.append(
                            f'<div style="flex:1; min-width:155px; background:#fff; border:1px solid #cbd5e1; border-left:4px solid {ac}; border-radius:8px; padding:9px 12px;">'
                            f'<div style="font-size:11px; font-weight:700; color:#64748b;">{lbl_k}</div>'
                            f'<div style="font-size:18px; font-weight:800; color:#0f172a; margin-top:2px;">{val_k}</div>'
                            f'<div style="font-size:11px; font-weight:600; color:{ac}; margin-top:2px;">{sub_k}</div>'
                            f'</div>'
                        )
                    st.markdown(
                        '<div style="display:flex; flex-wrap:wrap; gap:8px; margin:4px 0 10px 0;">' + "".join(cards) + '</div>',
                        unsafe_allow_html=True,
                    )

                insights = res_d.get("insights") or []
                if insights:
                    ins_li = []
                    for ins_x in insights:
                        esc_x = _html.escape(str(ins_x))
                        esc_x = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', esc_x).replace('`', '')
                        ins_li.append(f"<li style='margin-bottom:3px;'>{esc_x}</li>")
                    st.markdown(
                        '<div style="background:#fffbeb; border:1px solid #fcd34d; border-left:4px solid #d97706; border-radius:8px; padding:9px 13px; margin-bottom:10px; font-size:13px; color:#1e293b;">'
                        '<ul style="margin:0; padding-left:18px; line-height:1.55;">' + "".join(ins_li) + '</ul></div>',
                        unsafe_allow_html=True,
                    )

                draft_txt = res_d.get("draft_text") or ""
                if draft_txt:
                    st.markdown(f"**{res_d.get('draft_label') or '📋 コピー用テキスト'}**")
                    st.code(draft_txt, language="text")

                tabs_d = [(tl, td) for tl, td in (res_d.get("tabs") or []) if isinstance(td, pd.DataFrame) and not td.empty]
                if len(tabs_d) == 1:
                    st.markdown(f"**{tabs_d[0][0]}**")
                    if render_universal_table_fn:
                        render_universal_table_fn(tabs_d[0][1], max_h=300)
                    else:
                        st.dataframe(tabs_d[0][1], use_container_width=True, hide_index=True)
                elif len(tabs_d) >= 2:
                    t_objs = st.tabs([tl for tl, _ in tabs_d])
                    for ti, (_, td) in enumerate(tabs_d):
                        with t_objs[ti]:
                            if render_universal_table_fn:
                                render_universal_table_fn(td, max_h=300)
                            else:
                                st.dataframe(td, use_container_width=True, hide_index=True)


def render_quote_excel_import_panel(
    *,
    s_key,
    all_calc_codes,
    est_cust_options,
    cust_lookup=None,
    jan_master_dict,
    jan_title_dict,
    excluded_skus,
    norm_comp_fn,
    get_sku_details_fn,
    render_universal_table_fn=None,
    k_items="",
    k_ver="",
    current_comp="",
    load_presets_fn=None,
    save_preset_fn=None,
    delete_preset_fn=None,
):
    """
    📥 簡易見積タブ上部：
    『Excel / CSVファイルを取り込んで見積作成（形式バラバラOK・画面上で1クリック列補正・会社別プリセット記憶）』パネル
    """
    with st.expander("📥 Excel / CSVファイルから自動見積作成（形式バラバラOK・会社別プリセット記憶）", expanded=False):
        st.caption(
            "取引先からもらったExcel（.xlsx / .xls）やCSVをそのままドロップするだけで、"
            "JAN・品番・数量列を自動判定します。列がズレた場合は下のプルダウンで選び直し、会社別に記憶できます。"
        )

        # 会社別プリセット一覧をセッションに保持（Drive共有対応）
        _pk_cache = "_quote_excel_presets_cache_v1"
        if _pk_cache not in st.session_state:
            try:
                st.session_state[_pk_cache] = load_presets_fn(prefer_drive=True) if callable(load_presets_fn) else {}
            except TypeError:
                st.session_state[_pk_cache] = load_presets_fn() if callable(load_presets_fn) else {}
            except Exception:
                st.session_state[_pk_cache] = {}
        presets_dict = st.session_state.get(_pk_cache) or {}

        up_f = st.file_uploader(
            "見積依頼のExcel / CSVをドラッグ＆ドロップ",
            type=["xlsx", "xlsm", "xls", "csv"],
            key=f"qxl_uploader_{s_key}",
            label_visibility="collapsed",
        )
        if up_f is None:
            if presets_dict:
                st.caption(f"💾 記憶済みの会社別プリセット（{len(presets_dict)}件）：" + " / ".join(sorted(presets_dict.keys())[:8]))
            return

        raw_bytes = up_f.getvalue()
        f_sig = f"{up_f.name}|{len(raw_bytes)}|{hashlib.md5(raw_bytes[:8192]).hexdigest()}"
        _parsed_cache_k = f"_qxl_file_parsed_{s_key}"
        cached_f = st.session_state.get(_parsed_cache_k)
        if not isinstance(cached_f, dict) or cached_f.get("sig") != f_sig:
            sheets = read_uploaded_spreadsheet_sheets(raw_bytes, filename=up_f.name, max_rows=3000)
            if not sheets:
                st.error("⚠️ ファイルを読み込めませんでした。パスワード保護や破損がないか確認してください。")
                return
            det = detect_sheet_and_columns(
                sheets,
                filename=up_f.name,
                all_skus=all_calc_codes,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=excluded_skus,
                company_candidates=est_cust_options,
                cust_lookup=cust_lookup,
                norm_comp_fn=norm_comp_fn,
            )
            st.session_state[_parsed_cache_k] = {"sig": f_sig, "sheets": sheets, "det": det, "name": up_f.name}
            # 新しいファイルになったら自動判定値を初期セット（一致する会社プリセットがあれば自動適用！）
            best_sn = det["best_sheet"]
            bm = (det["sheets_meta"] or {}).get(best_sn) or {}
            auto_preset = None
            det_comp = det.get("company") or current_comp or ""
            if det_comp and det_comp in presets_dict:
                auto_preset = det_comp
            elif det_comp:
                _dn = re.sub(r'[\s\u3000]+', '', str(det_comp))
                for _pn in presets_dict.keys():
                    if _pn and (_pn in det_comp or _dn in re.sub(r'[\s\u3000]+', '', _pn)):
                        auto_preset = _pn
                        break
            use_cfg = presets_dict.get(auto_preset) if auto_preset else {}
            init_sn = use_cfg.get("sheet_name") if (use_cfg.get("sheet_name") in sheets) else best_sn
            st.session_state[f"qxl_sheet_{s_key}"] = init_sn
            st.session_state[f"qxl_hdr_{s_key}"] = int(use_cfg["header_row"]) if ("header_row" in use_cfg and use_cfg["header_row"] is not None) else int(bm.get("header_row", 0))
            st.session_state[f"qxl_jan_{s_key}"] = use_cfg.get("jan_col", bm.get("jan_col"))
            st.session_state[f"qxl_sku_{s_key}"] = use_cfg.get("sku_col", bm.get("sku_col"))
            st.session_state[f"qxl_qty_{s_key}"] = use_cfg.get("qty_col", bm.get("qty_col"))
            st.session_state[f"qxl_prc_{s_key}"] = use_cfg.get("price_col", bm.get("price_col"))
            st.session_state[f"qxl_nam_{s_key}"] = use_cfg.get("name_col", bm.get("name_col"))
            st.session_state[f"qxl_skip0_{s_key}"] = bool(use_cfg.get("skip_zero_qty", True))
            st.session_state[f"qxl_usep_{s_key}"] = bool(use_cfg.get("use_excel_price", False))
            st.session_state[f"_qxl_applied_preset_{s_key}"] = auto_preset or ""
            cached_f = st.session_state[_parsed_cache_k]

        sheets = cached_f["sheets"]
        det = cached_f["det"]
        sheet_names = list(sheets.keys())
        if st.session_state.get(f"qxl_sheet_{s_key}") not in sheet_names:
            st.session_state[f"qxl_sheet_{s_key}"] = sheet_names[0]

        if st.session_state.get(f"_qxl_applied_preset_{s_key}"):
            st.info(f"💾 記憶済みプリセット **「{st.session_state[f'_qxl_applied_preset_{s_key}']}」** の列設定を自動適用しました。")

        # プリセット選択＆保存バー
        pr_names = ["（自動判定のまま）"] + sorted(presets_dict.keys())
        pc1, pc2, pc3, pc4 = st.columns([1.9, 1.0, 1.9, 1.1])
        with pc1:
            sel_preset = st.selectbox("📂 会社別プリセットを呼出", pr_names, key=f"qxl_preset_pick_{s_key}")
        with pc2:
            st.write("")
            if st.button("適用", key=f"qxl_preset_apply_{s_key}", use_container_width=True, disabled=(sel_preset == pr_names[0])):
                pcfg = presets_dict.get(sel_preset) or {}
                if pcfg.get("sheet_name") in sheet_names:
                    st.session_state[f"qxl_sheet_{s_key}"] = pcfg["sheet_name"]
                if "header_row" in pcfg and pcfg["header_row"] is not None:
                    st.session_state[f"qxl_hdr_{s_key}"] = int(pcfg["header_row"])
                for _ck, _sk in (("jan_col", "jan"), ("sku_col", "sku"), ("qty_col", "qty"), ("price_col", "prc"), ("name_col", "nam")):
                    if _ck in pcfg:
                        st.session_state[f"qxl_{_sk}_{s_key}"] = pcfg[_ck]
                st.session_state[f"qxl_skip0_{s_key}"] = bool(pcfg.get("skip_zero_qty", True))
                st.session_state[f"qxl_usep_{s_key}"] = bool(pcfg.get("use_excel_price", False))
                st.session_state[f"_qxl_applied_preset_{s_key}"] = sel_preset
                st.rerun()
        default_save_nm = str(det.get("company") or current_comp or re.sub(r'\.[^.]+$', '', up_f.name)[:18]).strip()
        with pc3:
            save_nm = st.text_input("💾 この列設定を記憶する名前（会社名など）", value=default_save_nm, key=f"qxl_preset_save_nm_{s_key}")
        with pc4:
            st.write("")
            if st.button("💾 記憶", key=f"qxl_preset_save_btn_{s_key}", use_container_width=True, disabled=(not callable(save_preset_fn))):
                if save_nm.strip():
                    new_cfg = {
                        "sheet_name": st.session_state.get(f"qxl_sheet_{s_key}", sheet_names[0]),
                        "header_row": int(st.session_state.get(f"qxl_hdr_{s_key}", 0)),
                        "jan_col": st.session_state.get(f"qxl_jan_{s_key}"),
                        "sku_col": st.session_state.get(f"qxl_sku_{s_key}"),
                        "name_col": st.session_state.get(f"qxl_nam_{s_key}"),
                        "qty_col": st.session_state.get(f"qxl_qty_{s_key}"),
                        "price_col": st.session_state.get(f"qxl_prc_{s_key}"),
                        "skip_zero_qty": bool(st.session_state.get(f"qxl_skip0_{s_key}", True)),
                        "use_excel_price": bool(st.session_state.get(f"qxl_usep_{s_key}", False)),
                    }
                    updated_p, ok_p = save_preset_fn(save_nm.strip(), new_cfg)
                    st.session_state[_pk_cache] = updated_p
                    if ok_p:
                        st.toast(f"✅ 「{save_nm.strip()}」の列ルールを保存・全員共有しました！")
                    else:
                        st.warning("⚠️ ローカル保存しましたが、Googleドライブへの同期に失敗しました。")
                    st.rerun()

        # シート・ヘッダー行・列割り当ての1クリック補正UI
        sc1, sc2 = st.columns([1.8, 1.0])
        with sc1:
            def _on_sheet_chg():
                sn_new = st.session_state.get(f"qxl_sheet_{s_key}", sheet_names[0])
                m_new = (det["sheets_meta"] or {}).get(sn_new) or {}
                st.session_state[f"qxl_hdr_{s_key}"] = int(m_new.get("header_row", 0))
                st.session_state[f"qxl_jan_{s_key}"] = m_new.get("jan_col")
                st.session_state[f"qxl_sku_{s_key}"] = m_new.get("sku_col")
                st.session_state[f"qxl_qty_{s_key}"] = m_new.get("qty_col")
                st.session_state[f"qxl_prc_{s_key}"] = m_new.get("price_col")
                st.session_state[f"qxl_nam_{s_key}"] = m_new.get("name_col")

            sel_sheet = st.selectbox("📄 対象シート", sheet_names, key=f"qxl_sheet_{s_key}", on_change=_on_sheet_chg)
        cur_rows = sheets.get(sel_sheet) or []
        max_hdr_opt = min(max(len(cur_rows) - 1, 0), 30)
        hdr_opts = [-1] + list(range(0, max_hdr_opt + 1))
        if st.session_state.get(f"qxl_hdr_{s_key}") not in hdr_opts:
            st.session_state[f"qxl_hdr_{s_key}"] = 0 if 0 in hdr_opts else -1
        with sc2:
            sel_hdr = st.selectbox(
                "📌 見出し行（1行目〜）",
                hdr_opts,
                format_func=lambda i: "見出しなし（1行目からデータ）" if i < 0 else f"{i + 1}行目",
                key=f"qxl_hdr_{s_key}",
            )

        col_opts = build_column_select_options(cur_rows, sel_hdr)
        col_ids = [c[0] for c in col_opts]
        col_lbl_map = dict(col_opts)
        for _sk_c in ("jan", "sku", "qty", "prc", "nam"):
            if st.session_state.get(f"qxl_{_sk_c}_{s_key}") not in col_ids:
                st.session_state[f"qxl_{_sk_c}_{s_key}"] = None

        cc1, cc2, cc3, cc4, cc5 = st.columns(5)
        with cc1:
            sel_jan = st.selectbox("JAN列", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"qxl_jan_{s_key}")
        with cc2:
            sel_sku = st.selectbox("品番列", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"qxl_sku_{s_key}")
        with cc3:
            sel_qty = st.selectbox("数量列", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"qxl_qty_{s_key}")
        with cc4:
            sel_prc = st.selectbox("希望単価列(任意)", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"qxl_prc_{s_key}")
        with cc5:
            sel_nam = st.selectbox("商品名列(補助)", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"qxl_nam_{s_key}")

        oc1, oc2 = st.columns(2)
        with oc1:
            skip_zero = st.checkbox("数量が空欄・0の行はスキップ（カタログ一覧表に便利）", key=f"qxl_skip0_{s_key}")
        with oc2:
            use_xl_p = st.checkbox("Excelの単価列を優先反映（OFFなら社別ロット/ランク単価を自動計算）", key=f"qxl_usep_{s_key}")

        # リアルタイム抽出＆プレビュー
        extracted = extract_quote_items_from_sheet(
            cur_rows,
            header_row=sel_hdr,
            jan_col=sel_jan,
            sku_col=sel_sku,
            name_col=sel_nam,
            qty_col=sel_qty,
            price_col=sel_prc,
            skip_zero_qty=skip_zero,
            use_excel_price=use_xl_p,
            all_skus=all_calc_codes,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            excluded_skus=excluded_skus,
        )
        ex_items = extracted["items"]
        ex_vars = extracted["variant_choices"]
        ex_unres = extracted["unresolved_rows"]
        ex_skip0 = extracted["skipped_zero_count"]

        tgt_comp_prev = det.get("company") or current_comp or ""
        if ex_items or ex_vars:
            comp_disp_s = f" ／ 推定得意先: **{tgt_comp_prev}**" if tgt_comp_prev else ""
            st.success(
                f"✅ **{len(ex_items)}品目** を自動認識"
                + (f"（＋カラー選択候補 {len(ex_vars)}件）" if ex_vars else "")
                + (f" ／ 数量0・空欄スキップ {ex_skip0}行" if ex_skip0 else "")
                + comp_disp_s
            )
            if ex_items:
                prev_rows = []
                for it_e in ex_items:
                    sk_e = it_e["sku"]
                    q_e = int(it_e["qty"])
                    pn_e, pj_e, pp_e, pc_e, _, pr_e = get_sku_details_fn(sk_e, "AUTO", tgt_comp_prev)
                    use_p_e = int(it_e["price"]) if (it_e.get("price") is not None and int(it_e["price"]) > 0) else int(pp_e)
                    rk_e = "手動入力(Excel)" if (it_e.get("price") is not None and int(it_e["price"]) > 0) else pr_e
                    prev_rows.append({
                        "一致方法": it_e["match_type"],
                        "商品コード": sk_e,
                        "商品名": pn_e,
                        "JANコード": re.sub(r"\.0+$", "", str(pj_e or (jan_master_dict or {}).get(sk_e, "") or "").strip()) or "-",
                        "数量": q_e,
                        "適用予定単価": use_p_e,
                        "適用ランク": rk_e,
                        "金額": q_e * use_p_e,
                    })
                prev_df = pd.DataFrame(prev_rows)
                if render_universal_table_fn:
                    render_universal_table_fn(prev_df, max_h=240)
                else:
                    st.dataframe(prev_df, use_container_width=True, hide_index=True)

            if ex_unres:
                st.warning(f"⚠️ 読み取れなかった行（{len(ex_unres)}件）：" + " / ".join(ex_unres[:5]))

            ab1, ab2 = st.columns(2)
            with ab1:
                go_rep = st.button(f"⚡ この {len(ex_items) + len(ex_vars)}件 を見積フォームへ一括セット（入替）", type="primary", use_container_width=True, key=f"qxl_apply_rep_{s_key}")
            with ab2:
                go_add = st.button("➕ 今の明細に追加セット", use_container_width=True, key=f"qxl_apply_add_{s_key}")

            if go_rep or go_add:
                def _build_rows_from_xl(item_list, target_comp_n):
                    out_r = []
                    for _it in item_list:
                        _sk = _it["sku"]
                        _q = max(1, int(_it.get("qty") or 1))
                        _n, _j, _p, _c, _m, _rk = get_sku_details_fn(_sk, "AUTO", target_comp_n)
                        if _it.get("price") is not None and int(_it["price"]) > 0:
                            _p = int(_it["price"])
                            _rk = "手動入力"
                        _tot = _q * int(_p)
                        _pf = _tot - (_q * int(_c))
                        out_r.append({
                            "選択": False, "商品コード": _sk, "商品名": _n,
                            "JANコード": re.sub(r"\.0+$", "", str(_j or (jan_master_dict or {}).get(_sk, "") or "").strip()),
                            "最低下代": int(_m), "適用ランク": _rk, "数量": _q, "見積単価": int(_p),
                            "合計金額": _tot, "単価原価": int(_c), "粗利額": _pf,
                            "粗利率": f"{(_pf / _tot * 100):.1f}%" if _tot > 0 else "-",
                        })
                    return out_r

                parsed_compat = {
                    "company": det.get("company") or "",
                    "company_matches": det.get("company_matches") or [],
                    "company_hint": det.get("company_hint") or "",
                    "items": ex_items,
                    "variant_choices": ex_vars,
                    "unresolved_lines": ex_unres,
                }
                trans = apply_quote_natural_parse_to_state(
                    st.session_state,
                    s_key=s_key,
                    parsed=parsed_compat,
                    action_mode="replace" if go_rep else "append",
                    current_comp=current_comp,
                    k_items=k_items,
                    k_ver=k_ver,
                    build_rows_fn=_build_rows_from_xl,
                )
                if trans.get("needs_rerun"):
                    st.rerun()
        else:
            st.warning(
                "商品が見つかりませんでした。上の **「📄 対象シート」「📌 見出し行」「JAN列 / 品番列 / 数量列」** をプルダウンで合わせてみてください。"
                + (f"（数量0・空欄で {ex_skip0}行スキップ中 → チェックを外すと全行確認できます）" if ex_skip0 else "")
            )
            if cur_rows:
                with st.expander("👁️ アップロード表の先頭10行を確認（列合わせの参考）", expanded=True):
                    _raw_prev = pd.DataFrame(
                        [[_cell_to_clean_str(c) for c in r[:12]] for r in cur_rows[:10]]
                    )
                    _raw_prev.columns = [f"{col_index_to_excel_letter(i)}列" for i in range(len(_raw_prev.columns))]
                    st.dataframe(_raw_prev, use_container_width=True, hide_index=False)


def render_lotmember_excel_import_panel(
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
    load_presets_fn=None,
    save_preset_fn=None,
    delete_preset_fn=None,
):
    """
    📥 加盟店価格登録CSVタブ上部：
    『Excel / CSVファイルから価格登録CSV一括作成（形式バラバラOK・n/u自動判定・安全アラート・会社別プリセット記憶）』パネル
    """
    with st.expander("📥 Excel / CSVファイルから価格登録CSV一括作成（形式バラバラOK・会社別プリセット記憶）", expanded=True):
        st.caption(
            "価格表・改定一覧のExcel（.xlsx / .xls）やCSVをそのままドロップするだけで、"
            "JAN・品番・登録単価列を自動判定し、新規(n)/更新(u)判定＆原価割れ・±30%桁ミスチェック付きで一括反映できます（最大3,000行対応）。"
        )

        # 会社別プリセット一覧をセッションに保持（見積側とDrive共有基盤を共通利用）
        _pk_cache = "_quote_excel_presets_cache_v1"
        if _pk_cache not in st.session_state:
            try:
                st.session_state[_pk_cache] = load_presets_fn(prefer_drive=True) if callable(load_presets_fn) else {}
            except TypeError:
                st.session_state[_pk_cache] = load_presets_fn() if callable(load_presets_fn) else {}
            except Exception:
                st.session_state[_pk_cache] = {}
        presets_dict = st.session_state.get(_pk_cache) or {}

        up_f = st.file_uploader(
            "価格登録・変更用のExcel / CSVをドラッグ＆ドロップ",
            type=["xlsx", "xlsm", "xls", "csv"],
            key=f"lxl_uploader_{s_key}",
            label_visibility="collapsed",
        )
        if up_f is None:
            if presets_dict:
                st.caption(f"💾 記憶済みの会社別プリセット（{len(presets_dict)}件）：" + " / ".join(sorted(presets_dict.keys())[:8]))
            return

        raw_bytes = up_f.getvalue()
        f_sig = f"{up_f.name}|{len(raw_bytes)}|{hashlib.md5(raw_bytes[:8192]).hexdigest()}"
        _parsed_cache_k = f"_lxl_file_parsed_{s_key}"
        cached_f = st.session_state.get(_parsed_cache_k)
        if not isinstance(cached_f, dict) or cached_f.get("sig") != f_sig:
            sheets = read_uploaded_spreadsheet_sheets(raw_bytes, filename=up_f.name, max_rows=3000)
            if not sheets:
                st.error("⚠️ ファイルを読み込めませんでした。パスワード保護や破損がないか確認してください。")
                return
            det = detect_sheet_and_columns(
                sheets,
                filename=up_f.name,
                all_skus=all_calc_codes,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                excluded_skus=excluded_skus,
                company_candidates=grp_comp_list,
                norm_comp_fn=norm_comp_fn,
                prefer_price_over_qty=True,
            )
            st.session_state[_parsed_cache_k] = {"sig": f_sig, "sheets": sheets, "det": det, "name": up_f.name}
            best_sn = det["best_sheet"]
            bm = (det["sheets_meta"] or {}).get(best_sn) or {}
            auto_preset = None
            det_comp = det.get("company") or sel_lot_comp or ""
            if det_comp and det_comp in presets_dict:
                auto_preset = det_comp
            elif det_comp:
                _dn = re.sub(r'[\s\u3000]+', '', str(det_comp))
                for _pn in presets_dict.keys():
                    if _pn and (_pn in det_comp or _dn in re.sub(r'[\s\u3000]+', '', _pn)):
                        auto_preset = _pn
                        break
            use_cfg = presets_dict.get(auto_preset) if auto_preset else {}
            init_sn = use_cfg.get("sheet_name") if (use_cfg.get("sheet_name") in sheets) else best_sn
            st.session_state[f"lxl_sheet_{s_key}"] = init_sn
            st.session_state[f"lxl_hdr_{s_key}"] = int(use_cfg["header_row"]) if ("header_row" in use_cfg and use_cfg["header_row"] is not None) else int(bm.get("header_row", 0))
            st.session_state[f"lxl_jan_{s_key}"] = use_cfg.get("jan_col", bm.get("jan_col"))
            st.session_state[f"lxl_sku_{s_key}"] = use_cfg.get("sku_col", bm.get("sku_col"))
            st.session_state[f"lxl_prc_{s_key}"] = use_cfg.get("price_col") if use_cfg.get("price_col") is not None else bm.get("price_col")
            st.session_state[f"lxl_nam_{s_key}"] = use_cfg.get("name_col", bm.get("name_col"))
            st.session_state[f"lxl_skip_ep_{s_key}"] = bool(use_cfg.get("skip_empty_price", True))
            st.session_state[f"lxl_usep_{s_key}"] = bool(use_cfg.get("lot_use_excel_price", True))
            st.session_state[f"_lxl_applied_preset_{s_key}"] = auto_preset or ""
            cached_f = st.session_state[_parsed_cache_k]

        sheets = cached_f["sheets"]
        det = cached_f["det"]
        sheet_names = list(sheets.keys())
        if st.session_state.get(f"lxl_sheet_{s_key}") not in sheet_names:
            st.session_state[f"lxl_sheet_{s_key}"] = sheet_names[0]

        if st.session_state.get(f"_lxl_applied_preset_{s_key}"):
            st.info(f"💾 記憶済みプリセット **「{st.session_state[f'_lxl_applied_preset_{s_key}']}」** の列設定を自動適用しました。")

        # プリセット選択＆保存バー
        pr_names = ["（自動判定のまま）"] + sorted(presets_dict.keys())
        pc1, pc2, pc3, pc4 = st.columns([1.9, 1.0, 1.9, 1.1])
        with pc1:
            sel_preset = st.selectbox("📂 会社別プリセットを呼出", pr_names, key=f"lxl_preset_pick_{s_key}")
        with pc2:
            st.write("")
            if st.button("適用", key=f"lxl_preset_apply_{s_key}", use_container_width=True, disabled=(sel_preset == pr_names[0])):
                pcfg = presets_dict.get(sel_preset) or {}
                if pcfg.get("sheet_name") in sheet_names:
                    st.session_state[f"lxl_sheet_{s_key}"] = pcfg["sheet_name"]
                if "header_row" in pcfg and pcfg["header_row"] is not None:
                    st.session_state[f"lxl_hdr_{s_key}"] = int(pcfg["header_row"])
                for _ck, _sk in (("jan_col", "jan"), ("sku_col", "sku"), ("price_col", "prc"), ("name_col", "nam")):
                    if _ck in pcfg:
                        st.session_state[f"lxl_{_sk}_{s_key}"] = pcfg[_ck]
                st.session_state[f"lxl_skip_ep_{s_key}"] = bool(pcfg.get("skip_empty_price", True))
                st.session_state[f"lxl_usep_{s_key}"] = bool(pcfg.get("lot_use_excel_price", True))
                st.session_state[f"_lxl_applied_preset_{s_key}"] = sel_preset
                st.rerun()
        default_save_nm = str(det.get("company") or sel_lot_comp or re.sub(r'\.[^.]+$', '', up_f.name)[:18]).strip()
        with pc3:
            save_nm = st.text_input("💾 この列設定を記憶する名前（会社名など）", value=default_save_nm, key=f"lxl_preset_save_nm_{s_key}")
        with pc4:
            st.write("")
            if st.button("💾 記憶", key=f"lxl_preset_save_btn_{s_key}", use_container_width=True, disabled=(not callable(save_preset_fn))):
                if save_nm.strip():
                    prev_p = dict(presets_dict.get(save_nm.strip()) or {})
                    prev_p.update({
                        "sheet_name": st.session_state.get(f"lxl_sheet_{s_key}", sheet_names[0]),
                        "header_row": int(st.session_state.get(f"lxl_hdr_{s_key}", 0)),
                        "jan_col": st.session_state.get(f"lxl_jan_{s_key}"),
                        "sku_col": st.session_state.get(f"lxl_sku_{s_key}"),
                        "name_col": st.session_state.get(f"lxl_nam_{s_key}"),
                        "price_col": st.session_state.get(f"lxl_prc_{s_key}"),
                        "skip_empty_price": bool(st.session_state.get(f"lxl_skip_ep_{s_key}", True)),
                        "lot_use_excel_price": bool(st.session_state.get(f"lxl_usep_{s_key}", True)),
                    })
                    updated_p, ok_p = save_preset_fn(save_nm.strip(), prev_p)
                    st.session_state[_pk_cache] = updated_p
                    if ok_p:
                        st.toast(f"✅ 「{save_nm.strip()}」の列ルールを保存・全員共有しました！")
                    else:
                        st.warning("⚠️ ローカル保存しましたが、Googleドライブへの同期に失敗しました。")
                    st.rerun()

        # シート・ヘッダー行・列割り当ての1クリック補正UI
        sc1, sc2 = st.columns([1.8, 1.0])
        with sc1:
            def _on_lot_sheet_chg():
                sn_new = st.session_state.get(f"lxl_sheet_{s_key}", sheet_names[0])
                m_new = (det["sheets_meta"] or {}).get(sn_new) or {}
                st.session_state[f"lxl_hdr_{s_key}"] = int(m_new.get("header_row", 0))
                st.session_state[f"lxl_jan_{s_key}"] = m_new.get("jan_col")
                st.session_state[f"lxl_sku_{s_key}"] = m_new.get("sku_col")
                st.session_state[f"lxl_prc_{s_key}"] = m_new.get("price_col")
                st.session_state[f"lxl_nam_{s_key}"] = m_new.get("name_col")

            sel_sheet = st.selectbox("📄 対象シート", sheet_names, key=f"lxl_sheet_{s_key}", on_change=_on_lot_sheet_chg)
        cur_rows = sheets.get(sel_sheet) or []
        max_hdr_opt = min(max(len(cur_rows) - 1, 0), 30)
        hdr_opts = [-1] + list(range(0, max_hdr_opt + 1))
        if st.session_state.get(f"lxl_hdr_{s_key}") not in hdr_opts:
            st.session_state[f"lxl_hdr_{s_key}"] = 0 if 0 in hdr_opts else -1
        with sc2:
            sel_hdr = st.selectbox(
                "📌 見出し行（1行目〜）",
                hdr_opts,
                format_func=lambda i: "見出しなし（1行目からデータ）" if i < 0 else f"{i + 1}行目",
                key=f"lxl_hdr_{s_key}",
            )

        col_opts = build_column_select_options(cur_rows, sel_hdr)
        col_ids = [c[0] for c in col_opts]
        col_lbl_map = dict(col_opts)
        for _sk_c in ("jan", "sku", "prc", "nam"):
            if st.session_state.get(f"lxl_{_sk_c}_{s_key}") not in col_ids:
                st.session_state[f"lxl_{_sk_c}_{s_key}"] = None

        cc1, cc2, cc3, cc4 = st.columns(4)
        with cc1:
            sel_jan = st.selectbox("JAN列", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"lxl_jan_{s_key}")
        with cc2:
            sel_sku = st.selectbox("品番列", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"lxl_sku_{s_key}")
        with cc3:
            sel_prc = st.selectbox("登録単価列（新単価）", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"lxl_prc_{s_key}")
        with cc4:
            sel_nam = st.selectbox("商品名列(補助)", col_ids, format_func=lambda x: col_lbl_map.get(x, "（指定なし）"), key=f"lxl_nam_{s_key}")

        oc1, oc2 = st.columns(2)
        with oc1:
            skip_empty_p = st.checkbox("単価が空欄・0の行はスキップ（変更行だけ抽出したい時に便利）", key=f"lxl_skip_ep_{s_key}")
        with oc2:
            use_xl_p = st.checkbox("Excelの単価列を登録単価に反映（OFFなら現在の社別ロット/ランク単価を自動セット）", key=f"lxl_usep_{s_key}")

        # 対象会社判定（ファイル名・シート上部から別会社が1社特定できた場合は切替可）
        det_comp_matches = det.get("company_matches") or []
        det_comp_single = det.get("company") or ""
        if len(det_comp_matches) >= 2:
            st.warning(
                "🏢 ファイルから複数の加盟店候補が見つかりました（"
                + " / ".join(det_comp_matches[:5])
                + f"）。現在は上の選択中会社「**{sel_lot_comp}**」を基準に判定しています。必要に応じて上のプルダウンを切り替えてください。"
            )
        use_det_comp = False
        if det_comp_single and det_comp_single in (grp_comp_list or []):
            if det_comp_single != sel_lot_comp:
                use_det_comp = st.checkbox(
                    f"🏢 ファイルから自動判定された「{det_comp_single}」を登録先にする（OFFなら上の選択中「{sel_lot_comp}」を使用）",
                    value=True,
                    key=f"lxl_use_det_comp_{s_key}",
                )
            else:
                use_det_comp = True
        tgt_comp_prev = det_comp_single if use_det_comp else sel_lot_comp

        # リアルタイム抽出＆安全チェック付きプレビュー
        extracted = extract_quote_items_from_sheet(
            cur_rows,
            header_row=sel_hdr,
            jan_col=sel_jan,
            sku_col=sel_sku,
            name_col=sel_nam,
            qty_col=None,
            price_col=sel_prc,
            skip_zero_qty=False,
            use_excel_price=use_xl_p,
            skip_empty_price=skip_empty_p,
            all_skus=all_calc_codes,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            excluded_skus=excluded_skus,
        )
        ex_items = extracted["items"]
        ex_vars = extracted["variant_choices"]
        ex_unres = extracted["unresolved_rows"]
        ex_skip_p = int(extracted.get("skipped_zero_price_count", 0))

        if ex_items or ex_vars:
            prev_df, lot_recs, warn_cnt = build_price_change_preview_rows(
                tgt_comp_prev,
                ex_items,
                member_cust_sku_map=member_cust_sku_map,
                cost_master_dict=cost_master_dict,
                member_default_min_map=member_default_min_map,
                jan_title_dict=jan_title_dict,
                jan_master_dict=jan_master_dict,
                resolve_lot_price_fn=resolve_lot_price_fn,
                resolve_sku_details_fn=resolve_sku_details_fn,
                norm_comp_fn=norm_comp_fn,
            ) if ex_items else (pd.DataFrame(), [], 0)

            comp_note = f" ／ 対象会社: **{tgt_comp_prev}**" + ("（ファイルから自動判定）" if (det_comp_single and tgt_comp_prev == det_comp_single and det_comp_single != sel_lot_comp) else "")
            summary_msg = (
                f"**{len(ex_items)}品目** を自動認識"
                + (f"（＋カラー選択候補 {len(ex_vars)}件）" if ex_vars else "")
                + (f" ／ 単価空欄・0スキップ {ex_skip_p}行" if ex_skip_p else "")
                + comp_note
            )
            if warn_cnt > 0:
                st.error(f"🚨 {summary_msg} — **安全アラートが {warn_cnt} 件あります！**（原価割れ・±30%桁ミス疑い・単価未指定等）下のプレビューを確認してください。")
            else:
                st.success(f"✅ {summary_msg}（`新規 n / 更新 u` 自動判定済み・原価割れ/桁ミスなし）")

            if not prev_df.empty:
                if render_universal_table_fn:
                    render_universal_table_fn(prev_df, max_h=240)
                else:
                    st.dataframe(prev_df, use_container_width=True, hide_index=True)

            if ex_unres:
                st.warning(f"⚠️ 読み取れなかった行（{len(ex_unres)}件）：" + " / ".join(ex_unres[:5]))

            ab1, ab2 = st.columns(2)
            with ab1:
                go_rep = st.button(
                    f"⚡ この {len(ex_items) + len(ex_vars)}件 を下のCSV表へ反映（入替）",
                    type="primary",
                    use_container_width=True,
                    key=f"lxl_apply_rep_{s_key}",
                )
            with ab2:
                go_add = st.button(
                    "➕ 下のCSV表へ追記",
                    use_container_width=True,
                    key=f"lxl_apply_add_{s_key}",
                )

            if go_rep or go_add:
                if ex_vars:
                    for _lvi_x, _lvc_x in enumerate(ex_vars):
                        for _lsk_x in _lvc_x.get("candidates", []):
                            st.session_state.pop(f"lot_vchk_{s_key}_{_lvi_x}_{_lsk_x}", None)
                    st.session_state[f"_lot_nat_variants_{s_key}"] = {
                        "company": tgt_comp_prev,
                        "base_items": list(ex_items),
                        "variants": list(ex_vars),
                        "unresolved": list(ex_unres),
                        "direct": True,
                        "append_mode": bool(go_add),
                        "_open_modal": True,
                    }
                    st.rerun()
                else:
                    if use_det_comp and det_comp_single and det_comp_single in (grp_comp_list or []):
                        st.session_state[f"_pending_lot_comp_{s_key}"] = det_comp_single
                    if go_add:
                        st.session_state[lot_items_key] = list(st.session_state.get(lot_items_key) or []) + list(lot_recs)
                    else:
                        st.session_state[lot_items_key] = list(lot_recs)
                    st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1
                    st.toast(f"✅ {tgt_comp_prev} 向けに {len(lot_recs)}品目を反映しました（要確認 {warn_cnt}件）")
                    st.rerun()
        else:
            st.warning(
                "商品が見つかりませんでした。上の **「📄 対象シート」「📌 見出し行」「JAN列 / 品番列 / 登録単価列」** をプルダウンで合わせてみてください。"
                + (f"（単価空欄・0で {ex_skip_p}行スキップ中 → チェックを外すと全行確認できます）" if ex_skip_p else "")
            )
            if cur_rows:
                with st.expander("👁️ アップロード表の先頭10行を確認（列合わせの参考）", expanded=True):
                    _raw_prev = pd.DataFrame(
                        [[_cell_to_clean_str(c) for c in r[:12]] for r in cur_rows[:10]]
                    )
                    _raw_prev.columns = [f"{col_index_to_excel_letter(i)}列" for i in range(len(_raw_prev.columns))]
                    st.dataframe(_raw_prev, use_container_width=True, hide_index=False)
