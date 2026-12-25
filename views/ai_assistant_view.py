# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント（完全無料・APIキー不要・社外送信ゼロ）
営業スタッフが日本語で指示するだけで、売上30万行・社別登録価格・在庫マスタから
1円・1個単位で正確な確定集計・営業所見＆次の一手・営業会議用PowerPoint(.pptx)・グラフ付き多シートExcelを即座に生成する。

※本ファイルはエントリーポイント（render_ai_assistant_view）および後方互換の再エクスポート窓口。
  ロジック本体は以下の機能別モジュールへ分離済み：
  - views/ai_query_parser.py     : 自然文クエリ解析・正規化・意図ルーティング
  - views/ai_query_engines.py    : 各種集計・診断・提案クエリ実行エンジン群
  - views/ai_export_ui_helpers.py: Excel/文書キット出力・KPIカード・グラフ・提案資料ビューア
"""
import os
import re

import pandas as pd
import streamlit as st

from core.chat_datagen import fuzzy_match_skus_by_jp_name
from core.ai_chat_advisor import (
    execute_cause_diagnosis_query,
    execute_open_sales_consult_query,
    execute_sales_mail_draft_query,
    format_result_for_chat_bubble,
)
from core.inventory_calc import (
    compute_pseudo_rt_sku_stock,
    evaluate_four_source_freshness,
    record_and_verify_rt_stock_log,
    sanitize_b2b_orders_for_rt_stock,
)
from core.normalizers import _now_jst_safe
from core.memory_guard import trim_ai_history_for_memory
from core.phase1_helpers import (
    find_zero_hit_recovery_candidates,
    mask_df_for_client_safe_mode,
    mask_kpis_for_client_safe_mode,
)
from exports.assistant_pptx_export import generate_sales_assistant_pptx_bytes
from views.ai_ace_engines import (
    build_customer_ace_dossier,
    execute_cross_sell_basket_query,
    execute_price_dispersion_audit_query,
    execute_seasonal_preview_query,
    execute_trend_both_query,
    render_clickable_ai_table,
    render_customer_ace_dossier_panel,
)
from views.ai_deepdive_panel import (
    build_multi_sku_comparison,
    render_multi_cust_compare_tab,
    render_multi_sku_compare_tab,
    render_sku_oneclick_tab,
)
from views.ai_help_guide import (
    build_help_guide_result,
    render_help_guide_panel,
)
from views.stock_chat_card import (
    render_clickable_inventory_table_with_kakuho_popup,
    render_instant_stock_chat_card,
)
from views.proposals_view import (
    _count_unindexed_local_proposal_files,
    load_saved_proposals,
    scan_and_rebuild_proposals_drive_cache,
)

# --- 分割モジュールからのインポート兼 後方互換再エクスポート ---
from views.ai_query_parser import (
    _clean_query_for_fuzzy,
    _format_clause_label,
    _norm_search_text,
    _norm_text_for_match,
    _shift_ym_months,
    _shift_ym_years,
    _strip_corp_suffix,
    build_customer_kana_alias_map,
    parse_sales_query,
)
from views.ai_query_engines import (
    _df_to_simple_md,
    _resolve_target_customer_group,
    execute_customer_price_query,
    execute_customer_proposal_query,
    execute_customer_sales_query,
    execute_inventory_query,
    execute_kakuho_inventory_query,
    execute_low_margin_audit_query,
    execute_metric_filter_query,
    execute_morning_briefing_query,
    execute_new_product_query,
    execute_product_sales_query,
    execute_proposal_docs_query,
    execute_repeat_overdue_query,
    execute_risk_recovery_query,
    execute_staff_summary_query,
    execute_trend_mover_query,
)
from views.ai_export_ui_helpers import (
    _build_ai_search_index_cached,
    _render_cockpit_charts,
    _render_kpi_cards_html,
    _render_proposal_docs_attachment_viewer,
    _suggest_similar_product_terms,
    build_sales_document_kit,
    generate_multisheet_excel_bytes,
)


AI_ASSISTANT_VIEW_NAME = "🤖 AI営業アシスタント（チャット抽出）"


@st.cache_data(show_spinner=False, max_entries=2)
def _build_ai_customers_and_skus_cached(
    df_len,
    lot_len,
    rank_len,
    jan_len,
    cost_len,
    logi_len,
    _df,
    _member_cust_sku_map,
    _est_cust_rank_map,
    _jan_title_dict,
    _cost_master_dict,
    _logi_inv_map,
):
    """毎リランの30万行 unique() 走査＋全マスタ結合ソートをキャッシュ化する"""
    all_customers = sorted(
        set(_df["得意先名"].dropna().astype(str).unique().tolist() if (_df is not None and not _df.empty and "得意先名" in _df.columns) else [])
        | {str(k[0]) for k in (_member_cust_sku_map or {}).keys() if k and k[0]}
        | set((_est_cust_rank_map or {}).keys())
    )
    all_skus = sorted(
        set(_df["商品コード"].dropna().astype(str).unique().tolist() if (_df is not None and not _df.empty and "商品コード" in _df.columns) else [])
        | set((_jan_title_dict or {}).keys())
        | set((_cost_master_dict or {}).keys())
        | set((_logi_inv_map or {}).keys())
    )
    return all_customers, all_skus


def render_ai_assistant_view(ctx):
    """🤖 AI営業参謀（1画面コックピット・選択式深掘り・問題解決・資料作成フォロー）を描画"""
    df = ctx["df"]
    valid_ym = ctx["valid_ym"]
    latest_ym = ctx["latest_ym"]
    fiscal_year = ctx["fiscal_year"]
    cached_staff_list = ctx["cached_staff_list"]
    active_bookmark_staff = ctx["active_bookmark_staff"]
    staff_target_master = ctx["staff_target_master"]
    cost_master_dict = ctx["cost_master_dict"]
    jan_master_dict = ctx["jan_master_dict"]
    jan_title_dict = ctx["jan_title_dict"]
    member_cust_sku_map = ctx["member_cust_sku_map"]
    member_default_min_map = ctx["member_default_min_map"]
    rank_price_master_map = ctx["rank_price_master_map"]
    est_cust_rank_map = ctx["est_cust_rank_map"]
    customer_master_df = ctx.get("customer_master_df")
    cust_kana_alias_map = build_customer_kana_alias_map(customer_master_df)
    logi_inv_map = ctx["logi_inv_map"]
    yayoi_kakuho_map = ctx["yayoi_kakuho_map"]
    yayoi_kakuho_df = ctx.get("yayoi_kakuho_df")
    hacchu_master_map = ctx["hacchu_master_map"]
    inv_files_meta = ctx.get("inv_files_meta") or {}
    b2b_cache_dict = ctx.get("b2b_cache_dict") or {}
    is_mobile_view = bool(ctx.get("is_mobile_view", False))
    client_safe_mode = bool(ctx.get("client_safe_mode", False))
    record_zero_hit_query_fn = ctx.get("record_zero_hit_query_fn")
    _norm_comp_key_strict = ctx["_norm_comp_key_strict"]
    render_universal_table = ctx["render_universal_table"]

    # 4ソース鮮度ガード ＆ 疑似RT用B2Bキャッシュ集計（数ms・API非実行）
    freshness_info = evaluate_four_source_freshness(
        aoyama_ts=inv_files_meta.get("aoyama_ts"),
        nagoya_ts=inv_files_meta.get("nagoya_ts"),
        b2b_updated_at=b2b_cache_dict.get("updated_at"),
        kakuho_ts=inv_files_meta.get("kakuho_ts"),
        hacchu_ts=inv_files_meta.get("hacchu_ts"),
    )
    b2b_rt_summary = sanitize_b2b_orders_for_rt_stock(
        b2b_cache_dict.get("orders_map") or {},
        anchor_dt=freshness_info.get("anchor_dt"),
    )

    # 商品提案・進捗管理ダッシュボード連携用コンテキスト（2.6MB JSON＋Driveスキャンは提案系操作時のみオンデマンド読込）
    prop_ctx = None
    if ctx.get("BASE_DIR") and ctx.get("GDRIVE_SYNC_DIR") and ctx.get("_load_newest_json_from_paths"):
        prop_ctx = {
            "BASE_DIR": ctx.get("BASE_DIR", ""),
            "BASE_SHARE": ctx.get("BASE_SHARE", ""),
            "OTHER_DATA_DIR": ctx.get("OTHER_DATA_DIR", ""),
            "GDRIVE_SYNC_DIR": ctx.get("GDRIVE_SYNC_DIR", ""),
            "_atomic_write_json": ctx.get("_atomic_write_json"),
            "_mirror_json_to_sync_cache": ctx.get("_mirror_json_to_sync_cache"),
            "_load_newest_json_from_paths": ctx.get("_load_newest_json_from_paths"),
            "_fetch_latest_json_from_gdrive": ctx.get("_fetch_latest_json_from_gdrive"),
            "get_gdrive_service_and_folder": ctx.get("get_gdrive_service_and_folder"),
            "upload_file_to_gdrive": ctx.get("upload_file_to_gdrive"),
            "_clickable_prod_table_func": ctx.get("_clickable_prod_table_func"),
        }
    _prop_cache_box = {"loaded": False, "items": []}

    def _get_proposals_list_lazy():
        if _prop_cache_box["loaded"]:
            return _prop_cache_box["items"]
        _prop_cache_box["loaded"] = True
        if prop_ctx is not None:
            try:
                if not st.session_state.get("_prop_auto_scan_checked"):
                    st.session_state["_prop_auto_scan_checked"] = True
                    if _count_unindexed_local_proposal_files(prop_ctx) > 0:
                        scan_and_rebuild_proposals_drive_cache(prop_ctx)
                _prop_cache_box["items"] = load_saved_proposals(prop_ctx) or []
            except Exception:
                _prop_cache_box["items"] = []
        return _prop_cache_box["items"]

    if not is_mobile_view:
        st.markdown(
            """
            <div style="background:linear-gradient(90deg,#0f172a,#1e3a8a,#0369a1); color:#fff; padding:14px 18px; border-radius:12px; margin-bottom:10px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">
                <div>
                    <div style="font-size:19px; font-weight:800;">🤖 AI営業アシスタント（在庫・売上・提案サポート）</div>
                    <div style="font-size:12px; color:#e0f2fe; margin-top:3px;">
                        売上・在庫・登録単価から即座に検索・確認・資料作成（社外送信ゼロ）
                    </div>
                </div>
                <div style="background:rgba(255,255,255,0.18); border:1px solid rgba(255,255,255,0.35); border-radius:999px; padding:4px 12px; font-size:11.5px; font-weight:700; color:#f0f9ff;">
                    🔒 社内専用・確定データ集計
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    sku_norm_pairs, pname_norm_pairs, all_prod_norms = _build_ai_search_index_cached(
        len(df), len(jan_title_dict or {}), len(logi_inv_map or {}), df, jan_title_dict, logi_inv_map
    )
    all_customers, all_skus = _build_ai_customers_and_skus_cached(
        len(df),
        len(member_cust_sku_map or {}),
        len(est_cust_rank_map or {}),
        len(jan_title_dict or {}),
        len(cost_master_dict or {}),
        len(logi_inv_map or {}),
        df,
        member_cust_sku_map,
        est_cust_rank_map,
        jan_title_dict,
        cost_master_dict,
        logi_inv_map,
    )

    if "ai_ast_history" not in st.session_state:
        st.session_state["ai_ast_history"] = []
    if "ai_ast_active_idx" not in st.session_state:
        st.session_state["ai_ast_active_idx"] = -1

    hist = st.session_state["ai_ast_history"]
    if hist:
        if st.session_state["ai_ast_active_idx"] < 0 or st.session_state["ai_ast_active_idx"] >= len(hist):
            st.session_state["ai_ast_active_idx"] = len(hist) - 1

    active_item_pre = hist[st.session_state["ai_ast_active_idx"]] if hist else None
    prev_ctx_obj = None
    if active_item_pre and (active_item_pre.get("parsed") or {}).get("intent") not in (None, "not_found", "help_guide"):
        prev_ctx_obj = {
            "parsed": active_item_pre["parsed"],
            "top_customers": (active_item_pre.get("result") or {}).get("top_customers") or [],
            "top_skus": (active_item_pre.get("result") or {}).get("top_skus") or [],
        }

    # スマホ直通 `?view=stock&mobile=1` またはクイック在庫チャットモード表示
    is_stock_quick_mode = bool(st.session_state.get("_ai_stock_quick_mode")) or is_mobile_view
    if is_mobile_view:
        st.markdown(
            f"<div style='background:#ecfdf5; border:1px solid #6ee7b7; border-radius:9px; padding:7px 10px; font-size:12px; color:#065f46; margin-bottom:6px; line-height:1.45;'>"
            f"🎤 <b>音声入力OK</b>：キーボード右下🎤で「<code>ABO 2830 500個いける？</code>」「<code>要発注の商品ある？</code>」と話すだけ<br>"
            f"<span style='font-size:10.5px;'>📡 {freshness_info.get('summary_line', '')}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    elif is_stock_quick_mode:
        sq1, sq2 = st.columns([3.5, 1.1])
        with sq1:
            st.markdown(
                f"<div style='background:#ecfdf5; border:1px solid #6ee7b7; border-radius:10px; padding:8px 12px; font-size:12.5px; color:#065f46; margin-bottom:8px;'>"
                f"📱 <b>外出先5秒即答 在庫チャットモード</b>（うろ覚え品番・大口数量OK：例 <code>2830 500個いける？</code> / <code>08PKある？</code>）<br>"
                f"<span style='font-size:11px;'>📡 {freshness_info.get('summary_line', '')}</span>"
                f"</div>",
                unsafe_allow_html=True,
            )
        with sq2:
            if st.button("🖥️ 通常AI表示へ", key="ai_exit_stock_quick_btn", use_container_width=True):
                st.session_state["_ai_stock_quick_mode"] = False
                st.rerun()

    # ==========================================================
    # 表示モード切替（🖥️ 分析コックピット（標準） ⇔ 💬 チャットモード（LINE/ChatGPT風・β））
    # ※既定は従来の分析コックピット（上部検索バー＋質問例＋4箱在庫即答カード）を維持
    # ==========================================================
    _UI_MODE_CHAT = "💬 チャットモード（LINE/ChatGPT風・β）"
    _UI_MODE_COCKPIT = "🖥️ 分析コックピット（従来）"
    _pend_ui_m = st.session_state.pop("_ai_pending_ui_mode", None)
    if _pend_ui_m in (_UI_MODE_CHAT, _UI_MODE_COCKPIT):
        st.session_state["ai_view_ui_mode_v1"] = _pend_ui_m
    if st.session_state.get("ai_view_ui_mode_v1") not in (_UI_MODE_CHAT, _UI_MODE_COCKPIT):
        st.session_state["ai_view_ui_mode_v1"] = _UI_MODE_COCKPIT

    _cur_ui_mode = st.session_state.get("ai_view_ui_mode_v1", _UI_MODE_COCKPIT)
    if not is_mobile_view:
        _mcol1, _mcol2, _mcol3 = st.columns([3.2, 1.35, 1.15])
        with _mcol1:
            _cur_ui_mode = st.radio(
                "表示スタイル切替",
                [_UI_MODE_COCKPIT, _UI_MODE_CHAT],
                horizontal=True,
                key="ai_view_ui_mode_v1",
                label_visibility="collapsed",
            )
        with _mcol2:
            if st.button("📖 使い方・見積ガイド", key="ai_open_help_guide_top_btn", use_container_width=True, help="簡易見積・価格変更CSV・スマレジCSVの図解操作手順と、このチャットで検索できること一覧を開きます"):
                st.session_state["_ai_pending_prompt"] = "このチャットで何が検索できるかと見積もりの操作方法を教えて"
                st.session_state["_ai_pending_help_topic"] = "chat_search_guide"
                st.session_state["_ai_pending_fresh"] = True
                st.rerun()
        with _mcol3:
            if _cur_ui_mode == _UI_MODE_CHAT and hist:
                if st.button("🧹 会話をリセット", key="ai_chat_reset_top_btn", use_container_width=True):
                    st.session_state["ai_ast_history"] = []
                    st.session_state["ai_ast_active_idx"] = -1
                    st.rerun()
    is_chat_ui_mode = (_cur_ui_mode == _UI_MODE_CHAT) and (not is_stock_quick_mode)

    # ==========================================================
    # 上部コマンドバー（コックピットモード時のみ表示。チャットモード時は下部の st.chat_input を使用）
    # ==========================================================
    _AI_SAMPLE_PROMPTS = [
        "（質問例を選ぶ...）",
        "【使い方】このチャットで何が検索できるか教えて",
        "【見積操作】新規見積作成の詳しい操作方法を教えて",
        "【価格CSV】言葉入力とコピペで価格変更CSVを一括作成する方法",
        "【スマレジCSV】保存済み見積一覧・スマレジ注文CSV出力のやり方",
        "【原因診断】和気産業の売上が落ちてる理由と対策を教えて",
        "【メール】和気産業におすすめの提案メールを作って",
        "【相談】今月なにを売ればいい？",
        "【JAN】4962644664603 の在庫と詳細",
        "【在庫】防災トイレの在庫数",
        "【口語】和気産業の単価いくら？",
        "【連続深掘り】1位の商品の在庫ある？",
        "【売上】今期100個しか売れてない商品",
        "【アラート】在庫・確保割れしている商品",
        "【推移】ここ1年で上がった・下がった商品比較",
        "【単価】単価バラつき・安売りチェック",
        "【得意先】和気産業の商談準備",
        "【提案】先月の防災トイレの売れ数と提案資料",
        "【季節】来月・再来月の季節先取り予告",
    ]
    if st.session_state.pop("_ai_clear_cmd_input", False):
        st.session_state["ai_cmd_query_input"] = ""
    if "ai_cmd_query_input" not in st.session_state:
        st.session_state["ai_cmd_query_input"] = ""
    if st.session_state.get("ai_sample_q_sel") not in _AI_SAMPLE_PROMPTS:
        st.session_state["ai_sample_q_sel"] = _AI_SAMPLE_PROMPTS[0]

    def _on_pick_ai_sample_prompt():
        sel_p = str(st.session_state.get("ai_sample_q_sel", "") or "")
        if sel_p and sel_p != _AI_SAMPLE_PROMPTS[0]:
            st.session_state["ai_cmd_query_input"] = re.sub(r'^【[^】]+】\s*', '', sel_p).strip()
            st.session_state["ai_sample_q_sel"] = _AI_SAMPLE_PROMPTS[0]

    quick_trigger = None
    force_fresh_query = False
    if is_mobile_view:
        # iPhone 12 mini (375px) 向け：音声入力後すぐ1タップ送信＋1タップで次検索へ空にできるクリア導線
        m_form_col, m_clr_col = st.columns([4.8, 0.85])
        with m_form_col:
            with st.form("ai_cmd_search_form", clear_on_submit=False, border=False):
                mfc1, mfc2 = st.columns([3.1, 1.15])
                with mfc1:
                    st.markdown("<span class='mob-ratio-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
                    typed_q = st.text_input(
                        "質問・品番・商品名",
                        key="ai_cmd_query_input",
                        placeholder="🎤 品番・商品名・売上を話す/入力",
                        label_visibility="collapsed",
                    )
                with mfc2:
                    submitted_q = st.form_submit_button("🔍 検索", type="primary", use_container_width=True)
        with m_clr_col:
            st.markdown("<span class='mob-ratio-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
            if st.button("✕", key="ai_mob_clear_q_btn", use_container_width=True, help="入力欄を1タップで空にして次の検索へ"):
                st.session_state["_ai_clear_cmd_input"] = True
                st.rerun()
        if submitted_q and typed_q and typed_q.strip():
            quick_trigger = typed_q.strip()
            force_fresh_query = True

        # スマホ「チャット」タブ：直近検索履歴3件と定番4ボタンは『未検索時・0件時のみ』表示して結果表示中の縦幅を圧迫しない
        _cur_mob_is_zero = False
        if hist:
            _last_h_m = hist[st.session_state.get("ai_ast_active_idx", -1)]
            _lh_p = _last_h_m.get("parsed") or {}
            _lh_r = _last_h_m.get("result") or {}
            if _lh_p.get("intent") == "not_found":
                _cur_mob_is_zero = True
            elif _lh_p.get("intent") == "inventory" and not (isinstance(_lh_r.get("df"), pd.DataFrame) and not _lh_r["df"].empty):
                _cur_mob_is_zero = True

        if (not hist) or _cur_mob_is_zero:
            _recent_qs = []
            for _rh in reversed(hist):
                _rq_txt = str(_rh.get("query") or "").strip()
                if _rq_txt and _rq_txt not in _recent_qs:
                    _recent_qs.append(_rq_txt)
                if len(_recent_qs) >= 3:
                    break
            if _recent_qs:
                _rc_cols = st.columns(len(_recent_qs))
                for _ri, _rq in enumerate(_recent_qs):
                    with _rc_cols[_ri]:
                        if _ri == 0:
                            st.markdown("<span class='mob-keep-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
                        if st.button(f"🕘 {_rq[:8]}", key=f"ai_mob_hist_chip_{_ri}", use_container_width=True, help=_rq):
                            st.session_state["_ai_pending_prompt"] = _rq
                            st.session_state["_ai_pending_fresh"] = True
                            st.rerun()
            _mob_def_chips = [
                ("🚨 要発注", "要発注・確保割れしている商品"),
                ("🔒 確保一覧", "確保一覧を出して"),
                ("📈 売上上位", "今月の商品別売上ランキングを出して"),
                ("📖 検索例", "このチャットで何が検索できるか教えて"),
            ]
            for _row_s in (0, 2):
                _dc_cols = st.columns(2)
                for _ci_m, (_dlbl, _dq) in enumerate(_mob_def_chips[_row_s:_row_s + 2]):
                    with _dc_cols[_ci_m]:
                        if _ci_m == 0:
                            st.markdown("<span class='mob-keep-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
                        if st.button(_dlbl, key=f"ai_mob_def_chip_{_row_s + _ci_m}", use_container_width=True):
                            st.session_state["_ai_pending_prompt"] = _dq
                            st.session_state["_ai_pending_fresh"] = True
                            st.rerun()
    elif not is_chat_ui_mode:
        # Phase 1 UI第3弾：検索バーを横幅いっぱいに広く使い、質問例プルダウンは定番ボタン下／折りたたみへ移動
        with st.form("ai_cmd_search_form", clear_on_submit=False, border=False):
            fc1, fc2, fc3 = st.columns([3.8, 1.15, 1.05])
            with fc1:
                typed_q = st.text_input(
                    "質問・指示",
                    key="ai_cmd_query_input",
                    placeholder="例：ABO-08 500個いける？ ／ 和気産業の売上が落ちてる理由と対策 ／ 4962644664603",
                    label_visibility="collapsed",
                )
            with fc2:
                keep_ctx_chk = st.checkbox(
                    "🔗 今の結果を深掘り",
                    value=bool(prev_ctx_obj),
                    disabled=not bool(prev_ctx_obj),
                    key="ai_cmd_keep_ctx",
                    help="ONにすると、現在表示中の分析条件を引き継いで絞り込み・並べ替えします。別テーマを調べる時はOFFにしてください。",
                )
            with fc3:
                submitted_q = st.form_submit_button("🚀 分析・作成", type="primary", use_container_width=True)

        if submitted_q and typed_q and typed_q.strip():
            quick_trigger = typed_q.strip()
            force_fresh_query = not keep_ctx_chk

        if hist:
            with st.expander("💡 他の質問例を見る（選択すると検索欄へ自動入力）", expanded=False):
                st.selectbox(
                    "💡 質問例を選ぶ",
                    _AI_SAMPLE_PROMPTS,
                    key="ai_sample_q_sel",
                    on_change=_on_pick_ai_sample_prompt,
                    label_visibility="collapsed",
                    help="質問例を選ぶと上の入力欄にセットされます（商品名や数量を書き換えてEnterまたは「分析・作成」を押してください）",
                )

    # ==========================================================
    # クエリ実行＆履歴追加（追加後は最新をアクティブ表示）
    # ==========================================================
    pending_prompt = st.session_state.pop("_ai_pending_prompt", None)
    pending_fresh = st.session_state.pop("_ai_pending_fresh", False)
    active_prompt = quick_trigger or pending_prompt

    if active_prompt:
        ov_cust = st.session_state.pop("_ai_override_cust", "")
        ov_sku = st.session_state.pop("_ai_override_sku", "")
        pending_help_topic = st.session_state.pop("_ai_pending_help_topic", None)
        use_prev_ctx = None if (force_fresh_query or pending_fresh or ov_cust or ov_sku) else prev_ctx_obj
        parsed = parse_sales_query(
            active_prompt,
            all_customers=all_customers,
            all_skus=all_skus,
            all_staffs=cached_staff_list,
            valid_ym=valid_ym,
            latest_ym=latest_ym,
            fiscal_year=fiscal_year,
            product_name_norms=all_prod_norms,
            active_bookmark_staff=active_bookmark_staff,
            override_customer=ov_cust,
            override_sku=ov_sku,
            prev_context=use_prev_ctx,
            jan_master_dict=jan_master_dict,
            cust_kana_alias_map=cust_kana_alias_map,
        )
        if pending_help_topic:
            parsed["intent"] = "help_guide"
            parsed["help_topic"] = pending_help_topic

        intent = parsed["intent"]
        # ★ 日本語商品名のあいまい検索救済（品番未指定かつ通常一致0件の時のみ発動：ダンボールストッカー・ぶざー・といれ等の表記ゆれで0件を防ぐ！）
        _no_prod_hit = (not parsed.get("exact_skus")) and (not parsed.get("prefix_skus")) and (not parsed.get("product_keywords"))
        _unres_terms = parsed.get("unresolved_terms") or []
        if _no_prod_hit and _unres_terms and intent in ("not_found", "inventory"):
            _sku_title_pool = {}
            for _sk_f in all_skus:
                _nm_f = str((jan_title_dict or {}).get(_sk_f) or (logi_inv_map or {}).get(_sk_f, {}).get("name") or "").strip()
                if _nm_f:
                    _sku_title_pool[_sk_f] = _nm_f
            if df is not None and not df.empty and "商品コード" in df.columns and "商品名" in df.columns:
                for _sk_d, _nm_d in df.dropna(subset=["商品コード", "商品名"]).drop_duplicates("商品コード")[["商品コード", "商品名"]].values:
                    if str(_sk_d) not in _sku_title_pool:
                        _sku_title_pool[str(_sk_d)] = str(_nm_d)
            _fz_hits = fuzzy_match_skus_by_jp_name(_unres_terms, _sku_title_pool, min_score=0.52, max_results=10)
            if _fz_hits:
                parsed["exact_skus"] = [_sk_h for _sk_h, _ in _fz_hits]
                parsed["resolution_notes"] = list(parsed.get("resolution_notes") or []) + [
                    f"💡 商品名のあいまい検索で「{' / '.join(_unres_terms)}」から {len(_fz_hits)}品番を自動抽出しました"
                ]
                _has_inv_hint = any(k in active_prompt for k in ("在庫", "確保", "発注", "欠品", "入荷", "フリー", "即納", "未検品", "納期", "ある？", "ある?", "いける", "行ける", "足りる", "出せる", "スマレジ注文", "未出荷", "当日注文", "注文数", "受注数"))
                intent = "inventory" if (intent == "inventory" or _has_inv_hint or is_stock_quick_mode) else "product_sales"
                parsed["intent"] = intent

        # 外出先在庫チャットモード中は、商品名だけ入力（「ダンボールストッカー」「ドアノブレバー」等）でも在庫照会へ直行！
        if is_stock_quick_mode and intent == "product_sales" and not any(k in active_prompt for k in ("売上", "販売金額", "売れ数", "ランキング", "推移", "前年")):
            intent = "inventory"
            parsed["intent"] = "inventory"
        cand_customers = parsed["customers"]
        result = None

        if intent == "help_guide":
            result = build_help_guide_result(parsed.get("help_topic") or "chat_search_guide", raw_query=active_prompt)
        elif intent == "not_found":
            if callable(record_zero_hit_query_fn):
                try:
                    record_zero_hit_query_fn(active_prompt, is_mobile=is_mobile_view)
                except Exception:
                    pass
            unres = parsed.get("unresolved_terms") or []
            sugg = _suggest_similar_product_terms(unres, df)
            _sku_title_rec_map = {}
            for _sk_r in all_skus:
                _nm_r = str((jan_title_dict or {}).get(_sk_r) or (logi_inv_map or {}).get(_sk_r, {}).get("name") or "").strip()
                _sku_title_rec_map[_sk_r] = _nm_r
            _rec_cands = find_zero_hit_recovery_candidates(
                active_prompt,
                all_customers=all_customers,
                cust_kana_alias_map=cust_kana_alias_map,
                sku_title_map=_sku_title_rec_map,
                max_items=3,
                is_inventory_context=is_stock_quick_mode,
            )
            result = {
                "title": "該当商品未一致",
                "summary_md": (
                    f"### ⚠️ 「{' / '.join(unres)}」に一致する商品が見つかりませんでした\n"
                    f"- 無関係な商品が混ざるのを防ぐため、全社データへの自動切替は行っていません。\n"
                    f"- 下の類似候補から1タップで再検索するか、品番・得意先名の一部でお試しください。"
                ),
                "df": pd.DataFrame(),
                "tabs": [],
                "alt_keywords": sugg,
                "recovery_candidates": _rec_cands,
                "draft_text": "",
                "notebook_md": "",
            }
        elif intent == "mail_draft":
            grp_targets, grp_disp, _ = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust) if cand_customers else ([], "", [])
            result = execute_sales_mail_draft_query(
                active_prompt,
                df,
                parsed["s_ym"],
                parsed["e_ym"],
                customers=grp_targets or cand_customers,
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                staff_name=active_bookmark_staff or "営業担当",
                logi_inv_map=logi_inv_map,
                jan_title_dict=jan_title_dict,
                jan_master_dict=jan_master_dict,
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                norm_comp_fn=_norm_comp_key_strict,
            )
        elif intent == "cause_diagnosis":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust) if cand_customers else ([], "", [])
            result = execute_cause_diagnosis_query(
                df,
                parsed["s_ym"],
                parsed["e_ym"],
                parsed["ly_s_ym"],
                parsed["ly_e_ym"],
                parsed["period_label"],
                customers=grp_targets or cand_customers,
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                staff_filter=parsed["staff"],
                logi_inv_map=logi_inv_map,
                jan_title_dict=jan_title_dict,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "open_consult":
            result = execute_open_sales_consult_query(
                active_prompt,
                df,
                parsed["s_ym"],
                parsed["e_ym"],
                parsed["ly_s_ym"],
                parsed["ly_e_ym"],
                parsed["period_label"],
                staff_filter=parsed["staff"],
                logi_inv_map=logi_inv_map,
                jan_title_dict=jan_title_dict,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "meeting_prep":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = build_customer_ace_dossier(
                grp_targets, grp_disp, df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                est_cust_rank_map=est_cust_rank_map,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                norm_comp_fn=_norm_comp_key_strict,
            ) or {"title": "商談準備", "summary_md": "対象得意先のデータが見つかりませんでした。", "df": pd.DataFrame(), "tabs": [], "draft_text": "", "notebook_md": ""}
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "price_dispersion":
            result = execute_price_dispersion_audit_query(
                df, parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                member_default_min_map=member_default_min_map,
                cost_master_dict=cost_master_dict,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "cross_sell":
            result = execute_cross_sell_basket_query(
                df, parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "seasonal_preview":
            result = execute_seasonal_preview_query(
                df, latest_ym,
                staff_filter=parsed["staff"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "trend_both":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = execute_trend_both_query(
                parsed.get("trend_metric", "sales"), df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                target_customers=grp_targets,
                cust_disp=grp_disp,
                staff_filter=parsed["staff"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "proposal_docs":
            result = execute_proposal_docs_query(
                _get_proposals_list_lazy(),
                active_prompt,
                staff_filter=parsed["staff"],
                exact_skus=parsed["exact_skus"],
                product_keywords=parsed["product_keywords"],
                s_ym=parsed["s_ym"],
                e_ym=parsed["e_ym"],
                period_explicit=bool(parsed.get("period_explicit")),
                period_label=parsed["period_label"],
                top_n=parsed.get("top_n"),
            )
        elif intent == "sku_compare":
            result = build_multi_sku_comparison(
                parsed["exact_skus"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                member_default_min_map=member_default_min_map,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
            )
        elif intent == "morning_briefing":
            result = execute_morning_briefing_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
                latest_ym=latest_ym,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "repeat_overdue":
            result = execute_repeat_overdue_query(
                parsed["staff"], df, valid_ym, latest_ym,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "trend_mover":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = execute_trend_mover_query(
                parsed.get("trend_direction", "down"), parsed.get("trend_metric", "qty"), df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                target_customers=grp_targets,
                cust_disp=grp_disp,
                staff_filter=parsed["staff"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "metric_filter":
            result = execute_metric_filter_query(
                parsed["metric_filters"], parsed["filter_entity"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                exact_skus=parsed["exact_skus"],
                prefix_skus=parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "risk_recovery":
            result = execute_risk_recovery_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "new_product_analysis":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            result = execute_new_product_query(
                grp_disp, df,
                parsed["s_ym"], parsed["e_ym"], parsed["period_label"], latest_ym,
                target_customers=grp_targets,
                member_cust_sku_map=member_cust_sku_map,
                proposal_mode=parsed.get("proposal_mode", "recommend"),
                norm_comp_fn=_norm_comp_key_strict,
                has_slow_kw=parsed.get("has_slow_kw", True),
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                member_default_min_map=member_default_min_map,
                jan_title_dict=jan_title_dict,
                top_n=parsed.get("top_n"),
            )
            if grp_alts:
                result["alt_customers"] = grp_alts
        elif intent == "customer_proposal":
            grp_targets, grp_disp, grp_alts = _resolve_target_customer_group(cand_customers, active_prompt, override_customer=ov_cust)
            if grp_targets:
                result = execute_customer_proposal_query(
                    grp_disp, df,
                    parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                    target_customers=grp_targets,
                    member_cust_sku_map=member_cust_sku_map,
                    proposal_mode=parsed.get("proposal_mode", "recommend"),
                    logi_inv_map=logi_inv_map,
                    yayoi_kakuho_map=yayoi_kakuho_map,
                    member_default_min_map=member_default_min_map,
                    cost_master_dict=cost_master_dict,
                    jan_title_dict=jan_title_dict,
                    est_cust_rank_map=est_cust_rank_map,
                    norm_comp_fn=_norm_comp_key_strict,
                    top_n=parsed.get("top_n"),
                )
                result["alt_customers"] = grp_alts
            else:
                result = {
                    "title": "提案先未特定",
                    "summary_md": "⚠️ 提案先の会社名を特定できませんでした。下の **「🎛️ 選択式・深掘りスタジオ」** から会社を選んで「💡 未導入提案ネタ」を押してください！",
                    "df": pd.DataFrame(),
                    "tabs": [],
                    "draft_text": "",
                    "notebook_md": "",
                }
        elif intent == "low_margin_audit":
            result = execute_low_margin_audit_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                customer_filter=cand_customers[0] if cand_customers else "",
                top_n=parsed.get("top_n"),
                exclude_smilekids=parsed["exclude_smilekids"],
            )
        elif intent == "customer_price":
            if cand_customers:
                result = execute_customer_price_query(
                    cand_customers[0], df, parsed["s_ym"], parsed["e_ym"], parsed["period_label"],
                    member_cust_sku_map=member_cust_sku_map,
                    est_cust_rank_map=est_cust_rank_map,
                    rank_price_master_map=rank_price_master_map,
                    member_default_min_map=member_default_min_map,
                    cost_master_dict=cost_master_dict,
                    jan_master_dict=jan_master_dict,
                    jan_title_dict=jan_title_dict,
                    norm_comp_fn=_norm_comp_key_strict,
                    raise_pct=parsed["raise_pct"],
                    sort_by=parsed["sort_by"],
                )
                result["alt_customers"] = cand_customers[1:6]
            else:
                result = {
                    "title": "会社名未特定",
                    "summary_md": "⚠️ 会社名を特定できませんでした。下の深掘りスタジオから会社を選んで「🏷️ 現状価格」を押してください！",
                    "df": pd.DataFrame(),
                    "tabs": [],
                    "draft_text": "",
                    "notebook_md": "",
                }
        elif intent == "product_sales":
            result = execute_product_sales_query(
                parsed["exact_skus"], parsed["prefix_skus"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                product_keywords=parsed["product_keywords"],
                resolution_notes=parsed["resolution_notes"],
                alt_keywords=parsed["alt_keywords"],
                customer_filter=cand_customers[0] if cand_customers else "",
                staff_filter=parsed["staff"],
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
                axes=parsed["axes"],
                jan_title_dict=jan_title_dict,
                sku_norm_pairs=sku_norm_pairs,
                pname_norm_pairs=pname_norm_pairs,
                exclude_smilekids=parsed["exclude_smilekids"],
            )
            if cand_customers:
                result["alt_customers"] = cand_customers[1:6]
        elif intent == "customer_sales":
            result = execute_customer_sales_query(
                cand_customers[0], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                est_cust_rank_map=est_cust_rank_map,
                norm_comp_fn=_norm_comp_key_strict,
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
            )
            result["alt_customers"] = cand_customers[1:6]
        elif intent == "kakuho_list":
            _df_name_map_k = {}
            if df is not None and not df.empty and "商品コード" in df.columns and "商品名" in df.columns:
                _df_name_map_k = (
                    df.dropna(subset=["商品コード", "商品名"])
                    .drop_duplicates("商品コード")
                    .set_index("商品コード")["商品名"]
                    .astype(str)
                    .to_dict()
                )
            result = execute_kakuho_inventory_query(
                raw_query=active_prompt,
                exact_skus=parsed.get("exact_skus"),
                prefix_skus=parsed.get("prefix_skus"),
                product_keywords=parsed.get("product_keywords"),
                customers=parsed.get("customers"),
                staff=parsed.get("staff"),
                yayoi_kakuho_df=yayoi_kakuho_df,
                yayoi_kakuho_map=yayoi_kakuho_map,
                logi_inv_map=logi_inv_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                b2b_rt_summary=b2b_rt_summary,
                extra_name_map=_df_name_map_k,
            )
        elif intent == "inventory":
            _q_for_fz = _clean_query_for_fuzzy(active_prompt)
            _is_alert_query = (
                any(k in str(active_prompt or "") for k in (
                    "アラート", "確保割れ", "要発注", "発注検討", "発注必要", "欠品一覧", "欠品してる", "一覧", "全部", "全て", "在庫状況", "発注状況",
                ))
                or (not _q_for_fz and not parsed.get("exact_skus") and not parsed.get("prefix_skus") and not parsed.get("product_keywords"))
            )
            _df_name_map = {}
            if df is not None and not df.empty and "商品コード" in df.columns and "商品名" in df.columns:
                _df_name_map = (
                    df.dropna(subset=["商品コード", "商品名"])
                    .drop_duplicates("商品コード")
                    .set_index("商品コード")["商品名"]
                    .astype(str)
                    .to_dict()
                )
            result = execute_inventory_query(
                parsed["exact_skus"], parsed["prefix_skus"],
                product_keywords=parsed["product_keywords"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                b2b_rt_summary=b2b_rt_summary,
                freshness_info=freshness_info,
                req_qty=int(parsed.get("req_qty") or 1),
                allow_alert_fallback=_is_alert_query,
                extra_name_map=_df_name_map,
            )
            # ★ 商品名指定の在庫検索で0件だった場合：日本語あいまい検索で自動救済（ダンボールストッカー・ドアノブレバー・はさみ等）
            if (
                isinstance(result.get("df"), pd.DataFrame)
                and result["df"].empty
                and not parsed.get("exact_skus")
                and not parsed.get("prefix_skus")
                and not _is_alert_query
                and len(_q_for_fz) >= 2
            ):
                _inv_title_pool = {}
                for _sk_i in set(list((logi_inv_map or {}).keys()) + list((jan_title_dict or {}).keys()) + list((hacchu_master_map or {}).keys()) + list(_df_name_map.keys())):
                    _nm_i = str((jan_title_dict or {}).get(_sk_i) or (logi_inv_map or {}).get(_sk_i, {}).get("name") or _df_name_map.get(_sk_i) or "").strip()
                    if _nm_i:
                        _inv_title_pool[_sk_i] = _nm_i
                _fz_inv_hits = fuzzy_match_skus_by_jp_name(_q_for_fz, _inv_title_pool, min_score=0.50, max_results=10)
                if _fz_inv_hits:
                    parsed["exact_skus"] = [_sh for _sh, _ in _fz_inv_hits]
                    parsed["resolution_notes"] = list(parsed.get("resolution_notes") or []) + [
                        f"💡 商品名のあいまい検索で「{_q_for_fz}」から {len(_fz_inv_hits)}品番を抽出しました"
                    ]
                    result = execute_inventory_query(
                        parsed["exact_skus"], [],
                        product_keywords=[],
                        logi_inv_map=logi_inv_map,
                        yayoi_kakuho_map=yayoi_kakuho_map,
                        hacchu_master_map=hacchu_master_map,
                        jan_title_dict=jan_title_dict,
                        b2b_rt_summary=b2b_rt_summary,
                        freshness_info=freshness_info,
                        req_qty=int(parsed.get("req_qty") or 1),
                        allow_alert_fallback=False,
                        extra_name_map=_df_name_map,
                    )
        else:
            result = execute_staff_summary_query(
                parsed["staff"], df,
                parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
                staff_target_master=staff_target_master,
                valid_ym=valid_ym,
                sort_by=parsed["sort_by"],
                top_n=parsed.get("top_n"),
                axes=parsed["axes"],
                exclude_smilekids=parsed["exclude_smilekids"],
            )

        st.session_state["ai_ast_history"].append({
            "query": active_prompt,
            "parsed": parsed,
            "result": result,
            "ts": _now_jst_safe().strftime("%H:%M:%S"),
        })
        st.session_state["ai_ast_history"] = trim_ai_history_for_memory(
            st.session_state["ai_ast_history"],
            max_items=5,
            keep_full_recent=2,
        )
        st.session_state["ai_ast_active_idx"] = len(st.session_state["ai_ast_history"]) - 1
        hist = st.session_state["ai_ast_history"]

    def _finish_stage_and_stop():
        """チャットモード時は下部固定チャット入力欄を描画してから停止（コックピット時は即停止）"""
        if is_mobile_view and callable(ctx.get("render_mobile_other_views_footer")):
            ctx["render_mobile_other_views_footer"](AI_ASSISTANT_VIEW_NAME)
        if is_chat_ui_mode:
            _chat_user_msg = st.chat_input(
                "何でも相談してください（例：和気産業の売上が落ちてる理由と対策を教えて ／ 提案メールを作って ／ JANコード）",
                key="ai_chat_bottom_input_v1",
            )
            if _chat_user_msg and _chat_user_msg.strip():
                st.session_state["_ai_pending_prompt"] = _chat_user_msg.strip()
                st.session_state["_ai_pending_fresh"] = False
                st.rerun()
        st.stop()

    # ==========================================================
    # 💬 チャットモード（履歴が空の初期ウェルカム画面／検索後は下の分析コックピットと完全同一表示＋下部固定入力欄）
    # ==========================================================
    if is_chat_ui_mode and not hist:
        with st.chat_message("assistant"):
            st.markdown(
                "こんにちは！**AI営業アシスタント（社内専用・確定データ集計）**です。\n\n"
                "下の入力欄に話しかけるだけで、**売上・在庫・登録単価**から即座に検索・原因診断・提案メール作成まで行います。\n"
                "まずは下のボタンをタップして試してみてください👇"
            )
            _starter_prompts = [
                ("📖 チャットで検索できること全集（図解）", "このチャットで何が検索できるか教えて"),
                ("📝 新規見積＆CSV操作ガイド（図解）", "新規見積作成の詳しい操作方法を教えて"),
                ("🔍 売上減少の原因と対策を聞く", "和気産業の売上が落ちてる理由と対策を教えて"),
                ("✉️ おすすめ提案メールを作成", "和気産業におすすめの提案メールを作って"),
                ("🧭 今月なにを売ればいい？", "今月なにを売ればいい？"),
                ("📦 JANコードで在庫＆詳細照会", "4962644664603 の在庫と詳細"),
            ]
            _sc_row1 = st.columns(2)
            for _si, (_slbl, _sprompt) in enumerate(_starter_prompts):
                with _sc_row1[_si % 2]:
                    if st.button(_slbl, key=f"ai_chat_starter_{_si}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = _sprompt
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
        _finish_stage_and_stop()

    # ==========================================================
    # 初期ウェルカム画面（履歴が空のとき：開いたことが一目で分かるライブ状況＋定番ワンクリック導線）
    # ==========================================================
    if not hist:
        _kakuho_cnt_init = sum(1 for v in (yayoi_kakuho_map or {}).values() if int(v or 0) > 0)
        _logi_cnt_init = len(logi_inv_map or {})
        _cust_cnt_init = len(all_customers or [])
        _fresh_txt_init = str(freshness_info.get("summary_line") or "最新データ接続済")
        if not is_mobile_view:
            st.markdown(
                f"<div style='background:#f8fafc; border:1px solid #cbd5e1; border-left:5px solid #2563eb; border-radius:10px; padding:11px 14px; margin:6px 0 10px 0;'>"
                f"<div style='display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:6px;'>"
                f"<span style='font-size:14.5px; font-weight:900; color:#0f172a;'>✅ チャット準備OK — 上の検索欄に入力するか、下の定番ボタンを1クリックしてください</span>"
                f"<span style='font-size:11.5px; font-weight:700; color:#0369a1; background:#e0f2fe; border:1px solid #bae6fd; border-radius:999px; padding:2px 9px;'>📡 {_fresh_txt_init}</span>"
                f"</div>"
                f"<div style='font-size:12px; color:#475569; margin-bottom:7px;'>💡 <b>ヒント：</b>品番（例: <code>ABO-08 500個いける？</code>）・商品名（例: <code>防災トイレの在庫</code>）・得意先名（例: <code>和気産業の商談準備</code>）をそのまま入れるだけで確定データから即答します。</div>"
                f"<div style='display:grid; grid-template-columns:repeat(3, 1fr); gap:8px; font-size:12.5px;'>"
                f"<div style='background:#ffffff; border:1px solid #e2e8f0; border-radius:7px; padding:6px 10px;'>📦 <b>在庫登録：</b><span style='color:#1d4ed8; font-weight:800;'>{_logi_cnt_init:,} 品番</span></div>"
                f"<div style='background:#ffffff; border:1px solid #e2e8f0; border-radius:7px; padding:6px 10px;'>🔒 <b>在庫確保中：</b><span style='color:#dc2626; font-weight:800;'>{_kakuho_cnt_init:,} 品番</span></div>"
                f"<div style='background:#ffffff; border:1px solid #e2e8f0; border-radius:7px; padding:6px 10px;'>🏢 <b>売上データ：</b><span style='color:#0f766e; font-weight:800;'>{_cust_cnt_init:,} 社（最新 {latest_ym}）</span></div>"
                f"</div>"
                f"</div>",
                unsafe_allow_html=True,
            )
            _cockpit_quick_btns = [
                ("🚨 要発注・確保割れ一覧を見る", "在庫・確保割れしている商品", None),
                ("🔒 弥生・スマレジ在庫確保一覧", "確保一覧を出して", None),
                ("🧭 今月なにを売ればいい？", "今月なにを売ればいい？", None),
                ("📈 ここ1年で上がった・下がった商品", "ここ1年で上がった・下がった商品比較", None),
                ("📖 このチャットで検索できること全集", "このチャットで何が検索できるか教えて", "chat_search_guide"),
                ("📝 見積・価格CSVの操作ガイド（図解）", "新規見積作成の詳しい操作方法を教えて", "new_estimate"),
            ]
            _cq_r1 = st.columns(3)
            _cq_r2 = st.columns(3)
            for _qi, (_qlbl, _qprompt, _qtopic) in enumerate(_cockpit_quick_btns):
                _target_col = _cq_r1[_qi] if _qi < 3 else _cq_r2[_qi - 3]
                with _target_col:
                    if st.button(_qlbl, key=f"ai_cockpit_welcome_btn_{_qi}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = _qprompt
                        st.session_state["_ai_pending_fresh"] = True
                        if _qtopic:
                            st.session_state["_ai_pending_help_topic"] = _qtopic
                        st.rerun()
            # 質問例プルダウン（削除せず定番ボタン直下へ配置）
            st.selectbox(
                "💡 他の質問例を選ぶ（選択すると上の検索欄へセットされます）",
                _AI_SAMPLE_PROMPTS,
                key="ai_sample_q_sel",
                on_change=_on_pick_ai_sample_prompt,
                help="質問例を選ぶと上の入力欄にセットされます（商品名や数量を書き換えてEnterまたは「分析・作成」を押してください）",
            )
        else:
            st.markdown(
                f"<div style='background:#f8fafc; border:1px solid #cbd5e1; border-left:4px solid #2563eb; border-radius:8px; padding:8px 10px; margin:4px 0 8px 0; font-size:12px; color:#334155;'>"
                f"<div style='font-weight:900; color:#0f172a; margin-bottom:2px;'>✅ チャット準備OK（在庫 {_logi_cnt_init:,}品番）</div>"
                f"💡 品番（例: <code>ABO-08</code>）・商品名・社名をそのまま入力または🎤音声入力して検索できます。"
                f"</div>",
                unsafe_allow_html=True,
            )
        with st.expander("🎯 会社名・品番を選んで一発スタート（複数品番の見比べもここからOK）", expanded=False):
            sc1, sc2, sc3, sc4 = st.columns([2.2, 1.5, 1.4, 1.0])
            with sc1:
                init_c = st.selectbox("🏢 得意先を選択", ["（選択してください）"] + all_customers, key="ai_init_c")
            with sc2:
                init_s = st.selectbox("📦 品番を選択", ["（選択してください）"] + all_skus, key="ai_init_s")
            with sc3:
                init_m = st.selectbox("📌 やりたいこと", ["🔥 商談前1分ブリーフ（攻略カルテ）", "💡 未導入おすすめ提案ネタ", "🏷️ 現状価格＆10%値上げ試算", "🏢 得意先の売上＆前年比", "📦 商品全体の売れ筋分析", "🔗 一緒に売れる商品（ついで買い）", "🏭 在庫・確保確認"], key="ai_init_m")
            with sc4:
                st.write("")
                if st.button("🚀 実行", type="primary", use_container_width=True, key="ai_init_go"):
                    if init_m.startswith("🔥") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} の商談準備（1分ブリーフ）を作って"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("💡") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} に何を提案すればいい？"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🏷️") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} の現状の価格登録データを出して（10%値上げ試算）"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🏢") and init_c != "（選択してください）":
                        st.session_state["_ai_override_cust"] = init_c
                        st.session_state["_ai_pending_prompt"] = f"{init_c} の今年度の売上と前年比を出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("📦") and init_s != "（選択してください）":
                        st.session_state["_ai_override_sku"] = init_s
                        st.session_state["_ai_pending_prompt"] = f"{init_s} の今年度の全体販売金額を商品別と会社別で出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🔗") and init_s != "（選択してください）":
                        st.session_state["_ai_override_sku"] = init_s
                        st.session_state["_ai_pending_prompt"] = f"{init_s} と一緒に売れる商品（ついで買い）を発掘して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    elif init_m.startswith("🏭"):
                        if init_s != "（選択してください）":
                            st.session_state["_ai_override_sku"] = init_s
                            st.session_state["_ai_pending_prompt"] = f"{init_s} の在庫と確保数を教えて"
                        else:
                            st.session_state["_ai_pending_prompt"] = "確保割れ・要発注の在庫アラートを一覧で出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                    else:
                        st.warning("メニューに合わせて得意先または品番を選択してください。")
            mc1, mc2, mc3, mc4 = st.columns([2.6, 1.0, 1.0, 1.05])
            with mc1:
                init_cmp = st.multiselect(
                    "⚖️ 複数品番を選んで今すぐ徹底比較（例：ABO-2830A, ABO-2710A, ABO-20050）",
                    all_skus[:600],
                    format_func=lambda sk: f"{sk} ｜ {(jan_title_dict or {}).get(sk, '')[:20]}",
                    max_selections=8,
                    key="ai_init_cmp_skus",
                )
            with mc2:
                st.write("")
                if st.button("⚖️ 選択品番を比較", use_container_width=True, key="ai_init_cmp_go", disabled=len(init_cmp) < 2):
                    st.session_state["_ai_pending_prompt"] = f"{'と'.join(init_cmp)}を比較して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
            with mc3:
                st.write("")
                if st.button("🚽 先月の防災トイレ", use_container_width=True, key="ai_init_toilet_go"):
                    st.session_state["_ai_pending_prompt"] = "先月の防災トイレの売れ数を商品別と会社別で出して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
            with mc4:
                st.write("")
                if st.button("💡 12月の商品提案資料", use_container_width=True, key="ai_init_prop12_go"):
                    st.session_state["_ai_pending_prompt"] = "商品提案の12月の資料と進捗を出して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()
        if is_mobile_view and callable(ctx.get("render_mobile_other_views_footer")):
            ctx["render_mobile_other_views_footer"](AI_ASSISTANT_VIEW_NAME)
        st.stop()

    # ==========================================================
    # 🧭 パンくず履歴バー（PC表示のみ：スマホ時は上部直近履歴3件チップを使用）
    # ==========================================================
    act_idx = st.session_state["ai_ast_active_idx"]
    if not is_mobile_view:
        bc_cols = st.columns([1.0] * len(hist) + [0.75])
        for hi, h_it in enumerate(hist):
            h_title = str((h_it.get("result") or {}).get("title") or h_it["query"])
            short_t = h_title.split("_")[0][:11]
            is_cur = (hi == act_idx)
            with bc_cols[hi]:
                if st.button(
                    f"{'▶ ' if is_cur else ''}{hi + 1}. {short_t}",
                    key=f"ai_bc_{hi}",
                    type="primary" if is_cur else "secondary",
                    use_container_width=True,
                    help=f"質問: {h_it['query']} ({h_it['ts']})",
                ):
                    st.session_state["ai_ast_active_idx"] = hi
                    st.rerun()
        with bc_cols[-1]:
            if st.button("🧹 クリア", key="ai_bc_clear", use_container_width=True):
                st.session_state["ai_ast_history"] = []
                st.session_state["ai_ast_active_idx"] = -1
                st.rerun()

        # 💬 会話タイムライン（直近のやり取りをチャット形式で一覧表示・1クリック切替）
        if len(hist) >= 2:
            with st.expander(f"💬 チャット会話ログ（全 {len(hist)} 件のやり取りを振り返る）", expanded=False):
                for _ci, _ch in enumerate(hist):
                    _c_res = _ch.get("result") or {}
                    _c_title = str(_c_res.get("title") or "分析結果")
                    _c_kpis = _c_res.get("kpis") or []
                    _kpi_brief = " ｜ ".join(f"{k.get('label', '')}: {k.get('value', '')}" for k in _c_kpis[:3] if isinstance(k, dict) and k.get("value"))
                    _bg_cur = "#eff6ff" if _ci == act_idx else "#f8fafc"
                    _bd_cur = "#3b82f6" if _ci == act_idx else "#e2e8f0"
                    _tc1, _tc2 = st.columns([5.2, 1.0])
                    with _tc1:
                        st.markdown(
                            f"<div style='background:{_bg_cur}; border:1px solid {_bd_cur}; border-radius:8px; padding:7px 11px; margin-bottom:5px; font-size:12.5px;'>"
                            f"<div><b>👤 [{_ch.get('ts', '')}]</b> {str(_ch.get('query', '')).replace('<', '&lt;')}</div>"
                            f"<div style='color:#334155; margin-top:3px;'>🤖 <b>{_c_title}</b>"
                            + (f" — {_kpi_brief}" if _kpi_brief else "")
                            + "</div></div>",
                            unsafe_allow_html=True,
                        )
                    with _tc2:
                        if st.button("開く" if _ci != act_idx else "表示中", key=f"ai_chatlog_open_{_ci}", disabled=(_ci == act_idx), use_container_width=True):
                            st.session_state["ai_ast_active_idx"] = _ci
                            st.rerun()

    # ==========================================================
    # メインステージ（選択中の1件のみを集中表示！）
    # ==========================================================
    cur_item = hist[act_idx]
    cur_parsed = cur_item.get("parsed") or {}
    res = cur_item.get("result") or {}
    today_s = _now_jst_safe().strftime("%Y/%m/%d")
    today_fn = _now_jst_safe().strftime("%Y%m%d")

    st.markdown(f"#### 🎯 分析テーマ：`{cur_item['query']}`　`({cur_item['ts']})`")
    if cur_parsed.get("inherited_note"):
        st.caption(f"🔗 {cur_parsed['inherited_note']}（期間：{cur_parsed.get('period_label', '')}）")

    # ★ 📖 図解付き操作ヘルプ＆検索ガイド（操作手順・見積・CSV・検索方法の質問は1画面で図解即答！）
    if cur_parsed.get("intent") == "help_guide" or res.get("is_help_guide"):
        render_help_guide_panel(res, act_idx=act_idx)
        _finish_stage_and_stop()

    # ★ 外出先5秒即答 専用在庫チャットカード（intent == "inventory" かつ該当品番あり時はスクロールゼロで最上部即答！）
    if cur_parsed.get("intent") == "inventory":
        _stk_targets = list(cur_parsed.get("exact_skus") or [])
        for _, _phits in (cur_parsed.get("prefix_skus") or []):
            for _ph in _phits:
                if _ph not in _stk_targets:
                    _stk_targets.append(_ph)
        if not _stk_targets and isinstance(res.get("df"), pd.DataFrame) and not res["df"].empty and "商品コード" in res["df"].columns:
            _stk_targets = res["df"]["商品コード"].dropna().astype(str).head(10).tolist()
        if _stk_targets:
            for _rn_inv in (cur_parsed.get("resolution_notes") or []):
                st.caption(f"💡 {_rn_inv}")
            _stk_cust = (cur_parsed.get("customers") or [""])[0]
            render_instant_stock_chat_card(
                _stk_targets,
                req_qty=int(cur_parsed.get("req_qty") or 1),
                customer_name=_stk_cust,
                staff_name=active_bookmark_staff or "",
                act_idx=act_idx,
                all_skus=all_skus,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                yayoi_kakuho_df=yayoi_kakuho_df,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                jan_master_dict=jan_master_dict,
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                est_cust_rank_map=est_cust_rank_map,
                rank_price_master_map=rank_price_master_map,
                rank_multipliers=ctx.get("EST_RANK_MULTIPLIERS"),
                norm_comp_fn=_norm_comp_key_strict,
                normalize_rank_fn=ctx.get("_normalize_cust_rank_label"),
                b2b_rt_summary=b2b_rt_summary,
                freshness_info=freshness_info,
                render_universal_table_fn=render_universal_table,
                is_mobile_view=is_mobile_view,
                client_safe_mode=client_safe_mode,
            )
            # 翌朝8:30自動答え合わせログ（翌朝のロジザード実 avail_qty と同一基準：avail_qty - b2b_net_deduct を予測保存）
            _rt_log_dir = ctx.get("GDRIVE_SYNC_DIR") or ctx.get("BASE_DIR") or ""
            if _rt_log_dir and logi_inv_map:
                try:
                    _pred_map = {}
                    for _psk in _stk_targets[:20]:
                        _inf_p = compute_pseudo_rt_sku_stock(
                            _psk,
                            logi_inv_map=logi_inv_map,
                            yayoi_kakuho_map=yayoi_kakuho_map,
                            hacchu_master_map=hacchu_master_map,
                            b2b_rt_summary=b2b_rt_summary,
                            freshness_info=freshness_info,
                        )
                        _pred_map[_psk] = max(0, int(_inf_p["avail_qty"]) - int(_inf_p["b2b_net_deduct"]))
                    record_and_verify_rt_stock_log(
                        os.path.join(_rt_log_dir, "_rt_stock_verify_log.json"),
                        anchor_date_str=b2b_rt_summary.get("anchor_date_str", ""),
                        sku_predictions=_pred_map,
                        actual_logi_map=logi_inv_map,
                    )
                except Exception:
                    pass
            # ヒット品番の在庫・発注検討一覧表（PCは初期展開、スマホはヒーローカード優先で折りたたみ）
            if isinstance(res.get("df"), pd.DataFrame) and not res["df"].empty:
                with st.expander(f"📋 ヒット品番の在庫・発注検討一覧表（{len(res['df']):,}件）", expanded=(not is_mobile_view)):
                    st.caption("💡 「弥生確保数（在庫確保）」の赤字リンクをクリックすると、誰の確保か（弥生・スマレジ在庫確保明細）をポップアップ表示します。")
                    render_clickable_inventory_table_with_kakuho_popup(
                        mask_df_for_client_safe_mode(res["df"].head(200)) if client_safe_mode else res["df"].head(200),
                        yayoi_kakuho_df=yayoi_kakuho_df,
                        jan_title_dict=jan_title_dict,
                        render_universal_table_fn=render_universal_table,
                        max_h=340,
                        comp_key=f"ai_inv_tbl_kakuho_{act_idx}",
                        is_mobile_view=is_mobile_view,
                        client_safe_mode=client_safe_mode,
                    )
                if is_mobile_view and _stk_targets:
                    if st.button(f"📋 発注検討表で {_stk_targets[0]} を見る", key=f"ai_mob_jump_proc_{act_idx}", use_container_width=True):
                        st.session_state["_jump_proc_sku"] = str(_stk_targets[0])
                        st.session_state["active_view_mode"] = "📦 発注検討表"
                        st.rerun()
            _finish_stage_and_stop()

    # ★ 在庫照会で1件もヒットしなかった場合：原因診断＋類似候補（品番・商品名＋得意先カナ/部分一致）＋0件ログ記録
    if cur_parsed.get("intent") == "inventory":
        _inv_df_chk = res.get("df")
        if not (isinstance(_inv_df_chk, pd.DataFrame) and not _inv_df_chk.empty):
            if callable(record_zero_hit_query_fn):
                try:
                    record_zero_hit_query_fn(cur_item["query"], is_mobile=is_mobile_view)
                except Exception:
                    pass
            _kw_lbl = " / ".join(_format_clause_label(k) for k in (cur_parsed.get("product_keywords") or [])) or "（なし）"
            st.error("🔎 該当する在庫品番が見つかりませんでした。")
            st.markdown(
                f"- 解釈した検索条件：`{_kw_lbl}` ／ 品番：`{', '.join(cur_parsed.get('exact_skus') or []) or '（なし）'}`\n"
                f"- 照合対象：ロジザード登録 **{len(logi_inv_map or {}):,}品番** ／ 商品名マスタ **{len(jan_title_dict or {}):,}品番**\n"
                f"- 下の類似候補から1タップで再検索するか、商品名の一部・品番でお試しください。"
            )
            _pool_dbg = {}
            for _sk_d in set(list((logi_inv_map or {}).keys()) + list((jan_title_dict or {}).keys())):
                _nm_d = str((jan_title_dict or {}).get(_sk_d) or (logi_inv_map or {}).get(_sk_d, {}).get("name") or "").strip()
                if _nm_d:
                    _pool_dbg[_sk_d] = _nm_d
            _rec_inv = find_zero_hit_recovery_candidates(
                cur_item["query"],
                all_customers=all_customers,
                cust_kana_alias_map=cust_kana_alias_map,
                sku_title_map=_pool_dbg,
                max_items=3,
                is_inventory_context=True,
            )
            if _rec_inv:
                st.caption("💡 もしかして（1タップで再検索・品番/商品名/得意先）：")
                _rc_inv_cols = st.columns(len(_rec_inv))
                for _ri_i, _rc_it in enumerate(_rec_inv):
                    with _rc_inv_cols[_ri_i]:
                        if st.button(_rc_it["label"], key=f"ai_inv_rec_{act_idx}_{_ri_i}", use_container_width=True, help=f"{_rc_it['note']}：{_rc_it['value']}"):
                            if _rc_it["kind"] == "customer":
                                st.session_state["_ai_override_cust"] = _rc_it["value"]
                            else:
                                st.session_state["_ai_override_sku"] = _rc_it["value"]
                            st.session_state["_ai_pending_prompt"] = _rc_it["prompt"]
                            st.session_state["_ai_pending_fresh"] = True
                            st.rerun()
            _finish_stage_and_stop()

    # 1) 4つのKPIカード（商談モード時は原価・粗利KPIを自動非表示）
    _disp_kpis = mask_kpis_for_client_safe_mode(res.get("kpis") or []) if client_safe_mode else (res.get("kpis") or [])
    _render_kpi_cards_html(_disp_kpis)

    # 0件ヒット時（not_found）の1タップ復旧：品番・商品名＋得意先（カナ・部分一致）の類似候補3ボタン
    _rec_nf_cands = res.get("recovery_candidates") or []
    if _rec_nf_cands:
        st.caption("💡 もしかして（1タップで再検索・品番/商品名/得意先）：")
        _rnf_cols = st.columns(len(_rec_nf_cands))
        for _rni, _rnit in enumerate(_rec_nf_cands[:3]):
            with _rnf_cols[_rni]:
                if st.button(_rnit["label"], key=f"ai_nf_rec_{act_idx}_{_rni}", use_container_width=True, help=f"{_rnit['note']}：{_rnit['value']}"):
                    if _rnit["kind"] == "customer":
                        st.session_state["_ai_override_cust"] = _rnit["value"]
                    else:
                        st.session_state["_ai_override_sku"] = _rnit["value"]
                    st.session_state["_ai_pending_prompt"] = _rnit["prompt"]
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()

    # 関連拠点・別カテゴリ口座の1クリック切替（例：「アマゾンベンダー（アクセサリー）」⇔ 別口座、「和気産業(東京店)」⇔ 豊岡営業所）
    alt_custs = res.get("alt_customers") or []
    if alt_custs:
        ac_cols = st.columns([1.4] + [1.25] * min(len(alt_custs), 4))
        with ac_cols[0]:
            st.caption("🏢 関連拠点・別口座へ切替：")
        for ai, ac_nm in enumerate(alt_custs[:4]):
            with ac_cols[ai + 1]:
                if st.button(f"🏢 {ac_nm[:15]}", key=f"ai_alt_cur_{act_idx}_{ai}", use_container_width=True):
                    st.session_state["_ai_override_cust"] = ac_nm
                    st.session_state["_ai_pending_prompt"] = cur_item["query"]
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()

    # 言い換え通知＆キーワード切替
    for rn in (res.get("resolution_notes") or []):
        st.info(f"💡 {rn}")
    alt_kws = res.get("alt_keywords") or []
    if alt_kws:
        ak_cols = st.columns([1.4] + [1.2] * min(len(alt_kws), 4))
        with ak_cols[0]:
            st.caption("🔍 検索ワードを切り替え：")
        for aki, akw in enumerate(alt_kws[:4]):
            with ak_cols[aki + 1]:
                if st.button(f"🔎 「{akw}」のみ", key=f"ai_akw_cur_{act_idx}_{aki}", use_container_width=True):
                    p_str = (cur_parsed.get("period_label") or "").split("（")[0]
                    st.session_state["_ai_pending_prompt"] = f"{p_str}の{akw}の売れ数を商品別と会社別で出して"
                    st.session_state["_ai_pending_fresh"] = True
                    st.rerun()

    # 2) 営業参謀の診断・所見カード
    insights = res.get("insights") or []
    if insights:
        ins_items = []
        for x in insights:
            html_x = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', str(x)).replace('`', '')
            ins_items.append(f"<li style='margin-bottom:4px;'>{html_x}</li>")
        st.markdown(
            f"""
            <div style="background:#fffbeb; border:1px solid #f59e0b; border-left:5px solid #d97706; border-radius:10px; padding:11px 16px; margin:4px 0 12px 0;">
                <div style="font-weight:800; color:#92400e; font-size:13.5px; margin-bottom:5px;">💡 営業参謀の診断・会議共有ポイント</div>
                <ul style="margin:0; padding-left:18px; font-size:13px; color:#1e293b; line-height:1.58;">{''.join(ins_items)}</ul>
            </div>
            """,
            unsafe_allow_html=True,
        )
    elif res.get("summary_md"):
        st.markdown(res["summary_md"])

    if res.get("draft_text"):
        st.markdown("##### ✉️ 作成メール本文（右上のコピーボタンからそのまま貼り付けOK）")
        st.code(str(res["draft_text"]), language="text")

    # 2.2) 💬 会話を広げる「次の2手目」ワンクリック提案バー（打たずに分析をどんどん展開！）
    if not res.get("is_proposal_docs") and (cur_parsed.get("intent") != "not_found"):
        next_chips = []
        has_p_ctx = bool(cur_parsed.get("exact_skus") or cur_parsed.get("prefix_skus") or cur_parsed.get("product_keywords"))
        top_c1 = (res.get("top_customers") or [None])[0]
        top_s1 = (res.get("top_skus") or [None])[0]
        if has_p_ctx:
            next_chips.append(("📈📉 ここ1年で上がった・下がった社を見る", "ここ1年で売上が上がったところと下がったところを確認したい", False))
            next_chips.append(("💰 単価バラつき・安売りチェック", "ここ1年の単価バラつき・安売りしてる得意先をチェックして", False))
            next_chips.append(("🔗 一緒に売れる商品（ついで買い）", "ここ1年で一緒に売れる商品（ついで買い・セット提案）を発掘して", False))
            next_chips.append(("🏭 在庫・確保数を確認", "在庫と確保数を教えて", False))
        elif top_c1:
            short_c1 = str(top_c1).replace("株式会社", "㈱")[:10]
            next_chips.append((f"🔥 {short_c1} の商談1分ブリーフ", f"{top_c1} の商談準備（1分ブリーフ）を作って", True))
            next_chips.append((f"📈📉 {short_c1} のここ1年の増減商品", f"{top_c1} のここ1年で売上が上がったところと下がったところを確認したい", True))
            next_chips.append((f"💰 {short_c1} の単価バラつきチェック", f"{top_c1} のここ1年の単価バラつき・安売りチェックをして", True))
            next_chips.append((f"💡 {short_c1} に提案してない商品", f"{top_c1} で提案してない商品を出して", True))
        elif top_s1:
            next_chips.append(("📈📉 ここ1年で上がった・下がった同時比較", "ここ1年で売上が上がったところと下がったところを確認したい", False))
            next_chips.append((f"🔗 {top_s1} と一緒に売れる商品", f"{top_s1} と一緒に売れる商品（ついで買い）を発掘して", True))
            next_chips.append(("💰 単価バラつき・安売りチェック", "ここ1年の単価バラつき・安売りしてる得意先をチェックして", True))
            next_chips.append(("📅 来月・再来月の季節先取り予告", "来月・再来月の季節先取りヒット予告を出して", True))
        if next_chips:
            nc_cols = st.columns([1.05] + [1.2] * len(next_chips))
            with nc_cols[0]:
                st.caption("💬 会話を広げる（次の2手目）：")
            for nci, (nlbl, nprompt, nfresh) in enumerate(next_chips):
                with nc_cols[nci + 1]:
                    if st.button(nlbl, key=f"ai_next_chip_{act_idx}_{nci}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = nprompt
                        st.session_state["_ai_pending_fresh"] = nfresh
                        st.rerun()

        # 2.3) ⚡ 業務アクション直結バー（分析結果の得意先・品番をそのまま見積／価格変更CSV／発注検討表へ1クリック転送）
        _act_cust = (cur_parsed.get("customers") or [None])[0] or top_c1 or ""
        _act_skus = list(cur_parsed.get("exact_skus") or [])
        if not _act_skus:
            _act_skus = list((res.get("top_skus") or [])[:5])
        if _act_cust or _act_skus:
            _ac_btns = st.columns([1.05, 1.35, 1.45, 1.35])
            with _ac_btns[0]:
                st.caption("⚡ 業務へ直結：")
            with _ac_btns[1]:
                if st.button("📝 この条件で見積作成", key=f"ai_act_to_quote_{act_idx}", use_container_width=True):
                    st.session_state["_ai_transfer_to_quote"] = {
                        "tab": "quote",
                        "company": str(_act_cust),
                        "items": [{"sku": s, "qty": int(cur_parsed.get("req_qty") or 1), "price": None} for s in _act_skus[:8]],
                    }
                    st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
                    st.rerun()
            with _ac_btns[2]:
                if st.button("🏷️ 価格登録CSVへ送る", key=f"ai_act_to_lot_{act_idx}", use_container_width=True):
                    st.session_state["_ai_transfer_to_quote"] = {
                        "tab": "lot",
                        "company": str(_act_cust),
                        "raw_text": "\n".join(str(s) for s in _act_skus[:10]),
                    }
                    st.session_state["active_view_mode"] = "🧮 簡易見積＆利益シミュレーター"
                    st.rerun()
            with _ac_btns[3]:
                if _act_skus:
                    if st.button(f"📦 発注検討表({str(_act_skus[0])[:10]})", key=f"ai_act_to_proc_{act_idx}", use_container_width=True):
                        st.session_state["_jump_proc_sku"] = str(_act_skus[0])
                        st.session_state["active_view_mode"] = "📦 発注検討表"
                        st.rerun()

    # 2.5) 💡 商品提案・進捗管理ダッシュボードと完全同一の「提案年月切替＋ツリー一覧＆詳細資料パネル」！
    if res.get("is_proposal_docs"):
        _render_proposal_docs_attachment_viewer(
            res.get("matched_proposals") or [],
            prop_ctx,
            act_idx,
            current_user=active_bookmark_staff or "水原",
            all_proposals_list=_get_proposals_list_lazy(),
            filter_init=res.get("proposal_filter_init") or {},
        )
        tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
        if tabs_data:
            with st.expander("📊 会議資料出力（PowerPoint / Excel / Notebook用.md）＆ 担当者別ポイント集計表", expanded=False):
                safe_fn = re.sub(r'[\\/*?:"<>|]', '_', str(res.get("title", "商品提案資料")))[:55]
                pdl1, pdl2, pdl3 = st.columns(3)
                with pdl1:
                    st.download_button(
                        "📊 会議用 PowerPoint (.pptx)",
                        data=lambda _r=res, _q=cur_item["query"], _d=today_s: generate_sales_assistant_pptx_bytes(_r, query_text=_q, created_date=_d, mode="meeting"),
                        file_name=f"{safe_fn}_{today_fn}.pptx",
                        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                        use_container_width=True,
                        key=f"ai_pdoc_pptx_{act_idx}",
                    )
                with pdl2:
                    st.download_button(
                        f"📥 Excel（全{len(tabs_data)}シート）",
                        data=lambda _td=tabs_data, _sr=res.get("summary_rows"), _ins=insights: generate_multisheet_excel_bytes(
                            [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or f"シート{i+1}", td) for i, (tl, td) in enumerate(_td)],
                            summary_rows=_sr,
                            insights=_ins,
                            sort_by="sales",
                        ),
                        file_name=f"{safe_fn}_{today_fn}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key=f"ai_pdoc_xlsx_{act_idx}",
                    )
                with pdl3:
                    nb_txt_p = res.get("notebook_md") or ""
                    st.download_button("📘 Notebook用 (.md)", data=nb_txt_p.encode("utf-8"), file_name=f"{safe_fn}_{today_fn}.md", mime="text/markdown", use_container_width=True, key=f"ai_pdoc_md_{act_idx}")
                if len(tabs_data) > 1:
                    pt_tabs = st.tabs([tl for tl, _ in tabs_data])
                    for pti, (_, ptd) in enumerate(tabs_data):
                        with pt_tabs[pti]:
                            render_universal_table(ptd.head(300), max_h=340)
        _finish_stage_and_stop()

    # 3) 🔍 詳細確認・比較メニュー（KPI直下に統合！1クリック品番別詳細＋複数比較＋単体アクション＋条件切替）
    tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
    res_custs = []
    res_skus = []
    parent_cust_df = pd.DataFrame()
    for tl, td in tabs_data:
        if "得意先名" in td.columns:
            if parent_cust_df.empty and ("会社別" in str(tl) or "得意先" in str(tl)):
                parent_cust_df = td
            for c_v in td["得意先名"].dropna().astype(str).tolist():
                if c_v not in res_custs:
                    res_custs.append(c_v)
        if "商品コード" in td.columns:
            for s_v in td["商品コード"].dropna().astype(str).tolist():
                if s_v not in res_skus:
                    res_skus.append(s_v)
    sku_pool_all = res_skus + [s for s in all_skus if s not in res_skus]
    cust_pool_all = res_custs + [c for c in all_customers if c not in res_custs]
    s_ym_cur = cur_parsed.get("s_ym", "")
    e_ym_cur = cur_parsed.get("e_ym", "")
    ly_s_ym_cur = cur_parsed.get("ly_s_ym", "")
    ly_e_ym_cur = cur_parsed.get("ly_e_ym", "")
    period_label_cur = cur_parsed.get("period_label", "")

    with st.container(border=True):
        st.markdown("**🔍 詳細確認・比較メニュー（検索結果を残したまま 1クリック詳細・複数比較・条件変更）**")
        st_t1, st_t2, st_t3, st_t4, st_t5 = st.tabs([
            "⚡ 品番別詳細（1クリック切替）",
            "⚖️ 複数品番を並べて徹底比較",
            "🏢 複数会社を並べて徹底比較",
            "🎯 会社・商品の単体アクション",
            "🎚️ 期間・並び順・条件切替",
        ])

        # タブ1：親リストを消さずに ABO-2830A / ABO-2710A / ABO-20050 を1クリック切替！
        with st_t1:
            render_sku_oneclick_tab(
                act_idx=act_idx,
                res_skus=res_skus,
                sku_pool=sku_pool_all,
                parent_cust_df=parent_cust_df,
                df=df,
                s_ym=s_ym_cur,
                e_ym=e_ym_cur,
                ly_s_ym=ly_s_ym_cur,
                ly_e_ym=ly_e_ym_cur,
                period_label=period_label_cur,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                jan_master_dict=jan_master_dict,
                member_default_min_map=member_default_min_map,
                member_cust_sku_map=member_cust_sku_map,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                norm_comp_fn=_norm_comp_key_strict,
                render_universal_table=render_universal_table,
                generate_multisheet_excel_bytes_fn=generate_multisheet_excel_bytes,
                proposals_list=_get_proposals_list_lazy() if res_skus else [],
                prop_ctx=prop_ctx,
            )

        # タブ2：複数品番を並べて徹底比較（比較表＋12ヶ月重ね合わせ＋得意先×品番導入マトリクス＋PPTX/Excel）
        with st_t2:
            render_multi_sku_compare_tab(
                act_idx=act_idx,
                res_skus=res_skus,
                sku_pool=sku_pool_all,
                df=df,
                s_ym=s_ym_cur,
                e_ym=e_ym_cur,
                ly_s_ym=ly_s_ym_cur,
                ly_e_ym=ly_e_ym_cur,
                period_label=period_label_cur,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                member_default_min_map=member_default_min_map,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                render_universal_table=render_universal_table,
                generate_multisheet_excel_bytes_fn=generate_multisheet_excel_bytes,
            )

        # タブ3：複数会社を並べて徹底比較
        with st_t3:
            render_multi_cust_compare_tab(
                act_idx=act_idx,
                res_custs=res_custs,
                cust_pool=cust_pool_all,
                df=df,
                s_ym=s_ym_cur,
                e_ym=e_ym_cur,
                ly_s_ym=ly_s_ym_cur,
                ly_e_ym=ly_e_ym_cur,
                period_label=period_label_cur,
                render_universal_table=render_universal_table,
            )

        # タブ4：会社・商品の単体アクション（提案/値上げ/新商品/売れ数増減/100個以下）
        with st_t4:
            act_l, act_r = st.columns(2)
            with act_l:
                st.markdown("**🏢 得意先を選んで単体アクション（今回の結果が上位）**")
                cs1, cs2, cs3 = st.columns([2.2, 1.1, 1.0])
                with cs1:
                    solo_cust = st.selectbox(
                        "得意先を選択",
                        cust_pool_all[:600],
                        key=f"ai_solo_cust_{act_idx}",
                        label_visibility="collapsed",
                    ) if cust_pool_all else ""
                with cs2:
                    solo_c_period = st.selectbox("期間", ["今年度", "先月", "今月", "直近12ヶ月", "昨年度"], key=f"ai_solo_cp_{act_idx}", label_visibility="collapsed")
                with cs3:
                    solo_raise = st.number_input("値上%", min_value=0, max_value=50, value=10, step=5, key=f"ai_solo_rp_{act_idx}", label_visibility="collapsed")
                cb_a, cb_b, cb_c = st.columns(3)
                with cb_a:
                    if st.button("🏢 売上＆前年比", type="primary", key=f"ai_solo_c_go_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_c_period}の{solo_cust}の売上と前年比を出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with cb_b:
                    if st.button("🚨 提案済売れてない", key=f"ai_solo_c_ps_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} で提案してるけど売れてない商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with cb_c:
                    if st.button("📋 完全未提案", key=f"ai_solo_c_unp_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} で提案してない商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                cb_d, cb_e = st.columns(2)
                with cb_d:
                    if st.button("🆕 新商品で売れてない", key=f"ai_solo_c_new_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} で新商品で売れてない商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with cb_e:
                    if st.button("🏷️ 価格登録＆値上げ試算", key=f"ai_solo_c_pr_{act_idx}", use_container_width=True, disabled=not solo_cust):
                        st.session_state["_ai_override_cust"] = solo_cust
                        r_txt = f"（{solo_raise}%値上げ試算）" if solo_raise > 0 else ""
                        st.session_state["_ai_pending_prompt"] = f"{solo_cust} の現状の価格登録データを出して{r_txt}"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

            with act_r:
                st.markdown("**📦 商品を選んで単体アクション＆全体異常チェック**")
                ps1, ps2 = st.columns([2.4, 1.1])
                with ps1:
                    solo_sku = st.selectbox(
                        "品番を選択",
                        sku_pool_all[:600],
                        format_func=lambda sk: f"{sk} ｜ {(jan_title_dict or {}).get(sk, '')[:20]}",
                        key=f"ai_solo_sku_{act_idx}",
                        label_visibility="collapsed",
                    ) if sku_pool_all else ""
                with ps2:
                    solo_p_period = st.selectbox("期間", ["今年度", "先月", "今月", "直近12ヶ月", "昨年度"], key=f"ai_solo_pp_{act_idx}", label_visibility="collapsed")
                pb_a, pb_b, pb_c = st.columns(3)
                with pb_a:
                    if st.button("📦 この商品だけ分析", type="primary", key=f"ai_solo_p_go_{act_idx}", use_container_width=True, disabled=not solo_sku):
                        st.session_state["_ai_override_sku"] = solo_sku
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}の{solo_sku}の売れ数を商品別と会社別で出して"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_b:
                    if st.button("🏭 在庫・確保確認", key=f"ai_solo_inv_{act_idx}", use_container_width=True, disabled=not solo_sku):
                        st.session_state["_ai_override_sku"] = solo_sku
                        st.session_state["_ai_pending_prompt"] = f"{solo_sku} の在庫と確保数を教えて"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_c:
                    if st.button("🐢 売れ数100個以下", key=f"ai_solo_q100_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で売れ数が100個以下の商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                pb_d, pb_e, pb_f = st.columns(3)
                with pb_d:
                    if st.button("📉 売れ数ダウン商品", key=f"ai_solo_qdn_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で売れ数が下がってる商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_e:
                    if st.button("📈 売れ数アップ商品", key=f"ai_solo_qup_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で売れ数が上がってる商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()
                with pb_f:
                    if st.button("⚠️ 粗利率35%以下", key=f"ai_solo_m35_{act_idx}", use_container_width=True):
                        st.session_state["_ai_pending_prompt"] = f"{solo_p_period}で粗利率が35%以下の商品"
                        st.session_state["_ai_pending_fresh"] = True
                        st.rerun()

        # タブ5：切り口その場切替（期間・並び順・TOP件数・自社除外）
        with st_t5:
            f1, f2, f3, f4, f5 = st.columns([1.3, 1.4, 1.0, 1.1, 1.1])
            with f1:
                dd_period = st.selectbox("期間切替", ["（現在のまま）", "今月", "先月", "今年度", "直近6ヶ月", "直近12ヶ月", "昨年度"], key=f"ai_dd_p_{act_idx}")
            with f2:
                dd_sort = st.selectbox("並び順切替", ["（現在のまま）", "売れ数（数量）順", "販売金額順", "粗利額順", "粗利率低い順", "粗利率高い順", "前年比ダウン順"], key=f"ai_dd_so_{act_idx}")
            with f3:
                dd_topn = st.selectbox("件数制限", ["全件", "上位10件", "上位20件", "上位30件"], key=f"ai_dd_tn_{act_idx}")
            with f4:
                dd_exsk = st.checkbox("自社除外", value=bool(cur_parsed.get("exclude_smilekids")), key=f"ai_dd_sk_{act_idx}")
            with f5:
                st.write("")
                if st.button("⚡ 条件を再反映", type="primary", key=f"ai_dd_apply_{act_idx}", use_container_width=True):
                    parts = ["同じ条件で"]
                    if dd_period != "（現在のまま）":
                        parts.append(dd_period)
                    if dd_sort != "（現在のまま）":
                        parts.append(dd_sort)
                    if dd_topn != "全件":
                        parts.append(dd_topn)
                    if dd_exsk:
                        parts.append("スマイルキッズ除外")
                    st.session_state["_ai_pending_prompt"] = " ".join(parts) + "にして"
                    st.rerun()

    # 4) 📑 資料作成フォローセンター（PPTX・Excelはボタン押下時オンデマンド生成＋セッションキャッシュで表示0ms高速化！）
    if tabs_data:
        _dl_sig = f"{cur_item['query']}|{cur_item['ts']}|{len(tabs_data)}"
        _dl_cache = st.session_state.setdefault("_ai_dl_bytes_cache", {})
        if _dl_cache.get("sig") != _dl_sig:
            _dl_cache.clear()
            _dl_cache["sig"] = _dl_sig

        def _get_or_build_dl(slot_key, builder_fn):
            if slot_key not in _dl_cache:
                _dl_cache[slot_key] = builder_fn()
            return _dl_cache[slot_key]

        safe_fn = re.sub(r'[\\/*?:"<>|]', '_', str(res.get("title", "営業資料")))[:55]

        dl1, dl2, dl3 = st.columns(3)
        with dl1:
            if not client_safe_mode:
                st.download_button(
                    "📊 営業会議用 PowerPoint (.pptx)",
                    data=lambda _r=res, _q=cur_item["query"], _d=today_s: _get_or_build_dl(
                        "pptx_m",
                        lambda: generate_sales_assistant_pptx_bytes(_r, query_text=_q, created_date=_d, mode="meeting"),
                    ),
                    file_name=f"{safe_fn}_会議資料_{today_fn}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    type="primary",
                    use_container_width=True,
                    key=f"ai_dl_pptx_m_{act_idx}",
                    help="社内会議向け：KPIカード・編集可能グラフ・粗利・得意先シェア・所見つき",
                )
            else:
                st.caption("🕶️ 商談モード中：会議用資料は非表示")
        with dl2:
            st.download_button(
                "🤝 商談・提案書 PowerPoint (.pptx)",
                data=lambda _r=res, _q=cur_item["query"], _d=today_s: _get_or_build_dl(
                    "pptx_p",
                    lambda: generate_sales_assistant_pptx_bytes(_r, query_text=_q, created_date=_d, mode="proposal"),
                ),
                file_name=f"{safe_fn}_ご提案資料_{today_fn}.pptx",
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary" if client_safe_mode else "secondary",
                use_container_width=True,
                key=f"ai_dl_pptx_p_{act_idx}",
                help="お客様提出向け：粗利・原価・他社名を自動非表示にした安全な提案スライド",
            )
        with dl3:
            _xl_tabs_safe = [
                (tl, mask_df_for_client_safe_mode(td) if client_safe_mode else td)
                for tl, td in tabs_data
            ]
            st.download_button(
                f"📥 グラフ付Excel（全{len(tabs_data)}シート）",
                data=lambda _td=_xl_tabs_safe, _sr=res.get("summary_rows"), _ins=insights, _sb=res.get("sort_by", "sales"): _get_or_build_dl(
                    "xlsx_safe" if client_safe_mode else "xlsx",
                    lambda: generate_multisheet_excel_bytes(
                        [(re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', tl).split("（")[0].strip() or f"シート{i+1}", td) for i, (tl, td) in enumerate(_td)],
                        summary_rows=(None if client_safe_mode else _sr),
                        insights=(None if client_safe_mode else _ins),
                        sort_by=_sb,
                    ),
                ),
                file_name=f"{safe_fn}_{today_fn}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"ai_dl_xlsx_{act_idx}",
            )

        doc_kit = build_sales_document_kit(res, query_text=cur_item["query"])
        with st.expander("📝 資料作成フォロー（会議報告文・商談トーク台本・営業メール・AI/Notebook用.md を即コピー）", expanded=False):
            dt1, dt2, dt3, dt4 = st.tabs(["📋 会議・日報30秒報告", "🗣️ 商談トーク台本", "✉️ 営業メール文面", "📘 AI/Notebook用(.md)"])
            with dt1:
                st.code(doc_kit["meeting_brief"], language="text")
            with dt2:
                st.code(doc_kit["talk_script"], language="text")
            with dt3:
                st.code(doc_kit["mail_text"], language="text")
            with dt4:
                nb_txt = res.get("notebook_md") or ""
                if nb_txt:
                    st.download_button(
                        "💾 .mdファイル保存",
                        data=nb_txt.encode("utf-8"),
                        file_name=f"{safe_fn}_{today_fn}.md",
                        mime="text/markdown",
                        key=f"ai_dl_md_{act_idx}",
                    )
                    st.code(nb_txt[:12000], language="markdown")

        # 5) 📈 ビジュアル分析チャート（Plotly）
        _render_cockpit_charts(res)

        # 6) 📋 クリック対応 詳細データテーブル（🏢 得意先名クリック → 360°攻略カルテ ／ 📦 商品コードクリック → 360°商品カルテ即切替！）
        _click_fn = ctx.get("_clickable_prod_table_func")

        def _render_ai_result_table(t_df_in, tab_i):
            _t_safe = mask_df_for_client_safe_mode(t_df_in) if client_safe_mode else t_df_in
            has_click_cols = _click_fn is not None and ("得意先名" in _t_safe.columns or "商品コード" in _t_safe.columns)
            if has_click_cols:
                st.caption("👆 表内の **🏢 得意先名** をクリックすると下に『取引先別詳細』、**📦 商品コード** をクリックすると上の『品番別詳細』が開きます。")
                ev = render_clickable_ai_table(_t_safe.head(250), _click_fn, comp_key=f"ai_res_clk_{act_idx}_{tab_i}", max_h=420)
                if ev and isinstance(ev, dict) and ev.get("sku"):
                    ts_k = f"_ai_tbl_clk_ts_{act_idx}_{tab_i}"
                    if ev.get("ts", 0) != st.session_state.get(ts_k, 0):
                        st.session_state[ts_k] = ev.get("ts", 0)
                        raw_tok = str(ev["sku"])
                        if raw_tok.startswith("CUST::"):
                            st.session_state[f"_ai_clicked_cust_{act_idx}"] = raw_tok[6:]
                            st.rerun()
                        elif raw_tok.startswith("SKU::"):
                            picked_sk_c = raw_tok[5:]
                            st.session_state[f"_ai_pending_inline_sku_{act_idx}"] = picked_sk_c
                            st.toast(f"📦 「{picked_sk_c}」を上の『⚡ 品番別詳細』へセットしました！")
                            st.rerun()
            else:
                render_universal_table(_t_safe.head(300), max_h=420)

        if len(tabs_data) == 1:
            _render_ai_result_table(tabs_data[0][1], 0)
        else:
            ui_tabs = st.tabs([tl for tl, _ in tabs_data])
            for ti, (_, t_df) in enumerate(tabs_data):
                with ui_tabs[ti]:
                    _render_ai_result_table(t_df, ti)

        # 6.5) 🏢 表からクリックされた得意先の『360°攻略カルテ』をその場で展開！
        clicked_cust_nm = st.session_state.get(f"_ai_clicked_cust_{act_idx}", "")
        if clicked_cust_nm:
            c_dos = build_customer_ace_dossier(
                [clicked_cust_nm], clicked_cust_nm, df,
                s_ym_cur, e_ym_cur, ly_s_ym_cur, ly_e_ym_cur, period_label_cur,
                member_cust_sku_map=member_cust_sku_map,
                member_default_min_map=member_default_min_map,
                est_cust_rank_map=est_cust_rank_map,
                cost_master_dict=cost_master_dict,
                jan_title_dict=jan_title_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                norm_comp_fn=_norm_comp_key_strict,
            )
            render_customer_ace_dossier_panel(
                c_dos,
                act_idx=act_idx,
                render_universal_table=render_universal_table,
                generate_multisheet_excel_bytes_fn=generate_multisheet_excel_bytes,
            )

    _finish_stage_and_stop()
