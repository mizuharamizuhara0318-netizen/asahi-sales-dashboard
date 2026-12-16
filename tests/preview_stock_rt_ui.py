# -*- coding: utf-8 -*-
"""
自宅PC UI確認用：疑似リアルタイム在庫 ＆ 5秒即答 在庫チャット プレビュー（100%ダミーデータ）
- 実データCSV/Parquet・認証情報（secrets.toml等）は一切読み込みません。
- 本番と同一の計算エンジン（core/inventory_calc.py）と
  本番と同一の即答カードUI（views/stock_chat_card.py）をそのまま描画します。

起動方法:
  python -m streamlit run tests/preview_stock_rt_ui.py --server.port 8502
"""
from datetime import datetime, timedelta
import os
import re
import sys

import pandas as pd
import streamlit as st

_ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT_DIR not in sys.path:
    sys.path.insert(0, _ROOT_DIR)

from core.inventory_calc import (
    build_stock_quick_reply_and_internal_memo,
    compute_pseudo_rt_sku_stock,
    evaluate_four_source_freshness,
    find_instock_alternative_skus,
    find_same_series_skus,
    parse_logizard_dataframe_into_map,
    sanitize_b2b_orders_for_rt_stock,
)
from views.stock_chat_card import render_instant_stock_chat_card


def _render_improved_stock_card(
    target_skus,
    *,
    req_qty,
    customer_name,
    sc,
    is_mobile_view=False,
):
    """
    改善UI案：
      上段4箱を独立表示（①ロジザード在庫 ②スマレジ注文数 ③弥生確保 ④未検品在庫）
      下段2箱で答えを表示（✅フリー在庫［即納目安＋未検品込み］ ／ 🚢次回入荷予定）
    """
    import html as _html

    def _e(v):
        return _html.escape(re.sub(r"[\r\n]+", " ", str(v or "")).strip())

    fresh = sc["freshness"]
    f_bg = "#ecfdf5" if fresh["grade"] == "A" else ("#fffbeb" if fresh["grade"] == "B" else "#fef2f2")
    f_bd = "#6ee7b7" if fresh["grade"] == "A" else ("#fcd34d" if fresh["grade"] == "B" else "#fca5a5")
    f_tx = "#065f46" if fresh["grade"] == "A" else ("#92400e" if fresh["grade"] == "B" else "#991b1b")
    st.markdown(
        f"<div style='background:{f_bg}; border:1px solid {f_bd}; border-radius:8px; padding:6px 11px; "
        f"font-size:12px; color:{f_tx}; font-weight:700; margin-bottom:8px;'>"
        f"📡 {_e(fresh.get('summary_line') or fresh.get('grade_label', ''))}"
        f"</div>",
        unsafe_allow_html=True,
    )
    if fresh.get("grade") == "C" and fresh.get("reasons"):
        st.warning("⚠️ " + " ／ ".join(fresh["reasons"]) + "（誤回答防止のため「🟢即納OK」を自動ロックしています）")

    sel_k = "_preview_imp_sku"
    if st.session_state.get(sel_k) not in target_skus:
        st.session_state[sel_k] = target_skus[0]
    active_sk = st.session_state[sel_k]
    if len(target_skus) > 1:
        sw_cols = st.columns(2 if is_mobile_view else len(target_skus))
        for idx_s, s_opt in enumerate(target_skus):
            with sw_cols[idx_s % len(sw_cols)]:
                if st.button(
                    f"{'▶ ' if s_opt == active_sk else '📦 '}{s_opt}",
                    key=f"imp_sw_{idx_s}_{s_opt}",
                    type="primary" if s_opt == active_sk else "secondary",
                    use_container_width=True,
                ):
                    st.session_state[sel_k] = s_opt
                    st.rerun()

    info = compute_pseudo_rt_sku_stock(
        active_sk,
        req_qty=req_qty,
        logi_inv_map=sc["logi_inv_map"],
        yayoi_kakuho_map=sc["yayoi_kakuho_map"],
        hacchu_master_map=sc["hacchu_master_map"],
        jan_title_dict=sc["jan_title_dict"],
        b2b_rt_summary=sc["b2b_rt"],
        freshness_info=fresh,
    )
    jan_cd = str((sc["jan_master_dict"] or {}).get(active_sk, "") or "-")
    disc_badge = (
        " <span style='background:#dc2626; color:#fff; padding:2px 7px; border-radius:4px; font-size:11px;'>処分品</span>"
        if info["is_discontinued"] else ""
    )
    req_txt = f"ご希望 {info['req_qty']:,}個 → " if info["req_qty"] > 1 else ""
    logi_after_smaregi = int(info["avail_qty"]) - int(info["b2b_net_deduct"])
    free_with_uninsp = int(info["after_uninsp"])
    h_inf = (sc["hacchu_master_map"] or {}).get(active_sk, {})
    safety_stock = int(h_inf.get("safety_stock", 0) or 0)
    ov_qty, ov_list = _detect_yayoi_b2b_overlaps(
        sc["yayoi_kakuho_df"], sc.get("b2b_orders_raw") or {}, active_sk
    )
    offset_mode = bool(st.session_state.get("_preview_overlap_offset", False))
    disp_free = int(info["rt_imm_free"]) + (ov_qty if offset_mode else 0)
    free_with_uninsp = int(info["after_uninsp"]) + (ov_qty if offset_mode else 0)
    # 安全在庫は「未検品を足した合計フリー在庫（free_with_uninsp）」から計算する
    safe_margin_qty = free_with_uninsp - safety_stock
    after_req_rem = free_with_uninsp - int(info["req_qty"])
    hits_safety_stock = (
        safety_stock > 0
        and free_with_uninsp >= int(info["req_qty"])
        and after_req_rem < safety_stock
    )
    memo_txt = f" ｜ 📝 {_e(info['decision_memo'])}" if info.get("decision_memo") else ""

    if safety_stock > 0:
        if free_with_uninsp < safety_stock:
            short_safe = safety_stock - free_with_uninsp
            safe_badge_html = (
                f'<span style="background:#fef2f2; color:#b91c1c; border:1px solid #fca5a5; '
                f'padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:800;">'
                f'🚨 安全在庫割れ注意（安全在庫 {safety_stock:,}個 に対し未検込み計 {free_with_uninsp:,}個：−{short_safe:,}個）</span>'
            )
        elif hits_safety_stock:
            safe_badge_html = (
                f'<span style="background:#fffbeb; color:#b45309; border:1px solid #fde68a; '
                f'padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:800;">'
                f'⚠️ {info["req_qty"]:,}個出荷で未検込み残{after_req_rem:,}個（安全在庫{safety_stock:,}個を下回ります）</span>'
            )
        else:
            safe_badge_html = (
                f'<span style="background:#ecfdf5; color:#047857; border:1px solid #a7f3d0; '
                f'padding:2px 9px; border-radius:999px; font-size:11.5px; font-weight:800;">'
                f'🛡️ 安全在庫 {safety_stock:,}個を確保（未検込み余裕枠 {safe_margin_qty:,}個）</span>'
            )
    else:
        safe_badge_html = '<span style="font-size:11px; color:#64748b;">🛡️ 安全在庫：設定なし</span>'

    card_html = "".join([
        f'<div style="background:#ffffff; border:2px solid {info["status_color"]}; border-radius:12px; padding:14px 16px; margin-bottom:10px; box-shadow:0 2px 6px rgba(15,23,42,0.08);">',
        # ヘッダー行
        '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">',
        '<div>',
        f'<span style="font-size:18px; font-weight:900; color:#0f172a;">📦 {_e(info["sku"])}</span>',
        f'<span style="font-size:14px; font-weight:700; color:#334155; margin-left:6px;">{_e(info["name"])}</span>',
        disc_badge,
        f'<div style="font-size:11.5px; color:#64748b; margin-top:2px;">JAN: {_e(jan_cd)} ｜ 倉庫: {_e(info["wh_str"])}{memo_txt}</div>',
        '</div>',
        f'<div style="background:{info["status_color"]}; color:#ffffff; font-size:15px; font-weight:900; padding:6px 14px; border-radius:999px;">{_e(req_txt + info["status_label"])}</div>',
        '</div>',
        # 上段4箱：4つの元データを完全に独立表示（±記号なし）
        '<div style="display:flex; flex-wrap:wrap; gap:8px; margin-top:11px;">',
        '<div style="flex:1; min-width:130px; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#334155; font-weight:700;">① 🏭 ロジザード在庫</div>',
        f'<div style="font-size:20px; font-weight:900; color:#0f172a;">{info["avail_qty"]:,} 個</div>',
        f'<div style="font-size:11px; color:#475569;">青山 {info["aoyama_avail"]:,} / 名古屋 {info["nagoya_avail"]:,}</div>',
        '</div>',
        '<div style="flex:1; min-width:130px; background:#fff7ed; border:1px solid #fed7aa; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#9a3412; font-weight:700;">② 🛒 スマレジ注文数</div>',
        f'<div style="font-size:20px; font-weight:900; color:#ea580c;">{info["b2b_net_deduct"]:,} 個</div>',
        f'<div style="font-size:11px; color:#9a3412;">当日済 {info["b2b_shipped_today"]:,} ・ 未出荷 {info["b2b_unshipped"]:,}</div>',
        '</div>',
        '<div style="flex:1; min-width:120px; background:#fef2f2; border:1px solid #fecaca; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#991b1b; font-weight:700;">③ 🔒 弥生確保数</div>',
        f'<div style="font-size:20px; font-weight:900; color:#dc2626;">{info["yayoi_res"]:,} 個</div>',
        '<div style="font-size:11px; color:#991b1b;">得意先への引当確保分</div>',
        '</div>',
        '<div style="flex:1; min-width:120px; background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:8px 10px;">',
        '<div style="font-size:11px; color:#92400e; font-weight:700;">④ 🔍 未検品在庫</div>',
        f'<div style="font-size:20px; font-weight:900; color:#b45309;">{info["uninspected_qty"]:,} 個</div>',
        '<div style="font-size:11px; color:#92400e;">検品完了で出荷可能へ</div>',
        '</div>',
        '</div>',
        # 下段2箱：算出結果（フリー在庫数＋安全在庫チェック ／ 次回入荷予定）
        '<div style="display:flex; flex-wrap:wrap; gap:8px; margin-top:8px;">',
        '<div style="flex:1.5; min-width:240px; background:#f0fdf4; border:2px solid #86efac; border-radius:8px; padding:9px 12px;">',
        '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:6px;">',
        '<span style="font-size:11.5px; color:#166534; font-weight:800;">✅ フリー在庫数（今すぐ出荷できる目安）</span>',
        safe_badge_html,
        '</div>',
        '<div style="display:flex; flex-wrap:wrap; align-items:baseline; gap:12px; margin-top:3px;">',
        f'<span style="font-size:24px; font-weight:900; color:{"#dc2626" if (safety_stock > 0 and free_with_uninsp < safety_stock) else "#15803d"};">{disp_free:,} 個</span>',
        f'<span style="font-size:12px; color:{"#b91c1c" if (safety_stock > 0 and free_with_uninsp < safety_stock) else "#166534"}; font-weight:700;">（未検品込みフリー：{free_with_uninsp:,} 個）</span>',
        '</div>',
        f'<div style="font-size:11px; color:#15803d; margin-top:3px;">📐 ロジザード {info["avail_qty"]:,} − スマレジ注文 {info["b2b_net_deduct"]:,}（＝実動残 {logi_after_smaregi:,}） − 弥生確保 {info["yayoi_res"]:,}{f" ＋ 重複相殺 {ov_qty:,}" if (offset_mode and ov_qty > 0) else ""} ＝ <b>{disp_free:,}個</b></div>',
        '</div>',
        '<div style="flex:1; min-width:180px; background:#eff6ff; border:1px solid #bfdbfe; border-radius:8px; padding:9px 12px;">',
        '<div style="font-size:11.5px; color:#1e40af; font-weight:800;">🚢 次回入荷予定</div>',
        f'<div style="font-size:22px; font-weight:900; color:#1d4ed8; margin-top:2px;">{info["incoming_qty"]:,} 個</div>',
        f'<div style="font-size:11px; color:#1e40af; margin-top:3px;">予定日：<b>{_e(info["incoming_date"] or "未定")}</b> ｜ 入荷込み計：{info["after_inc"]:,}個</div>',
        '</div>',
        '</div>',
        '</div>',
    ])
    st.markdown(card_html, unsafe_allow_html=True)

    if ov_qty > 0:
        ov_summary = " ／ ".join(
            f"{x['得意先名']}（弥生確保 {x['弥生確保']:,}個 ⇄ スマレジ発送待ち {x['スマレジ発送待ち']:,}個）"
            for x in ov_list
        )
        if offset_mode:
            st.info(
                f"🔗 **かぶり自動相殺ON（対策①）**：{ov_summary} の重複 **{ov_qty:,}個** を相殺して表示中です。"
            )
        else:
            st.warning(
                f"⚠️ **重複注意（対策①・安全側表示中）**：{ov_summary} が弥生確保とスマレジ発送待ちの両方にあります。"
                f"同一案件なら二重引きのため、実質フリー在庫は **＋{ov_qty:,}個（計 {int(info['rt_imm_free']) + ov_qty:,}個）** です。"
            )

    if safety_stock > 0 and free_with_uninsp < safety_stock:
        st.error(
            f"🚨 **安全在庫割れ注意**：未検品込みフリー在庫（**{free_with_uninsp:,}個**）が、発注検討表の安全在庫（**{safety_stock:,}個**）を "
            f"**{safety_stock - free_with_uninsp:,}個** 下回っています。大口受注時は欠品リスクに注意してください。"
        )
    elif hits_safety_stock:
        st.warning(
            f"🛡️ **安全在庫アラート**：{info['req_qty']:,}個出荷すると未検品込みの残りが **{after_req_rem:,}個** になり、"
            f"発注検討表の安全在庫（**{safety_stock:,}個**）を下回ります。出荷自体は可能ですが、通常販売の欠品に注意し発注検討をおすすめします。"
        )

    if info["split_plan"]:
        st.info(f"📦 {info['split_plan']}")

    cust_reply, int_memo = build_stock_quick_reply_and_internal_memo(
        info, customer_name=customer_name, unit_price=None, staff_name="水原"
    )
    sub_k = sc["yayoi_kakuho_df"]
    sub_k = sub_k[sub_k["商品コード"] == active_sk] if (sub_k is not None and not sub_k.empty) else pd.DataFrame()
    t1, t2, t3 = st.tabs([
        "✉️ お客様返信文（社外秘マスク済）",
        "📌 社内確保依頼メモ",
        f"🔒 誰の確保か？（{len(sub_k)}件）",
    ])
    with t1:
        st.code(cust_reply, language="text")
    with t2:
        st.code(int_memo, language="text")
    with t3:
        if not sub_k.empty:
            st.dataframe(sub_k, use_container_width=True, hide_index=True)
        else:
            st.info("該当品番の弥生確保明細はありません。")


st.set_page_config(
    page_title="【ダミーUI確認】疑似RT在庫 ＆ 5秒即答チャット",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        .preview-hdr {
            background: linear-gradient(90deg, #0f172a, #1d4ed8);
            color: #ffffff; padding: 10px 16px; border-radius: 8px;
            font-size: 17px; font-weight: 800; margin-bottom: 10px;
            display: flex; justify-content: space-between; align-items: center;
        }
        .preview-badge {
            background: #16a34a; color: #fff; font-size: 11px;
            padding: 3px 9px; border-radius: 999px; font-weight: 700;
        }
    </style>
    <div class="preview-hdr">
        <span>📦 疑似リアルタイム在庫 ＆ 5秒即答カード UIプレビュー</span>
        <span class="preview-badge">🧪 100%ダミーデータ専用</span>
    </div>
    """,
    unsafe_allow_html=True,
)


def _norm_comp_dummy(s):
    return re.sub(r"[\s\u3000株式会社\(\)（）]+", "", str(s or "")).strip()


def _detect_yayoi_b2b_overlaps(yayoi_kakuho_df, b2b_orders_map, target_sku):
    """
    対策①：(正規化得意先名 × 商品コード) で「弥生確保」と「スマレジ未出荷（発送待ち）」のかぶりを検知する純粋関数。
    返り値: (overlap_total_qty, overlap_details_list)
    """
    if yayoi_kakuho_df is None or yayoi_kakuho_df.empty or not b2b_orders_map:
        return 0, []
    sub_y = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"] == target_sku]
    if sub_y.empty:
        return 0, []
    yayoi_by_comp = {}
    yayoi_disp_name = {}
    for _, r in sub_y.iterrows():
        raw_c = str(r.get("得意先名", "") or "").strip()
        nc = _norm_comp_dummy(raw_c)
        q = int(r.get("確保残数", 0) or 0)
        if nc and q > 0:
            yayoi_by_comp[nc] = yayoi_by_comp.get(nc, 0) + q
            yayoi_disp_name.setdefault(nc, raw_c)

    b2b_unship_by_comp = {}
    for _, od in (b2b_orders_map or {}).items():
        if not isinstance(od, dict):
            continue
        st_nm = str(od.get("order_status_name", "") or "")
        if "キャンセル" in st_nm or "取消" in st_nm:
            continue
        if str(od.get("commit_date", "") or "").strip():
            continue  # 発送待ち（未出荷）のみ対象
        nc = _norm_comp_dummy(od.get("order_company_name", ""))
        if not nc:
            continue
        for dt_row in (od.get("details") or []):
            if str(dt_row.get("product_code", "") or "").strip() == target_sku:
                q = int(dt_row.get("product_quantity", 0) or 0)
                if q > 0:
                    b2b_unship_by_comp[nc] = b2b_unship_by_comp.get(nc, 0) + q

    overlaps = []
    tot_ov = 0
    for nc, yq in yayoi_by_comp.items():
        bq = b2b_unship_by_comp.get(nc, 0)
        if bq > 0:
            ov = min(yq, bq)
            tot_ov += ov
            overlaps.append({
                "得意先名": yayoi_disp_name.get(nc, nc),
                "弥生確保": yq,
                "スマレジ発送待ち": bq,
                "かぶり疑い": ov,
            })
    return tot_ov, overlaps


def _norm_rank_dummy(s):
    return str(s or "").strip()


def _build_dummy_scenario(scenario_key):
    """時間帯ごとのダミーデータ（ロジザードCSV・弥生確保・発注検討・B2B注文）を生成"""
    base_day = datetime(2026, 12, 17, 9, 0, 0)
    next_day = base_day + timedelta(days=1)

    # 翌朝9:00シナリオのみ、前日14時出荷分（DMY-08PK: 120個、DMY-105: 40個）がロジザード在庫から減った状態にする
    is_next_morning = (scenario_key == "next_0900")

    ao_rows = [
        # DMY-08PK: 定番品（青山＋名古屋、未検品あり、次回入荷予定あり）
        {
            "商品ID": "DMY-08PK",
            "商品名": "ダミー防災トイレセット（ピンク）",
            "倉庫名": "三重青山倉庫",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 280 if is_next_morning else 400,
            "出荷可能数": 280 if is_next_morning else 400,
            "入荷予定数": 500,
        },
        {
            "商品ID": "DMY-08PK",
            "商品名": "ダミー防災トイレセット（ピンク）",
            "倉庫名": "三重青山倉庫",
            "品質区分ID": 2,
            "在庫数(引当数を含む)": 80,
            "出荷可能数": 0,
            "入荷予定数": 500,  # 複数行重複加算バグ防止の検証も兼ねる
        },
        # DMY-08BL: 同シリーズ色違い（在庫潤沢）
        {
            "商品ID": "DMY-08BL",
            "商品名": "ダミー防災トイレセット（ブルー）",
            "倉庫名": "三重青山倉庫",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 450,
            "出荷可能数": 450,
            "入荷予定数": 0,
        },
        # DMY-105: 未検品＋入荷予定＋弥生確保あり
        {
            "商品ID": "DMY-105",
            "商品名": "ダミーLED防犯ライト（充電式）",
            "倉庫名": "三重青山倉庫",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 140 if is_next_morning else 180,
            "出荷可能数": 140 if is_next_morning else 180,
            "入荷予定数": 300,
        },
        {
            "商品ID": "DMY-105",
            "商品名": "ダミーLED防犯ライト（充電式）",
            "倉庫名": "三重青山倉庫",
            "品質区分ID": 2,
            "在庫数(引当数を含む)": 60,
            "出荷可能数": 0,
            "入荷予定数": 300,
        },
        # DMY-999: 処分品（在庫少・代替品提案確認用）
        {
            "商品ID": "DMY-999",
            "商品名": "ダミー防災トイレ旧型（処分品）",
            "倉庫名": "三重青山倉庫",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 35,
            "出荷可能数": 35,
            "入荷予定数": 0,
        },
    ]

    ng_rows = [
        {
            "商品ID": "DMY-08PK",
            "商品名": "ダミー防災トイレセット（ピンク）",
            "倉庫名": "名古屋センター",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 150,
            "出荷可能数": 150,
            "入荷予定数": 0,
        },
        {
            "商品ID": "DMY-08BL",
            "商品名": "ダミー防災トイレセット（ブルー）",
            "倉庫名": "名古屋センター",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 220,
            "出荷可能数": 220,
            "入荷予定数": 0,
        },
        {
            "商品ID": "DMY-105",
            "商品名": "ダミーLED防犯ライト（充電式）",
            "倉庫名": "名古屋センター",
            "品質区分ID": 1,
            "在庫数(引当数を含む)": 50,
            "出荷可能数": 50,
            "入荷予定数": 0,
        },
    ]

    logi_map = {}
    parse_logizard_dataframe_into_map(pd.DataFrame(ao_rows), logi_map)
    parse_logizard_dataframe_into_map(pd.DataFrame(ng_rows), logi_map)

    yayoi_kakuho_df = pd.DataFrame([
        {
            "商品コード": "DMY-08PK",
            "商品名": "ダミー防災トイレセット（ピンク）",
            "受注日": "2026/12/10",
            "受注番号": "Y-9001",
            "得意先名": "ダミー丸藤商事株式会社",
            "担当者": "水原",
            "倉庫": "青山",
            "確保残数": 100,
            "納入期日": "2026/12/25",
            "備考": "年末キャンペーン分確保",
        },
        {
            "商品コード": "DMY-105",
            "商品名": "ダミーLED防犯ライト（充電式）",
            "受注日": "2026/12/12",
            "受注番号": "Y-9002",
            "得意先名": "ダミー防災流通株式会社",
            "担当者": "小泉",
            "倉庫": "青山",
            "確保残数": 80,
            "納入期日": "2026/12/22",
            "備考": "店舗初回導入分",
        },
    ])
    yayoi_kakuho_map = yayoi_kakuho_df.groupby("商品コード")["確保残数"].sum().to_dict()

    hacchu_master_map = {
        "DMY-08PK": {
            "order_point": 300,
            "safety_stock": 100,
            "incoming_date": "2026/12/24",
            "sheet_incoming": 500,
            "discontinued": "",
            "decision": "12/24 リピート500個入荷確定",
        },
        "DMY-08BL": {
            "order_point": 250,
            "safety_stock": 120,
            "incoming_date": "",
            "sheet_incoming": 0,
            "discontinued": "",
            "decision": "在庫適正",
        },
        "DMY-105": {
            "order_point": 200,
            "safety_stock": 200,
            "incoming_date": "2026/12/28",
            "sheet_incoming": 300,
            "discontinued": "",
            "decision": "年末前倒し入荷交渉中",
        },
        "DMY-999": {
            "order_point": 0,
            "safety_stock": 0,
            "incoming_date": "",
            "sheet_incoming": 0,
            "discontinued": "処分品",
            "decision": "現品限り・後継はDMY-08シリーズ",
        },
    }

    jan_title_dict = {
        "DMY-08PK": "ダミー防災トイレセット（ピンク）",
        "DMY-08BL": "ダミー防災トイレセット（ブルー）",
        "DMY-105": "ダミーLED防犯ライト（充電式）",
        "DMY-999": "ダミー防災トイレ旧型（処分品）",
    }
    jan_master_dict = {
        "DMY-08PK": "4900000000081",
        "DMY-08BL": "4900000000082",
        "DMY-105": "4900000001051",
        "DMY-999": "4900000009999",
    }
    member_cust_sku_map = {
        ("サンプル商事株式会社", "DMY-08PK"): 680,
        ("サンプル商事株式会社", "DMY-08BL"): 680,
        ("テスト物産株式会社", "DMY-105"): 920,
    }
    member_default_min_map = {
        "DMY-08PK": 650,
        "DMY-08BL": 650,
        "DMY-105": 880,
        "DMY-999": 400,
    }
    est_cust_rank_map = {
        "サンプル商事株式会社": "1.1倍",
        "テスト物産株式会社": "1.15倍",
    }
    rank_multipliers = {"1.1倍": 1.1, "1.15倍": 1.15, "1.2倍": 1.2}

    # シナリオ別の時刻＆B2B注文データ
    if scenario_key == "morning_0900":
        now_dt = datetime(2026, 12, 17, 9, 5, 0)
        ao_ts = datetime(2026, 12, 17, 8, 31, 0)
        ng_ts = datetime(2026, 12, 17, 8, 31, 0)
        b2b_ts = datetime(2026, 12, 17, 9, 0, 0)
        kk_ts = datetime(2026, 12, 17, 8, 40, 0)
        b2b_orders = {
            "O1": {
                "ec_order_id": "61216801",
                "order_status_name": "新規受付",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-16 18:10:00",
                "commit_date": "",  # 前日夜間の未出荷注文30個
                "details": [{"product_code": "DMY-08PK", "product_quantity": 30}],
            }
        }
        note = "🌅 朝9:00直後：前日夜間の未出荷B2B注文（30個）のみ差し引かれた状態です。"
    elif scenario_key == "noon_1130":
        now_dt = datetime(2026, 12, 17, 11, 30, 0)
        ao_ts = datetime(2026, 12, 17, 8, 31, 0)
        ng_ts = datetime(2026, 12, 17, 8, 31, 0)
        b2b_ts = datetime(2026, 12, 17, 11, 25, 0)
        kk_ts = datetime(2026, 12, 17, 8, 40, 0)
        b2b_orders = {
            "O1": {
                "ec_order_id": "61216801",
                "order_company_name": "サンプル商事株式会社",
                "order_status_name": "出荷準備中",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-16 18:10:00",
                "commit_date": "",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 30}],
            },
            "O2": {
                "ec_order_id": "61217801",
                "order_company_name": "ダミー丸藤商事株式会社",
                "order_status_name": "新規受付",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-17 10:20:00",
                "commit_date": "",  # 弥生確保(ダミー丸藤商事100個)とかぶる発送待ち注文のテスト！
                "details": [
                    {"product_code": "DMY-08PK", "product_quantity": 90},
                    {"product_code": "DMY-105", "product_quantity": 40},
                ],
            },
        }
        note = "🕛 昼11:30：午前中のB2B注文（ダミー丸藤商事 DMY-08PK 90個＝弥生確保とかぶり検知テスト！／ DMY-105 40個＝安全在庫割れテスト！）が反映されています。"
    elif scenario_key == "after_1430":
        now_dt = datetime(2026, 12, 17, 14, 30, 0)
        ao_ts = datetime(2026, 12, 17, 8, 31, 0)
        ng_ts = datetime(2026, 12, 17, 8, 31, 0)
        b2b_ts = datetime(2026, 12, 17, 14, 20, 0)
        kk_ts = datetime(2026, 12, 17, 8, 40, 0)
        b2b_orders = {
            "O1": {
                "ec_order_id": "61216801",
                "order_status_name": "出荷済",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-16 18:10:00",
                "commit_date": "2026-12-17 13:50:00",  # 14時出荷完了！
                "details": [{"product_code": "DMY-08PK", "product_quantity": 30}],
            },
            "O2": {
                "ec_order_id": "61217801",
                "order_status_name": "出荷済",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-17 10:20:00",
                "commit_date": "2026-12-17 13:55:00",  # 14時出荷完了！
                "details": [
                    {"product_code": "DMY-08PK", "product_quantity": 90},
                    {"product_code": "DMY-105", "product_quantity": 40},
                ],
            },
            "O3": {
                "ec_order_id": "61217802",
                "order_status_name": "新規受付",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-17 14:15:00",
                "commit_date": "",  # 14時以降の追加注文20個（翌日便）
                "details": [{"product_code": "DMY-08PK", "product_quantity": 20}],
            },
        }
        note = "🚚 午後14:30（最重要確認）：14時出荷済みの120個が『B2B当日済』として残り続け、在庫が朝の数に戻りません！さらに14時後の追加20個も未出荷として加算されます。"
    elif scenario_key == "next_0900":
        now_dt = datetime(2026, 12, 18, 9, 5, 0)
        ao_ts = datetime(2026, 12, 18, 8, 31, 0)
        ng_ts = datetime(2026, 12, 18, 8, 31, 0)
        b2b_ts = datetime(2026, 12, 18, 9, 0, 0)
        kk_ts = datetime(2026, 12, 18, 8, 40, 0)
        b2b_orders = {
            "O1": {
                "ec_order_id": "61216801",
                "order_status_name": "出荷済",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-16 18:10:00",
                "commit_date": "2026-12-17 13:50:00",  # 前日出荷 → 自動で差引0へ！
                "details": [{"product_code": "DMY-08PK", "product_quantity": 30}],
            },
            "O2": {
                "ec_order_id": "61217801",
                "order_status_name": "出荷済",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-17 10:20:00",
                "commit_date": "2026-12-17 13:55:00",  # 前日出荷 → 自動で差引0へ！
                "details": [
                    {"product_code": "DMY-08PK", "product_quantity": 90},
                    {"product_code": "DMY-105", "product_quantity": 40},
                ],
            },
            "O3": {
                "ec_order_id": "61217802",
                "order_status_name": "新規受付",
                "group_order_type": "0",
                "plg_raku2_order_date": "2026-12-17 14:15:00",
                "commit_date": "",  # 昨日夕方の未出荷20個だけが継続して引かれる
                "details": [{"product_code": "DMY-08PK", "product_quantity": 20}],
            },
        }
        note = "🌅 翌朝9:00：ロジザード在庫が前日出荷120個減った値に更新され、前日の『B2B当日済』が自動リセット！前日14:30の即納可能数と1個もズレず（310個）繋がります。"
    else:  # stale_c
        now_dt = datetime(2026, 12, 17, 11, 30, 0)
        ao_ts = datetime(2026, 12, 17, 8, 31, 0)
        ng_ts = None  # 名古屋未取得 → 確信度C（即納OK強制ロック）
        b2b_ts = datetime(2026, 12, 15, 17, 0, 0)  # B2Bも42時間前
        kk_ts = datetime(2026, 12, 14, 17, 0, 0)
        b2b_orders = {}
        note = "⚠️ 鮮度Cシミュレーション：名古屋CSV未取得・B2B遅延時は、在庫が多く見えても『🟢 即納OK』を自動ロックして誤回答事故を防ぎます。"

    freshness = evaluate_four_source_freshness(
        aoyama_ts=ao_ts,
        nagoya_ts=ng_ts,
        b2b_updated_at=b2b_ts,
        kakuho_ts=kk_ts,
        hacchu_ts=base_day,
        now_dt=now_dt,
    )
    b2b_rt = sanitize_b2b_orders_for_rt_stock(
        b2b_orders,
        anchor_dt=freshness.get("anchor_dt"),
        now_dt=now_dt,
    )
    return {
        "logi_inv_map": logi_map,
        "yayoi_kakuho_map": yayoi_kakuho_map,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "hacchu_master_map": hacchu_master_map,
        "jan_title_dict": jan_title_dict,
        "jan_master_dict": jan_master_dict,
        "member_cust_sku_map": member_cust_sku_map,
        "member_default_min_map": member_default_min_map,
        "est_cust_rank_map": est_cust_rank_map,
        "rank_multipliers": rank_multipliers,
        "freshness": freshness,
        "b2b_rt": b2b_rt,
        "b2b_orders_raw": b2b_orders,
        "note": note,
        "all_skus": ["DMY-08PK", "DMY-08BL", "DMY-105", "DMY-999"],
    }


# カード内の色違い／代替品クリック連動を処理
if st.session_state.get("_ai_pending_prompt"):
    _pend = str(st.session_state.pop("_ai_pending_prompt"))
    for _cand in ("DMY-08PK", "DMY-08BL", "DMY-105", "DMY-999"):
        if _cand in _pend:
            st.session_state["_preview_sel_sku"] = _cand
            st.session_state["_ai_stk_card_sku_0"] = _cand
            break

if st.session_state.get("_ai_transfer_to_quote"):
    _tr = st.session_state.pop("_ai_transfer_to_quote")
    st.success(f"📝 本番ではここで見積画面へ自動転送されます → 会社: {_tr.get('company')} / 明細: {_tr.get('items')}")

# 1. 時間帯シナリオ切替
scenario_labels = {
    "morning_0900": "🌅 朝 09:00（ロジ更新直後）",
    "noon_1130": "🕛 昼 11:30（午前B2B流入）",
    "after_1430": "🚚 午後 14:30（14時出荷後）",
    "next_0900": "🌅 翌朝 09:00（翌日更新・ズレ0確認）",
    "stale_c": "⚠️ 鮮度C（誤回答ロック確認）",
}
sel_scen = st.radio(
    "🕒 1日の時間帯シミュレーションを切替",
    list(scenario_labels.keys()),
    format_func=lambda k: scenario_labels[k],
    horizontal=True,
    key="_preview_scenario_radio",
)
sc = _build_dummy_scenario(sel_scen)
st.info(sc["note"])

# 2. 検索条件（品番・希望数・得意先・スマホ表示切替）
c1, c2, c3, c4 = st.columns([1.8, 1.0, 1.5, 1.0])
with c1:
    sku_opts = ["DMY-08PK", "DMY-08BL", "DMY-105", "DMY-999", "全4品番（複数ヒット切替）"]
    if st.session_state.get("_preview_sel_sku") not in sku_opts:
        st.session_state["_preview_sel_sku"] = "DMY-08PK"
    sel_sku_mode = st.selectbox("📦 確認する商品（ダミー）", sku_opts, key="_preview_sel_sku")
with c2:
    req_qty = st.number_input("🔢 希望数量（個）", min_value=1, max_value=5000, value=300, step=50, key="_preview_req_qty")
with c3:
    sel_cust = st.selectbox(
        "🏢 取引先（社名付き質問テスト）",
        ["（指定なし）", "サンプル商事株式会社", "テスト物産株式会社"],
        index=1,
        key="_preview_cust",
    )
with c4:
    st.write("")
    is_mob = st.toggle("📱 スマホ幅表示", value=False, key="_preview_mob")

target_skus = sc["all_skus"] if sel_sku_mode.startswith("全4品番") else [sel_sku_mode]
cust_arg = "" if sel_cust == "（指定なし）" else sel_cust

st.markdown("---")
lm_c1, lm_c2 = st.columns([2.6, 1.4])
with lm_c1:
    ui_mode = st.radio(
        "🎨 表示レイアウト比較",
        [
            "✨ 改善レイアウト案（4要素独立→フリー在庫＆安全在庫＆かぶり検知）",
            "📦 現行レイアウト（本番の stock_chat_card.py そのまま）",
        ],
        horizontal=True,
        key="_preview_ui_layout_mode",
    )
with lm_c2:
    st.write("")
    st.toggle(
        "🔗 かぶり重複分を自動相殺して表示（対策①テスト）",
        value=False,
        key="_preview_overlap_offset",
        help="OFF＝安全側（両方引いて⚠️警告表示のみ）／ ON＝同一得意先×品番のかぶり分を自動相殺",
    )

# 3. 選択レイアウトで在庫チャットカードを描画
wrap_cols = st.columns([1, 1.3, 1]) if is_mob else None
container = wrap_cols[1] if is_mob else st.container()
with container:
    if ui_mode.startswith("✨"):
        _render_improved_stock_card(
            target_skus,
            req_qty=int(req_qty),
            customer_name=cust_arg,
            sc=sc,
            is_mobile_view=is_mob,
        )
    else:
        render_instant_stock_chat_card(
            target_skus,
            req_qty=int(req_qty),
            customer_name=cust_arg,
            staff_name="水原",
            act_idx=0,
            all_skus=sc["all_skus"],
            logi_inv_map=sc["logi_inv_map"],
            yayoi_kakuho_map=sc["yayoi_kakuho_map"],
            yayoi_kakuho_df=sc["yayoi_kakuho_df"],
            hacchu_master_map=sc["hacchu_master_map"],
            jan_title_dict=sc["jan_title_dict"],
            jan_master_dict=sc["jan_master_dict"],
            member_cust_sku_map=sc["member_cust_sku_map"],
            member_default_min_map=sc["member_default_min_map"],
            est_cust_rank_map=sc["est_cust_rank_map"],
            rank_price_master_map={},
            rank_multipliers=sc["rank_multipliers"],
            norm_comp_fn=_norm_comp_dummy,
            normalize_rank_fn=_norm_rank_dummy,
            b2b_rt_summary=sc["b2b_rt"],
            freshness_info=sc["freshness"],
            render_universal_table_fn=None,
            is_mobile_view=is_mob,
        )

# 4. 全ダミー品番の数値変化サマリー表（朝→昼→14:30→翌朝の検算確認用）
with st.expander("📊 全ダミー品番のフリー在庫一覧（時間帯ごとの数値変化を確認）", expanded=True):
    rows = []
    for sk in sc["all_skus"]:
        inf = compute_pseudo_rt_sku_stock(
            sk,
            req_qty=int(req_qty),
            logi_inv_map=sc["logi_inv_map"],
            yayoi_kakuho_map=sc["yayoi_kakuho_map"],
            hacchu_master_map=sc["hacchu_master_map"],
            jan_title_dict=sc["jan_title_dict"],
            b2b_rt_summary=sc["b2b_rt"],
            freshness_info=sc["freshness"],
        )
        sf_q = int((sc["hacchu_master_map"].get(sk) or {}).get("safety_stock", 0) or 0)
        ov_t, _ = _detect_yayoi_b2b_overlaps(sc["yayoi_kakuho_df"], sc.get("b2b_orders_raw") or {}, sk)
        uninsp_free_t = int(inf["after_uninsp"]) + (ov_t if st.session_state.get("_preview_overlap_offset", False) else 0)
        rows.append({
            "判定": inf["status_label"],
            "品番": inf["sku"],
            "商品名": inf["name"],
            "①ロジザード在庫": inf["avail_qty"],
            "②スマレジ注文数": inf["b2b_net_deduct"],
            "（内訳：当日済/未出荷）": f"{inf['b2b_shipped_today']:,} / {inf['b2b_unshipped']:,}",
            "③弥生確保": inf["yayoi_res"],
            "④未検品": inf["uninspected_qty"],
            "✅フリー在庫(即納)": inf["rt_imm_free"],
            "未検品込みフリー": uninsp_free_t,
            "🛡️安全在庫": sf_q,
            "安全余裕枠(未検込)": uninsp_free_t - sf_q if sf_q > 0 else uninsp_free_t,
            "次回入荷": f"{inf['incoming_qty']:,}個 ({inf['incoming_date'] or '未定'})" if inf["incoming_qty"] > 0 else "-",
        })
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
