# -*- coding: utf-8 -*-
"""
商品提案・企画カタログ＆進捗管理スタジオ（独立起動アプリ）
========================================================================
- OEM防災パズルとは完全分離し、商品提案・企画書の検索／進捗管理／商談カタログ送付に特化。
- 起動コマンド:
    python -m streamlit run proposal_studio_app.py --server.port 8505
"""
from __future__ import annotations

import os

import streamlit as st

from core.oem_data_loader import build_real_oem_dataset
from views.proposal_studio_view import render_proposal_studio_workspace


@st.cache_resource(show_spinner=False, max_entries=1)
def _load_companies_readonly(reload_nonce: int):
    _ = reload_nonce
    ds = build_real_oem_dataset()
    return ds.get("companies") or [{"id": "STD", "name": "（提案先未指定）", "client_label": "（指定なし）", "rank": "標準"}]


def main() -> None:
    st.set_page_config(
        page_title="商品提案・企画カタログ＆進捗管理",
        page_icon="✦",
        layout="wide",
        initial_sidebar_state="collapsed",
    )

    st.session_state.setdefault("studio_nav_mode", "gallery")  # "gallery" | "speed" | "slide"
    st.session_state.setdefault("ps_reload_nonce", 0)

    companies = _load_companies_readonly(int(st.session_state["ps_reload_nonce"]))
    comp_map = {c["id"]: c for c in companies}
    st.session_state.setdefault("ps_company_id", companies[0]["id"])
    if st.session_state["ps_company_id"] not in comp_map:
        st.session_state["ps_company_id"] = companies[0]["id"]

    # URL直通 ?mode=slide|gallery|speed & ?staff=〇〇 & ?customer=〇〇
    if not st.session_state.get("_ps_qp_applied"):
        qp_m = st.query_params.get("mode", "")
        qp_m = qp_m[0] if isinstance(qp_m, list) else str(qp_m or "").strip().lower()
        if qp_m in ("gallery", "speed", "slide"):
            st.session_state["studio_nav_mode"] = qp_m
        qp_s = st.query_params.get("staff", "")
        qp_s = qp_s[0] if isinstance(qp_s, list) else str(qp_s or "").strip()
        if qp_s:
            st.session_state["pcs_active_rep"] = qp_s
        qp_c = st.query_params.get("customer", "")
        qp_c = qp_c[0] if isinstance(qp_c, list) else str(qp_c or "").strip()
        if qp_c:
            for c_obj in companies:
                if qp_c in str(c_obj.get("name", "")):
                    st.session_state["ps_company_id"] = c_obj["id"]
                    break
        st.session_state["_ps_qp_applied"] = True

    active_company = comp_map[st.session_state["ps_company_id"]]
    base_dir = os.path.dirname(os.path.abspath(__file__))
    base_share = os.environ.get("ASAHI_DATA_DIR", "").strip() or r"G:\マイドライブ\売上ダッシュボード"

    cur_nav = st.session_state.get("studio_nav_mode", "gallery")
    if cur_nav == "slide":
        render_proposal_studio_workspace(
            nav_mode="slide",
            base_dir=base_dir,
            base_share=base_share,
            active_company=active_company,
            oem_sets_for_bridge=[],
            open_insights_trigger=False,
        )
        return

    st.markdown(
        "<style>.block-container{padding-top:2.8rem !important; max-width:100% !important;}</style>",
        unsafe_allow_html=True,
    )

    sn0, sn1, sn2, sn3, sn4, sn5 = st.columns([1.55, 1.65, 1.3, 1.2, 1.15, 0.85], vertical_alignment="center")
    with sn0:
        st.markdown(
            "<div style='font-size:1.06rem; font-weight:900; color:#065f46; line-height:1.2;'>✦ 商品提案・企画カタログ</div>"
            "<div style='font-size:0.70rem; color:#64748b; font-weight:700;'>企画検索 × 進捗管理 × メール送付</div>",
            unsafe_allow_html=True,
        )
    with sn1:
        cids = [c["id"] for c in companies]
        sel_cid = st.selectbox(
            "提案先会社",
            cids,
            index=cids.index(st.session_state["ps_company_id"]),
            format_func=lambda cid: comp_map[cid]["name"],
            label_visibility="collapsed",
            key="ps_top_comp_sel",
        )
        if sel_cid != st.session_state["ps_company_id"]:
            st.session_state["ps_company_id"] = sel_cid
            st.rerun()
    with sn2:
        if st.button("🏠 ギャラリー＆トレイ", use_container_width=True, type="primary" if cur_nav == "gallery" else "secondary", key="ps_nav_gal"):
            st.session_state["studio_nav_mode"] = "gallery"
            st.rerun()
    with sn3:
        if st.button("📋 スピード仕分け", use_container_width=True, type="primary" if cur_nav == "speed" else "secondary", key="ps_nav_spd"):
            st.session_state["studio_nav_mode"] = "speed"
            st.rerun()
    with sn4:
        if st.button("📖 フリップブック", use_container_width=True, type="secondary", key="ps_nav_fb"):
            st.session_state["studio_nav_mode"] = "slide"
            st.rerun()
    open_ins = False
    with sn5:
        if st.button("🏆 成績", use_container_width=True, key="ps_nav_ins"):
            open_ins = True

    st.divider()
    render_proposal_studio_workspace(
        nav_mode=cur_nav,
        base_dir=base_dir,
        base_share=base_share,
        active_company=active_company,
        oem_sets_for_bridge=[],
        open_insights_trigger=open_ins,
    )


if __name__ == "__main__":
    main()
