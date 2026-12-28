# -*- coding: utf-8 -*-
"""
社内OEM・防災セット＆部材組み合わせパズル（Phase 1 本番スタイリッシュ2ペイン版）
- 本番売上ダッシュボード（app.py）とは完全独立（メモリ・キャッシュ非共有）。
- 4ファイル分割アーキテクチャ：
    * oem_puzzle_app.py       : 認証・白ヘッダー・4ワークスペースUI（@st.fragment高速2ペイン）
    * core/oem_data_loader.py : 自社実データ読取専用アダプター・Drive同期・楽観ロックrev保存
    * core/oem_calc.py        : 採算・法人提案フル計算・入札要件照合・target_skusエビデンス判定
    * core/oem_export.py      : 単体/複数案Excel・A4 HTML提案書・メール・稟議・遅延提出ZIP
    * core/oem_parts_logic.py : 部材組み合わせ（BOM）純粋計算・ダミー部材20種
- フェイルセーフ厳守：起動時は必ず「お客様ご提案モード」（エメラルド4pxライン・原価/粗利ゼロ）。
"""
from datetime import datetime
import hashlib
import html as _html
import inspect
import json
import os
import re
import shutil

import pandas as pd
import streamlit as st

from core.oem_calc import (
    DEFAULT_PROPOSAL_META,
    DEFAULT_SPEC_EVIDENCE_SEED,
    SPEC_CAT_FIELDS,
    SPEC_CAT_LABEL,
    calc_set_metrics_pro,
    clean_public_item_note,
    collect_plan_evidences,
    get_price_label,
    is_evidence_stale,
    match_tender_requirements,
    normalize_evidence_rec,
    render_balance_pills_html,
    sanitize_fname_token,
)
from core.oem_data_loader import (
    CAT_META,
    CATEGORIES,
    PACKAGING_PRESETS,
    USAGE_TAGS_ALL,
    apply_set_comparison_qty_edits,
    build_company_price_cache,
    build_dummy_oem_dataset,
    build_real_oem_dataset,
    check_cloud_real_data_policy,
    extract_drive_creds_from_mapping,
    extract_oem_password_from_mapping,
    find_local_master_files,
    get_oem_local_data_dir,
    load_json_safe,
    make_duplicated_set_plan,
    parse_oem_set_natural_text,
    save_json_safe,
    save_record_with_rev_lock,
    sync_oem_files_from_gdrive,
    verify_oem_password,
)
from core.oem_export import (
    build_a4_proposal_html,
    build_bom_followup_email,
    build_client_proposal_excel_bytes,
    build_followup_email_texts,
    build_multi_bom_excel_bytes,
    build_multi_plan_excel_bytes,
    build_ringi_draft_text,
    build_submission_zip_bytes,
)
from core.oem_parts_logic import (
    DEFAULT_BOM_PLANS,
    DEFAULT_DUMMY_PARTS,
    PART_CAT_META,
    PART_CATEGORIES,
    SCALE_MODE_LABELS,
    bom_plan_to_catalog_item,
    build_bom_client_excel_bytes,
    calc_bom_metrics,
    make_duplicated_bom_plan,
    parse_natural_bom_text,
    simulate_part_swap_delta,
)


# ==========================================================
# 1. 共通ヘルパー・クラウド認証・高速データキャッシュ
# ==========================================================
_SELECTBOX_SUPPORTS_FILTER_MODE = "filter_mode" in inspect.signature(st.selectbox).parameters
ALLOWED_EVIDENCE_EXTS = ("pdf", "xlsx", "xls", "png", "jpg", "jpeg")
MAX_EVIDENCE_BYTES = 10 * 1024 * 1024
STATUS_BADGE_META = {
    "作成中": ("#eff6ff", "#1d4ed8", "#bfdbfe"),
    "提案済": ("#fffbeb", "#b45309", "#fde68a"),
    "成約": ("#ecfdf5", "#047857", "#6ee7b7"),
    "見送り": ("#f1f5f9", "#475569", "#cbd5e1"),
}


def _safe_selectbox(label, options, **kwargs):
    if _SELECTBOX_SUPPORTS_FILTER_MODE and "filter_mode" not in kwargs:
        kwargs["filter_mode"] = "contains"
    return st.selectbox(label, options, **kwargs)


def _render_cloud_password_gate(expected_pw: str):
    """クラウド実データモードの必須ログイン画面（認証成功前はDrive同期・実データ読込ゼロ）"""
    if st.session_state.get("_oem_pw_ok"):
        return True
    _, mid, _ = st.columns([1, 1.4, 1])
    with mid:
        st.markdown(
            '<div style="background:#ffffff; border:1px solid #cbd5e1; border-top:4px solid #0f766e; '
            'padding:18px 20px; border-radius:10px; margin:24px 0 14px 0;">'
            '<div style="font-size:18px; font-weight:900; color:#0f172a;">OEM防災パズル ＆ 法人提案スタジオ</div>'
            '<div style="font-size:12.5px; color:#475569; margin-top:4px;">'
            '自社商品・得意先単価・実フリー在庫を安全に利用するため、社内パスワードを入力してください。'
            '</div></div>',
            unsafe_allow_html=True,
        )
        with st.form("_oem_login_form", clear_on_submit=False):
            inp = st.text_input("社内パスワード", type="password", key="_oem_pw_input")
            submitted = st.form_submit_button("ログインして自社商品データで開く", type="primary", use_container_width=True)
            if submitted:
                if verify_oem_password(inp, expected_pw):
                    st.session_state["_oem_pw_ok"] = True
                    st.session_state["oem_force_dummy"] = False
                    st.rerun()
                else:
                    st.error("パスワードが一致しません。Secrets の `OEM_APP_PASSWORD` を確認してください。")
        if st.button("パスワードなしでダミー試作を確認する", use_container_width=True, key="_oem_guest_dummy_btn"):
            st.session_state["oem_force_dummy"] = True
            st.rerun()
    st.stop()
    return False


@st.cache_resource(show_spinner=False, max_entries=2)
def _load_oem_dataset_cached(
    load_mode: str,
    reload_nonce: int,
    _creds_info=None,
    folder_id: str = "",
):
    local_dir = get_oem_local_data_dir()
    custom_tags = load_json_safe(os.path.join(local_dir, "oem_item_tags.json"), {})

    if load_mode == "dummy":
        return build_dummy_oem_dataset("ユーザー切替（ダミーモード）")
    if load_mode == "cloud_blocked_no_password":
        ds_b = build_dummy_oem_dataset(
            "安全ガード：Secrets に OEM_APP_PASSWORD が未設定のため実データ読込をブロックしダミー起動"
        )
        ds_b["diagnostics"]["blocked_no_password"] = True
        return ds_b
    if load_mode == "cloud_gdrive" and _creds_info and folder_id:
        ok_sync, gdir, gdiag = sync_oem_files_from_gdrive(
            _creds_info,
            folder_id,
            force=(reload_nonce > 0),
        )
        if not ok_sync:
            ds_err = build_dummy_oem_dataset(
                f"Googleドライブ同期エラーのためダミー起動（{gdiag.get('gdrive_error', '不明')}）"
            )
            ds_err["diagnostics"].update(gdiag)
            return ds_err
        return build_real_oem_dataset(
            search_dirs=[gdir],
            custom_tags=custom_tags,
            force_dummy=False,
            source_origin="gdrive",
            extra_diag=gdiag,
        )
    return build_real_oem_dataset(
        custom_tags=custom_tags,
        force_dummy=False,
        source_origin="local",
    )


def _save_uploaded_evidence_file(evidence_dir: str, primary_sku: str, field_label: str, uploaded_file, old_file_name: str = ""):
    raw = uploaded_file.getvalue()
    if len(raw) > MAX_EVIDENCE_BYTES:
        raise ValueError("ファイルサイズが上限（10MB）を超えています。")
    orig_ext = os.path.splitext(uploaded_file.name)[1].lstrip(".").lower()
    if orig_ext not in ALLOWED_EVIDENCE_EXTS:
        raise ValueError(f"未対応の拡張子（.{orig_ext}）です。PDF / Excel / PNG / JPG を選択してください。")
    bk_dir = os.path.join(evidence_dir, "_backup")
    os.makedirs(bk_dir, exist_ok=True)
    if old_file_name:
        old_p = os.path.join(evidence_dir, os.path.basename(old_file_name))
        if os.path.exists(old_p):
            stem, ext = os.path.splitext(os.path.basename(old_file_name))
            bk_nm = f"{stem}_old_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}"
            shutil.move(old_p, os.path.join(bk_dir, bk_nm))
    today_s = datetime.now().strftime("%Y%m%d")
    new_fname = f"{sanitize_fname_token(primary_sku)}_{sanitize_fname_token(field_label)}_{today_s}.{orig_ext}"
    dst = os.path.join(evidence_dir, new_fname)
    with open(dst, "wb") as fp:
        fp.write(raw)
    fid = f"LOCAL-{hashlib.md5((new_fname + str(len(raw))).encode('utf-8')).hexdigest()[:10].upper()}"
    return new_fname, fid


# ==========================================================
# 2. メインエントリポイント
# ==========================================================
def main():
    st.set_page_config(
        page_title="PROPOSAL & OEM STUDIO（企画カタログ × OEM防災パズル）",
        page_icon="✦",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    _run_oem_app()


def _run_oem_app():
    st.session_state.setdefault("studio_nav_mode", "gallery")  # "gallery" | "speed" | "slide" | "oem"
    st.session_state.setdefault("oem_force_dummy", False)
    st.session_state.setdefault("oem_reload_nonce", 0)
    st.session_state.setdefault("oem_internal_mode", False)  # フェイルセーフ：初期は常にお客様画面
    st.session_state.setdefault("oem_workspace_tab", "set")  # "set" | "parts" | "archive" | "spec_db"
    st.session_state.setdefault("oem_custom_catalog", [])
    st.session_state.setdefault("oem_target_mgn", 30)
    st.session_state.setdefault("oem_order_qty", 100)
    st.session_state.setdefault("oem_prop_ver", 0)
    st.session_state.setdefault("oem_cart_ver", 0)
    st.session_state.setdefault("oem_spec_ver", 0)
    st.session_state.setdefault("oem_cmp_ed_ver", 0)

    # ローカル・クラウドDrive・必須パスワードの安全ポリシー評価（実データ読込より先に評価）
    local_files = find_local_master_files()
    has_local_order_r = bool(local_files.get("order_r"))
    try:
        secrets_obj = st.secrets
    except Exception:
        secrets_obj = None
    creds_info, folder_id = extract_drive_creds_from_mapping(secrets_obj)
    configured_pw = extract_oem_password_from_mapping(secrets_obj, os.environ)
    policy = check_cloud_real_data_policy(
        has_local_order_r=has_local_order_r,
        has_drive_creds=bool(creds_info and folder_id),
        configured_password=configured_pw,
    )

    if st.session_state["oem_force_dummy"]:
        load_mode = "dummy"
    elif policy == "cloud_require_password":
        _render_cloud_password_gate(configured_pw)
        load_mode = "cloud_gdrive"
    elif policy == "cloud_blocked_no_password":
        load_mode = "cloud_blocked_no_password"
    elif policy == "local_real":
        load_mode = "local_real"
    else:
        load_mode = "dummy"

    if load_mode == "cloud_gdrive":
        with st.spinner("Googleドライブから自社商品マスター・在庫を読み取り専用で取得中..."):
            dataset = _load_oem_dataset_cached(
                load_mode,
                int(st.session_state["oem_reload_nonce"]),
                _creds_info=creds_info,
                folder_id=folder_id,
            )
    else:
        dataset = _load_oem_dataset_cached(
            load_mode,
            int(st.session_state["oem_reload_nonce"]),
        )
    data_source = dataset["source"]  # "real" | "dummy"
    diag_info = dataset["diagnostics"]

    # ローカル2層保存パス（real と dummy を完全分離）
    data_root = os.path.join(get_oem_local_data_dir(), data_source)
    os.makedirs(data_root, exist_ok=True)
    proposals_json_path = os.path.join(data_root, "oem_proposals.json")
    templates_json_path = os.path.join(data_root, "oem_templates.json")
    parts_json_path = os.path.join(data_root, "oem_parts_master.json")
    spec_ev_json_path = os.path.join(data_root, "oem_spec_evidence.json")
    evidence_files_dir = os.path.join(data_root, "evidence")
    os.makedirs(evidence_files_dir, exist_ok=True)

    companies_list = dataset["companies"]
    company_map = {c["id"]: c for c in companies_list}
    rank_price_map = dataset["rank_price_map"]

    def _bump_proposal_version():
        """案件切替・新規作成時に前案件の残留ウィジェットキーを一括解放（上書き戻り防止）"""
        st.session_state["oem_prop_ver"] = int(st.session_state.get("oem_prop_ver", 0)) + 1
        clear_prefixes = (
            "hdr_prop_name_in", "hdr_meta_", "ed_pack_", "ed_labor_", "ed_ship_",
            "ed_memo_", "ed_pm_", "ed_bp_", "ed_adj_", "ed_oh_", "ed_ship_inc_",
            "ed_rec_", "bom_rec_", "bom_memo_",
        )
        for k in list(st.session_state.keys()):
            if k in ("oem_tmgn_in", "oem_oq_in") or any(k.startswith(p) for p in clear_prefixes):
                st.session_state.pop(k, None)

    # データソース切替時のセッション初期化
    if st.session_state.get("_oem_loaded_source") != data_source:
        def_sets = [
            {**s, "tags": list(s.get("tags", [])), "items": [dict(x) for x in s.get("items", [])], "is_recommended": (i == 0)}
            for i, s in enumerate(dataset["default_sets"])
        ]
        saved_tpls = load_json_safe(templates_json_path, None)
        st.session_state["oem_templates"] = saved_tpls if (isinstance(saved_tpls, list) and saved_tpls) else [dict(s) for s in def_sets]

        saved_props = load_json_safe(proposals_json_path, None)
        if not isinstance(saved_props, list):
            saved_props = []
        st.session_state["oem_proposals"] = saved_props

        saved_parts = load_json_safe(parts_json_path, None)
        st.session_state["oem_parts_master"] = (
            saved_parts if (isinstance(saved_parts, list) and saved_parts)
            else [dict(p) for p in DEFAULT_DUMMY_PARTS]
        )

        saved_ev = load_json_safe(spec_ev_json_path, None)
        raw_ev = saved_ev if (isinstance(saved_ev, list) and saved_ev) else (DEFAULT_SPEC_EVIDENCE_SEED if data_source == "dummy" else [])
        st.session_state["oem_spec_evidence"] = [normalize_evidence_rec(e) for e in raw_ev]

        st.session_state["oem_sets"] = def_sets
        st.session_state["oem_active_id"] = def_sets[0]["id"]
        st.session_state["oem_bom_plans"] = [
            {**p, "lines": [dict(x) for x in p["lines"]], "is_recommended": (i == 0)}
            for i, p in enumerate(DEFAULT_BOM_PLANS)
        ]
        st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]
        st.session_state["oem_company_id"] = (
            companies_list[1]["id"] if (data_source == "dummy" and len(companies_list) > 1) else companies_list[0]["id"]
        )
        st.session_state["oem_proposal_id"] = None
        st.session_state["oem_proposal_rev"] = 0
        st.session_state["oem_proposal_name"] = "新規OEMご提案案件"
        st.session_state["oem_proposal_meta"] = dict(DEFAULT_PROPOSAL_META)
        st.session_state["oem_saved_sig"] = ""
        st.session_state["oem_rev_conflict"] = False
        st.session_state["_oem_loaded_source"] = data_source
        _bump_proposal_version()

    if st.session_state.get("oem_company_id") not in company_map:
        st.session_state["oem_company_id"] = companies_list[0]["id"]

    active_company = company_map[st.session_state["oem_company_id"]]
    catalog_all = dataset["catalog"] + st.session_state.get("oem_custom_catalog", [])
    catalog_map = {it["sku"]: it for it in catalog_all}

    # 会社別価格＆検索インデックスをキャッシュ（1,696品番でもO(1)高速参照）
    price_cache_sig = (data_source, active_company["id"], len(catalog_all), int(st.session_state["oem_reload_nonce"]))
    if st.session_state.get("_oem_pcache_sig") != price_cache_sig:
        pc_map, srch_idx = build_company_price_cache(catalog_all, active_company, rank_price_map=rank_price_map)
        st.session_state["_oem_price_cache"] = pc_map
        st.session_state["_oem_search_index"] = srch_idx
        st.session_state["_oem_pcache_sig"] = price_cache_sig
    price_cache = st.session_state["_oem_price_cache"]
    search_index = st.session_state["_oem_search_index"]

    def _get_active_set():
        for s in st.session_state["oem_sets"]:
            if s["id"] == st.session_state["oem_active_id"]:
                s.setdefault("price_mode", "company_stack")
                s.setdefault("price_adjust", 0)
                s.setdefault("overhead_markup", False)
                s.setdefault("shipping_included", True)
                s.setdefault("is_recommended", False)
                return s
        st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
        return st.session_state["oem_sets"][0]

    def _get_active_bom():
        for p in st.session_state["oem_bom_plans"]:
            if p["id"] == st.session_state["oem_bom_active_id"]:
                p.setdefault("price_mode", "margin_auto")
                p.setdefault("target_margin", 35)
                p.setdefault("lot_qty", 500)
                p.setdefault("is_recommended", False)
                return p
        st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]
        return st.session_state["oem_bom_plans"][0]

    def _add_sku_to_set(set_obj, sku, add_qty=1):
        q = max(1, int(add_qty))
        for x in set_obj["items"]:
            if x["sku"] == sku:
                x["qty"] += q
                st.session_state["oem_cart_ver"] += 1
                return
        set_obj["items"].append({"sku": sku, "qty": q})
        st.session_state["oem_cart_ver"] += 1

    def _set_recommended_exclusive(plans_list, target_id, value: bool):
        for p in plans_list:
            p["is_recommended"] = bool(value) if p["id"] == target_id else (False if value else bool(p.get("is_recommended", False)))

    def _compute_proposal_sig() -> str:
        payload = {
            "name": st.session_state.get("oem_proposal_name", ""),
            "company_id": st.session_state.get("oem_company_id", ""),
            "order_qty": int(st.session_state.get("oem_order_qty", 100)),
            "target_mgn": int(st.session_state.get("oem_target_mgn", 30)),
            "meta": st.session_state.get("oem_proposal_meta", {}),
            "sets": st.session_state.get("oem_sets", []),
            "boms": st.session_state.get("oem_bom_plans", []),
        }
        return hashlib.md5(json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()

    def _is_proposal_dirty() -> bool:
        saved = st.session_state.get("oem_saved_sig", "")
        return (not saved) or (saved != _compute_proposal_sig())

    def _save_active_proposal(as_new_name: str | None = None):
        now_str = datetime.now().strftime("%Y/%m/%d %H:%M")
        pid = st.session_state.get("oem_proposal_id")
        rev_cur = int(st.session_state.get("oem_proposal_rev", 0) or 0)
        if as_new_name is not None or not pid:
            pid = f"PROP-{datetime.now().strftime('%Y%m%d%H%M%S')}"
            rev_cur = 0
        pname = (as_new_name.strip() if as_new_name else str(st.session_state.get("oem_proposal_name", "")).strip()) or "無題OEM案件"
        rec = {
            "id": pid,
            "rev": rev_cur,
            "name": pname,
            "workspace": st.session_state.get("oem_workspace_tab", "set"),
            "company_id": st.session_state["oem_company_id"],
            "company_name": active_company["name"],
            "order_qty": int(st.session_state.get("oem_order_qty", 100)),
            "target_mgn": int(st.session_state.get("oem_target_mgn", 30)),
            "meta": {**DEFAULT_PROPOSAL_META, **st.session_state.get("oem_proposal_meta", {})},
            "sets": json.loads(json.dumps(st.session_state["oem_sets"], ensure_ascii=False)),
            "boms": json.loads(json.dumps(st.session_state["oem_bom_plans"], ensure_ascii=False)),
            "updated_at": now_str,
        }
        ok, status, merged = save_record_with_rev_lock(proposals_json_path, rec, id_key="id")
        if status == "conflict":
            st.session_state["oem_proposals"] = merged
            st.session_state["oem_rev_conflict"] = True
            return False, "conflict"
        if not ok:
            return False, "error"
        saved_rec = next((r for r in merged if r["id"] == pid), rec)
        st.session_state["oem_proposals"] = merged
        st.session_state["oem_proposal_id"] = pid
        st.session_state["oem_proposal_rev"] = int(saved_rec.get("rev", 1))
        st.session_state["oem_proposal_name"] = pname
        st.session_state["oem_saved_sig"] = _compute_proposal_sig()
        st.session_state["oem_rev_conflict"] = False
        return True, "saved"

    def _open_proposal(rec: dict, as_clone: bool = False):
        if as_clone:
            st.session_state["oem_proposal_id"] = None
            st.session_state["oem_proposal_rev"] = 0
            st.session_state["oem_proposal_name"] = f"{rec.get('name', '案件')}（流用）"
            meta_copy = {**DEFAULT_PROPOSAL_META, **rec.get("meta", {}), "status": "作成中"}
            st.session_state["oem_saved_sig"] = ""
        else:
            st.session_state["oem_proposal_id"] = rec["id"]
            st.session_state["oem_proposal_rev"] = int(rec.get("rev", 1) or 1)
            st.session_state["oem_proposal_name"] = rec.get("name", "無題案件")
            meta_copy = {**DEFAULT_PROPOSAL_META, **rec.get("meta", {})}
        st.session_state["oem_proposal_meta"] = meta_copy
        cid = rec.get("company_id", "STD")
        st.session_state["oem_company_id"] = cid if cid in company_map else companies_list[0]["id"]
        st.session_state["oem_order_qty"] = int(rec.get("order_qty", 100) or 100)
        st.session_state["oem_target_mgn"] = int(rec.get("target_mgn", 30) or 30)
        if rec.get("sets"):
            st.session_state["oem_sets"] = json.loads(json.dumps(rec["sets"], ensure_ascii=False))
            st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
        if rec.get("boms"):
            st.session_state["oem_bom_plans"] = json.loads(json.dumps(rec["boms"], ensure_ascii=False))
            st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]
        ws_t = rec.get("workspace", "set")
        st.session_state["oem_workspace_tab"] = ws_t if ws_t in ("set", "parts") else "set"
        st.session_state["oem_rev_conflict"] = False
        _bump_proposal_version()
        if not as_clone:
            st.session_state["oem_saved_sig"] = _compute_proposal_sig()

    def _save_spec_evidence_list(ev_list):
        normed = [normalize_evidence_rec(e) for e in ev_list]
        st.session_state["oem_spec_evidence"] = normed
        st.session_state["oem_spec_ver"] = int(st.session_state.get("oem_spec_ver", 0)) + 1
        save_json_safe(spec_ev_json_path, normed)

    def _register_bom_to_set_catalog(plan_obj, bm, also_add_to_set: bool = False):
        item_dict = bom_plan_to_catalog_item(plan_obj, bm)
        custom_list = st.session_state["oem_custom_catalog"]
        replaced = False
        for idx_c, ex in enumerate(custom_list):
            if ex["sku"] == item_dict["sku"]:
                custom_list[idx_c] = item_dict
                replaced = True
                break
        if not replaced:
            custom_list.append(item_dict)
        st.session_state["_oem_pcache_sig"] = None  # 価格キャッシュ再計算
        if also_add_to_set:
            _add_sku_to_set(_get_active_set(), item_dict["sku"], 1)
        return item_dict

    # ==========================================================
    # 3. URLパラメータ直通契約（?mode=slide|gallery|speed|oem & ?staff= & ?customer=）
    # ==========================================================
    if not st.session_state.get("_studio_qp_applied"):
        _qp_mode = st.query_params.get("mode", "")
        _qp_mode = _qp_mode[0] if isinstance(_qp_mode, list) else str(_qp_mode or "").strip().lower()
        if _qp_mode in ("gallery", "speed", "slide", "oem"):
            st.session_state["studio_nav_mode"] = _qp_mode
        _qp_staff = st.query_params.get("staff", "")
        _qp_staff = _qp_staff[0] if isinstance(_qp_staff, list) else str(_qp_staff or "").strip()
        if _qp_staff:
            st.session_state["pcs_active_rep"] = _qp_staff
        _qp_cust = st.query_params.get("customer", "")
        _qp_cust = _qp_cust[0] if isinstance(_qp_cust, list) else str(_qp_cust or "").strip()
        if _qp_cust:
            for c_obj in companies_list:
                if _qp_cust in str(c_obj.get("name", "")):
                    st.session_state["oem_company_id"] = c_obj["id"]
                    active_company = c_obj
                    break
        st.session_state["_studio_qp_applied"] = True

    def _build_oem_sets_for_studio_bridge() -> list[dict]:
        """現在OEMパズルで編集中のセット案を、企画カタログChapter 2へ安全ブリッジする。"""
        out_b = []
        for s_obj in st.session_state.get("oem_sets", []):
            m_s = calc_set_metrics_pro(
                s_obj,
                active_company,
                catalog_map,
                target_margin=int(st.session_state.get("oem_target_mgn", 30)),
                order_qty=int(st.session_state.get("oem_order_qty", 100)),
                price_cache=price_cache,
            )
            comp_lines = [
                f"{(catalog_map.get(x['sku']) or {}).get('name', x['sku'])} × {int(x['qty'])}"
                for x in (s_obj.get("items") or [])
            ]
            out_b.append({
                "id": s_obj.get("id", ""),
                "name": s_obj.get("name", "オリジナルセット"),
                "memo": s_obj.get("memo", ""),
                "order_qty": int(st.session_state.get("oem_order_qty", 100)),
                "sell_price": int(m_s.get("price", 0)),
                "構成リスト": comp_lines,
            })
        return out_b

    _app_base_dir = os.path.dirname(os.path.abspath(__file__))
    _app_base_share = os.environ.get("ASAHI_DATA_DIR", "").strip() or r"G:\マイドライブ\売上ダッシュボード"

    # 📖 全画面フリップブック商談モード（?mode=slide&staff=〇〇 直通時は最速描画・社外秘物理遮断）
    if st.session_state.get("studio_nav_mode") == "slide":
        from views.proposal_studio_view import render_proposal_studio_workspace
        render_proposal_studio_workspace(
            nav_mode="slide",
            base_dir=_app_base_dir,
            base_share=_app_base_share,
            active_company=active_company,
            oem_sets_for_bridge=_build_oem_sets_for_studio_bridge(),
            open_insights_trigger=False,
        )
        return

    # ==========================================================
    # 3B. SaaS洗練CSS・サイドバー・土曜モックv2.7準拠 上部1行ナビ
    # ==========================================================
    is_internal = bool(st.session_state["oem_internal_mode"])
    accent_col = "#1e293b" if is_internal else "#0f766e"
    mode_badge = "社内編集モード（原価・粗利表示中）" if is_internal else "お客様ご提案モード（原価非表示）"

    st.markdown(
        f"""
        <style>
            .block-container {{
                padding-top: 2.9rem !important;
                padding-left: 1.4rem !important;
                padding-right: 1.4rem !important;
                max-width: 100% !important;
            }}
            .oem-top-bar {{
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-top: 4px solid {accent_col};
                border-radius: 10px;
                padding: 10px 16px;
                margin-bottom: 10px;
                display: flex;
                flex-wrap: wrap;
                justify-content: space-between;
                align-items: center;
                gap: 8px;
                box-shadow: 0 1px 3px rgba(15,23,42,0.05);
            }}
            .oem-kpi-bar {{
                background: #ffffff;
                border: 1px solid #e2e8f0;
                border-radius: 10px;
                padding: 10px 14px;
                margin-bottom: 10px;
                display: grid;
                grid-template-columns: repeat(4, minmax(140px, 1fr));
                gap: 12px;
                box-shadow: 0 1px 3px rgba(15,23,42,0.04);
            }}
            @media (max-width: 760px) {{
                .oem-kpi-bar {{ grid-template-columns: repeat(2, 1fr); }}
            }}
        </style>
        """,
        unsafe_allow_html=True,
    )

    with st.sidebar:
        st.markdown("### データ接続 ＆ 設定")
        if data_source == "real":
            origin_lbl = "Googleドライブ接続中（読取専用・認証済）" if diag_info.get("source_origin") == "gdrive" else "会社PCローカル接続中（読取専用）"
            st.success(
                f"**{origin_lbl}**\n\n"
                f"- 登録商品：`{diag_info['sku_total']:,}` 品（防災主力 `{diag_info['core_oem_count']:,}` 品）\n"
                f"- 得意先：`{diag_info['company_count']:,}` 社\n"
                f"- 実フリー在庫：{'連動中' if diag_info['stock_loaded'] else '未検出'}\n"
                f"- 読込時刻：{diag_info['loaded_at']}"
            )
            if diag_info.get("stock_sources"):
                st.caption("在庫ソース：" + " / ".join(diag_info["stock_sources"]))
        elif diag_info.get("blocked_no_password"):
            st.warning("Secrets に `OEM_APP_PASSWORD` が未設定のため安全ブロック中（ダミー起動）")
        else:
            st.info(f"ダミーデータ動作中（{diag_info.get('reason', '')}）")

        use_dummy_chk = st.toggle(
            "強制的にダミーデータで表示",
            value=bool(st.session_state["oem_force_dummy"]),
            key="oem_force_dummy_toggle",
        )
        if use_dummy_chk != bool(st.session_state["oem_force_dummy"]):
            st.session_state["oem_force_dummy"] = use_dummy_chk
            st.rerun()

        if st.button("マスター・在庫を再読込", icon=":material/refresh:", use_container_width=True, key="oem_reload_btn"):
            st.session_state["oem_reload_nonce"] += 1
            st.rerun()

        if st.session_state.get("_oem_pw_ok"):
            if st.button("ログアウト", icon=":material/logout:", use_container_width=True, key="oem_logout_btn"):
                st.session_state["_oem_pw_ok"] = False
                st.session_state["oem_internal_mode"] = False
                st.rerun()

        st.markdown("---")
        _side_to_oem = (st.session_state.get("studio_nav_mode") != "oem")
        if st.button("🧩 OEM防災パズル画面を開く" if _side_to_oem else "🏠 商品提案カタログへ戻る", use_container_width=True, key="side_switch_oem_studio"):
            st.session_state["studio_nav_mode"] = "oem" if _side_to_oem else "gallery"
            st.rerun()
        st.caption("既存マスターは読み取り専用です。案件・定番・部材・仕様DBは `_oem_local_data/` へ安全保存（楽観ロック `rev`＋`_backup` 退避）されます。")

    # 商品提案・進捗管理専用 上部1行ナビ（OEMパズルは混ぜずシンプル統一）
    cur_nav = st.session_state.get("studio_nav_mode", "gallery")
    sn0, sn1, sn2, sn3, sn4, sn5 = st.columns([1.55, 1.6, 1.3, 1.2, 1.15, 0.85], vertical_alignment="center")
    with sn0:
        st.markdown(
            "<div style='font-size:1.05rem; font-weight:900; color:#065f46; line-height:1.2;'>✦ 商品提案・企画カタログ</div>"
            "<div style='font-size:0.70rem; color:#64748b; font-weight:700;'>企画検索 × 進捗管理 × 商談送付</div>",
            unsafe_allow_html=True,
        )
    with sn1:
        comp_ids_top = [c["id"] for c in companies_list]
        c_idx_top = comp_ids_top.index(st.session_state["oem_company_id"]) if st.session_state["oem_company_id"] in comp_ids_top else 0
        sel_cid_top = _safe_selectbox(
            "提案先会社",
            comp_ids_top,
            index=c_idx_top,
            format_func=lambda cid: (
                f"{company_map[cid]['name']}【{company_map[cid]['rank']}】"
                if (is_internal or cur_nav != "oem") else company_map[cid]["client_label"]
            ),
            label_visibility="collapsed",
            key="studio_top_comp_sel",
        )
        if sel_cid_top != st.session_state["oem_company_id"]:
            st.session_state["oem_company_id"] = sel_cid_top
            st.rerun()
    with sn2:
        if st.button("🏠 ギャラリー＆トレイ", use_container_width=True, type="primary" if cur_nav == "gallery" else "secondary", key="studio_nav_gal"):
            st.session_state["studio_nav_mode"] = "gallery"
            st.rerun()
    with sn3:
        if st.button("📋 スピード仕分け", use_container_width=True, type="primary" if cur_nav == "speed" else "secondary", key="studio_nav_spd"):
            st.session_state["studio_nav_mode"] = "speed"
            st.rerun()
    with sn4:
        if st.button("📖 フリップブック", use_container_width=True, type="secondary", key="studio_nav_fb"):
            st.session_state["studio_nav_mode"] = "slide"
            st.rerun()
    _open_insights_now = False
    with sn5:
        if st.button("🏆 成績", use_container_width=True, key="studio_nav_ins"):
            _open_insights_now = True

    st.divider()

    # ギャラリー＆トレイ / スピード仕分け / 成績モーダルは土曜モック v2.7 統合ビューへディスパッチ
    if cur_nav in ("gallery", "speed"):
        from views.proposal_studio_view import render_proposal_studio_workspace
        render_proposal_studio_workspace(
            nav_mode=cur_nav,
            base_dir=_app_base_dir,
            base_share=_app_base_share,
            active_company=active_company,
            oem_sets_for_bridge=_build_oem_sets_for_studio_bridge(),
            open_insights_trigger=_open_insights_now,
        )
        return
    elif _open_insights_now:
        from views.proposal_studio_view import open_insights_dialog, resolve_studio_data_paths, _load_studio_state
        _p_ins = resolve_studio_data_paths(base_dir=_app_base_dir, base_share=_app_base_share)
        _it_ins, _, _hist_ins, _ = _load_studio_state(_p_ins)
        open_insights_dialog(_it_ins, _hist_ins)

    # 白ヘッダー帯（OEMパズル専用サブヘッダー）
    src_badge = f"自社商品 {diag_info['sku_total']:,}品" if (data_source == "real" and is_internal) else ("ダミー試作" if is_internal else "")
    dirty_dot = '<span style="color:#d97706; font-weight:800; font-size:11.5px; margin-left:6px;">● 未保存</span>' if (_is_proposal_dirty() and is_internal) else ""
    pmeta_hdr = {**DEFAULT_PROPOSAL_META, **st.session_state.get("oem_proposal_meta", {})}
    st_bg, st_tx, st_bd = STATUS_BADGE_META.get(pmeta_hdr["status"], ("#f1f5f9", "#334155", "#cbd5e1"))
    st.markdown(
        f'<div class="oem-top-bar">'
        f'<div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">'
        f'<span style="font-size:16px; font-weight:900; color:#0f172a;">OEM防災パズル ＆ 法人提案スタジオ</span>'
        f'<span style="font-size:11.5px; background:{st_bg}; color:{st_tx}; border:1px solid {st_bd}; padding:2px 8px; border-radius:999px; font-weight:700;">{_html.escape(pmeta_hdr["status"])}</span>'
        f'<span style="font-size:12.5px; color:#334155; font-weight:700;">{_html.escape(st.session_state.get("oem_proposal_name", ""))}</span>'
        f'{dirty_dot}'
        f'</div>'
        f'<div style="display:flex; align-items:center; gap:6px; flex-wrap:wrap;">'
        f'{f"<span style=font-size:11px;background:#f1f5f9;color:#334155;padding:3px 9px;border-radius:999px;font-weight:700;>{src_badge}</span>" if src_badge else ""}'
        f'<span style="font-size:11.5px; background:{"#1e293b" if is_internal else "#ecfdf5"}; color:{"#ffffff" if is_internal else "#065f46"}; '
        f'border:1px solid {"#1e293b" if is_internal else "#6ee7b7"}; padding:3px 10px; border-radius:999px; font-weight:700;">{mode_badge}</span>'
        f'</div></div>',
        unsafe_allow_html=True,
    )

    if st.session_state.get("oem_toast_msg"):
        st.toast(st.session_state.pop("oem_toast_msg"))

    # 最上段1行ナビバー（4タブ ＋ 会社選択 ＋ 案件カルテ ＋ 案件切替 ＋ モード切替）
    nv1, nv2, nv3, nv4, nv5 = st.columns([2.1, 1.55, 0.72, 0.72, 0.85], vertical_alignment="center")
    with nv1:
        ws_opts = ["set", "parts", "archive", "spec_db"] if is_internal else ["set", "parts"]
        ws_labels = {
            "set": "セット",
            "parts": "部材BOM",
            "archive": f"案件一覧({len(st.session_state['oem_proposals'])})",
            "spec_db": f"仕様・試験DB({len(st.session_state['oem_spec_evidence'])})",
        }
        cur_ws = st.session_state["oem_workspace_tab"]
        if cur_ws not in ws_opts:
            cur_ws = "set"
            st.session_state["oem_workspace_tab"] = "set"
        picked_ws = st.segmented_control(
            "ワークスペース",
            ws_opts,
            default=cur_ws,
            format_func=lambda k: ws_labels[k],
            label_visibility="collapsed",
            key="oem_ws_seg",
        )
        if picked_ws is not None and picked_ws != cur_ws:
            st.session_state["oem_workspace_tab"] = picked_ws
            st.rerun()
    with nv2:
        comp_ids = [c["id"] for c in companies_list]
        c_idx = comp_ids.index(st.session_state["oem_company_id"]) if st.session_state["oem_company_id"] in comp_ids else 0
        sel_cid = _safe_selectbox(
            "見積先会社",
            comp_ids,
            index=c_idx,
            format_func=lambda cid: (
                f"{company_map[cid]['name']}【{company_map[cid]['rank']}】"
                if is_internal else company_map[cid]["client_label"]
            ),
            label_visibility="collapsed",
            key="oem_hdr_comp_sel",
        )
        if sel_cid != st.session_state["oem_company_id"]:
            st.session_state["oem_company_id"] = sel_cid
            st.rerun()
    with nv3:
        if is_internal:
            pver = int(st.session_state["oem_prop_ver"])
            with st.popover("案件カルテ", icon=":material/assignment:", use_container_width=True):
                pm_cur = {**DEFAULT_PROPOSAL_META, **st.session_state.get("oem_proposal_meta", {})}
                st.session_state["oem_proposal_name"] = st.text_input(
                    "案件名", value=st.session_state.get("oem_proposal_name", ""), key=f"hdr_prop_name_in_{pver}"
                )
                mc1, mc2 = st.columns(2)
                with mc1:
                    pm_cur["channel"] = st.radio(
                        "商流表記", ["direct", "wholesale"],
                        index=0 if pm_cur["channel"] == "direct" else 1,
                        format_func=lambda v: "法人直販（単価）" if v == "direct" else "卸・代理店（下代+上代）",
                        key=f"hdr_meta_ch_{pver}",
                    )
                    pm_cur["case_type"] = st.radio(
                        "案件区分", ["normal", "tender"],
                        index=0 if pm_cur["case_type"] == "normal" else 1,
                        format_func=lambda v: "通常法人" if v == "normal" else "入札・仕様指定",
                        key=f"hdr_meta_ct_{pver}",
                    )
                with mc2:
                    st_opts = ["作成中", "提案済", "成約", "見送り"]
                    pm_cur["status"] = st.selectbox(
                        "ステータス", st_opts,
                        index=st_opts.index(pm_cur["status"]) if pm_cur["status"] in st_opts else 0,
                        key=f"hdr_meta_st_{pver}",
                    )
                    pm_cur["contact_name"] = st.text_input("先方担当者", value=pm_cur["contact_name"], key=f"hdr_meta_cn_{pver}")
                pm_cur["purpose"] = st.text_input("導入目的", value=pm_cur["purpose"], key=f"hdr_meta_pur_{pver}")
                pm_cur["delivery_due"] = st.text_input("希望納期", value=pm_cur["delivery_due"], key=f"hdr_meta_due_{pver}")
                pm_cur["hearing_memo"] = st.text_area("商談・ヒアリングメモ", value=pm_cur["hearing_memo"], height=68, key=f"hdr_meta_hm_{pver}")
                if pm_cur["case_type"] == "tender":
                    pm_cur["tender_req_memo"] = st.text_area("先方必須要件・見送り理由メモ", value=pm_cur["tender_req_memo"], height=60, key=f"hdr_meta_tr_{pver}")
                pm_cur["show_volume_tiers"] = st.checkbox("ロット別単価表（100/300/500）をA4提案書に印字", value=bool(pm_cur["show_volume_tiers"]), key=f"hdr_meta_vt_{pver}")
                pm_cur["valid_days"] = int(st.number_input("有効期限（日）", min_value=7, max_value=180, value=int(pm_cur["valid_days"]), step=10, key=f"hdr_meta_vd_{pver}"))
                st.session_state["oem_proposal_meta"] = pm_cur
    with nv4:
        if is_internal:
            with st.popover(f"案件({len(st.session_state['oem_proposals'])})", icon=":material/folder_open:", use_container_width=True):
                if st.button("白紙の新規案件を作成", icon=":material/add:", type="primary", use_container_width=True, key="hdr_new_prop_btn"):
                    st.session_state["oem_proposal_id"] = None
                    st.session_state["oem_proposal_rev"] = 0
                    st.session_state["oem_proposal_name"] = f"新規OEM案件_{datetime.now().strftime('%m%d')}"
                    st.session_state["oem_proposal_meta"] = dict(DEFAULT_PROPOSAL_META)
                    st.session_state["oem_sets"] = [{
                        "id": "SET-A", "name": "A案：新規OEMセット", "tags": ["オフィス用"],
                        "price": 3000, "price_mode": "company_stack", "price_adjust": 0,
                        "overhead_markup": False, "shipping_included": True,
                        "pack_name": "A4ファイル型 備蓄BOX", "pack_cost": 280, "labor_cost": 150, "ship_cost": 400,
                        "memo": "", "is_recommended": True, "items": [],
                    }]
                    st.session_state["oem_active_id"] = "SET-A"
                    st.session_state["oem_saved_sig"] = ""
                    _bump_proposal_version()
                    st.rerun()
                if st.session_state["oem_proposals"]:
                    st.caption("保存済み案件から開く")
                    for pr in st.session_state["oem_proposals"][:8]:
                        if st.button(f"[{pr.get('meta', {}).get('status', '作成中')}] {pr['name'][:18]}", key=f"hdr_open_p_{pr['id']}", use_container_width=True):
                            _open_proposal(pr, as_clone=False)
                            st.rerun()
    with nv5:
        new_in = st.toggle(
            "社内編集",
            value=is_internal,
            key="oem_hdr_internal_tog",
            help="商談中にお客様へ見せる時はOFF（緑ライン）にしてください。",
        )
        if new_in != is_internal:
            st.session_state["oem_internal_mode"] = new_in
            st.rerun()

    # 楽観ロック競合警告バナー（他ユーザーが先に保存した場合）
    if st.session_state.get("oem_rev_conflict") and is_internal:
        cf1, cf2, cf3 = st.columns([2.2, 0.9, 0.9], vertical_alignment="center")
        with cf1:
            st.error("他のスタッフが先に同じ案件を保存しました（版数 rev 競合）。上書き事故を防ぐため保存を停止しています。")
        with cf2:
            if st.button("別名で保存", type="primary", use_container_width=True, key="oem_conflict_save_as"):
                _save_active_proposal(as_new_name=f"{st.session_state['oem_proposal_name']}（複製）")
                st.session_state["oem_toast_msg"] = "別名案件として安全に保存しました"
                st.rerun()
        with cf3:
            if st.button("最新を読み直す", use_container_width=True, key="oem_conflict_reload"):
                cur_id = st.session_state.get("oem_proposal_id")
                latest = next((r for r in st.session_state["oem_proposals"] if r["id"] == cur_id), None)
                if latest:
                    _open_proposal(latest, as_clone=False)
                st.rerun()

    # ==========================================================
    # 4. モーダル：A/B/C案 見比べ（連続編集＆全案まとめExcel）
    # ==========================================================
    @st.dialog("A案・B案・C案 見比べ", width="large")
    def open_set_compare_modal():
        cur_co = company_map[st.session_state["oem_company_id"]]
        t_mgn = int(st.session_state.get("oem_target_mgn", 30))
        o_qty = int(st.session_state.get("oem_order_qty", 100))
        pmeta_c = {**DEFAULT_PROPOSAL_META, **st.session_state.get("oem_proposal_meta", {})}
        ch = pmeta_c.get("channel", "direct")
        plbl = get_price_label(ch)

        sets_all = st.session_state["oem_sets"]
        if len(sets_all) < 2:
            st.info("見比べるには2案以上必要です。右ペインの「＋ 新規案」からB案を複製・追加してください。")
            return

        metrics_list = [
            (ps, calc_set_metrics_pro(
                ps, cur_co, catalog_map,
                target_margin=t_mgn, order_qty=o_qty,
                rank_price_map=rank_price_map, price_cache=price_cache,
            ))
            for ps in sets_all[:4]
        ]
        base_m = metrics_list[0][1]
        cols = st.columns(len(metrics_list))
        col_to_pid = {}
        col_labels = []
        used_l = set()

        for idx_m, (ps, pm) in enumerate(metrics_list):
            lbl = ps["name"][:14]
            if lbl in used_l:
                lbl = f"{lbl}#{idx_m + 1}"
            used_l.add(lbl)
            col_labels.append(lbl)
            col_to_pid[lbl] = ps["id"]

            dp = pm["price"] - base_m["price"]
            ship_s = "送料込" if ps.get("shipping_included", True) else "送料別"
            rec_b = '<span style="background:#0f766e; color:#fff; font-size:10px; padding:2px 6px; border-radius:4px; font-weight:700;">★推奨</span> ' if ps.get("is_recommended") else ""
            diff_b = "基準案" if idx_m == 0 else f"基準比 {'+' if dp > 0 else ''}¥{dp:,}"
            with cols[idx_m]:
                internal_html = (
                    f'<div style="font-size:11.5px; color:#475569;">原価 ¥{pm["total_cost"]:,} ／ 粗利 <b style="color:{"#047857" if pm["margin_pct"] >= t_mgn else "#dc2626"};">¥{pm["profit"]:,}（{pm["margin_pct"]:.1f}%）</b></div>'
                    if is_internal else ""
                )
                st.markdown(
                    f'<div style="background:#fff; border:{"2px solid #0f766e" if ps.get("is_recommended") else "1px solid #cbd5e1"}; border-radius:8px; padding:10px 12px; margin-bottom:6px;">'
                    f'<div style="font-size:13px; font-weight:800; color:#0f172a;">{rec_b}{_html.escape(ps["name"])}</div>'
                    f'<div style="font-size:20px; font-weight:900; color:#0f766e; margin:3px 0;">¥{pm["price"]:,} <span style="font-size:11px; color:#475569;">({ship_s})</span></div>'
                    f'<div style="font-size:11px; color:#64748b;">{plbl}・税込 ¥{pm["price_inc_tax"]:,} ／ {diff_b}</div>'
                    f'{internal_html}'
                    f'<div style="font-size:11px; color:#475569; margin-top:3px;">{_html.escape(ps.get("pack_name", ""))} ／ 全{pm["item_kinds"]}種({pm["total_pcs"]}点)</div>'
                    f'{render_balance_pills_html(pm["covered_cats"], compact=True)}'
                    f'</div>',
                    unsafe_allow_html=True,
                )

        only_diff = st.checkbox("案ごとの違いがある商品だけ表示", value=False, key="dlg_set_only_diff")
        used_skus = []
        for ps, _ in metrics_list:
            for it in ps["items"]:
                if it["sku"] not in used_skus:
                    used_skus.append(it["sku"])

        diff_rows = []
        for sk in used_skus:
            cinfo = catalog_map.get(sk)
            if not cinfo:
                continue
            ck = cinfo.get("cat", "other")
            row = {"カテゴリ": CAT_META.get(ck, CAT_META["other"])[0], "品番": sk, "商品名": cinfo["name"]}
            qs = []
            for (ps, _), clbl in zip(metrics_list, col_labels):
                hq = sum(int(x["qty"]) for x in ps["items"] if x["sku"] == sk)
                qs.append(hq)
                row[clbl] = hq if is_internal else (f"◎ ({hq})" if hq > 0 else "—")
            if only_diff and len(set(qs)) <= 1:
                continue
            diff_rows.append(row)

        if diff_rows:
            if is_internal:
                col_cfg = {cl: st.column_config.NumberColumn(cl, min_value=0, max_value=999, step=1, format="%d個") for cl in col_labels}
                ed_df = st.data_editor(
                    pd.DataFrame(diff_rows),
                    disabled=["カテゴリ", "品番", "商品名"],
                    column_config=col_cfg,
                    hide_index=True,
                    use_container_width=True,
                    key=f"dlg_cmp_ed_{st.session_state['oem_cmp_ed_ver']}_{only_diff}",
                )
                if apply_set_comparison_qty_edits(st.session_state["oem_sets"], col_to_pid, ed_df.to_dict("records")):
                    st.session_state["oem_cmp_ed_ver"] += 1
                    st.session_state["oem_cart_ver"] += 1
                    st.rerun(scope="fragment")
            else:
                st.dataframe(pd.DataFrame(diff_rows), hide_index=True, use_container_width=True)

        xl_all = build_multi_plan_excel_bytes(
            metrics_list, cur_co, catalog_map,
            channel=ch, evidence_list=st.session_state["oem_spec_evidence"],
        )
        st.download_button(
            f"比較中 {len(metrics_list)}案まとめ Excel保存（原価非表示）",
            data=xl_all,
            file_name=f"OEM比較提案書_{sanitize_fname_token(st.session_state['oem_proposal_name'])}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    @st.dialog("部材見積 A案・B案・C案 見比べ", width="large")
    def open_bom_compare_modal():
        parts_map = {p["id"]: p for p in st.session_state["oem_parts_master"]}
        boms = st.session_state["oem_bom_plans"][:4]
        if len(boms) < 2:
            st.info("比較するには2案以上必要です。")
            return
        bm_list = [(po, calc_bom_metrics(po, parts_map)) for po in boms]
        cols = st.columns(len(bm_list))
        for idx_b, (po, pm) in enumerate(bm_list):
            with cols[idx_b]:
                in_ln = f'<div style="font-size:11.5px; color:#475569;">1個原価 ¥{pm["unit_cost_total"]:,.1f} ／ 粗利 ¥{pm["profit_int"]:,}（{pm["margin_pct"]:.1f}%）</div>' if is_internal else ""
                st.markdown(
                    f'<div style="background:#fff; border:1px solid #cbd5e1; border-radius:8px; padding:10px 12px; margin-bottom:6px;">'
                    f'<div style="font-size:13px; font-weight:800;">{_html.escape(po["name"])}</div>'
                    f'<div style="font-size:20px; font-weight:900; color:#0f766e;">¥{pm["sell_price"]:,} <span style="font-size:11px; color:#475569;">({pm["use_count"]}回)</span></div>'
                    f'{in_ln}'
                    f'<div style="font-size:11px; color:#64748b;">1回あたり 約¥{pm["sell_per_use"]:,.1f} ／ ロット{pm["lot_qty"]:,}個</div>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
        mat = []
        for ck, clbl, *_ in PART_CATEGORIES:
            if not is_internal and ck in ("labor", "logistics"):
                continue
            row = {"区分": clbl}
            for po, pm in bm_list:
                hits = [x for x in pm["parts_detail"] if x["cat"] == ck]
                row[po["name"][:14]] = (
                    "＋".join(f"{x['name'].split('（')[0]}×{x['qty']}" + (f"(¥{x['sub_cost']:,.0f})" if is_internal else "") for x in hits)
                    if hits else "—"
                )
            mat.append(row)
        st.dataframe(pd.DataFrame(mat), hide_index=True, use_container_width=True)
        st.download_button(
            f"部材仕様 {len(bm_list)}案まとめ Excel保存（原価非表示）",
            data=build_multi_bom_excel_bytes(bm_list, active_company),
            file_name=f"OEM部材比較_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    # ==========================================================
    # 5. ワークスペースA：防災セット組みパズル（@st.fragment 高速2ペイン）
    # ==========================================================
    @st.fragment
    def render_set_cockpit_fragment():
        cur_co = company_map[st.session_state["oem_company_id"]]
        pmeta = {**DEFAULT_PROPOSAL_META, **st.session_state.get("oem_proposal_meta", {})}
        ch = pmeta.get("channel", "direct")
        plbl = get_price_label(ch)
        t_mgn = int(st.session_state.get("oem_target_mgn", 30))
        o_qty = int(st.session_state.get("oem_order_qty", 100))
        active_set = _get_active_set()
        m = calc_set_metrics_pro(
            active_set, cur_co, catalog_map,
            target_margin=t_mgn, order_qty=o_qty,
            rank_price_map=rank_price_map, price_cache=price_cache,
        )
        all_metrics = [
            (ps, calc_set_metrics_pro(
                ps, cur_co, catalog_map,
                target_margin=t_mgn, order_qty=o_qty,
                rank_price_map=rank_price_map, price_cache=price_cache,
            ))
            for ps in st.session_state["oem_sets"]
        ]

        # ---------- 5A. お客様ご提案モード（閲覧・比較・提出専用） ----------
        if not is_internal:
            # 1本操作バー（本番引き算②：上部にも分かりやすい「内容を編集する」入口配置）
            ob1, ob2, ob3, ob4, ob5 = st.columns([1.0, 1.0, 1.15, 1.15, 1.0])
            with ob1:
                if st.button("内容を編集する", icon=":material/edit:", use_container_width=True, key="pub_back_edit_btn"):
                    st.session_state["oem_internal_mode"] = True
                    st.rerun()
            with ob2:
                if st.button(f"{len(all_metrics)}案を見比べる", icon=":material/compare:", use_container_width=True, key="pub_cmp_btn"):
                    open_set_compare_modal()
            with ob3:
                xl_bytes = (
                    build_multi_plan_excel_bytes(all_metrics, cur_co, catalog_map, channel=ch, evidence_list=st.session_state["oem_spec_evidence"])
                    if len(all_metrics) >= 2
                    else build_client_proposal_excel_bytes(active_set, m, cur_co, channel=ch, evidence_list=st.session_state["oem_spec_evidence"])
                )
                xl_fn = f"OEM提案書_{sanitize_fname_token(st.session_state['oem_proposal_name'])}_{datetime.now().strftime('%Y%m%d')}.xlsx"
                st.download_button(
                    f"全{len(all_metrics)}案まとめExcel" if len(all_metrics) >= 2 else "企画提案書Excel",
                    data=xl_bytes,
                    file_name=xl_fn,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                    type="primary",
                    use_container_width=True,
                )
            with ob4:
                a4_html = build_a4_proposal_html(
                    {**pmeta, "proposal_name": st.session_state.get("oem_proposal_name", "")},
                    all_metrics, cur_co,
                    evidence_list=st.session_state["oem_spec_evidence"],
                )
                st.download_button(
                    "A4企画提案書(PDF印刷用)",
                    data=a4_html.encode("utf-8"),
                    file_name=f"A4企画提案書_{sanitize_fname_token(st.session_state['oem_proposal_name'])}_{datetime.now().strftime('%Y%m%d')}.html",
                    mime="text/html",
                    icon=":material/picture_as_pdf:",
                    use_container_width=True,
                )
            with ob5:
                with st.popover("メール＆稟議", icon=":material/mail:", use_container_width=True):
                    mt1, mt2 = st.tabs(["フォローメール", "稟議ドラフト"])
                    with mt1:
                        tone_c = st.radio("トーン", ["formal", "followup"], format_func=lambda v: "丁寧な初回提案" if v == "formal" else "商談お礼・確認", horizontal=True, key="pub_mail_tone")
                        subj, body = build_followup_email_texts(all_metrics, cur_co, tone=tone_c, channel=ch)
                        st.caption("件名")
                        st.code(subj, language="text")
                        st.caption("本文（原価・個別単価除外済）")
                        st.code(body, language="text")
                    with mt2:
                        st.code(build_ringi_draft_text(pmeta, all_metrics, cur_co), language="text")

            # 案切替ボタン
            pcols = st.columns(min(len(all_metrics), 4))
            for idx_p, (ps, pm) in enumerate(all_metrics):
                with pcols[idx_p % len(pcols)]:
                    star = "★ " if ps.get("is_recommended") else ""
                    if st.button(
                        f"{star}¥{pm['price']:,}｜{ps['name'][:14]}",
                        key=f"pub_sel_set_{ps['id']}",
                        type="primary" if ps["id"] == active_set["id"] else "secondary",
                        use_container_width=True,
                    ):
                        st.session_state["oem_active_id"] = ps["id"]
                        st.rerun(scope="fragment")

            ship_s = "送料込" if active_set.get("shipping_included", True) else "送料別"
            rec_banner = '<div style="background:#0f766e; color:#fff; font-size:11px; font-weight:800; padding:3px 10px; border-radius:6px 6px 0 0; margin:-14px -16px 10px -16px;">★ おすすめプラン</div>' if active_set.get("is_recommended") else ""
            msrp_line = f'<div style="font-size:11px; color:#475569;">参考上代目安：¥{m["msrp_est"]:,}（税別）</div>' if ch == "wholesale" else ""
            guide_html = "".join(
                f'<span style="background:{"#ecfdf5" if ok else "#f1f5f9"}; color:{"#065f46" if ok else "#94a3b8"}; '
                f'border:1px solid {"#6ee7b7" if ok else "#cbd5e1"}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; margin-right:5px;">'
                f'{"✓ " if ok else "− "}{lbl}</span>'
                for lbl, ok in m["guideline_checks"]
            )
            st.markdown(
                f'<div style="background:#fff; border:{"2px solid #0f766e" if active_set.get("is_recommended") else "1px solid #cbd5e1"}; border-radius:10px; padding:14px 16px; margin:8px 0 10px 0;">'
                f'{rec_banner}'
                f'<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px;">'
                f'<div>'
                f'<div style="font-size:12px; color:#0f766e; font-weight:700;">{_html.escape(cur_co["name"] + " 様 ご提案") if cur_co["id"] != "STD" else "オリジナル防災セット ご提案"}</div>'
                f'<div style="font-size:20px; font-weight:900; color:#0f172a;">{_html.escape(active_set["name"])}</div>'
                f'<div style="font-size:12.5px; color:#475569; margin-top:4px;">包材：<b>{_html.escape(active_set.get("pack_name", ""))}</b> ／ 全<b>{m["item_kinds"]}種（{m["total_pcs"]}点）</b> ／ {m["min_shelf_short"]}</div>'
                f'</div>'
                f'<div style="text-align:right; background:#ecfdf5; border:1px solid #6ee7b7; border-radius:8px; padding:8px 14px;">'
                f'<div style="font-size:11px; color:#065f46; font-weight:700;">{plbl}（1セット・税別・{ship_s}）</div>'
                f'<div style="font-size:24px; font-weight:900; color:#047857;">¥{m["price"]:,} <span style="font-size:12px; color:#065f46;">(税込 ¥{m["price_inc_tax"]:,})</span></div>'
                f'{msrp_line}'
                f'<div style="font-size:11.5px; color:#065f46; font-weight:700;">{m["order_qty"]:,}セット税込総額 ¥{m["order_sales_inc_tax"]:,} ／ 月額約¥{m["monthly_per_person"]}/人</div>'
                f'</div></div>'
                f'<div style="margin-top:8px; font-size:12px; color:#334155;">{_html.escape(active_set.get("memo", ""))}</div>'
                f'<div style="margin-top:8px; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">'
                f'<div>{render_balance_pills_html(m["covered_cats"])}</div>'
                f'<div style="font-size:11.5px; color:#475569;">備蓄4要素：{guide_html}</div>'
                f'</div>'
                f'<div style="margin-top:8px; padding-top:8px; border-top:1px solid #e2e8f0; font-size:11.5px; color:#475569; display:flex; flex-wrap:wrap; gap:14px;">'
                f'<span>保管目安：外箱 約<b>{m["storage_cases"]}ケース</b>（コピー用紙箱 約{m["storage_copy_boxes"]}箱分／書庫 約{m["storage_cabinets"]}台分）</span>'
                f'<span>5年後更新：{"期限品のみ交換で 約<b>" + str(m["renewal_save_pct"]) + "%圧縮</b>" if m["renewal_save_pct"] > 0 else "長期雑貨中心で維持負担軽減"}</span>'
                f'</div></div>',
                unsafe_allow_html=True,
            )

            if m["items_detail"]:
                pub_rows = [
                    {
                        "No.": i,
                        "カテゴリ": it["cat_label"],
                        "商品名": it["name"],
                        "数量": it["qty"],
                        "特徴・ポイント": clean_public_item_note(it.get("note", "")),
                        "保存目安": it["shelf_txt"],
                    }
                    for i, it in enumerate(m["items_detail"], 1)
                ]
                st.dataframe(pd.DataFrame(pub_rows), hide_index=True, use_container_width=True)
            else:
                st.info("構成品がまだ入っていません。左上の「内容を編集する」から商品を追加してください。")
            return

        # ---------- 5B. 社内編集モード（1枚の白いKPIバー ＋ 左右2ペイン） ----------
        # 提案済/成約時の上書き防止ロック注意バナー
        if pmeta["status"] in ("提案済", "成約"):
            lb1, lb2 = st.columns([3.0, 1.0], vertical_alignment="center")
            with lb1:
                st.markdown(
                    f'<div style="background:#fffbeb; border:1px solid #fcd34d; border-left:4px solid #d97706; border-radius:8px; '
                    f'padding:6px 12px; font-size:12px; color:#92400e; margin-bottom:6px;">'
                    f'この案件は<b>【{_html.escape(pmeta["status"])}】</b>です。提出証跡を保つため、条件変更時は「流用して新規作成」を推奨します。</div>',
                    unsafe_allow_html=True,
                )
            with lb2:
                if st.button("流用して新規作成", icon=":material/content_copy:", use_container_width=True, key="set_clone_locked_btn"):
                    cur_rec = next((r for r in st.session_state["oem_proposals"] if r["id"] == st.session_state.get("oem_proposal_id")), None)
                    if cur_rec:
                        _open_proposal(cur_rec, as_clone=True)
                    else:
                        st.session_state["oem_proposal_id"] = None
                        st.session_state["oem_proposal_rev"] = 0
                        st.session_state["oem_proposal_name"] = f"{st.session_state['oem_proposal_name']}（改訂）"
                        st.session_state["oem_proposal_meta"]["status"] = "作成中"
                        _bump_proposal_version()
                    st.rerun()

        # 1枚の白い横長KPIバー（4区画＋目標粗利プログレスバー）
        allowed_cost = int(round(m["price"] * (1.0 - t_mgn / 100.0)))
        remain_cost = allowed_cost - m["total_cost"]
        mgn_ok = m["margin_pct"] >= t_mgn
        mgn_col = "#047857" if mgn_ok else "#dc2626"
        prog_w = min(100, max(0, int(round((m["margin_pct"] / max(t_mgn, 1)) * 100)))) if m["price"] > 0 else 0
        inv_txt = (
            f"不足{len(m['shortages'])}品（最大{m['max_buildable']:,}）"
            if m["shortages"]
            else (f"即納OK（最大{m['max_buildable']:,}）" if m["has_stock_managed_items"] else "別途手配")
        )
        inv_col = "#dc2626" if m["shortages"] else "#0f766e"
        st.markdown(
            f'<div class="oem-kpi-bar">'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">{plbl}（{"送料込" if m["shipping_included"] else "送料別"}・税込¥{m["price_inc_tax"]:,}）</div>'
            f'<div style="font-size:21px; font-weight:900; color:#0f172a;">¥{m["price"]:,}</div>'
            f'<div style="font-size:11px; color:#64748b;">会社積上 ¥{m["company_stacked_price"]:,} ／ {m["tax_note"]}</div></div>'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">1セット粗利 ／ 粗利率（目標{t_mgn}%）</div>'
            f'<div style="font-size:21px; font-weight:900; color:{mgn_col};">¥{m["profit"]:,} <span style="font-size:14px;">({m["margin_pct"]:.1f}%)</span></div>'
            f'<div style="height:5px; background:#e2e8f0; border-radius:99px; margin-top:4px;"><div style="height:5px; width:{prog_w}%; background:{mgn_col}; border-radius:99px;"></div></div></div>'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">1セット総原価（残原価枠）</div>'
            f'<div style="font-size:21px; font-weight:900; color:#0f172a;">¥{m["total_cost"]:,}</div>'
            f'<div style="font-size:11px; color:{mgn_col}; font-weight:700;">{"あと ¥" + format(remain_cost, ",") + " 追加可" if remain_cost >= 0 else "原価 ¥" + format(abs(remain_cost), ",") + " 超過"}</div></div>'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">{m["order_qty"]:,}セット受注採算 ＆ 在庫</div>'
            f'<div style="font-size:17px; font-weight:900; color:#0f172a;">売上¥{m["order_sales_total"]:,} ／ 粗利¥{m["order_profit_total"]:,}</div>'
            f'<div style="font-size:11px; color:{inv_col}; font-weight:700;">{inv_txt}</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        # 左右2ペイン（左44% 商品棚 ／ 右56% カート＆提案仕上げ）
        pane_l, pane_r = st.columns([4.4, 5.6], gap="medium")

        # ==================== 左ペイン：商品を選ぶ棚 ====================
        with pane_l:
            st.markdown(
                f'<div style="font-size:12px; color:#475569; background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; padding:6px 10px; margin-bottom:6px;">'
                f'<b>{_html.escape(cur_co["name"])}</b>（{_html.escape(cur_co["rank"])}）｜ {_html.escape(cur_co["memo"])}</div>',
                unsafe_allow_html=True,
            )
            lt_shelf, lt_nat = st.tabs(["商品棚から選ぶ", "言葉・入札仕様チェック"])

            with lt_shelf:
                s1, s2 = st.columns([2.2, 1.0])
                with s1:
                    q_shelf = st.text_input(
                        "検索",
                        placeholder="品番・商品名・JANで全社横断検索（例：ABO-3500、トイレ）",
                        label_visibility="collapsed",
                        key="shelf_search_in",
                    )
                with s2:
                    cat_s = st.selectbox(
                        "カテゴリ",
                        ["all"] + [k for k, *_ in CATEGORIES],
                        format_func=lambda k: "全カテゴリ" if k == "all" else CAT_META[k][0],
                        label_visibility="collapsed",
                        key="shelf_cat_sel",
                    )

                f1, f2, f3 = st.columns([1.15, 1.0, 0.95])
                with f1:
                    only_budget_fit = st.checkbox(
                        f"残原価枠内(¥{max(0, remain_cost):,}以下)",
                        value=False,
                        key="shelf_remain_chk",
                    )
                with f2:
                    only_sp = st.checkbox(
                        f"★特値のみ({len(cur_co.get('special_prices', {}))})",
                        value=False,
                        disabled=(len(cur_co.get("special_prices", {})) == 0),
                        key="shelf_sp_chk",
                    )
                with f3:
                    with st.popover("仮商品を追加", icon=":material/add_box:", use_container_width=True):
                        tnm = st.text_input("仮商品名", placeholder="例：5年保存パン", key="pop_tmp_nm")
                        tcat = st.selectbox("カテゴリ", [k for k, *_ in CATEGORIES], format_func=lambda k: CAT_META[k][0], index=4, key="pop_tmp_cat")
                        tc_c1, tc_c2 = st.columns(2)
                        with tc_c1:
                            tcost = st.number_input("仮原価(円)", min_value=1, max_value=50000, value=280, step=10, key="pop_tmp_cost")
                        with tc_c2:
                            tsell = st.number_input("仮売価(円)", min_value=1, max_value=80000, value=480, step=10, key="pop_tmp_sell")
                        ttax = st.radio("税率", [8, 10], horizontal=True, format_func=lambda v: f"{v}%", key="pop_tmp_tax")
                        if st.button("仮商品をカートへ追加", type="primary", use_container_width=True, key="pop_tmp_add"):
                            if tnm.strip():
                                nsku = f"TMP-{len(st.session_state['oem_custom_catalog']) + 1:02d}"
                                st.session_state["oem_custom_catalog"].append({
                                    "sku": nsku, "name": tnm.strip(), "cat": tcat,
                                    "cost": int(tcost), "std_price": int(tsell), "stock": None,
                                    "has_expiry": (tcat == "food"), "shelf_life_months": 60 if tcat == "food" else None,
                                    "tax_rate": int(ttax), "note": "企画試作・新規手配",
                                    "is_temp": True, "is_core_oem": True,
                                })
                                st.session_state["_oem_pcache_sig"] = None
                                _add_sku_to_set(active_set, nsku, 1)
                                st.rerun(scope="fragment")

                # 衛生・防寒カテゴリ選択時のみ試験要件チップを表示（needs_recheck=False＆社外OK統一）
                ev_ok_skus_by_field = {}
                for e_raw in st.session_state["oem_spec_evidence"]:
                    en = normalize_evidence_rec(e_raw)
                    if en["judge"] == "◎" and en["external_share_ok"] and not en["needs_recheck"]:
                        for tsk in en["target_skus"]:
                            ev_ok_skus_by_field.setdefault(en["field_key"], set()).add(tsk)
                sel_ev_fk = None
                if cat_s == "hygiene":
                    sel_ev_fk = st.segmented_control(
                        "試験要件", ["antibacterial", "deodorant", "odor_test"],
                        format_func=lambda k: {"antibacterial": "抗菌試験◎", "deodorant": "消臭試験◎", "odor_test": "臭気透過◎"}[k],
                        label_visibility="collapsed", key="shelf_ev_hyg",
                    )
                elif cat_s == "warmth":
                    sel_ev_fk = st.segmented_control(
                        "試験要件", ["load_kg", "flame_insul", "quietness"],
                        format_func=lambda k: {"load_kg": "耐荷重◎", "flame_insul": "防炎断熱◎", "quietness": "静音性◎"}[k],
                        label_visibility="collapsed", key="shelf_ev_wm",
                    )

                # 高速フィルタ（初期表示は主力＆在庫あり確定上位45品、検索時は全1,696品から上位40件）
                q_toks = [t for t in re.split(r"[\s\u3000]+", str(q_shelf or "").strip().lower()) if t]
                sp_set = set(cur_co.get("special_prices", {}).keys())
                in_cart_map = {x["sku"]: int(x["qty"]) for x in active_set["items"]}
                ev_req_set = ev_ok_skus_by_field.get(sel_ev_fk, set()) if sel_ev_fk else None

                shelf_rows = []
                limit_n = 40 if q_toks else 45
                for it in catalog_all:
                    sk = it["sku"]
                    if cat_s != "all" and it.get("cat") != cat_s:
                        continue
                    if only_sp and sk not in sp_set:
                        continue
                    if ev_req_set is not None and sk not in ev_req_set:
                        continue
                    if only_budget_fit and int(it.get("cost", 0)) > max(0, remain_cost):
                        continue
                    if q_toks:
                        hay = search_index.get(sk, "")
                        if not all(t in hay for t in q_toks):
                            continue
                    elif not only_sp and cat_s == "all" and data_source == "real":
                        if not it.get("is_core_oem") or it.get("price_unconfirmed") or (it.get("stock") is not None and it["stock"] <= 0):
                            continue

                    u_sell, p_basis = price_cache.get(sk, (int(it.get("std_price", 0)), "標準"))
                    in_q = in_cart_map.get(sk, 0)
                    nm_disp = f"[入{in_q}] {it['name']}" if in_q > 0 else it["name"]
                    if it.get("cost_unconfirmed") or it.get("price_unconfirmed"):
                        nm_disp = f"⚠️ {nm_disp}"
                    shelf_rows.append({
                        "選択": False,
                        "個数": 1,
                        "品番": sk,
                        "商品名": nm_disp[:28],
                        "売価": u_sell,
                        "区分": p_basis,
                        "原価": int(it.get("cost", 0)),
                        "在庫": "-" if it.get("stock") is None else f"{it['stock']:,}",
                    })
                    if len(shelf_rows) >= limit_n:
                        break

                st.caption(f"表示中：{len(shelf_rows)}件（全{len(catalog_all):,}品から検索・複数チェックで一括追加）")
                with st.form(f"shelf_batch_form_{st.session_state['oem_cart_ver']}", border=False):
                    if shelf_rows:
                        ed_shelf = st.data_editor(
                            pd.DataFrame(shelf_rows),
                            disabled=["品番", "商品名", "売価", "区分", "原価", "在庫"],
                            column_config={
                                "選択": st.column_config.CheckboxColumn("選択", width="small"),
                                "個数": st.column_config.NumberColumn("数", min_value=1, max_value=99, step=1, width="small"),
                                "売価": st.column_config.NumberColumn("売価", format="¥%d"),
                                "原価": st.column_config.NumberColumn("原価", format="¥%d"),
                            },
                            hide_index=True,
                            use_container_width=True,
                            height=380,
                            key=f"shelf_ed_{st.session_state['oem_cart_ver']}_{cat_s}_{only_sp}_{only_budget_fit}_{len(q_toks)}",
                        )
                    else:
                        ed_shelf = pd.DataFrame()
                        st.info("該当する商品がありません。条件を緩めて再検索してください。")
                    add_batch = st.form_submit_button("チェックした商品をまとめて追加", type="primary", use_container_width=True)
                    if add_batch and not ed_shelf.empty:
                        picked_df = ed_shelf[ed_shelf["選択"] == True]  # noqa: E712
                        if not picked_df.empty:
                            for _, rr in picked_df.iterrows():
                                _add_sku_to_set(active_set, str(rr["品番"]), int(rr["個数"] or 1))
                            st.rerun(scope="fragment")

            with lt_nat:
                st.caption("① 依頼文・品番リストから一発セット、または ② 入札仕様書メールから試験DB照合ができます。")
                with st.form("nat_tender_form", border=False):
                    nt_txt = st.text_area(
                        "文章・仕様書を入力",
                        placeholder="例：予算4000円 200セット ABO-3500 1個、トイレ、ライト\nまたは入札仕様：抗菌試験・消臭試験あり、エアマット耐荷重150kg以上",
                        height=105,
                        label_visibility="collapsed",
                        key="nat_tender_txt",
                    )
                    nt1, nt2, nt3 = st.columns(3)
                    with nt1:
                        b_nat_add = st.form_submit_button("セットへ追加", type="primary", use_container_width=True)
                    with nt2:
                        b_nat_new = st.form_submit_button("別案(B案)で作成", use_container_width=True)
                    with nt3:
                        b_tender = st.form_submit_button("入札要件照合", use_container_width=True)

                if b_nat_add or b_nat_new:
                    if str(nt_txt or "").strip():
                        pres = parse_oem_set_natural_text(nt_txt, catalog_all, companies_list)
                        if pres["order_qty"]:
                            st.session_state["oem_order_qty"] = int(pres["order_qty"])
                        if pres["company_id"]:
                            st.session_state["oem_company_id"] = pres["company_id"]
                        tgt_s = active_set
                        if b_nat_new:
                            tgt_s = make_duplicated_set_plan(active_set, st.session_state["oem_sets"])
                            tgt_s["items"] = []
                            st.session_state["oem_sets"].append(tgt_s)
                            st.session_state["oem_active_id"] = tgt_s["id"]
                        if pres["budget"]:
                            tgt_s["price_mode"] = "fixed_budget"
                            tgt_s["price"] = int(pres["budget"])
                        for it_p in pres["items"]:
                            _add_sku_to_set(tgt_s, it_p["sku"], it_p["qty"])
                        st.session_state["_oem_nat_v_choices"] = pres["variant_choices"]
                        st.session_state["_oem_nat_target_sid"] = tgt_s["id"]
                        if pres["items"] or pres["budget"] or pres["order_qty"] or pres["company_id"] or pres["variant_choices"]:
                            st.rerun(scope="fragment")
                        else:
                            st.warning("一致する商品・予算が見つかりませんでした。")

                if st.session_state.get("_oem_nat_v_choices"):
                    st.caption("複数候補が見つかりました（チェックして追加）")
                    picked_vs = []
                    for vi, vc in enumerate(st.session_state["_oem_nat_v_choices"][:4]):
                        st.markdown(f"**「{vc['base_code']}」の候補**")
                        for sk_c in vc["candidates"][:6]:
                            ci_obj = catalog_map.get(sk_c, {})
                            us, _ = price_cache.get(sk_c, (0, ""))
                            if st.checkbox(f"{sk_c}｜{ci_obj.get('name', sk_c)[:18]} (売¥{us:,}/原¥{ci_obj.get('cost', 0):,})", key=f"nvchk_{vi}_{sk_c}"):
                                picked_vs.append((sk_c, max(1, int(vc.get("qty") or 1))))
                    if st.button("選択候補を追加", type="primary", key="nvchk_apply"):
                        ts = next((s for s in st.session_state["oem_sets"] if s["id"] == st.session_state.get("_oem_nat_target_sid")), active_set)
                        for sk_a, qa in picked_vs:
                            _add_sku_to_set(ts, sk_a, qa)
                        st.session_state["_oem_nat_v_choices"] = []
                        st.rerun(scope="fragment")

                if b_tender and str(nt_txt or "").strip():
                    st.session_state["_oem_tender_res"] = match_tender_requirements(
                        nt_txt, catalog_all, st.session_state["oem_spec_evidence"]
                    )

                tres = st.session_state.get("_oem_tender_res")
                if tres:
                    st.markdown(f"**検出要件**：" + " / ".join(fl for _, fl, _ in tres["detected"]))
                    if tres["rows"]:
                        t_df_rows = []
                        for r in tres["rows"]:
                            rd = {"品番": r["sku"], "商品名": r["name"][:22], "適合": f"{r['ok_cnt']}/{r['req_cnt']}", **r["cells"]}
                            t_df_rows.append(rd)
                        st.dataframe(pd.DataFrame(t_df_rows), hide_index=True, use_container_width=True)
                    else:
                        st.info("仕様・試験DBに該当カテゴリの登録データがまだありません。「仕様・試験DB」タブから1件登録すると即照合できます。")
                    if tres["alt_suggestions"]:
                        st.info("💡 代替提案ガイド\n" + "\n".join(tres["alt_suggestions"]))
                    if tres["ask_msg"]:
                        st.caption("未確認（？）のみ社内確認メッセージ（コピー用）")
                        st.code(tres["ask_msg"], language="text")

        # ==================== 右ペイン：作成中のセット・カート ====================
        with pane_r:
            # 案切替バー ＋ 「＋ 新規案」ポップオーバー ＋ 見比べモーダル
            rc1, rc2, rc3 = st.columns([2.4, 0.95, 0.95], vertical_alignment="center")
            with rc1:
                set_ids = [s["id"] for s in st.session_state["oem_sets"]]
                set_lbl_map = {
                    ps["id"]: f"{'★' if ps.get('is_recommended') else ''}{ps['name'][:11]} ¥{pm['price']:,}"
                    for ps, pm in all_metrics
                }
                picked_sid = st.segmented_control(
                    "編集案",
                    set_ids,
                    default=active_set["id"],
                    format_func=lambda sid: set_lbl_map.get(sid, sid),
                    label_visibility="collapsed",
                    key="cart_set_seg",
                )
                if picked_sid is not None and picked_sid != active_set["id"]:
                    st.session_state["oem_active_id"] = picked_sid
                    st.rerun(scope="fragment")
            with rc2:
                with st.popover("＋ 新規案", use_container_width=True):
                    if st.button("今の案を複製（B案等）", icon=":material/content_copy:", type="primary", use_container_width=True, key="pop_dup_set"):
                        ds_new = make_duplicated_set_plan(active_set, st.session_state["oem_sets"])
                        ds_new["is_recommended"] = False
                        st.session_state["oem_sets"].append(ds_new)
                        st.session_state["oem_active_id"] = ds_new["id"]
                        st.rerun(scope="fragment")
                    if st.button("白紙から新規案を追加", icon=":material/add:", use_container_width=True, key="pop_blank_set"):
                        bs_new = make_duplicated_set_plan({**active_set, "name": "新規OEMセット", "items": []}, st.session_state["oem_sets"])
                        bs_new["is_recommended"] = False
                        st.session_state["oem_sets"].append(bs_new)
                        st.session_state["oem_active_id"] = bs_new["id"]
                        st.rerun(scope="fragment")
                    if st.session_state["oem_templates"]:
                        st.caption("社内定番テンプレから追加")
                        for ti, tpl in enumerate(st.session_state["oem_templates"][:5]):
                            if st.button(f"定番：{tpl['name'][:16]}", key=f"pop_tpl_add_{ti}", use_container_width=True):
                                ts_new = make_duplicated_set_plan(tpl, st.session_state["oem_sets"])
                                ts_new["is_recommended"] = False
                                st.session_state["oem_sets"].append(ts_new)
                                st.session_state["oem_active_id"] = ts_new["id"]
                                st.rerun(scope="fragment")
            with rc3:
                if st.button(f"見比べる({len(all_metrics)})", icon=":material/compare:", use_container_width=True, key="cart_open_cmp"):
                    open_set_compare_modal()

            # 案名 ＋ 「価格・包材・送料」ポップオーバー ＋ 削除
            pver = int(st.session_state["oem_prop_ver"])
            cn1, cn2, cn3 = st.columns([2.2, 1.25, 0.45], vertical_alignment="center")
            with cn1:
                ed_sn = st.text_input(
                    "案名",
                    value=active_set["name"],
                    label_visibility="collapsed",
                    key=f"cart_set_nm_{active_set['id']}_{pver}",
                )
                if ed_sn.strip() and ed_sn.strip() != active_set["name"]:
                    active_set["name"] = ed_sn.strip()
            with cn2:
                with st.popover("価格・包材・送料", icon=":material/tune:", use_container_width=True):
                    pm_sel = st.radio(
                        "販売金額の決め方", ["company_stack", "fixed_budget"],
                        index=0 if active_set.get("price_mode", "company_stack") == "company_stack" else 1,
                        format_func=lambda v: "会社単価積上" if v == "company_stack" else "先方予算固定",
                        horizontal=True,
                        key=f"ed_pm_{active_set['id']}_{pver}",
                    )
                    if pm_sel != active_set.get("price_mode"):
                        active_set["price_mode"] = pm_sel
                        st.rerun(scope="fragment")

                    pp1, pp2 = st.columns(2)
                    with pp1:
                        if pm_sel == "company_stack":
                            active_set["price_adjust"] = int(st.number_input("±値引/調整(円)", min_value=-50000, max_value=50000, value=int(active_set.get("price_adjust", 0)), step=50, key=f"ed_adj_{active_set['id']}_{pver}"))
                            oh_v = st.checkbox("諸掛にも利益を乗せる", value=bool(active_set.get("overhead_markup", False)), key=f"ed_oh_{active_set['id']}_{pver}")
                            if oh_v != bool(active_set.get("overhead_markup", False)):
                                active_set["overhead_markup"] = oh_v
                                st.rerun(scope="fragment")
                        else:
                            active_set["price"] = int(st.number_input("固定予算(円)", min_value=100, max_value=100000, value=max(100, int(active_set.get("price", 3000))), step=100, key=f"ed_bp_{active_set['id']}_{pver}"))
                    with pp2:
                        st.session_state["oem_target_mgn"] = int(st.number_input("目標粗利(%)", min_value=5, max_value=70, value=int(st.session_state["oem_target_mgn"]), step=5, key="oem_tmgn_in"))
                        st.session_state["oem_order_qty"] = int(st.number_input("希望セット数", min_value=1, max_value=100000, value=int(st.session_state["oem_order_qty"]), step=10, key="oem_oq_in"))

                    # Popover内バグ回避：送料込チェックを送料入力より上に配置
                    ship_inc_v = st.checkbox("送料込で提案", value=bool(active_set.get("shipping_included", True)), key=f"ed_ship_inc_{active_set['id']}_{pver}")
                    if ship_inc_v != bool(active_set.get("shipping_included", True)):
                        active_set["shipping_included"] = ship_inc_v
                        st.rerun(scope="fragment")

                    pk_c1, pk_c2, pk_c3 = st.columns(3)
                    with pk_c1:
                        active_set["pack_cost"] = int(st.number_input("包材(円)", min_value=0, max_value=10000, value=int(active_set.get("pack_cost", 0)), step=10, key=f"ed_pack_{active_set['id']}_{pver}"))
                    with pk_c2:
                        active_set["labor_cost"] = int(st.number_input("工賃(円)", min_value=0, max_value=5000, value=int(active_set.get("labor_cost", 0)), step=10, key=f"ed_labor_{active_set['id']}_{pver}"))
                    with pk_c3:
                        active_set["ship_cost"] = int(st.number_input("送料(円)", min_value=0, max_value=5000, value=int(active_set.get("ship_cost", 0)), step=50, disabled=not ship_inc_v, key=f"ed_ship_{active_set['id']}_{pver}"))

                    st.caption("包材プリセット（1クリック反映）")
                    p_bcols = st.columns(2)
                    for pi, (pnm, pcst) in enumerate(PACKAGING_PRESETS):
                        with p_bcols[pi % 2]:
                            if st.button(f"{pnm[:9]} ¥{pcst}", key=f"pk_set_{active_set['id']}_{pi}", use_container_width=True):
                                active_set["pack_name"] = pnm
                                active_set["pack_cost"] = int(pcst)
                                st.session_state.pop(f"ed_pack_{active_set['id']}_{pver}", None)
                                st.rerun(scope="fragment")
            with cn3:
                if len(st.session_state["oem_sets"]) > 1:
                    if st.button("削除", icon=":material/delete:", use_container_width=True, key=f"del_set_{active_set['id']}", help="この案を削除"):
                        st.session_state["oem_sets"] = [s for s in st.session_state["oem_sets"] if s["id"] != active_set["id"]]
                        st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
                        st.rerun(scope="fragment")

            # 未確定単価・原価0アラート
            if m["unconfirmed_items"]:
                w_txt = "、".join(u["sku"] for u in m["unconfirmed_items"][:5])
                st.warning(f"⚠️ 原価または単価が未確定の商品あり：{w_txt}")

            # 防災5アイコン（主役のみ絵文字許可）
            st.markdown(render_balance_pills_html(m["covered_cats"]), unsafe_allow_html=True)

            # 右カート本体：st.data_editor で数量直接編集（0で自動削除）
            if m["items_detail"]:
                cart_rows = [
                    {
                        "品番": it["sku"],
                        "商品名": it["name"][:24],
                        "数量": int(it["qty"]),
                        "売価": int(it["unit_sell"]),
                        "区分": it["price_basis"],
                        "小計": int(it["sub_sell"]),
                        "原価計": int(it["sub_cost"]),
                        "粗利": int(it["sub_profit"]),
                        "在庫": "-" if it.get("stock") is None else f"{it['stock']:,}",
                    }
                    for it in m["items_detail"]
                ]
                ed_cart = st.data_editor(
                    pd.DataFrame(cart_rows),
                    disabled=["品番", "商品名", "売価", "区分", "小計", "原価計", "粗利", "在庫"],
                    column_config={
                        "数量": st.column_config.NumberColumn("数量(0削除)", min_value=0, max_value=999, step=1),
                        "売価": st.column_config.NumberColumn("売価", format="¥%d"),
                        "小計": st.column_config.NumberColumn("小計", format="¥%d"),
                        "原価計": st.column_config.NumberColumn("原価計", format="¥%d"),
                        "粗利": st.column_config.NumberColumn("粗利", format="¥%d"),
                    },
                    hide_index=True,
                    use_container_width=True,
                    height=290,
                    key=f"cart_ed_{active_set['id']}_{st.session_state['oem_cart_ver']}",
                )
                # 数量変更・0削除の即時同期
                new_items_list = []
                cart_changed = False
                orig_by_sku = {x["sku"]: int(x["qty"]) for x in active_set["items"]}
                for _, cr in ed_cart.iterrows():
                    sk_c = str(cr["品番"])
                    nq = max(0, int(cr["数量"] or 0))
                    if nq != orig_by_sku.get(sk_c, 0):
                        cart_changed = True
                    if nq > 0:
                        new_items_list.append({"sku": sk_c, "qty": nq})
                if cart_changed:
                    active_set["items"] = new_items_list
                    st.session_state["oem_cart_ver"] += 1
                    st.rerun(scope="fragment")
            else:
                st.info("まだ商品が入っていません。左の商品棚でチェックを入れて「まとめて追加」してください。")

            # カート直下：1行仕上げバー（★イチオシ案 ＋ お客様向けひとことコメント）
            fn1, fn2 = st.columns([0.85, 2.35], vertical_alignment="center")
            with fn1:
                rec_v = st.checkbox("★ イチオシ案", value=bool(active_set.get("is_recommended", False)), key=f"ed_rec_{active_set['id']}_{pver}")
                if rec_v != bool(active_set.get("is_recommended", False)):
                    _set_recommended_exclusive(st.session_state["oem_sets"], active_set["id"], rec_v)
                    st.rerun(scope="fragment")
            with fn2:
                active_set["memo"] = st.text_input(
                    "お客様向けひとこと提案コメント",
                    value=str(active_set.get("memo", "")),
                    placeholder="例：デスク書庫に収まる定番モデル。5年後更新も最小コスト。",
                    label_visibility="collapsed",
                    key=f"ed_memo_{active_set['id']}_{pver}",
                )

            # 右ペイン下部：視線の終着点（案件を保存 → 提案プレビューを確認 → ⋯メニュー）
            ft1, ft2, ft3, ft4 = st.columns([1.2, 1.35, 1.0, 0.55])
            with ft1:
                is_dirty = _is_proposal_dirty()
                if st.button(
                    "案件を保存" if is_dirty else "保存済み ✓",
                    icon=":material/save:",
                    type="primary" if is_dirty else "secondary",
                    use_container_width=True,
                    key="cart_save_prop_btn",
                ):
                    ok_sv, st_sv = _save_active_proposal()
                    if ok_sv:
                        st.session_state["oem_toast_msg"] = f"案件「{st.session_state['oem_proposal_name']}」を保存しました（rev.{st.session_state['oem_proposal_rev']}）"
                    st.rerun()
            with ft2:
                if st.button("提案プレビューを確認 →", icon=":material/visibility:", use_container_width=True, key="cart_go_preview_btn"):
                    st.session_state["oem_internal_mode"] = False
                    st.rerun()
            with ft3:
                # 遅延2ステップ「提出一式ZIP」（A4提案書HTML＋Excel＋社外提出OK試験書）
                with st.popover("提出ZIP・添付", icon=":material/folder_zip:", use_container_width=True):
                    ev_all_inc = collect_plan_evidences(m["items_detail"], st.session_state["oem_spec_evidence"], include_unknown=True, only_shareable=False)
                    ev_share_ok = collect_plan_evidences(m["items_detail"], st.session_state["oem_spec_evidence"], include_unknown=False, only_shareable=True)
                    ev_blocked = [e for e in ev_all_inc if e["judge"] == "◎" and (not e["external_share_ok"] or e["needs_recheck"])]
                    st.caption(f"社外提出OK試験書：{len(ev_share_ok)}件")
                    if ev_blocked:
                        st.error(f"誤流出防止で除外：{len(ev_blocked)}件（社内確認専用または要再確認）")
                    if st.button("提出一式ZIPを生成", type="primary", use_container_width=True, key="gen_sub_zip_btn"):
                        a4_b = build_a4_proposal_html(
                            {**pmeta, "proposal_name": st.session_state.get("oem_proposal_name", "")},
                            all_metrics, cur_co, evidence_list=st.session_state["oem_spec_evidence"],
                        ).encode("utf-8")
                        xl_b = (
                            build_multi_plan_excel_bytes(all_metrics, cur_co, catalog_map, channel=ch, evidence_list=st.session_state["oem_spec_evidence"])
                            if len(all_metrics) >= 2
                            else build_client_proposal_excel_bytes(active_set, m, cur_co, channel=ch, evidence_list=st.session_state["oem_spec_evidence"])
                        )
                        xl_nm = f"OEM提案書_{sanitize_fname_token(st.session_state['oem_proposal_name'])}.xlsx"
                        zbytes = build_submission_zip_bytes(
                            st.session_state["oem_proposal_name"], a4_b, xl_b, xl_nm, ev_share_ok,
                            evidence_dir=evidence_files_dir,
                        )
                        st.session_state["_oem_ready_zip"] = zbytes
                    if st.session_state.get("_oem_ready_zip"):
                        z_mb = len(st.session_state["_oem_ready_zip"]) / (1024 * 1024)
                        if z_mb > 15.0:
                            st.warning(f"ZIPサイズが {z_mb:.1f}MB（15MB超）です。Googleドライブ共有リンクで送付してください。")
                        st.download_button(
                            f"提出一式ZIPをダウンロード ({z_mb:.2f}MB)",
                            data=st.session_state["_oem_ready_zip"],
                            file_name=f"提出一式_{sanitize_fname_token(st.session_state['oem_proposal_name'])}_{datetime.now().strftime('%Y%m%d')}.zip",
                            mime="application/zip",
                            use_container_width=True,
                        )
            with ft4:
                with st.popover("⋯", use_container_width=True):
                    if st.button("安い順（松竹梅）に並替", use_container_width=True, key="more_sort_price"):
                        st.session_state["oem_sets"].sort(
                            key=lambda s: calc_set_metrics_pro(s, cur_co, catalog_map, target_margin=t_mgn, order_qty=o_qty, price_cache=price_cache)["price"]
                        )
                        st.rerun(scope="fragment")
                    if st.button("この1案を社内定番へ登録", use_container_width=True, key="more_reg_tpl"):
                        st.session_state["oem_templates"].append(json.loads(json.dumps(active_set, ensure_ascii=False)))
                        save_json_safe(templates_json_path, st.session_state["oem_templates"])
                        st.session_state["oem_toast_msg"] = "社内定番テンプレへ登録しました"
                        st.rerun()
                    st.caption("既存見積画面用 1行コピー")
                    st.code(f"【{cur_co['name']}】{active_set['name']}（全{m['item_kinds']}種） {m['order_qty']}セット @¥{m['price']:,}", language="text")

    # ==========================================================
    # 6. ワークスペースB：部材組み合わせ（BOM・@st.fragment 2ペイン統一）
    # ==========================================================
    @st.fragment
    def render_bom_cockpit_fragment():
        parts_list = st.session_state["oem_parts_master"]
        parts_map = {p["id"]: p for p in parts_list}
        boms = st.session_state["oem_bom_plans"]
        plan = _get_active_bom()
        bm = calc_bom_metrics(plan, parts_map)
        all_bms = [(po, calc_bom_metrics(po, parts_map)) for po in boms]

        if not is_internal:
            b1, b2, b3, b4 = st.columns([1.0, 1.0, 1.2, 1.0])
            with b1:
                if st.button("内容を編集する", icon=":material/edit:", use_container_width=True, key="pub_bom_back_edit"):
                    st.session_state["oem_internal_mode"] = True
                    st.rerun()
            with b2:
                if st.button(f"{len(all_bms)}案を見比べる", icon=":material/compare:", use_container_width=True, key="pub_bom_cmp_btn"):
                    open_bom_compare_modal()
            with b3:
                xl_b = build_multi_bom_excel_bytes(all_bms, active_company) if len(all_bms) >= 2 else build_bom_client_excel_bytes(plan, bm, active_company["name"] if active_company["id"] != "STD" else "")
                st.download_button(
                    f"全{len(all_bms)}案 仕様Excel" if len(all_bms) >= 2 else "仕様ご提案書Excel",
                    data=xl_b,
                    file_name=f"OEM部材仕様書_{sanitize_fname_token(plan['name'])}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                    type="primary",
                    use_container_width=True,
                )
            with b4:
                with st.popover("フォローメール", icon=":material/mail:", use_container_width=True):
                    btone = st.radio("トーン", ["formal", "followup"], format_func=lambda v: "丁寧な初回提案" if v == "formal" else "商談お礼", horizontal=True, key="pub_bom_mail_tone")
                    bsub, bbody = build_bom_followup_email(all_bms, active_company, tone=btone)
                    st.code(bsub, language="text")
                    st.code(bbody, language="text")

            pcols = st.columns(min(len(all_bms), 4))
            for i_b, (po, pm) in enumerate(all_bms):
                with pcols[i_b % len(pcols)]:
                    if st.button(f"¥{pm['sell_price']:,}｜{po['name'][:14]}", key=f"pub_sel_bom_{po['id']}", type="primary" if po["id"] == plan["id"] else "secondary", use_container_width=True):
                        st.session_state["oem_bom_active_id"] = po["id"]
                        st.rerun(scope="fragment")

            st.markdown(
                f'<div style="background:#fff; border:1px solid #cbd5e1; border-top:3px solid #0f766e; border-radius:10px; padding:14px 16px; margin:8px 0;">'
                f'<div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px;">'
                f'<div><div style="font-size:18px; font-weight:900;">{_html.escape(plan["name"])}</div>'
                f'<div style="font-size:12px; color:#475569;">{_html.escape(plan.get("memo", ""))}</div></div>'
                f'<div style="text-align:right; background:#ecfdf5; border:1px solid #6ee7b7; border-radius:8px; padding:8px 14px;">'
                f'<div style="font-size:11px; color:#065f46;">ご提供単価（1個・税別）</div>'
                f'<div style="font-size:24px; font-weight:900; color:#047857;">¥{bm["sell_price"]:,}</div>'
                f'<div style="font-size:11.5px; color:#065f46;">1回あたり 約¥{bm["sell_per_use"]:,.1f} ／ {bm["lot_qty"]:,}個合計 ¥{bm["lot_sales_total"]:,}</div>'
                f'</div></div></div>',
                unsafe_allow_html=True,
            )
            pub_rows = [
                {"No.": i, "区分": pt["cat_label"], "採用仕様": pt["name"], "入数": f"{pt['qty']:,}{pt['unit']}", "仕様ポイント": pt["spec"]}
                for i, pt in enumerate([x for x in bm["parts_detail"] if x["cat"] not in ("labor", "logistics")], 1)
            ]
            st.dataframe(pd.DataFrame(pub_rows), hide_index=True, use_container_width=True)
            return

        # 社内編集モード：1枚の白いKPIバー
        mgn_ok = bm["margin_pct"] >= bm["target_margin"]
        mgn_col = "#047857" if mgn_ok else "#dc2626"
        st.markdown(
            f'<div class="oem-kpi-bar">'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">1個 部材総原価（1回原価）</div>'
            f'<div style="font-size:21px; font-weight:900;">¥{bm["unit_cost_total"]:,.1f}</div>'
            f'<div style="font-size:11px; color:#64748b;">1回 ¥{bm["cost_per_use"]:,.1f} ／ {bm["use_count"]}回分</div></div>'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">1個 想定下代（推奨）</div>'
            f'<div style="font-size:21px; font-weight:900; color:#0c4a6e;">¥{bm["sell_price"]:,}</div>'
            f'<div style="font-size:11px; color:#64748b;">1回売価 ¥{bm["sell_per_use"]:,.1f}（推奨¥{bm["recommended_sell_price"]:,}）</div></div>'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">1個 粗利 ／ 粗利率（目標{bm["target_margin"]}%）</div>'
            f'<div style="font-size:21px; font-weight:900; color:{mgn_col};">¥{bm["profit_int"]:,} ({bm["margin_pct"]:.1f}%)</div></div>'
            f'<div><div style="font-size:11px; color:#64748b; font-weight:700;">ロット {bm["lot_qty"]:,}個 合計</div>'
            f'<div style="font-size:17px; font-weight:900; color:#0f172a;">粗利 ¥{bm["lot_profit_total"]:,}</div>'
            f'<div style="font-size:11px; color:#64748b;">売上 ¥{bm["lot_sales_total"]:,} ／ 原価 ¥{bm["lot_cost_total"]:,}</div></div>'
            f'</div>',
            unsafe_allow_html=True,
        )

        bl, br = st.columns([4.2, 5.8], gap="medium")
        with bl:
            bt_lib, bt_nat = st.tabs(["部材マスター（20種）", "言葉で一発指定"])
            with bt_lib:
                cat_b = st.selectbox("区分", ["all"] + [k for k, *_ in PART_CATEGORIES], format_func=lambda k: "全区分" if k == "all" else PART_CAT_META[k][0], label_visibility="collapsed", key="bom_cat_f")
                show_parts = [p for p in parts_list if cat_b == "all" or p["cat"] == cat_b]
                for pt in show_parts:
                    pc1, pc2 = st.columns([2.6, 0.85], vertical_alignment="center")
                    with pc1:
                        st.markdown(f"**{pt['name'][:22]}**<br><span style='font-size:11px;color:#64748b;'>¥{pt['unit_cost']:g}/{pt['unit']}・{SCALE_MODE_LABELS.get(pt['scale_mode'], '固定')}</span>", unsafe_allow_html=True)
                    with pc2:
                        if st.button("追加", key=f"bom_add_p_{plan['id']}_{pt['id']}", use_container_width=True):
                            plan["lines"].append({"part_id": pt["id"], "qty_override": None})
                            st.rerun(scope="fragment")
                with st.expander("部材単価の編集・追加（ダミーマスター）", expanded=False):
                    ed_pm = st.data_editor(pd.DataFrame(parts_list), num_rows="dynamic", hide_index=True, use_container_width=True, key="bom_pm_ed")
                    if st.button("部材マスターを保存", type="primary", use_container_width=True, key="bom_pm_save"):
                        cleaned = [
                            {
                                "id": str(r["id"]).strip(), "cat": str(r.get("cat") or "logistics"),
                                "name": str(r["name"]).strip(), "unit_cost": float(r.get("unit_cost") or 0),
                                "unit": str(r.get("unit") or "個"), "scale_mode": str(r.get("scale_mode") or "fixed"),
                                "spec": str(r.get("spec") or ""), "supplier": str(r.get("supplier") or ""),
                            }
                            for _, r in ed_pm.iterrows() if str(r.get("id") or "").strip() and str(r.get("name") or "").strip()
                        ]
                        if cleaned:
                            st.session_state["oem_parts_master"] = cleaned
                            save_json_safe(parts_json_path, cleaned)
                            st.rerun(scope="fragment")
            with bt_nat:
                with st.form("bom_nat_form_v2", border=False):
                    bn_txt = st.text_input("条件入力", placeholder="例：50回分 500個 凝固剤B 処理袋A 白無地箱 モノクロ取説", label_visibility="collapsed", key="bom_nat_in_v2")
                    bn_c1, bn_c2 = st.columns(2)
                    with bn_c1:
                        bn_upd = st.form_submit_button("今の案へ反映", type="primary", use_container_width=True)
                    with bn_c2:
                        bn_new = st.form_submit_button("別案として作成", use_container_width=True)
                if bn_upd or bn_new:
                    bp = parse_natural_bom_text(bn_txt, parts_list, base_plan=plan)
                    tgt = make_duplicated_bom_plan(plan, boms) if bn_new else plan
                    if bn_new:
                        boms.append(tgt)
                        st.session_state["oem_bom_active_id"] = tgt["id"]
                    if bp["use_count"]:
                        tgt["use_count"] = int(bp["use_count"])
                    if bp["lot_qty"]:
                        tgt["lot_qty"] = int(bp["lot_qty"])
                    if bp["sell_price"]:
                        tgt["price_mode"] = "fixed"
                        tgt["sell_price"] = int(bp["sell_price"])
                    if bp["matched_parts"]:
                        tgt["lines"] = bp["merged_lines"]
                    st.rerun(scope="fragment")

        with br:
            bc1, bc2, bc3 = st.columns([2.3, 0.9, 0.9], vertical_alignment="center")
            with bc1:
                bids = [p["id"] for p in boms]
                blbls = {po["id"]: f"{po['name'][:11]} ¥{pm['sell_price']:,}" for po, pm in all_bms}
                pk_bid = st.segmented_control("部材案", bids, default=plan["id"], format_func=lambda k: blbls.get(k, k), label_visibility="collapsed", key="bom_seg_ctl")
                if pk_bid is not None and pk_bid != plan["id"]:
                    st.session_state["oem_bom_active_id"] = pk_bid
                    st.rerun(scope="fragment")
            with bc2:
                if st.button("＋ 複製", use_container_width=True, key="bom_dup_top"):
                    nb = make_duplicated_bom_plan(plan, boms)
                    boms.append(nb)
                    st.session_state["oem_bom_active_id"] = nb["id"]
                    st.rerun(scope="fragment")
            with bc3:
                if st.button(f"見比べる({len(boms)})", icon=":material/compare:", use_container_width=True, key="bom_cmp_top"):
                    open_bom_compare_modal()

            u1, u2, u3, u4 = st.columns([1.2, 1.0, 0.9, 0.9])
            with u1:
                plan["use_count"] = int(st.number_input("回数連動", min_value=1, max_value=500, value=int(plan["use_count"]), step=10, key=f"b_u_{plan['id']}"))
            with u2:
                plan["lot_qty"] = int(st.number_input("ロット(個)", min_value=10, max_value=100000, value=int(plan["lot_qty"]), step=100, key=f"b_l_{plan['id']}"))
            with u3:
                plan["target_margin"] = int(st.number_input("目標粗利%", min_value=5, max_value=75, value=int(plan["target_margin"]), step=5, key=f"b_m_{plan['id']}"))
            with u4:
                pm_b = st.selectbox("下代計算", ["margin_auto", "fixed"], index=0 if plan.get("price_mode", "margin_auto") == "margin_auto" else 1, format_func=lambda v: "粗利逆算" if v == "margin_auto" else "下代固定", key=f"b_pm_{plan['id']}")
                plan["price_mode"] = pm_b
            if plan["price_mode"] == "fixed":
                plan["sell_price"] = int(st.number_input("固定下代(円)", min_value=100, max_value=50000, value=max(100, int(plan.get("sell_price", 2500))), step=50, key=f"b_sp_{plan['id']}"))

            # 採用部材＆同区分A/B差し替え（差額表示）
            for idx_l, pt in enumerate(bm["parts_detail"]):
                same_cat = [p for p in parts_list if p["cat"] == pt["cat"]]
                cl, cs, cq, cd = st.columns([2.0, 1.7, 0.65, 0.4], vertical_alignment="center")
                with cl:
                    st.markdown(f"**{pt['name'][:20]}**<br><span style='font-size:11px;color:#64748b;'>¥{pt['unit_cost']:g}×{pt['qty']}=<b>¥{pt['sub_cost']:,.0f}</b></span>", unsafe_allow_html=True)
                with cs:
                    if len(same_cat) >= 2:
                        cids = [p["id"] for p in same_cat]
                        cix = cids.index(pt["part_id"]) if pt["part_id"] in cids else 0
                        def _fmt_sw(cid, _li=idx_l, _cur=pt["part_id"]):
                            cp = parts_map[cid]
                            if cid == _cur:
                                return f"現在:{cp['name'][:11]}"
                            d = simulate_part_swap_delta(plan, parts_map, _li, cid)
                            du = d["delta_unit_cost"]
                            return f"切替:{cp['name'][:10]} ({'+' if du > 0 else ''}¥{du:,.0f})"
                        pk_p = st.selectbox("切替", cids, index=cix, format_func=_fmt_sw, label_visibility="collapsed", key=f"bsw_{plan['id']}_{idx_l}_{pt['part_id']}")
                        if pk_p != pt["part_id"]:
                            plan["lines"][idx_l]["part_id"] = pk_p
                            st.rerun(scope="fragment")
                with cq:
                    nq = st.number_input("数", min_value=0, max_value=1000, value=int(pt["qty"]), step=1, label_visibility="collapsed", key=f"bq_{plan['id']}_{idx_l}_{plan['use_count']}_{pt['part_id']}")
                    if int(nq) != int(pt["qty"]):
                        plan["lines"][idx_l]["qty_override"] = int(nq)
                        st.rerun(scope="fragment")
                with cd:
                    if st.button("×", key=f"bdl_{plan['id']}_{idx_l}", use_container_width=True):
                        plan["lines"].pop(idx_l)
                        st.rerun(scope="fragment")

            st.markdown("---")
            sl1, sl2 = st.columns(2)
            with sl1:
                if st.button("防災セットのカタログへ登録", icon=":material/inventory_2:", use_container_width=True, key=f"bom_reg_cat_{plan['id']}"):
                    it_c = _register_bom_to_set_catalog(plan, bm, also_add_to_set=False)
                    st.session_state["oem_toast_msg"] = f"`{it_c['sku']}` をセットパズルへ登録しました"
                    st.rerun()
            with sl2:
                if st.button("登録して今の防災セットへ追加＆移動", icon=":material/arrow_forward:", type="primary", use_container_width=True, key=f"bom_reg_go_{plan['id']}"):
                    _register_bom_to_set_catalog(plan, bm, also_add_to_set=True)
                    st.session_state["oem_workspace_tab"] = "set"
                    st.rerun()

    # ==========================================================
    # 7. ワークスペースC：案件一覧アーカイブ（過去提案・テスト案件一元管理）
    # ==========================================================
    @st.fragment
    def render_archive_workspace():
        props = st.session_state["oem_proposals"]
        st.markdown("##### 案件一覧アーカイブ（過去提案・入札案件・テスト案件）")
        cnt_by = {s: sum(1 for r in props if r.get("meta", {}).get("status", "作成中") == s) for s in ("作成中", "提案済", "成約", "見送り")}
        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("総案件数", f"{len(props)}件")
        k2.metric("成約", f"{cnt_by['成約']}件")
        k3.metric("提案済", f"{cnt_by['提案済']}件")
        k4.metric("作成中", f"{cnt_by['作成中']}件")
        k5.metric("見送り", f"{cnt_by['見送り']}件")

        af1, af2, af3 = st.columns([1.8, 1.0, 1.0])
        with af1:
            aq = st.text_input("検索", placeholder="案件名・会社名・要件メモで検索", label_visibility="collapsed", key="arch_q")
        with af2:
            a_st = st.selectbox("ステータス", ["すべて", "作成中", "提案済", "成約", "見送り"], label_visibility="collapsed", key="arch_st")
        with af3:
            a_ct = st.selectbox("案件区分", ["すべて", "通常法人", "入札・仕様指定"], label_visibility="collapsed", key="arch_ct")

        filtered = []
        for r in props:
            rm = {**DEFAULT_PROPOSAL_META, **r.get("meta", {})}
            if a_st != "すべて" and rm["status"] != a_st:
                continue
            if a_ct == "通常法人" and rm["case_type"] != "normal":
                continue
            if a_ct == "入札・仕様指定" and rm["case_type"] != "tender":
                continue
            if aq.strip():
                hay = f"{r.get('name', '')} {r.get('company_name', '')} {rm.get('purpose', '')} {rm.get('tender_req_memo', '')}".lower()
                if aq.strip().lower() not in hay:
                    continue
            filtered.append((r, rm))

        if not filtered:
            st.info("該当する保存済み案件がありません。「セット」タブで案件を保存するとここへ蓄積されます。")
            return

        for r, rm in filtered:
            sb, stx, sbd = STATUS_BADGE_META.get(rm["status"], ("#f1f5f9", "#334155", "#cbd5e1"))
            ct_lbl = "入札・仕様指定" if rm["case_type"] == "tender" else "通常法人"
            with st.container(border=True):
                c1, c2, c3, c4 = st.columns([2.6, 0.85, 0.85, 0.65], vertical_alignment="center")
                with c1:
                    st.markdown(
                        f'<span style="background:{sb};color:{stx};border:1px solid {sbd};padding:2px 7px;border-radius:999px;font-size:11px;font-weight:700;">{rm["status"]}</span> '
                        f'<span style="background:#f1f5f9;color:#334155;padding:2px 7px;border-radius:999px;font-size:11px;">{ct_lbl}</span> '
                        f'**{_html.escape(r["name"])}**（{_html.escape(r.get("company_name", ""))}）<br>'
                        f'<span style="font-size:11.5px;color:#64748b;">更新:{r.get("updated_at", "")} ／ rev.{r.get("rev", 1)} ／ {len(r.get("sets", []))}案 ／ {r.get("order_qty", 100):,}セット</span>',
                        unsafe_allow_html=True,
                    )
                with c2:
                    if st.button("開いて編集", type="primary", use_container_width=True, key=f"arch_open_{r['id']}"):
                        _open_proposal(r, as_clone=False)
                        st.rerun()
                with c3:
                    if st.button("流用して新規", use_container_width=True, key=f"arch_clone_{r['id']}"):
                        _open_proposal(r, as_clone=True)
                        st.rerun()
                with c4:
                    if st.button("削除", use_container_width=True, key=f"arch_del_{r['id']}"):
                        st.session_state["oem_proposals"] = [x for x in props if x["id"] != r["id"]]
                        save_json_safe(proposals_json_path, st.session_state["oem_proposals"])
                        st.rerun()

    # ==========================================================
    # 8. ワークスペースD：仕様・試験DB（target_skus複数紐づけ＆6大ガード）
    # ==========================================================
    @st.fragment
    def render_spec_db_workspace():
        ev_list = [normalize_evidence_rec(e) for e in st.session_state["oem_spec_evidence"]]
        st.markdown("##### 仕様・試験データDB（複数品番共用 `target_skus`・社外OK/要再確認ガード対応）")

        sh1, sh2 = st.columns([2.2, 1.0], vertical_alignment="center")
        with sh1:
            sc_filt = st.segmented_control(
                "カテゴリ", ["all", "toilet", "odor_bag", "air_mat", "other"],
                default="all",
                format_func=lambda k: "すべて" if k == "all" else SPEC_CAT_LABEL[k],
                label_visibility="collapsed",
                key="spec_cat_seg",
            ) or "all"
        with sh2:
            with st.popover("30秒で登録・更新", icon=":material/add_circle:", use_container_width=True):
                all_skus_ev = [it["sku"] for it in catalog_all]
                sel_skus = st.multiselect(
                    "対象品番（複数選択OK・10回/30回/50回共通など）",
                    all_skus_ev,
                    format_func=lambda sk: f"{sk}｜{catalog_map[sk]['name'][:20]}",
                    key="ev_reg_skus",
                )
                reg_cat = st.selectbox("仕様カテゴリ", list(SPEC_CAT_LABEL.keys()), format_func=lambda k: SPEC_CAT_LABEL[k], key="ev_reg_cat")
                f_opts = SPEC_CAT_FIELDS.get(reg_cat, SPEC_CAT_FIELDS["other"])
                reg_fk = st.selectbox("試験項目", [fk for fk, _ in f_opts], format_func=lambda fk: dict(f_opts).get(fk, fk), key="ev_reg_fk")
                reg_jdg = st.radio("判定", ["◎", "△", "✕", "？"], horizontal=True, key="ev_reg_jdg")
                reg_val = st.text_input("根拠・数値メモ", placeholder="例：JIS Z 2801 抗菌活性値2.0以上", key="ev_reg_val")
                rc1, rc2 = st.columns(2)
                with rc1:
                    reg_dt = st.text_input("試験年月(YYYY-MM)", value=datetime.now().strftime("%Y-%m"), key="ev_reg_dt")
                with rc2:
                    reg_alt = st.text_input("代替品番メモ（✕/△時）", placeholder="例：ABO-3050へ切替", key="ev_reg_alt")
                reg_url = st.text_input("原本PDF/Drive URL（任意）", key="ev_reg_url")
                reg_up = st.file_uploader("原本ファイル添付（PDF/Excel/画像・最大10MB）", type=list(ALLOWED_EVIDENCE_EXTS), key="ev_reg_file")
                rc3, rc4 = st.columns(2)
                with rc3:
                    reg_ext = st.checkbox("社外提出OK（工場名なし）", value=True, key="ev_reg_ext")
                with rc4:
                    reg_rechk = st.checkbox("要再確認（仕様変更ブレーキ）", value=False, key="ev_reg_rechk")
                if st.button("仕様・試験DBへ保存", type="primary", use_container_width=True, key="ev_reg_save_btn"):
                    if not sel_skus:
                        st.warning("対象品番を1つ以上選択してください。")
                    else:
                        p_sku = sel_skus[0]
                        p_nm = catalog_map[p_sku]["name"] if len(sel_skus) == 1 else f"{catalog_map[p_sku]['name'][:18]} ほか{len(sel_skus)}品番"
                        flbl = dict(f_opts).get(reg_fk, reg_fk)
                        fn_s, drv_id = "", ""
                        if reg_up is not None:
                            try:
                                fn_s, drv_id = _save_uploaded_evidence_file(evidence_files_dir, p_sku, flbl, reg_up)
                            except ValueError as ve:
                                st.error(str(ve))
                                st.stop()
                        new_rec = normalize_evidence_rec({
                            "id": f"EV-{datetime.now().strftime('%Y%m%d%H%M%S')}",
                            "sku": p_sku,
                            "target_skus": list(sel_skus),
                            "target_part_ids": [],
                            "product_name": p_nm,
                            "spec_cat": reg_cat,
                            "field_key": reg_fk,
                            "field_label": flbl,
                            "judge": reg_jdg,
                            "value": reg_val.strip(),
                            "test_date": reg_dt.strip(),
                            "external_share_ok": bool(reg_ext),
                            "needs_recheck": bool(reg_rechk),
                            "alt_sku": reg_alt.strip(),
                            "pdf_url": reg_url.strip(),
                            "file_name": fn_s,
                            "drive_file_id": drv_id,
                            "updated_at": datetime.now().strftime("%Y/%m/%d"),
                            "updated_by": "社内更新",
                        })
                        ev_list.insert(0, new_rec)
                        _save_spec_evidence_list(ev_list)
                        st.session_state["oem_toast_msg"] = f"仕様・試験データ（{len(sel_skus)}品番紐づけ）を登録しました"
                        st.rerun(scope="fragment")

        # 本番引き算④：一覧編集テーブルは厳選8列に絞りスッキリ表示
        show_ev = [e for e in ev_list if sc_filt == "all" or e["spec_cat"] == sc_filt]
        if not show_ev:
            st.info("登録済みの試験データがありません。右上の「30秒で登録・更新」から追加してください。")
            return

        tbl_rows = []
        for e in show_ev:
            stale_mark = " ⚠️3年超" if is_evidence_stale(e["test_date"]) else ""
            tbl_rows.append({
                "id": e["id"],
                "対象品番": ", ".join(e["target_skus"]),
                "商品名": e["product_name"][:22],
                "区分": SPEC_CAT_LABEL.get(e["spec_cat"], e["spec_cat"]),
                "試験項目": e["field_label"],
                "判定": e["judge"],
                "根拠・数値": e["value"],
                "試験年月": f"{e['test_date']}{stale_mark}",
                "社外OK": bool(e["external_share_ok"]),
                "要再確認": bool(e["needs_recheck"]),
            })
        ed_ev = st.data_editor(
            pd.DataFrame(tbl_rows),
            disabled=["id", "対象品番", "商品名", "区分", "試験項目", "試験年月"],
            column_config={
                "id": None,
                "判定": st.column_config.SelectboxColumn("判定", options=["◎", "△", "✕", "？"]),
                "社外OK": st.column_config.CheckboxColumn("社外OK"),
                "要再確認": st.column_config.CheckboxColumn("要再確認"),
            },
            hide_index=True,
            use_container_width=True,
            key=f"spec_ev_ed_{st.session_state['oem_spec_ver']}_{sc_filt}",
        )
        if st.button("テーブルの変更を保存", type="primary", key="spec_ev_save_tbl"):
            ed_map = {str(r["id"]): r for _, r in ed_ev.iterrows()}
            for e in ev_list:
                if e["id"] in ed_map:
                    rr = ed_map[e["id"]]
                    e["judge"] = str(rr["判定"])
                    e["value"] = str(rr["根拠・数値"] or "")
                    e["external_share_ok"] = bool(rr["社外OK"])
                    e["needs_recheck"] = bool(rr["要再確認"])
                    e["updated_at"] = datetime.now().strftime("%Y/%m/%d")
            _save_spec_evidence_list(ev_list)
            st.session_state["oem_toast_msg"] = "仕様・試験DBを更新しました"
            st.rerun(scope="fragment")

    # ==========================================================
    # 9. メイン描画ディスパッチ
    # ==========================================================
    ws_now = st.session_state["oem_workspace_tab"]
    if ws_now == "set":
        render_set_cockpit_fragment()
    elif ws_now == "parts":
        render_bom_cockpit_fragment()
    elif ws_now == "archive" and is_internal:
        render_archive_workspace()
    elif ws_now == "spec_db" and is_internal:
        render_spec_db_workspace()
    else:
        render_set_cockpit_fragment()


if __name__ == "__main__":
    main()
