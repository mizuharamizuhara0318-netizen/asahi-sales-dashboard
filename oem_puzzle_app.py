# -*- coding: utf-8 -*-
"""
社内OEM・防災セット組み＆部材組み合わせパズル（スタンドアロン版）
- 本番売上ダッシュボード（app.py）とは完全独立（メモリ・キャッシュを共有しない）。
- 会社PC上の既存マスター（order_r（マスター）.xlsx・ロジザード在庫CSV・在庫確保.xlsx・
  b2b_orders_cache.json）を読み取り専用で自動読込し、無い環境では自動でダミーデータへ切替。
- 2大モードを搭載：
  1) 🎒 防災セット組みパズル（自社商品・実在庫・得意先別単価でのセット構成＆採算）
  2) 🧪 部材組み合わせ（防災トイレ等の凝固剤A/B × 袋A/B × 箱 × 工賃のBOM試算＆A/B/C比較）
     → 部材で組んだオリジナル商品を1クリックで「防災セット組みパズル」へ投入可能。
- フェイルセーフ厳守：初期表示は必ず「🕶️ お客様ご提案モード」（原価・粗利・仕入単価は完全非表示）。

起動方法（会社PCローカル）:
  python -m streamlit run oem_puzzle_app.py --server.port 8503
"""
from datetime import datetime
import html as _html
import inspect
import io
import os

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

from core.oem_data_loader import (
    CAT_META,
    CATEGORIES,
    DISASTER_CATEGORIES,
    PACKAGING_PRESETS,
    USAGE_TAGS_ALL,
    apply_set_comparison_qty_edits,
    build_dummy_oem_dataset,
    build_real_oem_dataset,
    calc_set_metrics,
    check_cloud_real_data_policy,
    extract_drive_creds_from_mapping,
    extract_oem_password_from_mapping,
    find_local_master_files,
    get_company_unit_price,
    get_oem_local_data_dir,
    load_json_safe,
    make_duplicated_set_plan,
    parse_oem_set_natural_text,
    save_json_safe,
    sync_oem_files_from_gdrive,
    verify_oem_password,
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
# 1. バージョン安全 selectbox（filter_mode="contains" 対応）＆ 共通ヘルパー
# ==========================================================
_SELECTBOX_SUPPORTS_FILTER_MODE = "filter_mode" in inspect.signature(st.selectbox).parameters


def _safe_selectbox(label, options, **kwargs):
    if _SELECTBOX_SUPPORTS_FILTER_MODE and "filter_mode" not in kwargs:
        kwargs["filter_mode"] = "contains"
    return st.selectbox(label, options, **kwargs)


def _render_cloud_password_gate(expected_pw: str):
    """クラウド実データモードの必須ログイン画面（認証成功前はDrive同期も実データ読込も一切走らせない）"""
    if st.session_state.get("_oem_pw_ok"):
        return True
    _, mid, _ = st.columns([1, 1.4, 1])
    with mid:
        st.markdown(
            '<div style="background:linear-gradient(90deg,#0f766e,#1e3a8a); color:#fff; '
            'padding:14px 18px; border-radius:12px; margin:20px 0 14px 0;">'
            '<div style="font-size:18px; font-weight:900;">🔒 社内専用 OEM防災パズル</div>'
            '<div style="font-size:12px; opacity:0.9; margin-top:3px;">'
            '自社商品・得意先単価・実在庫を安全に利用するため、社内パスワードを入力してください。'
            '</div></div>',
            unsafe_allow_html=True,
        )
        with st.form("_oem_login_form", clear_on_submit=False):
            inp = st.text_input("社内パスワード", type="password", key="_oem_pw_input")
            submitted = st.form_submit_button("🔓 ログインして自社商品データで開く", type="primary", use_container_width=True)
            if submitted:
                if verify_oem_password(inp, expected_pw):
                    st.session_state["_oem_pw_ok"] = True
                    st.session_state["oem_force_dummy"] = False
                    st.rerun()
                else:
                    st.error("パスワードが一致しません。Secrets の `OEM_APP_PASSWORD` を確認してください。")
        st.markdown("")
        if st.button("🧪 パスワードなしでダミー試作だけ確認する", use_container_width=True, key="_oem_guest_dummy_btn"):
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
            "🔒 安全ガード：Secrets に OEM_APP_PASSWORD が未設定のため、実データ読込をブロックしダミー起動しました"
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


def build_client_proposal_excel_bytes(set_obj, metrics, company_obj):
    """社外提出用 1枚企画提案書Excel（原価・粗利・個別単価を完全カット）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OEMセット企画提案書"

    f_title = Font(name="Yu Gothic", size=16, bold=True, color="FFFFFF")
    f_sec = Font(name="Yu Gothic", size=11, bold=True, color="0F172A")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=14, bold=True, color="15803D")

    fill_navy = PatternFill("solid", fgColor="1E3A8A")
    fill_sub = PatternFill("solid", fgColor="EFF6FF")
    fill_hdr = PatternFill("solid", fgColor="E2E8F0")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:F1")
    comp_prefix = f"{company_obj['name']} 様向け " if company_obj["id"] != "STD" else ""
    ws["A1"] = f"{comp_prefix}オリジナル防災セット ご企画提案書（{set_obj['name']}）"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_navy
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ship_lbl = "送料込" if set_obj.get("shipping_included", True) else "送料別"
    ws["A3"] = "ご提供下代（セット一式・税別）"
    ws["A3"].font = f_sec
    ws["A3"].fill = fill_sub
    ws.merge_cells("A3:B3")
    ws["C3"] = f"¥{metrics['price']:,} （{ship_lbl}）"
    ws["C3"].font = f_price
    ws.merge_cells("C3:D3")
    ws["E3"] = "作成日"
    ws["E3"].font = f_hdr
    ws["F3"] = datetime.now().strftime("%Y/%m/%d")
    ws["F3"].font = f_body

    ws["A4"] = "包材・パッケージ"
    ws["A4"].font = f_hdr
    ws["B4"] = set_obj.get("pack_name", "")
    ws["B4"].font = f_body
    ws["C4"] = "セット構成"
    ws["C4"].font = f_hdr
    ws["D4"] = f"全 {metrics['item_kinds']}種 / {metrics['total_pcs']}点（包材別）"
    ws["D4"].font = f_body
    ws["E4"] = "保存目安"
    ws["E4"].font = f_hdr
    ws["F4"] = metrics["min_shelf_short"]
    ws["F4"].font = f_body

    ws["A5"] = "ご想定数量・合計"
    ws["A5"].font = f_hdr
    ws["B5"] = f"{metrics['order_qty']:,} セット（合計 ¥{metrics['order_sales_total']:,}・税別）"
    ws["B5"].font = f_body
    ws.merge_cells("B5:D5")
    ws["E5"] = "おすすめ用途"
    ws["E5"].font = f_hdr
    ws["F5"] = " ／ ".join(set_obj.get("tags", [])) or "汎用防災セット"
    ws["F5"].font = f_body

    headers = ["No.", "カテゴリ", "商品名", "数量", "特徴・ポイント", "保存目安"]
    r_hdr = 7
    for c_i, h in enumerate(headers, 1):
        cell = ws.cell(row=r_hdr, column=c_i, value=h)
        cell.font = f_hdr
        cell.fill = fill_hdr
        cell.border = bd
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for idx, it in enumerate(metrics["items_detail"], 1):
        rr = r_hdr + idx
        # 社外提出書では社内アラート文言を除いた安全な備考を出力
        clean_note = str(it.get("note", "")).replace("⚠️ 原価未登録", "").replace("⚠️ 単価未確定", "").strip(" /")
        vals = [idx, it["cat_label"], it["name"], it["qty"], clean_note, it["shelf_txt"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c_i, value=v)
            cell.font = f_body
            cell.border = bd
            cell.alignment = Alignment(
                horizontal="center" if c_i in (1, 2, 4, 6) else "left",
                vertical="center",
            )

    for col_l, w in [("A", 6), ("B", 16), ("C", 34), ("D", 8), ("E", 34), ("F", 14)]:
        ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_balance_icons_html(covered_cats):
    pills = []
    for k, lbl, bg, tx, bd in DISASTER_CATEGORIES:
        if k in covered_cats:
            pills.append(
                f'<span style="background:{bg}; color:{tx}; border:1px solid {bd}; '
                f'padding:3px 9px; border-radius:999px; font-size:12px; font-weight:800; white-space:nowrap;">'
                f'{_html.escape(lbl)} ✓</span>'
            )
        else:
            pills.append(
                f'<span style="background:#f1f5f9; color:#94a3b8; border:1px dashed #cbd5e1; '
                f'padding:3px 9px; border-radius:999px; font-size:12px; font-weight:600; white-space:nowrap;">'
                f'{_html.escape(lbl)} 未収録</span>'
            )
    return '<div style="display:flex; flex-wrap:wrap; gap:6px; margin:6px 0;">' + "".join(pills) + "</div>"


# ==========================================================
# 2. メインアプリ描画エントリポイント（★起動時は必ずお客様画面）
# ==========================================================
def main():
    st.set_page_config(
        page_title="🧩 OEM防災セット＆部材パズル",
        page_icon="🧩",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    _run_oem_app()


def _run_oem_app():
    st.session_state.setdefault("oem_force_dummy", False)
    st.session_state.setdefault("oem_reload_nonce", 0)
    st.session_state.setdefault("oem_internal_mode", False)  # フェイルセーフ：初期OFF
    st.session_state.setdefault("oem_workspace_tab", "set")  # "set" | "parts"
    st.session_state.setdefault("oem_custom_catalog", [])
    st.session_state.setdefault("oem_target_mgn", 30)
    st.session_state.setdefault("oem_order_qty", 100)

    # ローカル環境・クラウドDrive設定・必須パスワードの安全ポリシー判定（実データ読込より先に評価！）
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
        with st.spinner("☁️ Googleドライブから自社商品マスター・在庫を読み取り専用で取得中..."):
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

    local_data_dir = get_oem_local_data_dir()
    sets_json_path = os.path.join(local_data_dir, f"oem_preset_sets_{data_source}.json")
    parts_json_path = os.path.join(local_data_dir, "oem_parts_master.json")
    bom_plans_json_path = os.path.join(local_data_dir, "oem_bom_plans.json")

    # データソース切替時（real ↔ dummy）はセット一覧と選択会社を安全に再初期化
    if st.session_state.get("_oem_loaded_source") != data_source:
        saved_sets = load_json_safe(sets_json_path, None)
        if isinstance(saved_sets, list) and saved_sets:
            st.session_state["oem_sets"] = saved_sets
        else:
            st.session_state["oem_sets"] = [
                {**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]}
                for s in dataset["default_sets"]
            ]
        st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
        st.session_state["oem_company_id"] = (
            dataset["companies"][1]["id"]
            if (data_source == "dummy" and len(dataset["companies"]) > 1)
            else dataset["companies"][0]["id"]
        )
        st.session_state["_oem_loaded_source"] = data_source

    # 部材マスター＆BOMプラン初期化（ダミー部材＋ローカル編集保持）
    if "oem_parts_master" not in st.session_state:
        saved_parts = load_json_safe(parts_json_path, None)
        st.session_state["oem_parts_master"] = (
            saved_parts if (isinstance(saved_parts, list) and saved_parts)
            else [dict(p) for p in DEFAULT_DUMMY_PARTS]
        )
    if "oem_bom_plans" not in st.session_state:
        saved_plans = load_json_safe(bom_plans_json_path, None)
        st.session_state["oem_bom_plans"] = (
            saved_plans if (isinstance(saved_plans, list) and saved_plans)
            else [{**p, "lines": [dict(x) for x in p["lines"]]} for p in DEFAULT_BOM_PLANS]
        )
    if "oem_bom_active_id" not in st.session_state:
        st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]

    companies_list = dataset["companies"]
    company_map = {c["id"]: c for c in companies_list}
    rank_price_map = dataset["rank_price_map"]
    diag_info = dataset["diagnostics"]

    if st.session_state.get("oem_company_id") not in company_map:
        st.session_state["oem_company_id"] = companies_list[0]["id"]


    def get_all_catalog():
        return dataset["catalog"] + st.session_state.get("oem_custom_catalog", [])


    def get_catalog_map():
        return {item["sku"]: item for item in get_all_catalog()}


    def _get_active_set():
        for s in st.session_state["oem_sets"]:
            if s["id"] == st.session_state["oem_active_id"]:
                s.setdefault("price_mode", "company_stack")
                s.setdefault("price_adjust", 0)
                s.setdefault("overhead_markup", False)
                s.setdefault("shipping_included", True)
                return s
        st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
        return st.session_state["oem_sets"][0]


    def _get_active_bom_plan():
        for p in st.session_state["oem_bom_plans"]:
            if p["id"] == st.session_state["oem_bom_active_id"]:
                p.setdefault("price_mode", "margin_auto")
                p.setdefault("target_margin", 35)
                p.setdefault("lot_qty", 500)
                return p
        st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]
        return st.session_state["oem_bom_plans"][0]


    def _add_sku_to_set(set_obj, sku, add_qty=1):
        add_qty = max(1, int(add_qty))
        for x in set_obj["items"]:
            if x["sku"] == sku:
                x["qty"] += add_qty
                return
        set_obj["items"].append({"sku": sku, "qty": add_qty})


    def _apply_packaging_preset(set_id, pack_name, pack_cost):
        for s in st.session_state["oem_sets"]:
            if s["id"] == set_id:
                s["pack_name"] = pack_name
                s["pack_cost"] = int(pack_cost)
                break
        st.session_state[f"ed_pack_{set_id}"] = int(pack_cost)


    def _apply_company_stack_to_budget(set_id, stacked_price):
        for s in st.session_state["oem_sets"]:
            if s["id"] == set_id:
                s["price"] = int(stacked_price)
                break
        st.session_state[f"ed_price_{set_id}"] = int(stacked_price)


    def _apply_bom_use_count(plan_id, new_uses):
        for p in st.session_state["oem_bom_plans"]:
            if p["id"] == plan_id:
                p["use_count"] = int(new_uses)
                break
        st.session_state[f"bom_uses_{plan_id}"] = int(new_uses)


    def _register_bom_to_set_catalog(plan_obj, metrics, also_add_to_active_set=False):
        """部材自作商品をセット組みパズルのカタログへ登録（既存同SKUは最新値で更新）"""
        item_dict = bom_plan_to_catalog_item(plan_obj, metrics)
        custom_list = st.session_state["oem_custom_catalog"]
        updated = False
        for idx, existing in enumerate(custom_list):
            if existing["sku"] == item_dict["sku"]:
                custom_list[idx] = item_dict
                updated = True
                break
        if not updated:
            custom_list.append(item_dict)
        if also_add_to_active_set:
            _add_sku_to_set(_get_active_set(), item_dict["sku"], 1)
        return item_dict


    # ==========================================================
    # 3. 共通CSS・ヘッダー帯・データソース/モード切替バー
    # ==========================================================
    is_internal = bool(st.session_state["oem_internal_mode"])
    catalog_all = get_all_catalog()
    catalog_map = get_catalog_map()
    active_company = company_map[st.session_state["oem_company_id"]]

    st.markdown(
        """
        <style>
            .block-container { padding-top: 0.85rem !important; }
            input, select, textarea { font-size: 16px !important; }
            [data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker):not(:has([data-testid="stHorizontalBlock"])) {
                flex-direction: row !important;
                flex-wrap: nowrap !important;
                align-items: center !important;
                gap: 6px !important;
            }
            [data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker):not(:has([data-testid="stHorizontalBlock"])) > [data-testid="stColumn"] {
                min-width: 0 !important;
                flex: 1 1 0% !important;
            }
            .mob-keep-row-marker { display: none; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # サイドバーにデータソース管理（実データ読取専用 ↔ ダミー切替・読込診断・再読込・ログアウト）を配置
    with st.sidebar:
        st.markdown("### ⚙️ OEMパズル データ設定")
        if data_source == "real":
            origin_lbl = (
                "☁️ **Googleドライブ接続中（読取専用・認証済）**"
                if diag_info.get("source_origin") == "gdrive"
                else "💻 **会社PCローカル接続中（読取専用）**"
            )
            st.success(
                f"{origin_lbl}\n\n"
                f"- 登録商品：`{diag_info['sku_total']:,}` 品（防災主力 `{diag_info['core_oem_count']:,}` 品）\n"
                f"- 得意先：`{diag_info['company_count']:,}` 社\n"
                f"- 実在庫連動：{'有効' if diag_info['stock_loaded'] else '未検出（在庫表示なし）'}\n"
                f"- 読込時刻：{diag_info['loaded_at']}"
            )
            if diag_info.get("stock_sources"):
                st.caption("在庫ソース：" + " / ".join(diag_info["stock_sources"]))
            if diag_info.get("gdrive_downloaded"):
                st.caption("Drive新規取得：" + ", ".join(diag_info["gdrive_downloaded"]))
            if diag_info.get("gdrive_reused"):
                st.caption("Driveキャッシュ再利用：" + ", ".join(diag_info["gdrive_reused"]))
        elif diag_info.get("blocked_no_password"):
            st.warning(
                "🔒 **実データ読込を安全ブロック中**\n\n"
                "Googleドライブ設定は検出されましたが、Secrets に `OEM_APP_PASSWORD` が未設定のため、"
                "情報保護のためダミーデータで起動しています。\n\n"
                "Secrets に `OEM_APP_PASSWORD = \"社内パスワード\"` を追加して Reboot app してください。"
            )
        else:
            st.info(
                f"🧪 **ダミーデータで動作中**\n\n"
                f"理由：{diag_info.get('reason', '')}\n\n"
                f"クラウドで自社商品を使うには、Secrets にメインアプリと同じ Google Drive 設定と `OEM_APP_PASSWORD` を設定してください。"
            )

        use_dummy_chk = st.toggle(
            "🧪 強制的にダミー商品データで表示",
            value=bool(st.session_state["oem_force_dummy"]),
            key="oem_force_dummy_toggle",
            help="社外デモ等で自社実商品を出したくない時にONにしてください。",
        )
        if use_dummy_chk != bool(st.session_state["oem_force_dummy"]):
            st.session_state["oem_force_dummy"] = use_dummy_chk
            st.rerun()

        if st.button("🔄 マスター・在庫を再読込", use_container_width=True, key="oem_reload_btn"):
            st.session_state["oem_reload_nonce"] += 1
            st.rerun()

        if st.session_state.get("_oem_pw_ok"):
            if st.button("🔒 ログアウト（認証解除）", use_container_width=True, key="oem_logout_btn"):
                st.session_state["_oem_pw_ok"] = False
                st.session_state["oem_internal_mode"] = False
                st.rerun()

        st.markdown("---")
        st.caption(
            "📌 **安全設計**\n"
            "- Googleドライブは**読み取り専用（`drive.readonly`）**で最小5ファイルのみ取得します。\n"
            "- 既存の `order_r`・ロジザードCSV・在庫確保ファイルは一切上書きしません。"
        )

    if is_internal:
        hdr_bg = "linear-gradient(90deg, #7c2d12, #c2410c)"
        hdr_txt = "🔒 社内・裏採算＆パズル編集（原価・単価・粗利表示中）"
    else:
        hdr_bg = "linear-gradient(90deg, #065f46, #0f766e)"
        hdr_txt = "🕶️ お客様ご提案モード（原価・粗利・仕入単価は完全非表示）"

    src_pill = (
        f"🟢 自社商品 {diag_info['sku_total']:,}品"
        if (data_source == "real" and is_internal)
        else ("🧪 ダミー商品" if (data_source == "dummy" and is_internal) else "")
    )
    src_pill_html = (
        f'<span style="font-size:11.5px; background:rgba(255,255,255,0.22); padding:3px 9px; border-radius:999px;">{src_pill}</span>'
        if src_pill else ""
    )

    st.markdown(
        f'<div style="background:{hdr_bg}; color:#ffffff; padding:10px 14px; border-radius:10px; '
        f'font-size:15px; font-weight:800; margin-bottom:10px; display:flex; flex-wrap:wrap; '
        f'justify-content:space-between; align-items:center; gap:6px;">'
        f'<span>🧩 OEM防災セット ＆ 部材組み合わせパズル</span>'
        f'<span style="display:flex; flex-wrap:wrap; gap:6px; align-items:center;">'
        f'{src_pill_html}'
        f'<span style="font-size:12px; background:rgba(255,255,255,0.18); padding:3px 10px; border-radius:999px;">{hdr_txt}</span>'
        f'</span>'
        f'</div>',
        unsafe_allow_html=True,
    )

    # 上部ナビ行：大モード切替（セット組み vs 部材組み合わせ）＋ 裏採算トグル ＋ スマホ幅プレビュー
    nav_c1, nav_c2, nav_c3 = st.columns([2.3, 1.15, 0.85])
    with nav_c1:
        ws_choice = st.radio(
            "作業モード",
            ["set", "parts"],
            index=0 if st.session_state["oem_workspace_tab"] == "set" else 1,
            format_func=lambda v: (
                "🎒 防災セット組みパズル（商品組み合わせ）"
                if v == "set"
                else "🧪 部材組み合わせ（防災トイレ等 BOM試算）"
            ),
            horizontal=True,
            label_visibility="collapsed",
            key="oem_ws_radio",
        )
        if ws_choice != st.session_state["oem_workspace_tab"]:
            st.session_state["oem_workspace_tab"] = ws_choice
            st.rerun()
    with nav_c2:
        new_internal = st.toggle(
            "🔒 裏採算＆パズル編集",
            value=is_internal,
            key="oem_internal_toggle",
            help="商談中にお客様へ画面を見せる時はOFF（緑帯）のままお使いください。",
        )
        if new_internal != is_internal:
            st.session_state["oem_internal_mode"] = new_internal
            st.rerun()
    with nav_c3:
        mob_preview = st.toggle("📱 スマホ幅", value=False, key="oem_mob_preview")

    wrap = st.columns([1, 1.35, 1])[1] if mob_preview else st.container()


    # ==========================================================
    # 4. ワークスペースA：🎒 防災セット組みパズル（商品組み合わせ）
    # ==========================================================
    def render_set_puzzle_workspace():
        top_c1, top_c2 = st.columns([2.2, 1.2])
        with top_c1:
            comp_ids = [c["id"] for c in companies_list]
            cur_c_idx = comp_ids.index(st.session_state["oem_company_id"]) if st.session_state["oem_company_id"] in comp_ids else 0
            comp_lbl = "🏢 見積する会社（得意先別特値・ランク単価を自動反映）" if is_internal else "🏢 ご提案先"
            sel_comp_id = _safe_selectbox(
                comp_lbl,
                comp_ids,
                index=cur_c_idx,
                format_func=lambda cid: (
                    f"{company_map[cid]['name']}【{company_map[cid]['rank']}】"
                    if is_internal else company_map[cid]["client_label"]
                ),
                key="oem_company_sel",
            )
            st.session_state["oem_company_id"] = sel_comp_id
        with top_c2:
            sel_tag = st.selectbox(
                "🏷️ 用途タグ",
                ["（すべて表示）"] + USAGE_TAGS_ALL,
                key="oem_tag_filter",
            )

        cur_company = company_map[st.session_state["oem_company_id"]]
        target_margin_cur = int(st.session_state.get("oem_target_mgn", 30))
        order_qty_cur = int(st.session_state.get("oem_order_qty", 100))

        filtered_sets = [
            s for s in st.session_state["oem_sets"]
            if sel_tag == "（すべて表示）" or sel_tag in s.get("tags", [])
        ]
        if not filtered_sets:
            filtered_sets = st.session_state["oem_sets"]

        btn_cols = st.columns(min(len(filtered_sets), 4))
        for idx_s, s_obj in enumerate(filtered_sets):
            with btn_cols[idx_s % len(btn_cols)]:
                is_cur = (s_obj["id"] == st.session_state["oem_active_id"])
                pm_btn = calc_set_metrics(
                    s_obj, cur_company, catalog_map,
                    target_margin=target_margin_cur, order_qty=order_qty_cur,
                    rank_price_map=rank_price_map,
                )
                if st.button(
                    f"{'▶ ' if is_cur else '📦 '}¥{pm_btn['price']:,}｜{s_obj['name'].replace('防災 ', '')[:13]}",
                    key=f"sel_set_btn_{s_obj['id']}",
                    type="primary" if is_cur else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["oem_active_id"] = s_obj["id"]
                    st.rerun()

        active_set = _get_active_set()
        m = calc_set_metrics(
            active_set, cur_company, catalog_map,
            target_margin=target_margin_cur, order_qty=order_qty_cur,
            rank_price_map=rank_price_map,
        )

        # ---------- 4A. お客様ご提案モード ----------
        if not is_internal:
            t_single, t_comp = st.tabs(["🎁 ご提案セット詳細", "⚖️ A案・B案・C案 見比べ"])
            with t_single:
                ship_badge = "送料込" if active_set.get("shipping_included", True) else "送料別"
                comp_line = (
                    f'<div style="font-size:12px; font-weight:800; color:#0f766e; margin-bottom:2px;">🏢 {_html.escape(cur_company["name"])} 様 ご提案</div>'
                    if cur_company["id"] != "STD" else ""
                )
                tags_html = "".join(
                    f'<span style="background:#eff6ff; color:#1d4ed8; border:1px solid #bfdbfe; '
                    f'padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; margin-right:4px;">#{_html.escape(t)}</span>'
                    for t in active_set.get("tags", [])
                )
                qty_subline = (
                    f'<div style="font-size:11.5px; color:#065f46; font-weight:700; margin-top:2px;">'
                    f'{m["order_qty"]:,}セット時 合計 ¥{m["order_sales_total"]:,}（税別）</div>'
                    if m["order_qty"] > 1 else ""
                )
                hero = "".join([
                    '<div style="background:#ffffff; border:2px solid #0f766e; border-radius:12px; padding:14px 16px; margin-bottom:10px; box-shadow:0 2px 6px rgba(15,23,42,0.07);">',
                    '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">',
                    '<div>',
                    comp_line,
                    f'<div style="font-size:18px; font-weight:900; color:#0f172a;">🎁 {_html.escape(active_set["name"])}</div>',
                    f'<div style="margin-top:4px;">{tags_html}</div>',
                    '</div>',
                    '<div style="text-align:right; background:#ecfdf5; border:1px solid #6ee7b7; border-radius:10px; padding:7px 14px;">',
                    f'<div style="font-size:11px; color:#065f46; font-weight:700;">ご提供下代（セット一式・税別・{ship_badge}）</div>',
                    f'<div style="font-size:24px; font-weight:900; color:#047857;">¥{m["price"]:,}</div>',
                    qty_subline,
                    '</div>',
                    '</div>',
                    f'<div style="margin-top:8px; font-size:12.5px; color:#334155;">'
                    f'📦 <b>包材：</b>{_html.escape(active_set.get("pack_name", ""))} ｜ '
                    f'<b>構成：</b>全 <b>{m["item_kinds"]}種（{m["total_pcs"]}点）</b> ｜ '
                    f'<b>⏳ 保存目安：</b>{_html.escape(m["min_shelf_short"])}'
                    f'</div>',
                    f'<div style="margin-top:4px; font-size:12px; color:#64748b;">{_html.escape(active_set.get("memo", ""))}</div>',
                    '<div style="margin-top:8px; font-size:11.5px; font-weight:800; color:#334155;">防災バランス（5カテゴリ）</div>',
                    render_balance_icons_html(m["covered_cats"]),
                    '</div>',
                ])
                st.markdown(hero, unsafe_allow_html=True)

                if m["items_detail"]:
                    disp_rows = [
                        {
                            "No.": i,
                            "カテゴリ": it["cat_label"],
                            "商品名": it["name"],
                            "数量": it["qty"],
                            "特徴・ポイント": str(it.get("note", "")).replace("⚠️ 原価未登録", "").replace("⚠️ 単価未確定", "").strip(" /"),
                            "保存目安": it["shelf_txt"],
                        }
                        for i, it in enumerate(m["items_detail"], 1)
                    ]
                    st.dataframe(pd.DataFrame(disp_rows), use_container_width=True, hide_index=True)
                else:
                    st.info("構成品がまだ登録されていません。右上の「🔒 裏採算＆パズル編集」をONにして商品を追加してください。")

                st.download_button(
                    "📥 企画提案書Excelを保存",
                    data=build_client_proposal_excel_bytes(active_set, m, cur_company),
                    file_name=f"OEM提案書_{active_set['name']}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )

            with t_comp:
                st.caption("保存済みセットを2〜3案並べて、価格と中身の差分を一目で比較できます。")
                all_names = {
                    s["id"]: f"¥{calc_set_metrics(s, cur_company, catalog_map, target_margin=target_margin_cur, order_qty=order_qty_cur, rank_price_map=rank_price_map)['price']:,}｜{s['name']}"
                    for s in st.session_state["oem_sets"]
                }
                def_ids = [s["id"] for s in st.session_state["oem_sets"][:3]]
                pick_ids = st.multiselect(
                    "比較するセットを選択（2〜3案推奨）",
                    list(all_names.keys()),
                    default=def_ids,
                    format_func=lambda sid: all_names[sid],
                    key="oem_compare_ids",
                )
                picked = [s for s in st.session_state["oem_sets"] if s["id"] in pick_ids]
                if len(picked) >= 2:
                    ccols = st.columns(len(picked))
                    p_metrics = []
                    col_labels = []
                    used_col_labels = set()
                    for idx_p, ps in enumerate(picked):
                        pm = calc_set_metrics(
                            ps, cur_company, catalog_map,
                            target_margin=target_margin_cur, order_qty=order_qty_cur,
                            rank_price_map=rank_price_map,
                        )
                        p_metrics.append((ps, pm))
                        base_col_lbl = f"{ps['name'].replace('防災 ', '')[:9]} (¥{pm['price']:,})"
                        col_lbl = base_col_lbl if base_col_lbl not in used_col_labels else f"{base_col_lbl} #{idx_p + 1}"
                        used_col_labels.add(col_lbl)
                        col_labels.append(col_lbl)
                    base_price_cmp = p_metrics[0][1]["price"] if p_metrics else 0
                    for idx_p, (ps, pm) in enumerate(p_metrics):
                        ps_ship = "送料込" if ps.get("shipping_included", True) else "送料別"
                        diff_p = pm["price"] - base_price_cmp
                        diff_badge = (
                            '<span style="font-size:11px; background:#eff6ff; color:#1d4ed8; padding:2px 7px; border-radius:999px; font-weight:700;">基準案</span>'
                            if idx_p == 0
                            else (
                                f'<span style="font-size:11px; background:{"#fef2f2" if diff_p > 0 else "#f0fdf4"}; '
                                f'color:{"#b91c1c" if diff_p > 0 else "#15803d"}; padding:2px 7px; border-radius:999px; font-weight:700;">'
                                f'基準比 {"+" if diff_p > 0 else ""}¥{diff_p:,}</span>'
                            )
                        )
                        with ccols[idx_p]:
                            st.markdown(
                                f'<div style="background:#ffffff; border:2px solid {"#2563eb" if idx_p == 1 else "#cbd5e1"}; '
                                f'border-radius:10px; padding:10px 12px; margin-bottom:8px;">'
                                f'<div style="display:flex; justify-content:space-between; align-items:center; gap:4px;">'
                                f'<span style="font-size:13px; font-weight:800; color:#0f172a;">{_html.escape(ps["name"])}</span>'
                                f'{diff_badge}</div>'
                                f'<div style="font-size:22px; font-weight:900; color:#047857; margin:4px 0;">¥{pm["price"]:,} <span style="font-size:11px; color:#065f46;">({ps_ship})</span></div>'
                                f'<div style="font-size:11.5px; color:#475569;">全{pm["item_kinds"]}種({pm["total_pcs"]}点) ／ {_html.escape(ps["pack_name"])}</div>'
                                f'<div style="font-size:11.5px; color:#475569;">⏳ {_html.escape(pm["min_shelf_short"])}</div>'
                                f'{render_balance_icons_html(pm["covered_cats"])}'
                                f'</div>',
                                unsafe_allow_html=True,
                            )
                    only_diff_pub = st.checkbox("🔍 案ごとの違いがある商品だけ表示", value=False, key="oem_pub_only_diff")
                    all_used_skus = []
                    for ps, _ in p_metrics:
                        for it in ps["items"]:
                            if it["sku"] not in all_used_skus:
                                all_used_skus.append(it["sku"])
                    diff_rows = []
                    for sk in all_used_skus:
                        cinfo = catalog_map.get(sk)
                        if not cinfo:
                            continue
                        ck = cinfo.get("cat", "other")
                        row_d = {"カテゴリ": CAT_META.get(ck, CAT_META["other"])[0], "商品名": cinfo["name"]}
                        qtys_per_plan = []
                        for (ps, _pm), clbl in zip(p_metrics, col_labels):
                            hit_q = sum(x["qty"] for x in ps["items"] if x["sku"] == sk)
                            qtys_per_plan.append(hit_q)
                            row_d[clbl] = f"◎ ({hit_q})" if hit_q > 0 else "—"
                        if only_diff_pub and len(set(qtys_per_plan)) <= 1:
                            continue
                        diff_rows.append(row_d)
                    st.markdown("###### 🔍 構成品の差分比較（どの案で何が追加されるか）")
                    if diff_rows:
                        st.dataframe(pd.DataFrame(diff_rows), use_container_width=True, hide_index=True)
                    else:
                        st.info("選択した案の構成品はすべて同じです。")
                else:
                    st.info("比較したいセットを2つ以上選んでください。")
            return

        # ---------- 4B. 社内・裏採算＆パズル組み替えモード ----------
        st.info(
            f"🏢 **選択中の見積先：{cur_company['name']}**（{cur_company['rank']}）｜ {cur_company['memo']}"
        )

        # 社内モードの2画面切替（ボタン制御なので見比べカードから1クリックで編集へジャンプ可能！）
        st.session_state.setdefault("oem_in_subview", "edit")
        st.session_state.setdefault("oem_cmp_ed_ver", 0)
        sv1, sv2 = st.columns(2)
        with sv1:
            if st.button(
                "🧩 セット編集 ＆ 💬 言葉入力",
                type="primary" if st.session_state["oem_in_subview"] == "edit" else "secondary",
                use_container_width=True,
                key="oem_subview_btn_edit",
            ):
                st.session_state["oem_in_subview"] = "edit"
                st.rerun()
        with sv2:
            if st.button(
                f"⚖️ A案・B案・C案 見比べ（現在 {len(st.session_state['oem_sets'])}案）",
                type="primary" if st.session_state["oem_in_subview"] == "compare" else "secondary",
                use_container_width=True,
                key="oem_subview_btn_cmp",
            ):
                st.session_state["oem_in_subview"] = "compare"
                st.rerun()

        if st.session_state["oem_in_subview"] == "compare":
            st.caption("A案・B案・C案を横並び比較できます。カード下の **「✏️ この案を編集」** でその案へ即移動、下の比較表では**個数を直接クリックしてリアルタイム編集（0で削除）**できます。")
            all_set_labels = {
                s["id"]: f"¥{calc_set_metrics(s, cur_company, catalog_map, target_margin=target_margin_cur, order_qty=order_qty_cur, rank_price_map=rank_price_map)['price']:,}｜{s['name']}"
                for s in st.session_state["oem_sets"]
            }
            def_in_ids = [s["id"] for s in st.session_state["oem_sets"][:4]]
            pick_in_ids = st.multiselect(
                "見比べる案を選択（2〜4案推奨）",
                list(all_set_labels.keys()),
                default=def_in_ids,
                format_func=lambda sid: all_set_labels[sid],
                key="oem_in_compare_ids",
            )
            picked_in = [s for s in st.session_state["oem_sets"] if s["id"] in pick_in_ids]
            if len(picked_in) < 2:
                st.info("見比べたい案を2つ以上選んでください（「🧩 セット編集」の **📋 今の案を複製して別案作成** でB案・C案をすぐ増やせます）。")
            else:
                in_metrics = [
                    (ps, calc_set_metrics(
                        ps, cur_company, catalog_map,
                        target_margin=target_margin_cur, order_qty=order_qty_cur,
                        rank_price_map=rank_price_map,
                    ))
                    for ps in picked_in
                ]
                base_m = in_metrics[0][1]
                ic_cols = st.columns(len(in_metrics))
                in_col_labels = []
                col_to_plan_id = {}
                used_in_lbl = set()
                summary_rows_in = []
                for idx_im, (ps, pm) in enumerate(in_metrics):
                    # 編集テーブルの列名は価格変動に左右されない安定ラベルにする
                    base_l = f"{ps['name'][:14]}"
                    c_lbl = base_l if base_l not in used_in_lbl else f"{base_l} #{idx_im + 1}"
                    used_in_lbl.add(c_lbl)
                    in_col_labels.append(c_lbl)
                    col_to_plan_id[c_lbl] = ps["id"]

                    dp = pm["price"] - base_m["price"]
                    dc = pm["total_cost"] - base_m["total_cost"]
                    dprof = pm["profit"] - base_m["profit"]
                    dmgn = round(pm["margin_pct"] - base_m["margin_pct"], 1)
                    ok_m = pm["margin_pct"] >= target_margin_cur
                    m_col = "#15803d" if ok_m else "#dc2626"
                    ship_s = "送料込" if ps.get("shipping_included", True) else "送料別"
                    inv_badge = (
                        f"🚨 不足{len(pm['shortages'])}品（最大{pm['max_buildable']:,}）"
                        if pm["shortages"]
                        else (f"✅ 即納OK（最大{pm['max_buildable']:,}）" if pm["has_stock_managed_items"] else "📝 別途手配")
                    )
                    diff_line = (
                        '<div style="font-size:11px; color:#1d4ed8; font-weight:700; margin-top:4px;">📌 比較の基準案</div>'
                        if idx_im == 0
                        else (
                            f'<div style="font-size:11px; color:#334155; background:#f8fafc; border-radius:6px; padding:4px 6px; margin-top:4px;">'
                            f'基準比：売価 <b>{"+" if dp > 0 else ""}¥{dp:,}</b> ／ 原価 <b>{"+" if dc > 0 else ""}¥{dc:,}</b><br>'
                            f'粗利 <b>{"+" if dprof > 0 else ""}¥{dprof:,}</b>（{"+" if dmgn > 0 else ""}{dmgn:.1f}pt）</div>'
                        )
                    )
                    with ic_cols[idx_im]:
                        st.markdown(
                            f'<div style="background:#ffffff; border:2px solid {"#ea580c" if ps["id"] == active_set["id"] else "#cbd5e1"}; '
                            f'border-radius:10px; padding:10px 12px; margin-bottom:6px;">'
                            f'<div style="font-size:13px; font-weight:900; color:#0f172a;">{_html.escape(ps["name"])}</div>'
                            f'<div style="font-size:21px; font-weight:900; color:#0c4a6e; margin:4px 0 2px 0;">¥{pm["price"]:,} <span style="font-size:11px;">({ship_s})</span></div>'
                            f'<div style="font-size:12px; color:#475569;">総原価 <b>¥{pm["total_cost"]:,}</b>（商品¥{pm["goods_cost"]:,}＋諸掛¥{pm["overhead_cost"]:,}）</div>'
                            f'<div style="font-size:13px; font-weight:900; color:{m_col}; margin-top:2px;">粗利 ¥{pm["profit"]:,}（{pm["margin_pct"]:.1f}%）</div>'
                            f'<div style="font-size:11px; color:#475569; margin-top:2px;">{pm["order_qty"]:,}セット粗利：<b>¥{pm["order_profit_total"]:,}</b></div>'
                            f'<div style="font-size:11px; color:#475569;">📦 {_html.escape(ps.get("pack_name", ""))} ／ 全{pm["item_kinds"]}種({pm["total_pcs"]}点)</div>'
                            f'<div style="font-size:11px; font-weight:700; color:{"#b91c1c" if pm["shortages"] else "#1e40af"}; margin-top:2px;">{inv_badge}</div>'
                            f'{diff_line}'
                            f'{render_balance_icons_html(pm["covered_cats"])}'
                            f'</div>',
                            unsafe_allow_html=True,
                        )
                        ca1, ca2 = st.columns([1.6, 0.9])
                        with ca1:
                            if st.button(
                                "✏️ この案を編集",
                                key=f"cmp_edit_set_{ps['id']}",
                                type="primary" if ps["id"] == active_set["id"] else "secondary",
                                use_container_width=True,
                            ):
                                st.session_state["oem_active_id"] = ps["id"]
                                st.session_state["oem_in_subview"] = "edit"
                                st.rerun()
                        with ca2:
                            if st.button("📋 複製", key=f"cmp_dup_set_{ps['id']}", use_container_width=True):
                                dup_c = make_duplicated_set_plan(ps, st.session_state["oem_sets"])
                                st.session_state["oem_sets"].append(dup_c)
                                st.session_state["oem_active_id"] = dup_c["id"]
                                save_json_safe(sets_json_path, st.session_state["oem_sets"])
                                st.rerun()

                    summary_rows_in.append({
                        "案名": ps["name"],
                        "販売金額": f"¥{pm['price']:,}",
                        "総原価": f"¥{pm['total_cost']:,}",
                        "1セット粗利": f"¥{pm['profit']:,}",
                        "粗利率": f"{pm['margin_pct']:.1f}%",
                        f"{pm['order_qty']:,}セット売上": f"¥{pm['order_sales_total']:,}",
                        f"{pm['order_qty']:,}セット粗利": f"¥{pm['order_profit_total']:,}",
                        "包材": ps.get("pack_name", ""),
                        "在庫状況": inv_badge,
                    })

                st.markdown("###### 📊 採算サマリー横並び一覧")
                st.dataframe(pd.DataFrame(summary_rows_in), use_container_width=True, hide_index=True)

                only_diff_in = st.checkbox("🔍 案ごとの違いがある商品だけ表示", value=False, key="oem_in_only_diff")
                all_in_skus = []
                for ps, _ in in_metrics:
                    for it in ps["items"]:
                        if it["sku"] not in all_in_skus:
                            all_in_skus.append(it["sku"])
                diff_rows_in = []
                for sk in all_in_skus:
                    cinfo = catalog_map.get(sk)
                    if not cinfo:
                        continue
                    ck = cinfo.get("cat", "other")
                    u_sell_d, _ = get_company_unit_price(cinfo, cur_company, rank_price_map=rank_price_map)
                    row_d = {
                        "カテゴリ": CAT_META.get(ck, CAT_META["other"])[0],
                        "品番": sk,
                        "商品名": cinfo["name"],
                        "原価/売価": f"¥{cinfo['cost']:,} / ¥{u_sell_d:,}",
                    }
                    qtys_in = []
                    for (ps, _pm), clbl in zip(in_metrics, in_col_labels):
                        hq = sum(int(x["qty"]) for x in ps["items"] if x["sku"] == sk)
                        qtys_in.append(hq)
                        row_d[clbl] = hq
                    if only_diff_in and len(set(qtys_in)) <= 1:
                        continue
                    diff_rows_in.append(row_d)

                st.markdown("###### ✏️ 構成品の差分比較（各案の個数を直接クリックして変更OK・`0`で削除→即時再計算）")
                if diff_rows_in:
                    col_cfg_cmp = {
                        clbl: st.column_config.NumberColumn(
                            clbl,
                            min_value=0,
                            max_value=999,
                            step=1,
                            format="%d個",
                            help="0にするとその案から削除、1以上で個数変更・追加されます",
                        )
                        for clbl in in_col_labels
                    }
                    ed_sig = f"{'_'.join(col_to_plan_id.values())}_{only_diff_in}_{st.session_state['oem_cmp_ed_ver']}"
                    edited_cmp_df = st.data_editor(
                        pd.DataFrame(diff_rows_in),
                        disabled=["カテゴリ", "品番", "商品名", "原価/売価"],
                        column_config=col_cfg_cmp,
                        hide_index=True,
                        use_container_width=True,
                        key=f"oem_in_cmp_editor_{ed_sig}",
                    )
                    if apply_set_comparison_qty_edits(
                        st.session_state["oem_sets"],
                        col_to_plan_id,
                        edited_cmp_df.to_dict("records"),
                    ):
                        st.session_state["oem_cmp_ed_ver"] += 1
                        save_json_safe(sets_json_path, st.session_state["oem_sets"])
                        st.rerun()
                else:
                    st.info("選択した案の構成品はすべて同じです（または未登録です）。")

                # 見比べ画面のまま新しい商品を任意の案へ追加できるクイックバー
                st.markdown("###### ➕ 見比べ画面のまま商品を追加")
                qa1, qa2, qa3, qa4 = st.columns([2.2, 1.3, 0.55, 0.75])
                with qa1:
                    all_skus_cmp = [it["sku"] for it in catalog_all]
                    qa_sku = _safe_selectbox(
                        "追加する商品",
                        all_skus_cmp,
                        format_func=lambda sk: f"{sk}｜{catalog_map[sk]['name'][:24]}（売¥{get_company_unit_price(catalog_map[sk], cur_company, rank_price_map=rank_price_map)[0]:,}/原¥{catalog_map[sk]['cost']:,}）",
                        label_visibility="collapsed",
                        key="oem_cmp_quick_add_sku",
                    )
                with qa2:
                    qa_target_pid = st.selectbox(
                        "追加先の案",
                        [ps["id"] for ps, _ in in_metrics],
                        format_func=lambda pid: next((ps["name"] for ps, _ in in_metrics if ps["id"] == pid), pid),
                        label_visibility="collapsed",
                        key="oem_cmp_quick_add_plan",
                    )
                with qa3:
                    qa_qty = st.number_input("個数", min_value=1, max_value=100, value=1, step=1, label_visibility="collapsed", key="oem_cmp_quick_add_qty")
                with qa4:
                    if st.button("➕ 追加", type="primary", use_container_width=True, key="oem_cmp_quick_add_btn"):
                        tgt_p = next((s for s in st.session_state["oem_sets"] if s["id"] == qa_target_pid), None)
                        if tgt_p is not None:
                            _add_sku_to_set(tgt_p, qa_sku, int(qa_qty))
                            st.session_state["oem_cmp_ed_ver"] += 1
                            save_json_safe(sets_json_path, st.session_state["oem_sets"])
                            st.rerun()

        else:
            # 案名編集 ＋ 1クリック「📋 複製して別案を作る」 ＋ 「➕ 空の新規案」 ＋ 削除バー
            pb1, pb2, pb3, pb4 = st.columns([2.0, 1.05, 0.9, 0.5])
            with pb1:
                edited_set_nm = st.text_input(
                    "📝 編集中の案名（例：A案：〇〇様 4,000円セット）",
                    value=active_set["name"],
                    key=f"oem_set_name_ed_{active_set['id']}",
                )
                if edited_set_nm.strip() and edited_set_nm.strip() != active_set["name"]:
                    active_set["name"] = edited_set_nm.strip()
            with pb2:
                st.write("")
                if st.button("📋 今の案を複製して別案作成", type="primary", use_container_width=True, key=f"oem_dup_set_btn_{active_set['id']}"):
                    dup_s = make_duplicated_set_plan(active_set, st.session_state["oem_sets"])
                    st.session_state["oem_sets"].append(dup_s)
                    st.session_state["oem_active_id"] = dup_s["id"]
                    save_json_safe(sets_json_path, st.session_state["oem_sets"])
                    st.rerun()
            with pb3:
                st.write("")
                if st.button("➕ 空の新規案を追加", use_container_width=True, key=f"oem_blank_set_btn_{active_set['id']}"):
                    blank_s = make_duplicated_set_plan(
                        {**active_set, "name": "新規OEMセット", "items": []},
                        st.session_state["oem_sets"],
                    )
                    st.session_state["oem_sets"].append(blank_s)
                    st.session_state["oem_active_id"] = blank_s["id"]
                    save_json_safe(sets_json_path, st.session_state["oem_sets"])
                    st.rerun()
            with pb4:
                st.write("")
                if len(st.session_state["oem_sets"]) > 1:
                    if st.button("🗑️ 削除", use_container_width=True, key=f"oem_del_set_btn_{active_set['id']}", help="この案を削除"):
                        st.session_state["oem_sets"] = [s for s in st.session_state["oem_sets"] if s["id"] != active_set["id"]]
                        st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
                        save_json_safe(sets_json_path, st.session_state["oem_sets"])
                        st.rerun()

            # 💬 ダッシュボード見積画面と同じ「言葉入力（自然文・メール丸ごと貼り付け）」パネル（st.formで1クリック確定送信！）
            with st.expander("💬 言葉入力で一発セット（会社名・予算・セット数・品番/商品名を丸ごと貼り付けOK）", expanded=True):
                with st.form("oem_set_nat_form", border=False):
                    nat_txt = st.text_area(
                        "依頼文や品番リストを入力・貼り付け",
                        placeholder="例：丸金 予算4000円 200セット ABO-3500 1個、トイレ、ライト（メール丸ごと貼り付けもOK）",
                        height=68,
                        label_visibility="collapsed",
                        key="oem_set_nat_input",
                    )
                    nb1, nb2, nb3 = st.columns(3)
                    with nb1:
                        btn_nat_rep = st.form_submit_button("✨ 入力文で今の案を上書き", type="primary", use_container_width=True)
                    with nb2:
                        btn_nat_add = st.form_submit_button("➕ 入力文の商品を今の案へ追加", use_container_width=True)
                    with nb3:
                        btn_nat_new = st.form_submit_button("📋 入力文から新しい案（B案等）を作成", use_container_width=True)

                if btn_nat_rep or btn_nat_add or btn_nat_new:
                    if not str(nat_txt or "").strip():
                        if btn_nat_new:
                            # 空欄で「新しい案を作成」が押された場合は親切に空の新規案を追加
                            blank_s = make_duplicated_set_plan(
                                {**active_set, "name": "新規OEMセット", "items": []},
                                st.session_state["oem_sets"],
                            )
                            st.session_state["oem_sets"].append(blank_s)
                            st.session_state["oem_active_id"] = blank_s["id"]
                            save_json_safe(sets_json_path, st.session_state["oem_sets"])
                            st.rerun()
                        st.warning("上のテキスト欄に品番・商品名・会社名・予算などを入力してからボタンを押してください。")
                        p_res = None
                    else:
                        p_res = parse_oem_set_natural_text(nat_txt, catalog_all, companies_list)
                    has_any = bool(p_res) and bool(
                        p_res["items"]
                        or p_res["variant_choices"]
                        or p_res["company_id"]
                        or p_res["company_matches"]
                        or p_res["budget"]
                        or p_res["order_qty"]
                    )
                    if p_res is not None and not has_any:
                        st.warning(f"「{nat_txt.strip()[:40]}」に一致する会社名・商品・予算が見つかりませんでした（例：`3000円 トイレ、ライト、ブランケット` や `ABO-3500 1個`）。")
                    elif p_res is not None:
                        act_mode = "new" if btn_nat_new else ("replace" if btn_nat_rep else "append")
                        if p_res["order_qty"]:
                            st.session_state["oem_order_qty"] = int(p_res["order_qty"])
                        if p_res["company_id"]:
                            st.session_state["oem_company_id"] = p_res["company_id"]

                        target_s = active_set
                        if act_mode == "new":
                            target_s = make_duplicated_set_plan(active_set, st.session_state["oem_sets"])
                            target_s["items"] = []
                            st.session_state["oem_sets"].append(target_s)
                            st.session_state["oem_active_id"] = target_s["id"]
                        elif act_mode == "replace" and (p_res["items"] or p_res["variant_choices"]):
                            target_s["items"] = []

                        if p_res["budget"]:
                            target_s["price_mode"] = "fixed_budget"
                            target_s["price"] = int(p_res["budget"])

                        for it_p in p_res["items"]:
                            _add_sku_to_set(target_s, it_p["sku"], it_p["qty"])

                        st.session_state["_oem_nat_pending"] = {
                            "target_set_id": target_s["id"],
                            "company_matches": p_res["company_matches"] if (not p_res["company_id"] and len(p_res["company_matches"]) >= 2) else [],
                            "variant_choices": p_res["variant_choices"],
                            "unresolved": p_res["unresolved_lines"],
                            "summary": {
                                "items_cnt": len(p_res["items"]),
                                "company_name": p_res["company_name"],
                                "budget": p_res["budget"],
                                "order_qty": p_res["order_qty"],
                            },
                        }
                        st.rerun()

                pend = st.session_state.get("_oem_nat_pending")
                if isinstance(pend, dict):
                    s_info = pend.get("summary") or {}
                    notes_ok = []
                    if s_info.get("company_name"):
                        notes_ok.append(f"会社：{s_info['company_name']}")
                    if s_info.get("budget"):
                        notes_ok.append(f"予算：¥{s_info['budget']:,}")
                    if s_info.get("order_qty"):
                        notes_ok.append(f"数量：{s_info['order_qty']:,}セット")
                    if s_info.get("items_cnt"):
                        notes_ok.append(f"商品：{s_info['items_cnt']}品反映")
                    if notes_ok:
                        st.success("✅ 言葉入力を反映しました（" + " ／ ".join(notes_ok) + "）")

                    # 複数会社候補の選択UI
                    cm_list = pend.get("company_matches") or []
                    if cm_list:
                        st.info(f"🏢 会社候補が {len(cm_list)} 件見つかりました。見積先を選んで確定してください。")
                        pick_cid = st.radio(
                            "得意先候補",
                            [c["id"] for c in cm_list],
                            format_func=lambda cid: next((c["name"] for c in cm_list if c["id"] == cid), cid),
                            horizontal=True,
                            key="oem_nat_comp_pick",
                        )
                        if st.button("✅ この会社で確定", type="primary", key="oem_nat_comp_ok"):
                            st.session_state["oem_company_id"] = pick_cid
                            pend["company_matches"] = []
                            st.rerun()

                    # カラー・バリエーション・複数ヒット候補の選択UI
                    vc_list = pend.get("variant_choices") or []
                    if vc_list:
                        st.warning("🎨 該当候補が複数見つかりました。セットへ入れたい商品にチェックを入れて確定してください。")
                        picked_v_skus = []
                        for vi, vc in enumerate(vc_list):
                            st.markdown(f"**「{vc['base_code']}」の候補**（数量目安：{vc.get('qty', 1)}個）")
                            v_cols = st.columns(min(len(vc["candidates"]), 2) or 1)
                            for ci_v, sk_c in enumerate(vc["candidates"]):
                                with v_cols[ci_v % len(v_cols)]:
                                    c_obj = catalog_map.get(sk_c, {})
                                    c_nm = c_obj.get("name", sk_c)
                                    u_s, _ = get_company_unit_price(c_obj, cur_company, rank_price_map=rank_price_map) if c_obj else (0, "")
                                    st_s = "別途" if c_obj.get("stock") is None else f"残{c_obj['stock']:,}"
                                    if st.checkbox(f"{sk_c}｜{c_nm[:20]}（売¥{u_s:,}/原¥{c_obj.get('cost', 0):,}/{st_s}）", key=f"oem_nat_vchk_{vi}_{sk_c}"):
                                        picked_v_skus.append((sk_c, max(1, int(vc.get("qty") or 1))))
                        if st.button("✅ チェックした商品をセットへ追加", type="primary", key="oem_nat_v_ok"):
                            tgt_obj = next((s for s in st.session_state["oem_sets"] if s["id"] == pend.get("target_set_id")), active_set)
                            for sk_add, q_add in picked_v_skus:
                                _add_sku_to_set(tgt_obj, sk_add, q_add)
                            pend["variant_choices"] = []
                            st.rerun()

                    if pend.get("unresolved"):
                        st.caption("⚠️ 読み取れなかった語句：" + " / ".join(pend["unresolved"][:5]))

            pm_c1, pm_c2, pm_c3 = st.columns([1.85, 1.25, 0.9])
            with pm_c1:
                pm_choice = st.radio(
                    "💴 セット販売金額（ご提供下代）の決め方",
                    ["company_stack", "fixed_budget"],
                    index=0 if active_set.get("price_mode", "company_stack") == "company_stack" else 1,
                    format_func=lambda v: (
                        "🏢 選択会社の単価から自動算出"
                        if v == "company_stack"
                        else "🎯 先方予算に固定（逆算）"
                    ),
                    horizontal=True,
                    key=f"oem_pm_radio_{active_set['id']}",
                )
                if pm_choice != active_set.get("price_mode"):
                    active_set["price_mode"] = pm_choice
                    st.rerun()
            with pm_c2:
                if pm_choice == "company_stack":
                    oh_mk = st.toggle(
                        "📈 諸掛（包材・工賃・送料）にも利益を乗せる",
                        value=bool(active_set.get("overhead_markup", False)),
                        key=f"oem_oh_mk_{active_set['id']}",
                        help="OFF＝諸掛は実費加算／ON＝諸掛にも目標粗利率を乗せて売価算出",
                    )
                    if oh_mk != bool(active_set.get("overhead_markup", False)):
                        active_set["overhead_markup"] = oh_mk
                        st.rerun()
                else:
                    st.write("")
                    st.button(
                        f"🔄 会社単価合計（¥{m['company_stacked_price']:,}）を予算へ反映",
                        key=f"apply_comp_stack_btn_{active_set['id']}",
                        on_click=_apply_company_stack_to_budget,
                        args=(active_set["id"], int(m["company_stacked_price"])),
                        use_container_width=True,
                    )
            with pm_c3:
                new_oqty = st.number_input(
                    "📦 希望セット数",
                    min_value=1,
                    max_value=100000,
                    value=int(st.session_state.get("oem_order_qty", 100)),
                    step=10,
                    key="oem_order_qty_input",
                )
                st.session_state["oem_order_qty"] = int(new_oqty)

            ed1, ed2, ed3, ed4, ed5, ed6 = st.columns([1.15, 0.85, 0.9, 0.9, 0.9, 0.95])
            with ed1:
                if pm_choice == "company_stack":
                    adj_v = st.number_input(
                        "± 値引/調整額(円)",
                        min_value=-50000,
                        max_value=50000,
                        value=int(active_set.get("price_adjust", 0)),
                        step=50,
                        key=f"ed_price_adjust_{active_set['id']}",
                    )
                    active_set["price_adjust"] = int(adj_v)
                else:
                    new_price = st.number_input(
                        "💴 ご提供下代(円)",
                        min_value=100,
                        max_value=100000,
                        value=max(100, int(active_set["price"])),
                        step=100,
                        key=f"ed_price_{active_set['id']}",
                    )
                    active_set["price"] = int(new_price)
            with ed2:
                target_margin = st.number_input(
                    "🎯 目標粗利(%)",
                    min_value=5,
                    max_value=70,
                    value=int(st.session_state.get("oem_target_mgn", 30)),
                    step=5,
                    key="ed_target_mgn_input",
                )
                st.session_state["oem_target_mgn"] = int(target_margin)
            with ed3:
                new_pack = st.number_input("📦 包材代(円)", min_value=0, max_value=10000, value=int(active_set["pack_cost"]), step=10, key=f"ed_pack_{active_set['id']}")
                active_set["pack_cost"] = int(new_pack)
            with ed4:
                new_labor = st.number_input("🔧 組込工賃(円)", min_value=0, max_value=5000, value=int(active_set["labor_cost"]), step=10, key=f"ed_labor_{active_set['id']}")
                active_set["labor_cost"] = int(new_labor)
            with ed5:
                is_ship_inc_now = bool(st.session_state.get(f"ed_ship_inc_{active_set['id']}", active_set.get("shipping_included", True)))
                new_ship = st.number_input(
                    "🚚 送料(円)" if is_ship_inc_now else "🚚 送料(除外中)",
                    min_value=0,
                    max_value=5000,
                    value=int(active_set["ship_cost"]),
                    step=50,
                    disabled=not is_ship_inc_now,
                    key=f"ed_ship_{active_set['id']}",
                )
                active_set["ship_cost"] = int(new_ship)
            with ed6:
                st.write("")
                ship_inc = st.checkbox(
                    "送料込で提案",
                    value=bool(active_set.get("shipping_included", True)),
                    key=f"ed_ship_inc_{active_set['id']}",
                )
                active_set["shipping_included"] = bool(ship_inc)

            pk_cols = st.columns(len(PACKAGING_PRESETS))
            for p_idx, (pk_nm, pk_c) in enumerate(PACKAGING_PRESETS):
                with pk_cols[p_idx]:
                    st.button(
                        f"📦 {pk_nm[:8]} (¥{pk_c})",
                        key=f"pk_btn_{active_set['id']}_{p_idx}",
                        on_click=_apply_packaging_preset,
                        args=(active_set["id"], pk_nm, pk_c),
                        use_container_width=True,
                    )

            m = calc_set_metrics(
                active_set, cur_company, catalog_map,
                target_margin=int(st.session_state["oem_target_mgn"]),
                order_qty=int(st.session_state["oem_order_qty"]),
                rank_price_map=rank_price_map,
            )

            # 未確定単価・未登録原価アラート（誤見積防止ガード）
            if m["unconfirmed_items"]:
                warn_names = "、".join(
                    f"{u['sku']}({('原価0' if u['cost_missing'] else '')}{('/' if u['cost_missing'] and u['price_missing'] else '')}{('単価未確定' if u['price_missing'] else '')})"
                    for u in m["unconfirmed_items"][:5]
                )
                st.warning(f"⚠️ **原価または販売単価が未確定の商品が含まれています**：{warn_names}（正確な採算のため仮アイテム入力やマスター確認をおすすめします）")

            t_mgn = int(st.session_state["oem_target_mgn"])
            allowed_total_cost = int(round(m["price"] * (1.0 - t_mgn / 100.0)))
            remain_cost_budget = allowed_total_cost - m["total_cost"]
            mgn_ok = m["margin_pct"] >= t_mgn
            mgn_col = "#15803d" if mgn_ok else "#dc2626"
            mgn_bg = "#f0fdf4" if mgn_ok else "#fef2f2"
            mgn_bd = "#86efac" if mgn_ok else "#fca5a5"

            oh_mode_lbl = f"諸掛利益乗せ ¥{m['overhead_sell']:,}" if m["overhead_markup"] else f"諸掛実費 ¥{m['overhead_sell']:,}"
            if m["diff_vs_company_stack"] != 0:
                sign = "+" if m["diff_vs_company_stack"] > 0 else "▲"
                diff_txt = f"会社積上 ¥{m['company_stacked_price']:,} に対し {sign}¥{abs(m['diff_vs_company_stack']):,}（{oh_mode_lbl}）"
            else:
                diff_txt = f"商品売価 ¥{m['goods_sell_total']:,} ＋ {oh_mode_lbl}"

            kpi_html = "".join([
                '<div style="display:flex; flex-wrap:wrap; gap:8px; margin:10px 0 6px 0;">',
                '<div style="flex:1; min-width:170px; background:#f0f9ff; border:2px solid #7dd3fc; border-radius:8px; padding:9px 11px;">',
                f'<div style="font-size:11px; color:#0369a1; font-weight:800;">💴 {_html.escape(cur_company["name"][:12])} 向け販売金額</div>',
                f'<div style="font-size:22px; font-weight:900; color:#0c4a6e;">¥{m["price"]:,} <span style="font-size:11px;">({"送料込" if active_set["shipping_included"] else "送料別"})</span></div>',
                f'<div style="font-size:11px; color:#0369a1;">{diff_txt}</div>',
                '</div>',
                f'<div style="flex:1; min-width:170px; background:{mgn_bg}; border:2px solid {mgn_bd}; border-radius:8px; padding:9px 11px;">',
                f'<div style="font-size:11px; color:{mgn_col}; font-weight:800;">📈 1セット粗利 ／ 粗利率（目標{t_mgn}%）</div>',
                f'<div style="font-size:22px; font-weight:900; color:{mgn_col};">¥{m["profit"]:,}（{m["margin_pct"]:.1f}%）</div>',
                f'<div style="font-size:11px; color:{mgn_col}; font-weight:700;">{"✅ あと ¥" + f"{remain_cost_budget:,}" + " 分の原価を追加可能" if remain_cost_budget >= 0 else "🚨 目標粗利まで原価 ¥" + f"{abs(remain_cost_budget):,}" + " オーバー"}</div>',
                '</div>',
                '<div style="flex:1; min-width:160px; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:9px 11px;">',
                '<div style="font-size:11px; color:#475569; font-weight:700;">💰 1セット総原価（内訳）</div>',
                f'<div style="font-size:20px; font-weight:900; color:#0f172a;">¥{m["total_cost"]:,}</div>',
                f'<div style="font-size:11px; color:#64748b;">商品¥{m["goods_cost"]:,}＋包材¥{m["pack_cost"]:,}＋工賃¥{m["labor_cost"]:,}＋{"送料¥" + format(m["ship_cost"], ",") if m["shipping_included"] else "送料¥0(送料別)"}</div>',
                '</div>',
                '<div style="flex:1; min-width:160px; background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:9px 11px;">',
                '<div style="font-size:11px; color:#92400e; font-weight:700;">⏳ 保存目安 ＆ 軽減税率目安</div>',
                f'<div style="font-size:14px; font-weight:800; color:#92400e; margin-top:2px;">{_html.escape(m["min_shelf_short"])}</div>',
                f'<div style="font-size:10.5px; color:#92400e; margin-top:2px;">{_html.escape(m["tax_note"])}</div>',
                '</div>',
                '</div>',
            ])
            st.markdown(kpi_html, unsafe_allow_html=True)

            if not m["items_detail"]:
                st_bg, st_bd, st_col = "#f8fafc", "#cbd5e1", "#475569"
                inv_msg = "ℹ️ セットに商品がまだ入っていません（下のプルダウンや検索から追加してください）"
            elif not m["has_stock_managed_items"]:
                st_bg, st_bd, st_col = "#f5f3ff", "#c4b5fd", "#6d28d9"
                inv_msg = f"📝 在庫管理外（仮／部材自作）アイテムで構成中（{len(m['temp_item_names'])}品別途手配）"
            elif m["shortages"]:
                st_bg, st_bd, st_col = "#fef2f2", "#fca5a5", "#b91c1c"
                short_txt = " ／ ".join(f"{x['name'][:10]}(不足{x['short']:,}個)" for x in m["shortages"][:3])
                if len(m["shortages"]) > 3:
                    short_txt += f" ほか{len(m['shortages']) - 3}品"
                inv_msg = f"🚨 {m['order_qty']:,}セットに対し在庫不足（最大即納 {m['max_buildable']:,}セット）→ 要手配：{short_txt}"
                if m["temp_item_names"]:
                    inv_msg += f" ※別途手配{len(m['temp_item_names'])}品"
            else:
                st_bg, st_bd, st_col = "#eff6ff", "#93c5fd", "#1e40af"
                inv_msg = f"✅ {m['order_qty']:,}セット即納OK！（実フリー在庫で最大 {m['max_buildable']:,}セット対応可／ネック：{m['bottleneck_item']}）"
                if m["temp_item_names"]:
                    inv_msg += f" ※別途手配{len(m['temp_item_names'])}品"

            st.markdown(
                f'<div style="background:{st_bg}; border:1.5px solid {st_bd}; border-radius:8px; padding:8px 12px; margin-bottom:8px; '
                f'display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">'
                f'<div style="font-size:13px; font-weight:900; color:#0f172a;">'
                f'📦 {m["order_qty"]:,}セット受注時：売上合計 <span style="color:#1e3a8a;">¥{m["order_sales_total"]:,}</span> ／ '
                f'粗利合計 <span style="color:{mgn_col};">¥{m["order_profit_total"]:,}</span>'
                f'</div>'
                f'<div style="font-size:12px; font-weight:800; color:{st_col};">{_html.escape(inv_msg)}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            st.markdown(render_balance_icons_html(m["covered_cats"]), unsafe_allow_html=True)

            st.markdown("##### 🧩 現在のセット中身（数量の －1 ／ ＋1 ・会社別単価＆粗利）")
            if not active_set["items"]:
                st.info("まだ商品が入っていません。下のプルダウン・検索・または「🧪 部材組み合わせ」から追加してください。")
            else:
                for idx_i, row_it in enumerate(list(active_set["items"])):
                    cinfo = catalog_map.get(row_it["sku"])
                    if not cinfo:
                        continue
                    qty_cur = int(row_it["qty"])
                    u_sell, p_basis = get_company_unit_price(cinfo, cur_company, rank_price_map=rank_price_map)
                    sub_sell = u_sell * qty_cur
                    sub_cost = int(cinfo.get("cost", 0)) * qty_cur
                    sub_prof = sub_sell - sub_cost
                    if cinfo.get("is_bom_built"):
                        basis_badge = "<span style='background:#ccfbf1; color:#0f766e; padding:1px 5px; border-radius:4px; font-size:10.5px; font-weight:800;'>🧪 部材自作</span>"
                    elif cinfo.get("is_temp"):
                        basis_badge = "<span style='background:#ede9fe; color:#6d28d9; padding:1px 5px; border-radius:4px; font-size:10.5px; font-weight:800;'>仮アイテム</span>"
                    elif p_basis == "特値":
                        basis_badge = "<span style='background:#fef3c7; color:#92400e; padding:1px 5px; border-radius:4px; font-size:10.5px; font-weight:800;'>特値</span>"
                    elif p_basis == "単価未確定":
                        basis_badge = "<span style='background:#fee2e2; color:#b91c1c; padding:1px 5px; border-radius:4px; font-size:10.5px; font-weight:800;'>⚠️ 単価未確定</span>"
                    else:
                        basis_badge = f"<span style='background:#e2e8f0; color:#334155; padding:1px 5px; border-radius:4px; font-size:10.5px;'>{_html.escape(p_basis)}</span>"

                    stock_disp = "別途手配" if cinfo.get("stock") is None else f"フリー在庫{cinfo['stock']:,}"
                    prof_col = "#15803d" if sub_prof >= 0 else "#dc2626"
                    cat_lbl = CAT_META.get(cinfo.get("cat", "other"), CAT_META["other"])[0]

                    outer_l, outer_r = st.columns([2.6, 1.5])
                    with outer_l:
                        st.markdown(
                            f"**{cat_lbl}** `{cinfo['sku']}` {_html.escape(cinfo['name'])} {basis_badge}<br>"
                            f"<span style='color:#64748b; font-size:11.5px;'>"
                            f"原価¥{cinfo['cost']:,} → 売価<b>¥{u_sell:,}</b> ｜ "
                            f"小計 <b>¥{sub_sell:,}</b>（<span style='color:{prof_col}; font-weight:700;'>粗利¥{sub_prof:,}</span>）｜ {stock_disp}"
                            f"</span>",
                            unsafe_allow_html=True,
                        )
                    with outer_r:
                        b1, b2, b3, b4 = st.columns([1.0, 0.85, 1.0, 0.85])
                        with b1:
                            st.markdown('<span class="mob-keep-row-marker"></span>', unsafe_allow_html=True)
                            if st.button("－1", key=f"dec_{active_set['id']}_{idx_i}", use_container_width=True):
                                if active_set["items"][idx_i]["qty"] > 1:
                                    active_set["items"][idx_i]["qty"] -= 1
                                else:
                                    active_set["items"].pop(idx_i)
                                st.rerun()
                        with b2:
                            st.markdown(f"<div style='text-align:center; padding-top:6px; font-weight:900; font-size:14px;'>{qty_cur}個</div>", unsafe_allow_html=True)
                        with b3:
                            if st.button("＋1", key=f"inc_{active_set['id']}_{idx_i}", use_container_width=True):
                                active_set["items"][idx_i]["qty"] += 1
                                st.rerun()
                        with b4:
                            if st.button("🗑️", key=f"del_{active_set['id']}_{idx_i}", use_container_width=True):
                                active_set["items"].pop(idx_i)
                                st.rerun()

            st.markdown("---")
            st.markdown("##### ➕ 商品を追加（全商品プルダウン ／ フリー検索BOX ／ 仮アイテム手入力）")

            dd1, dd2, dd3 = st.columns([2.6, 0.7, 0.9])
            with dd1:
                all_skus = [it["sku"] for it in catalog_all]
                sel_add_sku = _safe_selectbox(
                    f"📋 全商品プルダウン（全{len(all_skus):,}品・品番貼り付け＆部分一致検索OK）",
                    all_skus,
                    format_func=lambda sk: (
                        f"{sk}｜{catalog_map[sk]['name'][:28]} "
                        f"（売¥{get_company_unit_price(catalog_map[sk], cur_company, rank_price_map=rank_price_map)[0]:,} / 原¥{catalog_map[sk]['cost']:,} / "
                        f"{'別途' if catalog_map[sk].get('stock') is None else '残' + format(catalog_map[sk]['stock'], ',')}）"
                    ),
                    key="oem_all_prod_dropdown",
                )
            with dd2:
                sel_add_qty = st.number_input("個数", min_value=1, max_value=500, value=1, step=1, key="oem_all_prod_qty")
            with dd3:
                st.write("")
                if st.button("➕ プルダウンから追加", type="primary", use_container_width=True, key="oem_all_prod_add_btn"):
                    _add_sku_to_set(active_set, sel_add_sku, sel_add_qty)
                    st.rerun()

            with st.expander("✨ 仮アイテム（マスタ未登録品）を1行手入力してパズルへ混ぜる", expanded=False):
                tc1, tc2, tc3, tc4, tc5, tc6 = st.columns([1.8, 1.0, 0.8, 0.8, 0.8, 0.8])
                with tc1:
                    t_name = st.text_input("仮商品名", placeholder="例：5年保存パン（缶入）", key="tmp_item_name")
                with tc2:
                    t_cat = st.selectbox("カテゴリ", [k for k, *_ in CATEGORIES], format_func=lambda k: CAT_META[k][0], index=4, key="tmp_item_cat")
                with tc3:
                    t_cost = st.number_input("仮原価(円)", min_value=1, max_value=50000, value=280, step=10, key="tmp_item_cost")
                with tc4:
                    t_sell = st.number_input("仮売価(円)", min_value=1, max_value=80000, value=480, step=10, key="tmp_item_sell")
                with tc5:
                    t_exp = st.selectbox("保存目安", [0, 36, 60, 120], index=2, format_func=lambda v: "期限なし" if v == 0 else f"{v // 12}年", key="tmp_item_exp")
                with tc6:
                    t_tax = st.selectbox("税率", [8, 10], index=0, format_func=lambda v: f"{v}%", key="tmp_item_tax")
                if st.button("✨ この仮アイテムをセットへ追加", type="primary", key="tmp_item_add_btn"):
                    if not t_name.strip():
                        st.warning("仮商品名を入力してください。")
                    else:
                        new_sku = f"TMP-{len(st.session_state['oem_custom_catalog']) + 1:02d}"
                        st.session_state["oem_custom_catalog"].append({
                            "sku": new_sku,
                            "name": t_name.strip(),
                            "cat": t_cat,
                            "cost": int(t_cost),
                            "std_price": int(t_sell),
                            "stock": None,
                            "has_expiry": t_exp > 0,
                            "shelf_life_months": int(t_exp) if t_exp > 0 else None,
                            "tax_rate": int(t_tax),
                            "note": "企画試作・新規手配アイテム",
                            "is_temp": True,
                            "is_core_oem": True,
                        })
                        _add_sku_to_set(active_set, new_sku, 1)
                        st.rerun()

            # フリー検索BOX ＋ カテゴリ絞り込み ＋ 防災主力のみトグル
            sf1, sf2, sf3 = st.columns([1.4, 2.0, 0.9])
            with sf1:
                free_q = st.text_input(
                    "🔍 フリー検索BOX（AND検索）",
                    value="",
                    placeholder="例：ABO- トイレ ライト 50回...",
                    key="oem_free_search_box",
                )
            with sf2:
                cat_filter = st.radio(
                    "カテゴリ絞り込み",
                    ["all"] + [k for k, *_ in CATEGORIES],
                    format_func=lambda k: "すべて" if k == "all" else CAT_META[k][0],
                    horizontal=True,
                    key="oem_add_cat_radio",
                )
            with sf3:
                st.write("")
                core_only = st.checkbox(
                    "⭐ 防災主力のみ",
                    value=(data_source == "real"),
                    key="oem_core_only_chk",
                    help="実データ時は防災・OEM関連商品に絞ってボタンを軽く表示します（検索入力時は全品対象）。",
                )

            q_tokens = [tok.lower() for tok in free_q.replace("　", " ").split() if tok.strip()]
            in_qty_map = {x["sku"]: int(x["qty"]) for x in active_set["items"]}
            show_items = []
            for it in catalog_all:
                if cat_filter != "all" and it.get("cat") != cat_filter:
                    continue
                if core_only and not q_tokens and not it.get("is_core_oem"):
                    continue
                if q_tokens:
                    hay = f"{it['sku']} {it['name']} {it.get('note', '')} {CAT_META.get(it.get('cat', 'other'), CAT_META['other'])[0]}".lower()
                    if not all(tok in hay for tok in q_tokens):
                        continue
                show_items.append(it)

            max_buttons = 48
            total_matched = len(show_items)
            display_items = show_items[:max_buttons]
            trunc_note = f"（先頭{max_buttons}件を表示中／さらに絞るには検索BOXへ入力）" if total_matched > max_buttons else ""
            st.caption(f"該当商品：{total_matched:,}件 ／ 全{len(catalog_all):,}品 {trunc_note}")
            if not display_items:
                st.warning("検索条件に一致する商品がありません。キーワードを短くするか「⭐ 防災主力のみ」のチェックを外してください。")
            else:
                for row_s in range(0, len(display_items), 3):
                    chunk = display_items[row_s:row_s + 3]
                    cols = st.columns(3)
                    for ci, it in enumerate(chunk):
                        with cols[ci]:
                            cur_q = in_qty_map.get(it["sku"], 0)
                            u_sell, p_basis = get_company_unit_price(it, cur_company, rank_price_map=rank_price_map)
                            badge_q = f"✓({cur_q}) " if cur_q > 0 else "＋ "
                            lbl = f"{badge_q}{it['name'][:13]} 売¥{u_sell}/原¥{it['cost']}"
                            stock_help = "別途手配" if it.get("stock") is None else f"フリー在庫 {it['stock']:,}"
                            if st.button(
                                lbl,
                                key=f"add_cat_{active_set['id']}_{it['sku']}",
                                type="primary" if cur_q > 0 else "secondary",
                                use_container_width=True,
                                help=f"{it['sku']} {it['name']}｜{cur_company['name']}売価 ¥{u_sell:,}({p_basis}) / 原価 ¥{it['cost']:,} / 粗利 +¥{u_sell - it['cost']:,} / {stock_help}",
                            ):
                                _add_sku_to_set(active_set, it["sku"], 1)
                                st.rerun()

            st.markdown("---")
            with st.expander("📋 既存見積画面へ渡す用（1行テキストコピー・社内用）", expanded=False):
                ship_badge_in = "送料込" if active_set.get("shipping_included", True) else "送料別"
                comp_txt = f"【{cur_company['name']}】 " if cur_company["id"] != "STD" else ""
                est_line = f"{comp_txt}{active_set['name']}（全{m['item_kinds']}種・{active_set.get('pack_name', '')}） {m['order_qty']}セット @¥{m['price']:,}（{ship_badge_in}）"
                st.code(est_line, language="text")

            with st.expander("💾 定番セットとして保存（ローカルJSON永続化・次回も復元）", expanded=False):
                sc1, sc2, sc3 = st.columns([2.0, 1.4, 1.0])
                with sc1:
                    save_nm = st.text_input("新しいセット名", value=f"防災 {m['price']:,}円 カスタム案", key=f"oem_new_save_name_{active_set['id']}_{m['price']}")
                with sc2:
                    save_tags = st.multiselect("用途タグ", USAGE_TAGS_ALL, default=active_set.get("tags", ["在宅用"]), key="oem_new_save_tags")
                with sc3:
                    st.write("")
                    if st.button("💾 定番へ追加保存", type="primary", use_container_width=True, key="oem_save_new_btn"):
                        new_id = f"SET-CUSTOM-{len(st.session_state['oem_sets']) + 1}"
                        st.session_state["oem_sets"].append({
                            "id": new_id,
                            "name": save_nm.strip() or f"防災 {m['price']:,}円セット",
                            "tags": save_tags or ["在宅用"],
                            "price": int(m["price"]),
                            "price_mode": active_set.get("price_mode", "company_stack"),
                            "price_adjust": int(active_set.get("price_adjust", 0)),
                            "overhead_markup": bool(active_set.get("overhead_markup", False)),
                            "shipping_included": bool(active_set.get("shipping_included", True)),
                            "pack_name": active_set.get("pack_name", "A4ファイル型 備蓄BOX"),
                            "pack_cost": int(active_set["pack_cost"]),
                            "labor_cost": int(active_set["labor_cost"]),
                            "ship_cost": int(active_set["ship_cost"]),
                            "memo": f"{cur_company['name']} ベースで保存した社内定番セット",
                            "items": [dict(x) for x in active_set["items"]],
                        })
                        st.session_state["oem_active_id"] = new_id
                        save_json_safe(sets_json_path, st.session_state["oem_sets"])
                        st.success(f"✅ 「{save_nm}」を定番セットへ追加し、ローカルへ保存しました！")
                        st.rerun()

                b_sv1, b_sv2 = st.columns(2)
                with b_sv1:
                    if st.button("💾 現在の全セット変更をローカルへ上書き保存", use_container_width=True, key="oem_save_all_sets_btn"):
                        if save_json_safe(sets_json_path, st.session_state["oem_sets"]):
                            st.success("✅ ローカルへ保存しました。")
                with b_sv2:
                    if st.button("♻️ 初期セット一覧へリセット", use_container_width=True, key="oem_reset_sets_btn"):
                        st.session_state["oem_sets"] = [
                            {**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]}
                            for s in dataset["default_sets"]
                        ]
                        st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
                        save_json_safe(sets_json_path, st.session_state["oem_sets"])
                        st.rerun()


    # ==========================================================
    # 5. ワークスペースB：🧪 部材組み合わせ（防災トイレ等 BOM試算）
    # ==========================================================
    def render_parts_bom_workspace():
        parts_list = st.session_state["oem_parts_master"]
        parts_map = {p["id"]: p for p in parts_list}
        bom_plans = st.session_state["oem_bom_plans"]

        # プラン切替ワンタップボタン
        p_cols = st.columns(min(len(bom_plans), 4))
        for idx_p, p_obj in enumerate(bom_plans):
            with p_cols[idx_p % len(p_cols)]:
                is_cur = (p_obj["id"] == st.session_state["oem_bom_active_id"])
                pm = calc_bom_metrics(p_obj, parts_map)
                btn_lbl = (
                    f"{'▶ ' if is_cur else '🧪 '}¥{pm['sell_price']:,}｜{p_obj['name'][:14]}"
                    if not is_internal
                    else f"{'▶ ' if is_cur else '🧪 '}原¥{pm['unit_cost_int']:,}→売¥{pm['sell_price']:,}｜{p_obj['name'][:10]}"
                )
                if st.button(
                    btn_lbl,
                    key=f"sel_bom_btn_{p_obj['id']}",
                    type="primary" if is_cur else "secondary",
                    use_container_width=True,
                ):
                    st.session_state["oem_bom_active_id"] = p_obj["id"]
                    st.rerun()

        plan = _get_active_bom_plan()
        bm = calc_bom_metrics(plan, parts_map)

        # ---------- 5A. お客様ご提案モード（部材仕入単価・原価・工賃は完全非表示） ----------
        if not is_internal:
            bt1, bt2 = st.tabs(["🎁 ご提案仕様詳細", "⚖️ A案・B案・C案 比較"])
            with bt1:
                hero_bom = "".join([
                    '<div style="background:#ffffff; border:2px solid #0f766e; border-radius:12px; padding:14px 16px; margin-bottom:10px; box-shadow:0 2px 6px rgba(15,23,42,0.07);">',
                    '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">',
                    '<div>',
                    '<div style="font-size:12px; font-weight:800; color:#0f766e;">🧪 オリジナルOEM仕様ご提案（ダミー部材試算）</div>',
                    f'<div style="font-size:18px; font-weight:900; color:#0f172a;">{_html.escape(plan["name"])}</div>',
                    f'<div style="font-size:12px; color:#475569; margin-top:4px;">{_html.escape(plan.get("memo", ""))}</div>',
                    '</div>',
                    '<div style="text-align:right; background:#ecfdf5; border:1px solid #6ee7b7; border-radius:10px; padding:8px 14px;">',
                    '<div style="font-size:11px; color:#065f46; font-weight:700;">ご提供下代（1個・税別）</div>',
                    f'<div style="font-size:24px; font-weight:900; color:#047857;">¥{bm["sell_price"]:,}</div>',
                    f'<div style="font-size:11.5px; color:#065f46; font-weight:700;">1回あたり 約¥{bm["sell_per_use"]:,.1f} ／ {bm["lot_qty"]:,}個合計 ¥{bm["lot_sales_total"]:,}</div>',
                    '</div>',
                    '</div>',
                    '</div>',
                ])
                st.markdown(hero_bom, unsafe_allow_html=True)

                # 加工工賃・物流費を除いた仕様のみ表示
                pub_rows = [
                    {
                        "No.": i,
                        "区分": pt["cat_label"],
                        "採用仕様": pt["name"],
                        "入数": f"{pt['qty']:,} {pt['unit']}",
                        "特徴・仕様": pt["spec"],
                    }
                    for i, pt in enumerate(
                        [x for x in bm["parts_detail"] if x["cat"] not in ("labor", "logistics")], 1
                    )
                ]
                st.dataframe(pd.DataFrame(pub_rows), use_container_width=True, hide_index=True)

                st.download_button(
                    "📥 OEM仕様ご提案書Excelを保存",
                    data=build_bom_client_excel_bytes(plan, bm, active_company["name"] if active_company["id"] != "STD" else ""),
                    file_name=f"OEM部材仕様書_{plan['name']}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True,
                )

            with bt2:
                st.caption("凝固剤・袋・化粧箱の組み合わせ違いによる仕様と下代の比較（仕入単価・原価は非表示）")
                pub_bom_metrics = [(po, calc_bom_metrics(po, parts_map)) for po in bom_plans]
                base_pub_sp = pub_bom_metrics[0][1]["sell_price"] if pub_bom_metrics else 0
                comp_cards = st.columns(min(len(bom_plans), 4))
                rows_cmp = []
                for ci, (po, pm) in enumerate(pub_bom_metrics):
                    dp_b = pm["sell_price"] - base_pub_sp
                    d_pill = (
                        '<span style="font-size:11px; background:#eff6ff; color:#1d4ed8; padding:2px 7px; border-radius:999px; font-weight:700;">基準案</span>'
                        if ci == 0
                        else f'<span style="font-size:11px; background:{"#fef2f2" if dp_b > 0 else "#f0fdf4"}; color:{"#b91c1c" if dp_b > 0 else "#15803d"}; padding:2px 7px; border-radius:999px; font-weight:700;">基準比 {"+" if dp_b > 0 else ""}¥{dp_b:,}</span>'
                    )
                    with comp_cards[ci % len(comp_cards)]:
                        st.markdown(
                            f'<div style="background:#ffffff; border:2px solid {"#0f766e" if po["id"] == plan["id"] else "#cbd5e1"}; '
                            f'border-radius:10px; padding:10px 12px; margin-bottom:8px;">'
                            f'<div style="display:flex; justify-content:space-between; align-items:center; gap:4px;">'
                            f'<span style="font-size:13px; font-weight:800; color:#0f172a;">{_html.escape(po["name"])}</span>'
                            f'{d_pill}</div>'
                            f'<div style="font-size:22px; font-weight:900; color:#047857; margin:4px 0;">¥{pm["sell_price"]:,}</div>'
                            f'<div style="font-size:11.5px; color:#475569;">{pm["use_count"]}回分（1回あたり 約¥{pm["sell_per_use"]:,.1f}）</div>'
                            f'<div style="font-size:11.5px; color:#475569;">想定{pm["lot_qty"]:,}個 合計 ¥{pm["lot_sales_total"]:,}</div>'
                            f'</div>',
                            unsafe_allow_html=True,
                        )
                    pub_map = {x["cat"]: f"{x['name']} ×{x['qty']}" for x in pm["parts_detail"] if x["cat"] not in ("labor", "logistics")}
                    rows_cmp.append({
                        "案": po["name"],
                        "回数": f"{pm['use_count']}回",
                        "ご提供下代": f"¥{pm['sell_price']:,}",
                        "1回あたり": f"¥{pm['sell_per_use']:,.1f}",
                        "凝固剤": pub_map.get("coagulant", "—"),
                        "処理袋": pub_map.get("bag", "—"),
                        "防臭袋": pub_map.get("odor_bag", "—"),
                        "化粧箱": pub_map.get("box", "—"),
                    })
                st.dataframe(pd.DataFrame(rows_cmp), use_container_width=True, hide_index=True)
            return

        # ---------- 5B. 社内・裏採算＆部材パズル編集モード ----------
        st.info("🧪 **部材組み合わせ（BOM試算）モード**｜現在ダミー部材マスター20種で試算中。言葉入力やA↔B差し替えで1個原価・ロット総粗利の変化を即確認できます。")

        st.session_state.setdefault("oem_bom_subview", "edit")
        bsv1, bsv2 = st.columns(2)
        with bsv1:
            if st.button(
                "🧪 部材編集 ＆ 💬 言葉入力",
                type="primary" if st.session_state["oem_bom_subview"] == "edit" else "secondary",
                use_container_width=True,
                key="oem_bom_subview_btn_edit",
            ):
                st.session_state["oem_bom_subview"] = "edit"
                st.rerun()
        with bsv2:
            if st.button(
                f"⚖️ A案・B案・C案 見比べ（現在 {len(bom_plans)}案）",
                type="primary" if st.session_state["oem_bom_subview"] == "compare" else "secondary",
                use_container_width=True,
                key="oem_bom_subview_btn_cmp",
            ):
                st.session_state["oem_bom_subview"] = "compare"
                st.rerun()

        if st.session_state["oem_bom_subview"] == "compare":
            st.caption("A案・B案・C案の1個原価・1回原価・下代・粗利・採用部材の差分を横に並べて比較できます。カード下の **「✏️ この案を編集」** でそのまま編集画面へ切替できます。")
            bom_lbl_map = {
                po["id"]: f"原¥{calc_bom_metrics(po, parts_map)['unit_cost_int']:,}→売¥{calc_bom_metrics(po, parts_map)['sell_price']:,}｜{po['name']}"
                for po in bom_plans
            }
            pick_bom_ids = st.multiselect(
                "見比べる案を選択（2〜4案推奨）",
                list(bom_lbl_map.keys()),
                default=[po["id"] for po in bom_plans[:4]],
                format_func=lambda pid: bom_lbl_map[pid],
                key="oem_bom_in_cmp_ids",
            )
            picked_boms = [po for po in bom_plans if po["id"] in pick_bom_ids]
            if len(picked_boms) < 2:
                st.info("見比べたい案を2つ以上選んでください（「🧪 部材編集」の **📋 複製して別案を作る** でB案・C案をすぐ増やせます）。")
            else:
                bom_m_list = [(po, calc_bom_metrics(po, parts_map)) for po in picked_boms]
                base_bm = bom_m_list[0][1]
                bc_cards = st.columns(len(bom_m_list))
                for bi_c, (po, pm) in enumerate(bom_m_list):
                    dc_u = round(pm["unit_cost_total"] - base_bm["unit_cost_total"], 1)
                    ds_u = pm["sell_price"] - base_bm["sell_price"]
                    dl_p = pm["lot_profit_total"] - base_bm["lot_profit_total"]
                    ok_bm = pm["margin_pct"] >= pm["target_margin"]
                    bm_col = "#15803d" if ok_bm else "#dc2626"
                    diff_b_html = (
                        '<div style="font-size:11px; color:#1d4ed8; font-weight:700; margin-top:4px;">📌 比較の基準案</div>'
                        if bi_c == 0
                        else (
                            f'<div style="font-size:11px; color:#334155; background:#f8fafc; border-radius:6px; padding:4px 6px; margin-top:4px;">'
                            f'基準比：原価 <b>{"+" if dc_u > 0 else ""}¥{dc_u:,.1f}</b> ／ 下代 <b>{"+" if ds_u > 0 else ""}¥{ds_u:,}</b><br>'
                            f'ロット粗利 <b>{"+" if dl_p > 0 else ""}¥{dl_p:,}</b></div>'
                        )
                    )
                    with bc_cards[bi_c]:
                        st.markdown(
                            f'<div style="background:#ffffff; border:2px solid {"#ea580c" if po["id"] == plan["id"] else "#cbd5e1"}; '
                            f'border-radius:10px; padding:10px 12px; margin-bottom:6px;">'
                            f'<div style="font-size:13px; font-weight:900; color:#0f172a;">{_html.escape(po["name"])}</div>'
                            f'<div style="font-size:20px; font-weight:900; color:#0c4a6e; margin:4px 0 2px 0;">下代 ¥{pm["sell_price"]:,} <span style="font-size:11px;">({pm["use_count"]}回)</span></div>'
                            f'<div style="font-size:12px; color:#475569;">1個原価 <b>¥{pm["unit_cost_total"]:,.1f}</b>（1回 ¥{pm["cost_per_use"]:,.1f}）</div>'
                            f'<div style="font-size:13px; font-weight:900; color:{bm_col}; margin-top:2px;">粗利 ¥{pm["profit_int"]:,}（{pm["margin_pct"]:.1f}%）</div>'
                            f'<div style="font-size:11px; color:#475569; margin-top:2px;">ロット{pm["lot_qty"]:,}個 粗利：<b>¥{pm["lot_profit_total"]:,}</b></div>'
                            f'{diff_b_html}'
                            f'</div>',
                            unsafe_allow_html=True,
                        )
                        bca1, bca2 = st.columns([1.6, 0.9])
                        with bca1:
                            if st.button(
                                "✏️ この案を編集",
                                key=f"cmp_edit_bom_{po['id']}",
                                type="primary" if po["id"] == plan["id"] else "secondary",
                                use_container_width=True,
                            ):
                                st.session_state["oem_bom_active_id"] = po["id"]
                                st.session_state["oem_bom_subview"] = "edit"
                                st.rerun()
                        with bca2:
                            if st.button("📋 複製", key=f"cmp_dup_bom_{po['id']}", use_container_width=True):
                                dup_bc = make_duplicated_bom_plan(po, bom_plans)
                                bom_plans.append(dup_bc)
                                st.session_state["oem_bom_active_id"] = dup_bc["id"]
                                save_json_safe(bom_plans_json_path, bom_plans)
                                st.rerun()

                only_diff_bom = st.checkbox("🔍 案ごとの違いがある部材区分だけ表示", value=False, key="oem_bom_only_diff")
                mat_rows = []
                for cat_k, cat_lbl, *_ in PART_CATEGORIES:
                    row_m = {"部材区分": cat_lbl}
                    vals_cat = []
                    for po, pm in bom_m_list:
                        hits = [x for x in pm["parts_detail"] if x["cat"] == cat_k]
                        cell_txt = " ＋ ".join(f"{x['name'].split('（')[0]} ¥{x['unit_cost']:g}×{x['qty']}=¥{x['sub_cost']:,.0f}" for x in hits) if hits else "—"
                        vals_cat.append(cell_txt)
                        row_m[f"{po['name'][:12]} (¥{pm['unit_cost_int']:,})"] = cell_txt
                    if only_diff_bom and len(set(vals_cat)) <= 1:
                        continue
                    mat_rows.append(row_m)
                st.markdown("###### 🔍 部材区分ごとの採用部材・小計 差分マトリクス")
                if mat_rows:
                    st.dataframe(pd.DataFrame(mat_rows), use_container_width=True, hide_index=True)
                else:
                    st.info("選択した案の採用部材はすべて同じです。")

        else:
            # 案名編集 ＋ 1クリック「📋 B案として複製」 ＋ 案削除バー
            bb1, bb2, bb3 = st.columns([2.2, 1.15, 0.55])
            with bb1:
                edited_bom_nm = st.text_input(
                    "📝 編集中の案名（例：A案：防災トイレ50回 高品質）",
                    value=plan["name"],
                    key=f"oem_bom_name_ed_{plan['id']}",
                )
                if edited_bom_nm.strip() and edited_bom_nm.strip() != plan["name"]:
                    plan["name"] = edited_bom_nm.strip()
            with bb2:
                st.write("")
                if st.button("📋 複製して別案（B案等）を作る", type="primary", use_container_width=True, key=f"oem_dup_bom_btn_{plan['id']}"):
                    dup_b = make_duplicated_bom_plan(plan, bom_plans)
                    bom_plans.append(dup_b)
                    st.session_state["oem_bom_active_id"] = dup_b["id"]
                    save_json_safe(bom_plans_json_path, bom_plans)
                    st.rerun()
            with bb3:
                st.write("")
                if len(bom_plans) > 1:
                    if st.button("🗑️ 削除", use_container_width=True, key=f"oem_del_bom_btn_{plan['id']}", help="この案を削除"):
                        st.session_state["oem_bom_plans"] = [p for p in bom_plans if p["id"] != plan["id"]]
                        st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]
                        save_json_safe(bom_plans_json_path, st.session_state["oem_bom_plans"])
                        st.rerun()

            # 💬 言葉入力で部材を一発セット（st.formで1クリック確定送信！）
            with st.expander("💬 言葉入力で部材を一発セット（回数・ロット・凝固剤A/B・袋A/B・箱などをまとめて指定）", expanded=True):
                with st.form("oem_bom_nat_form", border=False):
                    bom_nat_txt = st.text_input(
                        "部材条件を入力",
                        placeholder="例：50回分 500個 凝固剤B 処理袋A 防臭袋A 白無地箱 モノクロ取説 予算2500円",
                        label_visibility="collapsed",
                        key="oem_bom_nat_input",
                    )
                    bn1, bn2 = st.columns(2)
                    with bn1:
                        btn_bn_apply = st.form_submit_button("✨ 入力文で今の案を更新", type="primary", use_container_width=True)
                    with bn2:
                        btn_bn_new = st.form_submit_button("📋 入力文から新しい案（B案等）を作成", use_container_width=True)

                if btn_bn_apply or btn_bn_new:
                    if not str(bom_nat_txt or "").strip():
                        if btn_bn_new:
                            dup_b = make_duplicated_bom_plan(plan, bom_plans)
                            bom_plans.append(dup_b)
                            st.session_state["oem_bom_active_id"] = dup_b["id"]
                            save_json_safe(bom_plans_json_path, bom_plans)
                            st.rerun()
                        st.warning("上の入力欄に回数や部材名を入力してからボタンを押してください（例：`50回分 凝固剤B 処理袋A 白無地箱`）。")
                    else:
                        bp = parse_natural_bom_text(bom_nat_txt, parts_list, base_plan=plan)
                        if not (bp["use_count"] or bp["lot_qty"] or bp["sell_price"] or bp["matched_parts"]):
                            st.warning("回数や部材名を読み取れませんでした（例：`50回分 凝固剤B 処理袋A 白無地箱`）。")
                        else:
                            tgt_b = plan
                            if btn_bn_new:
                                tgt_b = make_duplicated_bom_plan(plan, bom_plans)
                                bom_plans.append(tgt_b)
                                st.session_state["oem_bom_active_id"] = tgt_b["id"]
                            if bp["use_count"]:
                                tgt_b["use_count"] = int(bp["use_count"])
                            if bp["lot_qty"]:
                                tgt_b["lot_qty"] = int(bp["lot_qty"])
                            if bp["sell_price"]:
                                tgt_b["price_mode"] = "fixed"
                                tgt_b["sell_price"] = int(bp["sell_price"])
                            if bp["matched_parts"]:
                                tgt_b["lines"] = bp["merged_lines"]
                            st.session_state["_oem_bom_nat_msg"] = (
                                f"✅ 反映しました（回数:{tgt_b['use_count']}回 ／ ロット:{tgt_b['lot_qty']:,}個 ／ "
                                f"反映部材:{len(bp['matched_parts'])}件）"
                            )
                            st.rerun()

                if st.session_state.get("_oem_bom_nat_msg"):
                    st.success(st.session_state["_oem_bom_nat_msg"])

            # 回数プリセット ＋ 売価モード ＋ 目標粗利率 ＋ 想定ロット
            bc1, bc2, bc3, bc4, bc5 = st.columns([1.0, 1.35, 1.0, 0.85, 0.95])
            with bc1:
                new_uses = st.number_input(
                    "🚽 回数（連動）",
                    min_value=1,
                    max_value=500,
                    value=int(plan.get("use_count", 50)),
                    step=10,
                    key=f"bom_uses_{plan['id']}",
                    help="回数を変えると「回数連動」「10回ごと」の部材数量が自動更新されます。",
                )
                plan["use_count"] = int(new_uses)
            with bc2:
                bom_pm = st.radio(
                    "💴 下代の決め方",
                    ["margin_auto", "fixed"],
                    index=0 if plan.get("price_mode", "margin_auto") == "margin_auto" else 1,
                    format_func=lambda v: "🎯 目標粗利から自動逆算" if v == "margin_auto" else "💴 希望下代を固定",
                    horizontal=True,
                    key=f"bom_pm_{plan['id']}",
                )
                plan["price_mode"] = bom_pm
            with bc3:
                if bom_pm == "fixed":
                    new_sp = st.number_input(
                        "💴 希望下代(円)",
                        min_value=100,
                        max_value=50000,
                        value=max(100, int(plan.get("sell_price", bm["recommended_sell_price"] or 2500))),
                        step=50,
                        key=f"bom_sp_{plan['id']}",
                    )
                    plan["sell_price"] = int(new_sp)
                else:
                    st.metric("自動算出下代", f"¥{bm['recommended_sell_price']:,}")
            with bc4:
                new_tm = st.number_input(
                    "🎯 目標粗利(%)",
                    min_value=5,
                    max_value=75,
                    value=int(plan.get("target_margin", 35)),
                    step=5,
                    key=f"bom_tm_{plan['id']}",
                )
                plan["target_margin"] = int(new_tm)
            with bc5:
                new_lot = st.number_input(
                    "📦 製造ロット(個)",
                    min_value=10,
                    max_value=100000,
                    value=int(plan.get("lot_qty", 500)),
                    step=100,
                    key=f"bom_lot_{plan['id']}",
                )
                plan["lot_qty"] = int(new_lot)

            # 回数ワンクリック切替ボタン
            u_cols = st.columns(4)
            for ui, u_val in enumerate((10, 30, 50, 100)):
                with u_cols[ui]:
                    st.button(
                        f"🚽 {u_val}回分に切替",
                        key=f"bom_u_btn_{plan['id']}_{u_val}",
                        on_click=_apply_bom_use_count,
                        args=(plan["id"], u_val),
                        type="primary" if int(plan["use_count"]) == u_val else "secondary",
                        use_container_width=True,
                    )

            bm = calc_bom_metrics(plan, parts_map)
            mgn_ok = bm["margin_pct"] >= bm["target_margin"]
            mgn_col = "#15803d" if mgn_ok else "#dc2626"
            mgn_bg = "#f0fdf4" if mgn_ok else "#fef2f2"
            mgn_bd = "#86efac" if mgn_ok else "#fca5a5"

            bom_kpi_html = "".join([
                '<div style="display:flex; flex-wrap:wrap; gap:8px; margin:10px 0 8px 0;">',
                '<div style="flex:1; min-width:165px; background:#f8fafc; border:2px solid #cbd5e1; border-radius:8px; padding:9px 11px;">',
                '<div style="font-size:11px; color:#475569; font-weight:800;">💰 1個 部材総原価（1回あたり）</div>',
                f'<div style="font-size:22px; font-weight:900; color:#0f172a;">¥{bm["unit_cost_total"]:,.1f}</div>',
                f'<div style="font-size:11px; color:#64748b;">1回原価 ¥{bm["cost_per_use"]:,.1f} ／ {bm["use_count"]}回分</div>',
                '</div>',
                '<div style="flex:1; min-width:165px; background:#f0f9ff; border:2px solid #7dd3fc; border-radius:8px; padding:9px 11px;">',
                '<div style="font-size:11px; color:#0369a1; font-weight:800;">💴 1個 想定下代（税別）</div>',
                f'<div style="font-size:22px; font-weight:900; color:#0c4a6e;">¥{bm["sell_price"]:,}</div>',
                f'<div style="font-size:11px; color:#0369a1;">1回売価 ¥{bm["sell_per_use"]:,.1f}（推奨 ¥{bm["recommended_sell_price"]:,}）</div>',
                '</div>',
                f'<div style="flex:1; min-width:165px; background:{mgn_bg}; border:2px solid {mgn_bd}; border-radius:8px; padding:9px 11px;">',
                f'<div style="font-size:11px; color:{mgn_col}; font-weight:800;">📈 1個 粗利 ／ 粗利率（目標{bm["target_margin"]}%）</div>',
                f'<div style="font-size:22px; font-weight:900; color:{mgn_col};">¥{bm["profit_int"]:,}（{bm["margin_pct"]:.1f}%）</div>',
                f'<div style="font-size:11px; color:{mgn_col}; font-weight:700;">{"✅ 目標粗利クリア" if mgn_ok else "🚨 目標粗利未達（部材見直しor値上げ）"}</div>',
                '</div>',
                '<div style="flex:1; min-width:170px; background:#fffbeb; border:2px solid #fde68a; border-radius:8px; padding:9px 11px;">',
                f'<div style="font-size:11px; color:#92400e; font-weight:800;">📦 ロット {bm["lot_qty"]:,}個 合計採算</div>',
                f'<div style="font-size:18px; font-weight:900; color:#92400e;">粗利 ¥{bm["lot_profit_total"]:,}</div>',
                f'<div style="font-size:11px; color:#92400e;">売上 ¥{bm["lot_sales_total"]:,} ／ 原価 ¥{bm["lot_cost_total"]:,}</div>',
                '</div>',
                '</div>',
            ])
            st.markdown(bom_kpi_html, unsafe_allow_html=True)

            # セット組みパズルへの1クリック連携ボタンバー
            lk1, lk2 = st.columns([1.3, 1.3])
            with lk1:
                if st.button("🎒 この自作商品をセットパズルのカタログへ登録", type="primary", use_container_width=True, key=f"bom_send_cat_{plan['id']}"):
                    created_it = _register_bom_to_set_catalog(plan, bm, also_add_to_active_set=False)
                    st.success(f"✅ `{created_it['sku']}`（原価¥{created_it['cost']:,} / 売価¥{created_it['std_price']:,}）を防災セットパズルへ登録しました！")
            with lk2:
                if st.button("🎒＋ 登録して今の防災セットへ1個追加＆移動", use_container_width=True, key=f"bom_send_and_go_{plan['id']}"):
                    _register_bom_to_set_catalog(plan, bm, also_add_to_active_set=True)
                    st.session_state["oem_workspace_tab"] = "set"
                    st.rerun()

            # 現在の部材構成 ＆ 同カテゴリA/B差し替えUI
            st.markdown("##### 🧩 採用部材とA/Bワンクリック差し替え（差額を即表示）")
            for idx_l, pt in enumerate(bm["parts_detail"]):
                same_cat_parts = [p for p in parts_list if p["cat"] == pt["cat"]]
                c_left, c_swap, c_qty, c_del = st.columns([2.1, 1.8, 0.8, 0.45])
                with c_left:
                    auto_badge = (
                        "<span style='background:#fef3c7; color:#92400e; padding:1px 5px; border-radius:4px; font-size:10px; font-weight:700;'>手動数</span>"
                        if pt["is_override"]
                        else f"<span style='background:#e2e8f0; color:#334155; padding:1px 5px; border-radius:4px; font-size:10px;'>{SCALE_MODE_LABELS.get(pt['scale_mode'], '固定')}</span>"
                    )
                    st.markdown(
                        f"**{pt['cat_label']}** {_html.escape(pt['name'])} {auto_badge}<br>"
                        f"<span style='color:#64748b; font-size:11.5px;'>"
                        f"部材単価 <b>¥{pt['unit_cost']:,.1f}</b> × {pt['qty']:,}{pt['unit']} ＝ "
                        f"<b style='color:#0f172a;'>¥{pt['sub_cost']:,.1f}</b> ｜ {_html.escape(pt['spec'])}"
                        f"</span>",
                        unsafe_allow_html=True,
                    )
                with c_swap:
                    if len(same_cat_parts) >= 2:
                        cand_ids = [p["id"] for p in same_cat_parts]
                        cur_idx = cand_ids.index(pt["part_id"]) if pt["part_id"] in cand_ids else 0

                        def _fmt_swap(cid, _line_idx=idx_l, _cur_pid=pt["part_id"]):
                            cp = parts_map[cid]
                            if cid == _cur_pid:
                                return f"現在：{cp['name'][:14]} (¥{cp['unit_cost']:g})"
                            d = simulate_part_swap_delta(plan, parts_map, _line_idx, cid)
                            du = d["delta_unit_cost"]
                            sign = "+" if du > 0 else ""
                            return f"切替：{cp['name'][:12]} ({sign}¥{du:,.0f}/個)"

                        picked_pid = st.selectbox(
                            "部材A/B差し替え",
                            cand_ids,
                            index=cur_idx,
                            format_func=_fmt_swap,
                            label_visibility="collapsed",
                            key=f"bom_swap_{plan['id']}_{idx_l}_{pt['part_id']}",
                        )
                        if picked_pid != pt["part_id"]:
                            plan["lines"][idx_l]["part_id"] = picked_pid
                            st.rerun()
                    else:
                        st.caption("（同区分に代替候補なし）")
                with c_qty:
                    new_q = st.number_input(
                        "数量",
                        min_value=0,
                        max_value=1000,
                        value=int(pt["qty"]),
                        step=1,
                        label_visibility="collapsed",
                        key=f"bom_qty_{plan['id']}_{idx_l}_{plan['use_count']}_{pt['part_id']}",
                    )
                    if int(new_q) != int(pt["qty"]):
                        plan["lines"][idx_l]["qty_override"] = int(new_q)
                        st.rerun()
                with c_del:
                    if st.button("🗑️", key=f"bom_del_{plan['id']}_{idx_l}", use_container_width=True, help="この部材を外す"):
                        plan["lines"].pop(idx_l)
                        st.rerun()

            # 部材を追加するバー
            ad1, ad2 = st.columns([3.0, 1.0])
            with ad1:
                add_pid = _safe_selectbox(
                    "➕ 部材を追加",
                    [p["id"] for p in parts_list],
                    format_func=lambda pid: f"[{PART_CAT_META.get(parts_map[pid]['cat'], ('他',))[0]}] {parts_map[pid]['name']}（¥{parts_map[pid]['unit_cost']:g}/{parts_map[pid]['unit']}・{SCALE_MODE_LABELS.get(parts_map[pid]['scale_mode'], '固定')}）",
                    key=f"bom_add_sel_{plan['id']}",
                )
            with ad2:
                st.write("")
                if st.button("➕ この部材を追加", type="primary", use_container_width=True, key=f"bom_add_btn_{plan['id']}"):
                    plan["lines"].append({"part_id": add_pid, "qty_override": None})
                    st.rerun()

            # 複数案（A案・B案・C案）の社内採算 横並び比較テーブル
            st.markdown("---")
            st.markdown("##### ⚖️ A案・B案・C案 社内採算 ＆ 採用部材 差分比較")
            cmp_rows = []
            for po in bom_plans:
                pm = calc_bom_metrics(po, parts_map)
                cat_txt = {x["cat"]: f"{x['name'].split('（')[0]}(¥{x['unit_cost']:g}×{x['qty']})" for x in pm["parts_detail"]}
                cmp_rows.append({
                    "案名": po["name"],
                    "回数": f"{pm['use_count']}回",
                    "1個原価": f"¥{pm['unit_cost_total']:,.1f}",
                    "1回原価": f"¥{pm['cost_per_use']:,.1f}",
                    "想定下代": f"¥{pm['sell_price']:,}",
                    "1個粗利": f"¥{pm['profit_int']:,}",
                    "粗利率": f"{pm['margin_pct']:.1f}%",
                    "ロット総粗利": f"¥{pm['lot_profit_total']:,} ({pm['lot_qty']:,}個)",
                    "凝固剤": cat_txt.get("coagulant", "—"),
                    "処理袋": cat_txt.get("bag", "—"),
                    "化粧箱": cat_txt.get("box", "—"),
                })
            st.dataframe(pd.DataFrame(cmp_rows), use_container_width=True, hide_index=True)

            # 新しい比較案（D案など）として複製保存
            with st.expander("💾 この部材構成を新しい比較案として複製保存（ローカルJSON保存）", expanded=False):
                s1, s2 = st.columns([2.5, 1.0])
                with s1:
                    new_plan_nm = st.text_input("新しい案名", value=f"カスタム案：防災トイレ{plan['use_count']}回分", key=f"bom_save_nm_{plan['id']}")
                with s2:
                    st.write("")
                    if st.button("💾 新規案として保存", type="primary", use_container_width=True, key="bom_save_new_plan_btn"):
                        nid = f"BOM-CUSTOM-{len(bom_plans) + 1}"
                        bom_plans.append({
                            "id": nid,
                            "name": new_plan_nm.strip() or f"カスタム案{len(bom_plans) + 1}",
                            "product_type": plan.get("product_type", "防災トイレ"),
                            "use_count": int(plan["use_count"]),
                            "price_mode": plan.get("price_mode", "margin_auto"),
                            "sell_price": int(bm["sell_price"]),
                            "target_margin": int(plan["target_margin"]),
                            "lot_qty": int(plan["lot_qty"]),
                            "memo": f"{plan['name']} をベースに作成",
                            "lines": [dict(x) for x in plan["lines"]],
                        })
                        st.session_state["oem_bom_active_id"] = nid
                        save_json_safe(bom_plans_json_path, bom_plans)
                        st.success("✅ 新しい比較案として保存しました！")
                        st.rerun()

            # 🛠️ ダミー部材マスター編集（単価変更・新規部材追加・初期化）
            with st.expander("🛠️ ダミー部材マスターの編集（単価変更・新しい部材の追加・JSON保存）", expanded=False):
                st.caption("実際の仕入先見積が手に入ったら、ここで部材単価を書き換えたり新しい部材を追加して即テストできます。")
                df_parts = pd.DataFrame(parts_list)
                edited_df = st.data_editor(
                    df_parts,
                    use_container_width=True,
                    num_rows="dynamic",
                    column_config={
                        "id": st.column_config.TextColumn("部材ID", required=True),
                        "cat": st.column_config.SelectboxColumn("区分", options=[k for k, *_ in PART_CATEGORIES], required=True),
                        "name": st.column_config.TextColumn("部材名", required=True),
                        "unit_cost": st.column_config.NumberColumn("単価(円)", min_value=0.0, max_value=100000.0, step=1.0, format="%.1f"),
                        "unit": st.column_config.TextColumn("単位"),
                        "scale_mode": st.column_config.SelectboxColumn("数量連動", options=list(SCALE_MODE_LABELS.keys())),
                        "spec": st.column_config.TextColumn("仕様メモ"),
                        "supplier": st.column_config.TextColumn("仕入先(仮)"),
                    },
                    key="bom_parts_editor",
                )
                pe1, pe2 = st.columns(2)
                with pe1:
                    if st.button("💾 部材マスターの変更を反映＆保存", type="primary", use_container_width=True, key="bom_parts_save_btn"):
                        cleaned = []
                        for _, rr in edited_df.iterrows():
                            pid_v = str(rr.get("id", "") or "").strip()
                            nm_v = str(rr.get("name", "") or "").strip()
                            if not pid_v or not nm_v:
                                continue
                            cleaned.append({
                                "id": pid_v,
                                "cat": str(rr.get("cat", "logistics") or "logistics"),
                                "name": nm_v,
                                "unit_cost": float(rr.get("unit_cost", 0.0) or 0.0),
                                "unit": str(rr.get("unit", "個") or "個"),
                                "scale_mode": str(rr.get("scale_mode", "fixed") or "fixed"),
                                "spec": str(rr.get("spec", "") or ""),
                                "supplier": str(rr.get("supplier", "") or ""),
                            })
                        if cleaned:
                            st.session_state["oem_parts_master"] = cleaned
                            save_json_safe(parts_json_path, cleaned)
                            st.success(f"✅ 部材マスター（{len(cleaned)}件）を反映・保存しました！")
                            st.rerun()
                with pe2:
                    if st.button("♻️ ダミー部材マスターを初期値に戻す", use_container_width=True, key="bom_parts_reset_btn"):
                        st.session_state["oem_parts_master"] = [dict(p) for p in DEFAULT_DUMMY_PARTS]
                        st.session_state["oem_bom_plans"] = [{**p, "lines": [dict(x) for x in p["lines"]]} for p in DEFAULT_BOM_PLANS]
                        st.session_state["oem_bom_active_id"] = st.session_state["oem_bom_plans"][0]["id"]
                        save_json_safe(parts_json_path, st.session_state["oem_parts_master"])
                        save_json_safe(bom_plans_json_path, st.session_state["oem_bom_plans"])
                        st.rerun()


    # ==========================================================
    # 6. メイン描画ディスパッチ
    # ==========================================================
    with wrap:
        if st.session_state["oem_workspace_tab"] == "set":
            render_set_puzzle_workspace()
        else:
            render_parts_bom_workspace()


if __name__ == '__main__':
    main()
