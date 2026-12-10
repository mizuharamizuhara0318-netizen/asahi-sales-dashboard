# -*- coding: utf-8 -*-
"""
次回値上げ・価格改定シミュレータービュー
(app.py から Step 3-6 として分離)
"""
from datetime import datetime
import glob
import json
import math
import os
import re
import time

import pandas as pd
import streamlit as st

from core.normalizers import clean_num, clean_code_str
from exports.excel_export import generate_excel_bytes


REV_RANKS = [
    "新最低下代(1.0倍)", "1.05倍", "1.07倍", "1.1倍", "1.15倍",
    "1.2倍", "1.25倍", "1.3倍", "1.35倍", "1.4倍",
    "1.45倍", "1.5倍", "0.9倍", "先方単価/手動",
]

REV_RANK_MULTS = {
    "新最低下代(1.0倍)": 1.00, "1.05倍": 1.05, "1.07倍": 1.07, "1.1倍": 1.10, "1.15倍": 1.15,
    "1.2倍": 1.20, "1.25倍": 1.25, "1.3倍": 1.30, "1.35倍": 1.35, "1.4倍": 1.40,
    "1.45倍": 1.45, "1.5倍": 1.50, "0.9倍": 0.90,
}


def _round_10(val):
    try:
        return int(round(float(val) / 10.0) * 10)
    except Exception:
        return 0


def _roundup_100(val):
    try:
        v = float(val)
        return int(math.ceil(v / 100.0) * 100) if v > 0 else 0
    except Exception:
        return 0


def _default_extract_jan_13digits(val):
    if val is None:
        return ""
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    m = re.search(r"(49\d{11}|45\d{11}|\d{13})", s)
    return m.group(1) if m else ""


def _calc_rank_sell_price(v_min, rank_name, rank_mults=None):
    """V:新最低下代 × ランク倍率から販売価格を算出（該当倍率なしは None）"""
    mults = REV_RANK_MULTS if rank_mults is None else rank_mults
    mult = mults.get(rank_name)
    if mult is None:
        return None
    v_base = float(clean_num(v_min))
    return float(int(round(v_base * mult))) if mult != 1.0 else round(v_base, 1)


def _calc_price_revision_row_metrics(r_cost, s_cur, sell_p, m_num):
    """横一列テーブル1行分の T・U・W・X・Y・Z・AA・AB 指標を算出する純粋関数"""
    r_cost_f = float(clean_num(r_cost))
    s_cur_f = float(clean_num(s_cur))
    sell_p_f = float(clean_num(sell_p))
    m_num_i = int(clean_num(m_num))

    t_cur = round(s_cur_f - r_cost_f, 1)
    u_cur_pct = (t_cur / s_cur_f * 100.0) if s_cur_f > 0 else 0.0
    w_rate = (sell_p_f / s_cur_f) if (sell_p_f > 0 and s_cur_f > 0) else 0.0
    new_profit = round(sell_p_f - r_cost_f, 1) if sell_p_f > 0 else 0.0
    x_margin_pct = ((sell_p_f - r_cost_f) / sell_p_f * 100.0) if sell_p_f > 0 else 0.0
    y_kumika = _round_10(sell_p_f / 0.43) if sell_p_f > 0 else 0
    z_jitsubai = _round_10(sell_p_f / 0.45) if sell_p_f > 0 else 0
    aa_tsuhan = _round_10(sell_p_f / 0.40) if sell_p_f > 0 else 0
    ab_teika = _roundup_100(w_rate * m_num_i) if (w_rate > 0 and m_num_i > 0) else 0
    return {
        "t_cur": t_cur,
        "u_cur_pct": u_cur_pct,
        "w_rate": w_rate,
        "new_profit": new_profit,
        "x_margin_pct": x_margin_pct,
        "y_kumika": y_kumika,
        "z_jitsubai": z_jitsubai,
        "aa_tsuhan": aa_tsuhan,
        "ab_teika": ab_teika,
    }


def _parse_price_revision_raw_df(raw_df, extract_jan_fn=None):
    """『AAAa自動見積書原紙』の「商品一覧」シートDataFrameを標準スキーマへ変換する純粋関数"""
    if raw_df is None or raw_df.empty:
        return pd.DataFrame()
    jan_fn = extract_jan_fn or _default_extract_jan_13digits
    rows = []
    for _, r in raw_df.iterrows():
        sku = clean_code_str(r.iloc[0]) if len(r) > 0 else ""
        if not sku:
            continue
        pname = str(r.iloc[1]).strip() if len(r) > 1 and pd.notna(r.iloc[1]) else ""
        jan = jan_fn(r.iloc[6] if len(r) > 6 else "")
        sales_1y = int(clean_num(r.iloc[8])) if len(r) > 8 else 0
        cur_teika = r.iloc[12] if len(r) > 12 else ""
        cur_teika_num = int(clean_num(cur_teika)) if str(cur_teika).strip().lower() != "open" else 0
        cur_teika_str = "open" if str(cur_teika).strip().lower() == "open" else (str(cur_teika_num) if cur_teika_num > 0 else "-")

        cur_kumika = int(clean_num(r.iloc[14])) if len(r) > 14 else 0
        cur_jitsubai = int(clean_num(r.iloc[15])) if len(r) > 15 else 0
        cur_tsuhan = int(clean_num(r.iloc[16])) if len(r) > 16 else 0
        cost_r = int(round(clean_num(r.iloc[17]))) if len(r) > 17 else 0
        cur_min_s = round(clean_num(r.iloc[18]), 1) if len(r) > 18 else 0.0

        v_raw = r.iloc[21] if len(r) > 21 else ""
        v_str = str(v_raw).strip() if pd.notna(v_raw) else ""
        v_num = 0.0
        v_status = "価格改定(数値あり)"
        try:
            v_num = round(float(v_str), 1)
            if v_num <= 0:
                v_status = "未設定"
        except Exception:
            v_num = 0.0
            v_status = v_str if v_str and v_str.lower() != "nan" else "未設定"

        rows.append({
            "A_機種名": sku,
            "B_商品名": pname,
            "G_JAN": jan,
            "I_直近1年販売数": sales_1y,
            "M_現定価": cur_teika_str,
            "M_現定価数値": cur_teika_num,
            "O_現組価": cur_kumika,
            "P_現実売": cur_jitsubai,
            "Q_現通販": cur_tsuhan,
            "R_原価": cost_r,
            "S_最低下代": cur_min_s,
            "V_ステータス区分": v_status,
            "V_元新下代": v_num if v_num > 0 else cur_min_s,
        })
    return pd.DataFrame(rows)


@st.cache_data(show_spinner=False, max_entries=1)
def load_price_revision_master(file_path, file_mtime, _extract_jan_fn=None):
    if not file_path or not os.path.exists(file_path):
        return pd.DataFrame()
    try:
        with pd.ExcelFile(file_path) as xls:
            s_name = next((s for s in xls.sheet_names if "商品一覧" in s), xls.sheet_names[0])
            raw_df = pd.read_excel(xls, sheet_name=s_name)
        return _parse_price_revision_raw_df(raw_df, extract_jan_fn=_extract_jan_fn)
    except Exception:
        return pd.DataFrame()


def _sync_price_revision_master_from_gdrive(ctx, force=False):
    """34MB超の『AAAa自動見積書原紙』Excelは価格改定シミュレーターを開いた時だけオンデマンド同期"""
    BASE_SHARE = ctx["BASE_SHARE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    IS_STAFF_ROLE = ctx["IS_STAFF_ROLE"]
    get_gdrive_service_and_folder = ctx["get_gdrive_service_and_folder"]
    _is_heavy_price_revision_file = ctx["_is_heavy_price_revision_file"]
    _download_gdrive_file_atomic = ctx["_download_gdrive_file_atomic"]
    _atomic_write_json = ctx["_atomic_write_json"]

    if os.path.exists(BASE_SHARE):
        return False
    if IS_STAFF_ROLE and (not force):
        if glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*自動見積書原紙*.xls*")) or glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*AAAa*.xls*")):
            return False
    now_ts = time.time()
    last_ts = float(st.session_state.get("_rev_master_sync_ts", 0.0))
    if (not force) and (now_ts - last_ts < 600):
        return False
    service, folder_id = get_gdrive_service_and_folder(timeout_sec=35)
    if not service or not folder_id:
        return False
    try:
        meta_path = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}
        q = f"'{folder_id}' in parents and trashed = false"
        items = service.files().list(
            q=q, fields="files(id, name, mimeType, modifiedTime, shortcutDetails)", pageSize=300,
            supportsAllDrives=True, includeItemsFromAllDrives=True
        ).execute().get("files", [])
        downloaded = False
        for it in items:
            fn = it.get("name", "")
            if not _is_heavy_price_revision_file(fn) or not fn.lower().endswith((".xlsx", ".xls")):
                continue
            fid = it["id"]
            mtime = it.get("modifiedTime", "")
            dst_p = os.path.join(GDRIVE_SYNC_DIR, fn)
            if force or (not os.path.exists(dst_p)) or local_meta.get(fid) != mtime:
                _download_gdrive_file_atomic(service, fid, dst_p, copy_to_base=False, is_gsheet=False)
                local_meta[fid] = mtime
                downloaded = True
        if downloaded:
            _atomic_write_json(meta_path, local_meta, keep_backups=0)
            st.cache_data.clear()
        st.session_state["_rev_master_sync_ts"] = now_ts
        return downloaded
    except Exception:
        st.session_state["_rev_master_sync_ts"] = now_ts - 480
        return False


def render_price_revision_view(ctx):
    """🚀 次回値上げ・価格改定シミュレーター画面を描画"""
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    member_group_master_dict = ctx["member_group_master_dict"]
    jan_master_dict = ctx["jan_master_dict"]
    member_cust_sku_map = ctx["member_cust_sku_map"]
    cost_master_dict = ctx["cost_master_dict"]
    lotmember_sku_meta_dict = ctx["lotmember_sku_meta_dict"]
    find_file_multidir = ctx["find_file_multidir"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    _extract_jan_13digits = ctx["_extract_jan_13digits"]
    lookup_group_info_by_comp = ctx["lookup_group_info_by_comp"]
    create_lotmember_csv_bytes = ctx["create_lotmember_csv_bytes"]

    st.markdown("#### 🚀 次回値上げ・価格改定シミュレーター（『AAAa自動見積書原紙Ⅱ』連動）")

    _sync_price_revision_master_from_gdrive(ctx, force=False)
    rev_path, rev_mtime = find_file_multidir("*自動見積書原紙*.xls*")
    if not rev_path:
        rev_path, rev_mtime = find_file_multidir("*AAAa*.xls*")

    col_up_rev, col_up_client = st.columns(2)
    with col_up_rev:
        up_rev_excel = st.file_uploader("📂 ①『AAAa自動見積書原紙Ⅱ』Excelを登録・更新（1回入れれば自動保存されます）", type=["xlsx", "xls"], key="up_rev_master_xlsx")
        if up_rev_excel:
            save_rev_p = os.path.join(GDRIVE_SYNC_DIR, "AAAa自動見積書原紙Ⅱ 第２弾 9.xlsx")
            with open(save_rev_p, "wb") as f_out:
                f_out.write(up_rev_excel.getbuffer())
            upload_file_to_gdrive(save_rev_p, "AAAa自動見積書原紙Ⅱ 第２弾 9.xlsx")
            st.cache_data.clear()
            st.success("✅ 原紙Excelを保存・同期しました！")
            st.rerun()

    rev_df = load_price_revision_master(rev_path, rev_mtime, _extract_jan_fn=_extract_jan_13digits)
    if rev_df.empty:
        st.warning("⚠️ 『AAAa自動見積書原紙Ⅱ 第２弾 9.xlsx』がまだ検出されていません。上の①の枠にドラッグ＆ドロップするか、Googleドライブの「売上ダッシュボード」フォルダに入れてください。")
        st.stop()

    # 得意先（登録会社）選択 ＆ グループ連番・加盟店コード連動
    grp_comp_list = ["（会社を選択しない・原紙の最低下代を表示）"] + [k for k in member_group_master_dict.keys() if not re.search(r'^\s*$', str(k))]
    c_comp1, c_comp2, c_comp3, c_comp4 = st.columns([2.2, 0.9, 0.9, 1.2])
    with c_comp1:
        sel_rev_comp = st.selectbox("🏢 対象の登録会社を選択（選択すると現在の自社登録単価を呼び出します）", grp_comp_list, index=0, key="rev_comp_sel")
    grp_info_rev = lookup_group_info_by_comp(sel_rev_comp, member_group_master_dict) if sel_rev_comp != grp_comp_list[0] else {"group_no": "", "member_code": ""}
    with c_comp2:
        rev_grp_no = st.text_input("F列：グループ連番", value=grp_info_rev.get("group_no", ""), key=f"rev_gno_{sel_rev_comp}")
    with c_comp3:
        rev_mem_cd = st.text_input("G列：加盟店コード", value=grp_info_rev.get("member_code", ""), key=f"rev_mcd_{sel_rev_comp}")
    with c_comp4:
        show_extra_cols = st.checkbox("📋 I・M・O・P・Q列（販売数/現定価/現組価/現実売/現通販）も表示", value=False)

    # 先方（相手会社）の単価データExcel取込（商品番号・JAN・価格・加盟店コード）
    client_jan_price_map = {}
    client_sku_price_map = {}
    client_mem_cd_detected = ""
    with col_up_client:
        up_client_excel = st.file_uploader("📥 ② 相手会社の単価データExcelを取込（商品番号・JAN・価格・加盟店コード ➔ 販売価格＆現在単価へ反映）", type=["xlsx", "xls", "csv"], key="up_client_price_file")
        if up_client_excel:
            try:
                if up_client_excel.name.lower().endswith(".csv"):
                    c_df = pd.read_csv(up_client_excel, encoding="cp932", encoding_errors="replace")
                else:
                    c_df = pd.read_excel(up_client_excel)
                col_jan_c = next((c for c in c_df.columns if any(k in str(c).upper() for k in ["JAN", "ＪＡＮ", "カタログ"])), None)
                col_sku_c = next((c for c in c_df.columns if any(k in str(c).upper() for k in ["商品番号", "商品コード", "品番", "機種", "SKU"])), None)
                col_prc_c = next((c for c in c_df.columns if any(k in str(c) for k in ["価格", "単価", "下代", "売価", "納入"])), None)
                col_mcd_c = next((c for c in c_df.columns if any(k in str(c) for k in ["加盟店", "コード", "取引先"])), None)

                for _, r_c in c_df.iterrows():
                    p_val = clean_num(r_c[col_prc_c]) if col_prc_c else 0
                    if p_val <= 0:
                        continue
                    if col_jan_c and pd.notna(r_c[col_jan_c]):
                        j_s = _extract_jan_13digits(r_c[col_jan_c])
                        if j_s:
                            client_jan_price_map[j_s] = p_val
                    if col_sku_c and pd.notna(r_c[col_sku_c]):
                        s_s = clean_code_str(r_c[col_sku_c])
                        if s_s:
                            client_sku_price_map[s_s] = p_val
                    if col_mcd_c and pd.notna(r_c[col_mcd_c]) and not client_mem_cd_detected:
                        client_mem_cd_detected = clean_code_str(r_c[col_mcd_c])
                if client_mem_cd_detected and not rev_mem_cd:
                    rev_mem_cd = client_mem_cd_detected
                st.success(f"✅ 先方単価データ取込完了：JAN照合 {len(client_jan_price_map)}件 / 品番照合 {len(client_sku_price_map)}件（「販売価格」と「S:現最低下代」に反映しました）")
            except Exception as e:
                st.error(f"先方データ読込エラー: {e}")

    # フィルター＆ランク一括設定バー
    f_c1, f_c2, f_c3 = st.columns([1.7, 1.9, 1.4])
    all_v_statuses = sorted(rev_df["V_ステータス区分"].unique().tolist())
    with f_c1:
        v_filter_mode = st.radio(
            "🎯 V列（値上げ区分）フィルター",
            ["💰 価格改定対象（V列に数値あり）のみ", "📌 価格以外のステータス（見送り・廃番・据置等）のみ", "📋 すべて表示"],
            horizontal=False,
            key="rev_v_filter_mode"
        )
    with f_c2:
        if v_filter_mode.startswith("📌"):
            non_num_statuses = [s for s in all_v_statuses if s != "価格改定(数値あり)"]
            sel_v_sub = st.multiselect("🔍 絞り込むV列ステータス（複数選択可）", non_num_statuses, default=non_num_statuses)
        else:
            sel_v_sub = all_v_statuses
        kw_rev_sku = st.text_input("🔍 商品番号（A列）・商品名（B列）・JANで検索（カンマ・スペース区切りで複数指定可）", placeholder="例: ARO-4101, ABA-507, ABO-2907...")
    with f_c3:
        only_client_matched = st.checkbox("📥 取込した相手会社の単価データにある商品だけ表示", value=bool(client_jan_price_map or client_sku_price_map))

    # セッションステート管理（横一列テーブルのリアルタイム再計算用）
    client_sig = f"{len(client_jan_price_map)}_{len(client_sku_price_map)}"
    filter_sig = f"{sel_rev_comp}|{v_filter_mode}|{'_'.join(sel_v_sub)}|{kw_rev_sku.strip()}|{only_client_matched}|{client_sig}"
    if st.session_state.get("_rev_filter_sig") != filter_sig or "rev_table_rows" not in st.session_state:
        st.session_state["_rev_filter_sig"] = filter_sig
        st.session_state["rev_editor_ver"] = st.session_state.get("rev_editor_ver", 0) + 1

        work_rev = rev_df.copy()
        if v_filter_mode.startswith("💰"):
            work_rev = work_rev[work_rev["V_ステータス区分"] == "価格改定(数値あり)"]
        elif v_filter_mode.startswith("📌"):
            work_rev = work_rev[work_rev["V_ステータス区分"].isin(sel_v_sub)]

        if kw_rev_sku.strip():
            kws = [k.strip().upper() for k in re.split(r'[,\s、]+', kw_rev_sku.strip()) if k.strip()]
            if kws:
                work_rev = work_rev[work_rev.apply(lambda r: any(k in str(r["A_機種名"]).upper() or k in str(r["B_商品名"]).upper() or k in str(r["G_JAN"]) for k in kws), axis=1)]

        norm_rev_comp = re.sub(r'[\s\u3000\xa0]+', '', sel_rev_comp) if sel_rev_comp != grp_comp_list[0] else ""
        init_rows = []
        for _, r in work_rev.iterrows():
            sku = r["A_機種名"]
            jan = str(r["G_JAN"]).strip() or str(jan_master_dict.get(sku, "")).strip()

            our_reg_price = float(r["S_最低下代"])
            if sel_rev_comp != grp_comp_list[0]:
                if (sel_rev_comp, sku) in member_cust_sku_map:
                    our_reg_price = float(member_cust_sku_map[(sel_rev_comp, sku)])
                elif (norm_rev_comp, sku) in member_cust_sku_map:
                    our_reg_price = float(member_cust_sku_map[(norm_rev_comp, sku)])

            client_price = None
            if jan and jan in client_jan_price_map:
                client_price = float(client_jan_price_map[jan])
            elif sku in client_sku_price_map:
                client_price = float(client_sku_price_map[sku])

            if only_client_matched and client_price is None:
                continue

            price_diff_note = "自社基準"
            effective_s_price = our_reg_price
            v_new_base = float(r["V_元新下代"])

            if client_price is not None and client_price > 0:
                if abs(client_price - our_reg_price) >= 0.5:
                    price_diff_note = f"⚠️先方合わせ(自社:{int(our_reg_price)}→先方:{int(client_price)})"
                else:
                    price_diff_note = "✅先方一致"
                effective_s_price = client_price
                # 先方データ取込時は「販売価格」にも初期値として先方単価をセット
                init_rank = "先方単価/手動"
                init_sell_price = round(client_price, 1)
            else:
                init_rank = "新最低下代(1.0倍)"
                init_sell_price = round(v_new_base, 1)

            cost_r = int(r["R_原価"]) if int(r["R_原価"]) > 0 else int(cost_master_dict.get(sku, 0))

            init_rows.append({
                "選択": False,  # ★ご要望通り初期状態はチェックOFF
                "A_機種名": sku,
                "B_商品名": r["B_商品名"],
                "JANコード": jan,
                "V区分": r["V_ステータス区分"],
                "単価照合": price_diff_note,
                "I_販売数": int(r["I_直近1年販売数"]),
                "M_現定価": r["M_現定価"],
                "M_現定価数値": int(r["M_現定価数値"]),
                "O_現組価": int(r["O_現組価"]),
                "P_現実売": int(r["P_現実売"]),
                "Q_現通販": int(r["Q_現通販"]),
                "R_原価": cost_r,
                "S_現在単価": effective_s_price,
                "V_新最低下代": v_new_base,
                "適用ランク": init_rank,
                "販売価格": init_sell_price
            })
        st.session_state["rev_table_rows"] = init_rows

    if not st.session_state["rev_table_rows"]:
        st.info("条件に一致する商品がありません。フィルター条件を変更してください。")
        st.stop()

    # 一括操作バー（ランク一括変更・全選択・全解除）
    def _apply_bulk_rank_to_rev():
        target_rk = st.session_state.get("rev_bulk_rank_sel", "新最低下代(1.0倍)")
        mult = REV_RANK_MULTS.get(target_rk)
        for row_item in st.session_state["rev_table_rows"]:
            row_item["適用ランク"] = target_rk
            if mult is not None:
                v_base = float(clean_num(row_item["V_新最低下代"]))
                row_item["販売価格"] = float(int(round(v_base * mult))) if mult != 1.0 else round(v_base, 1)
        st.session_state["rev_editor_ver"] = st.session_state.get("rev_editor_ver", 0) + 1

    b_bar1, b_bar2, b_bar3, b_bar4 = st.columns([2.2, 1.0, 1.0, 2.5])
    with b_bar1:
        st.selectbox(
            "🏷️ ランク設定を一括変更（『V:新最低下代 × ランク倍率』で販売価格を一括更新）",
            REV_RANKS,
            index=0,
            key="rev_bulk_rank_sel",
            on_change=_apply_bulk_rank_to_rev
        )
    with b_bar2:
        st.write("")
        if st.button("☑️ 表示商品を全選択", use_container_width=True):
            for r_it in st.session_state["rev_table_rows"]:
                r_it["選択"] = True
            st.session_state["rev_editor_ver"] += 1
            st.rerun()
    with b_bar3:
        st.write("")
        if st.button("⬜ チェックを全解除", use_container_width=True):
            for r_it in st.session_state["rev_table_rows"]:
                r_it["選択"] = False
            st.session_state["rev_editor_ver"] += 1
            st.rerun()
    with b_bar4:
        st.write("")
        st.caption("💡 表の **「販売価格」** を手動入力するか **「適用ランク」** を選ぶと、同じ行の右側の **W〜AB列** が即座に連動計算されます。")

    # 横一列の表示用データフレーム構築（W, X, Y, Z, AA, AB を計算して同じ表に並べる）
    display_rows = []
    for r_it in st.session_state["rev_table_rows"]:
        r_cost = float(clean_num(r_it["R_原価"]))
        s_cur = float(clean_num(r_it["S_現在単価"]))
        v_min = float(clean_num(r_it["V_新最低下代"]))
        sell_p = float(clean_num(r_it["販売価格"]))
        m_num = int(clean_num(r_it["M_現定価数値"]))

        t_cur = round(s_cur - r_cost, 1)
        u_cur_pct = (t_cur / s_cur * 100.0) if s_cur > 0 else 0.0

        # ★「販売価格」を基準に W（値上率）・X（値上げ後利益率）・Y（新組価）・Z（新実売）・AA（新通販）・AB（新定価）をリアルタイム計算
        w_rate = (sell_p / s_cur) if (sell_p > 0 and s_cur > 0) else 0.0
        new_profit = round(sell_p - r_cost, 1) if sell_p > 0 else 0.0
        x_margin_pct = ((sell_p - r_cost) / sell_p * 100.0) if sell_p > 0 else 0.0
        y_kumika = _round_10(sell_p / 0.43) if sell_p > 0 else 0
        z_jitsubai = _round_10(sell_p / 0.45) if sell_p > 0 else 0
        aa_tsuhan = _round_10(sell_p / 0.40) if sell_p > 0 else 0
        ab_teika = _roundup_100(w_rate * m_num) if (w_rate > 0 and m_num > 0) else 0

        d_row = {
            "選択": bool(r_it["選択"]),
            "A_機種名": r_it["A_機種名"],
            "B_商品名": r_it["B_商品名"],
            "JANコード": r_it["JANコード"],
            "V区分": r_it["V区分"],
            "単価照合": r_it["単価照合"],
        }
        if show_extra_cols:
            d_row.update({
                "I_販売数": int(r_it["I_販売数"]),
                "M_現定価": r_it["M_現定価"],
                "O_現組価": int(r_it["O_現組価"]),
                "P_現実売": int(r_it["P_現実売"]),
                "Q_現通販": int(r_it["Q_現通販"]),
            })
        d_row.update({
            "R_原価": int(r_cost),
            "S_現在単価": s_cur,
            "T_現利益額": t_cur,
            "U_現利益率": f"{u_cur_pct:.1f}%",
            "V_新最低下代": v_min,
            "適用ランク": r_it["適用ランク"],
            "販売価格": sell_p,
            "新利益額": new_profit,
            "W_値上率": f"{w_rate*100:.1f}% ({w_rate:.2f}倍)" if w_rate > 0 else "-",
            "X_値上後利益率": f"{x_margin_pct:.1f}%" if sell_p > 0 else "-",
            "Y_新組価": y_kumika,
            "Z_新実売": z_jitsubai,
            "AA_新通販": aa_tsuhan,
            "AB_新定価": str(ab_teika) if ab_teika > 0 else str(r_it["M_現定価"])
        })
        display_rows.append(d_row)

    disp_df = pd.DataFrame(display_rows)

    # 横一列の統合 data_editor
    edited_df = st.data_editor(
        disp_df,
        column_config={
            "選択": st.column_config.CheckboxColumn("出力対象", default=False, width="small"),
            "A_機種名": st.column_config.TextColumn("A:機種名", disabled=True, width="small"),
            "B_商品名": st.column_config.TextColumn("B:商品名", disabled=True, width="medium"),
            "JANコード": st.column_config.TextColumn("G:JAN", disabled=True, width="medium"),
            "V区分": st.column_config.TextColumn("V列区分", disabled=True, width="small"),
            "単価照合": st.column_config.TextColumn("先方照合", disabled=True, width="small"),
            "I_販売数": st.column_config.NumberColumn("I:販売数", disabled=True, format="%d", width="small"),
            "M_現定価": st.column_config.TextColumn("M:現定価", disabled=True, width="small"),
            "O_現組価": st.column_config.NumberColumn("O:現組価", disabled=True, format="¥%d", width="small"),
            "P_現実売": st.column_config.NumberColumn("P:現実売", disabled=True, format="¥%d", width="small"),
            "Q_現通販": st.column_config.NumberColumn("Q:現通販", disabled=True, format="¥%d", width="small"),
            "R_原価": st.column_config.NumberColumn("R:原価", format="¥%d", width="small"),
            "S_現在単価": st.column_config.NumberColumn("S:ロット単価", format="¥%.1f", width="small"),
            "T_現利益額": st.column_config.NumberColumn("T:利益額", disabled=True, format="¥%.1f", width="small"),
            "U_現利益率": st.column_config.TextColumn("U:利益率", disabled=True, width="small"),
            "V_新最低下代": st.column_config.NumberColumn("V:新最低下代", min_value=0.0, step=1.0, format="¥%.1f", width="small"),
            "適用ランク": st.column_config.SelectboxColumn("🏷️ ランク(▼)", options=REV_RANKS, width="medium"),
            "販売価格": st.column_config.NumberColumn("✏️ 販売価格", min_value=0.0, step=1.0, format="¥%.1f", width="medium"),
            "新利益額": st.column_config.NumberColumn("新利益額", disabled=True, format="¥%.1f", width="small"),
            "W_値上率": st.column_config.TextColumn("W:値上率", disabled=True, width="small"),
            "X_値上後利益率": st.column_config.TextColumn("X:値上後利益率", disabled=True, width="small"),
            "Y_新組価": st.column_config.NumberColumn("Y:新組価(0.43)", disabled=True, format="¥%d", width="small"),
            "Z_新実売": st.column_config.NumberColumn("Z:新実売(0.45)", disabled=True, format="¥%d", width="small"),
            "AA_新通販": st.column_config.NumberColumn("AA:新通販(0.4)", disabled=True, format="¥%d", width="small"),
            "AB_新定価": st.column_config.TextColumn("AB:新定価", disabled=True, width="small")
        },
        use_container_width=True,
        hide_index=True,
        height=min(620, 75 + len(disp_df) * 36),
        key=f"rev_unified_editor_{st.session_state.get('rev_editor_ver', 0)}"
    )

    # 編集内容の検知とリアルタイム連動（ランク変更時は 新最低下代×ランク倍率、販売価格の手動変更時はそのまま反映）
    needs_rev_rerun = False
    for idx, r_ed in edited_df.iterrows():
        prev = st.session_state["rev_table_rows"][idx]
        new_sel = bool(r_ed["選択"])
        new_r_cost = int(clean_num(r_ed["R_原価"]))
        new_s_cur = float(clean_num(r_ed["S_現在単価"]))
        new_v_min = float(clean_num(r_ed["V_新最低下代"]))
        new_rank = str(r_ed["適用ランク"])
        new_sell_p = float(clean_num(r_ed["販売価格"]))

        if new_sel != prev["選択"]:
            prev["選択"] = new_sel

        # 1) 適用ランクが変更された場合 ➔ V:新最低下代 × ランク倍率 で販売価格を自動更新
        if new_rank != prev["適用ランク"]:
            prev["適用ランク"] = new_rank
            mult = REV_RANK_MULTS.get(new_rank)
            if mult is not None:
                prev["販売価格"] = float(int(round(new_v_min * mult))) if mult != 1.0 else round(new_v_min, 1)
            needs_rev_rerun = True
        # 2) V:新最低下代が変更された場合 ➔ 現在のランク倍率を掛けて販売価格も連動更新
        elif abs(new_v_min - prev["V_新最低下代"]) > 0.01:
            prev["V_新最低下代"] = new_v_min
            mult = REV_RANK_MULTS.get(new_rank)
            if mult is not None:
                prev["販売価格"] = float(int(round(new_v_min * mult))) if mult != 1.0 else round(new_v_min, 1)
            needs_rev_rerun = True
        # 3) 販売価格が直接手動で書き換えられた場合 ➔ ランク表示を「先方単価/手動」にして販売価格を反映
        elif abs(new_sell_p - prev["販売価格"]) > 0.01:
            prev["販売価格"] = new_sell_p
            prev["適用ランク"] = "先方単価/手動"
            needs_rev_rerun = True

        if new_r_cost != prev["R_原価"] or abs(new_s_cur - prev["S_現在単価"]) > 0.01:
            prev["R_原価"] = new_r_cost
            prev["S_現在単価"] = new_s_cur
            needs_rev_rerun = True

    if needs_rev_rerun:
        st.session_state["rev_editor_ver"] += 1
        st.rerun()

    # チェックされた商品の集計と出力ボタン
    checked_df = edited_df[edited_df["選択"]].copy()
    st.markdown(f"""
    <div class="total-card" style="margin-top:8px;">
        <b>表示件数:</b> {len(edited_df):,} 品目 &nbsp;|&nbsp;
        <b>☑️ 出力対象チェック数:</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">{len(checked_df):,} 品目</span>
        <span style="font-size:12px; color:#475569;">（※左端の「出力対象」にチェックを入れた商品だけがCSV・Excel・見積書に出力されます）</span>
    </div>
    """, unsafe_allow_html=True)

    if not checked_df.empty:
        lot_items_for_csv = [
            {
                "商品コード": r["A_機種名"],
                "商品名": r["B_商品名"],
                "登録区分": "更新 (u)",
                "登録単価": int(round(clean_num(r["販売価格"])))
            }
            for _, r in checked_df.iterrows() if clean_num(r["販売価格"]) > 0
        ]
        dl_b1, dl_b2, dl_b3 = st.columns(3)
        with dl_b1:
            st.download_button(
                label=f"🏷️ ① チェックした {len(lot_items_for_csv)}件 を item_class_lotmember.csv 出力",
                data=create_lotmember_csv_bytes(lot_items_for_csv, rev_grp_no, rev_mem_cd, lotmember_sku_meta_dict, default_ctrl="u"),
                file_name="item_class_lotmember.csv",
                mime="text/csv",
                type="primary",
                use_container_width=True
            )
        with dl_b2:
            comp_prefix = sel_rev_comp if sel_rev_comp != grp_comp_list[0] else "価格改定一覧"
            st.download_button(
                label=f"📥 ② チェックした {len(checked_df)}件 の価格改定表（Excel）をDL",
                data=generate_excel_bytes(checked_df.drop(columns=["選択"]), "価格改定見積一覧"),
                file_name=f"価格改定見積表_{comp_prefix}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with dl_b3:
            if st.button(f"💾 ③ チェックした {len(checked_df)}件 を簡易見積シミュレーターへ送る（PDF/角印Excel/保存）", use_container_width=True):
                est_staff_cur = st.session_state.get("est_staff_selector_box_v3", "水原")
                k_items_target = f"quotation_items_{est_staff_cur}"
                k_ver_target = f"editor_version_{est_staff_cur}"
                transferred_items = []
                for _, r in checked_df.iterrows():
                    sell_p_int = int(round(clean_num(r["販売価格"])))
                    r_c = int(clean_num(r["R_原価"]))
                    if sell_p_int <= 0:
                        continue
                    transferred_items.append({
                        "選択": False,
                        "商品コード": r["A_機種名"],
                        "商品名": r["B_商品名"],
                        "JANコード": r["JANコード"],
                        "最低下代": int(round(clean_num(r["V_新最低下代"]))),
                        "適用ランク": r["適用ランク"],
                        "数量": 1,
                        "見積単価": sell_p_int,
                        "合計金額": sell_p_int,
                        "単価原価": r_c,
                        "粗利額": sell_p_int - r_c,
                        "粗利率": f"{((sell_p_int - r_c) / sell_p_int * 100):.1f}%" if sell_p_int > 0 else "-"
                    })
                st.session_state[k_items_target] = transferred_items
                st.session_state[k_ver_target] = st.session_state.get(k_ver_target, 0) + 1
                if sel_rev_comp != grp_comp_list[0]:
                    st.session_state[f"in_cust_comp_{est_staff_cur}"] = sel_rev_comp
                    st.session_state[f"sel_cust_choice_{est_staff_cur}"] = sel_rev_comp
                st.success("✅ 簡易見積＆利益シミュレーターに選択した明細をセットしました！表示モードを『🧮 簡易見積＆利益シミュレーター』に切り替えると、角印付きExcel・PDF見積書の出力と保存が行えます。")
    st.stop()