# -*- coding: utf-8 -*-
"""
簡易見積＆利益シミュレーター（＋加盟店価格登録CSV作成）ビュー
(app.py から Step 3-8 として分離)
"""
import base64
from datetime import datetime, timedelta
import io
import json
import math
import re

import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from core.inventory_calc import evaluate_four_source_freshness
from core.normalizers import STAFF_MAP, _now_jst_safe, clean_num
from views.chat_datagen_panels import (
    _apply_customer_info_to_quote_state,
    render_clearance_and_proposal_studio,
    render_lotmember_excel_import_panel,
    render_lotmember_natural_input_bar,
    render_parent_sku_color_replace_panel,
    render_quote_copilot_assistant_panel,
    render_quote_excel_import_panel,
    render_quote_natural_input_bar,
    render_unregistered_99999_price_guide,
)


EST_UNREGISTERED_LABEL = "登録無し"
EST_UNREGISTERED_PRICE = 99999
EST_MANUAL_LABEL = "手動入力"
EST_AUTO_BULK_LABEL = "🔄 自動判定（ロット＞ランク）"
EST_EXCLUDED_SKUS = frozenset({"ABA-40", "ABA-507"})
STANDARD_RANKS = [
    "ロット単価", EST_UNREGISTERED_LABEL, EST_MANUAL_LABEL,
    "1.05倍", "1.07倍", "1.1倍", "1.15倍", "1.2倍", "1.25倍",
    "1.3倍", "1.35倍", "1.4倍", "1.45倍", "1.5倍", "0.9倍",
]
BULK_RANK_OPTIONS = [EST_AUTO_BULK_LABEL] + [r for r in STANDARD_RANKS if r != EST_MANUAL_LABEL]


def format_quote_address_expander_label(cust_comp, selected_opt_key="", cust_lookup=None):
    """宛先・お届け先 st.expander 用の動的ラベルを返す純粋関数（拠点名がある場合は会社名＋拠点名を表示）"""
    comp_clean = str(cust_comp or "").strip()
    opt_s = str(selected_opt_key or "").strip()
    if opt_s and opt_s != "（手動入力）" and isinstance(cust_lookup, dict) and opt_s in cust_lookup:
        rc = cust_lookup[opt_s] or {}
        raw_cn = str(rc.get("_raw_comp_name") or comp_clean or opt_s).strip()
        base_cn = str(rc.get("_base_comp_name") or "").strip()
        br_nm = str(rc.get("_branch_name") or "").strip()
        # ユーザーが宛先会社名を別名へ手書き変更していない場合、拠点名がひと目で分かる表示にする
        if not comp_clean or comp_clean in (raw_cn, opt_s, f"{raw_cn} {br_nm}".strip()):
            if "｜" in opt_s:
                return f"📮 宛先・お届け先（{opt_s}）"
            if br_nm and base_cn and br_nm not in raw_cn:
                return f"📮 宛先・お届け先（{base_cn}｜{br_nm}）"
            if br_nm and base_cn and raw_cn != f"{base_cn}（{br_nm}）" and raw_cn != f"{base_cn}({br_nm})":
                return f"📮 宛先・お届け先（{base_cn}｜{br_nm}）"
            return f"📮 宛先・お届け先（{raw_cn}）"
    if comp_clean:
        return f"📮 宛先・お届け先（{comp_clean}）"
    return "📮 宛先・お届け先を確認・編集（未入力）"


def format_inventory_freshness_badge(inv_files_meta, b2b_cache_dict=None, now_dt=None):
    """ステータス帯用に在庫データ（ロジザード／B2B）の最終更新日時を簡潔に整形する純粋関数"""
    try:
        meta = inv_files_meta if isinstance(inv_files_meta, dict) else {}
        b2b = b2b_cache_dict if isinstance(b2b_cache_dict, dict) else {}
        fresh = evaluate_four_source_freshness(
            aoyama_ts=meta.get("aoyama_ts"),
            nagoya_ts=meta.get("nagoya_ts"),
            b2b_updated_at=b2b.get("updated_at"),
            kakuho_ts=meta.get("kakuho_ts"),
            hacchu_ts=meta.get("hacchu_ts"),
            now_dt=now_dt,
        )
        anchor_dt = fresh.get("anchor_dt")
        b2b_str = str((fresh.get("sources") or {}).get("B2B受注キャッシュ", "未取得") or "未取得")
        has_b2b = bool(b2b_str and b2b_str != "未取得")
        if anchor_dt is not None:
            logi_str = anchor_dt.strftime("%m/%d %H:%M")
            if has_b2b:
                b2b_disp = b2b_str[6:] if len(b2b_str) >= 11 and b2b_str[:5] == logi_str[:5] else b2b_str
                return f"在庫更新: **{logi_str}** (B2B {b2b_disp})"
            return f"在庫更新: **{logi_str}**"
        if has_b2b:
            return f"在庫更新: **{b2b_str}** (B2B)"
    except Exception:
        pass
    return "在庫更新: 未取得"


def build_simulator_master_maps(
    df,
    jan_title_dict,
    cost_master_dict,
    jan_master_dict,
    member_default_min_map,
    lotmember_sku_meta_dict,
):
    """見積シミュレーター用の商品名マップと候補SKU一覧（親品番候補除外）を構築する純粋関数"""
    code_to_name_map = (
        df.dropna(subset=["商品コード", "商品名"])
        .drop_duplicates(subset=["商品コード"])
        .set_index("商品コード")["商品名"]
        .to_dict()
        if (df is not None and not df.empty) else {}
    )
    for k_t, v_t in (jan_title_dict or {}).items():
        sk_trim = str(k_t).strip()
        if v_t and str(v_t).strip() not in ("", "nan"):
            code_to_name_map[sk_trim] = str(v_t).strip()

    all_code_set = set()
    for d_src in (code_to_name_map, cost_master_dict, jan_master_dict, jan_title_dict, member_default_min_map, lotmember_sku_meta_dict):
        if d_src:
            for c in d_src.keys():
                s = str(c).strip()
                if s:
                    all_code_set.add(s)
    for _ex_sku in EST_EXCLUDED_SKUS:
        all_code_set.discard(_ex_sku)
    all_code_set.discard("")
    raw_calc_codes = sorted(all_code_set)

    valid_real_skus = (
        set((jan_master_dict or {}).keys())
        | set((cost_master_dict or {}).keys())
        | set((member_default_min_map or {}).keys())
        | set((lotmember_sku_meta_dict or {}).keys())
    )
    all_calc_codes = []
    n_rc = len(raw_calc_codes)
    for idx_c, c in enumerate(raw_calc_codes):
        if c not in valid_real_skus and idx_c + 1 < n_rc and raw_calc_codes[idx_c + 1].startswith(c):
            continue
        all_calc_codes.append(c)
    return code_to_name_map, all_calc_codes


@st.cache_resource(show_spinner=False, max_entries=1)
def _build_simulator_master_cache(
    df_len, master_mtime, _df, _jan_title_dict, _cost_master_dict, _jan_master_dict, _member_default_min_map, _lotmember_sku_meta_dict
):
    return build_simulator_master_maps(
        _df, _jan_title_dict, _cost_master_dict, _jan_master_dict, _member_default_min_map, _lotmember_sku_meta_dict
    )


@st.cache_data(show_spinner=False, max_entries=1)
def _encode_hanko_b64_cached(h_bytes):
    return base64.b64encode(h_bytes).decode("utf-8") if h_bytes else ""


def _iter_comp_lookup_keys(cust_comp_name):
    """『会社名｜拠点名（住所／コード:XXXX）』等の選択キーから、拠点キー優先→元会社名の順で照合候補キー列を返す"""
    c_raw = str(cust_comp_name or "").strip()
    if not c_raw:
        return []
    out = [c_raw]
    # 末尾の一意化括弧（例：『（兵庫県神戸市／コード:127400）』）を除去した候補
    c_no_disamb = re.sub(r'（[^）]*コード:[^）]*）\s*$', '', c_raw).strip()
    if c_no_disamb and c_no_disamb not in out:
        out.append(c_no_disamb)
    if "｜" in c_no_disamb:
        p0, p1 = [x.strip() for x in c_no_disamb.split("｜", 1)]
        if p0 and p1:
            for joined in (f"{p0} {p1}", f"{p0}　{p1}", f"{p0}（{p1}）", f"{p0}({p1})", f"{p0}{p1}"):
                if joined not in out:
                    out.append(joined)
        if p0 and p0 not in out:
            out.append(p0)
    return out


def resolve_customer_rank_for_comp(cust_comp_name, est_cust_rank_map, norm_comp_fn):
    if not est_cust_rank_map:
        return ""
    for cand in _iter_comp_lookup_keys(cust_comp_name):
        if cand in est_cust_rank_map:
            return est_cust_rank_map[cand]
        c_norm = norm_comp_fn(cand) if norm_comp_fn else cand
        if c_norm and c_norm in est_cust_rank_map:
            return est_cust_rank_map[c_norm]
    return ""


def resolve_lot_price_for_comp_sku(cust_comp_name, sku, member_cust_sku_map, norm_comp_fn):
    if not sku or not member_cust_sku_map:
        return 0
    for cand in _iter_comp_lookup_keys(cust_comp_name):
        p = member_cust_sku_map.get((cand, sku), 0)
        if p > 0:
            return int(p)
        c_nosp = re.sub(r'[\s\u3000\xa0]+', '', cand)
        if c_nosp:
            p = member_cust_sku_map.get((c_nosp, sku), 0)
            if p > 0:
                return int(p)
        c_nfkc = norm_comp_fn(cand) if norm_comp_fn else ""
        if c_nfkc:
            p = member_cust_sku_map.get((c_nfkc, sku), 0)
            if p > 0:
                return int(p)
    return 0


def resolve_rank_price_for_sku(sku, rank_label, min_p, rank_price_master_map, rank_multipliers, normalize_rank_fn):
    rk = normalize_rank_fn(rank_label)
    if not rk:
        return 0
    reg_p = int(rank_price_master_map.get((sku, rk), 0) or 0)
    if reg_p > 0:
        return reg_p
    mult = rank_multipliers.get(rk)
    if mult and min_p > 0:
        return int(round(min_p * mult))
    return 0


def resolve_sku_details(
    sku_code,
    rank_selection="AUTO",
    cust_comp_name="",
    *,
    jan_title_dict,
    code_to_name_map,
    jan_master_dict,
    cost_master_dict,
    member_default_min_map,
    member_cust_sku_map,
    est_cust_rank_map,
    rank_price_master_map,
    rank_multipliers,
    norm_comp_fn,
    normalize_rank_fn,
):
    """
    価格優先ルール：
      1) order_r（マスター）.xlsx『加盟店価格』のロット単価（最優先）
      2) 『注文者会社名』の加盟店ランクに基づくランク価格
      3) どちらも登録がない場合は 適用ランク='登録無し'・見積単価=99,999
    """
    s_trim = str(sku_code).strip()
    matched_key = s_trim
    if s_trim not in jan_title_dict and s_trim not in cost_master_dict and s_trim not in member_default_min_map:
        for k in jan_title_dict.keys():
            ks = str(k).strip()
            if ks.startswith(s_trim) or s_trim in ks:
                matched_key = ks
                break
    p_name = jan_title_dict.get(matched_key, "")
    if not p_name or p_name in ("nan", matched_key):
        p_name = code_to_name_map.get(matched_key, s_trim)
    p_jan = jan_master_dict.get(matched_key, "")
    p_cost = int(cost_master_dict.get(matched_key, 0.0))
    min_p = int(member_default_min_map.get(matched_key, 0) or 0)
    comp_lot_p = resolve_lot_price_for_comp_sku(cust_comp_name, matched_key, member_cust_sku_map, norm_comp_fn)
    cust_rank = resolve_customer_rank_for_comp(cust_comp_name, est_cust_rank_map, norm_comp_fn)

    clean_r = str(rank_selection).strip() if rank_selection is not None else ""
    if clean_r in ("", "None", "AUTO", EST_AUTO_BULK_LABEL):
        if comp_lot_p > 0:
            return p_name, p_jan, comp_lot_p, p_cost, min_p, "ロット単価"
        if cust_rank:
            rk_p = resolve_rank_price_for_sku(matched_key, cust_rank, min_p, rank_price_master_map, rank_multipliers, normalize_rank_fn)
            if rk_p > 0:
                return p_name, p_jan, rk_p, p_cost, min_p, cust_rank
        return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

    if clean_r == "ロット単価":
        if comp_lot_p > 0:
            return p_name, p_jan, comp_lot_p, p_cost, min_p, "ロット単価"
        return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

    if clean_r == EST_UNREGISTERED_LABEL:
        return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

    if clean_r == EST_MANUAL_LABEL:
        return p_name, p_jan, 0, p_cost, min_p, EST_MANUAL_LABEL

    if clean_r in rank_multipliers:
        rk_p = resolve_rank_price_for_sku(matched_key, clean_r, min_p, rank_price_master_map, rank_multipliers, normalize_rank_fn)
        if rk_p > 0:
            return p_name, p_jan, rk_p, p_cost, min_p, clean_r
        return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL

    return p_name, p_jan, EST_UNREGISTERED_PRICE, p_cost, min_p, EST_UNREGISTERED_LABEL


def generate_quote_excel_bytes(df_calc, quote_meta, hanko_bytes=None):
    """角印付き御見積書Excel (.xlsx) を生成する純粋関数"""
    q_cust_post = quote_meta.get("q_cust_post", "")
    q_cust_addr = quote_meta.get("q_cust_addr", "")
    q_cust_comp = quote_meta.get("q_cust_comp", "")
    q_cust_person = quote_meta.get("q_cust_person", "")
    q_grand_total = int(quote_meta.get("q_grand_total", 0))
    q_payment = quote_meta.get("q_payment", "")
    ship_cust_post = quote_meta.get("ship_cust_post", "")
    ship_cust_addr = quote_meta.get("ship_cust_addr", "")
    ship_cust_comp = quote_meta.get("ship_cust_comp", "")
    ship_cust_person = quote_meta.get("ship_cust_person", "")
    ship_cust_tel = quote_meta.get("ship_cust_tel", "")
    q_date = quote_meta["q_date"]
    q_no = quote_meta.get("q_no", "")
    q_exp_date = quote_meta["q_exp_date"]
    q_tot_qty = int(quote_meta.get("q_tot_qty", 0))
    q_tot_unit_price = int(quote_meta.get("q_tot_unit_price", 0))
    q_tot_sales = int(quote_meta.get("q_tot_sales", 0))
    q_shipping_fee = int(quote_meta.get("q_shipping_fee", 0))
    q_tax = int(quote_meta.get("q_tax", 0))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "見積書"
    font_title, font_section, font_main, font_bold = (
        Font(name="Yu Gothic", size=18, bold=True),
        Font(name="Yu Gothic", size=11, bold=True),
        Font(name="Yu Gothic", size=9),
        Font(name="Yu Gothic", size=9, bold=True),
    )
    thin, thick = Side(style='thin', color='A0A0A0'), Side(style='medium', color='000000')
    border_cell, border_header = (
        Border(left=thin, right=thin, top=thin, bottom=thin),
        Border(left=thin, right=thin, top=thick, bottom=thick),
    )
    fill_gray = PatternFill(start_color="E9ECEF", end_color="E9ECEF", fill_type="solid")

    ws.merge_cells("A2:F2")
    ws["A2"] = "見 積 書"; ws["A2"].font = font_title; ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    for col_i in range(1, 7): ws.cell(row=3, column=col_i).border = Border(bottom=thick)

    ws["A5"] = f"〒 {q_cust_post}" if q_cust_post else ""; ws["A6"] = q_cust_addr; ws["A7"] = q_cust_comp; ws["A8"] = q_cust_person
    ws["A5"].font = ws["A6"].font = font_main; ws["A7"].font = ws["A8"].font = font_section
    ws["D7"] = "スマイルキッズ株式会社"; ws["D7"].font = font_bold
    ws["D8"] = "スマイルキッズ法人卸サイト"; ws["D9"] = "住所: 〒537-0003 大阪市東成区神路4丁目3番18号"
    ws["D10"] = "TEL: 06-6976-1371  FAX: 06-6976-8940"; ws["D11"] = "Mail: smilekids-company@smile-asahi.co.jp"; ws["D12"] = "登録番号: T8120001247513"
    for r_i in range(8, 13): ws[f"D{r_i}"].font = font_main

    if hanko_bytes:
        try:
            img = OpenpyxlImage(io.BytesIO(hanko_bytes))
            img.width = img.height = 65
            ws.add_image(img, "F7")
        except Exception:
            pass

    ws.merge_cells("A14:F14")
    ws["A14"] = " 見積内容"; ws["A14"].font = font_section; ws["A14"].fill = fill_gray; ws["A14"].border = border_cell
    ws["A15"] = "■見積金額"; ws["B15"] = f":  {q_grand_total:,} 円 (税込)"; ws["A15"].font = ws["B15"].font = font_bold
    ws["A16"] = "■お支払い方法"; ws["B16"] = f":  {q_payment}"; ws["A16"].font = font_bold; ws["B16"].font = font_main

    ws.merge_cells("A18:F18")
    ws["A18"] = " お見積り明細"; ws["A18"].font = font_section; ws["A18"].fill = fill_gray; ws["A18"].border = border_cell
    ws["A19"] = "■お届け先:"; ws["B19"] = f"〒 {ship_cust_post}" if ship_cust_post else ""
    ws["B20"] = ship_cust_addr; ws["B21"] = ship_cust_comp; ws["B22"] = ship_cust_person; ws["B23"] = f"TEL: {ship_cust_tel}" if ship_cust_tel else ""
    ws["A19"].font = font_bold
    for r_i in range(19, 24): ws.cell(row=r_i, column=2).font = font_main

    ws["D19"] = "■お見積日"; ws["E19"] = f": {q_date.strftime('%Y/%m/%d')}"
    ws["D20"] = "■見積番号"; ws["E20"] = f": {q_no}"
    ws["D21"] = "■見積有効期限"; ws["E21"] = f": {q_exp_date.strftime('%Y/%m/%d')}"
    for r_i in range(19, 22):
        ws.cell(row=r_i, column=4).font = font_bold
        ws.cell(row=r_i, column=5).font = font_main

    start_row = 25
    for c_idx, h in enumerate(["No.", "品名・規格", "JANコード", "数量", "単価", "金額"], 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.font = font_bold; cell.fill = fill_gray; cell.border = border_header; cell.alignment = Alignment(horizontal="center", vertical="center")

    cur_r = start_row + 1
    for idx_c, (_, r) in enumerate(df_calc.iterrows()):
        ws.cell(row=cur_r, column=1, value=idx_c + 1).alignment = Alignment(horizontal="center")
        ws.cell(row=cur_r, column=2, value=f"{r['商品名']} ({r['商品コード']})").alignment = Alignment(horizontal="left")
        ws.cell(row=cur_r, column=3, value=str(r['JANコード'])).alignment = Alignment(horizontal="center")
        ws.cell(row=cur_r, column=4, value=r['数量']).number_format = '#,##0'
        ws.cell(row=cur_r, column=5, value=r['見積単価']).number_format = '#,##0'
        ws.cell(row=cur_r, column=6, value=r['合計金額']).number_format = '#,##0'
        for c_i in range(1, 7):
            c = ws.cell(row=cur_r, column=c_i); c.font = font_main; c.border = border_cell
        cur_r += 1

    ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=3)
    tot_sub_lbl = ws.cell(row=cur_r, column=1, value="小計 / 合計")
    tot_sub_lbl.alignment = Alignment(horizontal="center", vertical="center"); tot_sub_lbl.font = font_bold; tot_sub_lbl.fill = fill_gray
    for col_i, v_num in [(4, q_tot_qty), (5, q_tot_unit_price), (6, q_tot_sales)]:
        c_t = ws.cell(row=cur_r, column=col_i, value=v_num)
        c_t.number_format = '#,##0'; c_t.font = font_bold; c_t.fill = fill_gray
    for c_i in range(1, 7): ws.cell(row=cur_r, column=c_i).border = border_cell
    cur_r += 1

    for s_lbl, s_val in [("税抜金額合計", q_tot_sales), ("送料 (税抜)", q_shipping_fee), ("消費税 (10%)", q_tax), ("税込合計金額", q_grand_total)]:
        ws.merge_cells(start_row=cur_r, start_column=4, end_row=cur_r, end_column=5)
        lbl_c = ws.cell(row=cur_r, column=4, value=s_lbl)
        lbl_c.alignment = Alignment(horizontal="center", vertical="center"); lbl_c.font = font_bold; lbl_c.fill = fill_gray; lbl_c.border = border_cell
        ws.cell(row=cur_r, column=5).border = border_cell
        val_c = ws.cell(row=cur_r, column=6, value=s_val)
        val_c.number_format = '#,##0'; val_c.font = font_bold; val_c.border = border_cell
        cur_r += 1

    for col_l, w_v in [('A', 6), ('B', 38), ('C', 16), ('D', 12), ('E', 13), ('F', 15)]:
        ws.column_dimensions[col_l].width = w_v
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_quotation_view(ctx):
    """🧮 簡易見積＆利益シミュレーター（＋加盟店価格登録CSV作成）画面を描画"""
    EST_RANK_MULTIPLIERS = ctx["EST_RANK_MULTIPLIERS"]
    active_bookmark_staff = ctx["active_bookmark_staff"]
    member_p_mtime = ctx["member_p_mtime"]
    hanko_bytes = ctx["hanko_bytes"]
    df = ctx["df"]
    cost_master_dict = ctx["cost_master_dict"]
    jan_master_dict = ctx["jan_master_dict"]
    jan_title_dict = ctx["jan_title_dict"]
    jan_std_price_dict = ctx["jan_std_price_dict"]
    member_cust_sku_map = ctx["member_cust_sku_map"]
    member_default_min_map = ctx["member_default_min_map"]
    member_cust_sku_counts = ctx["member_cust_sku_counts"]
    rank_price_master_map = ctx["rank_price_master_map"]
    lotmember_sku_meta_dict = ctx["lotmember_sku_meta_dict"]
    member_group_master_dict = ctx["member_group_master_dict"]
    est_cust_options = ctx["est_cust_options"]
    est_cust_lookup = ctx["est_cust_lookup"]
    est_cust_lookup_norm = ctx["est_cust_lookup_norm"]
    est_cust_rank_map = ctx["est_cust_rank_map"]
    raw_prod_title_map = ctx["raw_prod_title_map"]

    _norm_comp_key_strict = ctx["_norm_comp_key_strict"]
    _normalize_cust_rank_label = ctx["_normalize_cust_rank_label"]
    lookup_group_info_by_comp = ctx["lookup_group_info_by_comp"]
    load_saved_quotes = ctx["load_saved_quotes"]
    upsert_saved_quote = ctx["upsert_saved_quote"]
    delete_saved_quote = ctx["delete_saved_quote"]
    get_last_quote_save_status = ctx.get("get_last_quote_save_status")
    load_quote_excel_presets = ctx.get("load_quote_excel_presets")
    save_quote_excel_preset = ctx.get("save_quote_excel_preset")
    delete_quote_excel_preset = ctx.get("delete_quote_excel_preset")
    create_lotmember_csv_bytes = ctx["create_lotmember_csv_bytes"]
    get_next_smaregi_order_id = ctx["get_next_smaregi_order_id"]
    _consume_smaregi_order_id = ctx["_consume_smaregi_order_id"]
    create_smaregi_order_csv_bytes = ctx["create_smaregi_order_csv_bytes"]
    logi_inv_map = ctx.get("logi_inv_map") or {}
    yayoi_kakuho_map = ctx.get("yayoi_kakuho_map") or {}
    hacchu_master_map = ctx.get("hacchu_master_map") or {}
    inv_files_meta = ctx.get("inv_files_meta") or {}
    _b2b_cache_raw = ctx.get("b2b_cache_dict")
    _load_b2b_cache_fn = ctx.get("load_b2b_cache_fn")
    _b2b_cache_state = {"loaded": isinstance(_b2b_cache_raw, dict), "data": _b2b_cache_raw if isinstance(_b2b_cache_raw, dict) else {}}

    def _get_b2b_cache_lazy():
        if not _b2b_cache_state["loaded"]:
            _b2b_cache_state["loaded"] = True
            if callable(_load_b2b_cache_fn):
                try:
                    _b2b_cache_state["data"] = _load_b2b_cache_fn() or {}
                except Exception:
                    _b2b_cache_state["data"] = {}
        return _b2b_cache_state["data"]

    max_date = ctx.get("max_date")
    render_universal_table = ctx.get("render_universal_table")

    code_to_name_map, all_calc_codes = _build_simulator_master_cache(
        len(df), member_p_mtime, df, jan_title_dict, cost_master_dict, jan_master_dict, member_default_min_map, lotmember_sku_meta_dict
    )
    RANK_MULTIPLIERS = dict(EST_RANK_MULTIPLIERS)

    def get_customer_rank_for_comp(cust_comp_name):
        return resolve_customer_rank_for_comp(cust_comp_name, est_cust_rank_map, _norm_comp_key_strict)

    def get_lot_price_for_comp_sku(cust_comp_name, sku):
        return resolve_lot_price_for_comp_sku(cust_comp_name, sku, member_cust_sku_map, _norm_comp_key_strict)

    def get_rank_price_for_sku(sku, rank_label, min_p):
        return resolve_rank_price_for_sku(
            sku, rank_label, min_p, rank_price_master_map, RANK_MULTIPLIERS, _normalize_cust_rank_label
        )

    def get_sku_details(sku_code, rank_selection="AUTO", cust_comp_name=""):
        return resolve_sku_details(
            sku_code,
            rank_selection=rank_selection,
            cust_comp_name=cust_comp_name,
            jan_title_dict=jan_title_dict,
            code_to_name_map=code_to_name_map,
            jan_master_dict=jan_master_dict,
            cost_master_dict=cost_master_dict,
            member_default_min_map=member_default_min_map,
            member_cust_sku_map=member_cust_sku_map,
            est_cust_rank_map=est_cust_rank_map,
            rank_price_master_map=rank_price_master_map,
            rank_multipliers=RANK_MULTIPLIERS,
            norm_comp_fn=_norm_comp_key_strict,
            normalize_rank_fn=_normalize_cust_rank_label,
        )

    if "saved_estimates" not in st.session_state:
        try:
            st.session_state.saved_estimates = load_saved_quotes(prefer_drive=True)
        except TypeError:
            st.session_state.saved_estimates = load_saved_quotes()

    est_staff_list = list(STAFF_MAP.values()) + ["（すべて表示）"]
    col_menu_left, col_menu_right = st.columns([2.3, 1.3])
    with col_menu_right:
        _est_def_staff = active_bookmark_staff if active_bookmark_staff in est_staff_list else ("水原" if "水原" in est_staff_list else est_staff_list[0])
        if st.session_state.get("est_staff_selector_box_v3") not in est_staff_list:
            st.session_state["est_staff_selector_box_v3"] = _est_def_staff
        est_staff = st.selectbox("👤 担当者（バッティング防止）", est_staff_list, key="est_staff_selector_box_v3")

    s_key = est_staff
    k_items, k_ver = f"quotation_items_{s_key}", f"editor_version_{s_key}"
    k_comp, k_person, k_post, k_addr = f"in_cust_comp_{s_key}", f"in_cust_person_{s_key}", f"in_cust_post_{s_key}", f"in_cust_addr_{s_key}"
    k_s_comp, k_s_person, k_s_post, k_s_addr, k_s_tel = f"in_ship_comp_{s_key}", f"in_ship_person_{s_key}", f"in_ship_post_{s_key}", f"in_ship_addr_{s_key}", f"in_ship_tel_{s_key}"
    k_sel_c = f"sel_cust_choice_{s_key}"

    if k_items not in st.session_state: st.session_state[k_items] = []
    if k_ver not in st.session_state: st.session_state[k_ver] = 0
    for k_f in [k_comp, k_person, k_post, k_addr, k_s_comp, k_s_person, k_s_post, k_s_addr, k_s_tel]:
        if k_f not in st.session_state: st.session_state[k_f] = ""

    if "load_target_estimate" in st.session_state and st.session_state["load_target_estimate"]:
        loaded_est = st.session_state.pop("load_target_estimate")
        st.session_state[k_comp] = loaded_est.get("cust_comp", "")
        st.session_state[k_person] = loaded_est.get("cust_person", "")
        st.session_state[k_post] = loaded_est.get("cust_post", "")
        st.session_state[k_addr] = loaded_est.get("cust_addr", "")
        st.session_state[k_s_comp] = loaded_est.get("ship_comp", "")
        st.session_state[k_s_person] = loaded_est.get("ship_person", "")
        st.session_state[k_s_post] = loaded_est.get("ship_post", "")
        st.session_state[k_s_addr] = loaded_est.get("ship_addr", "")
        st.session_state[k_s_tel] = loaded_est.get("ship_tel", "")
        st.session_state[k_sel_c] = loaded_est.get("cust_comp", "（手動入力）") if loaded_est.get("cust_comp") else "（手動入力）"
        st.session_state[f"q_no_{s_key}"] = loaded_est.get("q_no", f"{_now_jst_safe().strftime('%Y%m%d')}-01")
        st.session_state[f"q_memo_{s_key}"] = loaded_est.get("memo", "")
        st.session_state[f"q_smemo_{s_key}"] = loaded_est.get("hitokoto", f"営業担当：{est_staff}")
        st.session_state[f"q_ship_{s_key}"] = int(clean_num(loaded_est.get("shipping_fee", 0)))
        st.session_state[k_items] = loaded_est.get("items", [])
        st.session_state[k_ver] += 1
        st.session_state["est_active_tab_v3"] = "📝 新規見積作成・シミュレーター"

    staff_Filter_list = [e for e in st.session_state.saved_estimates if est_staff == "（すべて表示）" or e.get("staff", "") == est_staff or (est_staff in str(e.get("hitokoto", "")))]
    tab_opt_new = "📝 新規見積作成・シミュレーター"
    tab_opt_lot = "🏷️ 加盟店価格登録CSV作成（item_class_lotmember）"
    tab_opt_special = "🔥 特価リスト＆バイヤー提案Excel（処分品・不動在庫）"
    tab_opt_list = f"📋 保存済み見積一覧・スマレジ注文CSV出力（{len(staff_Filter_list)}件）"

    # AI営業アシスタント等からの1タップ転送（ウィジェット描画前に安全反映）
    _ai_xfer = st.session_state.pop("_ai_transfer_to_quote", None)
    if isinstance(_ai_xfer, dict):
        _x_tab = _ai_xfer.get("tab", "quote")
        if _x_tab == "lot":
            st.session_state["est_active_tab_v3"] = tab_opt_lot
            if _ai_xfer.get("raw_text"):
                st.session_state[f"_pending_lot_nat_txt_{s_key}"] = str(_ai_xfer["raw_text"])
            if _ai_xfer.get("company"):
                st.session_state[f"_pending_lot_comp_{s_key}"] = _ai_xfer["company"]
            if _ai_xfer.get("variant_choices"):
                st.session_state[f"_lot_nat_variants_{s_key}"] = {
                    "company": str(_ai_xfer.get("company") or ""),
                    "base_items": list(_ai_xfer.get("items") or []),
                    "variants": list(_ai_xfer["variant_choices"]),
                    "unresolved": [],
                    "_open_modal": True,
                }
            if _ai_xfer.get("lot_records"):
                st.session_state[f"lotmember_items_{s_key}"] = list(_ai_xfer["lot_records"])
                st.session_state[f"lotmember_ver_{s_key}"] = int(st.session_state.get(f"lotmember_ver_{s_key}", 0)) + 1
        elif _x_tab == "special":
            st.session_state["est_active_tab_v3"] = tab_opt_special
            if _ai_xfer.get("bp_skus"):
                st.session_state[f"_bp_target_skus_{s_key}"] = list(_ai_xfer["bp_skus"])
        else:
            st.session_state["est_active_tab_v3"] = tab_opt_new
            if _ai_xfer.get("raw_text"):
                st.session_state[f"_pending_quote_nat_txt_{s_key}"] = str(_ai_xfer["raw_text"])
            if _ai_xfer.get("company"):
                st.session_state[f"_pending_quote_comp_{s_key}"] = str(_ai_xfer["company"])
            if _ai_xfer.get("variant_choices"):
                st.session_state[f"_qnat_variants_{s_key}"] = {
                    "company": str(_ai_xfer.get("company") or ""),
                    "mode": "replace" if not _ai_xfer.get("items") else "append",
                    "base_items": list(_ai_xfer.get("items") or []),
                    "replaced_done": bool(_ai_xfer.get("items")),
                    "variants": list(_ai_xfer["variant_choices"]),
                    "unresolved": [],
                    "_open_modal": True,
                }
            if _ai_xfer.get("items"):
                _xfer_rows = []
                _xc = str(_ai_xfer.get("company") or "")
                for _xi in _ai_xfer["items"]:
                    _xsk = str(_xi.get("sku", "")).strip()
                    if not _xsk:
                        continue
                    _xq = max(1, int(clean_num(_xi.get("qty", 1))))
                    _xn, _xj, _xp, _xco, _xm, _xr = get_sku_details(_xsk, "AUTO", _xc)
                    if _xi.get("price") is not None and int(clean_num(_xi.get("price"))) > 0:
                        _xp = int(clean_num(_xi["price"]))
                        _xr = EST_MANUAL_LABEL
                    _xtot = _xq * int(_xp)
                    _xprof = _xtot - (_xq * int(_xco))
                    _xfer_rows.append({
                        "選択": False, "商品コード": _xsk, "商品名": _xn, "JANコード": str(_xj or ""),
                        "最低下代": int(_xm), "適用ランク": _xr, "数量": _xq, "見積単価": int(_xp),
                        "合計金額": _xtot, "単価原価": int(_xco), "粗利額": _xprof,
                        "粗利率": f"{(_xprof / _xtot * 100):.1f}%" if _xtot > 0 else "-",
                    })
                if _xfer_rows:
                    st.session_state[k_items] = _xfer_rows
                    st.session_state[k_ver] += 1

    _pend_tab = st.session_state.pop("_pending_est_active_tab_v3", None)
    if _pend_tab:
        st.session_state["est_active_tab_v3"] = _pend_tab

    if "est_active_tab_v3" in st.session_state and st.session_state["est_active_tab_v3"] not in [tab_opt_new, tab_opt_lot, tab_opt_special, tab_opt_list]:
        if str(st.session_state["est_active_tab_v3"]).startswith("📋"):
            st.session_state["est_active_tab_v3"] = tab_opt_list
        elif str(st.session_state["est_active_tab_v3"]).startswith("🔥"):
            st.session_state["est_active_tab_v3"] = tab_opt_special
        elif str(st.session_state["est_active_tab_v3"]).startswith("🏷️"):
            st.session_state["est_active_tab_v3"] = tab_opt_lot
        else:
            st.session_state["est_active_tab_v3"] = tab_opt_new

    with col_menu_left:
        tab_choice = st.radio("機能メニュー", [tab_opt_new, tab_opt_lot, tab_opt_special, tab_opt_list], horizontal=True, key="est_active_tab_v3")

    if tab_choice == tab_opt_lot:
        st.markdown(f"##### 🏷️ 加盟店価格登録用CSV作成（`item_class_lotmember.csv`） &nbsp;<span style='font-size:13px; color:#2563eb;'>［作業担当: {est_staff}］</span>", unsafe_allow_html=True)
        lot_items_key = f"lotmember_items_{s_key}"
        lot_ver_key = f"lotmember_ver_{s_key}"
        if lot_items_key not in st.session_state: st.session_state[lot_items_key] = []
        if lot_ver_key not in st.session_state: st.session_state[lot_ver_key] = 0

        _seen_grp_n = set()
        grp_comp_list = []
        for _gk in member_group_master_dict.keys():
            _gs = str(_gk or "").strip()
            if not _gs:
                continue
            _gn = re.sub(r'[\s\u3000\xa0]+', '', _gs)
            if _gn in _seen_grp_n:
                continue
            _seen_grp_n.add(_gn)
            grp_comp_list.append(_gs)
        default_nascom_idx = grp_comp_list.index("株式会社ナスコム") if "株式会社ナスコム" in grp_comp_list else 0
        _pend_lot_c = st.session_state.pop(f"_pending_lot_comp_{s_key}", None)
        if _pend_lot_c and _pend_lot_c in grp_comp_list:
            st.session_state[f"lot_comp_sel_{s_key}"] = _pend_lot_c

        def _on_lot_comp_change():
            new_lc = st.session_state.get(f"lot_comp_sel_{s_key}", "")
            if st.session_state.get(lot_items_key):
                for _it_lc in st.session_state[lot_items_key]:
                    _sk_lc = str(_it_lc.get("商品コード", "")).strip()
                    if not _sk_lc:
                        continue
                    _cur_lp = int(clean_num(get_lot_price_for_comp_sku(new_lc, _sk_lc)))
                    _it_lc["登録区分"] = "更新 (u)" if _cur_lp > 0 else "新規 (n)"
                    _nm_lc, _jan_lc, _pr_lc, _cost_lc, _min_lc, _rk_lc = get_sku_details(_sk_lc, "AUTO", new_lc)
                    _pr_i = int(clean_num(_pr_lc))
                    _cost_i = int(clean_num(_cost_lc))
                    _prof_i = _pr_i - _cost_i
                    _it_lc["商品名"] = _nm_lc or _it_lc.get("商品名", "")
                    _it_lc["JANコード"] = re.sub(r"\.0+$", "", str(_jan_lc or jan_master_dict.get(_sk_lc, "") or "").strip())
                    _it_lc["最低下代"] = int(clean_num(_min_lc))
                    _it_lc["適用ランク"] = _rk_lc
                    _it_lc["登録単価"] = _pr_i
                    _it_lc["単価原価"] = _cost_i
                    _it_lc["粗利額"] = _prof_i
                    _it_lc["粗利率"] = f"{(_prof_i / _pr_i * 100):.1f}%" if _pr_i > 0 else "-"
                if f"lot_rk_all_{s_key}" in st.session_state and BULK_RANK_OPTIONS:
                    st.session_state[f"lot_rk_all_{s_key}"] = BULK_RANK_OPTIONS[0]
                st.session_state[lot_ver_key] = int(st.session_state.get(lot_ver_key, 0)) + 1

        c_lot1, c_lot2, c_lot3 = st.columns([2.2, 1.0, 1.0])
        with c_lot1:
            sel_lot_comp = st.selectbox(
                "🏢 登録対象の会社名（加盟店グループ管理マスタ）",
                grp_comp_list if grp_comp_list else ["株式会社ナスコム"],
                index=default_nascom_idx,
                key=f"lot_comp_sel_{s_key}",
                on_change=_on_lot_comp_change,
            )
        grp_info = lookup_group_info_by_comp(sel_lot_comp, member_group_master_dict)
        _k_grp_no = f"lot_grp_no_{sel_lot_comp}_{s_key}"
        _k_mem_cd = f"lot_mem_cd_{sel_lot_comp}_{s_key}"
        if grp_info.get("group_no") and not str(st.session_state.get(_k_grp_no, "") or "").strip():
            st.session_state[_k_grp_no] = str(grp_info.get("group_no", ""))
        if grp_info.get("member_code") and not str(st.session_state.get(_k_mem_cd, "") or "").strip():
            st.session_state[_k_mem_cd] = str(grp_info.get("member_code", ""))
        with c_lot2:
            in_grp_no = st.text_input("F列：グループ連番（自動反映）", value=grp_info.get("group_no", ""), key=_k_grp_no)
        with c_lot3:
            in_mem_cd = st.text_input("G列：加盟店コード（自動反映）", value=grp_info.get("member_code", ""), key=_k_mem_cd)

        render_lotmember_natural_input_bar(
            s_key=s_key,
            sel_lot_comp=sel_lot_comp,
            grp_comp_list=grp_comp_list,
            all_calc_codes=all_calc_codes,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            member_cust_sku_map=member_cust_sku_map,
            cost_master_dict=cost_master_dict,
            member_default_min_map=member_default_min_map,
            excluded_skus=EST_EXCLUDED_SKUS,
            norm_comp_fn=_norm_comp_key_strict,
            resolve_lot_price_fn=get_lot_price_for_comp_sku,
            resolve_sku_details_fn=get_sku_details,
            render_universal_table_fn=render_universal_table,
            lot_items_key=lot_items_key,
            lot_ver_key=lot_ver_key,
        )

        render_lotmember_excel_import_panel(
            s_key=s_key,
            sel_lot_comp=sel_lot_comp,
            grp_comp_list=grp_comp_list,
            all_calc_codes=all_calc_codes,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            member_cust_sku_map=member_cust_sku_map,
            cost_master_dict=cost_master_dict,
            member_default_min_map=member_default_min_map,
            excluded_skus=EST_EXCLUDED_SKUS,
            norm_comp_fn=_norm_comp_key_strict,
            resolve_lot_price_fn=get_lot_price_for_comp_sku,
            resolve_sku_details_fn=get_sku_details,
            render_universal_table_fn=render_universal_table,
            lot_items_key=lot_items_key,
            lot_ver_key=lot_ver_key,
            load_presets_fn=load_quote_excel_presets,
            save_preset_fn=save_quote_excel_preset,
            delete_preset_fn=delete_quote_excel_preset,
        )

        REG_TYPE_OPTIONS = ["新規 (n)", "更新 (u)"]

        def apply_rank_to_lot_items(target_rank, current_cust=""):
            if st.session_state[lot_items_key]:
                for item in st.session_state[lot_items_key]:
                    _, _, new_p, _, _, applied_lbl = get_sku_details(item["商品コード"], target_rank, current_cust)
                    item["適用ランク"] = applied_lbl
                    item["登録単価"] = int(new_p)
                    item["粗利額"] = int(new_p) - int(item["単価原価"])
                    item["粗利率"] = f"{(item['粗利額'] / int(new_p) * 100):.1f}%" if int(new_p) > 0 else "-"
                st.session_state[lot_ver_key] += 1

        def apply_regtype_to_lot_items(target_reg):
            if st.session_state[lot_items_key]:
                for item in st.session_state[lot_items_key]:
                    item["登録区分"] = target_reg
                st.session_state[lot_ver_key] += 1

        lc_del, lc_clr, lc_reg_all, lc_rk_all = st.columns([1.4, 1.0, 1.6, 1.8])
        trigger_lot_del = False
        with lc_del:
            if st.button("🗑️ 選択した行を削除", key=f"lot_btn_del_{s_key}"): trigger_lot_del = True
        with lc_clr:
            if st.button("全クリア", key=f"lot_btn_clr_{s_key}"):
                st.session_state[lot_items_key] = []
                st.session_state[lot_ver_key] += 1
                st.rerun()
        with lc_reg_all:
            reg_all_k = f"lot_reg_all_{s_key}"
            st.selectbox("🔄 登録区分一括変更", REG_TYPE_OPTIONS, index=1, key=reg_all_k, on_change=lambda: apply_regtype_to_lot_items(st.session_state[reg_all_k]))
        with lc_rk_all:
            rk_all_k = f"lot_rk_all_{s_key}"
            st.selectbox("🏷️ 価格ランク一括指定", BULK_RANK_OPTIONS, key=rk_all_k, on_change=lambda: apply_rank_to_lot_items(st.session_state[rk_all_k], sel_lot_comp))

        lot_cols_order = ["選択", "登録区分", "商品コード", "商品名", "JANコード", "最低下代", "適用ランク", "登録単価", "単価原価", "粗利額", "粗利率"]
        if st.session_state[lot_items_key]:
            raw_lot_df = pd.DataFrame(st.session_state[lot_items_key])
            for c in lot_cols_order:
                if c not in raw_lot_df.columns:
                    raw_lot_df[c] = False if c == "選択" else ("更新 (u)" if c == "登録区分" else ("ロット単価" if c == "適用ランク" else ("" if c == "JANコード" else ("-" if c == "粗利率" else 0))))
            raw_lot_df["JANコード"] = raw_lot_df.apply(lambda r: re.sub(r"\.0+$", "", str(r.get("JANコード", "") or jan_master_dict.get(str(r.get("商品コード", "")).strip(), "") or "").strip()), axis=1)
            raw_lot_df["最低下代"] = raw_lot_df["最低下代"].apply(lambda x: int(clean_num(x)))
            raw_lot_df["登録単価"] = raw_lot_df["登録単価"].apply(lambda x: int(clean_num(x)))
            raw_lot_df["単価原価"] = raw_lot_df["単価原価"].apply(lambda x: int(clean_num(x)))
            raw_lot_df["粗利額"] = raw_lot_df["登録単価"] - raw_lot_df["単価原価"]
            raw_lot_df["粗利率"] = raw_lot_df.apply(lambda r: f"{(r['粗利額'] / r['登録単価'] * 100):.1f}%" if r['登録単価'] > 0 else "-", axis=1)
            raw_lot_df = raw_lot_df[lot_cols_order]
        else:
            raw_lot_df = pd.DataFrame([{"選択": False, "登録区分": "更新 (u)", "商品コード": "", "商品名": "", "JANコード": "", "最低下代": 0, "適用ランク": "ロット単価", "登録単価": 0, "単価原価": 0, "粗利額": 0, "粗利率": "-"}], columns=lot_cols_order)

        edited_lot_df = st.data_editor(
            raw_lot_df,
            column_config={
                "選択": st.column_config.CheckboxColumn("選択", default=False, width="small"),
                "登録区分": st.column_config.SelectboxColumn("A列：登録区分 (▼)", options=REG_TYPE_OPTIONS, required=True, width="small"),
                "商品コード": st.column_config.SelectboxColumn("商品コード（検索・選択）", options=all_calc_codes, required=True, width="medium"),
                "商品名": st.column_config.TextColumn("商品名", width="large"),
                "JANコード": st.column_config.TextColumn("JANコード", disabled=True, width="medium"),
                "最低下代": st.column_config.NumberColumn("最低下代", disabled=True, format="¥%d"),
                "適用ランク": st.column_config.SelectboxColumn("適用ランク (▼)", options=STANDARD_RANKS, width="medium"),
                "登録単価": st.column_config.NumberColumn("J列：登録単価（円）", min_value=0, step=1, format="¥%d"),
                "単価原価": st.column_config.NumberColumn("単価原価", format="¥%d"),
                "粗利額": st.column_config.NumberColumn("1個あたり粗利額", disabled=True, format="¥%d"),
                "粗利率": st.column_config.TextColumn("粗利率", disabled=True)
            },
            num_rows="dynamic", use_container_width=True, hide_index=True, key=f"lot_editor_{s_key}_{st.session_state[lot_ver_key]}"
        )

        updated_lot_records, lot_needs_rerun = [], False
        for idx_l, row_l in edited_lot_df.iterrows():
            is_sel = bool(row_l.get("選択", False))
            if trigger_lot_del and is_sel:
                lot_needs_rerun = True
                continue
            c_code = str(row_l.get("商品コード", "")).strip() if pd.notna(row_l.get("商品コード")) else ""
            if not c_code or c_code == "None" or c_code in EST_EXCLUDED_SKUS: continue

            prev_rec = st.session_state[lot_items_key][idx_l] if idx_l < len(st.session_state[lot_items_key]) else {}
            prev_code = str(prev_rec.get("商品コード", "")).strip()
            prev_rank = str(prev_rec.get("適用ランク", "ロット単価")).strip()
            prev_price = int(clean_num(prev_rec.get("登録単価", 0)))
            prev_reg = str(prev_rec.get("登録区分", "更新 (u)")).strip()

            cur_reg = str(row_l.get("登録区分", "更新 (u)")).strip() if pd.notna(row_l.get("登録区分")) else "更新 (u)"
            if cur_reg not in REG_TYPE_OPTIONS: cur_reg = "更新 (u)"
            cur_rank = str(row_l.get("適用ランク", "ロット単価")).strip() if pd.notna(row_l.get("適用ランク")) else "ロット単価"
            cur_price = int(clean_num(row_l.get("登録単価", 0)))
            cur_cost = int(clean_num(row_l.get("単価原価", 0)))
            cur_name = str(row_l.get("商品名", "")).strip() if pd.notna(row_l.get("商品名")) else ""
            cur_jan = re.sub(r"\.0+$", "", str(row_l.get("JANコード", "") if pd.notna(row_l.get("JANコード")) else "").strip())
            cur_min = int(clean_num(row_l.get("最低下代", 0)))

            if c_code != prev_code or cur_price == 0:
                auto_name_chk, auto_jan_chk, auto_price_chk, auto_cost_chk, auto_min_chk, applied_lbl_chk = get_sku_details(c_code, "AUTO", sel_lot_comp)
                cur_name, cur_jan, cur_price, cur_cost, cur_min, cur_rank = auto_name_chk, re.sub(r"\.0+$", "", str(auto_jan_chk or jan_master_dict.get(c_code, "") or "").strip()), int(auto_price_chk), int(auto_cost_chk), int(auto_min_chk), applied_lbl_chk
                lot_needs_rerun = True
            else:
                if cur_rank != prev_rank:
                    if cur_rank != EST_MANUAL_LABEL:
                        _, _, auto_price_chk, _, _, applied_lbl_chk = get_sku_details(c_code, cur_rank, sel_lot_comp)
                        cur_price, cur_rank = int(auto_price_chk), applied_lbl_chk
                    lot_needs_rerun = True
                elif cur_price != prev_price:
                    if cur_rank == EST_UNREGISTERED_LABEL and cur_price != EST_UNREGISTERED_PRICE and cur_price > 0:
                        cur_rank = EST_MANUAL_LABEL
                    lot_needs_rerun = True
                elif cur_reg != prev_reg:
                    lot_needs_rerun = True

            unit_profit = cur_price - cur_cost
            updated_lot_records.append({
                "選択": False if trigger_lot_del else is_sel,
                "登録区分": cur_reg,
                "商品コード": c_code,
                "商品名": cur_name,
                "JANコード": cur_jan or re.sub(r"\.0+$", "", str(jan_master_dict.get(c_code, "") or "").strip()),
                "最低下代": cur_min,
                "適用ランク": cur_rank,
                "登録単価": cur_price,
                "単価原価": cur_cost,
                "粗利額": unit_profit,
                "粗利率": f"{(unit_profit / cur_price * 100):.1f}%" if cur_price > 0 else "-"
            })

        if trigger_lot_del or lot_needs_rerun or len(updated_lot_records) != len(st.session_state[lot_items_key]):
            st.session_state[lot_items_key] = updated_lot_records
            st.session_state[lot_ver_key] += 1
            st.rerun()
        else:
            st.session_state[lot_items_key] = updated_lot_records

        if updated_lot_records:
            render_parent_sku_color_replace_panel(
                s_key=s_key,
                target_comp=sel_lot_comp,
                updated_records=updated_lot_records,
                all_calc_codes=all_calc_codes,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                get_sku_details_fn=get_sku_details,
                k_items=lot_items_key,
                k_ver=lot_ver_key,
                is_lot_mode=True,
                resolve_lot_price_fn=get_lot_price_for_comp_sku,
            )
            l_df = pd.DataFrame(updated_lot_records)
            avg_margin = (l_df["粗利額"].sum() / l_df["登録単価"].sum() * 100) if l_df["登録単価"].sum() > 0 else 0.0
            st.markdown(f"""
            <div class="total-card" style="margin-top:10px;">
                <b>対象会社:</b> <span style="color:#1a73e8; font-weight:bold;">{sel_lot_comp}</span> (F列: <b>{in_grp_no}</b> / G列: <b>{in_mem_cd}</b>) &nbsp;|&nbsp;
                <b>登録商品数:</b> <span style="font-size:16px; font-weight:bold; color:#d93025;">{len(l_df):,} 品目</span> (CSV出力: {len(l_df)*2:,} 行) &nbsp;|&nbsp;
                <b>平均粗利率:</b> <span style="color:#188038; font-size:16px; font-weight:bold;">{avg_margin:.1f}%</span>
            </div>
            """, unsafe_allow_html=True)

            _meta_u = {str(k).strip().upper(): v for k, v in (lotmember_sku_meta_dict or {}).items() if str(k).strip()}
            _miss_id_skus = [
                str(r["商品コード"]).strip()
                for r in updated_lot_records
                if not (_meta_u.get(str(r["商品コード"]).strip().upper(), {}).get("商品規格ID") or _meta_u.get(str(r["商品コード"]).strip().upper(), {}).get("商品ID"))
            ]
            if (not str(in_grp_no or "").strip()) or (not str(in_mem_cd or "").strip()):
                st.warning(
                    f"⚠️ **F列（グループ連番）またはG列（加盟店コード）が空です！**（選択中：`{sel_lot_comp}`）"
                    " 上の会社名プルダウンを確認するか、直接コードを入力してからCSVをダウンロードしてください。"
                )
            if _miss_id_skus:
                st.warning(
                    f"⚠️ **商品規格ID・商品ID がマスタ未検出の品番が {len(_miss_id_skus)} 件あります：** `{', '.join(_miss_id_skus[:8])}`"
                    + (" …" if len(_miss_id_skus) > 8 else "")
                    + f"（現在読込済マスタ：{len(lotmember_sku_meta_dict or {}):,}品番）"
                )

            csv_bytes_lot = create_lotmember_csv_bytes(updated_lot_records, in_grp_no, in_mem_cd, lotmember_sku_meta_dict)
            st.download_button(
                label="📥 item_class_lotmember.csv をダウンロード",
                data=csv_bytes_lot,
                file_name="item_class_lotmember.csv",
                mime="text/csv",
                type="primary",
                use_container_width=True,
                key=f"dl_lotmember_csv_{s_key}"
            )

    elif tab_choice == tab_opt_special:
        lot_items_key = f"lotmember_items_{s_key}"
        lot_ver_key = f"lotmember_ver_{s_key}"
        if lot_items_key not in st.session_state: st.session_state[lot_items_key] = []
        if lot_ver_key not in st.session_state: st.session_state[lot_ver_key] = 0
        grp_comp_list = [k for k in member_group_master_dict.keys() if not re.search(r'^\s*$', str(k))]
        render_clearance_and_proposal_studio(
            s_key=s_key,
            est_staff=est_staff,
            df=df,
            max_date=max_date,
            all_calc_codes=all_calc_codes,
            est_cust_options=est_cust_options,
            grp_comp_list=grp_comp_list,
            member_group_master_dict=member_group_master_dict,
            cost_master_dict=cost_master_dict,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            jan_std_price_dict=jan_std_price_dict,
            member_cust_sku_map=member_cust_sku_map,
            member_default_min_map=member_default_min_map,
            lotmember_sku_meta_dict=lotmember_sku_meta_dict,
            logi_inv_map=logi_inv_map,
            yayoi_kakuho_map=yayoi_kakuho_map,
            hacchu_master_map=hacchu_master_map,
            excluded_skus=EST_EXCLUDED_SKUS,
            norm_comp_fn=_norm_comp_key_strict,
            lookup_group_info_by_comp=lookup_group_info_by_comp,
            resolve_lot_price_fn=get_lot_price_for_comp_sku,
            get_sku_details_fn=get_sku_details,
            create_lotmember_csv_bytes_fn=create_lotmember_csv_bytes,
            render_universal_table_fn=render_universal_table,
            lot_items_key=lot_items_key,
            lot_ver_key=lot_ver_key,
            code_to_name_map=code_to_name_map,
            raw_prod_title_map=raw_prod_title_map,
        )

    elif tab_choice.startswith("📝"):
        cust_options = est_cust_options
        cust_lookup = est_cust_lookup

        def _recalc_items_for_customer(target_comp_name):
            if st.session_state[k_items]:
                for itm in st.session_state[k_items]:
                    sk_i = str(itm.get("商品コード", "")).strip()
                    if not sk_i:
                        continue
                    _, _, new_p, new_cost, new_min, applied_lbl = get_sku_details(sk_i, "AUTO", target_comp_name)
                    q_i = max(1, int(clean_num(itm.get("数量", 1))))
                    c_i = int(new_cost) if int(new_cost) > 0 else int(clean_num(itm.get("単価原価", 0)))
                    tot_i = q_i * int(new_p)
                    prof_i = tot_i - (q_i * c_i)
                    itm["適用ランク"] = applied_lbl
                    itm["見積単価"] = int(new_p)
                    itm["最低下代"] = int(new_min)
                    itm["単価原価"] = c_i
                    itm["合計金額"] = tot_i
                    itm["粗利額"] = prof_i
                    itm["粗利率"] = f"{(prof_i / tot_i * 100):.1f}%" if tot_i > 0 else "-"
                st.session_state[k_ver] += 1

        _pend_qc = st.session_state.pop(f"_pending_quote_comp_{s_key}", None)
        _pend_qc_manual = st.session_state.pop(f"_pending_quote_comp_manual_{s_key}", None)
        if _pend_qc:
            _apply_customer_info_to_quote_state(
                _pend_qc, cust_lookup,
                k_sel_c=k_sel_c, k_comp=k_comp, k_person=k_person, k_post=k_post, k_addr=k_addr,
                k_s_comp=k_s_comp, k_s_person=k_s_person, k_s_post=k_s_post, k_s_addr=k_s_addr, k_s_tel=k_s_tel,
            )
            if st.session_state.pop(f"_pending_quote_recalc_{s_key}", False):
                _recalc_items_for_customer(_pend_qc)
        elif _pend_qc_manual:
            st.session_state[k_sel_c] = "（手動入力）"
            st.session_state[k_comp] = st.session_state[k_s_comp] = str(_pend_qc_manual).strip()

        _cur_sel_opt = st.session_state.get(k_sel_c, "（手動入力）")
        _cur_effective_comp = (
            _cur_sel_opt if (_cur_sel_opt and _cur_sel_opt != "（手動入力）" and _cur_sel_opt in (cust_lookup or {}))
            else st.session_state.get(k_comp, "")
        )

        render_quote_natural_input_bar(
            s_key=s_key,
            all_calc_codes=all_calc_codes,
            est_cust_options=cust_options,
            cust_lookup=cust_lookup,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            logi_inv_map=logi_inv_map,
            yayoi_kakuho_map=yayoi_kakuho_map,
            hacchu_master_map=hacchu_master_map,
            excluded_skus=EST_EXCLUDED_SKUS,
            norm_comp_fn=_norm_comp_key_strict,
            get_sku_details_fn=get_sku_details,
            render_universal_table_fn=render_universal_table,
            k_items=k_items,
            k_ver=k_ver,
            current_comp=_cur_effective_comp,
        )

        render_quote_excel_import_panel(
            s_key=s_key,
            all_calc_codes=all_calc_codes,
            est_cust_options=cust_options,
            cust_lookup=cust_lookup,
            jan_master_dict=jan_master_dict,
            jan_title_dict=jan_title_dict,
            excluded_skus=EST_EXCLUDED_SKUS,
            norm_comp_fn=_norm_comp_key_strict,
            get_sku_details_fn=get_sku_details,
            render_universal_table_fn=render_universal_table,
            k_items=k_items,
            k_ver=k_ver,
            current_comp=_cur_effective_comp,
            load_presets_fn=load_quote_excel_presets,
            save_preset_fn=save_quote_excel_preset,
            delete_preset_fn=delete_quote_excel_preset,
        )

        st.markdown(f"##### 🏢 提出先（得意先）の選択 &nbsp;<span style='font-size:13px; color:#2563eb;'>［作業担当: {est_staff}］</span>", unsafe_allow_html=True)

        def on_customer_change():
            selected = st.session_state.get(k_sel_c, "（手動入力）")
            if selected == "（手動入力）" or selected not in cust_lookup:
                for k_f in [k_comp, k_person, k_post, k_addr, k_s_comp, k_s_person, k_s_post, k_s_addr, k_s_tel]: st.session_state[k_f] = ""
                _recalc_items_for_customer("")
            else:
                _apply_customer_info_to_quote_state(
                    selected, cust_lookup,
                    k_sel_c=k_sel_c, k_comp=k_comp, k_person=k_person, k_post=k_post, k_addr=k_addr,
                    k_s_comp=k_s_comp, k_s_person=k_s_person, k_s_post=k_s_post, k_s_addr=k_s_addr, k_s_tel=k_s_tel,
                )
                _recalc_items_for_customer(selected)

        if st.session_state.get(k_sel_c) not in cust_options:
            st.session_state[k_sel_c] = "（手動入力）"
        st.selectbox("🔍 加盟店・取引先を選択（検索可能）", cust_options, key=k_sel_c, on_change=on_customer_change)
        _sel_opt_now = st.session_state.get(k_sel_c, "（手動入力）")
        _sel_comp_preview = (
            _sel_opt_now if (_sel_opt_now != "（手動入力）" and _sel_opt_now in (cust_lookup or {}))
            else (st.session_state.get(k_comp, "") or "")
        )
        if _sel_comp_preview:
            _c_rk_disp = get_customer_rank_for_comp(_sel_comp_preview)
            _c_lot_cnt = max(
                [int(member_cust_sku_counts.get(_norm_comp_key_strict(ck), 0)) for ck in _iter_comp_lookup_keys(_sel_comp_preview)] + [0]
            )
            if _c_rk_disp:
                st.caption(f"🏷️ **適用ルール（優先順）**：① 加盟店価格ロット単価（登録済 **{_c_lot_cnt:,}品番**） ＞ ② 得意先ランク **`{_c_rk_disp}`** ＞ 未登録は **`登録無し (¥99,999)`**")
            else:
                st.caption(f"🏷️ **適用ルール（優先順）**：① 加盟店価格ロット単価（登録済 **{_c_lot_cnt:,}品番**） ＞ ② 得意先ランク：**未設定**（ロット単価が無い商品は **`登録無し (¥99,999)`** を表示）")

        _addr_exp_label = format_quote_address_expander_label(
            st.session_state.get(k_comp, ""),
            selected_opt_key=st.session_state.get(k_sel_c, ""),
            cust_lookup=cust_lookup,
        )
        with st.expander(_addr_exp_label, expanded=False):
            col_addr1, col_addr2 = st.columns(2)
            with col_addr1:
                st.markdown("###### 📄 宛先情報（見積書 表面）")
                q_cust_comp = st.text_input("宛先 会社名", key=k_comp)
                q_cust_person = st.text_input("宛先 担当者名", key=k_person)
                q_cust_post = st.text_input("宛先 郵便番号", key=k_post)
                q_cust_addr = st.text_input("宛先 住所", key=k_addr)
            with col_addr2:
                st.markdown("###### 🚚 お届け先情報（送り先）")
                ship_cust_comp = st.text_input("お届け先 会社名", key=k_s_comp)
                ship_cust_person = st.text_input("お届け先 担当者名", key=k_s_person)
                ship_cust_post = st.text_input("お届け先 郵便番号", key=k_s_post)
                ship_cust_addr = st.text_input("お届け先 住所", key=k_s_addr)
                ship_cust_tel = st.text_input("お届け先 TEL", key=k_s_tel)

        hq1, hq2, hq3, hq4 = st.columns(4)
        with hq1: q_no = st.text_input("見積番号", value=f"{_now_jst_safe().strftime('%Y%m%d')}-01", key=f"q_no_{s_key}")
        with hq2: q_date = st.date_input("お見積日", value=_now_jst_safe().date(), key=f"q_date_{s_key}")
        with hq3: q_exp_date = st.date_input("見積有効期限", value=(_now_jst_safe() + timedelta(days=30)).date(), key=f"q_exp_{s_key}")
        with hq4: q_payment = st.selectbox("お支払い方法", ["銀行振込", "代金引換", "現行通り", "掛け払い（月末締め翌月末払い）"], index=0, key=f"q_pay_{s_key}")

        hq5, hq6, hq7 = st.columns([2, 2, 1])
        with hq5: q_memo = st.text_input("伝達事項 / 発注NO等（CSV要望欄に連動）", placeholder="例: 発注NO.2352640", key=f"q_memo_{s_key}")
        with hq6: q_staff_memo = st.text_input("営業担当・社内備考", value=f"営業担当：{est_staff}", key=f"q_smemo_{s_key}")
        with hq7: q_shipping_fee = st.number_input("送料(税抜)", min_value=0, value=0, step=100, key=f"q_ship_{s_key}")

        st.markdown("---")
        st.markdown("##### 📑 複数品目のまとめ見積リスト（見積書作成）")

        # マスタ選択中の拠点キーがあり、宛先会社名が他社名へ手書き変更されていなければ拠点キー優先で単価・マスタ解決
        _pricing_comp_target = q_cust_comp
        if _sel_opt_now != "（手動入力）" and _sel_opt_now in (cust_lookup or {}):
            _rc_sel = cust_lookup[_sel_opt_now] or {}
            _raw_sel_cn = str(_rc_sel.get("_raw_comp_name") or "").strip()
            _ext_sel_br = str(_rc_sel.get("_ext_branch_name") or "").strip()
            _exp_comp_cands = {_sel_opt_now, _raw_sel_cn, f"{_raw_sel_cn} {_ext_sel_br}".strip()}
            if q_cust_comp.strip() in _exp_comp_cands:
                _pricing_comp_target = _sel_opt_now

        def apply_rank_to_all_items(target_rank, current_cust=""):
            if st.session_state[k_items]:
                for item in st.session_state[k_items]:
                    _, _, new_p, _, _, applied_lbl = get_sku_details(item["商品コード"], target_rank, current_cust)
                    item["適用ランク"], item["見積単価"] = applied_lbl, int(new_p)
                    item["合計金額"] = int(item["数量"]) * int(new_p)
                    item["粗利額"] = item["合計金額"] - (int(item["数量"]) * int(item["単価原価"]))
                    item["粗利率"] = f"{(item['粗利額'] / item['合計金額'] * 100):.1f}%" if item["合計金額"] > 0 else "-"
                st.session_state[k_ver] += 1

        c_btn_del, c_btn_clear, c_rank_box, c_btn_recalc = st.columns([1.4, 1.0, 2.1, 1.5])
        trigger_delete_selected = False
        with c_btn_del:
            if st.button("🗑️ 選択した行を削除", key=f"btn_del_{s_key}"): trigger_delete_selected = True
        with c_btn_clear:
            if st.button("全クリア", key=f"btn_clr_{s_key}"):
                st.session_state[k_items] = []
                st.session_state[k_ver] += 1
                st.session_state.pop(f"_quote_copilot_res_{s_key}", None)
                st.session_state["quote_simulator_live_ctx"] = {
                    "staff": est_staff,
                    "cust_comp": q_cust_comp,
                    "cust_person": q_cust_person,
                    "q_no": q_no,
                    "q_date": str(q_date),
                    "q_exp_date": str(q_exp_date),
                    "q_payment": q_payment,
                    "shipping_fee": int(clean_num(q_shipping_fee)),
                    "items": [],
                    "totals": {"tot_qty": 0, "tot_sales": 0, "tax": 0, "grand_total": 0, "tot_profit": 0, "tot_margin": 0.0},
                }
                st.rerun()
        with c_rank_box:
            rk_key = f"in_cust_rank_{s_key}"
            if st.session_state.get(rk_key) not in BULK_RANK_OPTIONS:
                st.session_state[rk_key] = EST_AUTO_BULK_LABEL
            st.selectbox("🏷️ 価格ランク一括指定", BULK_RANK_OPTIONS, key=rk_key, on_change=lambda: apply_rank_to_all_items(st.session_state[rk_key], _pricing_comp_target), label_visibility="collapsed")
        with c_btn_recalc:
            if st.button("🔄 優先順で再判定", key=f"btn_recalc_auto_{s_key}", use_container_width=True, help="全行を『加盟店価格ロット単価 ＞ 得意先ランク ＞ 登録無し(¥99,999)』で再計算します"):
                _recalc_items_for_customer(_pricing_comp_target)
                st.rerun()

        cols_order = ["選択", "商品コード", "商品名", "JANコード", "最低下代", "適用ランク", "数量", "見積単価", "合計金額", "単価原価", "粗利額", "粗利率"]
        if st.session_state[k_items]:
            raw_items_df = pd.DataFrame(st.session_state[k_items])
            for c in cols_order:
                if c not in raw_items_df.columns:
                    raw_items_df[c] = False if c == "選択" else ("ロット単価" if c == "適用ランク" else ("-" if c == "粗利率" else 0))
            raw_items_df["数量"] = raw_items_df["数量"].apply(lambda x: max(1, int(clean_num(x))))
            raw_items_df["最低下代"] = raw_items_df["最低下代"].apply(lambda x: int(clean_num(x)))
            raw_items_df["見積単価"] = raw_items_df["見積単価"].apply(lambda x: int(clean_num(x)))
            raw_items_df["単価原価"] = raw_items_df["単価原価"].apply(lambda x: int(clean_num(x)))
            raw_items_df["合計金額"] = raw_items_df["数量"] * raw_items_df["見積単価"]
            raw_items_df["粗利額"] = raw_items_df["合計金額"] - (raw_items_df["数量"] * raw_items_df["単価原価"])
            raw_items_df["粗利率"] = raw_items_df.apply(lambda r: f"{(r['粗利額'] / r['合計金額'] * 100):.1f}%" if r['合計金額'] > 0 else "-", axis=1)
            raw_items_df = raw_items_df[cols_order]
        else:
            raw_items_df = pd.DataFrame([{"選択": False, "商品コード": "", "商品名": "", "JANコード": "", "最低下代": 0, "適用ランク": "ロット単価", "数量": 1, "見積単価": 0, "合計金額": 0, "単価原価": 0, "粗利額": 0, "粗利率": "-"}], columns=cols_order)

        edited_df = st.data_editor(
            raw_items_df,
            column_config={
                "選択": st.column_config.CheckboxColumn("選択", default=False, width="small"),
                "商品コード": st.column_config.SelectboxColumn("商品コード（検索・選択）", options=all_calc_codes, required=True, width="medium"),
                "商品名": st.column_config.TextColumn("商品名", width="large"),
                "JANコード": st.column_config.TextColumn("JANコード"),
                "最低下代": st.column_config.NumberColumn("最低下代", disabled=True, format="¥%d"),
                "適用ランク": st.column_config.SelectboxColumn("適用ランク (▼)", options=STANDARD_RANKS, width="medium"),
                "数量": st.column_config.NumberColumn("数量", min_value=1, step=1),
                "見積単価": st.column_config.NumberColumn("見積単価（円）", min_value=0, step=10, format="¥%d"),
                "合計金額": st.column_config.NumberColumn("合計金額", disabled=True, format="¥%d"),
                "単価原価": st.column_config.NumberColumn("単価原価", format="¥%d"),
                "粗利額": st.column_config.NumberColumn("粗利額", disabled=True, format="¥%d"),
                "粗利率": st.column_config.TextColumn("粗利率", disabled=True)
            },
            num_rows="dynamic", use_container_width=True, hide_index=True, key=f"quote_editor_{s_key}_{st.session_state[k_ver]}"
        )

        updated_records, needs_rerun = [], False
        for idx_e, row_e in edited_df.iterrows():
            is_selected = bool(row_e.get("選択", False))
            if trigger_delete_selected and is_selected:
                needs_rerun = True
                continue
            c_code = str(row_e["商品コード"]).strip() if pd.notna(row_e["商品コード"]) else ""
            if not c_code or c_code == "None" or c_code in EST_EXCLUDED_SKUS: continue

            prev_rec = st.session_state[k_items][idx_e] if idx_e < len(st.session_state[k_items]) else {}
            prev_code = str(prev_rec.get("商品コード", "")).strip()
            prev_rank = str(prev_rec.get("適用ランク", "ロット単価")).strip()
            prev_qty = int(clean_num(prev_rec.get("数量", 1)))
            prev_price = int(clean_num(prev_rec.get("見積単価", 0)))

            cur_qty = max(1, int(clean_num(row_e.get("数量", 1))))
            cur_rank = str(row_e.get("適用ランク", "ロット単価")).strip() if pd.notna(row_e.get("適用ランク")) else "ロット単価"
            cur_price = int(clean_num(row_e.get("見積単価", 0)))
            cur_cost = int(clean_num(row_e.get("単価原価", 0)))
            cur_name = str(row_e.get("商品名", "")).strip() if pd.notna(row_e.get("商品名")) else ""
            cur_jan = str(row_e.get("JANコード", "")).strip() if pd.notna(row_e.get("JANコード")) else ""
            cur_min = int(clean_num(row_e.get("最低下代", 0)))

            if c_code != prev_code or cur_price == 0:
                auto_name, auto_jan, auto_price, auto_cost, auto_min, applied_lbl = get_sku_details(c_code, "AUTO", _pricing_comp_target)
                cur_name, cur_jan, cur_price, cur_cost, cur_min, cur_rank = auto_name, str(auto_jan), int(auto_price), int(auto_cost), int(auto_min), applied_lbl
                needs_rerun = True
            else:
                if cur_rank != prev_rank:
                    if cur_rank != EST_MANUAL_LABEL:
                        _, _, auto_price, _, _, applied_lbl = get_sku_details(c_code, cur_rank, _pricing_comp_target)
                        cur_price, cur_rank = int(auto_price), applied_lbl
                    needs_rerun = True
                elif cur_price != prev_price:
                    if cur_rank == EST_UNREGISTERED_LABEL and cur_price != EST_UNREGISTERED_PRICE and cur_price > 0:
                        cur_rank = EST_MANUAL_LABEL
                    needs_rerun = True
                elif cur_qty != prev_qty:
                    needs_rerun = True
                if (not cur_name or cur_name in ("None", "nan", c_code)) or (not cur_jan or cur_jan in ("None", "nan")) or (cur_min == 0):
                    auto_name, auto_jan, _, auto_cost, auto_min, _ = get_sku_details(c_code, "AUTO", _pricing_comp_target)
                    if (not cur_name or cur_name in ("None", "nan", c_code)) and auto_name and auto_name != cur_name:
                        cur_name = auto_name
                        needs_rerun = True
                    if (not cur_jan or cur_jan in ("None", "nan")) and auto_jan and str(auto_jan) != cur_jan:
                        cur_jan = str(auto_jan)
                        needs_rerun = True
                    if int(auto_cost) > 0 and cur_cost == 0:
                        cur_cost = int(auto_cost)
                        needs_rerun = True
                    if cur_min == 0 and int(auto_min) > 0:
                        cur_min = int(auto_min)
                        needs_rerun = True

            new_total = cur_qty * cur_price
            new_profit = new_total - (cur_qty * cur_cost)
            updated_records.append({
                "選択": False if trigger_delete_selected else is_selected, "商品コード": c_code, "商品名": cur_name,
                "JANコード": cur_jan, "最低下代": cur_min, "適用ランク": cur_rank, "数量": cur_qty,
                "見積単価": cur_price, "合計金額": new_total, "単価原価": cur_cost, "粗利額": new_profit,
                "粗利率": f"{(new_profit / new_total * 100):.1f}%" if new_total > 0 else "-"
            })

        if trigger_delete_selected or needs_rerun or len(updated_records) != len(st.session_state[k_items]):
            st.session_state[k_items] = updated_records
            st.session_state[k_ver] += 1
            st.rerun()
        else:
            st.session_state[k_items] = updated_records

        # チャット側（AI営業アシスタント）へ現在値を自動連携するスナップショットを同期
        st.session_state["quote_simulator_live_ctx"] = {
            "staff": est_staff,
            "cust_comp": q_cust_comp,
            "cust_person": q_cust_person,
            "q_no": q_no,
            "q_date": str(q_date),
            "q_exp_date": str(q_exp_date),
            "q_payment": q_payment,
            "shipping_fee": int(clean_num(q_shipping_fee)),
            "items": [],
            "totals": {"tot_qty": 0, "tot_sales": 0, "tax": 0, "grand_total": 0, "tot_profit": 0, "tot_margin": 0.0},
        }

        if updated_records:
            calc_df = pd.DataFrame(updated_records)
            q_tot_qty, q_tot_unit_price, q_tot_sales, q_tot_profit = int(calc_df["数量"].sum()), int(calc_df["見積単価"].sum()), int(calc_df["合計金額"].sum()), int(calc_df["粗利額"].sum())
            q_tot_margin = (q_tot_profit / q_tot_sales * 100) if q_tot_sales > 0 else 0.0
            q_tax = int(round((q_tot_sales + q_shipping_fee) * 0.10))
            q_grand_total = q_tot_sales + q_shipping_fee + q_tax
            st.session_state["quote_simulator_live_ctx"] = {
                "staff": est_staff,
                "cust_comp": q_cust_comp,
                "cust_person": q_cust_person,
                "q_no": q_no,
                "q_date": str(q_date),
                "q_exp_date": str(q_exp_date),
                "q_payment": q_payment,
                "shipping_fee": int(clean_num(q_shipping_fee)),
                "items": [dict(r) for r in updated_records],
                "totals": {
                    "tot_qty": q_tot_qty,
                    "tot_sales": q_tot_sales,
                    "tax": q_tax,
                    "grand_total": q_grand_total,
                    "tot_profit": q_tot_profit,
                    "tot_margin": round(q_tot_margin, 2),
                },
            }

            render_parent_sku_color_replace_panel(
                s_key=s_key,
                target_comp=_pricing_comp_target,
                updated_records=updated_records,
                all_calc_codes=all_calc_codes,
                jan_master_dict=jan_master_dict,
                jan_title_dict=jan_title_dict,
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                get_sku_details_fn=get_sku_details,
                k_items=k_items,
                k_ver=k_ver,
            )

            _unreg_skus = list(dict.fromkeys(
                str(r["商品コード"]) for r in updated_records
                if r.get("適用ランク") == EST_UNREGISTERED_LABEL or int(clean_num(r.get("見積単価", 0))) == EST_UNREGISTERED_PRICE
            ))
            if _unreg_skus:
                st.warning(
                    f"⚠️ **価格未登録（`登録無し` / `¥99,999`）の商品が {len(_unreg_skus)} 品目あります：** `{', '.join(_unreg_skus)}`  \n"
                    f"下の **過去見積・過去売上ガイド** から1クリック採用するか、表の **「適用ランク」／「見積単価」** を直接修正してください。"
                )
                render_unregistered_99999_price_guide(
                    s_key=s_key,
                    target_comp=q_cust_comp,
                    unreg_skus=_unreg_skus,
                    saved_estimates=st.session_state.saved_estimates,
                    df=df,
                    cost_master_dict=cost_master_dict,
                    member_default_min_map=member_default_min_map,
                    jan_master_dict=jan_master_dict,
                    norm_comp_fn=_norm_comp_key_strict,
                    k_items=k_items,
                    k_ver=k_ver,
                    render_universal_table_fn=render_universal_table,
                    unregistered_price=EST_UNREGISTERED_PRICE,
                )

            st.markdown(f"""
            <div class="total-card" style="margin-top:10px;">
                <b>数量合計:</b> <span style="font-size:16px; font-weight:bold; color:#1a73e8;">{q_tot_qty:,} 個</span> &nbsp;|&nbsp;
                <b>税抜商品計:</b> <span style="font-size:16px; font-weight:bold;">¥{q_tot_sales:,}</span> &nbsp;|&nbsp;
                <b>送料(税抜):</b> ¥{q_shipping_fee:,} &nbsp;|&nbsp;
                <b>消費税:</b> ¥{q_tax:,} &nbsp;|&nbsp;
                <b>税込合計額:</b> <span style="color:#d93025; font-size:18px; font-weight:bold;">¥{q_grand_total:,}</span> &nbsp;|&nbsp;
                <b>粗利額:</b> <span style="color:#188038; font-size:16px; font-weight:bold;">¥{q_tot_profit:,}</span> (粗利率: <b>{q_tot_margin:.1f}%</b>)
            </div>
            """, unsafe_allow_html=True)

            row_cust_master = (
                cust_lookup.get(_pricing_comp_target)
                or cust_lookup.get(q_cust_comp)
                or est_cust_lookup_norm.get(_norm_comp_key_strict(q_cust_comp))
                or {}
            )
            def _cm_str(k_col, default_v=""):
                v = row_cust_master.get(k_col, None) if isinstance(row_cust_master, (dict, pd.Series)) else None
                if v is None or (isinstance(v, float) and math.isnan(v)):
                    return default_v
                s = str(v).strip()
                return default_v if (not s or s.lower() == "nan") else s
            _raw_cid = _cm_str("加盟店ID", _cm_str("顧客ID", ""))
            cust_id_val = _raw_cid.replace(".0", "") if _raw_cid else -1
            cust_sei_val = _cm_str("責任者姓", "ご担当者")
            cust_mei_val = _cm_str("責任者名", "様")
            cust_k_sei = _cm_str("責任者姓カナ", _cm_str("マチダ", ""))
            cust_k_mei = _cm_str("責任者名カナ", "")
            cust_email_val = _cm_str("メールアドレス", "")
            cust_fax_val = _cm_str("FAX番号", "")
            cust_pref_val = _cm_str("都道府県", "")
            cust_addr1_val = _cm_str("住所１", q_cust_addr)
            cust_addr2_val = _cm_str("住所２", "")
            cust_rank_label = _cm_str("加盟店ランク", "登録無し")

            current_estimate_obj = {
                "id": len(st.session_state.saved_estimates) + 840, "q_no": q_no, "staff": est_staff,
                "created_at": _now_jst_safe().strftime("%Y/%m/%d %H:%M"), "q_date": q_date.strftime("%Y/%m/%d"),
                "q_exp_date": q_exp_date.strftime("%Y/%m/%d"), "payment": q_payment, "cust_id": cust_id_val,
                "cust_comp": q_cust_comp, "cust_person": q_cust_person, "cust_sei": cust_sei_val, "cust_mei": cust_mei_val,
                "cust_kana_sei": cust_k_sei, "cust_kana_mei": cust_k_mei, "cust_post": q_cust_post, "cust_pref": cust_pref_val,
                "cust_addr": q_cust_addr, "cust_addr1": cust_addr1_val, "cust_addr2": cust_addr2_val, "cust_tel": ship_cust_tel,
                "cust_fax": cust_fax_val, "cust_email": cust_email_val, "rank_name": cust_rank_label, "ship_comp": ship_cust_comp,
                "ship_person": ship_cust_person, "ship_sei": cust_sei_val, "ship_mei": cust_mei_val, "ship_post": ship_cust_post,
                "ship_pref": cust_pref_val, "ship_addr": ship_cust_addr, "ship_addr1": ship_cust_addr, "ship_addr2": "",
                "ship_tel": ship_cust_tel, "shipping_fee": q_shipping_fee, "cod_fee": 0, "sub_total": q_tot_sales,
                "tax": q_tax, "grand_total": q_grand_total, "memo": q_memo, "hitokoto": q_staff_memo, "items": updated_records
            }

            def generate_quote_excel_exact_style(df_calc):
                return generate_quote_excel_bytes(
                    df_calc,
                    {
                        "q_cust_post": q_cust_post,
                        "q_cust_addr": q_cust_addr,
                        "q_cust_comp": q_cust_comp,
                        "q_cust_person": q_cust_person,
                        "q_grand_total": q_grand_total,
                        "q_payment": q_payment,
                        "ship_cust_post": ship_cust_post,
                        "ship_cust_addr": ship_cust_addr,
                        "ship_cust_comp": ship_cust_comp,
                        "ship_cust_person": ship_cust_person,
                        "ship_cust_tel": ship_cust_tel,
                        "q_date": q_date,
                        "q_no": q_no,
                        "q_exp_date": q_exp_date,
                        "q_tot_qty": q_tot_qty,
                        "q_tot_unit_price": q_tot_unit_price,
                        "q_tot_sales": q_tot_sales,
                        "q_shipping_fee": q_shipping_fee,
                        "q_tax": q_tax,
                    },
                    hanko_bytes=hanko_bytes,
                )

            hanko_base64 = _encode_hanko_b64_cached(hanko_bytes)
            pdf_rows_html = "".join([
                f"<tr><td style='text-align:center;'>{idx + 1}</td><td style='text-align:left;'>{r['商品名']} ({r['商品コード']})</td>"
                f"<td style='text-align:center;'>{r['JANコード']}</td><td style='text-align:right;'>{r['数量']:,}</td>"
                f"<td style='text-align:right;'>¥{r['見積単価']:,}</td><td style='text-align:right;'>¥{r['合計金額']:,}</td></tr>"
                for idx, r in calc_df.iterrows()
            ])
            hanko_img_tag = f'<img src="data:image/png;base64,{hanko_base64}" style="position:absolute; right:15px; top:5px; width:75px; height:75px; opacity:0.92;" />' if hanko_bytes else ''

            pdf_template_html = f"""
            <!DOCTYPE html><html><head><meta charset="utf-8"><title>御見積書_{q_cust_comp}</title>
            <style>
                @media print {{ @page {{ size: A4 portrait; margin: 12mm; }} body {{ -webkit-print-color-adjust: exact; }} .no-print {{ display: none !important; }} }}
                body {{ font-family: "Yu Gothic", "Meiryo", sans-serif; color: #111827; padding: 10px; max-width: 800px; margin: 0 auto; }}
                .title {{ text-align: center; font-size: 26px; font-weight: bold; letter-spacing: 12px; padding-bottom: 6px; border-bottom: 2px solid #111; margin-bottom: 20px; }}
                .header-flex {{ display: flex; justify-content: space-between; margin-bottom: 15px; }}
                .cust-area {{ font-size: 14px; line-height: 1.6; width: 55%; }}
                .cust-comp, .cust-person {{ font-size: 17px; font-weight: bold; margin-top: 2px; }}
                .company-area {{ position: relative; font-size: 12px; line-height: 1.5; width: 45%; padding-left: 20px; }}
                .company-name {{ font-size: 15px; font-weight: bold; }}
                .section-header {{ background: #e5e7eb; border: 1px solid #9ca3af; padding: 4px 10px; font-weight: bold; font-size: 14px; margin-top: 15px; margin-bottom: 10px; }}
                .content-box {{ font-size: 14px; line-height: 1.8; margin-left: 10px; }}
                .quote-table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 13px; }}
                .quote-table th {{ background: #f3f4f6; border: 1px solid #9ca3af; padding: 7px 6px; }}
                .quote-table td {{ border: 1px solid #d1d5db; padding: 7px 8px; font-variant-numeric: tabular-nums; }}
                .summary-table {{ width: 340px; margin-left: auto; margin-top: 10px; border-collapse: collapse; font-size: 13px; }}
                .summary-table td {{ border: 1px solid #9ca3af; padding: 6px 10px; }}
                .btn-print {{ background: #2563eb; color: #fff; padding: 10px 22px; border: none; border-radius: 6px; font-size: 15px; font-weight: bold; cursor: pointer; }}
            </style></head><body>
                <div class="no-print" style="text-align:right; margin-bottom:12px;"><button class="btn-print" onclick="window.print();">🖨️ PDFとして保存 / 印刷する</button></div>
                <div class="title">見積書</div>
                <div class="header-flex">
                    <div class="cust-area"><div>{'〒 ' + q_cust_post if q_cust_post else ''}</div><div>{q_cust_addr}</div><div class="cust-comp">{q_cust_comp}</div><div class="cust-person">{q_cust_person}</div></div>
                    <div class="company-area">{hanko_img_tag}<div class="company-name">スマイルキッズ株式会社</div><div>住所: 〒537-0003 大阪市東成区神路4丁目3番18号</div><div>TEL : 06-6976-1371 &nbsp; FAX : 06-6976-8940</div></div>
                </div>
                <div class="section-header">見積内容</div>
                <div class="content-box"><div>■見積金額 : <b>{q_grand_total:,} 円</b> (税込)</div><div>■お支払い方法 : {q_payment}</div></div>
                <table class="quote-table"><thead><tr><th style="width:35px;">No.</th><th>品名・規格</th><th style="width:140px;">JANコード</th><th style="width:75px;">数量</th><th style="width:90px;">単価</th><th style="width:105px;">金額</th></tr></thead>
                <tbody>{pdf_rows_html}<tr style="background:#f9fafb; font-weight:bold; border-top:2px solid #9ca3af;"><td colspan="3" style="text-align:center;">小計 / 合計</td><td style="text-align:right;">{q_tot_qty:,}</td><td style="text-align:right;">¥{q_tot_unit_price:,}</td><td style="text-align:right;">¥{q_tot_sales:,}</td></tr></tbody></table>
                <table class="summary-table">
                    <tr><td style="background:#f3f4f6; text-align:center; font-weight:bold;">税抜金額合計</td><td style="text-align:right; font-weight:bold;">¥{q_tot_sales:,}</td></tr>
                    <tr><td style="background:#f3f4f6; text-align:center; font-weight:bold;">送料 (税抜)</td><td style="text-align:right; font-weight:bold;">¥{q_shipping_fee:,}</td></tr>
                    <tr><td style="background:#f3f4f6; text-align:center; font-weight:bold;">消費税 (10%)</td><td style="text-align:right; font-weight:bold;">¥{q_tax:,}</td></tr>
                    <tr style="background:#f9fafb;"><td style="background:#e5e7eb; text-align:center; font-weight:bold; font-size:14px;">税込合計金額</td><td style="text-align:right; font-weight:bold; font-size:15px; color:#d93025;">¥{q_grand_total:,}</td></tr>
                </table>
            </body></html>
            """

            next_smaregi_id = get_next_smaregi_order_id()

            st.caption(f"🔢 **スマレジ注文番号（AR列）自動採番中**：今回の出力番号 **`{next_smaregi_id}`**（ルール：`西暦下1桁`＋`月日`＋`800番台連番`／CSV出力のたびに 800 ➔ 801 ➔ 802… と自動で＋1カウントアップし、翌日は 800 からリセットされます）")

            file_prefix = q_cust_comp.replace(' ', '_') if q_cust_comp else "御見積書"
            btn_c1, btn_c2, btn_c3 = st.columns([1.4, 1.4, 1.8])
            with btn_c1:
                if st.button("💾 この見積を保存して一覧へ登録", use_container_width=True, key=f"save_btn_{s_key}"):
                    st.session_state.saved_estimates = upsert_saved_quote(current_estimate_obj)
                    _q_ok, _q_err = (get_last_quote_save_status() if callable(get_last_quote_save_status) else (True, ""))
                    if _q_ok:
                        st.success("✅ 保存済み見積一覧に登録しました！（Googleドライブ同期＆バックアップ済）")
                    else:
                        st.error(
                            "🚨 **Googleドライブへの見積保存に失敗しました（コード更新・再起動すると消える可能性があります）**\n\n"
                            f"原因: `{_q_err or 'アップロード失敗'}`\n\n"
                            "※ Googleドライブの権限・通信状態を確認し、もう一度保存ボタンを押してください。"
                        )
            with btn_c2:
                st.download_button(
                    label="📥 御見積書（Excel・角印付き）",
                    data=lambda _cdf=calc_df: generate_quote_excel_exact_style(_cdf),
                    file_name=f"御見積書_{file_prefix}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True, key=f"dl_excel_{s_key}"
                )
            with btn_c3:
                st.download_button(
                    label=f"🛒 注文確定：スマレジCSV出力 (注文番号:{next_smaregi_id})",
                    data=lambda _obj=current_estimate_obj, _oid=next_smaregi_id: create_smaregi_order_csv_bytes(
                        _obj, raw_prod_title_map, jan_std_price_dict, override_ec_order_id=_oid
                    ),
                    file_name=f"order_{next_smaregi_id}_{_now_jst_safe().strftime('%Y%m%d_%H%M')}.csv",
                    mime="text/csv", type="primary", use_container_width=True,
                    key=f"dl_csv_{s_key}_{next_smaregi_id}",
                    on_click=_consume_smaregi_order_id,
                    args=(next_smaregi_id,)
                )
            st.write("")
            with st.expander("👁️ PDFプレビュー表示＆ワンクリックPDF保存（クリックして開く）", expanded=False):
                components.html(pdf_template_html, height=720, scrolling=True)

            render_quote_copilot_assistant_panel(
                s_key=s_key,
                quote_ctx=st.session_state["quote_simulator_live_ctx"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                inv_files_meta=inv_files_meta,
                b2b_cache_dict=_get_b2b_cache_lazy(),
                render_universal_table_fn=render_universal_table,
            )
        else:
            st.caption("💡 上の見積リストに商品コードを1件以上追加すると、**御見積書（Excel・角印付き）**・**👁️ PDFプレビュー＆PDF保存**・**スマレジCSV出力** が有効になります。")
            eb1, eb2, eb3 = st.columns([1.4, 1.4, 1.8])
            with eb1:
                st.button("💾 この見積を保存して一覧へ登録", disabled=True, use_container_width=True, key=f"save_btn_empty_{s_key}")
            with eb2:
                st.button("📥 御見積書（Excel・角印付き）", disabled=True, use_container_width=True, key=f"dl_excel_empty_{s_key}")
            with eb3:
                st.button("🛒 注文確定：スマレジCSV出力", disabled=True, use_container_width=True, key=f"dl_csv_empty_{s_key}")
            with st.expander("👁️ PDFプレビュー表示＆ワンクリックPDF保存（商品を追加すると表示されます）", expanded=False):
                st.info("上の見積リストに商品を追加すると、ここに角印付き御見積書のPDFプレビューとワンクリックPDF保存ボタンが表示されます。")

            render_quote_copilot_assistant_panel(
                s_key=s_key,
                quote_ctx=st.session_state["quote_simulator_live_ctx"],
                logi_inv_map=logi_inv_map,
                yayoi_kakuho_map=yayoi_kakuho_map,
                hacchu_master_map=hacchu_master_map,
                jan_title_dict=jan_title_dict,
                inv_files_meta=inv_files_meta,
                b2b_cache_dict=_get_b2b_cache_lazy(),
                render_universal_table_fn=render_universal_table,
            )

    elif tab_choice.startswith("📋"):
        _lh1, _lh2 = st.columns([3.0, 1.3])
        with _lh1:
            st.markdown(f"##### 📋 保存済み見積一覧（担当: {est_staff}）")
        with _lh2:
            if st.button("🔄 最新一覧をDriveから再読込", use_container_width=True, key=f"reload_saved_quotes_btn_{s_key}"):
                try:
                    st.session_state.saved_estimates = load_saved_quotes(prefer_drive=True)
                except TypeError:
                    st.session_state.saved_estimates = load_saved_quotes()
                st.toast(f"✅ 保存済み見積を最新化しました（全{len(st.session_state.saved_estimates)}件）")
                st.rerun()
        if not staff_Filter_list:
            st.info(f"担当「{est_staff}」の保存された見積もりはありません。")
        else:
            saved_next_smaregi_id = get_next_smaregi_order_id()
            st.caption(f"🔢 **つぎのスマレジCSV注文番号（AR列）：** **`{saved_next_smaregi_id}`**（出力するたびに 800 ➔ 801 ➔ 802… と自動で＋1カウントアップします）")
            search_est_kw = st.text_input("🔍 見積番号・会社名・商品名で絞り込み", placeholder="例: アーネスト, ナスコム, ABA-105...")
            for idx_q, est in enumerate(st.session_state.saved_estimates):
                if est_staff != "（すべて表示）" and est.get("staff", "") != est_staff and (est_staff not in str(est.get("hitokoto", ""))):
                    continue
                if search_est_kw.strip() and search_est_kw.strip() not in json.dumps(est, ensure_ascii=False):
                    continue

                est_comp_name = est.get("cust_comp", "") or est.get("ship_comp", "")
                matched_grp = lookup_group_info_by_comp(est_comp_name, member_group_master_dict)
                g_no_est = matched_grp.get("group_no", "")
                m_cd_est = matched_grp.get("member_code", "")
                grp_badge_str = f" &nbsp;|&nbsp; <span style='color:#1d4ed8; font-size:12px;'>[グループ連番: <b>{g_no_est or '未検出'}</b> / 加盟店コード: <b>{m_cd_est or '未検出'}</b>]</span>"

                st.markdown(f"""
                <div class="est-card"><div class="est-header">
                    <div><span class="badge-green">店</span> &nbsp;<b>見積番号: {est.get('q_no', '')}</b> &nbsp;|&nbsp; <b>担当:</b> {est.get('staff', est_staff)} &nbsp;|&nbsp; <b>見積日時:</b> {est.get('created_at', '')}{grp_badge_str}</div>
                    <div><b>税込見積総額:</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">¥{int(est.get('grand_total', 0)):,}</span></div>
                </div></div>
                """, unsafe_allow_html=True)

                c_info1, c_info2, c_items = st.columns([1.5, 1.5, 2.5])
                with c_info1:
                    st.markdown("**【宛先情報】**")
                    st.write(f"🏢 **{est.get('cust_comp', '')}** / 👤 {est.get('cust_person', '')}")
                    st.write(f"〒{est.get('cust_post', '')} {est.get('cust_addr', '')}")
                with c_info2:
                    st.markdown("**【お届け先・備考】**")
                    st.write(f"🏢 {est.get('ship_comp', '')}")
                    if est.get('memo'): st.info(f"伝達事項: {est.get('memo')}")
                with c_items:
                    items_df = pd.DataFrame(est.get("items", []))
                    if not items_df.empty:
                        st.dataframe(items_df[[c for c in ["商品コード", "商品名", "数量", "見積単価", "合計金額", "粗利額", "粗利率"] if c in items_df.columns]], use_container_width=True, hide_index=True)

                b_col1, b_col_lot_mode, b_col_lot_dl, b_col2, b_col3 = st.columns([1.8, 0.9, 1.9, 1.3, 0.8])
                with b_col1:
                    st.download_button(
                        label=f"🛒 注文確定：スマレジCSV出力 ({saved_next_smaregi_id})",
                        data=lambda _est=est, _oid=saved_next_smaregi_id: create_smaregi_order_csv_bytes(
                            _est, raw_prod_title_map, jan_std_price_dict, override_ec_order_id=_oid
                        ),
                        file_name=f"order_{saved_next_smaregi_id}_{_now_jst_safe().strftime('%Y%m%d_%H%M')}.csv",
                        mime="text/csv", use_container_width=True,
                        key=f"dl_saved_csv_{idx_q}_{est.get('q_no')}_{saved_next_smaregi_id}",
                        on_click=_consume_smaregi_order_id,
                        args=(saved_next_smaregi_id,)
                    )
                with b_col_lot_mode:
                    sel_est_ctrl = st.selectbox(
                        "A列区分",
                        ["更新 (u)", "新規 (n)"],
                        index=0,
                        key=f"est_lot_ctrl_{idx_q}_{est.get('q_no')}",
                        label_visibility="collapsed"
                    )
                with b_col_lot_dl:
                    ctrl_code = "n" if "n" in sel_est_ctrl else "u"
                    st.download_button(
                        label="🏷️ 価格登録CSV出力 (lotmember)",
                        data=lambda _items=est.get("items", []), _gn=g_no_est, _mc=m_cd_est, _cc=ctrl_code: create_lotmember_csv_bytes(
                            _items, _gn, _mc, lotmember_sku_meta_dict, default_ctrl=_cc
                        ),
                        file_name="item_class_lotmember.csv",
                        mime="text/csv",
                        type="primary",
                        use_container_width=True,
                        key=f"dl_saved_lotcsv_{idx_q}_{est.get('q_no')}"
                    )
                with b_col2:
                    if st.button("✏️ 編集画面に読込", use_container_width=True, key=f"load_est_{idx_q}"):
                        st.session_state["load_target_estimate"] = est
                        st.rerun()
                _est_del_key = f"_confirm_del_est_{idx_q}_{est.get('q_no', '')}"
                with b_col3:
                    if st.button("🗑️ 削除", use_container_width=True, key=f"del_est_{idx_q}"):
                        st.session_state[_est_del_key] = True
                        st.rerun()
                if st.session_state.get(_est_del_key):
                    dc_warn, dc_yes, dc_no = st.columns([3.4, 1.3, 1.0])
                    with dc_warn:
                        st.warning(f"⚠️ 見積番号 **{est.get('q_no', '')}**（{est.get('cust_comp', '')}）を本当に削除しますか？")
                    with dc_yes:
                        st.write("")
                        st.markdown("<span class='asahi-danger-btn-marker' style='display:none;'></span>", unsafe_allow_html=True)
                        if st.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key=f"del_est_yes_{idx_q}"):
                            st.session_state.pop(_est_del_key, None)
                            st.session_state.saved_estimates = delete_saved_quote(est)
                            _d_ok, _d_err = (get_last_quote_save_status() if callable(get_last_quote_save_status) else (True, ""))
                            if not _d_ok:
                                st.error(f"🚨 Googleドライブからの削除反映に失敗しました: `{_d_err}`")
                            else:
                                st.rerun()
                    with dc_no:
                        st.write("")
                        if st.button("キャンセル", use_container_width=True, key=f"del_est_no_{idx_q}"):
                            st.session_state.pop(_est_del_key, None)
                            st.rerun()
                st.markdown("<hr style='margin:12px 0; border:0; border-top:1px dashed #cbd5e1;'>", unsafe_allow_html=True)

    st.stop()