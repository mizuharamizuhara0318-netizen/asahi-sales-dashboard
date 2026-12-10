import glob
import io
import json
import os
import re
import time
from datetime import datetime, timedelta

import pandas as pd
import streamlit as st

from core.normalizers import (
    clean_num,
    clean_code_str,
    _is_amazon_ad_csv_name,
    _now_jst_safe,
)
from exports.excel_export import generate_excel_bytes


def _sync_fba_shipments_from_gdrive_light(ctx, force=False):
    BASE_SHARE = ctx['BASE_SHARE']
    IS_STAFF_ROLE = bool(ctx.get('IS_STAFF_ROLE', False))
    AMZ_SHIP_CACHE_DIR = ctx['AMZ_SHIP_CACHE_DIR']
    get_gdrive_service_and_folder = ctx['get_gdrive_service_and_folder']
    """Amazon FBA出荷画面専用の軽量Googleドライブ自動同期（アマゾン出荷フォルダのCSVを同期）"""
    local_ship_dir = os.path.join(BASE_SHARE, "アマゾン出荷")
    if (not force) and os.path.exists(local_ship_dir):
        return False
    if IS_STAFF_ROLE and (not force) and glob.glob(os.path.join(AMZ_SHIP_CACHE_DIR, "*.csv")):
        return False

    now_ts = time.time()
    last_ts = st.session_state.get("_last_fba_ship_sync_ts", 0)
    if (not force) and (now_ts - last_ts < 300):
        return False

    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id:
        return False

    try:
        from googleapiclient.http import MediaIoBaseDownload
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        meta_path = os.path.join(AMZ_SHIP_CACHE_DIR, "_fba_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}

        q_sub = (
            f"'{folder_id}' in parents and name = 'アマゾン出荷' "
            f"and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
        )
        sub_folders = service.files().list(
            q=q_sub,
            fields="files(id, name)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])

        if not sub_folders:
            st.session_state["_last_fba_ship_sync_ts"] = now_ts
            return False

        downloaded = []
        current_names = set()
        for sf in sub_folders:
            sf_id = sf["id"]
            page_tok = None
            while True:
                res = service.files().list(
                    q=f"'{sf_id}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType, modifiedTime, shortcutDetails)",
                    pageSize=200,
                    pageToken=page_tok,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                ).execute()
                for it in res.get("files", []):
                    mtype = it.get("mimeType", "")
                    if mtype == "application/vnd.google-apps.folder":
                        continue
                    fname = it.get("name", "")
                    fid = it["id"]
                    mtime = it.get("modifiedTime", "")
                    if mtype == "application/vnd.google-apps.shortcut":
                        t_id = (it.get("shortcutDetails") or {}).get("targetId")
                        if t_id:
                            fid = t_id
                            try:
                                tm = service.files().get(
                                    fileId=fid,
                                    fields="name, modifiedTime",
                                    supportsAllDrives=True,
                                ).execute()
                                mtime = tm.get("modifiedTime", mtime)
                            except Exception:
                                pass
                    if not fname.lower().endswith(".csv"):
                        continue
                    _now_fj = _now_jst_safe()
                    _prev_fj = _now_fj.replace(day=1) - timedelta(days=1)
                    _rec_f_pref = (
                        f"{_now_fj.year:04d}年{_now_fj.month:02d}月",
                        f"{_prev_fj.year:04d}年{_prev_fj.month:02d}月",
                    )
                    if (not force) and (not any(fname.startswith(p) for p in _rec_f_pref)) and ("手数料見積" not in fname):
                        continue
                    current_names.add(fname)
                    dst_p = os.path.join(AMZ_SHIP_CACHE_DIR, fname)
                    if force or (not os.path.exists(dst_p)) or local_meta.get(fid) != mtime:
                        req = service.files().get_media(fileId=fid, supportsAllDrives=True)
                        buf = io.BytesIO()
                        dl = MediaIoBaseDownload(buf, req)
                        done = False
                        while not done:
                            _, done = dl.next_chunk()
                        tmp_p = f"{dst_p}.tmp"
                        with open(tmp_p, "wb") as f_out:
                            f_out.write(buf.getvalue())
                        os.replace(tmp_p, dst_p)
                        local_meta[fid] = mtime
                        downloaded.append(fname)
                page_tok = res.get("nextPageToken")
                if not page_tok:
                    break

        for old_f in glob.glob(os.path.join(AMZ_SHIP_CACHE_DIR, "*.csv")):
            if os.path.isfile(old_f) and os.path.basename(old_f) not in current_names:
                try:
                    os.remove(old_f)
                except Exception:
                    pass

        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump(local_meta, f, ensure_ascii=False, indent=2)
        st.session_state["_last_fba_ship_sync_ts"] = now_ts
        if downloaded:
            for _fn_fb in ("load_fba_detail_df", "load_fba_summary_df", "load_amz_order_detail_df", "load_amz_order_summary_df", "load_amz_fee_summary_map", "load_amz_fee_estimate_map"):
                _fo_fb = globals().get(_fn_fb)
                if _fo_fb is not None and hasattr(_fo_fb, "clear"):
                    try:
                        _fo_fb.clear()
                    except Exception:
                        pass
        return bool(downloaded)
    except Exception:
        st.session_state["_last_fba_ship_sync_ts"] = now_ts
        return False


def _parse_fba_ym_from_filename(fname):
    s = str(fname or "").replace("\\", "/")
    bn = os.path.basename(s)
    m = re.search(r"(20\d{2})[年\-_/\s]+(1[0-2]|0?[1-9])(?:月|(?!\d))", bn)
    if m:
        return f"{int(m.group(1)):04d}年{int(m.group(2)):02d}月"
    m_full = re.search(r"(20\d{2})[年\-_/\s]+(1[0-2]|0?[1-9])(?:月|(?!\d))", s)
    if m_full:
        return f"{int(m_full.group(1)):04d}年{int(m_full.group(2)):02d}月"
    return None


def discover_fba_shipment_files(ctx):
    BASE_SHARE = ctx['BASE_SHARE']
    AMZ_SHIP_CACHE_DIR = ctx['AMZ_SHIP_CACHE_DIR']
    """
    ローカル共有フォルダ（G:\マイドライブ\売上ダッシュボード\アマゾン出荷）および
    Googleドライブ同期キャッシュ（AMZ_SHIP_CACHE_DIR）から月別のFBA出荷CSVを検出する。
    同一ファイル名がある場合は更新日時(mtime)が新しい方を優先する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_by_name = {}
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "FBA出荷" not in bn:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if bn not in best_by_name or mt > best_by_name[bn][1]:
                best_by_name[bn] = (fp, mt)

    monthly_map = {}
    for bn, (fp, mt) in best_by_name.items():
        ym = _parse_fba_ym_from_filename(bn) or "不明月"
        rec = monthly_map.setdefault(ym, {"detail": None, "summary": None, "mtime": 0.0})
        if "明細" in bn:
            rec["detail"] = fp
        elif "集計" in bn or "SKU" in bn.upper():
            rec["summary"] = fp
        else:
            if not rec["detail"]:
                rec["detail"] = fp
        if mt > rec["mtime"]:
            rec["mtime"] = mt
    return monthly_map


def discover_amz_order_files(ctx):
    BASE_SHARE = ctx['BASE_SHARE']
    AMZ_SHIP_CACHE_DIR = ctx['AMZ_SHIP_CACHE_DIR']
    GDRIVE_SYNC_DIR = ctx['GDRIVE_SYNC_DIR']
    BASE_DIR = ctx['BASE_DIR']
    """
    注文ベースCSV（YYYY年MM月_Amazon注文明細.csv / YYYY年MM月_Amazon注文集計_SKU別.csv）を検出し、
    まだ注文ベースCSVが未出力の月については月次セラー売上CSV（YYYY年MM月_アマゾンセラー売上.csv）を
    フォールバック集計ソースとして自動検出する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_by_name = {}
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "Amazon注文" not in bn and "アマゾン注文" not in bn:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if bn not in best_by_name or mt > best_by_name[bn][1]:
                best_by_name[bn] = (fp, mt)

    monthly_map = {}
    for bn, (fp, mt) in best_by_name.items():
        ym = _parse_fba_ym_from_filename(bn) or "不明月"
        rec = monthly_map.setdefault(ym, {"detail": None, "summary": None, "sales_fallback": None, "mtime": 0.0})
        if "明細" in bn:
            rec["detail"] = fp
        elif "集計" in bn or "SKU" in bn.upper():
            rec["summary"] = fp
        else:
            if not rec["detail"]:
                rec["detail"] = fp
        if mt > rec["mtime"]:
            rec["mtime"] = mt

    # フォールバック：アマゾン売上フォルダ（直下＋年別サブフォルダ 20XX年）／同期キャッシュにある月次セラー売上CSVも検出
    sales_scan_targets = []
    amz_sales_root = os.path.join(BASE_SHARE, "アマゾン売上") if BASE_SHARE else ""
    if amz_sales_root and os.path.exists(amz_sales_root):
        sales_scan_targets.append((amz_sales_root, True, ""))
        try:
            for ent in sorted(os.listdir(amz_sales_root)):
                ent_p = os.path.join(amz_sales_root, ent)
                if os.path.isdir(ent_p) and re.match(r"^20\d{2}年?$", ent.strip()):
                    sales_scan_targets.append((ent_p, True, ent.strip()))
        except Exception:
            pass
    for flat_sd in (GDRIVE_SYNC_DIR, BASE_DIR):
        if flat_sd and os.path.exists(flat_sd):
            sales_scan_targets.append((flat_sd, False, ""))

    fb_rank_by_ym = {}
    for sd, is_amz_folder, parent_yr in sales_scan_targets:
        for fp in glob.glob(os.path.join(sd, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            bn_l = bn.lower()
            if (
                _is_amazon_ad_csv_name(fp)
                or "yayoi" in bn_l
                or "FBA出荷" in bn
                or "Amazon注文" in bn
                or "アマゾン注文" in bn
                or "Amazon手数料" in bn
                or "アマゾン手数料" in bn
                or bn_l.startswith(("order_", "item_class_lotmember"))
                or any(ng in bn for ng in ("ロジザード", "在庫", "ランク", "楽天"))
                or "item_list" in bn_l
            ):
                continue
            norm_bn = re.sub(r"^amz_", "", bn)
            if re.match(r"^\d{1,2}[-_]\d{1,2}\.csv$", norm_bn):
                continue
            if not (is_amz_folder or bn.startswith("amz_") or ("アマゾンセラー売上" in norm_bn)):
                continue
            ym = _parse_fba_ym_from_filename(norm_bn)
            if (not ym) and parent_yr:
                ym = _parse_fba_ym_from_filename(f"{parent_yr}/{norm_bn}")
            if not ym:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            cand_rank = (1 if "アマゾンセラー売上" in norm_bn else 0, mt)
            rec = monthly_map.setdefault(ym, {"detail": None, "summary": None, "sales_fallback": None, "mtime": 0.0})
            if ym not in fb_rank_by_ym or cand_rank > fb_rank_by_ym[ym]:
                fb_rank_by_ym[ym] = cand_rank
                rec["sales_fallback"] = fp
            if (not rec["detail"]) and (not rec["summary"]) and mt > rec["mtime"]:
                rec["mtime"] = mt

    return monthly_map


def _read_csv_flexible_fba(path):
    if not path or not os.path.exists(path):
        return pd.DataFrame()
    for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            df_r = pd.read_csv(path, encoding=enc, dtype=str, keep_default_na=False)
            if not df_r.empty or len(df_r.columns) > 0:
                df_r.columns = [str(c).strip() for c in df_r.columns]
                return df_r
        except Exception:
            continue
    return pd.DataFrame()


@st.cache_data(show_spinner=False, max_entries=16)
def load_fba_detail_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    for col in ("出荷数量", "商品金額", "商品税額", "配送料"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    for col in (
        "出荷日時(JST)", "出荷日", "Amazon注文番号", "出荷ID", "出荷明細ID",
        "SKU", "商品名", "通貨", "フルフィルメントセンター", "配送業者",
        "追跡番号", "配送チャネル", "お届け予定日"
    ):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


@st.cache_data(show_spinner=False, max_entries=16)
def load_fba_summary_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    for col in ("出荷件数", "出荷数量合計", "商品金額合計", "商品税額合計", "配送料合計"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    for col in ("SKU", "商品名"):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


@st.cache_data(show_spinner=False, max_entries=16)
def load_amz_order_detail_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    for col in ("注文数量", "商品金額(税込)", "商品金額(税抜)", "商品税額", "配送料"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    if "商品金額(税抜)" not in d.columns or (d["商品金額(税抜)"].sum() == 0 and d["商品金額(税込)"].sum() > 0):
        d["商品金額(税抜)"] = (d["商品金額(税込)"] / 1.10).round().astype(int)
    for col in (
        "注文日時(JST)", "注文日", "Amazon注文番号", "注文ステータス", "明細ステータス",
        "SKU", "ASIN", "商品名", "通貨", "金額種別", "B2B注文", "配送経路",
        "配送レベル", "都道府県", "販売チャネル"
    ):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


@st.cache_data(show_spinner=False, max_entries=16)
def load_amz_order_summary_df(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    if d.empty:
        return pd.DataFrame()
    # 月次セラー売上CSV（フォールバック）形式の自動変換にも対応
    if "注文数量合計" not in d.columns and "注文された商品点数" in d.columns:
        out = pd.DataFrame()
        out["SKU"] = d["SKU"].astype(str).str.strip() if "SKU" in d.columns else d.iloc[:, 0].astype(str).str.strip()
        out["ASIN"] = d["（子）ASIN"].astype(str).str.strip() if "（子）ASIN" in d.columns else ""
        out["商品名"] = d["タイトル"].astype(str).str.strip() if "タイトル" in d.columns else out["SKU"]
        out["注文明細件数"] = d["注文品目総数"].apply(lambda x: int(round(clean_num(x)))) if "注文品目総数" in d.columns else 0
        out["注文数量合計"] = d["注文された商品点数"].apply(lambda x: int(round(clean_num(x))))
        out["商品金額合計(税込)"] = d["注文商品の売上額"].apply(lambda x: int(round(clean_num(x)))) if "注文商品の売上額" in d.columns else 0
        out["商品金額合計(税抜)"] = (out["商品金額合計(税込)"] / 1.10).round().astype(int)
        out["商品税額合計"] = (out["商品金額合計(税込)"] - out["商品金額合計(税抜)"]).clip(lower=0)
        out["配送料合計"] = 0
        out["B2B数量合計"] = d["注文された商品点数 - B2B"].apply(lambda x: int(round(clean_num(x)))) if "注文された商品点数 - B2B" in d.columns else 0
        return out[out["SKU"].ne("") & ~out["SKU"].isin(["nan", "None"])].reset_index(drop=True)

    for col in ("注文明細件数", "注文数量合計", "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"):
        if col in d.columns:
            d[col] = d[col].apply(lambda x: int(round(clean_num(x))))
        else:
            d[col] = 0
    if d["商品金額合計(税抜)"].sum() == 0 and d["商品金額合計(税込)"].sum() > 0:
        d["商品金額合計(税抜)"] = (d["商品金額合計(税込)"] / 1.10).round().astype(int)
    for col in ("SKU", "ASIN", "商品名"):
        if col not in d.columns:
            d[col] = ""
        else:
            d[col] = d[col].astype(str).str.strip()
    return d


def build_fba_sku_summary_from_detail(detail_df):
    if detail_df is None or detail_df.empty:
        return pd.DataFrame(columns=["SKU", "商品名", "出荷件数", "出荷数量合計", "商品金額合計", "商品税額合計", "配送料合計"])
    g = (
        detail_df.groupby("SKU", as_index=False)
        .agg(
            商品名=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            出荷件数=("Amazon注文番号", "count"),
            出荷数量合計=("出荷数量", "sum"),
            商品金額合計=("商品金額", "sum"),
            商品税額合計=("商品税額", "sum"),
            配送料合計=("配送料", "sum"),
        )
        .sort_values(["出荷数量合計", "商品金額合計"], ascending=[False, False])
        .reset_index(drop=True)
    )
    return g


def build_amz_order_summary_from_detail(detail_df):
    if detail_df is None or detail_df.empty:
        return pd.DataFrame(
            columns=["SKU", "ASIN", "商品名", "注文明細件数", "注文数量合計", "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"]
        )
    w = detail_df.copy()
    w["_b2b_qty"] = w.apply(lambda r: int(r["注文数量"]) if str(r.get("B2B注文", "")).upper() == "B2B" else 0, axis=1)
    g = (
        w.groupby("SKU", as_index=False)
        .agg(
            ASIN=("ASIN", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            商品名=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
            注文明細件数=("Amazon注文番号", "count"),
            注文数量合計=("注文数量", "sum"),
            **{
                "商品金額合計(税込)": ("商品金額(税込)", "sum"),
                "商品税額合計": ("商品税額", "sum"),
                "配送料合計": ("配送料", "sum"),
                "B2B数量合計": ("_b2b_qty", "sum"),
            }
        )
        .sort_values(["注文数量合計", "商品金額合計(税込)"], ascending=[False, False])
        .reset_index(drop=True)
    )
    g["商品金額合計(税抜)"] = (g["商品金額合計(税込)"] / 1.10).round().astype(int)
    return g[["SKU", "ASIN", "商品名", "注文明細件数", "注文数量合計", "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"]]


@st.cache_data(show_spinner=False, max_entries=2)
def load_amazon_fee_master_from_excel(prof_path, prof_mtime):
    """
    アマゾン利益計算.xlsx（アマゾン出荷商品シート）からSKUごとの
    販売手数料・出荷手数料・ポイント・倉庫手数料・商品原価を読み込む。
    金額（円）と率（%・小数）の両形式を自動判別して保持する。
    """
    fee_map = {}
    detected_cols = {}
    if not prof_path or not os.path.exists(prof_path):
        return fee_map, detected_cols
    try:
        xls = pd.ExcelFile(prof_path)
        target_sheet = None
        for sn in xls.sheet_names:
            if "アマゾン出荷" in sn or "セラー" in sn:
                target_sheet = sn
                break
        if not target_sheet:
            return fee_map, detected_cols

        adf = pd.read_excel(xls, sheet_name=target_sheet)
        if adf.empty:
            return fee_map, detected_cols
        cols = [str(c).strip() for c in adf.columns]
        adf.columns = cols

        def _find_col(keywords, exclude=None):
            ex = exclude or ()
            for kw in keywords:
                for c in cols:
                    if kw in c and not any(e in c for e in ex):
                        return c
            return None

        c_sku = _find_col(["SKU", "商品コード", "品番", "商品"], exclude=("商品名", "商品金額", "商品原価"))
        c_sell = _find_col(["アマゾン売値", "Amazon売値", "販売価格", "売値", "価格"], exclude=("旭電機", "税抜"))
        c_ref = _find_col(["販売手数料", "紹介料", "成約料"], exclude=("率",))
        c_ref_rate = _find_col(["販売手数料率", "手数料率", "紹介料率"])
        c_ful = _find_col(["出荷手数料", "配送代行", "FBA手数料", "発送手数料", "出荷代行", "出荷料"])
        c_pts = _find_col(["ポイント", "Amazonポイント", "付与ポイント"], exclude=("率",))
        c_pts_rate = _find_col(["ポイント率", "ポイント％", "ポイント%"])
        c_sto = _find_col(["倉庫手数料", "保管手数料", "在庫保管", "保管料", "倉庫料", "倉庫"])
        c_cost = _find_col(["商品原価", "仕入原価", "原価", "下代"])
        c_prof = _find_col(["粗利", "利益額"], exclude=("率", "合計"))

        detected_cols = {
            "sheet": target_sheet,
            "sku": c_sku, "sell": c_sell, "ref": c_ref, "ref_rate": c_ref_rate,
            "ful": c_ful, "pts": c_pts, "pts_rate": c_pts_rate, "sto": c_sto, "cost": c_cost,
        }
        if not c_sku:
            return fee_map, detected_cols

        def _parse_fee_or_rate(raw_v, is_rate_col=False):
            if pd.isna(raw_v):
                return None, None
            s = str(raw_v).strip()
            if not s or s.lower() in ("nan", "none", "-"):
                return None, None
            has_pct = ("%" in s) or ("％" in s)
            num = clean_num(s)
            if has_pct:
                return None, (num / 100.0)
            if is_rate_col:
                return None, (num / 100.0 if num > 1.0 else num)
            if 0 < num < 0.6:
                return None, num
            return num, None

        for _, r in adf.iterrows():
            sk = clean_code_str(r.get(c_sku, ""))
            if not sk:
                continue
            ref_yen, ref_rate = _parse_fee_or_rate(r.get(c_ref) if c_ref else None, is_rate_col=False)
            if c_ref_rate:
                _, rr2 = _parse_fee_or_rate(r.get(c_ref_rate), is_rate_col=True)
                if rr2 is not None:
                    ref_rate = rr2
            ful_yen = clean_num(r.get(c_ful)) if (c_ful and pd.notna(r.get(c_ful))) else None
            pts_yen, pts_rate = _parse_fee_or_rate(r.get(c_pts) if c_pts else None, is_rate_col=False)
            if c_pts_rate:
                _, pr2 = _parse_fee_or_rate(r.get(c_pts_rate), is_rate_col=True)
                if pr2 is not None:
                    pts_rate = pr2
            sto_yen = clean_num(r.get(c_sto)) if (c_sto and pd.notna(r.get(c_sto))) else None
            cost_yen = clean_num(r.get(c_cost)) if (c_cost and pd.notna(r.get(c_cost))) else None
            sell_yen = clean_num(r.get(c_sell)) if (c_sell and pd.notna(r.get(c_sell))) else None
            prof_yen = clean_num(r.get(c_prof)) if (c_prof and pd.notna(r.get(c_prof))) else None

            fee_map[sk] = {
                "sell_price": sell_yen,
                "ref_yen": ref_yen,
                "ref_rate": ref_rate,
                "ful_yen": ful_yen,
                "pts_yen": pts_yen,
                "pts_rate": pts_rate,
                "sto_yen": sto_yen,
                "cost_yen": cost_yen,
                "unit_profit_excel": prof_yen,
            }
    except Exception:
        pass
    return fee_map, detected_cols


def discover_amz_fee_files(ctx):
    BASE_SHARE = ctx['BASE_SHARE']
    AMZ_SHIP_CACHE_DIR = ctx['AMZ_SHIP_CACHE_DIR']
    """
    SP-API Finances API が出力する月別手数料実績CSV
    （YYYY年MM月_Amazon手数料集計_SKU別.csv）を検出する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_by_ym = {}
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "Amazon手数料集計" not in bn and "アマゾン手数料集計" not in bn:
                continue
            ym = _parse_fba_ym_from_filename(bn)
            if not ym:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if ym not in best_by_ym or mt > best_by_ym[ym][1]:
                best_by_ym[ym] = (fp, mt)
    return {ym: fp for ym, (fp, _) in best_by_ym.items()}


def discover_amz_fee_estimate_file(ctx):
    BASE_SHARE = ctx['BASE_SHARE']
    AMZ_SHIP_CACHE_DIR = ctx['AMZ_SHIP_CACHE_DIR']
    """
    SP-API Product Fees API + FBA月次保管料レポートが出力する
    Amazon手数料見積_SKU別.csv を検出する。
    """
    scan_dirs = [
        os.path.join(BASE_SHARE, "アマゾン出荷"),
        AMZ_SHIP_CACHE_DIR,
    ]
    best_fp, best_mt = None, 0.0
    for d in scan_dirs:
        if not os.path.exists(d):
            continue
        for fp in glob.glob(os.path.join(d, "*.csv")):
            if not os.path.isfile(fp):
                continue
            bn = os.path.basename(fp)
            if "Amazon手数料見積" not in bn and "アマゾン手数料見積" not in bn:
                continue
            try:
                mt = os.path.getmtime(fp)
            except Exception:
                mt = 0.0
            if mt > best_mt:
                best_fp, best_mt = fp, mt
    return best_fp, best_mt


@st.cache_data(show_spinner=False, max_entries=16)
def load_amz_fee_summary_map(path, mtime_key=0.0):
    d = _read_csv_flexible_fba(path)
    out = {}
    if d.empty or "SKU" not in d.columns:
        return out
    for _, r in d.iterrows():
        sk = str(r.get("SKU", "")).strip()
        if not sk:
            continue
        out[sk] = {
            "qty": int(round(clean_num(r.get("計上数量", 0)))),
            "ref": int(round(clean_num(r.get("販売手数料_実績", 0)))),
            "ful": int(round(clean_num(r.get("出荷手数料_実績", 0)))),
            "pts": int(round(clean_num(r.get("ポイント_実績", 0)))),
            "sto": int(round(clean_num(r.get("倉庫手数料_実績", 0)))),
            "other": int(round(clean_num(r.get("その他手数料_実績", 0)))),
        }
    return out


@st.cache_data(show_spinner=False, max_entries=8)
def load_amz_fee_estimate_map(path, mtime_key=0.0):
    if not path or not os.path.exists(path):
        return {}
    d = _read_csv_flexible_fba(path)
    out = {}
    if d.empty or "SKU" not in d.columns:
        return out
    for _, r in d.iterrows():
        sk = str(r.get("SKU", "")).strip()
        if not sk:
            continue
        out[sk] = {
            "asin": str(r.get("ASIN", "") or "").strip(),
            "est_price": int(round(clean_num(r.get("見積売価_税込", 0)))),
            "ref_est": int(round(clean_num(r.get("販売手数料_見積", 0)))),
            "ful_est": int(round(clean_num(r.get("出荷手数料_見積", 0)))),
            "other_est": int(round(clean_num(r.get("その他手数料_見積", 0)))),
            "sto_est": int(round(clean_num(r.get("倉庫手数料_1個目安", 0)))),
            "sto_month": str(r.get("保管料対象月", "") or "").strip(),
            "fetched_at": str(r.get("取得日時", "") or "").strip(),
        }
    return out


def compute_sku_fee_and_profit(
    sku, qty, sales_inc, sales_basis,
    excel_fee_map, cost_master_map, sp_fee_map,
    fee_source_mode, default_cfg, sp_est_map=None
):
    """
    1SKU分の 販売手数料・出荷手数料・ポイント・倉庫手数料・商品原価・粗利・両利益率・根拠 を算出する。
    """
    qty_i = max(0, int(qty))
    sales_inc_f = float(sales_inc)
    sales_basis_f = float(sales_basis)

    def_ref_rate = float(default_cfg.get("ref_rate", 0.10))
    def_ful_unit = float(default_cfg.get("ful_unit", 434.0))
    def_pts_rate = float(default_cfg.get("pts_rate", 0.01))
    def_sto_unit = float(default_cfg.get("sto_unit", 15.0))

    ex_rec = (excel_fee_map or {}).get(sku, {})
    sp_rec = (sp_fee_map or {}).get(sku, {})
    est_rec = (sp_est_map or {}).get(sku, {})

    # 1) 商品原価（order_r 原価マスタ優先 → アマゾン利益計算.xlsx）
    unit_cost = float((cost_master_map or {}).get(sku, 0.0) or 0.0)
    if unit_cost <= 0 and ex_rec.get("cost_yen"):
        unit_cost = float(ex_rec["cost_yen"])
    prod_cost = int(round(unit_cost * qty_i))

    def _fallback_pts():
        if ex_rec.get("pts_yen") is not None:
            return int(round(float(ex_rec["pts_yen"]) * qty_i))
        if ex_rec.get("pts_rate") is not None:
            return int(round(sales_inc_f * float(ex_rec["pts_rate"])))
        return int(round(sales_inc_f * def_pts_rate))

    def _fallback_sto():
        if est_rec.get("sto_est") is not None and int(est_rec.get("sto_est", 0)) > 0:
            return int(round(float(est_rec["sto_est"]) * qty_i))
        if ex_rec.get("sto_yen") is not None and float(ex_rec.get("sto_yen", 0)) > 0:
            return int(round(float(ex_rec["sto_yen"]) * qty_i))
        return int(round(def_sto_unit * qty_i))

    # 2) 各手数料の算出（SP-API実績 / SP-API見積 / アマゾン利益計算.xlsx / 既定値）
    use_sp_fin = (fee_source_mode == "auto") and bool(sp_rec) and (int(sp_rec.get("qty", 0)) > 0)
    use_sp_est = (fee_source_mode in ("auto", "sp_est")) and bool(est_rec) and (
        int(est_rec.get("ref_est", 0)) > 0 or int(est_rec.get("ful_est", 0)) > 0
    )
    use_excel = (fee_source_mode in ("auto", "sp_est", "excel")) and bool(ex_rec)

    if use_sp_fin:
        sp_qty = max(1, int(sp_rec.get("qty", 1)))
        scale = (qty_i / sp_qty) if (qty_i > 0 and sp_qty != qty_i) else 1.0
        ref_fee = int(round(float(sp_rec.get("ref", 0)) * scale))
        ful_fee = int(round(float(sp_rec.get("ful", 0)) * scale))
        pts_fee = int(round(float(sp_rec.get("pts", 0)) * scale))
        sto_fee = int(round(float(sp_rec.get("sto", 0)) * scale))
        if sto_fee == 0:
            sto_fee = _fallback_sto()
        src_lbl = "SP-API実績(Finances)"
    elif use_sp_est:
        est_p = float(est_rec.get("est_price", 0) or 0)
        # 売価が取得時と大きく変わった場合は販売手数料のみ売価比で補正
        if est_p > 0 and sales_inc_f > 0 and qty_i > 0:
            unit_now = sales_inc_f / qty_i
            ref_unit = float(est_rec.get("ref_est", 0)) * (unit_now / est_p)
        else:
            ref_unit = float(est_rec.get("ref_est", 0))
        ref_fee = int(round(ref_unit * qty_i))
        ful_fee = int(round(float(est_rec.get("ful_est", 0)) * qty_i))
        pts_fee = _fallback_pts()
        sto_fee = _fallback_sto()
        src_lbl = "SP-API見積(Fees API)"
    elif use_excel:
        if ex_rec.get("ref_yen") is not None:
            ref_fee = int(round(float(ex_rec["ref_yen"]) * qty_i))
        elif ex_rec.get("ref_rate") is not None:
            ref_fee = int(round(sales_inc_f * float(ex_rec["ref_rate"])))
        else:
            ref_fee = int(round(sales_inc_f * def_ref_rate))

        if ex_rec.get("ful_yen") is not None:
            ful_fee = int(round(float(ex_rec["ful_yen"]) * qty_i))
        else:
            ful_fee = int(round(def_ful_unit * qty_i))

        pts_fee = _fallback_pts()

        if ex_rec.get("sto_yen") is not None:
            sto_fee = int(round(float(ex_rec["sto_yen"]) * qty_i))
        else:
            sto_fee = int(round(def_sto_unit * qty_i))

        has_any_ex_fee = any(
            ex_rec.get(k) is not None for k in ("ref_yen", "ref_rate", "ful_yen", "pts_yen", "pts_rate", "sto_yen")
        )
        src_lbl = "利益計算Excel" if has_any_ex_fee else "既定値試算"
    else:
        ref_fee = int(round(sales_inc_f * def_ref_rate))
        ful_fee = int(round(def_ful_unit * qty_i))
        pts_fee = int(round(sales_inc_f * def_pts_rate))
        sto_fee = int(round(def_sto_unit * qty_i))
        src_lbl = "既定値試算"

    gross_profit = int(round(sales_basis_f)) - ref_fee - ful_fee - pts_fee - sto_fee - prod_cost
    margin_sales_val = (gross_profit / sales_basis_f * 100.0) if sales_basis_f > 0 else None
    margin_cost_val = (gross_profit / prod_cost * 100.0) if prod_cost > 0 else None
    return {
        "販売手数料": ref_fee,
        "出荷手数料": ful_fee,
        "ポイント": pts_fee,
        "倉庫手数料": sto_fee,
        "商品原価": prod_cost,
        "粗利": gross_profit,
        "粗利率": f"{margin_sales_val:.1f}%" if margin_sales_val is not None else "-",
        "粗利率_num": margin_sales_val,
        "原価利益率": f"{margin_cost_val:.1f}%" if margin_cost_val is not None else "-",
        "原価利益率_num": margin_cost_val,
        "手数料根拠": src_lbl,
    }


def compute_sku_unit_comparison(
    sku, unit_price_inc,
    excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
    fee_source_mode, default_cfg,
    diff_thresh_yen=50, diff_thresh_pct=3.0
):
    """
    1個売れたときの「今回採用（SP-API等）」と「Excel基準（アマゾン利益計算.xlsx）」を
    項目別に比較し、差額・ズレ判定・両利益率（販売ベース／原価ベース）を返す。
    """
    unit_p = int(round(float(unit_price_inc or 0)))
    adopted = compute_sku_fee_and_profit(
        sku, 1, unit_p, unit_p,
        excel_fee_map, cost_master_map, sp_fee_map,
        fee_source_mode, default_cfg, sp_est_map=sp_est_map,
    )

    ex_rec = (excel_fee_map or {}).get(sku)
    has_excel = bool(ex_rec)

    ex_vals = None
    diffs = {}
    alert_items = []

    if has_excel:
        # Excelに記載されている各項目を1個あたり金額に換算（未記載項目はNone）
        if ex_rec.get("ref_yen") is not None:
            ex_ref = int(round(float(ex_rec["ref_yen"])))
        elif ex_rec.get("ref_rate") is not None:
            ex_ref = int(round(unit_p * float(ex_rec["ref_rate"])))
        else:
            ex_ref = None

        ex_ful = int(round(float(ex_rec["ful_yen"]))) if ex_rec.get("ful_yen") is not None else None

        if ex_rec.get("pts_yen") is not None:
            ex_pts = int(round(float(ex_rec["pts_yen"])))
        elif ex_rec.get("pts_rate") is not None:
            ex_pts = int(round(unit_p * float(ex_rec["pts_rate"])))
        else:
            ex_pts = None

        ex_sto = int(round(float(ex_rec["sto_yen"]))) if ex_rec.get("sto_yen") is not None else None
        ex_cost = int(round(float(ex_rec["cost_yen"]))) if (ex_rec.get("cost_yen") is not None and float(ex_rec["cost_yen"]) > 0) else None

        # Excel上の控除・粗利（未記載項目は今回採用値で補完して公平比較）
        eff_ref = ex_ref if ex_ref is not None else adopted["販売手数料"]
        eff_ful = ex_ful if ex_ful is not None else adopted["出荷手数料"]
        eff_pts = ex_pts if ex_pts is not None else adopted["ポイント"]
        eff_sto = ex_sto if ex_sto is not None else adopted["倉庫手数料"]
        eff_cost = ex_cost if ex_cost is not None else adopted["商品原価"]
        ex_deduct = eff_ref + eff_ful + eff_pts + eff_sto + eff_cost
        ex_prof = unit_p - ex_deduct
        ex_ms = (ex_prof / unit_p * 100.0) if unit_p > 0 else None
        ex_mc = (ex_prof / eff_cost * 100.0) if eff_cost > 0 else None

        ex_vals = {
            "販売手数料": ex_ref,
            "出荷手数料": ex_ful,
            "ポイント": ex_pts,
            "倉庫手数料": ex_sto,
            "商品原価": ex_cost,
            "控除合計": ex_deduct,
            "粗利": ex_prof,
            "粗利率": f"{ex_ms:.1f}%" if ex_ms is not None else "-",
            "粗利率_num": ex_ms,
            "原価利益率": f"{ex_mc:.1f}%" if ex_mc is not None else "-",
            "原価利益率_num": ex_mc,
            "sell_price_excel": int(round(float(ex_rec["sell_price"]))) if ex_rec.get("sell_price") else None,
        }

        for k in ("販売手数料", "出荷手数料", "ポイント", "倉庫手数料", "商品原価"):
            if ex_vals[k] is not None:
                d_v = int(adopted[k]) - int(ex_vals[k])
                diffs[k] = d_v
                if abs(d_v) >= int(diff_thresh_yen):
                    alert_items.append(f"{k} {d_v:+,}円")
            else:
                diffs[k] = None

        adopted_deduct = (
            adopted["販売手数料"] + adopted["出荷手数料"] + adopted["ポイント"]
            + adopted["倉庫手数料"] + adopted["商品原価"]
        )
        diffs["控除合計"] = adopted_deduct - ex_deduct
        diffs["粗利"] = int(adopted["粗利"]) - int(ex_prof)
        if adopted["粗利率_num"] is not None and ex_ms is not None:
            diffs["粗利率_pt"] = round(adopted["粗利率_num"] - ex_ms, 1)
        else:
            diffs["粗利率_pt"] = None
        if adopted["原価利益率_num"] is not None and ex_mc is not None:
            diffs["原価利益率_pt"] = round(adopted["原価利益率_num"] - ex_mc, 1)
        else:
            diffs["原価利益率_pt"] = None

        if abs(diffs["粗利"]) >= max(int(diff_thresh_yen), 100) and not any("粗利" in a for a in alert_items):
            alert_items.append(f"1個粗利 {diffs['粗利']:+,}円")
        if diffs["粗利率_pt"] is not None and abs(diffs["粗利率_pt"]) >= float(diff_thresh_pct):
            alert_items.append(f"販売粗利率 {diffs['粗利率_pt']:+.1f}pt")

    cost_missing = (int(adopted["商品原価"]) <= 0)
    if cost_missing:
        status = "🚨 原価未登録"
    elif not has_excel:
        status = "📝 Excel未登録"
    elif alert_items:
        status = "⚠️ Excelとズレあり"
    else:
        status = "✅ Excelと一致"

    return {
        "unit_price": unit_p,
        "adopted": adopted,
        "excel": ex_vals,
        "diffs": diffs,
        "has_excel": has_excel,
        "cost_missing": cost_missing,
        "alert_items": alert_items,
        "status": status,
    }


def enrich_fba_summary_table(sum_df, sku_name_map=None, code_to_name=None):
    if sum_df is None or sum_df.empty:
        return pd.DataFrame()
    out = sum_df.copy()
    sku_map = sku_name_map or {}
    c_map = code_to_name or {}

    def _resolve_internal_name(row):
        sk = str(row.get("SKU", "")).strip()
        if sk in sku_map and str(sku_map[sk]).strip():
            return str(sku_map[sk]).strip()
        if sk in c_map and str(c_map[sk]).strip():
            return str(c_map[sk]).strip()
        return str(row.get("商品名", "")).strip()

    out["社内商品名"] = out.apply(_resolve_internal_name, axis=1)
    tot_qty = int(out["出荷数量合計"].sum())
    out["構成比"] = out["出荷数量合計"].apply(
        lambda q: f"{(q / tot_qty * 100.0):.1f}%" if tot_qty > 0 else "0.0%"
    )
    out["商品金額合計(税込)"] = out["商品金額合計"].astype(int)
    out["平均単価(税込)"] = out.apply(
        lambda r: int(round(r["商品金額合計(税込)"] / r["出荷数量合計"])) if int(r["出荷数量合計"]) > 0 else 0,
        axis=1,
    )
    out.insert(0, "順位", range(1, len(out) + 1))
    cols = [
        "順位", "SKU", "社内商品名", "出荷件数", "出荷数量合計", "構成比",
        "商品金額合計(税込)", "平均単価(税込)", "配送料合計",
    ]
    return out[[c for c in cols if c in out.columns]]


def enrich_amz_order_summary_table(sum_df, sku_name_map=None, code_to_name=None):
    if sum_df is None or sum_df.empty:
        return pd.DataFrame()
    out = sum_df.copy()
    sku_map = sku_name_map or {}
    c_map = code_to_name or {}

    def _resolve_internal_name(row):
        sk = str(row.get("SKU", "")).strip()
        if sk in sku_map and str(sku_map[sk]).strip():
            return str(sku_map[sk]).strip()
        if sk in c_map and str(c_map[sk]).strip():
            return str(c_map[sk]).strip()
        return str(row.get("商品名", "")).strip()

    out["社内商品名"] = out.apply(_resolve_internal_name, axis=1)
    tot_qty = int(out["注文数量合計"].sum())
    out["構成比"] = out["注文数量合計"].apply(
        lambda q: f"{(q / tot_qty * 100.0):.1f}%" if tot_qty > 0 else "0.0%"
    )
    out["売上合計(税込)"] = out["商品金額合計(税込)"].astype(int)
    out["平均単価(税込)"] = out.apply(
        lambda r: int(round(r["売上合計(税込)"] / r["注文数量合計"])) if int(r["注文数量合計"]) > 0 else 0,
        axis=1,
    )
    out.insert(0, "順位", range(1, len(out) + 1))
    cols = [
        "順位", "SKU", "社内商品名", "注文明細件数", "注文数量合計", "構成比",
        "売上合計(税込)", "平均単価(税込)", "B2B数量合計",
    ]
    return out[[c for c in cols if c in out.columns]]


def _render_sku_unit_profit_panel(
    sku, internal_name, unit_price_inc,
    excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
    fee_source_mode, default_cfg,
    diff_thresh_yen=50, diff_thresh_pct=3.0, freshness_caption=""
):
    """右側の空きスペースに、選択SKUが1個売れたときの手数料内訳・両利益率・Excelとの差額比較を表示する"""
    if not sku:
        st.info("左の表で **「🔍 SKU」** をクリックすると、1個売れたときの手数料内訳・両利益率・Excelとの差額を表示します。")
        return

    cmp = compute_sku_unit_comparison(
        sku, unit_price_inc,
        excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
        fee_source_mode, default_cfg,
        diff_thresh_yen=diff_thresh_yen, diff_thresh_pct=diff_thresh_pct,
    )
    ad = cmp["adopted"]
    ex = cmp["excel"]
    diffs = cmp["diffs"]
    unit_p = cmp["unit_price"]

    ref_f = int(ad["販売手数料"])
    ful_f = int(ad["出荷手数料"])
    pts_f = int(ad["ポイント"])
    sto_f = int(ad["倉庫手数料"])
    cost_f = int(ad["商品原価"])
    tot_deduct = ref_f + ful_f + pts_f + sto_f + cost_f
    unit_prof = int(ad["粗利"])
    margin_sales = ad["粗利率"]
    margin_cost = ad["原価利益率"]

    p_col = "#15803d" if unit_prof >= 0 else "#dc2626"
    p_bg = "#f0fdf4" if unit_prof >= 0 else "#fef2f2"
    p_bd = "#86efac" if unit_prof >= 0 else "#fca5a5"

    st_lbl = cmp["status"]
    if "🚨" in st_lbl:
        st_bg, st_fg = "#fee2e2", "#991b1b"
    elif "⚠️" in st_lbl:
        st_bg, st_fg = "#fef3c7", "#92400e"
    elif "📝" in st_lbl:
        st_bg, st_fg = "#e0f2fe", "#075985"
    else:
        st_bg, st_fg = "#dcfce7", "#166534"

    st.markdown(
        "<div class='side-panel-header'>💰 1個あたりの粗利＆Excelズレ比較</div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        f"<div style='border:1px solid #cbd5e1; border-radius:6px; padding:9px 12px; background:#ffffff; margin-bottom:8px;'>"
        f"<div style='display:flex; justify-content:space-between; align-items:center; gap:6px;'>"
        f"<span style='font-size:15px; font-weight:800; color:#1e3a8a;'>{sku}</span>"
        f"<span style='background:{st_bg}; color:{st_fg}; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700;'>{st_lbl}</span>"
        f"</div>"
        f"<div style='font-size:12.5px; color:#0f172a; margin-top:3px;'>{internal_name}</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

    ex_sub_html = ""
    if ex is not None:
        d_prof = diffs.get("粗利")
        d_prof_s = f"{d_prof:+,}円" if d_prof is not None else "-"
        ex_sub_html = (
            f"<div style='font-size:11.5px; color:#475569; margin-top:6px; padding-top:5px; border-top:1px dashed {p_bd};'>"
            f"Excel基準：粗利 <b>¥{int(ex['粗利']):,}</b>（販売 <b>{ex['粗利率']}</b> ／ 商品 <b>{ex['原価利益率']}</b>）｜差額 <b>{d_prof_s}</b>"
            f"</div>"
        )

    st.markdown(
        f"<div style='border:1px solid {p_bd}; border-left:5px solid {p_col}; border-radius:6px; padding:10px 13px; background:{p_bg}; margin-bottom:8px;'>"
        f"<div style='font-size:11.5px; color:#475569; font-weight:700;'>1個売れたときの粗利 ＆ 2種類の利益率（税込売価ベース）</div>"
        f"<div style='display:flex; justify-content:space-between; align-items:baseline; margin-top:4px; flex-wrap:wrap; gap:6px;'>"
        f"<span style='font-size:23px; font-weight:800; color:{p_col};'>¥{unit_prof:,}</span>"
        f"<span style='font-size:13px; font-weight:700; color:#0f172a;'>"
        f"販売ベース <b style='color:{p_col}; font-size:15px;'>{margin_sales}</b> &nbsp;/&nbsp; "
        f"商品ベース(原価) <b style='color:#1d4ed8; font-size:15px;'>{margin_cost}</b>"
        f"</span>"
        f"</div>"
        f"{ex_sub_html}"
        f"</div>",
        unsafe_allow_html=True,
    )

    # ズレ・未登録アラート表示
    if cmp["cost_missing"]:
        st.error("🚨 **商品原価が未登録（0円）** です。`order_r（マスター）.xlsx` または `アマゾン利益計算.xlsx` に原価を登録してください。")
    if not cmp["has_excel"]:
        st.info("📝 `アマゾン利益計算.xlsx` に未登録のSKUです（SP-API / 既定値で計算中）。")
    elif cmp["alert_items"]:
        st.warning("⚠️ **Excel（アマゾン利益計算.xlsx）とのズレを検知：** " + " ／ ".join(cmp["alert_items"]))

    def _fmt_neg_yen(v):
        return f"-¥{int(v):,}" if v is not None else "未登録"

    def _fmt_diff_yen(d):
        if d is None:
            return "-"
        if d == 0:
            return "±¥0"
        return f"{d:+,}円"

    def _fmt_diff_pt(d):
        if d is None:
            return "-"
        if abs(d) < 0.05:
            return "±0.0pt"
        return f"{d:+.1f}pt"

    ex_sell_s = f"¥{ex['sell_price_excel']:,}" if (ex and ex.get("sell_price_excel")) else ("未登録" if not ex else "-")
    d_sell_s = (
        _fmt_diff_yen(unit_p - ex["sell_price_excel"])
        if (ex and ex.get("sell_price_excel")) else "-"
    )

    breakdown_rows = [
        {"項目": "販売価格（税込）", "今回採用": f"¥{unit_p:,}", "Excel基準": ex_sell_s, "差額": d_sell_s},
        {"項目": "販売手数料", "今回採用": f"-¥{ref_f:,}", "Excel基準": _fmt_neg_yen(ex["販売手数料"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("販売手数料"))},
        {"項目": "出荷手数料", "今回採用": f"-¥{ful_f:,}", "Excel基準": _fmt_neg_yen(ex["出荷手数料"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("出荷手数料"))},
        {"項目": "ポイント", "今回採用": f"-¥{pts_f:,}", "Excel基準": _fmt_neg_yen(ex["ポイント"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("ポイント"))},
        {"項目": "倉庫手数料", "今回採用": f"-¥{sto_f:,}", "Excel基準": _fmt_neg_yen(ex["倉庫手数料"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("倉庫手数料"))},
        {"項目": "商品原価", "今回採用": f"-¥{cost_f:,}", "Excel基準": _fmt_neg_yen(ex["商品原価"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("商品原価"))},
        {"項目": "控除合計（手数料＋原価）", "今回採用": f"-¥{tot_deduct:,}", "Excel基準": _fmt_neg_yen(ex["控除合計"]) if ex else "未登録", "差額": _fmt_diff_yen(diffs.get("控除合計"))},
        {"項目": "1個あたり粗利", "今回採用": f"¥{unit_prof:,}", "Excel基準": (f"¥{int(ex['粗利']):,}" if ex else "未登録"), "差額": _fmt_diff_yen(diffs.get("粗利"))},
        {"項目": "販売ベース粗利率(÷売価)", "今回採用": margin_sales, "Excel基準": (ex["粗利率"] if ex else "-"), "差額": _fmt_diff_pt(diffs.get("粗利率_pt"))},
        {"項目": "商品ベース利益率(÷原価)", "今回採用": margin_cost, "Excel基準": (ex["原価利益率"] if ex else "-"), "差額": _fmt_diff_pt(diffs.get("原価利益率_pt"))},
    ]
    st.dataframe(pd.DataFrame(breakdown_rows), use_container_width=True, hide_index=True)

    cap_parts = [f"採用データ: **{ad['手数料根拠']}**"]
    if freshness_caption:
        cap_parts.append(freshness_caption)
    st.caption(" ｜ ".join(cap_parts))


def _render_amz_discrepancy_expander(
    sum_df, excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
    fee_source_mode, default_cfg, diff_thresh_yen, diff_thresh_pct, key_prefix,
    render_universal_table=None,
):
    """
    当月の全稼働SKUを対象に「Excelとのズレ」「Excel未登録」「原価0円」を一括チェックする折りたたみパネル。
    メイン表をシンプルに保ったまま、要確認SKUだけを一覧＆Excel出力できる。
    """
    if sum_df is None or sum_df.empty:
        return

    rows = []
    cnt_diff = cnt_unreg = cnt_nocost = 0
    for _, r in sum_df.iterrows():
        sk = str(r.get("SKU", "")).strip()
        if not sk:
            continue
        up = int(r.get("平均単価(税込)", 0) or 0)
        cmp = compute_sku_unit_comparison(
            sk, up, excel_fee_map, cost_master_map, sp_fee_map, sp_est_map,
            fee_source_mode, default_cfg,
            diff_thresh_yen=diff_thresh_yen, diff_thresh_pct=diff_thresh_pct,
        )
        if cmp["status"] == "✅ Excelと一致":
            continue
        if "🚨" in cmp["status"]:
            cnt_nocost += 1
        elif "📝" in cmp["status"]:
            cnt_unreg += 1
        elif "⚠️" in cmp["status"]:
            cnt_diff += 1

        ad = cmp["adopted"]
        ex = cmp["excel"]
        diffs = cmp["diffs"]
        rows.append({
            "判定": cmp["status"],
            "SKU": sk,
            "社内商品名": str(r.get("社内商品名", "")),
            "平均単価(税込)": up,
            "今回1個粗利": int(ad["粗利"]),
            "Excel1個粗利": (int(ex["粗利"]) if ex else None),
            "粗利差額": diffs.get("粗利"),
            "販売ベース率": ad["粗利率"],
            "商品ベース率": ad["原価利益率"],
            "ズレ項目メモ": " / ".join(cmp["alert_items"]) if cmp["alert_items"] else ("原価0円" if cmp["cost_missing"] else "Excel未登録"),
        })

    tot_alerts = len(rows)
    title_lbl = (
        f"🔍 Excelとのズレ・未登録SKU 一括チェック"
        f"（ズレ: {cnt_diff}件 ／ Excel未登録: {cnt_unreg}件 ／ 原価0円: {cnt_nocost}件）"
        if tot_alerts > 0 else
        "✅ Excelとのズレ・未登録SKU 一括チェック（全SKU問題なし）"
    )
    with st.expander(title_lbl, expanded=False):
        if not rows:
            st.success("現在表示中の全SKUで、原価未登録・Excel未登録・しきい値以上のズレはありません。")
            return
        chk_df = pd.DataFrame(rows)
        c_f1, c_f2 = st.columns([3.0, 1.3])
        with c_f1:
            flt = st.radio(
                "表示フィルタ",
                ["すべて", "⚠️ Excelとズレあり", "📝 Excel未登録", "🚨 原価未登録"],
                horizontal=True,
                key=f"{key_prefix}_disc_flt",
            )
        if flt != "すべて":
            chk_df = chk_df[chk_df["判定"] == flt].reset_index(drop=True)
        with c_f2:
            st.download_button(
                "📥 ズレ一覧をExcel保存",
                data=generate_excel_bytes(chk_df, "Amazon手数料Excelズレ一覧"),
                file_name=f"Amazon手数料_Excelズレ一覧_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key=f"{key_prefix}_dl_disc_xlsx",
            )
        render_universal_table(chk_df, max_h=340)



def render_amazon_orders_view(ctx):
    """📦 Amazon注文・FBA出荷実績（SP-API） 画面を描画する"""
    BASE_DIR = ctx["BASE_DIR"]
    BASE_SHARE = ctx["BASE_SHARE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    AMZ_SHIP_CACHE_DIR = ctx["AMZ_SHIP_CACHE_DIR"]
    IS_STAFF_ROLE = bool(ctx.get("IS_STAFF_ROLE", False))
    is_mobile_view = bool(ctx.get("is_mobile_view", False))
    df = ctx["df"]
    _data_sig = ctx["_data_sig"]
    jan_title_dict = ctx["jan_title_dict"]
    cost_master_dict = ctx["cost_master_dict"]
    find_file_multidir = ctx["find_file_multidir"]
    load_amazon_sku_and_profit_masters = ctx["load_amazon_sku_and_profit_masters"]
    _get_code_to_name_fast = ctx["_get_code_to_name_fast"]
    render_month_calendar_picker = ctx["render_month_calendar_picker"]
    render_clickable_product_table = ctx["render_clickable_product_table"]
    render_universal_table = ctx["render_universal_table"]

    _sync_fba_shipments_from_gdrive_light(ctx, force=False)

    st.markdown("#### 📦 Amazon注文・FBA出荷実績（SP-API 自動取得）")

    basis_mode = st.radio(
        "📊 集計基準を切り替え",
        ["🛒 注文ベース（リアルタイム・基本）", "🚚 FBA出荷完了ベース（倉庫・追跡番号）"],
        horizontal=True,
        index=0,
        key="amz_sp_basis_mode_radio",
    )
    is_order_basis = basis_mode.startswith("🛒")

    # SKUマスタ・原価マスタ・アマゾン利益計算.xlsx・SP-API手数料CSV（Finances実績＆Fees見積）の読込
    try:
        _, _fba_sku_name_map, _, _ = load_amazon_sku_and_profit_masters()
    except Exception:
        _fba_sku_name_map = {}

    _prof_xlsx_path, _prof_xlsx_mt = find_file_multidir("*アマゾン利益計算*.xls*")
    _excel_fee_map, _excel_fee_cols = load_amazon_fee_master_from_excel(_prof_xlsx_path, _prof_xlsx_mt)
    _sp_fee_files_by_ym = discover_amz_fee_files(ctx)
    _sp_est_path, _sp_est_mt = discover_amz_fee_estimate_file(ctx)
    _sp_est_map = load_amz_fee_estimate_map(_sp_est_path, _sp_est_mt) if _sp_est_path else {}

    _fba_code_to_name = _get_code_to_name_fast(len(df), _data_sig, len(jan_title_dict or {}))

    def _fmt_mt_short(mt):
        if not mt or mt <= 0:
            return "未検出"
        return (datetime.utcfromtimestamp(mt) + timedelta(hours=9)).strftime("%m/%d %H:%M")

    with st.expander("⚙️ SKUクリック時の手数料・原価・ズレ検知設定", expanded=False):
        set_c1, set_c2, set_c3, set_c4, set_c5 = st.columns([2.0, 0.85, 0.85, 0.85, 0.85])
        with set_c1:
            fee_src_lbl = st.selectbox(
                "手数料の参照優先順",
                [
                    "自動（SP実績 → SP見積 → 利益計算Excel → 既定値）",
                    "SP-API見積優先（Fees API）",
                    "利益計算Excel優先（未登録は既定値）",
                    "既定値のみで一括試算",
                ],
                index=0,
                key="amz_sp_fee_src_sel",
            )
            if fee_src_lbl.startswith("自動"):
                fee_source_mode = "auto"
            elif fee_src_lbl.startswith("SP-API見積"):
                fee_source_mode = "sp_est"
            elif fee_src_lbl.startswith("利益計算"):
                fee_source_mode = "excel"
            else:
                fee_source_mode = "default"
        with set_c2:
            def_ref_pct = st.number_input("既定 販売手数料(%)", min_value=0.0, max_value=45.0, value=10.0, step=0.5, key="amz_sp_def_ref_pct")
        with set_c3:
            def_ful_yen = st.number_input("既定 出荷手数料(円)", min_value=0, max_value=5000, value=434, step=10, key="amz_sp_def_ful_yen")
        with set_c4:
            def_pts_pct = st.number_input("既定 ポイント(%)", min_value=0.0, max_value=30.0, value=1.0, step=0.5, key="amz_sp_def_pts_pct")
        with set_c5:
            def_sto_yen = st.number_input("既定 倉庫料(円)", min_value=0, max_value=1000, value=15, step=5, key="amz_sp_def_sto_yen")

        th_c1, th_c2, th_c3 = st.columns([1.0, 1.0, 3.4])
        with th_c1:
            diff_thresh_yen = st.number_input("ズレ警告しきい値(円)", min_value=1, max_value=5000, value=50, step=10, key="amz_sp_diff_yen")
        with th_c2:
            diff_thresh_pct = st.number_input("ズレ警告 利益率差(pt)", min_value=0.5, max_value=50.0, value=3.0, step=0.5, key="amz_sp_diff_pct")
        with th_c3:
            st.write("")
            st.caption(
                f"📁 読込状況：利益計算Excel **{len(_excel_fee_map):,}SKU**（更新 {_fmt_mt_short(_prof_xlsx_mt)}）｜ "
                f"SP見積CSV **{len(_sp_est_map):,}SKU**（更新 {_fmt_mt_short(_sp_est_mt)}）｜ "
                f"SP実績CSV **{len(_sp_fee_files_by_ym)}ヶ月分**"
            )

    default_fee_cfg = {
        "ref_rate": def_ref_pct / 100.0,
        "ful_unit": float(def_ful_yen),
        "pts_rate": def_pts_pct / 100.0,
        "sto_unit": float(def_sto_yen),
    }

    def _load_sp_fee_map_for_yms(yms_list):
        merged = {}
        latest_f_mt = 0.0
        for _ym_f in yms_list:
            fp_f = _sp_fee_files_by_ym.get(_ym_f)
            if not fp_f or not os.path.exists(fp_f):
                continue
            mt_f = os.path.getmtime(fp_f)
            if mt_f > latest_f_mt:
                latest_f_mt = mt_f
            part = load_amz_fee_summary_map(fp_f, mt_f)
            for sk, rv in part.items():
                if sk not in merged:
                    merged[sk] = dict(rv)
                else:
                    for k_m in ("qty", "ref", "ful", "pts", "sto", "other"):
                        merged[sk][k_m] = int(merged[sk].get(k_m, 0)) + int(rv.get(k_m, 0))
        return merged, latest_f_mt

    # ==========================================================================
    # ★ モードA: 🛒 注文ベース（デフォルト・税込統一）
    # ==========================================================================
    if is_order_basis:
        st.caption(
            "※ **注文ベース（税込表記）**：Amazonセラーセントラルと同じ税込金額・注文ベースでリアルタイム集計しています。"
            "表内の **「🔍 SKU」** をクリックすると、右側スペースに **1個売れたときの手数料内訳・販売/商品ベース両利益率・Excelとの差額** が表示されます。"
        )
        ord_monthly_map = discover_amz_order_files(ctx)
        sorted_ord_yms = sorted(ord_monthly_map.keys(), reverse=True)

        top_c1, top_c2, top_c3 = st.columns([2.05, 0.95, 1.55])
        with top_c1:
            if sorted_ord_yms:
                _ord_cur = st.session_state.get("amz_ord_ym_sel", sorted_ord_yms[0])
                _ord_is_all = (_ord_cur == "（全月合算）") and (len(sorted_ord_yms) >= 2)
                if (not _ord_is_all) and (_ord_cur not in sorted_ord_yms):
                    _ord_cur = sorted_ord_yms[0]
                sel_ord_ym = render_month_calendar_picker(
                    "📅 対象月を選択",
                    sorted_ord_yms,
                    sorted_ord_yms[0] if _ord_is_all else _ord_cur,
                    mode="single",
                    key="amz_ord_ym_sel",
                    allow_all=(len(sorted_ord_yms) >= 2),
                    is_all_selected=_ord_is_all,
                )
                st.session_state["amz_ord_ym_sel"] = sel_ord_ym
            else:
                sel_ord_ym = "（データなし）"
        with top_c2:
            st.write("")
            if st.button("🔄 最新CSVを再読込", use_container_width=True, key="amz_ord_reload_btn"):
                _sync_fba_shipments_from_gdrive_light(ctx, force=True)
                st.cache_data.clear()
                st.rerun()
        with top_c3:
            with st.expander("📥 注文・手数料CSVを手動アップロード（任意）", expanded=False):
                up_ord_files = st.file_uploader(
                    "Amazon注文明細 / SKU別注文集計 / 手数料実績・見積 CSVを選択（複数可）",
                    type=["csv"],
                    accept_multiple_files=True,
                    key="amz_ord_manual_uploader",
                )
                if up_ord_files:
                    os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
                    for _uf in up_ord_files:
                        _dst = os.path.join(AMZ_SHIP_CACHE_DIR, _uf.name)
                        with open(_dst, "wb") as _fo:
                            _fo.write(_uf.getbuffer())
                    st.cache_data.clear()
                    st.success(f"✅ {len(up_ord_files)} 件のCSVを読み込みました。")
                    time.sleep(0.3)
                    st.rerun()

        if not sorted_ord_yms:
            st.info(
                "まだAmazon注文CSVが見つかりません。\n\n"
                "1. PCで最新の `sync_amazon_sp_local.py` を実行して `G:\\マイドライブ\\売上ダッシュボード\\アマゾン出荷` へCSVを出力してください。\n"
                "2. クラウド版から閲覧している場合は、Googleドライブへの同期反映後に上の **「🔄 最新CSVを再読込」** を押してください。"
            )
            st.stop()

        ord_detail_dfs = []
        ord_summary_dfs = []
        used_fallback_only = False
        latest_mt = 0.0
        target_yms_load = sorted_ord_yms if sel_ord_ym == "（全月合算）" else [sel_ord_ym]
        sp_fee_map, sp_fee_mt = _load_sp_fee_map_for_yms(target_yms_load)
        freshness_cap = (
            f"Excel更新: {_fmt_mt_short(_prof_xlsx_mt)} / "
            f"SP実績: {_fmt_mt_short(sp_fee_mt)} / "
            f"SP見積: {_fmt_mt_short(_sp_est_mt)}"
        )

        for _ym in target_yms_load:
            rec = ord_monthly_map.get(_ym, {})
            if rec.get("mtime", 0.0) > latest_mt:
                latest_mt = rec["mtime"]
            has_ord_csv = False
            if rec.get("detail"):
                _d_part = load_amz_order_detail_df(rec["detail"], os.path.getmtime(rec["detail"]))
                if not _d_part.empty:
                    _d_part = _d_part.copy()
                    _d_part["対象月"] = _ym
                    ord_detail_dfs.append(_d_part)
                    has_ord_csv = True
            if rec.get("summary") and sel_ord_ym != "（全月合算）":
                _s_part = load_amz_order_summary_df(rec["summary"], os.path.getmtime(rec["summary"]))
                if not _s_part.empty:
                    ord_summary_dfs.append(_s_part)
                    has_ord_csv = True
            if (not has_ord_csv) and rec.get("sales_fallback"):
                _fb_part = load_amz_order_summary_df(rec["sales_fallback"], os.path.getmtime(rec["sales_fallback"]))
                if not _fb_part.empty:
                    ord_summary_dfs.append(_fb_part)
                    used_fallback_only = True

        ord_detail_df = pd.concat(ord_detail_dfs, ignore_index=True) if ord_detail_dfs else pd.DataFrame()
        if not ord_detail_df.empty:
            ord_detail_df = ord_detail_df.sort_values(["注文日時(JST)", "Amazon注文番号"], ascending=[False, False]).reset_index(drop=True)

        if ord_summary_dfs:
            ord_summary_raw = pd.concat(ord_summary_dfs, ignore_index=True)
            if sel_ord_ym == "（全月合算）" and not ord_summary_raw.empty:
                ord_summary_raw = (
                    ord_summary_raw.groupby("SKU", as_index=False)
                    .agg(
                        ASIN=("ASIN", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
                        商品名=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip()), "")),
                        注文明細件数=("注文明細件数", "sum"),
                        注文数量合計=("注文数量合計", "sum"),
                        **{
                            "商品金額合計(税込)": ("商品金額合計(税込)", "sum"),
                            "商品金額合計(税抜)": ("商品金額合計(税抜)", "sum"),
                            "商品税額合計": ("商品税額合計", "sum"),
                            "配送料合計": ("配送料合計", "sum"),
                            "B2B数量合計": ("B2B数量合計", "sum"),
                        }
                    )
                    .sort_values(["注文数量合計", "商品金額合計(税込)"], ascending=[False, False])
                    .reset_index(drop=True)
                )
        elif not ord_detail_df.empty:
            ord_summary_raw = build_amz_order_summary_from_detail(ord_detail_df)
        else:
            ord_summary_raw = pd.DataFrame()

        sum_view_df = enrich_amz_order_summary_table(ord_summary_raw, _fba_sku_name_map, _fba_code_to_name)

        if not ord_summary_raw.empty:
            kpi_qty = int(ord_summary_raw["注文数量合計"].sum())
            kpi_inc = int(ord_summary_raw["商品金額合計(税込)"].sum())
            kpi_skus = int(ord_summary_raw["SKU"].nunique())
        elif not ord_detail_df.empty:
            kpi_qty = int(ord_detail_df["注文数量"].sum())
            kpi_inc = int(ord_detail_df["商品金額(税込)"].sum())
            kpi_skus = int(ord_detail_df["SKU"].nunique())
        else:
            kpi_qty = kpi_inc = kpi_skus = 0

        if not ord_detail_df.empty:
            kpi_lines = len(ord_detail_df)
            kpi_orders = int(ord_detail_df["Amazon注文番号"].nunique())
        elif not ord_summary_raw.empty:
            kpi_lines = int(ord_summary_raw["注文明細件数"].sum())
            kpi_orders = kpi_lines
        else:
            kpi_lines = kpi_orders = 0

        upd_lbl = (
            (datetime.utcfromtimestamp(latest_mt) + timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
            if latest_mt > 0 else "-"
        )
        avg_per_order = (kpi_qty / kpi_orders) if kpi_orders > 0 else 0.0

        st.markdown(
            f"<div class='total-card'>"
            f"<b>対象:</b> {sel_ord_ym}（🛒 注文ベース） &nbsp;|&nbsp; "
            f"<b>注文数量合計:</b> <span style='color:#1d4ed8; font-size:16px; font-weight:800;'>{kpi_qty:,} 個</span> &nbsp;|&nbsp; "
            f"<b>注文明細:</b> {kpi_lines:,} 件（ユニーク注文: {kpi_orders:,} 件 / 平均 {avg_per_order:.2f} 個） &nbsp;|&nbsp; "
            f"<b>売上合計(税込):</b> <span style='color:#d93025; font-size:16px; font-weight:800;'>¥{kpi_inc:,}</span> &nbsp;|&nbsp; "
            f"<b>稼働SKU:</b> {kpi_skus:,} SKU &nbsp;|&nbsp; "
            f"<span style='color:#475569; font-size:12px;'>最終更新: {upd_lbl}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )

        if used_fallback_only and ord_detail_df.empty:
            st.info(
                "💡 現在は月次セラー売上CSVからSKU別集計を表示中です。PCで最新版 `sync_amazon_sp_local.py` を1回実行すると、"
                "「📋 注文明細 検索」と「📈 日別・ステータス別・地域別 推移」も自動で表示されるようになります。"
            )

        _ord_sub_view = st.radio(
            "表示切替（注文ベース）",
            [
                "📦 SKU別 注文集計",
                "📋 注文明細 検索",
                "📈 日別・ステータス別・地域別 推移",
            ],
            horizontal=True,
            label_visibility="collapsed",
            key="amz_ord_sub_view_radio",
        )

        # ---------- Order Tab 1: SKU別 注文集計（左：表 / 右：1個あたり手数料＆両利益率＆Excel比較） ----------
        if _ord_sub_view.startswith("📦"):
            if sum_view_df.empty:
                st.info("この月のSKU別注文データはまだありません（注文0件）。")
            else:
                sc1, sc2, sc3 = st.columns([2.2, 1.4, 1.2])
                with sc1:
                    sku_kw = st.text_input(
                        "🔎 SKU・社内商品名で絞り込み",
                        value="",
                        placeholder="例: AHM-201 / ADP-220 / ハンドメガホン",
                        key="amz_ord_sku_kw_input",
                    ).strip()
                with sc2:
                    sku_sort_opt = st.selectbox(
                        "並び順",
                        ["売上合計(税込)（多い順）", "注文数量合計（多い順）", "注文明細件数（多い順）", "SKU（昇順）"],
                        index=0,
                        key="amz_ord_sku_sort_sel",
                    )
                with sc3:
                    st.write("")
                    st.write("")

                filt_sum = sum_view_df.copy()
                if sku_kw:
                    kw_l = sku_kw.lower()
                    mask_s = (
                        filt_sum["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_sum["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    )
                    filt_sum = filt_sum[mask_s].copy()

                if sku_sort_opt == "売上合計(税込)（多い順）":
                    filt_sum = filt_sum.sort_values(["売上合計(税込)", "注文数量合計"], ascending=[False, False])
                elif sku_sort_opt == "注文数量合計（多い順）":
                    filt_sum = filt_sum.sort_values(["注文数量合計", "売上合計(税込)"], ascending=[False, False])
                elif sku_sort_opt == "注文明細件数（多い順）":
                    filt_sum = filt_sum.sort_values(["注文明細件数", "注文数量合計"], ascending=[False, False])
                else:
                    filt_sum = filt_sum.sort_values("SKU", ascending=True)

                filt_sum = filt_sum.reset_index(drop=True)
                filt_sum["順位"] = range(1, len(filt_sum) + 1)

                dl_c1, dl_c2 = st.columns([3.5, 1.3])
                with dl_c1:
                    st.caption(
                        f"表示中: **{len(filt_sum):,} SKU** ／ "
                        f"注文数量計: **{int(filt_sum['注文数量合計'].sum()):,} 個** ／ "
                        f"売上計(税込): **¥{int(filt_sum['売上合計(税込)'].sum()):,}**"
                    )
                with dl_c2:
                    st.download_button(
                        "📥 SKU別注文集計をExcel保存",
                        data=generate_excel_bytes(filt_sum, f"Amazon注文SKU別_{sel_ord_ym}"),
                        file_name=f"Amazon注文集計_SKU別_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_amz_ord_sku_xlsx",
                    )

                col_tbl, col_side = st.columns([2.85, 1.85]) if not is_mobile_view else (st.container(), st.container())
                with col_tbl:
                    clicked_ord_sku = render_clickable_product_table(filt_sum, comp_key="amz_ord_sku_clickable_tbl", max_h=560)
                    if clicked_ord_sku and isinstance(clicked_ord_sku, dict) and clicked_ord_sku.get("sku"):
                        if clicked_ord_sku.get("ts") != st.session_state.get("_last_amz_ord_sku_ts", 0):
                            st.session_state["_last_amz_ord_sku_ts"] = clicked_ord_sku.get("ts")
                            st.session_state["amz_ord_selected_sku"] = str(clicked_ord_sku["sku"]).strip()

                sel_sku = st.session_state.get("amz_ord_selected_sku", "")
                if (not sel_sku) or (sel_sku not in filt_sum["SKU"].values):
                    sel_sku = str(filt_sum["SKU"].iloc[0]) if not filt_sum.empty else ""

                with col_side:
                    if sel_sku and not filt_sum.empty:
                        sel_row = filt_sum[filt_sum["SKU"] == sel_sku].iloc[0]
                        _render_sku_unit_profit_panel(
                            sel_sku,
                            str(sel_row["社内商品名"]),
                            int(sel_row["平均単価(税込)"]),
                            _excel_fee_map, cost_master_dict, sp_fee_map, _sp_est_map,
                            fee_source_mode, default_fee_cfg,
                            diff_thresh_yen=diff_thresh_yen,
                            diff_thresh_pct=diff_thresh_pct,
                            freshness_caption=freshness_cap,
                        )
                    else:
                        _render_sku_unit_profit_panel(
                            "", "", 0, _excel_fee_map, cost_master_dict, sp_fee_map, _sp_est_map,
                            fee_source_mode, default_fee_cfg,
                            diff_thresh_yen=diff_thresh_yen,
                            diff_thresh_pct=diff_thresh_pct,
                            freshness_caption=freshness_cap,
                        )

                _render_amz_discrepancy_expander(
                    filt_sum, _excel_fee_map, cost_master_dict, sp_fee_map, _sp_est_map,
                    fee_source_mode, default_fee_cfg, diff_thresh_yen, diff_thresh_pct,
                    key_prefix="amz_ord",
            render_universal_table=render_universal_table,
        )

        # ---------- Order Tab 2: 注文明細 検索 ----------
        elif _ord_sub_view.startswith("📋"):
            if ord_detail_df.empty:
                st.info(
                    "この月の注文明細CSV（`YYYY年MM月_Amazon注文明細.csv`）はまだ生成されていません。\n\n"
                    "PCで最新版 `sync_amazon_sp_local.py` に差し替えて `python sync_amazon_sp_local.py --mode sales` を実行してください。"
                )
            else:
                det_work = ord_detail_df.copy()
                det_work["社内商品名"] = det_work["SKU"].apply(
                    lambda sk: _fba_sku_name_map.get(sk) or _fba_code_to_name.get(sk) or ""
                )

                valid_dates = sorted([d for d in det_work["注文日"].unique() if re.match(r"^\d{4}-\d{2}-\d{2}$", str(d))])
                st_opts = ["（すべて）"] + sorted([x for x in det_work["注文ステータス"].unique() if x])
                fc_opts = ["（すべて）"] + sorted([x for x in det_work["配送経路"].unique() if x])
                b2b_opts = ["（すべて）"] + sorted([x for x in det_work["B2B注文"].unique() if x])

                fc1, fc2, fc3, fc4, fc5 = st.columns([2.2, 1.1, 1.0, 0.9, 0.9])
                with fc1:
                    det_kw = st.text_input(
                        "🔎 横断検索（注文番号・SKU・ASIN・社内商品名・都道府県）",
                        value="",
                        placeholder="例: 250- / AHM-201 / 大阪府",
                        key="amz_ord_det_kw_input",
                    ).strip()
                with fc2:
                    date_opts = ["（全期間）"] + valid_dates[::-1]
                    sel_det_day = st.selectbox("注文日", date_opts, index=0, key="amz_ord_det_day_sel")
                with fc3:
                    sel_ord_st = st.selectbox("注文ステータス", st_opts, index=0, key="amz_ord_det_st_sel")
                with fc4:
                    sel_ord_fc = st.selectbox("配送経路", fc_opts, index=0, key="amz_ord_det_fc_sel")
                with fc5:
                    sel_ord_b2b = st.selectbox("区分", b2b_opts, index=0, key="amz_ord_det_b2b_sel")

                filt_det = det_work.copy()
                if det_kw:
                    kw_l = det_kw.lower()
                    mask_d = (
                        filt_det["Amazon注文番号"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["ASIN"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                        | filt_det["都道府県"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    )
                    filt_det = filt_det[mask_d].copy()

                if sel_det_day != "（全期間）":
                    filt_det = filt_det[filt_det["注文日"] == sel_det_day].copy()
                if sel_ord_st != "（すべて）":
                    filt_det = filt_det[filt_det["注文ステータス"] == sel_ord_st].copy()
                if sel_ord_fc != "（すべて）":
                    filt_det = filt_det[filt_det["配送経路"] == sel_ord_fc].copy()
                if sel_ord_b2b != "（すべて）":
                    filt_det = filt_det[filt_det["B2B注文"] == sel_ord_b2b].copy()

                disp_cols = [
                    "注文日時(JST)", "Amazon注文番号", "注文ステータス", "SKU", "社内商品名",
                    "注文数量", "商品金額(税込)", "金額種別",
                    "配送経路", "B2B注文", "都道府県", "配送レベル",
                ]
                filt_det_disp = filt_det[[c for c in disp_cols if c in filt_det.columns]].reset_index(drop=True)

                dc1, dc2, dc3, dc4 = st.columns([2.2, 1.0, 1.0, 1.0])
                with dc1:
                    st.caption(
                        f"該当明細: **{len(filt_det_disp):,} 件** ／ "
                        f"注文数量計: **{int(filt_det_disp['注文数量'].sum()):,} 個** ／ "
                        f"売上計(税込): **¥{int(filt_det_disp['商品金額(税込)'].sum()):,}**"
                    )
                with dc2:
                    max_rows_lbl = st.selectbox(
                        "表示件数上限",
                        ["最新300件", "最新1,000件", "全件表示"],
                        index=0,
                        label_visibility="collapsed",
                        key="amz_ord_det_limit_sel",
                    )
                with dc3:
                    st.download_button(
                        "📥 注文明細をExcel保存",
                        data=generate_excel_bytes(filt_det_disp, f"Amazon注文明細_{sel_ord_ym}"),
                        file_name=f"Amazon注文明細_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_amz_ord_det_xlsx",
                    )
                with dc4:
                    st.download_button(
                        "📥 注文明細をCSV保存",
                        data=filt_det_disp.to_csv(index=False).encode("utf-8-sig"),
                        file_name=f"Amazon注文明細_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.csv",
                        mime="text/csv",
                        use_container_width=True,
                        key="dl_amz_ord_det_csv",
                    )

                if max_rows_lbl == "最新300件":
                    show_det_df = filt_det_disp.head(300)
                elif max_rows_lbl == "最新1,000件":
                    show_det_df = filt_det_disp.head(1000)
                else:
                    show_det_df = filt_det_disp

                if len(filt_det_disp) > len(show_det_df):
                    st.caption(f"※高速表示のため先頭 {len(show_det_df):,} 件を表示中（Excel/CSV保存には全 {len(filt_det_disp):,} 件が出力されます）。")

                render_universal_table(show_det_df, max_h=560)

        # ---------- Order Tab 3: 日別・ステータス別・地域別 推移 ----------
        else:
            if ord_detail_df.empty:
                st.info("日別・ステータス別の集計には注文明細CSV（`YYYY年MM月_Amazon注文明細.csv`）が必要です。最新版 `sync_amazon_sp_local.py` を1回実行してください。")
            else:
                daily_agg = (
                    ord_detail_df[ord_detail_df["注文日"].astype(str).str.strip().ne("")]
                    .groupby("注文日", as_index=False)
                    .agg(
                        注文数=("Amazon注文番号", "nunique"),
                        明細件数=("Amazon注文番号", "count"),
                        注文数量=("注文数量", "sum"),
                        **{"売上合計(税込)": ("商品金額(税込)", "sum")},
                    )
                    .sort_values("注文日", ascending=True)
                    .reset_index(drop=True)
                )
                if not daily_agg.empty:
                    st.markdown("##### 📅 日別 Amazon注文数量推移（リアルタイム）")
                    st.bar_chart(daily_agg.set_index("注文日")[["注文数量"]], height=260, use_container_width=True)

                    td1, td2 = st.columns([3.5, 1.3])
                    with td1:
                        st.caption(f"集計日数: **{len(daily_agg)} 日** ／ 1日平均注文数: **{daily_agg['注文数量'].mean():.1f} 個**")
                    with td2:
                        st.download_button(
                            "📥 日別注文推移をExcel保存",
                            data=generate_excel_bytes(daily_agg.iloc[::-1].reset_index(drop=True), f"Amazon注文日別_{sel_ord_ym}"),
                            file_name=f"Amazon注文日別推移_{sel_ord_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="dl_amz_ord_daily_xlsx",
                        )
                    render_universal_table(daily_agg.iloc[::-1].reset_index(drop=True), max_h=340)

                st.markdown("---")
                tc1, tc2 = st.columns(2)
                tot_q_tr = max(1, int(ord_detail_df["注文数量"].sum()))

                with tc1:
                    st.markdown("##### 📌 注文ステータス別（出荷済 / 保留 / 未出荷）")
                    st_agg = (
                        ord_detail_df.assign(
                            注文ステータス=ord_detail_df["注文ステータス"].replace("", "（不明）")
                        )
                        .groupby("注文ステータス", as_index=False)
                        .agg(
                            明細件数=("Amazon注文番号", "count"),
                            注文数量合計=("注文数量", "sum"),
                            **{"売上合計(税込)": ("商品金額(税込)", "sum")},
                        )
                        .sort_values("注文数量合計", ascending=False)
                        .reset_index(drop=True)
                    )
                    st_agg["構成比"] = st_agg["注文数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                    render_universal_table(st_agg[["注文ステータス", "明細件数", "注文数量合計", "構成比", "売上合計(税込)"]], max_h=320)

                with tc2:
                    st.markdown("##### 🗾 都道府県別 注文ランキング（上位20）")
                    pref_agg = (
                        ord_detail_df.assign(
                            都道府県=ord_detail_df["都道府県"].replace("", "（未確定・保留中）")
                        )
                        .groupby("都道府県", as_index=False)
                        .agg(
                            明細件数=("Amazon注文番号", "count"),
                            注文数量合計=("注文数量", "sum"),
                            **{"売上合計(税込)": ("商品金額(税込)", "sum")},
                        )
                        .sort_values("注文数量合計", ascending=False)
                        .head(20)
                        .reset_index(drop=True)
                    )
                    pref_agg["構成比"] = pref_agg["注文数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                    render_universal_table(pref_agg[["都道府県", "明細件数", "注文数量合計", "構成比", "売上合計(税込)"]], max_h=320)

        st.stop()

    # ==========================================================================
    # ★ モードB: 🚚 FBA出荷完了ベース（税込統一・SKUクリックで1個粗利＆Excel比較）
    # ==========================================================================
    st.caption(
        "※ **FBA出荷完了ベース（税込表記）**：Amazon倉庫から実際に発送完了した時点の明細（倉庫FC・配送業者・追跡番号）を表示します。"
        "表内の **「🔍 SKU」** をクリックすると、右側スペースに **1個売れたときの手数料内訳・販売/商品ベース両利益率・Excelとの差額** が表示されます。"
    )
    fba_monthly_map = discover_fba_shipment_files(ctx)
    sorted_fba_yms = sorted(fba_monthly_map.keys(), reverse=True)

    top_c1, top_c2, top_c3 = st.columns([2.05, 0.95, 1.55])
    with top_c1:
        if sorted_fba_yms:
            _fba_cur = st.session_state.get("fba_ship_ym_sel", sorted_fba_yms[0])
            _fba_is_all = (_fba_cur == "（全月合算）") and (len(sorted_fba_yms) >= 2)
            if (not _fba_is_all) and (_fba_cur not in sorted_fba_yms):
                _fba_cur = sorted_fba_yms[0]
            sel_fba_ym = render_month_calendar_picker(
                "📅 対象月を選択",
                sorted_fba_yms,
                sorted_fba_yms[0] if _fba_is_all else _fba_cur,
                mode="single",
                key="fba_ship_ym_sel",
                allow_all=(len(sorted_fba_yms) >= 2),
                is_all_selected=_fba_is_all,
            )
            st.session_state["fba_ship_ym_sel"] = sel_fba_ym
        else:
            sel_fba_ym = "（データなし）"
    with top_c2:
        st.write("")
        if st.button("🔄 最新CSVを再読込", use_container_width=True, key="fba_ship_reload_btn"):
            _sync_fba_shipments_from_gdrive_light(ctx, force=True)
            st.cache_data.clear()
            st.rerun()
    with top_c3:
        with st.expander("📥 FBA出荷・手数料CSVを手動アップロード（任意）", expanded=False):
            up_fba_files = st.file_uploader(
                "FBA出荷明細 / SKU別集計 / 手数料実績・見積 CSVを選択（複数可）",
                type=["csv"],
                accept_multiple_files=True,
                key="fba_ship_manual_uploader",
            )
            if up_fba_files:
                os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
                for _uf in up_fba_files:
                    _dst = os.path.join(AMZ_SHIP_CACHE_DIR, _uf.name)
                    with open(_dst, "wb") as _fo:
                        _fo.write(_uf.getbuffer())
                st.cache_data.clear()
                st.success(f"✅ {len(up_fba_files)} 件のCSVを読み込みました。")
                time.sleep(0.3)
                st.rerun()

    if not sorted_fba_yms:
        st.info(
            "まだFBA出荷CSVが見つかりません。\n\n"
            "1. PCで `python sync_amazon_sp_local.py --mode shipments` を実行して `G:\\マイドライブ\\売上ダッシュボード\\アマゾン出荷` へCSVを出力してください。\n"
            "2. クラウド版から閲覧している場合は、Googleドライブへの同期反映後に上の **「🔄 最新CSVを再読込」** を押してください。"
        )
        st.stop()

    detail_dfs = []
    summary_dfs = []
    latest_mt = 0.0
    target_yms_load = sorted_fba_yms if sel_fba_ym == "（全月合算）" else [sel_fba_ym]
    sp_fee_map_fba, sp_fee_mt_fba = _load_sp_fee_map_for_yms(target_yms_load)
    freshness_cap_fba = (
        f"Excel更新: {_fmt_mt_short(_prof_xlsx_mt)} / "
        f"SP実績: {_fmt_mt_short(sp_fee_mt_fba)} / "
        f"SP見積: {_fmt_mt_short(_sp_est_mt)}"
    )

    for _ym in target_yms_load:
        rec = fba_monthly_map.get(_ym, {})
        if rec.get("mtime", 0.0) > latest_mt:
            latest_mt = rec["mtime"]
        if rec.get("detail"):
            _d_part = load_fba_detail_df(rec["detail"], os.path.getmtime(rec["detail"]))
            if not _d_part.empty:
                _d_part = _d_part.copy()
                _d_part["対象月"] = _ym
                detail_dfs.append(_d_part)
        if rec.get("summary") and sel_fba_ym != "（全月合算）":
            _s_part = load_fba_summary_df(rec["summary"], os.path.getmtime(rec["summary"]))
            if not _s_part.empty:
                summary_dfs.append(_s_part)

    fba_detail_df = pd.concat(detail_dfs, ignore_index=True) if detail_dfs else pd.DataFrame()
    if not fba_detail_df.empty:
        fba_detail_df = fba_detail_df.sort_values(["出荷日時(JST)", "Amazon注文番号"], ascending=[False, False]).reset_index(drop=True)

    if summary_dfs:
        fba_summary_raw = pd.concat(summary_dfs, ignore_index=True)
    elif not fba_detail_df.empty:
        fba_summary_raw = build_fba_sku_summary_from_detail(fba_detail_df)
    else:
        fba_summary_raw = pd.DataFrame()

    sum_view_df = enrich_fba_summary_table(fba_summary_raw, _fba_sku_name_map, _fba_code_to_name)

    if not fba_detail_df.empty:
        kpi_qty = int(fba_detail_df["出荷数量"].sum())
        kpi_lines = len(fba_detail_df)
        kpi_orders = int(fba_detail_df["Amazon注文番号"].nunique())
        kpi_amt = int(fba_detail_df["商品金額"].sum())
        kpi_skus = int(fba_detail_df["SKU"].nunique())
    elif not fba_summary_raw.empty:
        kpi_qty = int(fba_summary_raw["出荷数量合計"].sum())
        kpi_lines = int(fba_summary_raw["出荷件数"].sum())
        kpi_orders = kpi_lines
        kpi_amt = int(fba_summary_raw["商品金額合計"].sum())
        kpi_skus = int(fba_summary_raw["SKU"].nunique())
    else:
        kpi_qty = kpi_lines = kpi_orders = kpi_amt = kpi_skus = 0

    upd_lbl = (
        (datetime.utcfromtimestamp(latest_mt) + timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
        if latest_mt > 0 else "-"
    )
    avg_per_order = (kpi_qty / kpi_orders) if kpi_orders > 0 else 0.0

    st.markdown(
        f"<div class='total-card'>"
        f"<b>対象:</b> {sel_fba_ym}（🚚 FBA出荷ベース） &nbsp;|&nbsp; "
        f"<b>出荷数量合計:</b> <span style='color:#1d4ed8; font-size:16px; font-weight:800;'>{kpi_qty:,} 個</span> &nbsp;|&nbsp; "
        f"<b>出荷明細:</b> {kpi_lines:,} 件（ユニーク注文: {kpi_orders:,} 件 / 平均 {avg_per_order:.2f} 個） &nbsp;|&nbsp; "
        f"<b>商品金額合計(税込):</b> <span style='color:#d93025; font-size:16px; font-weight:800;'>¥{kpi_amt:,}</span> &nbsp;|&nbsp; "
        f"<b>稼働SKU:</b> {kpi_skus:,} SKU &nbsp;|&nbsp; "
        f"<span style='color:#475569; font-size:12px;'>最終更新: {upd_lbl}</span>"
        f"</div>",
        unsafe_allow_html=True,
    )

    _fba_sub_view = st.radio(
        "表示切替（FBA出荷ベース）",
        [
            "📦 SKU別 出荷集計",
            "📋 FBA出荷明細 検索",
            "📈 日別・倉庫別・配送業者別 推移",
        ],
        horizontal=True,
        label_visibility="collapsed",
        key="amz_fba_sub_view_radio",
    )

    # ---------- Tab 1: SKU別 出荷集計（左：表 / 右：1個あたり手数料＆両利益率＆Excel比較） ----------
    if _fba_sub_view.startswith("📦"):
        if sum_view_df.empty:
            st.info("この月のSKU別集計データはまだありません（出荷0件）。")
        else:
            sc1, sc2, sc3 = st.columns([2.2, 1.4, 1.2])
            with sc1:
                sku_kw = st.text_input(
                    "🔎 SKU・社内商品名で絞り込み",
                    value="",
                    placeholder="例: ABO-08 / 防災トイレ / 電池チェッカー",
                    key="fba_sku_kw_input",
                ).strip()
            with sc2:
                sku_sort_opt = st.selectbox(
                    "並び順",
                    ["商品金額合計(税込)（多い順）", "出荷数量合計（多い順）", "出荷件数（多い順）", "SKU（昇順）"],
                    index=0,
                    key="fba_sku_sort_sel",
                )
            with sc3:
                st.write("")
                st.write("")

            filt_sum = sum_view_df.copy()
            if sku_kw:
                kw_l = sku_kw.lower()
                mask_s = (
                    filt_sum["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_sum["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                )
                filt_sum = filt_sum[mask_s].copy()

            if sku_sort_opt == "商品金額合計(税込)（多い順）":
                filt_sum = filt_sum.sort_values(["商品金額合計(税込)", "出荷数量合計"], ascending=[False, False])
            elif sku_sort_opt == "出荷数量合計（多い順）":
                filt_sum = filt_sum.sort_values(["出荷数量合計", "商品金額合計(税込)"], ascending=[False, False])
            elif sku_sort_opt == "出荷件数（多い順）":
                filt_sum = filt_sum.sort_values(["出荷件数", "出荷数量合計"], ascending=[False, False])
            else:
                filt_sum = filt_sum.sort_values("SKU", ascending=True)

            filt_sum = filt_sum.reset_index(drop=True)
            filt_sum["順位"] = range(1, len(filt_sum) + 1)

            dl_c1, dl_c2 = st.columns([3.5, 1.3])
            with dl_c1:
                st.caption(
                    f"表示中: **{len(filt_sum):,} SKU** ／ "
                    f"出荷数量計: **{int(filt_sum['出荷数量合計'].sum()):,} 個** ／ "
                    f"商品金額計(税込): **¥{int(filt_sum['商品金額合計(税込)'].sum()):,}**"
                )
            with dl_c2:
                st.download_button(
                    "📥 SKU別出荷集計をExcel保存",
                    data=generate_excel_bytes(filt_sum, f"FBA出荷SKU別_{sel_fba_ym}"),
                    file_name=f"FBA出荷集計_SKU別_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_fba_sku_xlsx",
                )

            col_tbl_f, col_side_f = st.columns([2.85, 1.85]) if not is_mobile_view else (st.container(), st.container())
            with col_tbl_f:
                clicked_fba_sku = render_clickable_product_table(filt_sum, comp_key="amz_fba_sku_clickable_tbl", max_h=560)
                if clicked_fba_sku and isinstance(clicked_fba_sku, dict) and clicked_fba_sku.get("sku"):
                    if clicked_fba_sku.get("ts") != st.session_state.get("_last_amz_fba_sku_ts", 0):
                        st.session_state["_last_amz_fba_sku_ts"] = clicked_fba_sku.get("ts")
                        st.session_state["amz_fba_selected_sku"] = str(clicked_fba_sku["sku"]).strip()

            sel_fba_sku = st.session_state.get("amz_fba_selected_sku", "")
            if (not sel_fba_sku) or (sel_fba_sku not in filt_sum["SKU"].values):
                sel_fba_sku = str(filt_sum["SKU"].iloc[0]) if not filt_sum.empty else ""

            with col_side_f:
                if sel_fba_sku and not filt_sum.empty:
                    sel_row_f = filt_sum[filt_sum["SKU"] == sel_fba_sku].iloc[0]
                    _render_sku_unit_profit_panel(
                        sel_fba_sku,
                        str(sel_row_f["社内商品名"]),
                        int(sel_row_f["平均単価(税込)"]),
                        _excel_fee_map, cost_master_dict, sp_fee_map_fba, _sp_est_map,
                        fee_source_mode, default_fee_cfg,
                        diff_thresh_yen=diff_thresh_yen,
                        diff_thresh_pct=diff_thresh_pct,
                        freshness_caption=freshness_cap_fba,
                    )
                else:
                    _render_sku_unit_profit_panel(
                        "", "", 0, _excel_fee_map, cost_master_dict, sp_fee_map_fba, _sp_est_map,
                        fee_source_mode, default_fee_cfg,
                        diff_thresh_yen=diff_thresh_yen,
                        diff_thresh_pct=diff_thresh_pct,
                        freshness_caption=freshness_cap_fba,
                    )

            _render_amz_discrepancy_expander(
                filt_sum, _excel_fee_map, cost_master_dict, sp_fee_map_fba, _sp_est_map,
                fee_source_mode, default_fee_cfg, diff_thresh_yen, diff_thresh_pct,
                key_prefix="amz_fba",
            render_universal_table=render_universal_table,
        )

    # ---------- Tab 2: FBA出荷明細 検索 ----------
    elif _fba_sub_view.startswith("📋"):
        if fba_detail_df.empty:
            st.info("この月のFBA出荷明細CSVが見つからないか、出荷件数が0件です。")
        else:
            det_work = fba_detail_df.copy()
            det_work["社内商品名"] = det_work["SKU"].apply(
                lambda sk: _fba_sku_name_map.get(sk) or _fba_code_to_name.get(sk) or ""
            )

            valid_dates = sorted([d for d in det_work["出荷日"].unique() if re.match(r"^\d{4}-\d{2}-\d{2}$", str(d))])
            fc_opts = ["（すべて）"] + sorted([x for x in det_work["フルフィルメントセンター"].unique() if x])
            car_opts = ["（すべて）"] + sorted([x for x in det_work["配送業者"].unique() if x])

            fc1, fc2, fc3, fc4 = st.columns([2.2, 1.2, 1.1, 1.1])
            with fc1:
                det_kw = st.text_input(
                    "🔎 横断検索（注文番号・SKU・社内商品名・追跡番号・出荷ID）",
                    value="",
                    placeholder="例: 250- / ABO-08 / 追跡番号",
                    key="fba_det_kw_input",
                ).strip()
            with fc2:
                if valid_dates:
                    date_opts = ["（全期間）"] + valid_dates[::-1]
                    sel_det_day = st.selectbox("出荷日（単日絞り込み）", date_opts, index=0, key="fba_det_day_sel")
                else:
                    sel_det_day = "（全期間）"
            with fc3:
                sel_fc = st.selectbox("倉庫（FC）", fc_opts, index=0, key="fba_det_fc_sel")
            with fc4:
                sel_car = st.selectbox("配送業者", car_opts, index=0, key="fba_det_car_sel")

            filt_det = det_work.copy()
            if det_kw:
                kw_l = det_kw.lower()
                mask_d = (
                    filt_det["Amazon注文番号"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["SKU"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["社内商品名"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["追跡番号"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                    | filt_det["出荷ID"].astype(str).str.lower().str.contains(kw_l, regex=False, na=False)
                )
                filt_det = filt_det[mask_d].copy()

            if sel_det_day != "（全期間）":
                filt_det = filt_det[filt_det["出荷日"] == sel_det_day].copy()
            if sel_fc != "（すべて）":
                filt_det = filt_det[filt_det["フルフィルメントセンター"] == sel_fc].copy()
            if sel_car != "（すべて）":
                filt_det = filt_det[filt_det["配送業者"] == sel_car].copy()

            disp_cols = [
                "出荷日時(JST)", "Amazon注文番号", "SKU", "社内商品名", "出荷数量",
                "商品金額", "配送料", "フルフィルメントセンター",
                "配送業者", "追跡番号", "お届け予定日", "出荷ID",
            ]
            filt_det_disp = filt_det[[c for c in disp_cols if c in filt_det.columns]].rename(
                columns={"商品金額": "商品金額(税込)"}
            ).reset_index(drop=True)

            dc1, dc2, dc3, dc4 = st.columns([2.2, 1.0, 1.0, 1.0])
            with dc1:
                st.caption(
                    f"該当明細: **{len(filt_det_disp):,} 件** ／ "
                    f"出荷数量計: **{int(filt_det_disp['出荷数量'].sum()):,} 個** ／ "
                    f"商品金額計(税込): **¥{int(filt_det_disp['商品金額(税込)'].sum()):,}**"
                )
            with dc2:
                max_rows_lbl = st.selectbox(
                    "表示件数上限",
                    ["最新300件", "最新1,000件", "全件表示"],
                    index=0,
                    label_visibility="collapsed",
                    key="fba_det_limit_sel",
                )
            with dc3:
                st.download_button(
                    "📥 明細をExcel保存",
                    data=generate_excel_bytes(filt_det_disp, f"FBA出荷明細_{sel_fba_ym}"),
                    file_name=f"FBA出荷明細_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_fba_det_xlsx",
                )
            with dc4:
                st.download_button(
                    "📥 明細をCSV保存",
                    data=filt_det_disp.to_csv(index=False).encode("utf-8-sig"),
                    file_name=f"FBA出荷明細_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.csv",
                    mime="text/csv",
                    use_container_width=True,
                    key="dl_fba_det_csv",
                )

            if max_rows_lbl == "最新300件":
                show_det_df = filt_det_disp.head(300)
            elif max_rows_lbl == "最新1,000件":
                show_det_df = filt_det_disp.head(1000)
            else:
                show_det_df = filt_det_disp

            if len(filt_det_disp) > len(show_det_df):
                st.caption(f"※高速表示のため先頭 {len(show_det_df):,} 件を表示中（Excel/CSV保存には全 {len(filt_det_disp):,} 件が出力されます）。")

            render_universal_table(show_det_df, max_h=560)

    # ---------- Tab 3: 日別・倉庫別・配送業者別 推移 ----------
    else:
        if fba_detail_df.empty:
            st.info("日別・倉庫別の集計にはFBA出荷明細CSVが必要です。")
        else:
            daily_agg = (
                fba_detail_df[fba_detail_df["出荷日"].astype(str).str.strip().ne("")]
                .groupby("出荷日", as_index=False)
                .agg(
                    注文数=("Amazon注文番号", "nunique"),
                    明細件数=("Amazon注文番号", "count"),
                    出荷数量=("出荷数量", "sum"),
                    **{"商品金額合計(税込)": ("商品金額", "sum")},
                )
                .sort_values("出荷日", ascending=True)
                .reset_index(drop=True)
            )
            if not daily_agg.empty:
                st.markdown("##### 📅 日別 FBA出荷数量推移")
                st.bar_chart(daily_agg.set_index("出荷日")[["出荷数量"]], height=260, use_container_width=True)

                td1, td2 = st.columns([3.5, 1.3])
                with td1:
                    st.caption(f"集計日数: **{len(daily_agg)} 日** ／ 1日平均出荷数: **{daily_agg['出荷数量'].mean():.1f} 個**")
                with td2:
                    st.download_button(
                        "📥 日別推移をExcel保存",
                        data=generate_excel_bytes(daily_agg.iloc[::-1].reset_index(drop=True), f"FBA日別推移_{sel_fba_ym}"),
                        file_name=f"FBA日別推移_{sel_fba_ym}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_fba_daily_xlsx",
                    )
                render_universal_table(daily_agg.iloc[::-1].reset_index(drop=True), max_h=340)

            st.markdown("---")
            tc1, tc2 = st.columns(2)
            tot_q_tr = max(1, int(fba_detail_df["出荷数量"].sum()))

            with tc1:
                st.markdown("##### 🏭 フルフィルメントセンター（倉庫）別")
                fc_agg = (
                    fba_detail_df.assign(
                        フルフィルメントセンター=fba_detail_df["フルフィルメントセンター"].replace("", "（不明）")
                    )
                    .groupby("フルフィルメントセンター", as_index=False)
                    .agg(
                        出荷件数=("Amazon注文番号", "count"),
                        出荷数量合計=("出荷数量", "sum"),
                        **{"商品金額合計(税込)": ("商品金額", "sum")},
                    )
                    .sort_values("出荷数量合計", ascending=False)
                    .reset_index(drop=True)
                )
                fc_agg["構成比"] = fc_agg["出荷数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                render_universal_table(fc_agg[["フルフィルメントセンター", "出荷件数", "出荷数量合計", "構成比", "商品金額合計(税込)"]], max_h=360)

            with tc2:
                st.markdown("##### 🚛 配送業者別")
                car_agg = (
                    fba_detail_df.assign(
                        配送業者=fba_detail_df["配送業者"].replace("", "（不明）")
                    )
                    .groupby("配送業者", as_index=False)
                    .agg(
                        出荷件数=("Amazon注文番号", "count"),
                        出荷数量合計=("出荷数量", "sum"),
                        **{"商品金額合計(税込)": ("商品金額", "sum")},
                    )
                    .sort_values("出荷数量合計", ascending=False)
                    .reset_index(drop=True)
                )
                car_agg["構成比"] = car_agg["出荷数量合計"].apply(lambda q: f"{(q / tot_q_tr * 100.0):.1f}%")
                render_universal_table(car_agg[["配送業者", "出荷件数", "出荷数量合計", "構成比", "商品金額合計(税込)"]], max_h=360)

    st.stop()
