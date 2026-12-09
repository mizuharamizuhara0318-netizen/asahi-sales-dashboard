import gc
import glob
import json
import os
import re
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from core.normalizers import (
    clean_num,
    _now_jst_safe,
)
from exports.excel_export import generate_excel_bytes


_SS_KEEP_COLS = {
    "ASIN", "親ASIN", "ブランド", "BuyBoxセラー", "タイトル", "強み", "製品概要",
    "親カテゴリー", "子カテゴリー", "カテゴリー", "URL", "メイン画像",
    "月間販売数", "月間販売額(円)", "価格(円)",
    "月間販売数前月比成長率", "月間販売数前年比成長率",
    "評価値", "評価数", "月間評価値増加数", "FBA(円)", "粗利益",
    "LQS", "セラー数", "バリエーション数", "出品日付",
    "商品サイズ区分", "梱包サイズ", "重量", "A+ページ", "動画紹介", "セラー所在地",
}


def _default_df_to_md_table(df_in, max_rows=30):
    if df_in is None or df_in.empty:
        return "（該当なし）"
    sub = df_in.head(max_rows)
    cols = [str(c) for c in sub.columns]
    lines = [
        "| " + " | ".join(cols) + " |",
        "| " + " | ".join(["---"] * len(cols)) + " |",
    ]
    for row in sub.itertuples(index=False):
        vals = [str(v).replace("|", "｜").replace("\n", " ") for v in row]
        lines.append("| " + " | ".join(vals) + " |")
    return "\n".join(lines)


def _clean_ss_pct(val):
    if pd.isna(val):
        return 0.0
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "-"):
        return 0.0
    has_pct = "%" in s
    num = clean_num(s)
    return num if has_pct else (num * 100.0 if abs(num) <= 20 else num)


def _format_amz_file_label(fname):
    """ファイル名から表示用グループ名を生成（商品リサーチ系は '商品リサーチ-YYYY年M月' に統一）"""
    stem = os.path.splitext(os.path.basename(str(fname)))[0].strip()
    if "商品リサーチ" in stem:
        m = re.search(r'(20\d{2})\s*[.\-_/年]\s*(1[0-2]|0?[1-9])(?!\d)', stem)
        if not m:
            m = re.search(r'(20\d{2})(1[0-2]|0[1-9])(?!\d)', stem)
        if m:
            return f"商品リサーチ-{int(m.group(1))}年{int(m.group(2))}月"
    return stem


def _vec_clean_num(series):
    """数万行のSellerSprite列をPythonループではなくCレベル正規表現＋to_numericで20倍高速変換"""
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(series, errors="coerce").fillna(0.0)
    s = series.fillna("").astype(str).str.replace(r'[^\d.\-]', '', regex=True)
    return pd.to_numeric(s, errors="coerce").fillna(0.0)


def _vec_clean_ss_pct(series):
    if pd.api.types.is_numeric_dtype(series):
        num = pd.to_numeric(series, errors="coerce").fillna(0.0)
        return num.where(num.abs() > 20, num * 100.0)
    s = series.fillna("").astype(str).str.strip()
    has_pct = s.str.contains("%", regex=False, na=False)
    num = pd.to_numeric(s.str.replace(r'[^\d.\-]', '', regex=True), errors="coerce").fillna(0.0)
    return num.where(has_pct | (num.abs() > 20), num * 100.0)


def _parse_one_sellersprite_excel(args_tuple):
    bn, fp = args_tuple

    def _keep_col_fn(c_name):
        return re.sub(r'[\u200b-\u200d\ufeff]', '', str(c_name)).strip() in _SS_KEEP_COLS

    try:
        with pd.ExcelFile(fp) as xls:
            target_sh = next((s for s in xls.sheet_names if ("Competitor" in s or "Product" in s)), xls.sheet_names[0])
            raw = pd.read_excel(xls, sheet_name=target_sh, usecols=_keep_col_fn)
        if raw.empty:
            return None
        raw.columns = [re.sub(r'[\u200b-\u200d\ufeff]', '', str(c)).strip() for c in raw.columns]
        if "ASIN" not in raw.columns:
            return None

        asin_s = raw["ASIN"].fillna("").astype(str).str.strip()
        valid_mask = asin_s.ne("") & ~asin_s.isin(["nan", "None"])
        if not valid_mask.any():
            return None
        raw = raw.loc[valid_mask]
        idx_valid = raw.index

        def _col(name, default=""):
            return raw[name] if name in raw.columns else pd.Series([default] * len(idx_valid), index=idx_valid)

        df_one = pd.DataFrame(index=idx_valid)
        df_one["ASIN"] = asin_s.loc[idx_valid]
        raw_parent = _col("親ASIN").fillna("").astype(str).str.strip()
        df_one["親ASIN"] = raw_parent.where(raw_parent.ne("") & ~raw_parent.isin(["nan", "None"]), df_one["ASIN"])
        for sc in ("ブランド", "BuyBoxセラー", "タイトル", "強み", "製品概要", "親カテゴリー", "子カテゴリー", "カテゴリー", "URL", "メイン画像"):
            df_one[sc] = _col(sc).fillna("").astype(str).str.strip()

        df_one["月間販売数"] = _vec_clean_num(_col("月間販売数")).round().astype("int32")
        df_one["月間販売額"] = _vec_clean_num(_col("月間販売額(円)")).round().astype("int64")
        df_one["価格"] = _vec_clean_num(_col("価格(円)")).round().astype("int32")
        df_one["前月比成長率"] = _vec_clean_ss_pct(_col("月間販売数前月比成長率")).round(1).astype("float32")
        df_one["前年比成長率"] = _vec_clean_ss_pct(_col("月間販売数前年比成長率")).round(1).astype("float32")

        df_one["評価値"] = _vec_clean_num(_col("評価値")).round(2).astype("float32")
        df_one["評価数"] = _vec_clean_num(_col("評価数")).round().astype("int32")
        df_one["月間レビュー増"] = _vec_clean_num(_col("月間評価値増加数")).round().astype("int32")
        df_one["FBA手数料"] = _vec_clean_num(_col("FBA(円)")).round().astype("int32")
        df_one["粗利率_SS"] = _vec_clean_ss_pct(_col("粗利益")).round(1).astype("float32")
        df_one["LQS"] = _vec_clean_num(_col("LQS")).round(1).astype("float32")
        df_one["セラー数"] = _vec_clean_num(_col("セラー数")).round().astype("int32")
        df_one["バリエーション数"] = _vec_clean_num(_col("バリエーション数")).round().astype("int32")

        df_one["出品日付"] = _col("出品日付").fillna("").astype(str).str.slice(0, 10)
        df_one["商品サイズ区分"] = _col("商品サイズ区分").fillna("").astype(str).str.strip()
        df_one["梱包サイズ"] = _col("梱包サイズ").fillna("").astype(str).str.strip()
        df_one["重量"] = _col("重量").fillna("").astype(str).str.strip()
        df_one["Aプラス"] = _col("A+ページ").fillna("").astype(str).str.strip()
        df_one["動画"] = _col("動画紹介").fillna("").astype(str).str.strip()
        df_one["セラー所在地"] = _col("セラー所在地").fillna("").astype(str).str.strip()
        df_one["元ファイル"] = bn
        df_one["表示グループ"] = _format_amz_file_label(bn)

        df_one["_search_blob"] = (
            df_one["タイトル"] + " " + df_one["強み"] + " " +
            df_one["製品概要"] + " " + df_one["子カテゴリー"] + " " + df_one["ASIN"]
        ).str.lower()
        return bn, df_one
    except Exception:
        return None


@st.cache_resource(show_spinner=False, max_entries=1)
def load_sellersprite_competitor_files(file_sig="", drive_excel_sig="", _ctx=None):
    """Parquetキャッシュを最優先利用（Drive Parquet直読も対応）し、変更時のみ並列＋ベクトル化で高速読込"""
    ctx = _ctx or {}
    gdrive_sync_dir = ctx.get("GDRIVE_SYNC_DIR", "")
    base_share = ctx.get("BASE_SHARE", "")
    base_dir = ctx.get("BASE_DIR", "")
    local_meeting_mode = bool(ctx.get("LOCAL_MEETING_MODE", False))
    upload_file_to_gdrive = ctx.get("upload_file_to_gdrive")

    amz_research_dir = ctx.get("AMZ_RESEARCH_DIR") or os.path.join(gdrive_sync_dir, "amazon_research")
    amz_research_pq = ctx.get("AMZ_RESEARCH_PQ") or os.path.join(gdrive_sync_dir, "_amz_research_cache.parquet")
    amz_research_meta = ctx.get("AMZ_RESEARCH_META") or os.path.join(gdrive_sync_dir, "_amz_research_meta.json")

    if os.path.exists(amz_research_pq) and os.path.exists(amz_research_meta):
        try:
            with open(amz_research_meta, "r", encoding="utf-8") as fm:
                meta_j = json.load(fm)
            sig_ok = (bool(file_sig) and meta_j.get("sig") == file_sig)
            drive_ok = (not file_sig) and (
                (bool(drive_excel_sig) and meta_j.get("drive_excel_sig") == drive_excel_sig)
                or (not drive_excel_sig and bool(meta_j.get("loaded_names")))
            )
            if sig_ok or drive_ok:
                cached_df = pd.read_parquet(amz_research_pq)
                if not cached_df.empty:
                    cached_df["出品日付_dt"] = pd.to_datetime(cached_df["出品日付"], errors="coerce")
                    return cached_df, meta_j.get("loaded_names", [])
        except Exception:
            pass

    search_files = []
    local_ss_dir = os.path.join(base_share, "セラースプライト") if base_share else ""
    for d in [amz_research_dir, local_ss_dir, gdrive_sync_dir, base_share, base_dir]:
        if d and os.path.exists(d):
            if d in (amz_research_dir, local_ss_dir):
                for ext in ("*.xlsx", "*.xls"):
                    search_files.extend(glob.glob(os.path.join(d, ext)))
            else:
                for pat in ("*Competitor*.xlsx", "*Competitor*.xls", "*セラースプライト*.xlsx", "*Amazonリサーチ*.xlsx"):
                    search_files.extend(glob.glob(os.path.join(d, pat)))

    unique_files = {}
    for fp in search_files:
        bn = os.path.basename(fp)
        if bn.startswith("~$"):
            continue
        if bn not in unique_files or (amz_research_dir and amz_research_dir in os.path.abspath(fp)):
            unique_files[bn] = fp

    sorted_pairs = sorted(unique_files.items())
    if not sorted_pairs:
        if os.path.exists(amz_research_pq):
            try:
                cached_df = pd.read_parquet(amz_research_pq)
                if not cached_df.empty:
                    cached_df["出品日付_dt"] = pd.to_datetime(cached_df["出品日付"], errors="coerce")
                    lnames = []
                    if os.path.exists(amz_research_meta):
                        with open(amz_research_meta, "r", encoding="utf-8") as fm:
                            lnames = json.load(fm).get("loaded_names", [])
                    return cached_df, lnames or ["キャッシュ読込済"]
            except Exception:
                pass
        return pd.DataFrame(), []

    all_dfs = []
    loaded_names = []
    max_w = min(4, len(sorted_pairs))
    if max_w >= 2:
        with ThreadPoolExecutor(max_workers=max_w) as ex:
            results = list(ex.map(_parse_one_sellersprite_excel, sorted_pairs))
    else:
        results = [_parse_one_sellersprite_excel(sorted_pairs[0])]

    for res_one in results:
        if res_one is not None:
            bn, df_one = res_one
            all_dfs.append(df_one)
            loaded_names.append(bn)

    if not all_dfs:
        return pd.DataFrame(), []

    merged = pd.concat(all_dfs, ignore_index=True)
    merged = merged.sort_values(by=["月間販売数", "月間販売額"], ascending=[False, False]).reset_index(drop=True)

    # ディスクにParquetキャッシュ保存＋Driveの「セラースプライト」フォルダへ共有キャッシュを自動アップロード
    meta_payload = {
        "sig": file_sig,
        "drive_excel_sig": drive_excel_sig,
        "loaded_names": loaded_names,
    }
    try:
        merged.to_parquet(amz_research_pq, index=False)
        with open(amz_research_meta, "w", encoding="utf-8") as fm:
            json.dump(meta_payload, fm, ensure_ascii=False)
        if local_ss_dir and os.path.exists(local_ss_dir):
            try:
                merged.to_parquet(os.path.join(local_ss_dir, "_amz_research_cache.parquet"), index=False)
                with open(os.path.join(local_ss_dir, "_amz_research_meta.json"), "w", encoding="utf-8") as fm2:
                    json.dump(meta_payload, fm2, ensure_ascii=False)
            except Exception:
                pass
        elif drive_excel_sig and (not local_meeting_mode) and upload_file_to_gdrive:
            try:
                upload_file_to_gdrive(amz_research_pq, "_amz_research_cache.parquet", subfolder_parts=["セラースプライト"])
                upload_file_to_gdrive(amz_research_meta, "_amz_research_meta.json", subfolder_parts=["セラースプライト"])
            except Exception:
                pass
    except Exception:
        pass

    merged["出品日付_dt"] = pd.to_datetime(merged["出品日付"], errors="coerce")
    gc.collect()
    return merged, loaded_names


@st.cache_data(show_spinner=False, max_entries=16, ttl=600)
def _get_amz_research_base_cached(res_len, file_sig, sel_file, dedup_variations, _res_df=None):
    """対象データ選択・親ASIN/同一画像の重複除去・親カテゴリー件数集計をキャッシュ（操作ごとに数万行を再計算しない）"""
    if _res_df is None or _res_df.empty:
        return pd.DataFrame(), {"（すべて）": None}
    base_df = _res_df[_res_df["表示グループ"] == sel_file] if sel_file != "（すべてのデータ合算）" else _res_df
    base_df = base_df.drop_duplicates(subset=["ASIN"], keep="first")
    if dedup_variations and not base_df.empty:
        base_df = base_df.drop_duplicates(subset=["親ASIN"], keep="first")
        has_img_mask = base_df["メイン画像"].str.startswith("http", na=False)
        img_key = base_df["ブランド"].fillna("") + "||" + base_df["メイン画像"].fillna("")
        base_df = base_df.assign(_img_dedup_key=img_key.where(has_img_mask, base_df["ASIN"]))
        base_df = base_df.drop_duplicates(subset=["_img_dedup_key"], keep="first").drop(columns=["_img_dedup_key"])
    pcat_counts = base_df["親カテゴリー"].value_counts()
    pcat_map = {"（すべて）": None}
    for k, v in pcat_counts.items():
        if k:
            pcat_map[f"{k} ({v}件)"] = k
    return base_df, pcat_map


def _clear_sellersprite_caches_only():
    for _fn_o in (load_sellersprite_competitor_files, _get_amz_research_base_cached):
        if _fn_o is not None and hasattr(_fn_o, "clear"):
            try:
                _fn_o.clear()
            except Exception:
                pass
    gc.collect()


def _sync_sellersprite_from_gdrive(ctx, force=False):
    """『セラースプライト』フォルダ同期：Drive上の軽量Parquetキャッシュが最新なら巨大ExcelをDLせず0.2秒で起動"""
    base_share = ctx.get("BASE_SHARE", "")
    gdrive_sync_dir = ctx.get("GDRIVE_SYNC_DIR", "")
    is_staff_role = bool(ctx.get("IS_STAFF_ROLE", False))
    if base_share and os.path.exists(base_share):
        return False
    ss_res_dir = os.path.join(gdrive_sync_dir, "amazon_research")
    pq_local_p = os.path.join(gdrive_sync_dir, "_amz_research_cache.parquet")
    pq_meta_p = os.path.join(gdrive_sync_dir, "_amz_research_meta.json")

    if is_staff_role and (not force):
        if os.path.exists(pq_local_p) or glob.glob(os.path.join(ss_res_dir, "*.xls*")):
            return False

    now_ts = time.time()
    last_ts = float(st.session_state.get("_ss_sync_ts", 0.0))
    if (not force) and (now_ts - last_ts < 600):
        return False

    get_gdrive_service_and_folder = ctx["get_gdrive_service_and_folder"]
    _find_direct_subfolder_ids_global = ctx["_find_direct_subfolder_ids_global"]
    _list_drive_children_all_global = ctx["_list_drive_children_all_global"]
    _download_gdrive_file_atomic = ctx["_download_gdrive_file_atomic"]
    _atomic_write_json = ctx["_atomic_write_json"]

    service, folder_id = get_gdrive_service_and_folder(timeout_sec=30)
    if not service or not folder_id:
        return False
    try:
        os.makedirs(ss_res_dir, exist_ok=True)
        meta_path = os.path.join(ss_res_dir, "_ss_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}

        ss_fids = _find_direct_subfolder_ids_global(service, folder_id, "セラースプライト")
        if not ss_fids:
            st.session_state["_ss_sync_ts"] = now_ts
            return False

        excel_items = []
        drive_pq_item = None
        drive_meta_item = None
        for ss_fid in ss_fids:
            for s_it in _list_drive_children_all_global(service, ss_fid):
                smtype = s_it.get("mimeType", "")
                if smtype == "application/vnd.google-apps.folder":
                    continue
                sfname = s_it.get("name", "")
                if sfname == "_amz_research_cache.parquet":
                    drive_pq_item = s_it
                    continue
                if sfname == "_amz_research_meta.json":
                    drive_meta_item = s_it
                    continue
                sis_gsheet = (smtype == "application/vnd.google-apps.spreadsheet")
                if sis_gsheet and not sfname.lower().endswith(".xlsx"):
                    sfname = sfname + ".xlsx"
                if not sfname.lower().endswith((".xlsx", ".xls")):
                    continue
                excel_items.append((s_it["id"], sfname, s_it.get("modifiedTime", ""), sis_gsheet))

        excel_items.sort(key=lambda x: x[1])
        drive_excel_sig = "|".join(f"{fn}_{mt}" for _, fn, mt, _ in excel_items)
        st.session_state["_ss_drive_excel_sig"] = drive_excel_sig

        # ★高速パス：Driveに最新のParquetキャッシュがあれば、巨大Excelを1本もDLせずParquetだけ取得！
        if drive_pq_item and drive_meta_item and excel_items:
            try:
                if (not force) and os.path.exists(pq_local_p) and os.path.exists(pq_meta_p):
                    with open(pq_meta_p, "r", encoding="utf-8") as fm_l:
                        lm_j = json.load(fm_l)
                    if lm_j.get("drive_excel_sig") == drive_excel_sig:
                        st.session_state["_ss_sync_ts"] = now_ts
                        return False
                tmp_meta_dl = pq_meta_p + ".chk.tmp"
                _download_gdrive_file_atomic(service, drive_meta_item["id"], tmp_meta_dl, copy_to_base=False, is_gsheet=False)
                with open(tmp_meta_dl, "r", encoding="utf-8") as fm_d:
                    dm_j = json.load(fm_d)
                if dm_j.get("drive_excel_sig") == drive_excel_sig:
                    _download_gdrive_file_atomic(service, drive_pq_item["id"], pq_local_p, copy_to_base=False, is_gsheet=False)
                    os.replace(tmp_meta_dl, pq_meta_p)
                    st.session_state["_ss_sync_ts"] = now_ts
                    _clear_sellersprite_caches_only()
                    return True
                try:
                    os.remove(tmp_meta_dl)
                except Exception:
                    pass
            except Exception:
                pass

        # 通常パス：新規／更新されたExcelのみ差分DL
        downloaded = False
        current_names = set()
        for sfid, sfname, smtime, sis_gsheet in excel_items:
            current_names.add(sfname)
            starget_p = os.path.join(ss_res_dir, sfname)
            if force or not os.path.exists(starget_p) or local_meta.get(sfid) != smtime:
                _download_gdrive_file_atomic(service, sfid, starget_p, copy_to_base=False, is_gsheet=sis_gsheet)
                local_meta[sfid] = smtime
                downloaded = True

        for old_sf in glob.glob(os.path.join(ss_res_dir, "*.xls*")):
            if os.path.isfile(old_sf) and os.path.basename(old_sf) not in current_names:
                try:
                    os.remove(old_sf)
                    downloaded = True
                except Exception:
                    pass
        if downloaded or (not os.path.exists(meta_path)):
            _atomic_write_json(meta_path, local_meta, keep_backups=0)
        st.session_state["_ss_sync_ts"] = now_ts
        if downloaded:
            _clear_sellersprite_caches_only()
        return downloaded
    except Exception:
        st.session_state["_ss_sync_ts"] = now_ts - 480
        return False


def build_amazon_research_notebook_markdown(
    w_df,
    cond_info,
    max_table_rows=100,
    max_detail_rows=50,
    df_to_md_table_fn=None,
):
    """Amazon売れ筋リサーチ（セラースプライト）の絞り込み結果を Gemini Notebook / AI企画立案用 Markdown へ出力"""
    md_tbl = df_to_md_table_fn or _default_df_to_md_table
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    tot_hit = len(w_df) if w_df is not None else 0
    tot_mo_qty = int(w_df["月間販売数"].sum()) if tot_hit > 0 else 0
    tot_mo_sales = int(w_df["月間販売額"].sum()) if tot_hit > 0 else 0
    avg_p = int(w_df["価格"].mean()) if tot_hit > 0 else 0
    med_p = int(w_df["価格"].median()) if tot_hit > 0 else 0
    avg_rt = float(w_df.loc[w_df["評価値"] > 0, "評価値"].mean()) if (tot_hit > 0 and (w_df["評価値"] > 0).any()) else 0.0
    low_rt_cnt = int(((w_df["評価値"] > 0) & (w_df["評価値"] <= 3.9)).sum()) if tot_hit > 0 else 0

    md_parts = [
        "# Amazon売れ筋リサーチ 市場・競合分析レポート",
        "",
        "## 1. 抽出条件（セラースプライト）",
        f"- **対象データ**: {cond_info.get('file', 'すべて')}",
        f"- **発掘プリセット**: {cond_info.get('preset', '-')}",
        f"- **カテゴリー**: {cond_info.get('pcat', 'すべて')} ＞ {cond_info.get('subcat', 'すべて')}",
        f"- **キーワード**: {cond_info.get('kw', '') or '（指定なし）'}",
        f"- **ブランド / 所在地**: {cond_info.get('brand', 'すべて')} ／ {cond_info.get('loc', 'すべて')}",
        f"- **並び順**: {cond_info.get('sort', '-')} ／ **出力日時**: {now_s} JST",
        "",
        "## 2. 市場規模・価格帯サマリー（該当全件）",
        "| 指標 | 集計値 |",
        "| --- | --- |",
        f"| 該当商品数 | {tot_hit:,} 件 |",
        f"| 月間販売数 合計 | {tot_mo_qty:,} 個 |",
        f"| 月間販売額 合計 | ¥{tot_mo_sales:,} |",
        f"| 平均価格 / 中央値価格 | ¥{avg_p:,} / ¥{med_p:,} |",
        f"| 平均評価値 / 評価3.9以下（改良余地あり） | ★{avg_rt:.2f} / {low_rt_cnt:,} 件 |",
        "",
    ]

    if tot_hit == 0:
        md_parts.append("※該当商品はありませんでした。")
        return "\n".join(md_parts)

    # 3. 子カテゴリー別集計
    if "子カテゴリー" in w_df.columns:
        sub_agg = w_df.groupby("子カテゴリー", as_index=False).agg(
            商品数=("ASIN", "count"),
            月間販売数計=("月間販売数", "sum"),
            月間販売額計=("月間販売額", "sum"),
            平均価格=("価格", "mean"),
            平均評価=("評価値", "mean"),
        ).sort_values("月間販売額計", ascending=False).reset_index(drop=True)
        sub_agg["平均価格"] = sub_agg["平均価格"].round().astype(int)
        sub_agg["平均評価"] = sub_agg["平均評価"].map(lambda x: f"{x:.2f}" if pd.notna(x) and x > 0 else "-")
        md_parts += [
            "## 3. 子カテゴリー別 売れ筋集計（上位20カテゴリー）",
            md_tbl(sub_agg, max_rows=20),
            "",
        ]

    # 4. 上位商品 比較テーブル
    top_tbl = w_df.head(max_table_rows).copy().reset_index(drop=True)
    top_tbl.insert(0, "順位", range(1, len(top_tbl) + 1))
    top_tbl["評価"] = top_tbl["評価値"].map(lambda x: f"★{x:.1f}" if pd.notna(x) and x > 0 else "-")
    top_tbl["前月比"] = top_tbl["前月比成長率"].map(lambda x: f"{x:+.0f}%" if pd.notna(x) else "-")
    top_tbl["商品名(抜粋)"] = top_tbl["タイトル"].astype(str).str.slice(0, 42)
    t_cols = ["順位", "ASIN", "ブランド", "商品名(抜粋)", "価格", "月間販売数", "月間販売額", "評価", "評価数", "月間レビュー増", "前月比", "出品日付", "セラー所在地"]
    md_parts += [
        f"## 4. 売れ筋商品 比較一覧（上位 {len(top_tbl):,} 件）",
        md_tbl(top_tbl[[c for c in t_cols if c in top_tbl.columns]], max_rows=max_table_rows),
        "",
        f"## 5. 上位 {min(tot_hit, max_detail_rows):,} 商品の特徴・強み・製品概要（企画・差別化分析用）",
    ]

    for idx_r, (_, r) in enumerate(w_df.head(max_detail_rows).iterrows(), 1):
        asin_v = str(r.get("ASIN", "") or "")
        ttl_v = str(r.get("タイトル", "") or "").replace("\n", " ")
        br_v = str(r.get("ブランド", "") or "-")
        p_v = int(clean_num(r.get("価格", 0)))
        q_v = int(clean_num(r.get("月間販売数", 0)))
        s_v = int(clean_num(r.get("月間販売額", 0)))
        rt_v = float(r.get("評価値", 0) or 0)
        rc_v = int(clean_num(r.get("評価数", 0)))
        loc_v = str(r.get("セラー所在地", "") or "-")
        sz_v = str(r.get("商品サイズ区分", "") or "-")
        dt_v = str(r.get("出品日付", "") or "-")
        url_v = str(r.get("URL", "") or f"https://www.amazon.co.jp/dp/{asin_v}")
        str_v = str(r.get("強み", "") or "").replace("\n", " ").strip()
        ov_v = str(r.get("製品概要", "") or "").replace("\n", " ").strip()

        md_parts.append(f"### {idx_r}. [{asin_v}] {ttl_v}")
        md_parts.append(f"- **ブランド**: {br_v} ／ **価格**: ¥{p_v:,} ／ **月間販売**: {q_v:,}個（¥{s_v:,}） ／ **評価**: ★{rt_v:.1f}（{rc_v:,}件）")
        md_parts.append(f"- **出品日**: {dt_v} ／ **セラー**: {loc_v} ／ **サイズ区分**: {sz_v} ／ **URL**: {url_v}")
        if str_v:
            md_parts.append(f"- **特徴・強み**: {str_v[:350]}")
        if ov_v:
            md_parts.append(f"- **製品概要**: {ov_v[:350]}")
        md_parts.append("")

    md_parts += [
        "## 6. Gemini Notebook 企画立案プロンプト例",
        "- 「評価3.9以下で月間販売数が多い商品の共通点と、自社（旭電機化成・スマイルキッズ）で改良して勝てる新商品コンセプトを3案作って」",
        "- 「過去の『商品提案・全履歴台帳』と照合して、すでに社内で過去に似た案が出ていないか確認して」",
        "- 「売れ筋価格帯とサイズ区分から、FBA手数料を抑えて粗利35%以上を狙える仕様と販売価格を提案して」",
    ]
    return "\n".join(md_parts)


def render_amazon_research_view(ctx):
    """🔍 Amazon売れ筋リサーチ 画面を描画する"""
    amz_research_dir = ctx["AMZ_RESEARCH_DIR"]
    base_share = ctx["BASE_SHARE"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    render_universal_table = ctx["render_universal_table"]
    load_saved_proposals = ctx["load_saved_proposals"]
    merge_and_save_proposals = ctx["merge_and_save_proposals"]
    active_bookmark_staff = ctx.get("active_bookmark_staff") or ""
    df_to_md_table = ctx.get("_df_to_md_table") or _default_df_to_md_table

    os.makedirs(amz_research_dir, exist_ok=True)
    st.markdown("#### 🔍 Amazon売れ筋リサーチ・商品発掘（セラースプライト連動）")
    _sync_sellersprite_from_gdrive(ctx, force=False)

    up_col1, up_col2, up_col3 = st.columns([2.1, 2.3, 1.1])
    with up_col1:
        with st.expander("📥 セラースプライトExcelを手動追加（任意）", expanded=False):
            up_ss_files = st.file_uploader(
                "Competitor / 商品リサーチ Excelを選択（複数可）",
                type=["xlsx", "xls"],
                accept_multiple_files=True,
                key="ss_competitor_uploader"
            )
            if up_ss_files:
                for uf in up_ss_files:
                    save_p = os.path.join(amz_research_dir, uf.name)
                    with open(save_p, "wb") as f_out:
                        f_out.write(uf.getbuffer())
                    upload_file_to_gdrive(save_p, uf.name, subfolder_parts=["セラースプライト"])
                _clear_sellersprite_caches_only()
                st.success(f"✅ {len(up_ss_files)} 件のリサーチExcelを保存・同期しました！")
                time.sleep(0.3)
                st.rerun()
    with up_col3:
        if st.button("🔄 最新Excelを取得", use_container_width=True, key="ss_manual_sync_btn", help="Googleドライブ『セラースプライト』から最新ファイルを再取得します"):
            with st.spinner("最新のリサーチデータを取得中..."):
                _sync_sellersprite_from_gdrive(ctx, force=True)
                _clear_sellersprite_caches_only()
            st.rerun()

    # ★修正：Excelファイル(.xlsx/.xls)のみ署名対象にする（_ss_sync_meta.jsonの更新でキャッシュが毎回壊れるバグを完全解消！）
    sig_list = []
    for chk_d in [amz_research_dir, os.path.join(base_share, "セラースプライト")]:
        if chk_d and os.path.exists(chk_d):
            for fn in sorted(os.listdir(chk_d)):
                if fn.startswith("~$") or not fn.lower().endswith((".xlsx", ".xls")):
                    continue
                fp = os.path.join(chk_d, fn)
                if os.path.isfile(fp):
                    sig_list.append(f"{fn}_{int(os.path.getmtime(fp))}_{os.path.getsize(fp)}")
    _ss_sig_str = "|".join(sig_list)
    _ss_drv_sig = str(st.session_state.get("_ss_drive_excel_sig", "") or "")
    res_df, loaded_file_names = load_sellersprite_competitor_files(_ss_sig_str, _ss_drv_sig, _ctx=ctx)

    with up_col2:
        if loaded_file_names:
            st.info(
                f"⚡ 読込済み: **{len(res_df):,} 行**（{len(loaded_file_names)}件） ｜ "
                f"`{', '.join(loaded_file_names[:4])}{' ...' if len(loaded_file_names) > 4 else ''}`"
            )
        else:
            st.warning("まだセラースプライトのExcelが登録されていません。左の枠から追加するか、右上の「🔄 最新Excelを取得」を押してください。")
            st.stop()

    _frag_dec = getattr(st, "fragment", lambda fn: fn)

    @_frag_dec
    def _render_amz_research_interactive():
        p_col1, p_col2 = st.columns([3.8, 1.4])
        with p_col1:
            preset_choice = st.radio(
                "🎯 発掘プリセット（ワンクリック絞り込み）",
                [
                    "📋 すべて表示（標準）",
                    "🔥 売れ筋定番（月間1,000個以上）",
                    "🌱 発売1年以内の新星ヒット（直近1年出品 × 月間300個以上）",
                    "🛠️ 改良して勝てる隙間商品（月間300個以上 × 評価3.9以下）",
                    "📦 小型・軽量商材（送料コスト安・低単価向け）"
                ],
                horizontal=True,
                key="amz_res_preset_radio"
            )
        with p_col2:
            st.write("")
            dedup_variations = st.checkbox(
                "🔁 重複データ（親ASIN・同一画像）を非表示",
                value=True,
                key="amz_res_dedup_var"
            )

        # --- 階層連動フィルターバー（対象データ → 親カテゴリー → 子カテゴリー） ---
        top_f1, top_f2, top_f3 = st.columns([1.4, 1.3, 1.5])
        with top_f1:
            uniq_groups = [g for g in res_df["表示グループ"].dropna().unique().tolist() if str(g).strip()]
            ym_groups = []
            other_groups = []
            for g in uniq_groups:
                m_g = re.match(r'^商品リサーチ-(\d{4})年(\d{1,2})月$', str(g))
                if m_g:
                    ym_groups.append((int(m_g.group(1)), int(m_g.group(2)), g))
                else:
                    other_groups.append(g)
            ym_groups.sort(key=lambda x: (x[0], x[1]), reverse=True)
            sorted_groups = [x[2] for x in ym_groups] + sorted(other_groups)

            file_opts = ["（すべてのデータ合算）"] + sorted_groups
            if st.session_state.get("amz_res_file") not in file_opts:
                st.session_state["amz_res_file"] = "（すべてのデータ合算）"
            sel_file = st.selectbox("📁 ① 対象データ（年月 / ショップ）", file_opts, key="amz_res_file")

        base_df, pcat_map = _get_amz_research_base_cached(len(res_df), _ss_sig_str or _ss_drv_sig, sel_file, dedup_variations, _res_df=res_df)

        with top_f2:
            pcat_opts = list(pcat_map.keys())
            if st.session_state.get("amz_res_pcat") not in pcat_opts:
                st.session_state["amz_res_pcat"] = "（すべて）"
            sel_pcat_lbl = st.selectbox("🗂️ ② 親カテゴリー（件数順）", pcat_opts, key="amz_res_pcat")

        sel_pcat_val = pcat_map.get(sel_pcat_lbl)
        pcat_df = base_df[base_df["親カテゴリー"] == sel_pcat_val] if sel_pcat_val else base_df

        with top_f3:
            subcat_counts = pcat_df["子カテゴリー"].value_counts()
            subcat_map = {"（すべて）": None}
            for k, v in subcat_counts.items():
                if k:
                    subcat_map[f"{k} ({v}件)"] = k
            subcat_opts = list(subcat_map.keys())
            if st.session_state.get("amz_res_subcat") not in subcat_opts:
                st.session_state["amz_res_subcat"] = "（すべて）"
            sel_subcat_lbl = st.selectbox("📂 ③ 子カテゴリー（親に連動）", subcat_opts, key="amz_res_subcat")

        sel_subcat_val = subcat_map.get(sel_subcat_lbl)
        cat_df = pcat_df[pcat_df["子カテゴリー"] == sel_subcat_val] if sel_subcat_val else pcat_df

        # --- 詳細フィルターバー ---
        rf1, rf2, rf3 = st.columns([2.2, 1.4, 1.2])
        with rf1:
            kw_search = st.text_input(
                "🔍 キーワード検索（商品名・強み・製品概要を横断検索｜スペース区切りでAND検索）",
                placeholder="例: 簡易トイレ / 防犯 / 耐震 / 排水口 / 日本製...",
                key="amz_res_kw"
            )
        with rf2:
            brand_opts = ["（すべて）"] + sorted([b for b in cat_df["ブランド"].unique() if b])
            if st.session_state.get("amz_res_brand") not in brand_opts:
                st.session_state["amz_res_brand"] = "（すべて）"
            sel_brand = st.selectbox("🏷️ ブランド / ショップ", brand_opts, key="amz_res_brand")
        with rf3:
            sort_by_col = st.selectbox(
                "🔃 並び順",
                ["月間販売数（多い順）", "月間販売額（高い順）", "出品日付（新しい順）", "月間レビュー増（多い順）", "前月比成長率（高い順）", "価格（安い順）", "価格（高い順）"],
                key="amz_res_sort"
            )

        rf5, rf6, rf7, rf8, rf9 = st.columns([1.0, 1.0, 1.0, 1.0, 1.0])
        with rf5:
            min_sales_qty = st.number_input("月間販売数（下限）", min_value=0, value=0, step=100, key="amz_res_min_qty")
        with rf6:
            min_price = st.number_input("価格 下限（円）", min_value=0, value=0, step=100, key="amz_res_min_p")
        with rf7:
            max_price = st.number_input("価格 上限（0=無制限）", min_value=0, value=0, step=500, key="amz_res_max_p")
        with rf8:
            max_rating = st.number_input("評価値 上限（0=無制限）", min_value=0.0, max_value=5.0, value=0.0, step=0.1, key="amz_res_max_rt")
        with rf9:
            sel_loc = st.selectbox("🌏 セラー所在地", ["（すべて）", "🇯🇵 日本(JP)のみ", "🇨🇳 中国(CN系)のみ"], key="amz_res_loc")

        # フィルタリング適用
        w_df = cat_df
        if preset_choice.startswith("🔥"):
            w_df = w_df[w_df["月間販売数"] >= 1000]
        elif preset_choice.startswith("🌱"):
            one_yr_ago = pd.Timestamp.now() - pd.Timedelta(days=365)
            w_df = w_df[(w_df["出品日付_dt"] >= one_yr_ago) & (w_df["月間販売数"] >= 300)]
        elif preset_choice.startswith("🛠️"):
            w_df = w_df[(w_df["月間販売数"] >= 300) & (w_df["評価値"] > 0) & (w_df["評価値"] <= 3.9)]
        elif preset_choice.startswith("📦"):
            w_df = w_df[w_df["商品サイズ区分"].str.contains("小型", na=False)]

        if sel_brand != "（すべて）":
            w_df = w_df[w_df["ブランド"] == sel_brand]
        if sel_loc == "🇯🇵 日本(JP)のみ":
            w_df = w_df[w_df["セラー所在地"] == "JP"]
        elif sel_loc == "🇨🇳 中国(CN系)のみ":
            w_df = w_df[w_df["セラー所在地"].str.startswith("CN", na=False)]

        if min_sales_qty > 0:
            w_df = w_df[w_df["月間販売数"] >= int(min_sales_qty)]
        if min_price > 0:
            w_df = w_df[w_df["価格"] >= int(min_price)]
        if max_price > 0:
            w_df = w_df[w_df["価格"] <= int(max_price)]
        if max_rating > 0:
            w_df = w_df[(w_df["評価値"] > 0) & (w_df["評価値"] <= float(max_rating))]

        if kw_search.strip():
            kws = [k.strip().lower() for k in re.split(r'[\s ,、]+', kw_search.strip()) if k.strip()]
            blob = w_df["_search_blob"] if "_search_blob" in w_df.columns else (w_df["タイトル"].fillna("") + " " + w_df["強み"].fillna("")).str.lower()
            mask_kw = pd.Series(True, index=w_df.index)
            for k in kws:
                mask_kw &= blob.str.contains(k, regex=False, na=False)
            w_df = w_df[mask_kw]

        sort_map = {
            "月間販売数（多い順）": (["月間販売数", "月間販売額"], [False, False]),
            "月間販売額（高い順）": (["月間販売額", "月間販売数"], [False, False]),
            "出品日付（新しい順）": (["出品日付_dt", "月間販売数"], [False, False]),
            "月間レビュー増（多い順）": (["月間レビュー増", "月間販売数"], [False, False]),
            "前月比成長率（高い順）": (["前月比成長率", "月間販売数"], [False, False]),
            "価格（安い順）": (["価格", "月間販売数"], [True, False]),
            "価格（高い順）": (["価格", "月間販売数"], [False, False]),
        }
        s_cols, s_asc = sort_map.get(sort_by_col, (["月間販売数"], [False]))
        w_df = w_df.sort_values(by=s_cols, ascending=s_asc, na_position="last").reset_index(drop=True)

        tot_hit = len(w_df)
        tot_mo_qty = int(w_df["月間販売数"].sum()) if tot_hit > 0 else 0
        tot_mo_sales = int(w_df["月間販売額"].sum()) if tot_hit > 0 else 0
        avg_price = int(w_df["価格"].mean()) if tot_hit > 0 else 0

        filter_sig = f"{sel_file}|{sel_pcat_val}|{sel_subcat_val}|{sel_brand}|{sel_loc}|{preset_choice}|{dedup_variations}|{kw_search}|{min_sales_qty}|{min_price}|{max_price}|{max_rating}|{sort_by_col}"

        sc1, sc2, sc3 = st.columns([3.2, 1.05, 1.25])
        with sc1:
            st.markdown(f"""
            <div class="total-card" style="margin-bottom:0;">
                <b>該当商品数:</b> <span style="color:#1a73e8; font-size:16px; font-weight:bold;">{tot_hit:,} 件</span> &nbsp;|&nbsp;
                <b>月間販売数 合計:</b> <span style="font-weight:bold;">{tot_mo_qty:,} 個</span> &nbsp;|&nbsp;
                <b>月間販売額 合計:</b> <span style="color:#d93025; font-size:16px; font-weight:bold;">¥{tot_mo_sales:,}</span> &nbsp;|&nbsp;
                <b>平均販売価格:</b> ¥{avg_price:,}
            </div>
            """, unsafe_allow_html=True)
        with sc2:
            if tot_hit > 0:
                if st.session_state.get("_amz_xls_sig") == filter_sig and st.session_state.get("_amz_xls_bytes"):
                    st.download_button(
                        "💾 Excel保存",
                        data=st.session_state["_amz_xls_bytes"],
                        file_name=f"Amazon売れ筋リサーチ_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary",
                        use_container_width=True
                    )
                else:
                    if st.button("📥 Excel出力", use_container_width=True, key="amz_prep_excel_btn"):
                        exp_df = w_df.drop(columns=["出品日付_dt", "_search_blob"], errors="ignore")
                        st.session_state["_amz_xls_bytes"] = generate_excel_bytes(exp_df, "Amazon売れ筋リサーチ")
                        st.session_state["_amz_xls_sig"] = filter_sig
                        st.rerun()
        with sc3:
            if tot_hit > 0:
                _res_tag = re.sub(r'[\/:*?"<>|\s]+', '_', (kw_search.strip() or sel_subcat_val or sel_pcat_val or "市場分析"))[:24]
                if st.session_state.get("_amz_nb_md_sig") == filter_sig and st.session_state.get("_amz_nb_md_text"):
                    st.download_button(
                        "💾 AI企画用(.md)保存",
                        data=st.session_state["_amz_nb_md_text"].encode("utf-8"),
                        file_name=f"Amazonリサーチ_{_res_tag}_{_now_jst_safe().strftime('%Y%m%d')}.md",
                        mime="text/markdown",
                        type="primary",
                        use_container_width=True,
                        key="amz_dl_nb_md_go",
                    )
                else:
                    if st.button(
                        "📘 AI・Notebook用(.md)",
                        use_container_width=True,
                        key="amz_prep_nb_md_btn",
                        help="絞り込んだ売れ筋上位商品の価格・販売数・評価・強み・概要をMarkdown出力します。Gemini Notebookに入れて商品企画・競合弱点分析に使えます。",
                    ):
                        _cond_r = {
                            "file": sel_file,
                            "preset": preset_choice,
                            "pcat": sel_pcat_val or "すべて",
                            "subcat": sel_subcat_val or "すべて",
                            "kw": kw_search.strip(),
                            "brand": sel_brand,
                            "loc": sel_loc,
                            "sort": sort_by_col,
                        }
                        st.session_state["_amz_nb_md_text"] = build_amazon_research_notebook_markdown(
                            w_df, _cond_r, df_to_md_table_fn=df_to_md_table
                        )
                        st.session_state["_amz_nb_md_sig"] = filter_sig
                        st.rerun()

        if st.session_state.get("_amz_nb_md_sig") == filter_sig and st.session_state.get("_amz_nb_md_text"):
            with st.expander("📋 Amazon売れ筋リサーチ AI企画用(.md) プレビュー（コピー可）", expanded=False):
                st.code(st.session_state["_amz_nb_md_text"][:18000], language="markdown")

        st.write("")
        if tot_hit == 0:
            st.info("条件に一致する商品がありません。フィルター条件を緩めてみてください。")
            return

        # st.tabsの代わりに表示切替ラジオを使用（選択中のビューだけ描画して高速化）
        view_sub_mode = st.radio(
            "表示形式",
            [
                "🖼️ 画像付きカード一覧",
                f"📊 データ一覧テーブル（全 {tot_hit:,} 件）",
                "📂 子カテゴリー別 売れ筋集計"
            ],
            horizontal=True,
            label_visibility="collapsed",
            key="amz_res_view_sub_mode"
        )

        if view_sub_mode.startswith("🖼️"):
            c_pg1, c_pg2 = st.columns([1.3, 3.7])
            with c_pg1:
                card_limit = st.selectbox("1ページの表示件数", [20, 40, 60, 100], index=0, key="amz_card_limit")
            with c_pg2:
                st.caption("💡 気になった商品の **「💡 企画提案へ送る」** を押すと、「💡 商品提案・進捗管理」にライバルの強み・参考価格・Amazon URL付きで起案データが作成されます。")

            page_sig = f"{filter_sig}|{card_limit}"
            if st.session_state.get("_amz_card_page_sig") != page_sig:
                st.session_state["_amz_card_page_sig"] = page_sig
                st.session_state["amz_card_page"] = 1

            total_pages = max(1, (tot_hit + int(card_limit) - 1) // int(card_limit))
            cur_page = max(1, min(int(st.session_state.get("amz_card_page", 1)), total_pages))
            st.session_state["amz_card_page"] = cur_page

            start_idx = (cur_page - 1) * int(card_limit)
            end_idx = min(start_idx + int(card_limit), tot_hit)

            if st.session_state.pop("_amz_scroll_top", False):
                components.html(
                    f"""
                    <script>
                    (function() {{
                        // {cur_page}_{time.time()}
                        function scrollToTop() {{
                            try {{
                                var pWin = window.parent;
                                var pDoc = pWin.document;
                                pWin.scrollTo(0, 0);
                                if (pDoc.documentElement) pDoc.documentElement.scrollTop = 0;
                                if (pDoc.body) pDoc.body.scrollTop = 0;
                                pDoc.querySelectorAll('section.stMain, section.main, [data-testid="stAppViewContainer"], [data-testid="stMain"]').forEach(function(el) {{
                                    el.scrollTop = 0;
                                }});
                            }} catch (e) {{}}
                        }}
                        scrollToTop();
                        setTimeout(scrollToTop, 80);
                        setTimeout(scrollToTop, 250);
                    }})();
                    </script>
                    """,
                    height=0,
                )

            def _go_amz_page(target_p):
                st.session_state["amz_card_page"] = target_p
                st.session_state["_amz_scroll_top"] = True

            def _render_amz_pager(pos_tag):
                pg_c1, pg_c2, pg_c3 = st.columns([1.2, 2.6, 1.2])
                with pg_c1:
                    st.button(
                        "⬅️ 前のページ",
                        disabled=(cur_page <= 1),
                        use_container_width=True,
                        on_click=_go_amz_page,
                        args=(cur_page - 1,),
                        key=f"amz_prev_{pos_tag}_{cur_page}"
                    )
                with pg_c2:
                    st.markdown(
                        f"<div style='text-align:center; padding-top:6px; font-weight:bold; color:#334155;'>"
                        f"ページ {cur_page} / {total_pages} （{start_idx + 1:,}〜{end_idx:,} 件目 / 全 {tot_hit:,} 件）"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                with pg_c3:
                    st.button(
                        "次のページ ➡️",
                        disabled=(cur_page >= total_pages),
                        use_container_width=True,
                        on_click=_go_amz_page,
                        args=(cur_page + 1,),
                        key=f"amz_next_{pos_tag}_{cur_page}"
                    )

            _render_amz_pager("top")

            disp_cards = w_df.iloc[start_idx:end_idx]
            for offset_i, (_, row) in enumerate(disp_cards.iterrows()):
                rank_no = start_idx + offset_i + 1
                asin = row["ASIN"]
                # サムネイル画像を軽量版(200px)に自動変換して描画を高速化
                img_url = str(row["メイン画像"]).replace("_AC_US600_", "_AC_US200_")
                amz_url = row["URL"] or f"https://www.amazon.co.jp/dp/{asin}"
                title_txt = row["タイトル"]
                strength_txt = row["強み"]
                sub_cat = row["子カテゴリー"] or row["親カテゴリー"]
                rating_val = row["評価値"]
                rev_cnt = row["評価数"]
                loc_val = row.get("セラー所在地", "") or "-"
                rt_color = "#dc2626" if (0 < rating_val <= 3.9) else "#16a34a"

                with st.container(border=True):
                    cc_img, cc_body, cc_act = st.columns([0.75, 3.85, 1.2])
                    with cc_img:
                        if img_url.startswith("http"):
                            st.markdown(
                                f"<a href='{amz_url}' target='_blank'>"
                                f"<img src='{img_url}' loading='lazy' style='width:100%; max-height:130px; object-fit:contain; border-radius:4px;' />"
                                f"</a>",
                                unsafe_allow_html=True
                            )
                        else:
                            st.caption("画像なし")
                    with cc_body:
                        st.markdown(
                            f"**#{rank_no} 【{row['ブランド']}】 [{title_txt}]({amz_url})**\n\n"
                            f"📦 月間販売数: **<span style='color:#d93025; font-size:15px;'>{row['月間販売数']:,} 個</span>** ｜ "
                            f"💰 月商: **¥{row['月間販売額']:,}** ｜ "
                            f"🏷️ 価格: **¥{row['価格']:,}** ｜ "
                            f"⭐ 評価: **<span style='color:{rt_color};'>{rating_val}</span>** ({rev_cnt:,}件 / 月+{row['月間レビュー増']}) ｜ "
                            f"📅 出品日: `{row['出品日付']}` ｜ 🌏 `{loc_val}`",
                            unsafe_allow_html=True
                        )
                        st.caption(f"📂 {sub_cat} ｜ ASIN: `{asin}` ｜ バリエーション: {row['バリエーション数']}種 ｜ サイズ: {row['商品サイズ区分']}（{row['梱包サイズ']} / {row['重量']}） ｜ FBA手数料: ¥{row['FBA手数料']:,} ｜ A+: {row['Aプラス'] or '-'} / 動画: {row['動画'] or '-'}")
                        if strength_txt:
                            st.markdown(f"<div style='background:#f8fafc; border-left:3px solid #2563eb; padding:5px 9px; font-size:12.5px; color:#1e293b;'><b>💡 特徴・強み：</b>{strength_txt}</div>", unsafe_allow_html=True)
                    with cc_act:
                        st.link_button("🔗 Amazonで見る", amz_url, use_container_width=True)
                        if st.button("💡 企画提案へ送る", key=f"send_to_prop_{asin}_{rank_no}", use_container_width=True):
                            p_list = load_saved_proposals()
                            ex_nums = [int(re.sub(r'\D', '', str(p.get("prop_id", "0"))) or 0) for p in p_list if str(p.get("prop_id", "")).startswith("P")]
                            new_pid = f"P{(max(ex_nums) + 1 if ex_nums else 1):03d}"
                            memo_auto = (
                                f"【Amazonリサーチ参考】{row['ブランド']} / 価格:¥{row['価格']:,} / 月販:{row['月間販売数']:,}個 / "
                                f"URL: {amz_url} / 特徴: {strength_txt[:120]}"
                            )
                            amz_prop_item = {
                                "prop_id": new_pid,
                                "prod_name": f"【参考】{title_txt[:45]}",
                                "staff": active_bookmark_staff or "水原",
                                "status": "起案中",
                                "target_date": _now_jst_safe().strftime("%Y-%m"),
                                "memo": memo_auto,
                                "comments": [],
                                "likes": [],
                                "img_file": "",
                                "excel_file": "",
                                "pdf_file": "",
                                "updated_at": _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                            }
                            merge_and_save_proposals(upsert_items=[amz_prop_item], insert_front=True)
                            st.toast(f"✅ {new_pid} として商品提案リストへ登録しました！")

            st.write("")
            _render_amz_pager("bottom")

        elif view_sub_mode.startswith("📊"):
            tbl_cols = [
                "表示グループ", "ASIN", "ブランド", "セラー所在地", "タイトル", "子カテゴリー", "月間販売数", "月間販売額",
                "価格", "前月比成長率", "評価値", "評価数", "月間レビュー増", "出品日付", "商品サイズ区分", "FBA手数料", "URL"
            ]
            disp_tbl = w_df[[c for c in tbl_cols if c in w_df.columns]].copy()
            st.dataframe(
                disp_tbl,
                column_config={
                    "URL": st.column_config.LinkColumn("Amazonリンク", display_text="開く"),
                    "月間販売数": st.column_config.NumberColumn("月間販売数", format="%d 個"),
                    "月間販売額": st.column_config.NumberColumn("月間販売額", format="¥%d"),
                    "価格": st.column_config.NumberColumn("価格", format="¥%d"),
                    "FBA手数料": st.column_config.NumberColumn("FBA手数料", format="¥%d"),
                    "前月比成長率": st.column_config.NumberColumn("前月比", format="%.1f%%"),
                },
                use_container_width=True,
                height=600,
                hide_index=True
            )

        else:
            cat_agg = w_df.groupby(["親カテゴリー", "子カテゴリー"], as_index=False).agg(
                商品数=("ASIN", "count"),
                月間販売数合計=("月間販売数", "sum"),
                月間販売額合計=("月間販売額", "sum"),
                平均価格=("価格", "mean"),
                平均評価=("評価値", "mean")
            ).sort_values("月間販売額合計", ascending=False).reset_index(drop=True)
            cat_agg["平均価格"] = cat_agg["平均価格"].round().astype(int)
            cat_agg["平均評価"] = cat_agg["平均評価"].round(2)
            cat_agg.insert(0, "順位", range(1, len(cat_agg) + 1))
            render_universal_table(cat_agg, max_h=560)

    _render_amz_research_interactive()
    st.stop()
