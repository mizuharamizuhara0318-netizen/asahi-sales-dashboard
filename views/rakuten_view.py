import glob
import json
import os
import re
import time
import unicodedata
from datetime import datetime, timedelta

import pandas as pd
import streamlit as st

from core.normalizers import (
    _is_rakuten_item_csv_name,
    _now_jst_safe,
)
from exports.excel_export import generate_excel_bytes


def _default_norm_search_text(s):
    if s is None:
        return ""
    return unicodedata.normalize("NFKC", str(s)).lower()


def _default_split_search_keywords(q):
    norm_q = _default_norm_search_text(q).strip()
    return [tok for tok in re.split(r'[\s/／,、]+', norm_q) if tok]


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


def _sync_rakuten_csvs_from_gdrive(ctx, force=False):
    """Googleドライブの『楽天売上』『楽天』『楽天データ』（配下の年別サブフォルダ含む再帰走査）から楽天商品分析CSVを差分同期"""
    local_meeting_mode = bool(ctx.get("LOCAL_MEETING_MODE", False))
    base_share = ctx.get("BASE_SHARE", "")
    rakuten_cache_dir = ctx.get("RAKUTEN_CACHE_DIR", "")
    is_staff_role = bool(ctx.get("IS_STAFF_ROLE", False))

    if local_meeting_mode or (base_share and os.path.exists(base_share)):
        return False
    os.makedirs(rakuten_cache_dir, exist_ok=True)
    if is_staff_role and (not force) and glob.glob(os.path.join(rakuten_cache_dir, "*.csv")):
        return False
    now_ts = time.time()
    last_ts = float(st.session_state.get("_rakuten_sync_ts", 0.0))
    if (not force) and (now_ts - last_ts < 300):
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
        meta_p = os.path.join(rakuten_cache_dir, "_rakuten_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_p):
            try:
                with open(meta_p, "r", encoding="utf-8") as fm:
                    local_meta = json.load(fm)
            except Exception:
                local_meta = {}

        target_fids = []
        for sub_nm in ("楽天売上", "楽天データ", "楽天"):
            target_fids.extend(_find_direct_subfolder_ids_global(service, folder_id, sub_nm))

        downloaded = []
        visited_fids = set()

        def _walk_drive_rk_folder(cur_fid, prefix_tag="", depth=0):
            if cur_fid in visited_fids or depth > 3:
                return
            visited_fids.add(cur_fid)
            for it in _list_drive_children_all_global(service, cur_fid):
                mt_type = it.get("mimeType", "")
                nm = it.get("name", "")
                iid = it["id"]
                if mt_type == "application/vnd.google-apps.shortcut":
                    sc_i = it.get("shortcutDetails") or {}
                    t_id = sc_i.get("targetId")
                    t_mt = sc_i.get("targetMimeType", "")
                    if t_id and t_mt == "application/vnd.google-apps.folder":
                        _walk_drive_rk_folder(t_id, prefix_tag=(nm if re.search(r'20\d{2}', nm) else prefix_tag), depth=depth + 1)
                        continue
                    elif t_id:
                        iid = t_id
                        mt_type = t_mt
                if mt_type == "application/vnd.google-apps.folder":
                    next_pref = nm if re.search(r'20\d{2}', nm) else prefix_tag
                    _walk_drive_rk_folder(iid, prefix_tag=next_pref, depth=depth + 1)
                    continue
                if not nm.lower().endswith(".csv"):
                    continue
                mt = it.get("modifiedTime", "")
                # ファイル名に西暦がない場合、親フォルダの西暦を先頭付与して同名衝突を防止
                if prefix_tag and (not re.search(r'20\d{2}', nm)):
                    save_fn = f"{prefix_tag}_{nm}"
                else:
                    save_fn = nm
                dst_p = os.path.join(rakuten_cache_dir, save_fn)
                if force or (not os.path.exists(dst_p)) or local_meta.get(iid) != mt:
                    _download_gdrive_file_atomic(service, iid, dst_p, copy_to_base=False, is_gsheet=False)
                    local_meta[iid] = mt
                    downloaded.append(save_fn)

        # 1) 専用サブフォルダ配下（2024年・2025年・2026年等の年別フォルダ含む）を再帰同期
        for tfid in target_fids:
            _walk_drive_rk_folder(tfid, prefix_tag="", depth=0)

        # 2) ルート直下に置かれた *item_list*.csv / *楽天*.csv も自動回収
        for it in _list_drive_children_all_global(service, folder_id):
            if it.get("mimeType") == "application/vnd.google-apps.folder":
                continue
            fn = it.get("name", "")
            if not fn.lower().endswith(".csv") or (not _is_rakuten_item_csv_name(fn)):
                continue
            fid = it["id"]
            mt = it.get("modifiedTime", "")
            dst_p = os.path.join(rakuten_cache_dir, fn)
            if force or (not os.path.exists(dst_p)) or local_meta.get(fid) != mt:
                _download_gdrive_file_atomic(service, fid, dst_p, copy_to_base=False, is_gsheet=False)
                local_meta[fid] = mt
                downloaded.append(fn)

        if downloaded or (not os.path.exists(meta_p)):
            _atomic_write_json(meta_p, local_meta, keep_backups=0)
        st.session_state["_rakuten_sync_ts"] = now_ts
        if downloaded:
            _parse_rakuten_item_csv_cached.clear()
            _aggregate_rakuten_period_cached.clear()
        return bool(downloaded)
    except Exception:
        st.session_state["_rakuten_sync_ts"] = now_ts - 240
        return False


def _extract_rakuten_ym_from_meta_or_name(file_path):
    """RMS商品分析CSVの3行目『表示期間,2025年01月から2025年01月』またはファイル名・親フォルダ名から YYYY年MM月 を判定"""
    fp_str = str(file_path or "").replace("\\", "/")
    bn = os.path.basename(fp_str)
    period_raw = ""
    if file_path and os.path.exists(file_path):
        try:
            with open(file_path, "rb") as _rf:
                raw_head = _rf.read(2048)
            for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
                try:
                    txt = raw_head.decode(enc)
                    for ln in txt.splitlines()[:8]:
                        if "表示期間" in ln:
                            parts = ln.split(",", 1)
                            period_raw = parts[1].strip().strip('"') if len(parts) > 1 else ln
                            m_p = re.search(r'(20\d{2})年(1[0-2]|0?[1-9])月', period_raw)
                            if m_p:
                                return f"{int(m_p.group(1)):04d}年{int(m_p.group(2)):02d}月", period_raw
                    break
                except Exception:
                    continue
        except Exception:
            pass
    m_fn = re.search(r'(20\d{2})[-_年/]?(1[0-2]|0?[1-9])(?:月|(?!\d))', bn)
    if m_fn:
        ym_s = f"{int(m_fn.group(1)):04d}年{int(m_fn.group(2)):02d}月"
        return ym_s, period_raw or ym_s
    # 親フォルダに西暦（例: 2024年/5月.csv）がある場合も自動認識
    m_py = re.search(r'(20\d{2})年?', os.path.dirname(fp_str))
    m_pm = re.search(r'(?<!\d)(1[0-2]|0?[1-9])月?', bn)
    if m_py and m_pm:
        ym_s = f"{int(m_py.group(1)):04d}年{int(m_pm.group(1)):02d}月"
        return ym_s, period_raw or ym_s
    mt_dt = (datetime.utcfromtimestamp(os.path.getmtime(file_path)) + timedelta(hours=9)) if (file_path and os.path.exists(file_path)) else _now_jst_safe()
    ym_fb = mt_dt.strftime("%Y年%m月")
    return ym_fb, period_raw or ym_fb


def _discover_rakuten_item_csvs(base_share, rakuten_cache_dir, gdrive_sync_dir, base_dir):
    """ローカル共有フォルダ（配下サブフォルダ再帰）・キャッシュ・BASE_DIRから全過去年〜最新月の楽天商品分析CSVを自動検出"""
    recursive_roots = [
        (os.path.join(base_share, "楽天売上"), 3),
        (os.path.join(base_share, "楽天データ"), 3),
        (os.path.join(base_share, "楽天"), 3),
        (rakuten_cache_dir, 2),
    ]
    flat_roots = [
        (base_share, 2),
        (gdrive_sync_dir, 1),
        (base_dir, 1),
    ]
    cands = []
    seen = set()

    for r_dir, prio in recursive_roots:
        if not r_dir or not os.path.exists(r_dir):
            continue
        try:
            for cur_r, _, files_in_r in os.walk(r_dir):
                for fn in files_in_r:
                    if not fn.lower().endswith(".csv"):
                        continue
                    fp = os.path.join(cur_r, fn)
                    ap = os.path.abspath(fp)
                    if ap in seen or not os.path.isfile(fp):
                        continue
                    seen.add(ap)
                    cands.append((fp, prio, os.path.getmtime(fp)))
        except Exception:
            continue

    for d, prio in flat_roots:
        if not d or not os.path.exists(d):
            continue
        try:
            for fn in os.listdir(d):
                if not fn.lower().endswith(".csv") or (not _is_rakuten_item_csv_name(fn)):
                    continue
                fp = os.path.join(d, fn)
                ap = os.path.abspath(fp)
                if ap in seen or not os.path.isfile(fp):
                    continue
                seen.add(ap)
                cands.append((fp, prio, os.path.getmtime(fp)))
        except Exception:
            continue

    by_ym = {}
    for fp, prio, mt in cands:
        ym, period_raw = _extract_rakuten_ym_from_meta_or_name(fp)
        rank_t = (prio, mt)
        cur = by_ym.get(ym)
        if cur is None or rank_t > (cur["prio"], cur["mtime"]):
            by_ym[ym] = {
                "ym": ym,
                "path": fp,
                "name": os.path.basename(fp),
                "mtime": mt,
                "size": os.path.getsize(fp),
                "prio": prio,
                "period_raw": period_raw,
            }
    return {ym: by_ym[ym] for ym in sorted(by_ym.keys(), reverse=True)}


@st.cache_data(show_spinner=False, max_entries=24, ttl=600)
def _parse_rakuten_item_csv_cached(file_path, file_mtime, file_size, _norm_fn=None):
    """楽天市場RMS『商品分析CSV（*_item_list.csv）』を高速ベクトル解析し、省メモリ形式で返す"""
    if not file_path or not os.path.exists(file_path):
        return pd.DataFrame(), ""

    norm_fn = _norm_fn or _default_norm_search_text
    raw_df = None
    period_label = ""
    for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
        try:
            with open(file_path, "r", encoding=enc, errors="replace") as fp:
                head_lines = [fp.readline() for _ in range(15)]
            hdr_idx = None
            for idx_l, ln in enumerate(head_lines):
                if "表示期間" in ln and not period_label:
                    parts = ln.split(",", 1)
                    if len(parts) > 1:
                        period_label = parts[1].strip().strip('"')
                if ("商品名" in ln) and ("アクセス人数" in ln or "転換率" in ln or "商品管理番号" in ln):
                    hdr_idx = idx_l
                    break
            if hdr_idx is None:
                continue
            raw_df = pd.read_csv(file_path, encoding=enc, skiprows=hdr_idx, low_memory=False)
            if raw_df is not None and not raw_df.empty:
                break
        except Exception:
            continue

    if raw_df is None or raw_df.empty:
        return pd.DataFrame(), period_label

    raw_df.columns = [str(c).strip() for c in raw_df.columns]

    def _pnum_s(col_name, default=0.0):
        if col_name not in raw_df.columns:
            return pd.Series([default] * len(raw_df), index=raw_df.index, dtype="float64")
        return pd.to_numeric(
            raw_df[col_name].astype(str).str.replace(",", "", regex=False).str.replace("%", "", regex=False).str.strip(),
            errors="coerce",
        ).fillna(default)

    def _pstr_s(col_name):
        if col_name not in raw_df.columns:
            return pd.Series([""] * len(raw_df), index=raw_df.index, dtype="object")
        return raw_df[col_name].fillna("").astype(str).str.strip().replace({"nan": "", "None": ""})

    out = pd.DataFrame(index=raw_df.index)
    out["商品管理番号"] = _pstr_s("商品管理番号")
    out["商品番号"] = _pstr_s("商品番号")
    out["商品番号"] = out["商品番号"].where(out["商品番号"].ne(""), out["商品管理番号"])
    out["商品ID"] = _pstr_s("商品ID").str.replace(r'\.0$', '', regex=True)
    out["カタログID"] = _pstr_s("カタログID").str.replace(r'\.0$', '', regex=True)

    raw_title = _pstr_s("商品名")
    out["元商品名"] = raw_title
    clean_ttl = raw_title.str.replace(r'(?i)<br\s*/?>', ' ', regex=True)
    clean_ttl = clean_ttl.str.replace(r'【ポイント\d+倍[^】]*】', '', regex=True)
    clean_ttl = clean_ttl.str.replace(r'\s+', ' ', regex=True).str.strip()
    out["商品名"] = clean_ttl.where(clean_ttl.ne(""), raw_title)

    out["ジャンル"] = _pstr_s("ジャンル")
    out["親ジャンル"] = out["ジャンル"].str.split(">").str[0].str.strip()
    out["小ジャンル"] = out["ジャンル"].str.split(">").str[-1].str.strip()

    out["売上"] = _pnum_s("売上").round().astype("int64")
    out["売上件数"] = _pnum_s("売上件数").round().astype("int32")
    out["売上個数"] = _pnum_s("売上個数").round().astype("int32")
    out["アクセス人数"] = _pnum_s("アクセス人数").round().astype("int32")
    out["ユニークユーザー数"] = _pnum_s("ユニークユーザー数").round().astype("int32")
    out["転換率_num"] = _pnum_s("転換率").round(2).astype("float32")
    out["客単価"] = _pnum_s("客単価").round().astype("int32")
    out["新規購入件数"] = _pnum_s("新規購入件数").round().astype("int32")
    out["リピート購入件数"] = _pnum_s("リピート購入件数").round().astype("int32")
    out["商品リピート件数"] = _pnum_s("商品リピート件数").round().astype("int32")
    out["商品リピート率_num"] = _pnum_s("商品リピート率").round(2).astype("float32")
    out["未購入アクセス人数"] = _pnum_s("未購入アクセス人数").round().astype("int32")
    out["レビュー投稿数"] = _pnum_s("レビュー投稿数").round().astype("int32")
    out["レビュー評価"] = _pnum_s("レビュー総合評価（点）").round(2).astype("float32")
    out["総レビュー数"] = _pnum_s("総レビュー数").round().astype("int32")
    out["滞在時間_秒"] = _pnum_s("滞在時間（秒）").round().astype("int32")
    out["直帰数"] = _pnum_s("直帰数").round().astype("int32")
    out["離脱数"] = _pnum_s("離脱数").round().astype("int32")
    out["離脱率_num"] = _pnum_s("離脱率").round(2).astype("float32")
    out["お気に入り登録"] = _pnum_s("お気に入り登録ユーザ数").round().astype("int32")
    out["お気に入り累計"] = _pnum_s("お気に入り総ユーザ数").round().astype("int32")
    out["在庫数"] = _pnum_s("在庫数").round().astype("int32")
    out["在庫0日日数"] = _pnum_s("在庫0日日数").round().astype("int32")

    acc_safe = out["アクセス人数"].replace(0, 1)
    out["直帰率_num"] = (out["直帰数"] / acc_safe * 100.0).where(out["アクセス人数"] > 0, 0.0).round(1).astype("float32")
    out["お気に入り率_num"] = (out["お気に入り登録"] / acc_safe * 100.0).where(out["アクセス人数"] > 0, 0.0).round(2).astype("float32")

    out["ブランド接頭辞"] = out["商品番号"].str.extract(r'^([a-zA-Z]+)-', expand=False).fillna("その他").str.lower()
    is_own = out["商品番号"].str.lower().str.startswith("sk-") | raw_title.str.contains("スマイルキッズ|旭電機", regex=True, na=False)
    out["自社区分"] = is_own.map(lambda b: "🏢 自社(SK)" if b else "🏷️ 仕入・他社")

    out["_search_blob"] = (
        out["商品番号"] + " " + out["商品管理番号"] + " " + out["元商品名"] + " " + out["ジャンル"] + " " + out["カタログID"]
    ).map(norm_fn)

    out = out[out["商品番号"].ne("") | out["商品名"].ne("")].reset_index(drop=True)
    _ik = out["商品ID"].where(out["商品ID"].ne(""), out["商品管理番号"])
    _ik = _ik.where(_ik.ne(""), out["商品番号"])
    out["_item_key"] = _ik.where(_ik.ne(""), out.index.astype(str))
    return out, period_label


@st.cache_data(show_spinner=False, max_entries=4, ttl=600)
def _aggregate_rakuten_period_cached(file_sigs_tuple, _norm_fn=None):
    """選択された単月または複数月の楽天商品分析CSVを正確に統合・再計算する"""
    if not file_sigs_tuple:
        return pd.DataFrame(), 0
    # 古い月→新しい月の順に並べ、最新月のスナップショット（商品名・在庫数・評価等）を last で採用
    ordered = sorted(file_sigs_tuple, key=lambda x: x[0])
    dfs = []
    for ym_k, fp, mt, sz in ordered:
        d_m, _ = _parse_rakuten_item_csv_cached(fp, mt, sz, _norm_fn=_norm_fn)
        if not d_m.empty:
            d_c = d_m.copy()
            d_c["_stay_weighted"] = d_c["滞在時間_秒"].astype("float64") * d_c["アクセス人数"].clip(lower=1).astype("float64")
            d_c["_stay_w_den"] = d_c["アクセス人数"].clip(lower=1).astype("float64")
            dfs.append(d_c)
    if not dfs:
        return pd.DataFrame(), 0
    if len(dfs) == 1 and dfs[0]["_item_key"].is_unique:
        res_1 = dfs[0].drop(columns=["_stay_weighted", "_stay_w_den"], errors="ignore").reset_index(drop=True)
        return res_1, 1

    comb = pd.concat(dfs, ignore_index=True)
    agg_df = comb.groupby("_item_key", as_index=False, sort=False).agg(
        商品番号=("商品番号", "last"),
        商品管理番号=("商品管理番号", "last"),
        商品ID=("商品ID", "last"),
        カタログID=("カタログID", "last"),
        元商品名=("元商品名", "last"),
        商品名=("商品名", "last"),
        ジャンル=("ジャンル", "last"),
        親ジャンル=("親ジャンル", "last"),
        小ジャンル=("小ジャンル", "last"),
        ブランド接頭辞=("ブランド接頭辞", "last"),
        自社区分=("自社区分", "last"),
        _search_blob=("_search_blob", "last"),
        売上=("売上", "sum"),
        売上件数=("売上件数", "sum"),
        売上個数=("売上個数", "sum"),
        アクセス人数=("アクセス人数", "sum"),
        ユニークユーザー数=("ユニークユーザー数", "sum"),
        新規購入件数=("新規購入件数", "sum"),
        リピート購入件数=("リピート購入件数", "sum"),
        商品リピート件数=("商品リピート件数", "sum"),
        未購入アクセス人数=("未購入アクセス人数", "sum"),
        レビュー投稿数=("レビュー投稿数", "sum"),
        レビュー評価=("レビュー評価", "last"),
        総レビュー数=("総レビュー数", "max"),
        _stay_weighted=("_stay_weighted", "sum"),
        _stay_w_den=("_stay_w_den", "sum"),
        直帰数=("直帰数", "sum"),
        離脱数=("離脱数", "sum"),
        お気に入り登録=("お気に入り登録", "sum"),
        お気に入り累計=("お気に入り累計", "last"),
        在庫数=("在庫数", "last"),
        在庫0日日数=("在庫0日日数", "sum"),
    )
    acc_safe = agg_df["アクセス人数"].replace(0, 1)
    ord_safe = agg_df["売上件数"].replace(0, 1)
    agg_df["転換率_num"] = (agg_df["売上件数"] / acc_safe * 100.0).where(agg_df["アクセス人数"] > 0, 0.0).round(2)
    agg_df["客単価"] = (agg_df["売上"] / ord_safe).where(agg_df["売上件数"] > 0, 0).round().astype("int32")
    agg_df["商品リピート率_num"] = (agg_df["商品リピート件数"] / ord_safe * 100.0).where(agg_df["売上件数"] > 0, 0.0).round(2)
    agg_df["滞在時間_秒"] = (agg_df["_stay_weighted"] / agg_df["_stay_w_den"].replace(0, 1)).round().astype("int32")
    agg_df["直帰率_num"] = (agg_df["直帰数"] / acc_safe * 100.0).where(agg_df["アクセス人数"] > 0, 0.0).round(1)
    agg_df["離脱率_num"] = ((agg_df["直帰数"] + agg_df["離脱数"]) / acc_safe * 100.0).where(agg_df["アクセス人数"] > 0, 0.0).clip(upper=100.0).round(1)
    agg_df["お気に入り率_num"] = (agg_df["お気に入り登録"] / acc_safe * 100.0).where(agg_df["アクセス人数"] > 0, 0.0).round(2)
    agg_df = agg_df.drop(columns=["_stay_weighted", "_stay_w_den"], errors="ignore")
    return agg_df, len(dfs)


def _shift_ym_ja(ym_str, months_delta):
    m = re.search(r'(20\d{2})\D*(1[0-2]|0?[1-9])', str(ym_str or ""))
    if not m:
        return ym_str
    total_m = int(m.group(1)) * 12 + (int(m.group(2)) - 1) + int(months_delta)
    return f"{total_m // 12:04d}年{(total_m % 12) + 1:02d}月"


def _diagnose_rakuten_items(
    rk_df,
    min_access_th=30,
    low_cvr_th=2.0,
    high_cvr_th=5.0,
    stockout_days_th=3,
    n_months=1,
    store_avg_unit_price=None,
):
    """全商品に『売れない原因タイプ』『具体的な原因メモ』『推奨改善アクション』『推定機会損失額』を自動判定"""
    if rk_df is None or rk_df.empty:
        return pd.DataFrame()

    w = rk_df.copy()
    sold_pos = w[w["客単価"] > 0]
    if store_avg_unit_price is None:
        store_avg_unit_price = int(sold_pos["客単価"].median()) if not sold_pos.empty else 1500
    est_price_s = w["客単価"].where(w["客単価"] > 0, store_avg_unit_price)
    total_days_span = max(30, int(n_months) * 30)

    diag_cat, diag_reason, diag_action, loss_yen, priority_rank = [], [], [], [], []

    for r, est_p in zip(w.itertuples(index=False), est_price_s.tolist()):
        acc = int(r.アクセス人数)
        qty = int(r.売上個数)
        sales = int(r.売上)
        cvr = float(r.転換率_num)
        stay = int(r.滞在時間_秒)
        bounce = float(r.直帰率_num)
        fav = int(r.お気に入り登録)
        fav_tot = int(r.お気に入り累計)
        fav_rate = float(r.お気に入り率_num)
        rev_score = float(r.レビュー評価)
        rev_cnt = int(r.総レビュー数)
        stock = int(r.在庫数)
        so_days = int(r.在庫0日日数)

        # 1) 欠品・在庫切れによる機会損失
        if (so_days >= stockout_days_th or (stock == 0 and so_days > 0)) and acc >= 10:
            cat = "🚨 欠品・在庫切れ損失"
            if sales > 0 and so_days < total_days_span:
                est_loss = int(round((sales / max(1, total_days_span - so_days)) * so_days))
            else:
                target_rate = max(cvr, low_cvr_th) / 100.0
                est_loss = int(round(acc * target_rate * est_p * min(1.0, max(0.3, so_days / float(total_days_span)))))
            rsn = f"期間中{so_days}日間欠品（現在庫{stock}個）なのにアクセス{acc:,}人あり"
            act = "最優先で在庫補充／納品リードタイム見直し・欠品再入荷通知の活用"
            prio = 1

        # 2) アクセスは十分あるのに転換率が低い（ページ・価格・送料・レビュー問題）
        elif acc >= min_access_th and cvr < low_cvr_th:
            cat = "🔥 高アクセス×低転換（要ページ改善）"
            sub_reasons, sub_actions = [], []
            if fav >= 5 or fav_rate >= 3.0 or fav_tot >= 100:
                sub_reasons.append(f"お気に入り多(期間{fav}件/累計{fav_tot}件)＝価格・送料・SALE待ち")
                sub_actions.append("お気に入り層向けクーポン/ポイント倍増・送料込み見直し")
            if stay <= 55 and bounce >= 80.0:
                sub_reasons.append(f"即直帰(滞在{stay}秒・直帰率{bounce:.0f}%)＝1枚目画像・タイトルと内容にギャップ")
                sub_actions.append("サムネ1枚目・冒頭ベネフィット・価格/送料表記を即改善")
            if rev_cnt > 0 and rev_score <= 3.8:
                sub_reasons.append(f"低レビュー(★{rev_score:.2f}/{rev_cnt}件)が購入を阻害")
                sub_actions.append("低評価の不満点に対するQ&A・注意点・改良点をLP冒頭へ追記")
            elif rev_cnt == 0:
                sub_reasons.append("レビュー0件で安心感不足")
                sub_actions.append("レビュー投稿特典/サンクスメールで初期レビュー獲得")
            if not sub_reasons:
                if stay >= 60:
                    sub_reasons.append(f"滞在{stay}秒と読まれているが離脱＝競合との価格・送料・納期負け")
                    sub_actions.append("競合の送料込み価格・あす楽/翌日配送・セット割を比較見直し")
                else:
                    sub_reasons.append(f"アクセス{acc:,}人に対し転換率{cvr:.2f}%と低迷")
                    sub_actions.append("サムネ刷新・送料ハードル緩和・LP構成見直し")

            rsn = " ／ ".join(sub_reasons[:2])
            act = " ／ ".join(sub_actions[:2])
            est_loss = int(round(acc * max(0.0, (low_cvr_th - cvr) / 100.0) * est_p))
            prio = 2

        # 3) 転換率が高いのにアクセスが少ない（隠れヒット候補＝露出を増やせば即売れる）
        elif cvr >= high_cvr_th and qty >= 2 and 10 <= acc < max(80, min_access_th * 2):
            cat = "💎 高転換×露出不足（伸ばし頃）"
            rsn = f"転換率{cvr:.1f}%と非常に高いがアクセス{acc:,}人のみ（見られていない）"
            act = "RPP広告の個別入札UP・商品名に検索キーワード追加・サムネ訴求強化"
            scaled_cvr = min(cvr * 0.5, 10.0) / 100.0
            add_acc = min(60, max(10, max(80, min_access_th * 2) - acc))
            est_loss = int(round(add_acc * scaled_cvr * est_p))
            prio = 3

        # 4) 主力エース商品（アクセスも転換率も良好）
        elif acc >= min_access_th and cvr >= low_cvr_th:
            cat = "🌟 主力エース（好調）"
            if stock <= 5:
                rsn = f"好調（売上¥{sales:,}/CVR{cvr:.1f}%）だが現在庫{stock}個と少なめ"
                act = "欠品防止の早め補充＋まとめ買い・関連商品回遊で客単価UP"
            else:
                rsn = f"アクセス{acc:,}人・転換率{cvr:.1f}%で安定稼動（リピート{int(r.リピート購入件数)}件）"
                act = "現状維持＋お気に入り累計層へのイベント時クーポン配信"
            est_loss = 0
            prio = 5

        # 5) 露出・アクセス不足で未販売
        elif acc > 0 and qty == 0:
            cat = "🧊 アクセス不足（埋没・未販売）"
            if rev_cnt == 0:
                rsn = f"アクセス{acc:,}人と露出不足＋レビュー0件で埋没"
            else:
                rsn = f"アクセス{acc:,}人とそもそも見られていない"
            act = "検索サジェスト語を商品名冒頭へ追加・サムネ刷新（需要薄なら整理検討）"
            est_loss = 0
            prio = 4

        # 6) 完全未稼働
        elif acc == 0:
            cat = "💤 アクセス0（未稼働）"
            rsn = "期間アクセス0人（検索圏外・季節外・在庫0等）"
            act = "売る商品ならSEO/カテゴリ設定確認・不要品なら商品整理"
            est_loss = 0
            prio = 6

        # 7) 安定稼働（少量売上）
        else:
            cat = "✅ 安定稼働（少量売上）"
            rsn = f"アクセス{acc:,}人から{qty:,}個販売（CVR{cvr:.1f}%）"
            act = "レビュー蓄積・キーワード補強でアクセス底上げ"
            est_loss = 0
            prio = 7

        diag_cat.append(cat)
        diag_reason.append(rsn)
        diag_action.append(act)
        loss_yen.append(est_loss)
        priority_rank.append(prio)

    w["診断区分"] = diag_cat
    w["売れない原因・診断詳細"] = diag_reason
    w["推奨改善アクション"] = diag_action
    w["推定機会損失"] = loss_yen
    w["_prio"] = priority_rank
    return w


def _classify_rk_decline_driver(row):
    """過去比較で売上が落ちた商品について『アクセス減主因 vs 転換率悪化主因 vs 欠品主因』を自動タグ付け"""
    cur_s, cmp_s = int(row["当期売上"]), int(row["比較売上"])
    cur_a, cmp_a = int(row["当期アクセス"]), int(row["比較アクセス"])
    cur_c, cmp_c = float(row["当期CVR"]), float(row["比較CVR"])
    cur_so = int(row.get("当期欠品日", 0))
    if cmp_s > 0 and cur_s == 0:
        if cur_so >= 10:
            return "🚨 欠品で売上消滅"
        if cur_a == 0 or (cmp_a > 0 and cur_a / cmp_a < 0.35):
            return "🔴 露出激減で消滅"
        return "🔴 転換0%で消滅"
    if cur_s >= cmp_s:
        if cmp_s == 0 and cur_s > 0:
            return "✨ 新規ヒット"
        if cmp_a > 0 and cur_a > cmp_a * 1.2 and cur_c >= cmp_c:
            return "🚀 アクセス＆CVR両伸長"
        if cmp_a > 0 and cur_a > cmp_a * 1.2:
            return "📈 アクセス増主因"
        if cur_c > cmp_c + 1.0:
            return "📈 転換率向上主因"
        return "📈 伸長"
    # 売上減少ケースの原因分解
    acc_drop = (cmp_a > 0) and (cur_a < cmp_a * 0.8)
    cvr_drop = (cmp_c > 0) and (cur_c < cmp_c * 0.8)
    if cur_so >= 5:
        return "🚨 欠品が主因"
    if acc_drop and cvr_drop:
        return "📉 アクセス＆CVR両低下"
    if acc_drop:
        return "👀 アクセス減が主因"
    if cvr_drop:
        return "🎯 転換率悪化が主因"
    return "📉 単価/個数減"


def build_rakuten_notebook_markdown(
    diag_df,
    period_label,
    cmp_label,
    cmp_df,
    min_acc,
    low_cvr,
    high_cvr,
    own_only=False,
    df_to_md_table_fn=None,
):
    """楽天商品分析の確定集計・過去比較・売れない原因別改善リストを Gemini Notebook / AI企画資料用 Markdown へ出力"""
    md_tbl = df_to_md_table_fn or _default_df_to_md_table
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    tot_items = len(diag_df)
    sold_items = int((diag_df["売上個数"] > 0).sum()) if tot_items > 0 else 0
    tot_sales = int(diag_df["売上"].sum()) if tot_items > 0 else 0
    tot_orders = int(diag_df["売上件数"].sum()) if tot_items > 0 else 0
    tot_qty = int(diag_df["売上個数"].sum()) if tot_items > 0 else 0
    tot_acc = int(diag_df["アクセス人数"].sum()) if tot_items > 0 else 0
    store_cvr = (tot_orders / tot_acc * 100.0) if tot_acc > 0 else 0.0
    tot_loss = int(diag_df["推定機会損失"].sum()) if tot_items > 0 else 0

    cmp_sales = int(cmp_df["売上"].sum()) if (cmp_df is not None and not cmp_df.empty) else 0
    cmp_orders = int(cmp_df["売上件数"].sum()) if (cmp_df is not None and not cmp_df.empty) else 0
    cmp_qty = int(cmp_df["売上個数"].sum()) if (cmp_df is not None and not cmp_df.empty) else 0
    cmp_acc = int(cmp_df["アクセス人数"].sum()) if (cmp_df is not None and not cmp_df.empty) else 0
    cmp_cvr = (cmp_orders / cmp_acc * 100.0) if cmp_acc > 0 else 0.0

    md_parts = [
        f"# 楽天市場 商品分析＆売れない原因診断レポート（{period_label}）",
        "",
        "## 1. 集計前提・診断基準",
        f"- **対象期間**: {period_label}",
        f"- **比較期間**: {cmp_label if (cmp_df is not None and not cmp_df.empty) else '（比較データなし）'}",
        f"- **対象範囲**: {'自社商品（スマイルキッズ/SK）のみ' if own_only else '店舗全商品'}",
        f"- **診断しきい値**: アクセス基準 `{min_acc}人以上` ／ 低転換率 `{low_cvr:.1f}%未満` ／ 高転換率 `{high_cvr:.1f}%以上`",
        f"- **出力日時**: {now_s} JST",
        "",
        "## 2. 全体サマリー（過去比較付き）",
        "| 指標 | 対象期間 | 比較期間 | 比較比 / 差 |",
        "| --- | --- | --- | --- |",
        f"| 売上合計 | ¥{tot_sales:,} | {f'¥{cmp_sales:,}' if cmp_sales else '-'} | {f'{tot_sales/cmp_sales*100:.1f}% ({tot_sales-cmp_sales:+,}円)' if cmp_sales > 0 else '-'} |",
        f"| 売上個数（件数） | {tot_qty:,}個（{tot_orders:,}件） | {f'{cmp_qty:,}個（{cmp_orders:,}件）' if cmp_qty else '-'} | {f'{tot_qty/cmp_qty*100:.1f}% ({tot_qty-cmp_qty:+,}個)' if cmp_qty > 0 else '-'} |",
        f"| 合計アクセス人数 | {tot_acc:,}人 | {f'{cmp_acc:,}人' if cmp_acc else '-'} | {f'{tot_acc/cmp_acc*100:.1f}% ({tot_acc-cmp_acc:+,}人)' if cmp_acc > 0 else '-'} |",
        f"| 店舗平均転換率 | {store_cvr:.2f}% | {f'{cmp_cvr:.2f}%' if cmp_acc else '-'} | {f'{store_cvr-cmp_cvr:+.2f}pt' if cmp_acc > 0 else '-'} |",
        f"| 稼働商品数 / 推定機会損失 | {sold_items:,} / {tot_items:,}品 | - | 推定機会損失 ¥{tot_loss:,} |",
        "",
    ]

    if diag_df.empty:
        return "\n".join(md_parts)

    cat_agg = diag_df.groupby("診断区分", as_index=False).agg(
        商品数=("商品番号", "count"),
        売上合計=("売上", "sum"),
        売上個数=("売上個数", "sum"),
        アクセス計=("アクセス人数", "sum"),
        推定機会損失=("推定機会損失", "sum"),
    ).sort_values("推定機会損失", ascending=False)
    md_parts += [
        "## 3. 診断区分別 サマリー（売れない原因の内訳）",
        md_tbl(cat_agg, max_rows=15),
        "",
    ]

    def _fmt_sub_tbl(sub_df, max_r=30):
        if sub_df.empty:
            return "（該当なし）"
        t = sub_df.head(max_r).copy().reset_index(drop=True)
        t.insert(0, "順位", range(1, len(t) + 1))
        t["商品名(抜粋)"] = t["商品名"].astype(str).str.slice(0, 32)
        t["転換率"] = t["転換率_num"].map(lambda x: f"{x:.2f}%")
        t["直帰率"] = t["直帰率_num"].map(lambda x: f"{x:.0f}%")
        t["評価"] = t.apply(lambda r: f"★{r['レビュー評価']:.1f}({r['総レビュー数']})" if r["総レビュー数"] > 0 else "0件", axis=1)
        cols_s = ["順位", "商品番号", "商品名(抜粋)", "売上", "売上個数", "アクセス人数", "転換率", "お気に入り登録", "滞在時間_秒", "直帰率", "評価", "在庫数", "在庫0日日数", "推定機会損失", "売れない原因・診断詳細", "推奨改善アクション"]
        return md_tbl(t[[c for c in cols_s if c in t.columns]], max_rows=max_r)

    low_cvr_df = diag_df[diag_df["診断区分"].str.startswith("🔥")].sort_values(["アクセス人数", "推定機会損失"], ascending=[False, False])
    so_df = diag_df[diag_df["診断区分"].str.startswith("🚨")].sort_values(["推定機会損失", "アクセス人数"], ascending=[False, False])
    gem_df = diag_df[diag_df["診断区分"].str.startswith("💎")].sort_values(["売上", "転換率_num"], ascending=[False, False])
    top_df = diag_df.sort_values(["売上", "売上個数"], ascending=[False, False])

    md_parts += [
        f"## 4. 【最優先改善】アクセスがあるのに売れていない商品 TOP30（全 {len(low_cvr_df):,} 商品）",
        _fmt_sub_tbl(low_cvr_df, max_r=30),
        "",
        f"## 5. 【欠品損失】在庫切れで機会損失している商品 TOP25（全 {len(so_df):,} 商品）",
        _fmt_sub_tbl(so_df, max_r=25),
        "",
        f"## 6. 【伸ばし頃】転換率が高いのにアクセス不足の隠れヒット TOP25（全 {len(gem_df):,} 商品）",
        _fmt_sub_tbl(gem_df, max_r=25),
        "",
        "## 7. 売上上位商品 TOP30",
        _fmt_sub_tbl(top_df, max_r=30),
        "",
    ]

    if cmp_df is not None and not cmp_df.empty:
        _mk_md = "_item_key" if ("_item_key" in diag_df.columns and "_item_key" in cmp_df.columns) else "商品番号"
        c_m = diag_df.groupby(_mk_md, as_index=False, sort=False).agg(
            商品番号=("商品番号", "last"),
            商品名=("商品名", "last"),
            当期売上=("売上", "sum"),
            当期個数=("売上個数", "sum"),
            当期件数=("売上件数", "sum"),
            当期アクセス=("アクセス人数", "sum"),
            当期欠品日=("在庫0日日数", "sum"),
        )
        c_m["当期CVR"] = (c_m["当期件数"] / c_m["当期アクセス"].replace(0, 1) * 100.0).where(c_m["当期アクセス"] > 0, 0.0).round(2)
        p_m = cmp_df.groupby(_mk_md, as_index=False, sort=False).agg(
            比較商品番号=("商品番号", "last"),
            比較商品名=("商品名", "last"),
            比較売上=("売上", "sum"),
            比較個数=("売上個数", "sum"),
            比較件数=("売上件数", "sum"),
            比較アクセス=("アクセス人数", "sum"),
        )
        p_m["比較CVR"] = (p_m["比較件数"] / p_m["比較アクセス"].replace(0, 1) * 100.0).where(p_m["比較アクセス"] > 0, 0.0).round(2)
        dm = pd.merge(c_m, p_m, on=_mk_md, how="outer")
        dm["商品番号"] = dm["商品番号"].fillna(dm["比較商品番号"]).fillna("").astype(str)
        dm["商品名"] = dm["商品名"].fillna(dm["比較商品名"]).fillna("").astype(str).str.slice(0, 28)
        for nc in ("当期売上", "比較売上", "当期個数", "比較個数", "当期アクセス", "比較アクセス", "当期欠品日"):
            dm[nc] = dm[nc].fillna(0).round().astype(int)
        for fc in ("当期CVR", "比較CVR"):
            dm[fc] = dm[fc].fillna(0.0)
        dm["売上増減"] = dm["当期売上"] - dm["比較売上"]
        dm["アクセス増減"] = dm["当期アクセス"] - dm["比較アクセス"]
        dm["転換率変化"] = dm.apply(lambda r: f"{r['比較CVR']:.1f}%→{r['当期CVR']:.1f}%", axis=1)
        dm["主因"] = dm.apply(_classify_rk_decline_driver, axis=1)
        dn20 = dm[dm["売上増減"] < 0].sort_values("売上増減", ascending=True).head(25)
        up20 = dm[dm["売上増減"] > 0].sort_values("売上増減", ascending=False).head(25)
        md_parts += [
            f"## 8. 過去比較（{cmp_label} → {period_label}）売上ダウン TOP25（原因付き）",
            md_tbl(dn20[["商品番号", "商品名", "主因", "比較売上", "当期売上", "売上増減", "比較アクセス", "当期アクセス", "アクセス増減", "転換率変化"]], max_rows=25),
            "",
            f"## 9. 過去比較（{cmp_label} → {period_label}）売上アップ TOP25",
            md_tbl(up20[["商品番号", "商品名", "主因", "比較売上", "当期売上", "売上増減", "比較アクセス", "当期アクセス", "アクセス増減", "転換率変化"]], max_rows=25),
            "",
        ]

    md_parts += [
        "## 10. Gemini Notebook 改善立案プロンプト例",
        "- 「昨年より売上が落ちている上位10商品について、『アクセス減主因』と『転換率悪化主因』に分けて具体的な対策案を表にして」",
        "- 「『高アクセス×低転換』の上位10商品について、サムネ・商品名・価格/送料・レビューの観点で改善優先順位をつけて」",
        "- 「『高転換×露出不足』の商品から、RPP広告やイベント露出を増やすべきTOP5とその理由をまとめて」",
    ]
    return "\n".join(md_parts)


def render_rakuten_analysis_view(ctx):
    """🛍️ 楽天：商品分析＆売れない原因診断 (CSV) 画面を描画する"""
    base_share = ctx["BASE_SHARE"]
    rakuten_cache_dir = ctx["RAKUTEN_CACHE_DIR"]
    gdrive_sync_dir = ctx["GDRIVE_SYNC_DIR"]
    base_dir = ctx["BASE_DIR"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    render_month_calendar_picker = ctx["render_month_calendar_picker"]
    render_universal_table = ctx["render_universal_table"]
    norm_search_text = ctx.get("_norm_search_text") or _default_norm_search_text
    split_search_keywords = ctx.get("_split_search_keywords") or _default_split_search_keywords
    df_to_md_table = ctx.get("_df_to_md_table") or _default_df_to_md_table

    st.markdown("#### 🛍️ 楽天市場：商品分析 ＆ 売れない原因診断（全過去年対応・前年同期比較・カレンダー期間指定）")
    _sync_rakuten_csvs_from_gdrive(ctx, force=False)

    rk_files_map = _discover_rakuten_item_csvs(base_share, rakuten_cache_dir, gdrive_sync_dir, base_dir)
    rk_ym_list = list(rk_files_map.keys())  # 降順
    rk_ym_asc = sorted(rk_ym_list)

    # --- 上段：期間カレンダー選択 ＋ 比較モード切替 ＋ アップロード／同期 ---
    rk_top1, rk_top2, rk_top3, rk_top4 = st.columns([2.05, 1.35, 1.45, 0.85])
    with rk_top3:
        with st.expander("📥 楽天CSVアップロード（複数月同時OK）", expanded=(not bool(rk_files_map))):
            st.caption("※2024年以前〜2026年のどの月でもそのままドロップ可。Googleドライブ『楽天売上』フォルダへ自動保存します。")
            up_rk_files = st.file_uploader(
                "楽天 商品分析CSV（例: 202501_item_list.csv）を選択",
                type=["csv"],
                accept_multiple_files=True,
                key="rakuten_item_csv_uploader",
            )
            if up_rk_files and st.button("💾 楽天CSVを取り込んで保存", type="primary", use_container_width=True, key="rakuten_save_up_btn"):
                saved_rk = []
                local_rk_dir = os.path.join(base_share, "楽天売上")
                for uf in up_rk_files:
                    fn_r = uf.name
                    raw_b = uf.getbuffer()
                    dst_cache = os.path.join(rakuten_cache_dir, fn_r)
                    os.makedirs(rakuten_cache_dir, exist_ok=True)
                    with open(dst_cache, "wb") as fo:
                        fo.write(raw_b)
                    if base_share and os.path.exists(base_share):
                        try:
                            os.makedirs(local_rk_dir, exist_ok=True)
                            with open(os.path.join(local_rk_dir, fn_r), "wb") as fo2:
                                fo2.write(raw_b)
                        except Exception:
                            pass
                    else:
                        try:
                            upload_file_to_gdrive(dst_cache, fn_r, subfolder_parts=["楽天売上"])
                        except Exception:
                            pass
                    saved_rk.append(fn_r)
                _parse_rakuten_item_csv_cached.clear()
                _aggregate_rakuten_period_cached.clear()
                st.success(f"✅ {len(saved_rk)} 件の楽天CSVを保存・反映しました: {', '.join(saved_rk[:5])}{' 他' if len(saved_rk) > 5 else ''}")
                time.sleep(0.3)
                st.rerun()

    with rk_top4:
        st.write("")
        if st.button("🔄 再同期", use_container_width=True, key="rk_force_sync_btn", help="Googleドライブ『楽天売上』（年別フォルダ含む）から全過去CSVを再取得します"):
            with st.spinner("楽天CSVを再同期しています..."):
                _sync_rakuten_csvs_from_gdrive(ctx, force=True)
                _parse_rakuten_item_csv_cached.clear()
                _aggregate_rakuten_period_cached.clear()
            st.rerun()

    if not rk_files_map:
        st.info("まだ楽天の商品分析CSVが登録されていません。上のアップローダーから `202501_item_list.csv` 等を取り込むか、Googleドライブの `楽天売上` フォルダへ配置してください。")
        st.stop()

    with rk_top1:
        _rk_s_def = st.session_state.get("rk_sel_ym_start", rk_ym_list[0])
        _rk_e_def = st.session_state.get("rk_sel_ym_end", rk_ym_list[0])
        if _rk_s_def not in rk_ym_list:
            _rk_s_def = rk_ym_list[0]
        if _rk_e_def not in rk_ym_list:
            _rk_e_def = _rk_s_def
        rk_ym_start, rk_ym_end = render_month_calendar_picker(
            "📅 対象期間（クリックで開始〜終了月を選択）",
            rk_ym_list,
            _rk_s_def,
            _rk_e_def,
            mode="range",
            key="rk_period_cal_v1",
            include_fiscal=True,
        )
        st.session_state["rk_sel_ym_start"] = rk_ym_start
        st.session_state["rk_sel_ym_end"] = rk_ym_end

    with rk_top2:
        rk_cmp_mode = st.selectbox(
            "⚖️ 過去比較モード",
            ["前年同期（1年前）", "直前同期間（前月/前期間）", "比較期間を自由に指定"],
            index=0,
            key="rk_cmp_mode_sel",
        )

    # 対象期間の月リスト確定
    sel_rk_yms = [ym for ym in rk_ym_asc if rk_ym_start <= ym <= rk_ym_end]
    if not sel_rk_yms:
        sel_rk_yms = [rk_ym_list[0]]
    rk_period_label = f"{sel_rk_yms[0]}" if len(sel_rk_yms) == 1 else f"{sel_rk_yms[0]} 〜 {sel_rk_yms[-1]}（{len(sel_rk_yms)}ヶ月計）"

    # 比較期間の月リスト決定
    if rk_cmp_mode == "前年同期（1年前）":
        cmp_s_ym = _shift_ym_ja(rk_ym_start, -12)
        cmp_e_ym = _shift_ym_ja(rk_ym_end, -12)
    elif rk_cmp_mode == "直前同期間（前月/前期間）":
        _span_m = max(1, (int(rk_ym_end[:4]) * 12 + int(rk_ym_end[5:7])) - (int(rk_ym_start[:4]) * 12 + int(rk_ym_start[5:7])) + 1)
        cmp_s_ym = _shift_ym_ja(rk_ym_start, -_span_m)
        cmp_e_ym = _shift_ym_ja(rk_ym_end, -_span_m)
    else:
        _cmp_s_def = st.session_state.get("rk_cmp_ym_start", _shift_ym_ja(rk_ym_start, -12))
        _cmp_e_def = st.session_state.get("rk_cmp_ym_end", _shift_ym_ja(rk_ym_end, -12))
        if _cmp_s_def not in rk_ym_list:
            _cmp_s_def = rk_ym_asc[0]
        if _cmp_e_def not in rk_ym_list:
            _cmp_e_def = _cmp_s_def
        cmp_col_a, _ = st.columns([2.1, 3.6])
        with cmp_col_a:
            cmp_s_ym, cmp_e_ym = render_month_calendar_picker(
                "📅 比較する過去期間を選択",
                rk_ym_list,
                _cmp_s_def,
                _cmp_e_def,
                mode="range",
                key="rk_cmp_cal_v1",
                include_fiscal=True,
            )
            st.session_state["rk_cmp_ym_start"] = cmp_s_ym
            st.session_state["rk_cmp_ym_end"] = cmp_e_ym

    cmp_rk_yms = [ym for ym in rk_ym_asc if cmp_s_ym <= ym <= cmp_e_ym]
    rk_cmp_label = (
        (f"{cmp_rk_yms[0]}" if len(cmp_rk_yms) == 1 else f"{cmp_rk_yms[0]} 〜 {cmp_rk_yms[-1]}（{len(cmp_rk_yms)}ヶ月計）")
        if cmp_rk_yms else f"{cmp_s_ym}（データ未登録）"
    )

    sel_sigs = tuple((ym, rk_files_map[ym]["path"], rk_files_map[ym]["mtime"], rk_files_map[ym]["size"]) for ym in sel_rk_yms)
    rk_raw_df, rk_loaded_months = _aggregate_rakuten_period_cached(sel_sigs, _norm_fn=norm_search_text)
    if rk_raw_df.empty:
        st.warning("選択された期間のCSVから商品データを読み取れませんでした。")
        st.stop()

    cmp_raw_df = pd.DataFrame()
    if cmp_rk_yms:
        cmp_sigs = tuple((ym, rk_files_map[ym]["path"], rk_files_map[ym]["mtime"], rk_files_map[ym]["size"]) for ym in cmp_rk_yms)
        cmp_raw_df, _ = _aggregate_rakuten_period_cached(cmp_sigs, _norm_fn=norm_search_text)

    # --- 診断しきい値＆絞り込みバー ---
    _def_acc_th = 30 * max(1, rk_loaded_months)
    with st.expander("⚙️ 売れない原因の診断基準（しきい値）を調整する", expanded=False):
        th_c1, th_c2, th_c3, th_c4 = st.columns(4)
        with th_c1:
            rk_min_acc = st.number_input("高アクセス判定（人以上）", min_value=5, max_value=5000, value=min(5000, _def_acc_th), step=5, key=f"rk_th_acc_{rk_loaded_months}")
        with th_c2:
            rk_low_cvr = st.number_input("低転換率の基準（%未満）", min_value=0.1, max_value=15.0, value=2.0, step=0.5, key="rk_th_low_cvr")
        with th_c3:
            rk_high_cvr = st.number_input("高転換率の基準（%以上）", min_value=1.0, max_value=30.0, value=5.0, step=0.5, key="rk_th_high_cvr")
        with th_c4:
            rk_so_days = st.number_input("欠品警告の在庫0日数（日以上）", min_value=1, max_value=365, value=3, step=1, key="rk_th_so_days")

    rk_f1, rk_f2, rk_f3, rk_f4 = st.columns([1.15, 1.35, 1.65, 1.15])
    with rk_f1:
        rk_own_filter = st.selectbox("🏢 自社 / 仕入区分", ["（すべて）", "🏢 自社(SK)のみ", "🏷️ 仕入・他社のみ"], key="rk_own_flt")
    with rk_f2:
        pgenre_opts = ["（すべてのジャンル）"] + sorted([g for g in rk_raw_df["親ジャンル"].unique() if g])
        sel_rk_pgenre = st.selectbox("🗂️ 親ジャンル", pgenre_opts, key="rk_pgenre_flt")
    with rk_f3:
        rk_kw = st.text_input("🔍 商品番号・商品名・ジャンル検索（AND対応）", placeholder="例: スマイルキッズ / 防災 / お香 / sk-ape...", key="rk_kw_search")
    with rk_f4:
        brand_pref_counts = rk_raw_df["ブランド接頭辞"].value_counts()
        pref_opts = ["（全接頭辞）"] + [f"{k} ({v}件)" for k, v in brand_pref_counts.items() if v >= 3]
        sel_rk_pref_lbl = st.selectbox("🏷️ 品番接頭辞", pref_opts, key="rk_pref_flt")

    def _apply_rk_scope_filters(df_in):
        if df_in is None or df_in.empty:
            return pd.DataFrame()
        w_f = df_in.copy()
        if rk_own_filter == "🏢 自社(SK)のみ":
            w_f = w_f[w_f["自社区分"].str.startswith("🏢")]
        elif rk_own_filter == "🏷️ 仕入・他社のみ":
            w_f = w_f[w_f["自社区分"].str.startswith("🏷️")]
        if sel_rk_pgenre != "（すべてのジャンル）":
            w_f = w_f[w_f["親ジャンル"] == sel_rk_pgenre]
        if sel_rk_pref_lbl != "（全接頭辞）":
            sel_pref_k = sel_rk_pref_lbl.split(" (")[0]
            w_f = w_f[w_f["ブランド接頭辞"] == sel_pref_k]
        if rk_kw.strip():
            rk_kws = split_search_keywords(rk_kw)
            if rk_kws:
                mask_rk = pd.Series(True, index=w_f.index)
                for kw_i in rk_kws:
                    mask_rk &= w_f["_search_blob"].str.contains(kw_i, regex=False, na=False)
                w_f = w_f[mask_rk]
        return w_f

    rk_scope_df = _apply_rk_scope_filters(rk_raw_df)
    cmp_scope_df = _apply_rk_scope_filters(cmp_raw_df)

    rk_diag_df = _diagnose_rakuten_items(
        rk_scope_df,
        min_access_th=int(rk_min_acc),
        low_cvr_th=float(rk_low_cvr),
        high_cvr_th=float(rk_high_cvr),
        stockout_days_th=int(rk_so_days),
        n_months=rk_loaded_months,
    )

    # 比較データがあれば各商品へ比較売上・比較アクセス・比較CVRを付与（商品IDベースの _item_key で重複安全に突合）
    cmp_lookup = {}
    if not cmp_scope_df.empty and not rk_diag_df.empty:
        _k_col_cmp = "_item_key" if ("_item_key" in cmp_scope_df.columns and "_item_key" in rk_diag_df.columns) else "商品番号"
        _cmp_uniq = cmp_scope_df.groupby(_k_col_cmp, as_index=False, sort=False).agg(
            売上=("売上", "sum"),
            売上個数=("売上個数", "sum"),
            売上件数=("売上件数", "sum"),
            アクセス人数=("アクセス人数", "sum"),
        )
        _cmp_uniq["転換率_num"] = (
            _cmp_uniq["売上件数"] / _cmp_uniq["アクセス人数"].replace(0, 1) * 100.0
        ).where(_cmp_uniq["アクセス人数"] > 0, 0.0).round(2)
        cmp_lookup = _cmp_uniq.set_index(_k_col_cmp)[["売上", "売上個数", "アクセス人数", "転換率_num"]].to_dict("index")
        rk_diag_df["比較売上"] = rk_diag_df[_k_col_cmp].map(lambda k: int(cmp_lookup[k]["売上"]) if k in cmp_lookup else 0)
        rk_diag_df["比較個数"] = rk_diag_df[_k_col_cmp].map(lambda k: int(cmp_lookup[k]["売上個数"]) if k in cmp_lookup else 0)
        rk_diag_df["比較アクセス"] = rk_diag_df[_k_col_cmp].map(lambda k: int(cmp_lookup[k]["アクセス人数"]) if k in cmp_lookup else 0)
        rk_diag_df["比較CVR"] = rk_diag_df[_k_col_cmp].map(lambda k: float(cmp_lookup[k]["転換率_num"]) if k in cmp_lookup else 0.0)
        rk_diag_df["売上増減"] = rk_diag_df["売上"] - rk_diag_df["比較売上"]
        rk_diag_df["アクセス増減"] = rk_diag_df["アクセス人数"] - rk_diag_df["比較アクセス"]
        rk_diag_df["前年比"] = rk_diag_df.apply(
            lambda r: f"{(r['売上']/r['比較売上']*100):.0f}%" if r["比較売上"] > 0 else ("新規" if r["売上"] > 0 else "-"),
            axis=1,
        )

    # --- KPIサマリーカード（5枚：全カードに比較期間との増減・比率を表示） ---
    tot_rk_items = len(rk_diag_df)
    sold_rk_items = int((rk_diag_df["売上個数"] > 0).sum()) if tot_rk_items > 0 else 0
    tot_rk_sales = int(rk_diag_df["売上"].sum()) if tot_rk_items > 0 else 0
    tot_rk_orders = int(rk_diag_df["売上件数"].sum()) if tot_rk_items > 0 else 0
    tot_rk_qty = int(rk_diag_df["売上個数"].sum()) if tot_rk_items > 0 else 0
    tot_rk_acc = int(rk_diag_df["アクセス人数"].sum()) if tot_rk_items > 0 else 0
    tot_rk_cvr = (tot_rk_orders / tot_rk_acc * 100.0) if tot_rk_acc > 0 else 0.0
    avg_order_val = int(round(tot_rk_sales / tot_rk_orders)) if tot_rk_orders > 0 else 0

    cmp_rk_sales = int(cmp_scope_df["売上"].sum()) if not cmp_scope_df.empty else 0
    cmp_rk_orders = int(cmp_scope_df["売上件数"].sum()) if not cmp_scope_df.empty else 0
    cmp_rk_qty = int(cmp_scope_df["売上個数"].sum()) if not cmp_scope_df.empty else 0
    cmp_rk_acc = int(cmp_scope_df["アクセス人数"].sum()) if not cmp_scope_df.empty else 0
    cmp_rk_cvr = (cmp_rk_orders / cmp_rk_acc * 100.0) if cmp_rk_acc > 0 else 0.0
    has_cmp = (not cmp_scope_df.empty)

    def _cmp_badge(cur_v, cmp_v, unit=""):
        if not has_cmp or cmp_v <= 0:
            return f"比較対象({rk_cmp_label})なし"
        pct = cur_v / cmp_v * 100.0
        diff = cur_v - cmp_v
        col = "#15803d" if diff >= 0 else "#dc2626"
        return f"比較({rk_cmp_label}): <b style='color:{col};'>{pct:.1f}% ({diff:+,}{unit})</b>"

    cvr_cmp_txt = (
        f"比較({rk_cmp_label}): {cmp_rk_cvr:.2f}% (<b style='color:{'#15803d' if tot_rk_cvr >= cmp_rk_cvr else '#dc2626'};'>{tot_rk_cvr - cmp_rk_cvr:+.2f}pt</b>)"
        if (has_cmp and cmp_rk_acc > 0)
        else f"お気に入り登録計: <b>{int(rk_diag_df['お気に入り登録'].sum()) if tot_rk_items else 0:,}件</b>"
    )

    cnt_so = int(rk_diag_df["診断区分"].str.startswith("🚨").sum()) if tot_rk_items > 0 else 0
    cnt_low_cvr = int(rk_diag_df["診断区分"].str.startswith("🔥").sum()) if tot_rk_items > 0 else 0
    cnt_gem = int(rk_diag_df["診断区分"].str.startswith("💎").sum()) if tot_rk_items > 0 else 0
    tot_rk_loss = int(rk_diag_df["推定機会損失"].sum()) if tot_rk_items > 0 else 0

    st.markdown(f"""
    <div class="mtg-kpi-grid">
        <div class="mtg-kpi-card" style="border-top-color:#bf0000;">
            <div class="mtg-kpi-lbl">💰 楽天 売上合計（{rk_period_label}）</div>
            <div class="mtg-kpi-val" style="color:#bf0000;">¥{tot_rk_sales:,}</div>
            <div class="mtg-kpi-sub">{_cmp_badge(tot_rk_sales, cmp_rk_sales, '円')}</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#2563eb;">
            <div class="mtg-kpi-lbl">📦 売れ数（売上個数 / 件数）</div>
            <div class="mtg-kpi-val" style="color:#1d4ed8;">{tot_rk_qty:,} 個 <span style="font-size:12px; color:#475569;">({tot_rk_orders:,}件)</span></div>
            <div class="mtg-kpi-sub">{_cmp_badge(tot_rk_qty, cmp_rk_qty, '個')} ｜ 客単価 ¥{avg_order_val:,}</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#0284c7;">
            <div class="mtg-kpi-lbl">👀 合計アクセス人数</div>
            <div class="mtg-kpi-val" style="color:#0369a1;">{tot_rk_acc:,} 人</div>
            <div class="mtg-kpi-sub">{_cmp_badge(tot_rk_acc, cmp_rk_acc, '人')}</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#16a34a;">
            <div class="mtg-kpi-lbl">🎯 店舗平均 転換率 (CVR)</div>
            <div class="mtg-kpi-val" style="color:#15803d;">{tot_rk_cvr:.2f}%</div>
            <div class="mtg-kpi-sub">{cvr_cmp_txt}</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#ea580c;">
            <div class="mtg-kpi-lbl">🩺 改善チャンス / 推定損失</div>
            <div class="mtg-kpi-val" style="color:#c2410c;">¥{tot_rk_loss:,}</div>
            <div class="mtg-kpi-sub">🔥低転換:{cnt_low_cvr} ｜ 🚨欠品:{cnt_so} ｜ 💎露出不足:{cnt_gem}</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # --- Excel / AI・Notebook用(.md) エクスポートバー ---
    _rk_exp_sig = f"{rk_period_label}|{rk_cmp_label}|{rk_own_filter}|{sel_rk_pgenre}|{sel_rk_pref_lbl}|{rk_kw}|{rk_min_acc}|{rk_low_cvr}|{rk_high_cvr}|{rk_so_days}|{tot_rk_items}"
    if st.session_state.get("_rk_exp_sig") != _rk_exp_sig:
        st.session_state["_rk_exp_sig"] = _rk_exp_sig
        st.session_state.pop("_rk_nb_md_text", None)

    avail_yrs_rk = sorted({ym[:4] for ym in rk_ym_list})
    ex_c1, ex_c2, ex_c3 = st.columns([2.8, 1.1, 1.3])
    with ex_c1:
        st.caption(
            f"📌 登録済データ: **{len(rk_ym_list)}ヶ月分**（{rk_ym_asc[0]} 〜 {rk_ym_asc[-1]} ／ 収録年: {', '.join(avail_yrs_rk)}年）"
            f" ｜ 稼働: **{sold_rk_items:,} / {tot_rk_items:,}品**"
        )
    with ex_c2:
        if not rk_diag_df.empty:
            exp_cols_rk = [
                "診断区分", "自社区分", "商品番号", "商品管理番号", "商品名", "親ジャンル",
                "売上", "比較売上", "売上増減", "前年比", "売上個数", "売上件数",
                "アクセス人数", "比較アクセス", "アクセス増減", "転換率_num", "比較CVR", "客単価",
                "お気に入り登録", "お気に入り累計", "滞在時間_秒", "直帰率_num", "離脱率_num",
                "レビュー評価", "総レビュー数", "在庫数", "在庫0日日数", "推定機会損失",
                "売れない原因・診断詳細", "推奨改善アクション",
            ]
            st.download_button(
                "📥 診断結果をExcel保存",
                data=generate_excel_bytes(rk_diag_df[[c for c in exp_cols_rk if c in rk_diag_df.columns]], "楽天商品分析"),
                file_name=f"楽天商品分析_過去比較診断_{rk_ym_start}_{rk_ym_end}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_rk_diag_xlsx",
            )
    with ex_c3:
        if not rk_diag_df.empty:
            if st.session_state.get("_rk_nb_md_text"):
                st.download_button(
                    "💾 AI・Notebook用(.md)保存",
                    data=st.session_state["_rk_nb_md_text"].encode("utf-8"),
                    file_name=f"楽天商品分析_過去比較_{rk_ym_start}_{rk_ym_end}.md",
                    mime="text/markdown",
                    type="primary",
                    use_container_width=True,
                    key="dl_rk_nb_md_go",
                )
            else:
                if st.button("📘 AI・Notebook用(.md)作成", use_container_width=True, key="prep_rk_nb_md_btn"):
                    st.session_state["_rk_nb_md_text"] = build_rakuten_notebook_markdown(
                        rk_diag_df, rk_period_label, rk_cmp_label, cmp_scope_df,
                        int(rk_min_acc), float(rk_low_cvr), float(rk_high_cvr),
                        own_only=(rk_own_filter == "🏢 自社(SK)のみ"),
                        df_to_md_table_fn=df_to_md_table,
                    )
                    st.rerun()

    if st.session_state.get("_rk_nb_md_text"):
        with st.expander("📋 楽天商品分析 AI・Notebook用(.md) プレビュー（コピー可）", expanded=False):
            st.code(st.session_state["_rk_nb_md_text"][:18000], language="markdown")

    # --- メイン5ビュー切替 ---
    rk_sub_view = st.radio(
        "表示モード",
        [
            "🩺 ① 売れない原因診断（改善優先リスト）",
            "📅 ② 過去比較・年別/月別推移（複数年重ね比較）",
            "📊 ③ 全商品ランキング（売れ数・アクセス・転換率）",
            "🎯 ④ アクセス × 転換率 4象限マップ",
            "📂 ⑤ ジャンル・ブランド別集計",
        ],
        horizontal=True,
        label_visibility="collapsed",
        key="rk_sub_view_radio",
    )

    def _format_rk_display_table(df_in, max_rows=200):
        if df_in is None or df_in.empty:
            return pd.DataFrame()
        t = df_in.head(max_rows).copy().reset_index(drop=True)
        t.insert(0, "順位", range(1, len(t) + 1))
        t["商品名"] = t["商品名"].astype(str).str.slice(0, 32)
        t["転換率"] = t["転換率_num"].map(lambda x: f"{x:.2f}%")
        t["直帰率"] = t["直帰率_num"].map(lambda x: f"{x:.0f}%")
        t["評価"] = t.apply(lambda r: f"★{r['レビュー評価']:.1f}({int(r['総レビュー数'])})" if int(r["総レビュー数"]) > 0 else "0件", axis=1)
        t["在庫0日"] = t["在庫0日日数"].map(lambda x: f"🚨{int(x)}日" if int(x) >= int(rk_so_days) else (f"{int(x)}日" if int(x) > 0 else "0日"))
        return t

    # ==================== VIEW ①: 売れない原因診断 ====================
    if rk_sub_view.startswith("🩺"):
        if rk_diag_df.empty:
            st.info("条件に一致する商品がありません。")
        else:
            diag_sum = rk_diag_df.groupby(["_prio", "診断区分"], as_index=False).agg(
                商品数=("商品番号", "count"),
                売上合計=("売上", "sum"),
                売上個数=("売上個数", "sum"),
                アクセス計=("アクセス人数", "sum"),
                平均転換率=("転換率_num", "mean"),
                推定機会損失=("推定機会損失", "sum"),
            ).sort_values("_prio")
            diag_sum["転換率"] = diag_sum["平均転換率"].map(lambda x: f"{x:.2f}%")
            render_universal_table(
                diag_sum[["診断区分", "商品数", "売上合計", "売上個数", "アクセス計", "転換率", "推定機会損失"]],
                max_h=285,
            )

            dc1, dc2, dc3 = st.columns([2.4, 1.3, 0.9])
            with dc1:
                diag_flt_opts = [
                    "🎯 要改善すべて（🔥低転換 ＋ 🚨欠品 ＋ 💎露出不足）",
                    "🔥 高アクセス×低転換（要ページ改善）",
                    "🚨 欠品・在庫切れ損失",
                    "💎 高転換×露出不足（伸ばし頃）",
                    "🧊 アクセス不足（埋没・未販売）",
                    "🌟 主力エース（好調）",
                    "💤 アクセス0（未稼働）",
                    "（すべて表示）",
                ]
                sel_diag_cat = st.selectbox("🩺 診断カテゴリで絞り込み", diag_flt_opts, key="rk_diag_cat_sel")
            with dc2:
                sort_d_opts = ["推定機会損失（大きい順）", "アクセス人数（多い順）", "売上（高い順）", "お気に入り登録（多い順）", "在庫0日日数（多い順）"]
                if has_cmp:
                    sort_d_opts.insert(1, "過去比 売上ダウンが大きい順")
                diag_sort_opt = st.selectbox("🔃 並び順", sort_d_opts, key="rk_diag_sort_sel")
            with dc3:
                rk_diag_lim = st.selectbox("表示件数", [50, 100, 200, 500], index=1, key="rk_diag_lim_sel")

            d_work = rk_diag_df.copy()
            if sel_diag_cat.startswith("🎯"):
                d_work = d_work[d_work["_prio"].isin([1, 2, 3])]
            elif sel_diag_cat != "（すべて表示）":
                d_work = d_work[d_work["診断区分"] == sel_diag_cat]

            if diag_sort_opt == "過去比 売上ダウンが大きい順" and "売上増減" in d_work.columns:
                d_work = d_work.sort_values(by=["売上増減", "アクセス人数"], ascending=[True, False]).reset_index(drop=True)
            else:
                sort_d_map = {
                    "推定機会損失（大きい順）": (["推定機会損失", "アクセス人数"], [False, False]),
                    "アクセス人数（多い順）": (["アクセス人数", "推定機会損失"], [False, False]),
                    "売上（高い順）": (["売上", "売上個数"], [False, False]),
                    "お気に入り登録（多い順）": (["お気に入り登録", "アクセス人数"], [False, False]),
                    "在庫0日日数（多い順）": (["在庫0日日数", "アクセス人数"], [False, False]),
                }
                sc_d, sa_d = sort_d_map.get(diag_sort_opt, (["推定機会損失", "アクセス人数"], [False, False]))
                d_work = d_work.sort_values(by=sc_d, ascending=sa_d).reset_index(drop=True)

            # 個別商品 徹底カルテ（過去比較付き！）
            if not d_work.empty:
                item_choices = [f"{r.商品番号} ｜ {str(r.商品名)[:30]}（アクセス{int(r.アクセス人数):,} / CVR{r.転換率_num:.1f}%）" for r in d_work.head(150).itertuples(index=False)]
                sel_card_idx = st.selectbox("🔍 商品を選んで『個別カルテ（なぜ売れないか＆過去との違い）』を見る", range(len(item_choices)), format_func=lambda i: item_choices[i], key="rk_item_karte_sel")
                kr = d_work.iloc[sel_card_idx]
                k_cvr_diff = float(kr["転換率_num"]) - tot_rk_cvr
                k_color = "#dc2626" if kr["_prio"] in (1, 2) else ("#0284c7" if kr["_prio"] == 3 else "#16a34a")
                cmp_karte_line = ""
                if has_cmp and "比較売上" in kr.index:
                    k_cs = int(kr["比較売上"])
                    k_ca = int(kr["比較アクセス"])
                    k_cc = float(kr["比較CVR"])
                    k_s_diff = int(kr["売上"]) - k_cs
                    k_a_diff = int(kr["アクセス人数"]) - k_ca
                    k_c_diff = float(kr["転換率_num"]) - k_cc
                    k_drv = _classify_rk_decline_driver({
                        "当期売上": kr["売上"], "比較売上": k_cs,
                        "当期アクセス": kr["アクセス人数"], "比較アクセス": k_ca,
                        "当期CVR": kr["転換率_num"], "比較CVR": k_cc,
                        "当期欠品日": kr["在庫0日日数"],
                    })
                    cmp_karte_line = (
                        f"<br><b>⚖️ 過去比較（{rk_cmp_label}）：</b> "
                        f"売上 ¥{k_cs:,} → ¥{int(kr['売上']):,}（<b style='color:{'#15803d' if k_s_diff >= 0 else '#dc2626'};'>{k_s_diff:+,}円</b>）"
                        f" ／ アクセス {k_ca:,} → {int(kr['アクセス人数']):,}（<b>{k_a_diff:+,}人</b>）"
                        f" ／ CVR {k_cc:.1f}% → {float(kr['転換率_num']):.1f}%（<b>{k_c_diff:+.1f}pt</b>）"
                        f" &nbsp;➔&nbsp; <span style='background:#f1f5f9; padding:1px 7px; border-radius:4px; font-weight:700;'>{k_drv}</span>"
                    )
                st.markdown(f"""
                <div style="border:1px solid #cbd5e1; border-left:5px solid {k_color}; border-radius:7px; background:#ffffff; padding:10px 14px; margin:4px 0 10px 0;">
                    <div style="display:flex; justify-content:space-between; flex-wrap:wrap; gap:6px; align-items:center;">
                        <div style="font-size:14.5px; font-weight:800; color:#0f172a;">【{kr['商品番号']}】 {kr['商品名']}</div>
                        <span style="background:{k_color}; color:#fff; padding:2px 9px; border-radius:4px; font-size:12px; font-weight:700;">{kr['診断区分']}</span>
                    </div>
                    <div style="font-size:12px; color:#475569; margin:4px 0 6px 0;">
                        📂 {kr['ジャンル']} &nbsp;|&nbsp; 管理番号: <b>{kr['商品管理番号']}</b> &nbsp;|&nbsp; JAN: <b>{kr['カタログID'] or '-'}</b>
                    </div>
                    <div style="display:grid; grid-template-columns: repeat(6, 1fr); gap:6px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:6px; padding:7px 9px; font-size:12px;">
                        <div>💰 売上<br><b style="font-size:14px; color:#bf0000;">¥{int(kr['売上']):,}</b><br><span style="color:#64748b;">{int(kr['売上個数']):,}個 ({int(kr['売上件数'])}件)</span></div>
                        <div>👀 アクセス<br><b style="font-size:14px; color:#1d4ed8;">{int(kr['アクセス人数']):,}人</b><br><span style="color:#64748b;">未購入 {int(kr['未購入アクセス人数']):,}人</span></div>
                        <div>🎯 転換率<br><b style="font-size:14px; color:{'#dc2626' if k_cvr_diff < 0 else '#15803d'};">{float(kr['転換率_num']):.2f}%</b><br><span style="color:#64748b;">店平均比 {k_cvr_diff:+.2f}pt</span></div>
                        <div>❤️ お気に入り<br><b style="font-size:14px;">{int(kr['お気に入り登録']):,}件</b><br><span style="color:#64748b;">累計 {int(kr['お気に入り累計']):,} / 率{float(kr['お気に入り率_num']):.1f}%</span></div>
                        <div>⏱️ 滞在 / 直帰<br><b style="font-size:14px;">{int(kr['滞在時間_秒'])}秒 / {float(kr['直帰率_num']):.0f}%</b><br><span style="color:#64748b;">離脱率 {float(kr['離脱率_num']):.1f}%</span></div>
                        <div>📦 在庫 / 評価<br><b style="font-size:14px;">残{int(kr['在庫数'])} / 欠品{int(kr['在庫0日日数'])}日</b><br><span style="color:#64748b;">★{float(kr['レビュー評価']):.2f} ({int(kr['総レビュー数'])}件)</span></div>
                    </div>
                    <div style="margin-top:7px; font-size:12.5px; line-height:1.6;">
                        <b>🔎 診断された原因：</b> <span style="color:#991b1b; font-weight:700;">{kr['売れない原因・診断詳細']}</span><br>
                        <b>🛠️ 推奨改善アクション：</b> <span style="color:#1e40af; font-weight:700;">{kr['推奨改善アクション']}</span>
                        {f" &nbsp;｜&nbsp; <b>推定機会損失：</b> <span style='color:#dc2626; font-weight:800;'>¥{int(kr['推定機会損失']):,}</span>" if int(kr['推定機会損失']) > 0 else ""}
                        {cmp_karte_line}
                    </div>
                </div>
                """, unsafe_allow_html=True)

            disp_d = _format_rk_display_table(d_work, max_rows=int(rk_diag_lim))
            cols_diag_tbl = [
                "順位", "診断区分", "商品番号", "商品名", "売上",
                *(["売上増減", "前年比"] if has_cmp else []),
                "売上個数", "アクセス人数",
                *(["アクセス増減"] if has_cmp else []),
                "転換率", "お気に入り登録", "滞在時間_秒", "直帰率", "評価", "在庫数", "在庫0日",
                "推定機会損失", "売れない原因・診断詳細", "推奨改善アクション",
            ]
            render_universal_table(disp_d[[c for c in cols_diag_tbl if c in disp_d.columns]], max_h=560)

    # ==================== VIEW ②: 過去比較・年別/月別推移（全過去年無制限対応） ====================
    elif rk_sub_view.startswith("📅"):
        # 全登録月（2024年以前〜2026年+）の月次集計を構築（現在の自社/ジャンル絞り込みを反映）
        mo_rows = []
        mo_sales_lookup = {}
        for ym_k in rk_ym_asc:
            m_info = rk_files_map[ym_k]
            m_df, _ = _parse_rakuten_item_csv_cached(m_info["path"], m_info["mtime"], m_info["size"], _norm_fn=norm_search_text)
            m_df = _apply_rk_scope_filters(m_df)
            if m_df.empty:
                continue
            m_sales = int(m_df["売上"].sum())
            m_orders = int(m_df["売上件数"].sum())
            m_qty = int(m_df["売上個数"].sum())
            m_acc = int(m_df["アクセス人数"].sum())
            m_cvr = (m_orders / m_acc * 100.0) if m_acc > 0 else 0.0
            mo_sales_lookup[ym_k] = m_sales
            mo_rows.append({
                "年月": ym_k,
                "_年": int(ym_k[:4]),
                "_月": int(ym_k[5:7]),
                "登録商品数": len(m_df),
                "稼働商品数": int((m_df["売上個数"] > 0).sum()),
                "売上合計": m_sales,
                "売上個数": m_qty,
                "売上件数": m_orders,
                "アクセス人数": m_acc,
                "転換率_num": round(m_cvr, 2),
                "転換率": f"{m_cvr:.2f}%",
                "客単価": int(round(m_sales / m_orders)) if m_orders > 0 else 0,
            })

        if mo_rows:
            mo_df = pd.DataFrame(mo_rows)
            mo_df["前年同月売上"] = mo_df["年月"].map(lambda k: mo_sales_lookup.get(_shift_ym_ja(k, -12), 0))
            mo_df["売上増減"] = mo_df.apply(lambda r: (r["売上合計"] - r["前年同月売上"]) if r["前年同月売上"] > 0 else 0, axis=1)
            mo_df["前年比"] = mo_df.apply(
                lambda r: f"{(r['売上合計'] / r['前年同月売上'] * 100):.1f}%" if r["前年同月売上"] > 0 else "-",
                axis=1,
            )

            # 1) 年別サマリー ＋ 年別重ね月次グラフ（2024年以前〜2026年すべて色分け比較）
            yr_c1, yr_c2 = st.columns([1.35, 1.95])
            with yr_c1:
                st.markdown("##### 📆 年別サマリー（全登録年）")
                yr_agg = mo_df.groupby("_年", as_index=False).agg(
                    収録月数=("年月", "count"),
                    売上合計=("売上合計", "sum"),
                    売上個数=("売上個数", "sum"),
                    売上件数=("売上件数", "sum"),
                    アクセス計=("アクセス人数", "sum"),
                ).sort_values("_年", ascending=False).reset_index(drop=True)
                yr_agg["年"] = yr_agg["_年"].map(lambda y: f"{y}年")
                yr_agg["転換率"] = yr_agg.apply(lambda r: f"{(r['売上件数']/r['アクセス計']*100):.2f}%" if r["アクセス計"] > 0 else "-", axis=1)
                yr_agg["月平均売上"] = (yr_agg["売上合計"] / yr_agg["収録月数"].replace(0, 1)).round().astype(int)
                render_universal_table(yr_agg[["年", "収録月数", "売上合計", "月平均売上", "売上個数", "アクセス計", "転換率"]], max_h=280)

            with yr_c2:
                ch_metric = st.radio(
                    "📈 年別重ねグラフ指標（1月〜12月を年度別に比較）",
                    ["売上合計", "売上個数", "アクセス人数", "転換率 (%)"],
                    horizontal=True,
                    key="rk_yoy_chart_metric",
                )
                try:
                    import matplotlib.pyplot as plt
                    fig_y, ax_y = plt.subplots(figsize=(7.6, 3.3), dpi=120)
                    y_list_all = sorted(mo_df["_年"].unique())
                    palette = ["#94a3b8", "#64748b", "#0ea5e9", "#f59e0b", "#bf0000", "#16a34a"]
                    col_k = "転換率_num" if ch_metric.startswith("転換率") else ch_metric
                    for yi_idx, y_val in enumerate(y_list_all):
                        sub_y = mo_df[mo_df["_年"] == y_val].sort_values("_月")
                        is_latest_y = (y_val == y_list_all[-1])
                        c_line = "#bf0000" if is_latest_y else ("#2563eb" if y_val == y_list_all[-1] - 1 else palette[yi_idx % len(palette)])
                        ax_y.plot(
                            sub_y["_月"],
                            sub_y[col_k],
                            marker="o",
                            linewidth=2.5 if is_latest_y else 1.7,
                            markersize=5.5 if is_latest_y else 4.2,
                            color=c_line,
                            label=f"{y_val}",
                        )
                    ax_y.set_xticks(range(1, 13))
                    ax_y.set_xticklabels([f"{m}M" for m in range(1, 13)], fontsize=8.5)
                    ax_y.set_title(f"Rakuten Monthly YoY Comparison ({col_k})", fontsize=10)
                    ax_y.grid(True, linestyle=":", alpha=0.5)
                    ax_y.legend(loc="best", fontsize=8.5, ncol=min(4, len(y_list_all)))
                    fig_y.tight_layout()
                    st.pyplot(fig_y, use_container_width=True)
                    plt.close(fig_y)
                except Exception as e:
                    st.warning(f"グラフ描画エラー: {e}")

            with st.expander(f"📋 月別 全履歴一覧（全 {len(mo_df)} ヶ月・前年同月比付き）", expanded=False):
                render_universal_table(
                    mo_df.iloc[::-1][["年月", "売上合計", "前年同月売上", "売上増減", "前年比", "売上個数", "アクセス人数", "転換率", "客単価", "稼働商品数"]].reset_index(drop=True),
                    max_h=380,
                )

        # 2) 商品別 比較期間 vs 対象期間 変動分析（下落原因自動タグ付き）
        st.markdown("---")
        if not cmp_scope_df.empty:
            st.markdown(f"##### ⚖️ 商品別 過去比較：{rk_cmp_label}  ➔  {rk_period_label}")
            _mk_v2 = "_item_key" if ("_item_key" in rk_scope_df.columns and "_item_key" in cmp_scope_df.columns) else "商品番号"
            c_m = rk_scope_df.groupby(_mk_v2, as_index=False, sort=False).agg(
                商品番号=("商品番号", "last"),
                商品名=("商品名", "last"),
                当期売上=("売上", "sum"),
                当期個数=("売上個数", "sum"),
                当期件数=("売上件数", "sum"),
                当期アクセス=("アクセス人数", "sum"),
                現在庫=("在庫数", "last"),
                当期欠品日=("在庫0日日数", "sum"),
            )
            c_m["当期CVR"] = (c_m["当期件数"] / c_m["当期アクセス"].replace(0, 1) * 100.0).where(c_m["当期アクセス"] > 0, 0.0).round(2)
            p_m = cmp_scope_df.groupby(_mk_v2, as_index=False, sort=False).agg(
                比較商品番号=("商品番号", "last"),
                比較商品名=("商品名", "last"),
                比較売上=("売上", "sum"),
                比較個数=("売上個数", "sum"),
                比較件数=("売上件数", "sum"),
                比較アクセス=("アクセス人数", "sum"),
            )
            p_m["比較CVR"] = (p_m["比較件数"] / p_m["比較アクセス"].replace(0, 1) * 100.0).where(p_m["比較アクセス"] > 0, 0.0).round(2)
            diff_m = pd.merge(c_m, p_m, on=_mk_v2, how="outer")
            diff_m["商品番号"] = diff_m["商品番号"].fillna(diff_m["比較商品番号"]).fillna("").astype(str)
            diff_m["商品名"] = diff_m["商品名"].fillna(diff_m["比較商品名"]).fillna("").astype(str).str.slice(0, 30)
            for nc in ("当期売上", "比較売上", "当期個数", "比較個数", "当期アクセス", "比較アクセス", "現在庫", "当期欠品日"):
                diff_m[nc] = diff_m[nc].fillna(0).round().astype(int)
            for fc in ("当期CVR", "比較CVR"):
                diff_m[fc] = diff_m[fc].fillna(0.0)
            diff_m["売上増減"] = diff_m["当期売上"] - diff_m["比較売上"]
            diff_m["個数増減"] = diff_m["当期個数"] - diff_m["比較個数"]
            diff_m["アクセス増減"] = diff_m["当期アクセス"] - diff_m["比較アクセス"]
            diff_m["前年比"] = diff_m.apply(lambda r: f"{(r['当期売上']/r['比較売上']*100):.0f}%" if r["比較売上"] > 0 else ("新規" if r["当期売上"] > 0 else "-"), axis=1)
            diff_m["転換率"] = diff_m.apply(lambda r: f"{r['比較CVR']:.1f}%→{r['当期CVR']:.1f}%", axis=1)
            diff_m["判定"] = diff_m.apply(_classify_rk_decline_driver, axis=1)

            cmp_sub_tab = st.radio(
                "変動ビュー",
                [
                    f"📉 売上ダウン（{int((diff_m['売上増減'] < 0).sum()):,}商品）",
                    f"📈 売上アップ（{int((diff_m['売上増減'] > 0).sum()):,}商品）",
                    f"🔴 比較期に売れて当期0（{int(((diff_m['比較売上'] > 0) & (diff_m['当期売上'] == 0)).sum()):,}商品）",
                    f"✨ 当期の新規ヒット（{int(((diff_m['比較売上'] == 0) & (diff_m['当期売上'] > 0)).sum()):,}商品）",
                ],
                horizontal=True,
                key="rk_cmp_sub_radio",
            )
            if cmp_sub_tab.startswith("📉"):
                v_cmp = diff_m[diff_m["売上増減"] < 0].sort_values("売上増減", ascending=True).head(100).reset_index(drop=True)
            elif cmp_sub_tab.startswith("📈"):
                v_cmp = diff_m[diff_m["売上増減"] > 0].sort_values("売上増減", ascending=False).head(100).reset_index(drop=True)
            elif cmp_sub_tab.startswith("🔴"):
                v_cmp = diff_m[(diff_m["比較売上"] > 0) & (diff_m["当期売上"] == 0)].sort_values("比較売上", ascending=False).head(100).reset_index(drop=True)
            else:
                v_cmp = diff_m[(diff_m["比較売上"] == 0) & (diff_m["当期売上"] > 0)].sort_values("当期売上", ascending=False).head(100).reset_index(drop=True)

            if not v_cmp.empty:
                v_cmp.insert(0, "順位", range(1, len(v_cmp) + 1))
                show_cmp_cols = ["順位", "判定", "商品番号", "商品名", "比較売上", "当期売上", "売上増減", "前年比", "比較アクセス", "当期アクセス", "アクセス増減", "転換率", "現在庫", "当期欠品日"]
                render_universal_table(v_cmp[show_cmp_cols], max_h=520)
            else:
                st.info("該当する商品がありません。")
        else:
            st.info(f"比較対象期間（{rk_cmp_label}）のデータがまだ登録されていません。上の「⚖️ 過去比較モード」から『直前同期間』または『比較期間を自由に指定』を選ぶと、登録済みの過去月同士を自由に比較できます。")

    # ==================== VIEW ③: 全商品ランキング ====================
    elif rk_sub_view.startswith("📊"):
        sc1, sc2, sc3 = st.columns([1.8, 1.4, 1.0])
        with sc1:
            all_s_opts = ["売上（高い順）", "売上個数（多い順）", "アクセス人数（多い順）", "転換率（高い順・アクセス10+）", "転換率（低い順・アクセス基準+）", "お気に入り登録（多い順）", "在庫0日日数（多い順）"]
            if has_cmp:
                all_s_opts.insert(3, "過去比 売上ダウン順")
                all_s_opts.insert(4, "過去比 売上アップ順")
            rk_all_sort = st.selectbox("🔃 並び替え項目", all_s_opts, key="rk_all_sort_sel")
        with sc2:
            rk_only_sold = st.radio("売上フィルタ", ["すべて", "売上1個以上のみ", "売上0個（未販売）のみ"], horizontal=True, key="rk_sold_flt_radio")
        with sc3:
            rk_all_lim = st.selectbox("表示件数", [50, 100, 200, 500, "全件"], index=1, key="rk_all_lim_sel")

        a_work = rk_diag_df.copy()
        if rk_only_sold == "売上1個以上のみ":
            a_work = a_work[a_work["売上個数"] > 0]
        elif rk_only_sold == "売上0個（未販売）のみ":
            a_work = a_work[a_work["売上個数"] == 0]

        if rk_all_sort == "売上（高い順）":
            a_work = a_work.sort_values(["売上", "売上個数"], ascending=[False, False])
        elif rk_all_sort == "売上個数（多い順）":
            a_work = a_work.sort_values(["売上個数", "売上"], ascending=[False, False])
        elif rk_all_sort == "アクセス人数（多い順）":
            a_work = a_work.sort_values(["アクセス人数", "売上"], ascending=[False, False])
        elif rk_all_sort == "過去比 売上ダウン順" and "売上増減" in a_work.columns:
            a_work = a_work.sort_values(["売上増減", "比較売上"], ascending=[True, False])
        elif rk_all_sort == "過去比 売上アップ順" and "売上増減" in a_work.columns:
            a_work = a_work.sort_values(["売上増減", "売上"], ascending=[False, False])
        elif rk_all_sort.startswith("転換率（高い順"):
            a_work = a_work[a_work["アクセス人数"] >= 10].sort_values(["転換率_num", "売上個数"], ascending=[False, False])
        elif rk_all_sort.startswith("転換率（低い順"):
            a_work = a_work[a_work["アクセス人数"] >= int(rk_min_acc)].sort_values(["転換率_num", "アクセス人数"], ascending=[True, False])
        elif rk_all_sort == "お気に入り登録（多い順）":
            a_work = a_work.sort_values(["お気に入り登録", "お気に入り累計"], ascending=[False, False])
        else:
            a_work = a_work.sort_values(["在庫0日日数", "アクセス人数"], ascending=[False, False])

        max_r_a = len(a_work) if rk_all_lim == "全件" else int(rk_all_lim)
        disp_a = _format_rk_display_table(a_work, max_rows=max_r_a)
        cols_all_tbl = [
            "順位", "自社区分", "商品番号", "商品名", "売上",
            *(["比較売上", "売上増減", "前年比"] if has_cmp else []),
            "売上個数", "売上件数", "客単価",
            "アクセス人数", *(["アクセス増減"] if has_cmp else []),
            "転換率", "お気に入り登録", "お気に入り累計", "滞在時間_秒", "直帰率",
            "評価", "在庫数", "在庫0日", "診断区分",
        ]
        render_universal_table(disp_a[[c for c in cols_all_tbl if c in disp_a.columns]], max_h=600)

    # ==================== VIEW ④: 4象限マトリクス（アクセス × 転換率） ====================
    elif rk_sub_view.startswith("🎯"):
        st.caption(
            f"💡 **右下の赤いエリア（アクセス{int(rk_min_acc)}人以上 × 転換率{rk_low_cvr:.1f}%未満）** が『見られているのに売れていない最優先改善ゾーン』、"
            f"**左上の青いエリア（アクセス少 × 転換率{rk_high_cvr:.1f}%以上）** が『RPP・SEOで露出を増やせば即伸びる宝の山ゾーン』です。"
        )
        m_df = rk_diag_df[rk_diag_df["アクセス人数"] >= 10].copy()
        if m_df.empty:
            st.info("アクセス10人以上の商品が該当しません。")
        else:
            mc1, mc2 = st.columns([2.2, 1.3])
            with mc1:
                try:
                    import matplotlib.pyplot as plt
                    fig, ax = plt.subplots(figsize=(8.6, 4.9), dpi=120)
                    color_map_q = {1: "#dc2626", 2: "#ea580c", 3: "#2563eb", 5: "#16a34a", 4: "#94a3b8", 7: "#64748b"}
                    lbl_map_q = {1: "Stockout", 2: "HighAccess_LowCVR", 3: "HighCVR_LowAccess", 5: "Ace", 4: "ZeroSold", 7: "Normal"}
                    for p_code in [4, 7, 5, 3, 2, 1]:
                        sub_p = m_df[m_df["_prio"] == p_code]
                        if sub_p.empty:
                            continue
                        sizes = (sub_p["売上"].clip(lower=1000) / max(1200.0, 1200.0 * rk_loaded_months)).clip(lower=22, upper=260)
                        ax.scatter(
                            sub_p["アクセス人数"],
                            sub_p["転換率_num"].clip(upper=35.0),
                            s=sizes,
                            c=color_map_q.get(p_code, "#64748b"),
                            alpha=0.72,
                            edgecolors="#ffffff",
                            linewidths=0.6,
                            label=f"{lbl_map_q.get(p_code, str(p_code))} ({len(sub_p)})",
                        )
                    ax.axvline(float(rk_min_acc), color="#dc2626", linestyle="--", linewidth=1.1, alpha=0.8)
                    ax.axhline(float(rk_low_cvr), color="#ea580c", linestyle="--", linewidth=1.1, alpha=0.8)
                    ax.axhline(float(rk_high_cvr), color="#2563eb", linestyle=":", linewidth=1.0, alpha=0.7)
                    ax.set_xscale("log")
                    ax.set_xlabel("Access Users (log scale)")
                    ax.set_ylabel("CVR (%) [capped at 35%]")
                    ax.set_title(f"Rakuten Access vs CVR Matrix ({rk_ym_start} - {rk_ym_end})")
                    ax.grid(True, linestyle=":", alpha=0.45)
                    ax.legend(loc="upper right", fontsize=8, framealpha=0.9)

                    ann_df = pd.concat([
                        m_df[m_df["_prio"] == 2].nlargest(5, "アクセス人数"),
                        m_df.nlargest(4, "売上"),
                    ]).drop_duplicates(subset=["商品番号"])
                    for ar in ann_df.itertuples(index=False):
                        ax.annotate(
                            str(ar.商品番号)[:14],
                            (float(ar.アクセス人数), min(35.0, float(ar.転換率_num))),
                            fontsize=7.5,
                            xytext=(4, 3),
                            textcoords="offset points",
                            color="#0f172a",
                        )
                    fig.tight_layout()
                    st.pyplot(fig, use_container_width=True)
                    plt.close(fig)
                except Exception as e:
                    st.warning(f"グラフ描画エラー: {e}")

            with mc2:
                st.markdown("##### 🔎 4象限の読み方＆重点対象")
                q1_cnt = len(m_df[(m_df["アクセス人数"] >= int(rk_min_acc)) & (m_df["転換率_num"] >= float(rk_low_cvr))])
                q2_cnt = len(m_df[(m_df["アクセス人数"] >= int(rk_min_acc)) & (m_df["転換率_num"] < float(rk_low_cvr))])
                q3_cnt = len(m_df[(m_df["アクセス人数"] < int(rk_min_acc)) & (m_df["転換率_num"] >= float(rk_high_cvr)) & (m_df["売上個数"] >= 2)])
                q4_cnt = len(m_df[(m_df["アクセス人数"] < int(rk_min_acc)) & (m_df["転換率_num"] < float(rk_low_cvr))])
                st.markdown(f"""
                <div style="font-size:12.5px; line-height:1.65;">
                  <div style="background:#f0fdf4; border-left:4px solid #16a34a; padding:6px 9px; border-radius:4px; margin-bottom:6px;">
                    <b>🌟 右上：主力エース（{q1_cnt}商品）</b><br>高アクセス×高転換。欠品厳禁・セット売り強化。
                  </div>
                  <div style="background:#fff5f5; border-left:4px solid #dc2626; padding:6px 9px; border-radius:4px; margin-bottom:6px;">
                    <b>🔥 右下：ページ/価格改善（{q2_cnt}商品）</b><br>見られているのに買われていない。<b>最優先でサムネ・価格・送料・レビュー改善</b>。
                  </div>
                  <div style="background:#eff6ff; border-left:4px solid #2563eb; padding:6px 9px; border-radius:4px; margin-bottom:6px;">
                    <b>💎 左上：露出強化で即伸び（{q3_cnt}商品）</b><br>見られれば売れる商品。<b>RPP広告・キーワード追加</b>で売上直結。
                  </div>
                  <div style="background:#f8fafc; border-left:4px solid #64748b; padding:6px 9px; border-radius:4px;">
                    <b>🧊 左下：埋没・整理候補（{q4_cnt}商品）</b><br>アクセスも転換も低い。注力品だけSEOテコ入れ。
                  </div>
                </div>
                """, unsafe_allow_html=True)

    # ==================== VIEW ⑤: ジャンル・ブランド別集計 ====================
    else:
        g_col1, g_col2 = st.columns(2)
        with g_col1:
            st.markdown("##### 🗂️ 親ジャンル別 実績・転換率")
            g_agg = rk_diag_df.groupby("親ジャンル", as_index=False).agg(
                商品数=("商品番号", "count"),
                売上合計=("売上", "sum"),
                売上個数=("売上個数", "sum"),
                売上件数=("売上件数", "sum"),
                アクセス計=("アクセス人数", "sum"),
                要改善件数=("_prio", lambda s: int(s.isin([1, 2]).sum())),
            ).sort_values("売上合計", ascending=False).reset_index(drop=True)
            if has_cmp and not cmp_scope_df.empty:
                g_cmp = cmp_scope_df.groupby("親ジャンル")["売上"].sum().to_dict()
                g_agg["比較売上"] = g_agg["親ジャンル"].map(lambda k: int(g_cmp.get(k, 0)))
                g_agg["前年比"] = g_agg.apply(lambda r: f"{(r['売上合計']/r['比較売上']*100):.0f}%" if r["比較売上"] > 0 else "-", axis=1)
            g_agg["転換率"] = g_agg.apply(lambda r: f"{(r['売上件数']/r['アクセス計']*100):.2f}%" if r["アクセス計"] > 0 else "-", axis=1)
            g_agg["構成比"] = g_agg["売上合計"].map(lambda x: f"{(x/tot_rk_sales*100):.1f}%" if tot_rk_sales > 0 else "0.0%")
            g_cols_show = ["親ジャンル", "商品数", "売上合計", *(["前年比"] if has_cmp else []), "構成比", "売上個数", "アクセス計", "転換率", "要改善件数"]
            render_universal_table(g_agg[[c for c in g_cols_show if c in g_agg.columns]], max_h=480)
        with g_col2:
            st.markdown("##### 🏷️ 自社(SK) vs 品番接頭辞別 実績・転換率")
            b_agg = rk_diag_df.groupby(["自社区分", "ブランド接頭辞"], as_index=False).agg(
                商品数=("商品番号", "count"),
                売上合計=("売上", "sum"),
                売上個数=("売上個数", "sum"),
                売上件数=("売上件数", "sum"),
                アクセス計=("アクセス人数", "sum"),
                要改善件数=("_prio", lambda s: int(s.isin([1, 2]).sum())),
            ).sort_values("売上合計", ascending=False).reset_index(drop=True)
            if has_cmp and not cmp_scope_df.empty:
                b_cmp = cmp_scope_df.groupby("ブランド接頭辞")["売上"].sum().to_dict()
                b_agg["比較売上"] = b_agg["ブランド接頭辞"].map(lambda k: int(b_cmp.get(k, 0)))
                b_agg["前年比"] = b_agg.apply(lambda r: f"{(r['売上合計']/r['比較売上']*100):.0f}%" if r["比較売上"] > 0 else "-", axis=1)
            b_agg["転換率"] = b_agg.apply(lambda r: f"{(r['売上件数']/r['アクセス計']*100):.2f}%" if r["アクセス計"] > 0 else "-", axis=1)
            b_agg["構成比"] = b_agg["売上合計"].map(lambda x: f"{(x/tot_rk_sales*100):.1f}%" if tot_rk_sales > 0 else "0.0%")
            b_cols_show = ["自社区分", "ブランド接頭辞", "商品数", "売上合計", *(["前年比"] if has_cmp else []), "構成比", "売上個数", "アクセス計", "転換率", "要改善件数"]
            render_universal_table(b_agg[[c for c in b_cols_show if c in b_agg.columns]], max_h=480)

    st.stop()
