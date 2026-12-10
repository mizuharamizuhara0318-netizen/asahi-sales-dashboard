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
    _is_amazon_ad_csv_name,
    _now_jst_safe,
)
from exports.excel_export import generate_excel_bytes


def _parse_gdrive_mtime_ts(mtime_str):
    if not mtime_str:
        return None
    try:
        s = str(mtime_str).strip().replace("Z", "+00:00")
        return datetime.fromisoformat(s).timestamp()
    except Exception:
        return None


def _sync_amazon_ad_csvs_from_gdrive(ctx, force=False, min_interval_sec=90):
    IS_STAFF_ROLE = bool(ctx.get('IS_STAFF_ROLE', False))
    GDRIVE_SYNC_DIR = ctx['GDRIVE_SYNC_DIR']
    BASE_SHARE = ctx['BASE_SHARE']
    get_gdrive_service_and_folder = ctx['get_gdrive_service_and_folder']
    """Amazon広告画面専用の超軽量・自動Googleドライブ同期（アマゾン売上・広告済み・アマゾン広告を自動巡回し、古いキャッシュを完全削除）"""
    now_ts = time.time()
    last_ts = float(st.session_state.get("_amz_ad_autosync_ts", 0.0))
    if not force and (now_ts - last_ts) < min_interval_sec:
        return False

    if IS_STAFF_ROLE and (not force):
        _has_cached_ad = any(
            os.path.isfile(p) and _is_amazon_ad_csv_name(p)
            for p in glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*"))
        )
        if _has_cached_ad:
            st.session_state["_amz_ad_autosync_ts"] = now_ts
            st.session_state["_amz_ad_autosync_msg"] = "⚡ スタッフモード（キャッシュ表示中／最新化は右の取得ボタンから）"
            return False

    # 社内PC（Gドライブ直結環境）ではローカルGドライブを直接読むため通信不要
    if os.path.exists(os.path.join(BASE_SHARE, "アマゾン売上")) or os.path.exists(os.path.join(BASE_SHARE, "アマゾン広告")):
        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_amz_ad_autosync_msg"] = f"💻 ローカルGドライブ直結読込（{_now_jst_safe().strftime('%H:%M:%S')}）"
        return False

    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id:
        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_amz_ad_autosync_msg"] = "⚠️ Googleドライブ未接続（ローカルキャッシュのみ表示）"
        return False

    try:
        from googleapiclient.http import MediaIoBaseDownload
        os.makedirs(GDRIVE_SYNC_DIR, exist_ok=True)
        ad_meta_path = os.path.join(GDRIVE_SYNC_DIR, "_ad_sync_meta.json")
        ad_meta = {}
        if os.path.exists(ad_meta_path):
            try:
                with open(ad_meta_path, "r", encoding="utf-8") as fm:
                    ad_meta = json.load(fm)
            except Exception:
                ad_meta = {}

        def _list_all_children(pfid):
            out = []
            ptok = None
            while True:
                kw = dict(
                    q=f"'{pfid}' in parents and trashed = false",
                    fields="nextPageToken, files(id, name, mimeType, modifiedTime, shortcutDetails)",
                    pageSize=300,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                )
                if ptok:
                    kw["pageToken"] = ptok
                res = service.files().list(**kw).execute()
                out.extend(res.get("files", []))
                ptok = res.get("nextPageToken")
                if not ptok:
                    break
            return out

        def _resolve_shortcut(item_obj):
            fid = item_obj["id"]
            mt = item_obj.get("mimeType", "")
            mod = item_obj.get("modifiedTime", "")
            nm = item_obj.get("name", "")
            if mt == "application/vnd.google-apps.shortcut":
                sc = item_obj.get("shortcutDetails") or {}
                tid = sc.get("targetId")
                if tid:
                    fid = tid
                    mt = sc.get("targetMimeType", mt)
                    try:
                        tm = service.files().get(
                            fileId=fid, fields="name, mimeType, modifiedTime", supportsAllDrives=True
                        ).execute()
                        mod = tm.get("modifiedTime", mod)
                        mt = tm.get("mimeType", mt)
                    except Exception:
                        pass
            return fid, nm, mt, mod

        def _dl_ad_file(fid, dst_path, is_gsheet=False, mod_str=""):
            if is_gsheet:
                req = service.files().export_media(
                    fileId=fid,
                    mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            else:
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
            fh = io.BytesIO()
            dl = MediaIoBaseDownload(fh, req)
            done = False
            while not done:
                _, done = dl.next_chunk()
            tmp_p = f"{dst_path}.{os.getpid()}.tmp"
            with open(tmp_p, "wb") as f_o:
                f_o.write(fh.getvalue())
            os.replace(tmp_p, dst_path)
            ts_v = _parse_gdrive_mtime_ts(mod_str)
            if ts_v:
                try:
                    os.utime(dst_path, (ts_v, ts_v))
                except Exception:
                    pass

        def _is_candidate_ad_file(name_s, mime_s, in_ad_folder):
            low = str(name_s or "").lower()
            m_low = str(mime_s or "").lower()
            is_ch_named = any(k in low for k in ("ベンダー", "セラー", "vendor", "seller"))
            is_ad_named = _is_amazon_ad_csv_name(name_s) or (in_ad_folder and is_ch_named)
            if not is_ad_named:
                return False, False, name_s
            is_gsheet = (m_low == "application/vnd.google-apps.spreadsheet")
            if low.endswith(".csv") or ("csv" in m_low):
                out_nm = name_s if low.endswith(".csv") else f"{name_s}.csv"
                return True, False, out_nm
            if low.endswith((".xlsx", ".xls")) or is_gsheet:
                out_nm = name_s if low.endswith((".xlsx", ".xls")) else f"{name_s}.xlsx"
                return True, is_gsheet, out_nm
            # 拡張子なしで「広告」と付いているテキスト/バイナリもCSVとして試す
            if in_ad_folder and is_ch_named and ("text/" in m_low or "octet-stream" in m_low or "excel" in m_low):
                return True, False, f"{name_s}.csv"
            return False, False, name_s

        keep_ad_names = set()
        found_diag = []
        changed_cnt = 0

        def _walk_drive(pfid, folder_label="", in_ad_folder=False, depth=0):
            nonlocal changed_cnt
            if depth > 5:
                return
            for it in _list_all_children(pfid):
                fid, nm, mt, mod = _resolve_shortcut(it)
                if mt == "application/vnd.google-apps.folder":
                    # ルート直下(depth==0)は「アマゾン売上」「アマゾン広告」「広告」系フォルダのみ潜る
                    # ★高速化：日別(24フォルダ)・出荷・セラースプライト・バックアップ等の無関係フォルダには潜らない！
                    if any(skip_k in nm for skip_k in ("日別", "出荷", "セラースプライト", "_backups", "バックアップ")):
                        continue
                    if depth == 0:
                        if any(k in nm for k in ("アマゾン売上", "アマゾン広告", "広告")):
                            _walk_drive(fid, nm, in_ad_folder=("広告" in nm), depth=depth + 1)
                    else:
                        if in_ad_folder or ("広告" in nm) or re.match(r'^20\d{2}', nm):
                            _walk_drive(fid, nm, in_ad_folder=(in_ad_folder or ("広告" in nm)), depth=depth + 1)
                    continue

                ok_ad, is_gs, norm_nm = _is_candidate_ad_file(nm, mt, in_ad_folder)
                if not ok_ad:
                    continue

                # フォルダ名に「広告済」が含まれる場合は必ずファイル名に残す
                if "広告済" in str(folder_label) and "広告済" not in norm_nm:
                    save_nm = f"amz_ad_広告済み_{norm_nm}"
                elif norm_nm.startswith("amz_ad_"):
                    save_nm = norm_nm
                else:
                    save_nm = f"amz_ad_{norm_nm}"

                keep_ad_names.add(save_nm)
                found_diag.append(f"{folder_label or '直下'}/{nm}")
                dst_p = os.path.join(GDRIVE_SYNC_DIR, save_nm)
                meta_key = f"{fid}|{save_nm}"
                if force or (not os.path.exists(dst_p)) or ad_meta.get(meta_key) != mod:
                    _dl_ad_file(fid, dst_p, is_gsheet=is_gs, mod_str=mod)
                    ad_meta[meta_key] = mod
                    changed_cnt += 1

        _walk_drive(folder_id, folder_label="", in_ad_folder=False, depth=0)

        # 古いキャッシュファイル（amz_ベンダー広告.csv / amz_セラー広告.csv 含む）を完全削除
        removed_cnt = 0
        for old_f in glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*")):
            if not os.path.isfile(old_f):
                continue
            bn = os.path.basename(old_f)
            if bn.lower().endswith((".csv", ".xlsx", ".xls")) and _is_amazon_ad_csv_name(bn) and bn not in keep_ad_names:
                try:
                    os.remove(old_f)
                    removed_cnt += 1
                except Exception:
                    pass

        with open(ad_meta_path, "w", encoding="utf-8") as fm:
            json.dump(ad_meta, fm, ensure_ascii=False, indent=2)

        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_gdrive_ad_diag"] = found_diag
        t_str = _now_jst_safe().strftime("%H:%M:%S")
        if found_diag:
            st.session_state["_amz_ad_autosync_msg"] = (
                f"☁️ 広告CSV自動同期OK（{t_str}）｜ドライブ検出 {len(found_diag)}件"
                f"（更新 {changed_cnt}件 / 旧キャッシュ掃除 {removed_cnt}件）：" + " / ".join(found_diag[:6])
            )
        else:
            st.session_state["_amz_ad_autosync_msg"] = f"⚠️ ドライブ同期完了（{t_str}）ですが広告CSVが0件でした（フォルダ名・共有権限を確認してください）"

        if changed_cnt > 0 or removed_cnt > 0:
            _load_amazon_ad_csv_cached.clear()
            return True
        return False
    except Exception as e:
        st.session_state["_amz_ad_autosync_ts"] = now_ts
        st.session_state["_amz_ad_autosync_msg"] = f"❌ 広告CSV自動同期エラー: {e}"
        return False


def _normalize_ad_fname_digits(text):
    """全角数字・全角スペース等を半角へ正規化する（例: １１月 -> 11月）"""
    trans = str.maketrans(
        "０１２３４５６７８９　－ー＿／",
        "0123456789 --_/"
    )
    return str(text or "").translate(trans)


def _parse_ad_ym_from_filename(fname, file_mtime=None, ref_dt=None):
    """広告CSVファイル名（例: 11月ベンダー広告.csv / １１月セラー広告.csv / 2026年12月...）から YYYY年MM月 と明示フラグを返す"""
    ref = ref_dt or _now_jst_safe()
    s_raw = str(fname or "")
    s = _normalize_ad_fname_digits(s_raw)
    bn = os.path.basename(s)
    is_archived = ("広告済" in s)

    # 1) 西暦＋月が明示されている場合（例: 2026年11月, 2026-11, 2026_11, 202611）
    m_full = re.search(r'(20\d{2})[年/\-_ ]*(1[0-2]|0?[1-9])(?:月|(?!\d))', bn)
    if m_full:
        return f"{int(m_full.group(1))}年{int(m_full.group(2)):02d}月", True

    # 2) 月が明示されている場合（例: 11月ベンダー広告.csv, １２月セラー広告.csv, 11ベンダー広告.csv, 広告済み_11月...）
    m_mon = re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*月', bn)
    if not m_mon:
        m_mon = re.search(r'(?:^|[_\-/ ])(1[0-2]|0?[1-9])[_\- ]*(?:ベンダー|セラー|vendor|seller)', bn, re.IGNORECASE)
    if m_mon:
        mon = int(m_mon.group(1))
        file_dt = (datetime.utcfromtimestamp(file_mtime) + timedelta(hours=9)) if (file_mtime and file_mtime > 0) else ref
        ref_abs = ref.year * 12 + ref.month
        cands = []
        for y in (ref.year - 1, ref.year, ref.year + 1):
            diff = (y * 12 + mon) - ref_abs
            if -11 <= diff <= 1:
                cands.append((y, diff))
        if len(cands) == 1:
            return f"{cands[0][0]}年{mon:02d}月", True
        elif len(cands) >= 2:
            if is_archived or (ref - file_dt).days > 30:
                chosen_y = min(c[0] for c in cands)
            else:
                chosen_y = max(c[0] for c in cands)
            return f"{chosen_y}年{mon:02d}月", True
        return f"{ref.year}年{mon:02d}月", True

    # 3) 月名がない旧ファイル名（ベンダー広告.csv 等）は更新日時の月を仮採用（explicit=False）
    file_dt = (datetime.utcfromtimestamp(file_mtime) + timedelta(hours=9)) if (file_mtime and file_mtime > 0) else ref
    return f"{file_dt.year}年{file_dt.month:02d}月", False


def _ym_to_abs_month(ym_str):
    m = re.search(r'(20\d{2})年(1[0-2]|0?[1-9])月', str(ym_str or ""))
    if not m:
        return None
    return int(m.group(1)) * 12 + int(m.group(2))


def _discover_monthly_amazon_ad_csvs(ctx, keep_months=12, return_diag=False):
    BASE_SHARE = ctx['BASE_SHARE']
    GDRIVE_SYNC_DIR = ctx['GDRIVE_SYNC_DIR']
    BASE_DIR = ctx['BASE_DIR']
    """進行中フォルダ・広告済みフォルダ（再帰検索）・Googleドライブ同期キャッシュから直近1年分の月別広告CSVを自動検出する"""
    found_files = []  # list of (fp, dir_archived, src_priority)
    seen_realpaths = set()

    def _add_candidate(fp, dir_arch, prio):
        if not os.path.isfile(fp):
            return
        rp = os.path.abspath(fp)
        if rp in seen_realpaths:
            return
        seen_realpaths.add(rp)
        found_files.append((fp, dir_arch, prio))

    # 1) ローカル共有フォルダ（G:\マイドライブ\売上ダッシュボード\アマゾン売上・アマゾン広告配下は再帰走査）
    for root_ad_dir, base_prio in [
        (os.path.join(BASE_SHARE, "アマゾン売上"), 3),
        (os.path.join(BASE_SHARE, "アマゾン広告"), 3),
    ]:
        if root_ad_dir and os.path.exists(root_ad_dir):
            try:
                for cur_r, _, files_in_r in os.walk(root_ad_dir):
                    dir_is_arch = ("広告済" in cur_r)
                    for fn in files_in_r:
                        if not fn.lower().endswith((".csv", ".xlsx")):
                            continue
                        fp = os.path.join(cur_r, fn)
                        if _is_amazon_ad_csv_name(fp) or dir_is_arch:
                            _add_candidate(fp, dir_is_arch, base_prio)
            except Exception:
                pass

    # 2) BASE_SHARE直下・GDRIVE_SYNC_DIR・BASE_DIR
    for flat_dir, prio in [
        (BASE_SHARE, 2),
        (GDRIVE_SYNC_DIR, 2),
        (BASE_DIR, 1),
    ]:
        if not flat_dir or not os.path.exists(flat_dir):
            continue
        try:
            for fn in os.listdir(flat_dir):
                if not fn.lower().endswith((".csv", ".xlsx")):
                    continue
                fp = os.path.join(flat_dir, fn)
                if _is_amazon_ad_csv_name(fp):
                    _add_candidate(fp, ("広告済" in fn), prio)
        except Exception:
            continue

    raw_recs = []
    for fp, dir_arch, prio in found_files:
        fn = os.path.basename(fp)
        fn_low = fn.lower()
        if "ベンダー" in fn or "vendor" in fn_low:
            ch = "ベンダー"
        elif "セラー" in fn or "seller" in fn_low:
            ch = "セラー"
        else:
            continue
        mt = os.path.getmtime(fp)
        is_arch = dir_arch or ("広告済" in fn) or ("広告済" in fp)
        ym, has_explicit = _parse_ad_ym_from_filename(fp, file_mtime=mt)
        raw_recs.append({
            "path": fp,
            "mtime": mt,
            "name": fn,
            "folder": os.path.basename(os.path.dirname(fp)),
            "ch": ch,
            "ym": ym,
            "archived": is_arch,
            "explicit": has_explicit,
            "prio": prio,
        })

    # ★重要：月名付きファイル（例: 11月ベンダー広告.csv / 12月ベンダー広告.csv）が1件でもあるチャネルでは、
    # 旧ファイル名（月名なしの ベンダー広告.csv / amz_ad_ベンダー広告.csv）が更新日時で「12月」に誤混入するのを完全防止する
    has_explicit_ch = {r["ch"] for r in raw_recs if r["explicit"]}

    monthly_map = {}
    diag_rows = []

    for cand in raw_recs:
        ch = cand["ch"]
        ym = cand["ym"]
        if (not cand["explicit"]) and (ch in has_explicit_ch):
            diag_rows.append({
                "状態": "⏭️ 除外(月名なし旧ファイル)",
                "判定月度": ym,
                "チャネル": ch,
                "区分": "📦 広告済み" if cand["archived"] else "🔥 進行中",
                "ファイル名": cand["name"],
                "フォルダ": cand["folder"],
            })
            continue

        entry = monthly_map.setdefault(ym, {"ベンダー": None, "セラー": None, "archived": False})
        if cand["archived"]:
            entry["archived"] = True

        cur = entry[ch]
        if cur is None:
            entry[ch] = cand
        else:
            # 1) 月名明示優先 2) ローカル共有フォルダ(prio=3)優先 3) 更新日時が新しい方優先
            cand_rank = (1 if cand["explicit"] else 0, cand["prio"], cand["mtime"])
            cur_rank = (1 if cur["explicit"] else 0, cur["prio"], cur["mtime"])
            if cand_rank > cur_rank:
                entry[ch] = cand

    # 1年（直近12ヶ月）を超える古い月は自動除外
    if monthly_map and keep_months and keep_months > 0:
        now_abs = _now_jst_safe().year * 12 + _now_jst_safe().month
        valid_abs_list = [a for ym in monthly_map.keys() for a in [_ym_to_abs_month(ym)] if a is not None]
        max_abs = max(valid_abs_list + [now_abs]) if valid_abs_list else now_abs
        min_keep_abs = max_abs - (keep_months - 1)
        monthly_map = {
            ym: info for ym, info in monthly_map.items()
            if (_ym_to_abs_month(ym) is None) or (_ym_to_abs_month(ym) >= min_keep_abs)
        }

    ordered_yms = sorted(monthly_map.keys(), reverse=True)
    ordered_map = {ym: monthly_map[ym] for ym in ordered_yms}

    if return_diag:
        adopted_paths = set()
        for ym_k, info_k in ordered_map.items():
            for ch_k in ("ベンダー", "セラー"):
                rc = info_k.get(ch_k)
                if rc:
                    adopted_paths.add(rc["path"])
                    diag_rows.append({
                        "状態": "✅ 採用中",
                        "判定月度": ym_k,
                        "チャネル": ch_k,
                        "区分": "📦 広告済み" if rc["archived"] else "🔥 進行中",
                        "ファイル名": rc["name"],
                        "フォルダ": rc["folder"],
                    })
        for cand in raw_recs:
            if cand["path"] not in adopted_paths and not ((not cand["explicit"]) and (cand["ch"] in has_explicit_ch)):
                diag_rows.append({
                    "状態": "⚪ 重複/対象外",
                    "判定月度": cand["ym"],
                    "チャネル": cand["ch"],
                    "区分": "📦 広告済み" if cand["archived"] else "🔥 進行中",
                    "ファイル名": cand["name"],
                    "フォルダ": cand["folder"],
                })
        return ordered_map, diag_rows
    return ordered_map


def _find_amazon_ad_csvs(ctx):
    """後方互換ヘルパー：最新月のベンダー／セラー広告CSVを返す"""
    m_map = _discover_monthly_amazon_ad_csvs(ctx, keep_months=12)
    if not m_map:
        return (None, 0.0), (None, 0.0)
    latest_info = next(iter(m_map.values()))
    v_rec = latest_info.get("ベンダー")
    s_rec = latest_info.get("セラー")
    return (
        (v_rec["path"], v_rec["mtime"]) if v_rec else (None, 0.0),
        (s_rec["path"], s_rec["mtime"]) if s_rec else (None, 0.0),
    )


def _extract_sku_from_ad_campaign(name):
    s = str(name or "").strip()
    if not s:
        return ""
    trans = str.maketrans(
        "ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ０１２３４５６７８９－ー＿",
        "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789---"
    )
    s_u = s.translate(trans).upper()
    for pat in (
        r'\b([A-Z]{2,5}-[0-9]{2,5}[A-Z0-9-]*)\b',
        r'([A-Z]{2,5}-[0-9]{2,5}[A-Z0-9]*)',
        r'([A-Z]{2,5}[0-9]{2,5}-[A-Z0-9]+)',
    ):
        m = re.search(pat, s_u)
        if m:
            return m.group(1).rstrip("-")
    return ""


def _lookup_sku_in_map(sku, target_map):
    """完全一致を最優先し、色違い親品番（例: ADC-07 -> ADC-07BK）の場合は前方一致で補完する"""
    if not sku or not target_map:
        return None, False
    if sku in target_map:
        return target_map[sku], True
    # 前方一致フォールバック（色違いバリエーション平均／先頭）
    matches = [v for k, v in target_map.items() if str(k).startswith(sku) and len(str(k)) > len(sku)]
    if matches:
        if all(isinstance(v, (int, float)) for v in matches):
            return float(sum(matches) / len(matches)), False
        return matches[0], False
    return None, False


@st.cache_data(show_spinner=False, max_entries=24)
def _load_amazon_ad_csv_cached(file_path, file_mtime, channel_label):
    if not file_path or not os.path.exists(file_path):
        return pd.DataFrame()
    raw_df = None
    if str(file_path).lower().endswith((".xlsx", ".xls")):
        try:
            raw_df = pd.read_excel(file_path)
        except Exception:
            raw_df = None
    else:
        for enc in ("utf-8-sig", "utf-8", "cp932", "shift_jis"):
            try:
                raw_df = pd.read_csv(file_path, encoding=enc, encoding_errors="replace", low_memory=False)
                if raw_df is not None and not raw_df.empty:
                    break
            except Exception:
                continue
    if raw_df is None or raw_df.empty:
        return pd.DataFrame()

    cols = list(raw_df.columns)
    c_state = next((c for c in cols if str(c).strip() == "状態"), None)
    c_name = next((c for c in cols if "キャンペーン名" in str(c)), cols[0])
    c_cid = next((c for c in cols if "キャンペーンID" in str(c)), None)
    c_status = next((c for c in cols if "ステータス" in str(c)), None)
    c_type = next((c for c in cols if "タイプ" in str(c)), None)
    c_target = next((c for c in cols if "ターゲティング" in str(c)), None)
    c_start = next((c for c in cols if "開始日" in str(c)), None)
    c_budget = next((c for c in cols if str(c).strip() == "キャンペーン予算額"), None) or next((c for c in cols if "予算額" in str(c)), None)
    c_spend = next((c for c in cols if str(c).strip() == "合計費用"), None) or next((c for c in cols if "費用" in str(c)), None)
    c_sales = next((c for c in cols if str(c).strip() == "売上"), None) or next((c for c in cols if "売上" in str(c)), None)
    c_orders = next((c for c in cols if "購入数" in str(c) or "注文" in str(c)), None)
    c_clicks = next((c for c in cols if "クリック数" in str(c)), None)
    c_ctr = next((c for c in cols if str(c).strip() == "CTR"), None)
    c_cpc = next((c for c in cols if str(c).strip() == "CPC"), None) or next((c for c in cols if "CPC" in str(c)), None)
    c_roas = next((c for c in cols if str(c).strip() == "ROAS"), None)
    c_imp_share = next((c for c in cols if "インプレッションシェア" in str(c)), None)

    out_rows = []
    for _, r in raw_df.iterrows():
        cname = str(r.get(c_name, "") or "").strip()
        if not cname or cname.lower() in ("nan", "total", "合計"):
            continue
        spend = clean_num(r.get(c_spend, 0)) if c_spend else 0.0
        sales = clean_num(r.get(c_sales, 0)) if c_sales else 0.0
        budget = clean_num(r.get(c_budget, 0)) if c_budget else 0.0
        orders = int(round(clean_num(r.get(c_orders, 0)))) if c_orders else 0
        clicks = int(round(clean_num(r.get(c_clicks, 0)))) if c_clicks else 0
        ctr_raw = clean_num(r.get(c_ctr, 0)) if c_ctr else 0.0
        ctr_pct = (ctr_raw * 100.0) if (0 < ctr_raw <= 1.0) else ctr_raw
        cpc_val = clean_num(r.get(c_cpc, 0)) if c_cpc else (spend / clicks if clicks > 0 else 0.0)
        roas_csv = clean_num(r.get(c_roas, 0)) if c_roas else 0.0
        imp_s = str(r.get(c_imp_share, "") or "").strip() if c_imp_share else ""
        if imp_s.lower() == "nan":
            imp_s = ""

        out_rows.append({
            "チャネル": channel_label,
            "状態": str(r.get(c_state, "") or "").strip() if c_state else "",
            "ステータス": str(r.get(c_status, "") or "").strip() if c_status else "",
            "ターゲティング": str(r.get(c_target, "") or "").strip() if c_target else "",
            "タイプ": str(r.get(c_type, "") or "").strip() if c_type else "",
            "開始日": str(r.get(c_start, "") or "").strip() if c_start else "",
            "キャンペーンID": str(r.get(c_cid, "") or "").strip() if c_cid else "",
            "キャンペーン名": cname,
            "商品コード": _extract_sku_from_ad_campaign(cname),
            "日予算": int(round(budget)),
            "広告費用": int(round(spend)),
            "広告売上": int(round(sales)),
            "購入数": orders,
            "クリック数": clicks,
            "CTR_pct": round(ctr_pct, 2),
            "CPC": round(cpc_val, 1),
            "ROAS_csv": round(roas_csv, 2),
            "検索上部IS": imp_s,
        })
    return pd.DataFrame(out_rows)


@st.cache_data(show_spinner=False, max_entries=1)
def _build_amazon_hist_price_maps(df_len, sig, _df=None):
    """売上DBからベンダー／セラー別の実績平均単価をキャッシュ算出"""
    v_map, s_map = {}, {}
    if _df is None or _df.empty or "得意先名" not in _df.columns or "商品コード" not in _df.columns:
        return v_map, s_map
    sub_pos = _df[(_df["数量"] > 0) & (_df["金額"] > 0)]
    if sub_pos.empty:
        return v_map, s_map
    v_sub = sub_pos[sub_pos["得意先名"].str.contains("アマゾンベンダー", na=False)]
    if not v_sub.empty:
        v_agg = v_sub.groupby("商品コード").agg(a=("金額", "sum"), q=("数量", "sum"))
        v_map = (v_agg["a"] / v_agg["q"]).to_dict()
    s_sub = sub_pos[sub_pos["得意先名"] == "アマゾンセラー"]
    if not s_sub.empty:
        s_agg = s_sub.groupby("商品コード").agg(a=("金額", "sum"), q=("数量", "sum"))
        s_map = (s_agg["a"] / s_agg["q"]).to_dict()
    return v_map, s_map


def _evaluate_amazon_ads_profitability(
    ads_df,
    cost_dict,
    min_price_dict,
    seller_prof_map,
    vendor_prof_map,
    hist_v_price_map,
    hist_s_price_map,
    default_vendor_margin_pct=30.0,
    default_seller_margin_pct=30.0,
    seller_fee_pct=25.0,
    star_roas_th=15.0,
    star_sales_th=30000,
    bleed_click_th=20,
):
    """各キャンペーンに原価マスタ・利益計算マスタを突合し、損益分岐ROAS・推定広告純利益・赤字判定を付与する"""
    if ads_df is None or ads_df.empty:
        return pd.DataFrame()

    rows = []
    for _, r in ads_df.iterrows():
        ch = r["チャネル"]
        sku = str(r["商品コード"] or "").strip()
        spend = float(r["広告費用"])
        sales = float(r["広告売上"])
        orders = int(r["購入数"])
        clicks = int(r["クリック数"])
        roas = (sales / spend) if spend > 0 else 0.0
        acos_pct = (spend / sales * 100.0) if sales > 0 else None
        cvr_pct = (orders / clicks * 100.0) if clicks > 0 else 0.0
        cpa = (spend / orders) if orders > 0 else None

        unit_cost = 0.0
        unit_profit = None
        eff_margin_pct = None
        cost_basis = "想定粗利率"

        c_val, _ = _lookup_sku_in_map(sku, cost_dict)
        if c_val is not None and float(c_val) > 0:
            unit_cost = float(c_val)

        if ch == "ベンダー":
            vp, _ = _lookup_sku_in_map(sku, vendor_prof_map)
            if isinstance(vp, dict) and vp.get("unit_profit", 0) > 0:
                unit_profit = float(vp["unit_profit"])
                if vp.get("cost", 0) > 0:
                    unit_cost = float(vp["cost"])
                cost_basis = "利益計算マスタ(V)"
            elif unit_cost > 0:
                hv_p, _ = _lookup_sku_in_map(sku, hist_v_price_map)
                if hv_p is not None and float(hv_p) > unit_cost:
                    unit_profit = float(hv_p) - unit_cost
                    cost_basis = "原価+弥生ベンダー単価"
                else:
                    mp_v, _ = _lookup_sku_in_map(sku, min_price_dict)
                    if mp_v is not None and float(mp_v) > unit_cost:
                        unit_profit = float(mp_v) - unit_cost
                        cost_basis = "原価+最低下代"

            if unit_profit is not None and orders > 0 and sales > 0:
                est_gross_profit = unit_profit * orders
                eff_margin_pct = (est_gross_profit / sales) * 100.0
            else:
                # 売上0円または原価不明時は、単価が分かれば小売想定比、無ければデフォルト粗利率
                eff_margin_pct = float(default_vendor_margin_pct)
                est_gross_profit = sales * (eff_margin_pct / 100.0) if sales > 0 else 0.0
        else:
            # セラー広告
            sp, _ = _lookup_sku_in_map(sku, seller_prof_map)
            if isinstance(sp, dict) and sp.get("unit_profit", 0) > 0:
                unit_profit = float(sp["unit_profit"])
                m_raw = float(sp.get("margin_rate", 0) or 0)
                m_norm = (m_raw * 100.0) if (0 < m_raw <= 1.0) else m_raw
                cost_basis = "利益計算マスタ(S)"
                if orders > 0 and sales > 0:
                    est_gross_profit = unit_profit * orders
                    eff_margin_pct = (est_gross_profit / sales) * 100.0
                elif m_norm > 0:
                    eff_margin_pct = m_norm
                    est_gross_profit = 0.0
                else:
                    eff_margin_pct = float(default_seller_margin_pct)
                    est_gross_profit = 0.0
            elif unit_cost > 0:
                if orders > 0 and sales > 0:
                    aov_ex_tax = (sales / orders) / 1.10
                    unit_profit = aov_ex_tax * (1.0 - seller_fee_pct / 100.0) - unit_cost
                    est_gross_profit = unit_profit * orders
                    eff_margin_pct = (est_gross_profit / sales) * 100.0
                    cost_basis = f"原価+広告単価(手数料{int(seller_fee_pct)}%)"
                else:
                    hs_p, _ = _lookup_sku_in_map(sku, hist_s_price_map)
                    if hs_p is not None and float(hs_p) > 0:
                        unit_profit = float(hs_p) * (1.0 - seller_fee_pct / 100.0) - unit_cost
                        eff_margin_pct = (unit_profit / (float(hs_p) * 1.10)) * 100.0
                        cost_basis = f"原価+実績単価(手数料{int(seller_fee_pct)}%)"
                    else:
                        eff_margin_pct = float(default_seller_margin_pct)
                    est_gross_profit = 0.0
            else:
                eff_margin_pct = float(default_seller_margin_pct)
                est_gross_profit = sales * (eff_margin_pct / 100.0) if sales > 0 else 0.0

        # 損益分岐ROAS（粗利率<=0なら算出不可＝常に赤字）
        if eff_margin_pct is not None and eff_margin_pct > 0.5:
            be_roas = 100.0 / eff_margin_pct
        else:
            be_roas = None

        ad_net_profit = est_gross_profit - spend

        # 赤字・黒字・チャンス判定
        is_low_is = ("<5%" in str(r["検索上部IS"])) or (str(r["検索上部IS"]).strip() == "0")
        if spend <= 0:
            verdict = "⚪ 未消化(費用0)"
        elif sales <= 0:
            if clicks >= bleed_click_th or spend >= 300:
                verdict = "🚨 赤字(売上0円・要停止)"
            else:
                verdict = "⚠️ 様子見(売上0円・少額)"
        elif ad_net_profit < 0 or (be_roas is not None and roas < be_roas):
            verdict = "🚨 赤字(ROAS不足)"
        elif be_roas is not None and roas < (be_roas * 1.3):
            verdict = "⚠️ ギリギリ黒字(要注意)"
        elif roas >= star_roas_th and sales >= star_sales_th and is_low_is and r["状態"] == "有効":
            verdict = "🌟 増額チャンス"
        else:
            verdict = "✅ 黒字(良好)"

        if spend <= 0:
            roas_band = "0. 稼働なし(費用0円)"
        elif sales <= 0:
            roas_band = "1. 売上0円(赤字)"
        elif roas < 3.0:
            roas_band = "2. ROAS 3倍未満"
        elif roas < 5.0:
            roas_band = "3. ROAS 3〜5倍"
        elif roas < 10.0:
            roas_band = "4. ROAS 5〜10倍"
        else:
            roas_band = "5. ROAS 10倍以上"

        row_out = dict(r)
        row_out.update({
            "ROAS": round(roas, 2),
            "ROAS表示": f"{roas:.2f}倍" if spend > 0 else "-",
            "ACOS_数値": round(acos_pct, 1) if acos_pct is not None else None,
            "ACOS": f"{acos_pct:.1f}%" if acos_pct is not None else ("∞" if spend > 0 else "-"),
            "CVR": f"{cvr_pct:.1f}%" if clicks > 0 else "-",
            "CPA": int(round(cpa)) if cpa is not None else 0,
            "単価原価": int(round(unit_cost)),
            "1個粗利": int(round(unit_profit)) if unit_profit is not None else 0,
            "実効粗利率_数値": round(eff_margin_pct, 1) if eff_margin_pct is not None else 0.0,
            "実効粗利率": f"{eff_margin_pct:.1f}%" if eff_margin_pct is not None else "-",
            "損益分岐ROAS_数値": round(be_roas, 2) if be_roas is not None else 999.0,
            "損益分岐ROAS": f"{be_roas:.2f}倍" if be_roas is not None else "赤字原価",
            "推定粗利額": int(round(est_gross_profit)),
            "広告純利益": int(round(ad_net_profit)),
            "原価根拠": cost_basis,
            "判定": verdict,
            "ROAS帯": roas_band,
        })
        rows.append(row_out)

    return pd.DataFrame(rows)


AMAZON_AD_HISTORY_FILENAME = "amazon_ad_history.json"
AMAZON_AD_RETENTION_DAYS = 365
AMAZON_AD_RETENTION_MONTHS = 12


def _ad_campaign_key(row):
    ch = str(row.get("チャネル", "") or "").strip()
    cid = str(row.get("キャンペーンID", "") or "").strip()
    cname = str(row.get("キャンペーン名", "") or "").strip()
    return f"{ch}|{cid}" if cid else f"{ch}|{cname}"


def _compute_ad_dataset_hash(eval_df):
    import hashlib
    if eval_df is None or eval_df.empty:
        return ""
    recs = []
    for _, r in eval_df.iterrows():
        recs.append((
            _ad_campaign_key(r),
            str(r.get("状態", "")),
            int(r.get("広告費用", 0)),
            int(r.get("広告売上", 0)),
            int(r.get("購入数", 0)),
            int(r.get("クリック数", 0)),
        ))
    recs.sort()
    payload = json.dumps(recs, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()[:20]


def _build_ad_snapshot(eval_df, ym_label="", v_label="", s_label="", custom_label=""):
    now_dt = _now_jst_safe()
    ym_val = ym_label or now_dt.strftime("%Y年%m月")
    items = {}
    for _, r in eval_df.iterrows():
        k = _ad_campaign_key(r)
        clicks_i = int(r.get("クリック数", 0))
        orders_i = int(r.get("購入数", 0))
        spend_i = int(r.get("広告費用", 0))
        cvr_v = round((orders_i / clicks_i * 100.0), 2) if clicks_i > 0 else 0.0
        cpc_v = round((spend_i / clicks_i), 1) if clicks_i > 0 else 0.0
        items[k] = {
            "ch": str(r.get("チャネル", "")),
            "cid": str(r.get("キャンペーンID", "")),
            "name": str(r.get("キャンペーン名", "")),
            "sku": str(r.get("商品コード", "")),
            "state": str(r.get("状態", "")),
            "spend": spend_i,
            "sales": int(r.get("広告売上", 0)),
            "orders": orders_i,
            "clicks": clicks_i,
            "cpc": cpc_v,
            "cvr": cvr_v,
            "is_str": str(r.get("検索上部IS", "")),
            "roas": round(float(r.get("ROAS", 0.0)), 2),
            "be_roas": round(float(r.get("損益分岐ROAS_数値", 0.0)), 2),
            "net_profit": int(r.get("広告純利益", 0)),
            "verdict": str(r.get("判定", "")),
        }
    tot_sp = int(eval_df["広告費用"].sum())
    tot_sl = int(eval_df["広告売上"].sum())
    tot_clk = int(eval_df["クリック数"].sum())
    tot_ord = int(eval_df["購入数"].sum())
    v_sub = eval_df[eval_df["チャネル"] == "ベンダー"]
    s_sub = eval_df[eval_df["チャネル"] == "セラー"]
    v_sp, v_sl = int(v_sub["広告費用"].sum()), int(v_sub["広告売上"].sum())
    s_sp, s_sl = int(s_sub["広告費用"].sum()), int(s_sub["広告売上"].sum())
    return {
        "snapshot_id": now_dt.strftime("%Y%m%d_%H%M%S"),
        "ym": ym_val,
        "saved_ts": time.time(),
        "saved_at": custom_label or now_dt.strftime("%Y/%m/%d %H:%M"),
        "data_hash": _compute_ad_dataset_hash(eval_df),
        "sources": {"vendor": v_label, "seller": s_label},
        "summary": {
            "total_spend": tot_sp,
            "total_sales": tot_sl,
            "total_roas": round(tot_sl / tot_sp, 2) if tot_sp > 0 else 0.0,
            "total_clicks": tot_clk,
            "total_orders": tot_ord,
            "avg_cpc": round(tot_sp / tot_clk, 1) if tot_clk > 0 else 0.0,
            "avg_cvr": round(tot_ord / tot_clk * 100.0, 2) if tot_clk > 0 else 0.0,
            "vendor_spend": v_sp,
            "vendor_sales": v_sl,
            "vendor_roas": round(v_sl / v_sp, 2) if v_sp > 0 else 0.0,
            "seller_spend": s_sp,
            "seller_sales": s_sl,
            "seller_roas": round(s_sl / s_sp, 2) if s_sp > 0 else 0.0,
        },
        "items": items,
    }


def _prune_ad_history_1year(hist_list):
    """広告履歴を直近1年（365日・12ヶ月）以内に自動整理し、過去月は月末確定版へ圧縮して軽量に保つ"""
    if not isinstance(hist_list, list):
        return []
    now_ts = time.time()
    cutoff_ts = now_ts - (AMAZON_AD_RETENTION_DAYS * 86400)
    now_abs = _now_jst_safe().year * 12 + _now_jst_safe().month
    min_abs = now_abs - (AMAZON_AD_RETENTION_MONTHS - 1)

    valid = []
    for h in hist_list:
        if not isinstance(h, dict):
            continue
        ts_v = h.get("saved_ts")
        if ts_v is None:
            try:
                dt_p = datetime.strptime(str(h.get("saved_at", ""))[:16], "%Y/%m/%d %H:%M")
                ts_v = (dt_p - timedelta(hours=9)).timestamp()
            except Exception:
                ts_v = now_ts
        if float(ts_v) < cutoff_ts:
            continue
        ym_s = str(h.get("ym", "") or "")
        ym_abs = _ym_to_abs_month(ym_s)
        if ym_abs is not None and ym_abs < min_abs:
            continue
        valid.append(h)

    if not valid:
        return []

    # 最新月（進行中）は直近20回の日々スナップショットを保持、過去月は各月最新2件までに圧縮
    yms_present = [str(h.get("ym", "") or "") for h in valid if h.get("ym")]
    latest_ym_in_hist = max(yms_present) if yms_present else ""
    per_ym_cnt = {}
    pruned = []
    for h in valid:
        ym_k = str(h.get("ym", "") or "legacy")
        cap = 20 if (ym_k == latest_ym_in_hist or ym_k == "legacy") else 2
        cur_c = per_ym_cnt.get(ym_k, 0)
        if cur_c < cap:
            pruned.append(h)
            per_ym_cnt[ym_k] = cur_c + 1
    return pruned[:45]


def load_amazon_ad_history(ctx, prefer_drive=False):
    SAVED_AMZ_AD_HIST_FILE = os.path.join(ctx['BASE_SHARE'], AMAZON_AD_HISTORY_FILENAME)
    LOCAL_AMZ_AD_HIST_FILE = os.path.join(ctx['BASE_DIR'], AMAZON_AD_HISTORY_FILENAME)
    GDRIVE_SYNC_DIR = ctx['GDRIVE_SYNC_DIR']
    _fetch_latest_json_from_gdrive = ctx['_fetch_latest_json_from_gdrive']
    _load_newest_json_from_paths = ctx['_load_newest_json_from_paths']
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive(AMAZON_AD_HISTORY_FILENAME, list)
        if remote is not None:
            return _prune_ad_history_1year(remote)
    data = _load_newest_json_from_paths(
        [
            SAVED_AMZ_AD_HIST_FILE,
            LOCAL_AMZ_AD_HIST_FILE,
            os.path.join(GDRIVE_SYNC_DIR, AMAZON_AD_HISTORY_FILENAME),
        ],
        expected_type=list,
    )
    return _prune_ad_history_1year(data) if isinstance(data, list) else []


def save_amazon_ad_history(ctx, hist_list):
    SAVED_AMZ_AD_HIST_FILE = os.path.join(ctx['BASE_SHARE'], AMAZON_AD_HISTORY_FILENAME)
    LOCAL_AMZ_AD_HIST_FILE = os.path.join(ctx['BASE_DIR'], AMAZON_AD_HISTORY_FILENAME)
    _atomic_write_json = ctx['_atomic_write_json']
    _mirror_json_to_sync_cache = ctx['_mirror_json_to_sync_cache']
    upload_file_to_gdrive = ctx['upload_file_to_gdrive']
    trimmed = _prune_ad_history_1year(hist_list)
    target_f = SAVED_AMZ_AD_HIST_FILE if os.path.exists(os.path.dirname(SAVED_AMZ_AD_HIST_FILE)) else LOCAL_AMZ_AD_HIST_FILE
    try:
        _atomic_write_json(target_f, trimmed, keep_backups=3)
        _mirror_json_to_sync_cache(trimmed, AMAZON_AD_HISTORY_FILENAME)
        upload_file_to_gdrive(target_f, AMAZON_AD_HISTORY_FILENAME)
    except Exception:
        try:
            _atomic_write_json(LOCAL_AMZ_AD_HIST_FILE, trimmed, keep_backups=3)
            _mirror_json_to_sync_cache(trimmed, AMAZON_AD_HISTORY_FILENAME)
            upload_file_to_gdrive(LOCAL_AMZ_AD_HIST_FILE, AMAZON_AD_HISTORY_FILENAME)
        except Exception:
            pass
    return trimmed


def _auto_record_ad_snapshot(ctx, eval_df, ym_label="", v_label="", s_label=""):
    IS_STAFF_ROLE = bool(ctx.get('IS_STAFF_ROLE', False))
    """対象月のCSVの中身が変わっていたら自動で新スナップショットを記録（直近1年自動保持）"""
    cur_hash = _compute_ad_dataset_hash(eval_df)
    hist = load_amazon_ad_history(ctx, prefer_drive=False)
    same_ym_hist = [h for h in hist if (str(h.get("ym", "") or "") == ym_label) or (not h.get("ym") and not ym_label)]

    if not same_ym_hist:
        snap = _build_ad_snapshot(eval_df, ym_label=ym_label, v_label=v_label, s_label=s_label)
        hist = save_amazon_ad_history(ctx, [snap] + hist)
        return hist, "INIT"

    if IS_STAFF_ROLE:
        return hist, "SAME"
    latest_ym_hash = str(same_ym_hist[0].get("data_hash", "") or "")
    if cur_hash and cur_hash != latest_ym_hash:
        remote_hist = load_amazon_ad_history(ctx, prefer_drive=True)
        if remote_hist:
            hist = remote_hist
            same_ym_hist = [h for h in hist if str(h.get("ym", "") or "") == ym_label]
        if not same_ym_hist or str(same_ym_hist[0].get("data_hash", "") or "") != cur_hash:
            snap = _build_ad_snapshot(eval_df, ym_label=ym_label, v_label=v_label, s_label=s_label)
            hist = save_amazon_ad_history(ctx, [snap] + hist)
            return hist, "UPDATED"
    return hist, "SAME"


def _compute_ad_roas_news(
    eval_df,
    prev_snapshot,
    min_spend_th=300,
    roas_abs_th=3.0,
    roas_pct_th=20.0,
):
    """前回（または前月）スナップショットと今回データを突き合わせ、悪化NEWS・改善NEWS・全件差分テーブル＆原因要因を算出する"""
    if eval_df is None or eval_df.empty or not isinstance(prev_snapshot, dict):
        return [], [], pd.DataFrame(), {}

    prev_items = prev_snapshot.get("items", {}) or {}
    bad_news = []
    good_news = []
    diff_rows = []
    delta_label_map = {}

    for _, r in eval_df.iterrows():
        k = _ad_campaign_key(r)
        p = prev_items.get(k)
        ch = str(r.get("チャネル", ""))
        sku = str(r.get("商品コード", ""))
        cname = str(r.get("キャンペーン名", ""))
        state = str(r.get("状態", ""))
        cur_sp = int(r.get("広告費用", 0))
        cur_sl = int(r.get("広告売上", 0))
        cur_clk = int(r.get("クリック数", 0))
        cur_ord = int(r.get("購入数", 0))
        cur_cpc = round(cur_sp / cur_clk, 1) if cur_clk > 0 else 0.0
        cur_cvr = round(cur_ord / cur_clk * 100.0, 2) if cur_clk > 0 else 0.0
        cur_roas = float(r.get("ROAS", 0.0))
        cur_be = float(r.get("損益分岐ROAS_数値", 3.33))
        cur_net = int(r.get("広告純利益", 0))
        cur_is = str(r.get("検索上部IS", ""))

        if not p:
            if cur_sp >= min_spend_th:
                delta_label_map[k] = "🆕新規"
                if cur_sl >= 5000 and cur_roas >= 10.0:
                    rec_g = {
                        "NEWS区分": "🌟 新規ヒット",
                        "チャネル": ch, "状態": state, "商品コード": sku, "キャンペーン名": cname,
                        "前回ROAS": "-", "今回ROAS": f"{cur_roas:.2f}倍", "ROAS変動": f"🔺+{cur_roas:.2f}倍", "変化率": "新規",
                        "費用増減": cur_sp, "売上増減": cur_sl, "純利益増減": cur_net,
                        "今回費用": cur_sp, "今回売上": cur_sl, "今回純利益": cur_net, "前回費用": 0, "前回純利益": 0,
                        "要因メモ": "新規立ち上げ好調", "_cpc_pct": None, "_cvr_pct": None, "_is_str": cur_is,
                        "_roas_diff_num": cur_roas, "_score": cur_net + cur_roas * 100.0,
                    }
                    good_news.append(rec_g)
                    diff_rows.append(rec_g)
                elif cur_sl == 0 and cur_sp >= max(min_spend_th, 300):
                    rec_b = {
                        "NEWS区分": "💸 新規0円赤字",
                        "チャネル": ch, "状態": state, "商品コード": sku, "キャンペーン名": cname,
                        "前回ROAS": "-", "今回ROAS": "0.00倍", "ROAS変動": "🔻売上0円", "変化率": "新規",
                        "費用増減": cur_sp, "売上増減": 0, "純利益増減": cur_net,
                        "今回費用": cur_sp, "今回売上": 0, "今回純利益": cur_net, "前回費用": 0, "前回純利益": 0,
                        "要因メモ": f"{cur_clk}クリック売上0", "_cpc_pct": None, "_cvr_pct": -100.0, "_is_str": cur_is,
                        "_roas_diff_num": -99.0, "_score": cur_sp * 2.0,
                    }
                    bad_news.append(rec_b)
                    diff_rows.append(rec_b)
            else:
                delta_label_map[k] = "-"
            continue

        prev_sp = int(p.get("spend", 0))
        prev_sl = int(p.get("sales", 0))
        prev_clk = int(p.get("clicks", 0))
        prev_ord = int(p.get("orders", 0))
        prev_cpc = float(p.get("cpc", (prev_sp / prev_clk if prev_clk > 0 else 0.0)))
        prev_cvr = float(p.get("cvr", (prev_ord / prev_clk * 100.0 if prev_clk > 0 else 0.0)))
        prev_roas = float(p.get("roas", 0.0))
        prev_be = float(p.get("be_roas", cur_be) or cur_be)
        prev_net = int(p.get("net_profit", 0))

        sp_diff = cur_sp - prev_sp
        sl_diff = cur_sl - prev_sl
        net_diff = cur_net - prev_net
        roas_diff = round(cur_roas - prev_roas, 2)
        roas_pct = ((roas_diff / prev_roas) * 100.0) if prev_roas > 0 else None
        cpc_pct = ((cur_cpc - prev_cpc) / prev_cpc * 100.0) if (prev_cpc > 0 and cur_cpc > 0) else None
        cvr_pct = ((cur_cvr - prev_cvr) / prev_cvr * 100.0) if (prev_cvr > 0 and cur_clk > 0) else None

        # 要因タグ生成（CPC高騰・CVR低下・CVR向上など）
        cause_parts = []
        if cpc_pct is not None and cpc_pct >= 20.0:
            cause_parts.append(f"CPC高騰({prev_cpc:.0f}→{cur_cpc:.0f}円)")
        elif cpc_pct is not None and cpc_pct <= -15.0:
            cause_parts.append(f"CPC改善({prev_cpc:.0f}→{cur_cpc:.0f}円)")
        if cvr_pct is not None and cvr_pct <= -25.0:
            cause_parts.append(f"CVR低下({prev_cvr:.1f}%→{cur_cvr:.1f}%)")
        elif cvr_pct is not None and cvr_pct >= 25.0:
            cause_parts.append(f"CVR上昇({prev_cvr:.1f}%→{cur_cvr:.1f}%)")
        cause_memo = " / ".join(cause_parts) if cause_parts else "-"

        if cur_sp == 0 and prev_sp == 0:
            delta_label_map[k] = "-"
            continue

        if abs(roas_diff) < 0.05:
            delta_label_map[k] = "→±0.00"
        elif roas_diff > 0:
            delta_label_map[k] = f"🔺+{roas_diff:.2f}倍"
        else:
            delta_label_map[k] = f"🔻{roas_diff:.2f}倍"

        if max(cur_sp, prev_sp) < min_spend_th:
            continue

        prev_profitable = (prev_sp >= min_spend_th) and (prev_sl > 0) and (prev_roas >= prev_be)
        cur_profitable = (cur_sl > 0) and (cur_roas >= cur_be)
        prev_loss = (prev_sp >= min_spend_th) and ((prev_sl == 0) or (prev_roas < prev_be))
        cur_loss = (cur_sp >= min_spend_th) and ((cur_sl == 0) or (cur_roas < cur_be))

        news_tag = ""
        is_bad = False
        is_good = False
        score = 0.0

        if prev_profitable and cur_loss:
            news_tag = "🔥 赤字転落"
            is_bad = True
            score = 100000.0 + abs(net_diff) + abs(roas_diff) * 200.0
        elif cur_sl == 0 and cur_sp >= min_spend_th and sp_diff >= max(200, int(min_spend_th * 0.7)):
            news_tag = "💸 0円赤字拡大"
            is_bad = True
            score = 50000.0 + sp_diff * 5.0
        elif prev_roas > 0 and cur_sp >= min_spend_th and (
            (cur_roas == 0) or (roas_diff <= -float(roas_abs_th) and (roas_pct is not None and roas_pct <= -float(roas_pct_th)))
        ):
            news_tag = "📉 ROAS急落"
            is_bad = True
            score = 10000.0 + abs(roas_diff) * 300.0 + max(0, -net_diff) * 0.5
        elif prev_loss and cur_profitable:
            news_tag = "✨ 黒字転換"
            is_good = True
            score = 100000.0 + max(0, net_diff) + abs(roas_diff) * 200.0
        elif prev_roas > 0 and cur_sp >= min_spend_th and (
            roas_diff >= float(roas_abs_th) and (roas_pct is not None and roas_pct >= float(roas_pct_th))
        ):
            news_tag = "🚀 ROAS急上昇"
            is_good = True
            score = 10000.0 + roas_diff * 300.0 + max(0, net_diff) * 0.5
        elif prev_sl == 0 and cur_sl >= 5000 and cur_roas >= 10.0:
            news_tag = "🌟 新規ヒット"
            is_good = True
            score = 20000.0 + cur_net

        pct_str = f"{roas_pct:+.0f}%" if roas_pct is not None else ("新規" if cur_roas > 0 else "-")
        rec = {
            "NEWS区分": news_tag if news_tag else ("🔺改善" if roas_diff > 0 else ("🔻悪化" if roas_diff < 0 else "→横ばい")),
            "チャネル": ch, "状態": state, "商品コード": sku, "キャンペーン名": cname,
            "前回ROAS": f"{prev_roas:.2f}倍" if prev_sp > 0 else "-",
            "今回ROAS": f"{cur_roas:.2f}倍" if cur_sp > 0 else "-",
            "ROAS変動": delta_label_map[k],
            "変化率": pct_str,
            "要因メモ": cause_memo,
            "費用増減": sp_diff, "売上増減": sl_diff, "純利益増減": net_diff,
            "今回費用": cur_sp, "今回売上": cur_sl, "今回純利益": cur_net,
            "前回費用": prev_sp, "前回純利益": prev_net,
            "_cpc_pct": cpc_pct, "_cvr_pct": cvr_pct, "_is_str": cur_is,
            "_roas_diff_num": roas_diff, "_score": score,
        }

        if is_bad:
            bad_news.append(rec)
        elif is_good:
            good_news.append(rec)

        if abs(roas_diff) >= 0.05 or sp_diff != 0 or sl_diff != 0:
            diff_rows.append(rec)

    bad_news.sort(key=lambda x: x["_score"], reverse=True)
    good_news.sort(key=lambda x: x["_score"], reverse=True)
    diff_df = pd.DataFrame(diff_rows)
    if not diff_df.empty:
        diff_df = diff_df.sort_values(["_roas_diff_num", "純利益増減"], ascending=[True, True]).reset_index(drop=True)
    return bad_news, good_news, diff_df, delta_label_map


def _render_ad_news_banner(bad_news, good_news, cur_summary, prev_snapshot, snap_status, compare_label="", show_max=5):
    """画面上部に目立つNEWS速報ボックスをHTMLでレンダリングする"""
    if not prev_snapshot:
        st.markdown(f"""
        <div class="ad-news-wrap">
            <div class="ad-news-hdr">
                <div><span class="ad-news-badge" style="background:#0284c7;">BASELINE</span><b>📰 Amazon広告 ROAS変動速報 NEWS</b></div>
                <div style="font-size:12px; color:#cbd5e1;">初回基準を記録済み（{_now_jst_safe().strftime('%Y/%m/%d %H:%M')}）</div>
            </div>
            <div style="padding:10px 14px; font-size:13px; color:#334155; background:#f8fafc;">
                ✅ 今回の広告データ（全体ROAS <b>{cur_summary['total_roas']:.2f}倍</b>）を<b>基準スナップショット</b>として自動保存しました（直近1年分を自動管理）。<br>
                同じ月のCSVを更新すると<b>「⏱️ 同月内の日々の変化」</b>、翌月（例：12月）のCSVを入れると<b>「🗓️ 前月比較（11月 ➔ 12月）」</b>のNEWS速報がここに自動表示されます。
            </div>
        </div>
        """, unsafe_allow_html=True)
        return

    p_sum = prev_snapshot.get("summary", {}) or {}
    p_roas = float(p_sum.get("total_roas", 0.0))
    c_roas = float(cur_summary.get("total_roas", 0.0))
    d_roas = c_roas - p_roas
    d_roas_html = (
        f"<span style='color:#86efac; font-weight:800;'>+{d_roas:.2f}倍 ▲</span>"
        if d_roas > 0.01
        else (f"<span style='color:#fca5a5; font-weight:800;'>{d_roas:.2f}倍 ▼</span>" if d_roas < -0.01 else "<span style='color:#e2e8f0;'>±0.00倍</span>")
    )
    badge_txt = "NEW 更新検知" if snap_status == "UPDATED" else "NEWS 速報"
    badge_bg = "#ef4444" if (snap_status == "UPDATED" or bad_news) else "#2563eb"
    comp_txt = compare_label or f"{prev_snapshot.get('saved_at', '-')} ➔ 最新"

    def _build_news_items_html(items_list, is_bad_side):
        if not items_list:
            empty_msg = "大きなROAS悪化・赤字転落は検知されていません。" if is_bad_side else "大きなROAS急上昇・黒字転換はまだありません。"
            return f"<div style='font-size:12px; color:#64748b; padding:6px 2px;'>{empty_msg}</div>"
        html_parts = []
        for it in items_list[:show_max]:
            tag_cls = "ad-tag-bad" if ("赤字" in it["NEWS区分"] or "急落" in it["NEWS区分"]) else ("ad-tag-warn" if "0円" in it["NEWS区分"] else "ad-tag-good")
            arrow_color = "#dc2626" if is_bad_side else "#15803d"
            net_d_str = f"{int(it['純利益増減']):+,}円"
            cause_s = f" ｜ <span style='color:#475569;'>{it['要因メモ']}</span>" if it.get("要因メモ") and it["要因メモ"] != "-" else ""
            html_parts.append(
                f"<div class='ad-news-item'>"
                f"<div><span class='ad-tag {tag_cls}'>{it['NEWS区分']}</span>"
                f"<span class='ad-tag ad-tag-ch'>{it['チャネル']}</span>"
                f"<b>{it['キャンペーン名']}</b></div>"
                f"<div style='margin-top:3px; color:#334155;'>"
                f"ROAS: <b>{it['前回ROAS']}</b> ➔ <b style='color:{arrow_color}; font-size:13px;'>{it['今回ROAS']}</b> "
                f"(<span style='color:{arrow_color}; font-weight:700;'>{it['ROAS変動']} / {it['変化率']}</span>) ｜ "
                f"純利益差: <b style='color:{arrow_color};'>{net_d_str}</b> ｜ 今回費用: ¥{int(it['今回費用']):,}{cause_s}"
                f"</div></div>"
            )
        if len(items_list) > show_max:
            html_parts.append(f"<div style='font-size:11px; color:#475569; text-align:right; margin-top:4px;'>…ほか {len(items_list) - show_max} 件（下の「📰 ③ 前回比較・変動NEWS一覧」で全件確認）</div>")
        return "".join(html_parts)

    bad_html = _build_news_items_html(bad_news, is_bad_side=True)
    good_html = _build_news_items_html(good_news, is_bad_side=False)

    st.markdown(f"""
    <div class="ad-news-wrap">
        <div class="ad-news-hdr">
            <div>
                <span class="ad-news-badge" style="background:{badge_bg};">{badge_txt}</span>
                <b>📰 Amazon広告 ROAS変動速報 NEWS</b>
                <span style="font-size:12px; color:#cbd5e1; margin-left:8px;">比較: {comp_txt}</span>
            </div>
            <div>
                全体ROAS: <b>{p_roas:.2f}倍</b> ➔ <b>{c_roas:.2f}倍</b> ({d_roas_html})
            </div>
        </div>
        <div class="ad-news-grid">
            <div class="ad-news-col-bad">
                <div class="ad-news-col-title" style="color:#991b1b;">
                    <span>🔻 悪化・赤字転落アラート</span>
                    <span style="font-size:12px; background:#fee2e2; padding:1px 8px; border-radius:999px;">{len(bad_news)} 件</span>
                </div>
                {bad_html}
            </div>
            <div class="ad-news-col-good">
                <div class="ad-news-col-title" style="color:#166534;">
                    <span>🔺 急上昇・黒字転換ハイライト</span>
                    <span style="font-size:12px; background:#dcfce7; padding:1px 8px; border-radius:999px;">{len(good_news)} 件</span>
                </div>
                {good_html}
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)


def _render_ad_insights_panel(eval_df, prev_snapshot, bad_news, good_news, is_mom_mode=False, sel_ym="", prev_ym=""):
    """日々の変化・前月比較から自動で気づき・改善アクションを診断して表示する"""
    if eval_df is None or eval_df.empty:
        return

    cur_sp = int(eval_df["広告費用"].sum())
    cur_sl = int(eval_df["広告売上"].sum())
    cur_clk = int(eval_df["クリック数"].sum())
    cur_ord = int(eval_df["購入数"].sum())
    cur_cpc = (cur_sp / cur_clk) if cur_clk > 0 else 0.0
    cur_cvr = (cur_ord / cur_clk * 100.0) if cur_clk > 0 else 0.0

    cards = []

    # ① 全体効率変化 & 月初ブレ注意喚起
    if prev_snapshot:
        ps = prev_snapshot.get("summary", {}) or {}
        p_sp = int(ps.get("total_spend", 0))
        p_cpc = float(ps.get("avg_cpc", 0.0))
        p_cvr = float(ps.get("avg_cvr", 0.0))
        msg_1 = []
        if p_cpc > 0 and cur_cpc > 0:
            cpc_d_pct = (cur_cpc - p_cpc) / p_cpc * 100.0
            if cpc_d_pct >= 12:
                msg_1.append(f"⚠️ <b>平均CPCが上昇</b>（{p_cpc:.1f}円 ➔ <b>{cur_cpc:.1f}円</b> / {cpc_d_pct:+.0f}%）。繁忙期や競合入札の影響が出ているため、ROAS低下商品の入札上限を1〜2割抑えるのが有効です。")
            elif cpc_d_pct <= -10:
                msg_1.append(f"✅ <b>平均CPCが低下</b>（{p_cpc:.1f}円 ➔ <b>{cur_cpc:.1f}円</b> / {cpc_d_pct:+.0f}%）。効率よくクリックを獲得できています。")
            else:
                msg_1.append(f"平均CPCは安定推移（{p_cpc:.1f}円 ➔ <b>{cur_cpc:.1f}円</b>）。")
        if p_cvr > 0 and cur_cvr > 0:
            cvr_d = cur_cvr - p_cvr
            if cvr_d <= -1.5:
                msg_1.append(f"⚠️ <b>平均CVRが低下</b>（{p_cvr:.1f}% ➔ <b>{cur_cvr:.1f}%</b>）。価格競争力・カート獲得率・在庫切れ（特に主力SKU）を確認してください。")
            elif cvr_d >= 1.5:
                msg_1.append(f"✅ <b>平均CVRが改善</b>（{p_cvr:.1f}% ➔ <b>{cur_cvr:.1f}%</b>）。需要期に乗っているため増額好機です。")
        if is_mom_mode and p_sp > 0 and cur_sp < (p_sp * 0.35):
            msg_1.append(f"📅 <b>月序盤のブレに注意：</b>{sel_ym}の消化費用（¥{cur_sp:,}）は{prev_ym}比 <b>{cur_sp/p_sp*100:.0f}%</b> のため、個別商品の停止判断はクリック20回以上溜まってから行うのが安全です。")
        if msg_1:
            cards.append(("📊 全体効率（CPC・CVR）の診断", "<br>".join(msg_1)))

    # ② 悪化商品の原因切り分け
    if bad_news:
        cpc_up_skus = [x["商品コード"] or x["キャンペーン名"][:12] for x in bad_news if x.get("_cpc_pct") is not None and x["_cpc_pct"] >= 20.0]
        cvr_dn_skus = [x["商品コード"] or x["キャンペーン名"][:12] for x in bad_news if x.get("_cvr_pct") is not None and x["_cvr_pct"] <= -25.0]
        zero_skus = [x["商品コード"] or x["キャンペーン名"][:12] for x in bad_news if "0円" in x.get("NEWS区分", "")]
        parts_2 = []
        if zero_skus:
            parts_2.append(f"💸 <b>売上0円赤字（{len(zero_skus)}件）：</b>{', '.join(zero_skus[:4])} ➔ 即一時停止または除外KW設定を検討")
        if cpc_up_skus:
            parts_2.append(f"📈 <b>入札高騰型（CPC+20%超）：</b>{', '.join(cpc_up_skus[:4])} ➔ 上限入札額を10〜20%引き下げ")
        if cvr_dn_skus:
            parts_2.append(f"🛒 <b>転換低下型（CVR-25%超）：</b>{', '.join(cvr_dn_skus[:4])} ➔ カート獲得・在庫・価格・レビューを確認")
        if not parts_2:
            top_b = ", ".join([(x["商品コード"] or x["キャンペーン名"][:12]) for x in bad_news[:4]])
            parts_2.append(f"🔻 <b>優先見直し対象：</b>{top_b}（クリック数と検索語句レポートでムダ流入を確認）")
        cards.append(("🔧 悪化商品の原因別アクション", "<br>".join(parts_2)))

    # ③ 好調商品・増額チャンスの具体提案
    star_df = eval_df[eval_df["判定"] == "🌟 増額チャンス"].sort_values("広告純利益", ascending=False)
    boost_good = [x for x in good_news if ("<5%" in str(x.get("_is_str", "")) or str(x.get("_is_str", "")).strip() == "0")]
    parts_3 = []
    if boost_good:
        g_skus = ", ".join([(x["商品コード"] or x["キャンペーン名"][:12]) for x in boost_good[:4]])
        parts_3.append(f"🚀 <b>急上昇＆露出余地あり：</b>{g_skus} ➔ 検索上部ISが低く伸びしろ大。日予算UP推奨")
    if not star_df.empty:
        top_stars = ", ".join(star_df["商品コード"].replace("", "—").head(4).tolist())
        parts_3.append(f"🌟 <b>増額チャンス主力（{len(star_df)}件）：</b>{top_stars} 等。予算引き上げ前に<b>商品コードクリックでロジザード在庫</b>を確認してください。")
    if parts_3:
        cards.append(("🚀 伸ばすべき商品の提案", "<br>".join(parts_3)))

    # ④ チャネル効率（ベンダー vs セラー）
    v_sub = eval_df[eval_df["チャネル"] == "ベンダー"]
    s_sub = eval_df[eval_df["チャネル"] == "セラー"]
    if not v_sub.empty and not s_sub.empty and v_sub["広告費用"].sum() > 0 and s_sub["広告費用"].sum() > 0:
        v_r = v_sub["広告売上"].sum() / v_sub["広告費用"].sum()
        s_r = s_sub["広告売上"].sum() / s_sub["広告費用"].sum()
        v_cvr = (v_sub["購入数"].sum() / max(1, v_sub["クリック数"].sum())) * 100.0
        s_cvr = (s_sub["購入数"].sum() / max(1, s_sub["クリック数"].sum())) * 100.0
        v_cpc = v_sub["広告費用"].sum() / max(1, v_sub["クリック数"].sum())
        s_cpc = s_sub["広告費用"].sum() / max(1, s_sub["クリック数"].sum())
        ch_msg = (
            f"🏢 ベンダー（ROAS <b>{v_r:.1f}倍</b> / CPC {v_cpc:.1f}円 / CVR {v_cvr:.1f}%） vs "
            f"🛒 セラー（ROAS <b>{s_r:.1f}倍</b> / CPC {s_cpc:.1f}円 / CVR {s_cvr:.1f}%）。"
        )
        if v_r > s_r * 1.25:
            ch_msg += "<br>💡 ベンダー側が明確に高効率です。重複出稿している品番は「⚖️ ④ 重複出稿チェック」でベンダーへ寄せる余地があります。"
        elif s_r > v_r * 1.25:
            ch_msg += "<br>💡 セラー側が高効率です。利益額の大きいセラー主力への予算配分を優先してください。"
        cards.append(("⚖️ ベンダー vs セラー効率バランス", ch_msg))

    if not cards:
        return

    card_html = "".join(
        f"<div class='ad-advice-card'><div style='font-weight:800; color:#0f172a; margin-bottom:3px;'>{t}</div><div>{b}</div></div>"
        for t, b in cards
    )
    st.markdown(f"""
    <div class="ad-advice-wrap">
        <div class="ad-advice-title">
            <span>💡 日々の変化・前月比較からの気づき＆改善アドバイス（自動診断）</span>
            <span style="font-size:11px; color:#64748b; font-weight:600;">直近1年データ連動</span>
        </div>
        <div class="ad-advice-grid">{card_html}</div>
    </div>
    """, unsafe_allow_html=True)



def render_amazon_ads_view(ctx):
    """📢 Amazon広告ROAS・損益分岐分析 画面を描画する"""
    BASE_DIR = ctx["BASE_DIR"]
    BASE_SHARE = ctx["BASE_SHARE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    IS_STAFF_ROLE = bool(ctx.get("IS_STAFF_ROLE", False))
    df = ctx["df"]
    _data_sig = ctx["_data_sig"]
    cost_master_dict = ctx["cost_master_dict"]
    member_default_min_map = ctx["member_default_min_map"]
    jan_title_dict = ctx["jan_title_dict"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    render_universal_table = ctx["render_universal_table"]
    render_month_calendar_picker = ctx["render_month_calendar_picker"]
    load_amazon_sku_and_profit_masters = ctx["load_amazon_sku_and_profit_masters"]
    render_clickable_product_table = ctx["render_clickable_product_table"]
    show_product_inventory_dialog = ctx["show_product_inventory_dialog"]

    st.markdown("#### 📢 Amazon広告ROAS・損益分岐分析（月別自動切替・直近1年保持・ROAS変動NEWS）")
    # 画面を開いた瞬間にGoogleドライブの「アマゾン売上」「広告済み」から最新広告CSVだけ超軽量自動同期（古い11:02キャッシュも自動掃除）
    _sync_amazon_ad_csvs_from_gdrive(ctx, force=False, min_interval_sec=90)
    _ad_sync_msg = st.session_state.get("_amz_ad_autosync_msg", "")
    if _ad_sync_msg:
        st.caption(f"{_ad_sync_msg}")
    else:
        st.caption("※`アマゾン売上`（進行中）と `アマゾン売上\\広告済み`（確定済）の `11月ベンダー広告.csv`・`12月セラー広告.csv` 等を月別に自動検出します。")

    monthly_ad_map, ad_file_diag_rows = _discover_monthly_amazon_ad_csvs(ctx, keep_months=AMAZON_AD_RETENTION_MONTHS, return_diag=True)
    avail_ad_yms = list(monthly_ad_map.keys())

    # 月選択バー ＋ 比較モード切替 ＋ CSV更新パネル
    top_m1, top_m2, top_m3 = st.columns([2.05, 1.9, 1.55])
    with top_m1:
        if avail_ad_yms:
            _ad_cur = st.session_state.get("amz_ad_target_ym_sel", avail_ad_yms[0])
            if _ad_cur not in avail_ad_yms:
                _ad_cur = avail_ad_yms[0]
            sel_ad_ym = render_month_calendar_picker(
                "📅 表示対象月（直近1年自動保持）", avail_ad_yms, _ad_cur, mode="single", key="amz_ad_target_ym_sel"
            )
            st.session_state["amz_ad_target_ym_sel"] = sel_ad_ym
            _info_ad_m = monthly_ad_map[sel_ad_ym]
            _tag_ad = "📦 広告済み" if _info_ad_m.get("archived") else "🔥 進行中"
            _chs_ad = [c for c, k in (("V", "ベンダー"), ("S", "セラー")) if _info_ad_m.get(k)]
            st.caption(f"状態: **{_tag_ad}** ／ 読込済: **{'+'.join(_chs_ad) or '-'}**")
        else:
            sel_ad_ym = _now_jst_safe().strftime("%Y年%m月")
            st.warning("広告CSVが未検出です")

    cur_month_info = monthly_ad_map.get(sel_ad_ym, {"ベンダー": None, "セラー": None, "archived": False})
    v_rec = cur_month_info.get("ベンダー")
    s_rec = cur_month_info.get("セラー")
    v_ad_path, v_ad_mt = (v_rec["path"], v_rec["mtime"]) if v_rec else (None, 0.0)
    s_ad_path, s_ad_mt = (s_rec["path"], s_rec["mtime"]) if s_rec else (None, 0.0)

    # 前月（sel_ad_ymより古い直近の月）を特定
    sel_ym_idx = avail_ad_yms.index(sel_ad_ym) if sel_ad_ym in avail_ad_yms else -1
    prev_month_ym = avail_ad_yms[sel_ym_idx + 1] if (0 <= sel_ym_idx < len(avail_ad_yms) - 1) else None

    df_ad_v = _load_amazon_ad_csv_cached(v_ad_path, v_ad_mt, "ベンダー") if v_ad_path else pd.DataFrame()
    df_ad_s = _load_amazon_ad_csv_cached(s_ad_path, s_ad_mt, "セラー") if s_ad_path else pd.DataFrame()

    with top_m2:
        _v_dt_s = (datetime.utcfromtimestamp(v_ad_mt) + timedelta(hours=9)).strftime("%m/%d %H:%M") if v_ad_path else "未検出"
        _s_dt_s = (datetime.utcfromtimestamp(s_ad_mt) + timedelta(hours=9)).strftime("%m/%d %H:%M") if s_ad_path else "未検出"
        _v_bn = os.path.basename(v_ad_path) if v_ad_path else "なし"
        _s_bn = os.path.basename(s_ad_path) if s_ad_path else "なし"
        _v_stat = (
            f"費¥{int(df_ad_v['広告費用'].sum()):,} / 売¥{int(df_ad_v['広告売上'].sum()):,} / 購入{int(df_ad_v['購入数'].sum()):,} / ROAS {(df_ad_v['広告売上'].sum()/max(1, df_ad_v['広告費用'].sum())):.2f}"
            if not df_ad_v.empty else "読込なし"
        )
        _s_stat = (
            f"費¥{int(df_ad_s['広告費用'].sum()):,} / 売¥{int(df_ad_s['広告売上'].sum()):,} / 購入{int(df_ad_s['購入数'].sum()):,} / ROAS {(df_ad_s['広告売上'].sum()/max(1, df_ad_s['広告費用'].sum())):.2f}"
            if not df_ad_s.empty else "読込なし"
        )
        st.markdown(
            f"<div style='border:1px solid #cbd5e1; border-radius:6px; padding:6px 10px; background:#f8fafc; font-size:11.5px; line-height:1.5; margin-top:2px;'>"
            f"🏢 <b>ベンダー:</b> {_v_bn} <span style='color:#64748b;'>({_v_dt_s})</span><br>"
            f"<span style='color:#1e40af; font-weight:700;'>　└ CSV単独計: {_v_stat}</span><br>"
            f"🛒 <b>セラー:</b> {_s_bn} <span style='color:#64748b;'>({_s_dt_s})</span><br>"
            f"<span style='color:#0f766e; font-weight:700;'>　└ CSV単独計: {_s_stat}</span>"
            f"</div>",
            unsafe_allow_html=True
        )

    with top_m3:
        if st.button("🔄 ドライブから最新広告CSVを今すぐ取得", type="primary", use_container_width=True, key="sync_amz_ad_fast_btn"):
            _sync_amazon_ad_csvs_from_gdrive(ctx, force=True)
            _load_amazon_ad_csv_cached.clear()
            st.rerun()
        with st.expander("📥 広告CSVを手動アップロード", expanded=(not v_ad_path and not s_ad_path)):
            up_ad_files = st.file_uploader(
                "月別広告CSV（例: 12月ベンダー広告.csv / 12月セラー広告.csv）を直接登録",
                type=["csv", "xlsx"],
                accept_multiple_files=True,
                key="amz_ad_csv_direct_up"
            )
            if up_ad_files and st.button("💾 広告CSVを保存してNEWS更新", use_container_width=True, key="save_amz_ad_csv_btn"):
                saved_ad_cnt = 0
                for af in up_ad_files:
                    fn_ad = af.name
                    save_fn_ad = fn_ad if fn_ad.startswith("amz_ad_") else f"amz_ad_{fn_ad}"
                    dst_ad = os.path.join(GDRIVE_SYNC_DIR, save_fn_ad)
                    with open(dst_ad, "wb") as f_out:
                        f_out.write(af.getbuffer())
                    upload_file_to_gdrive(dst_ad, save_fn_ad)
                    saved_ad_cnt += 1
                if saved_ad_cnt > 0:
                    _load_amazon_ad_csv_cached.clear()
                    st.session_state["_amz_ad_autosync_ts"] = time.time()
                    st.success(f"✅ {saved_ad_cnt} 件の広告CSVを保存しました！")
                    time.sleep(0.4)
                    st.rerun()

    with st.expander(f"🔍 読込済み広告CSVファイル一覧・検算診断（検出 {len(ad_file_diag_rows)} ファイル / 対象月 {len(avail_ad_yms)} ヶ月）", expanded=False):
        st.caption("※他月のデータが混ざることはありません（選択中の対象月＝1ファイルずつ単独読込）。Amazon管理画面の数値と違う場合は、下の『採用中』ファイル名と『CSV単独計』を確認し、Amazonコンソールで日付を正しく選んでダウンロードしたか照合してください。")
        if ad_file_diag_rows:
            render_universal_table(pd.DataFrame(ad_file_diag_rows), max_h=240)
        _gd_ad_log = st.session_state.get("_gdrive_ad_diag", [])
        if _gd_ad_log:
            st.caption("☁️ 直近ドライブ同期で検出した広告ファイル: " + " ｜ ".join(_gd_ad_log[:12]))

    raw_ads_df = pd.concat([d for d in [df_ad_v, df_ad_s] if not d.empty], ignore_index=True) if (not df_ad_v.empty or not df_ad_s.empty) else pd.DataFrame()

    if raw_ads_df.empty:
        st.info("まだ広告CSVが読み込まれていません。Googleドライブの `アマゾン売上`（または `広告済み`）に `12月ベンダー広告.csv` 等を置いて「☁️ 再同期」を押すか、右上のアップローダーから登録してください。")
        st.stop()

    _, _, _amz_seller_prof_map, _amz_vendor_prof_map = load_amazon_sku_and_profit_masters()
    _hist_v_pmap, _hist_s_pmap = _build_amazon_hist_price_maps(len(df), _data_sig, _df=df)

    with st.expander("⚙️ 損益分岐・赤字判定 ＆ NEWS速報の感度設定", expanded=False):
        p_c1, p_c2, p_c3, p_c4 = st.columns(4)
        with p_c1:
            ad_def_v_mgn = st.slider("ベンダー未登録時の想定粗利率(%)", 10, 60, 30, step=5, key="ad_def_v_mgn")
        with p_c2:
            ad_def_s_mgn = st.slider("セラー未登録時の想定粗利率(%)", 10, 60, 30, step=5, key="ad_def_s_mgn")
        with p_c3:
            ad_seller_fee = st.slider("セラーAmazon手数料＋FBA率(%)", 10, 45, 25, step=1, key="ad_seller_fee")
        with p_c4:
            ad_star_roas = st.slider("🌟 増額チャンス判定ROAS下限(倍)", 8, 30, 15, step=1, key="ad_star_roas")
        n_c1, n_c2, n_c3 = st.columns(3)
        with n_c1:
            news_min_spend = st.slider("📰 NEWS対象の最低広告費(円)", 100, 3000, 300, step=100, key="ad_news_min_spend")
        with n_c2:
            news_roas_abs = st.slider("📰 ROAS急落・急上昇の変動幅(±倍)", 1.0, 10.0, 3.0, step=0.5, key="ad_news_roas_abs")
        with n_c3:
            news_roas_pct = st.slider("📰 ROAS変化率のしきい値(±%)", 10, 60, 20, step=5, key="ad_news_roas_pct")

    def _eval_month_bundle(month_info_dict):
        vr = month_info_dict.get("ベンダー")
        sr = month_info_dict.get("セラー")
        dv = _load_amazon_ad_csv_cached(vr["path"], vr["mtime"], "ベンダー") if vr else pd.DataFrame()
        ds = _load_amazon_ad_csv_cached(sr["path"], sr["mtime"], "セラー") if sr else pd.DataFrame()
        parts = [d for d in (dv, ds) if not d.empty]
        if not parts:
            return pd.DataFrame()
        return _evaluate_amazon_ads_profitability(
            pd.concat(parts, ignore_index=True),
            cost_master_dict,
            member_default_min_map,
            _amz_seller_prof_map,
            _amz_vendor_prof_map,
            _hist_v_pmap,
            _hist_s_pmap,
            default_vendor_margin_pct=ad_def_v_mgn,
            default_seller_margin_pct=ad_def_s_mgn,
            seller_fee_pct=ad_seller_fee,
            star_roas_th=float(ad_star_roas),
        )

    eval_df = _evaluate_amazon_ads_profitability(
        raw_ads_df,
        cost_master_dict,
        member_default_min_map,
        _amz_seller_prof_map,
        _amz_vendor_prof_map,
        _hist_v_pmap,
        _hist_s_pmap,
        default_vendor_margin_pct=ad_def_v_mgn,
        default_seller_margin_pct=ad_def_s_mgn,
        seller_fee_pct=ad_seller_fee,
        star_roas_th=float(ad_star_roas),
    )

    # 自動スナップショット記録（直近1年自動保持）
    ad_hist_list, ad_snap_status = _auto_record_ad_snapshot(ctx, eval_df, ym_label=sel_ad_ym, v_label=_v_dt_s, s_label=_s_dt_s)
    same_ym_prev_snaps = [h for h in ad_hist_list if str(h.get("ym", "") or "") == sel_ad_ym][1:]

    # 比較モード（前月比較 vs 同月内・日々の変化）
    comp_opts = []
    if prev_month_ym:
        comp_opts.append(f"🗓️ 前月比較（{prev_month_ym} ➔ {sel_ad_ym}）")
    if same_ym_prev_snaps:
        comp_opts.append(f"⏱️ 同月内の日々の変化（{sel_ad_ym}：前回更新比 / 履歴{len(same_ym_prev_snaps)}件）")
    if not comp_opts:
        comp_opts = ["⏱️ 同月内の日々の変化（次回更新から自動比較）"]

    # デフォルト：同月内で今更新された直後なら日々の変化、月初（同月内履歴まだ無し）なら前月比較を優先
    default_comp_idx = 0
    if len(comp_opts) >= 2 and ad_snap_status == "UPDATED":
        default_comp_idx = 1

    cmp_c1, cmp_c2 = st.columns([2.6, 2.2])
    with cmp_c1:
        sel_comp_mode = st.radio("🔄 NEWS比較モード", comp_opts, index=default_comp_idx, horizontal=True, key=f"ad_comp_mode_{sel_ad_ym}")

    is_mom_compare = sel_comp_mode.startswith("🗓️") and (prev_month_ym is not None)
    selected_prev_snap = None
    compare_banner_label = ""

    if is_mom_compare:
        prev_m_eval = _eval_month_bundle(monthly_ad_map[prev_month_ym])
        if not prev_m_eval.empty:
            selected_prev_snap = _build_ad_snapshot(prev_m_eval, ym_label=prev_month_ym, custom_label=f"{prev_month_ym}実績")
            compare_banner_label = f"{prev_month_ym} ➔ {sel_ad_ym}（月次比較）"
    elif same_ym_prev_snaps:
        with cmp_c2:
            if len(same_ym_prev_snaps) == 1:
                selected_prev_snap = same_ym_prev_snaps[0]
            else:
                _prev_labels = [
                    f"{i+1}回前：{sp.get('saved_at', '-')}（ROAS {sp.get('summary', {}).get('total_roas', 0):.2f}倍 / ¥{int(sp.get('summary', {}).get('total_spend', 0)):,}）"
                    for i, sp in enumerate(same_ym_prev_snaps)
                ]
                _sel_prev_idx = st.selectbox(
                    "比較する過去更新時点",
                    range(len(_prev_labels)),
                    format_func=lambda idx_i: _prev_labels[idx_i],
                    index=0,
                    key=f"ad_news_prev_snap_sel_{sel_ad_ym}"
                )
                selected_prev_snap = same_ym_prev_snaps[_sel_prev_idx]
        if selected_prev_snap:
            compare_banner_label = f"{sel_ad_ym}内 {selected_prev_snap.get('saved_at', '-')} ➔ 最新（日々の変化）"

    cur_summary_obj = {
        "total_spend": int(eval_df["広告費用"].sum()),
        "total_sales": int(eval_df["広告売上"].sum()),
        "total_roas": round(eval_df["広告売上"].sum() / eval_df["広告費用"].sum(), 2) if eval_df["広告費用"].sum() > 0 else 0.0,
    }
    bad_news_list, good_news_list, news_diff_df, roas_delta_map = _compute_ad_roas_news(
        eval_df,
        selected_prev_snap,
        min_spend_th=news_min_spend,
        roas_abs_th=news_roas_abs,
        roas_pct_th=news_roas_pct,
    )
    eval_df["前回比ROAS"] = eval_df.apply(lambda r: roas_delta_map.get(_ad_campaign_key(r), "-"), axis=1)

    # 📰 見逃さないROAS変動速報NEWSパネル
    _render_ad_news_banner(bad_news_list, good_news_list, cur_summary_obj, selected_prev_snap, ad_snap_status, compare_label=compare_banner_label, show_max=5)

    # 💡 日々の変化・前月比較からの気づき＆改善アドバイス（自動診断）
    _render_ad_insights_panel(eval_df, selected_prev_snap, bad_news_list, good_news_list, is_mom_mode=is_mom_compare, sel_ym=sel_ad_ym, prev_ym=(prev_month_ym or ""))

    # 全体KPIサマリー
    tot_spend = int(eval_df["広告費用"].sum())
    tot_sales = int(eval_df["広告売上"].sum())
    tot_gp = int(eval_df["推定粗利額"].sum())
    tot_net = int(eval_df["広告純利益"].sum())
    tot_roas = (tot_sales / tot_spend) if tot_spend > 0 else 0.0
    tot_acos = (tot_spend / tot_sales * 100.0) if tot_sales > 0 else 0.0

    v_sub_kpi = eval_df[eval_df["チャネル"] == "ベンダー"]
    s_sub_kpi = eval_df[eval_df["チャネル"] == "セラー"]
    v_roas_k = (v_sub_kpi["広告売上"].sum() / v_sub_kpi["広告費用"].sum()) if v_sub_kpi["広告費用"].sum() > 0 else 0.0
    s_roas_k = (s_sub_kpi["広告売上"].sum() / s_sub_kpi["広告費用"].sum()) if s_sub_kpi["広告費用"].sum() > 0 else 0.0

    act_red_df = eval_df[(eval_df["状態"] == "有効") & (eval_df["判定"].str.contains("🚨"))]
    act_red_spend = int(act_red_df["広告費用"].sum())
    act_star_df = eval_df[eval_df["判定"] == "🌟 増額チャンス"]
    matched_cnt = int((eval_df["原価根拠"] != "想定粗利率").sum())

    st.markdown(f"""
    <div style="display:grid; grid-template-columns: repeat(4, 1fr); gap:10px; margin:8px 0 12px 0;">
        <div style="border:1px solid #cbd5e1; border-top:4px solid #2563eb; border-radius:6px; padding:10px 12px; background:#f8fafc;">
            <div style="font-size:12px; color:#475569; font-weight:700;">💸 {sel_ad_ym} 広告費用合計（全{len(eval_df):,}件）</div>
            <div style="font-size:21px; font-weight:800; color:#0f172a; margin-top:2px;">¥{tot_spend:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:2px;">ベンダー: <b>¥{int(v_sub_kpi['広告費用'].sum()):,}</b> ｜ セラー: <b>¥{int(s_sub_kpi['広告費用'].sum()):,}</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:6px; padding:10px 12px; background:#eff6ff;">
            <div style="font-size:12px; color:#1e40af; font-weight:700;">💰 広告経由売上 ／ ROAS（ACOS）</div>
            <div style="font-size:21px; font-weight:800; color:#1d4ed8; margin-top:2px;">¥{tot_sales:,} <span style="font-size:14px;">({tot_roas:.2f}倍)</span></div>
            <div style="font-size:11px; color:#1e3a8a; margin-top:2px;">ACOS: <b>{tot_acos:.1f}%</b> ｜ V: <b>{v_roas_k:.2f}倍</b> / S: <b>{s_roas_k:.2f}倍</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid {'#16a34a' if tot_net >= 0 else '#dc2626'}; border-radius:6px; padding:10px 12px; background:{'#f0fdf4' if tot_net >= 0 else '#fef2f2'};">
            <div style="font-size:12px; color:{'#166534' if tot_net >= 0 else '#991b1b'}; font-weight:700;">📈 推定広告純利益（粗利 − 広告費）</div>
            <div style="font-size:21px; font-weight:800; color:{'#15803d' if tot_net >= 0 else '#dc2626'}; margin-top:2px;">¥{tot_net:+,}</div>
            <div style="font-size:11px; color:#334155; margin-top:2px;">推定粗利: <b>¥{tot_gp:,}</b> ｜ 原価突合済: <b>{matched_cnt:,}/{len(eval_df):,}件</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #dc2626; border-radius:6px; padding:10px 12px; background:#fef2f2;">
            <div style="font-size:12px; color:#991b1b; font-weight:700;">🚨 配信中の赤字警戒 ／ 🌟 増額チャンス</div>
            <div style="font-size:21px; font-weight:800; color:#dc2626; margin-top:2px;">{len(act_red_df):,} 件 <span style="font-size:13px; color:#7f1d1d;">(¥{act_red_spend:,})</span></div>
            <div style="font-size:11px; color:#166534; margin-top:2px;">🌟 高ROAS＆露出5%未満の主力: <b>{len(act_star_df):,} 件</b></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    news_tot_cnt = len(bad_news_list) + len(good_news_list)
    ad_sub_view = st.radio(
        "表示切替",
        [
            "📋 ① 全キャンペーン損益分岐・赤字判定一覧",
            f"🚨 ② 即アクション：停止候補({len(act_red_df)}件) ＆ 増額チャンス({len(act_star_df)}件)",
            f"📰 ③ 前回/前月比較・変動NEWS一覧({news_tot_cnt}件)",
            "⚖️ ④ ベンダー×セラー 重複出稿チェック",
            "📊 ⑤ ROAS帯別パフォーマンス集計",
            f"📆 ⑥ 月別推移（直近1年 / {len(avail_ad_yms)}ヶ月分）",
        ],
        horizontal=True,
        key="amz_ad_sub_view_radio"
    )

    if ad_sub_view.startswith("📋"):
        fc1, fc2, fc3, fc4, fc5 = st.columns([1.0, 1.0, 1.4, 1.5, 1.2])
        with fc1:
            sel_ad_ch = st.selectbox("チャネル", ["（すべて）", "ベンダー", "セラー"], key="ad_f_ch")
        with fc2:
            sel_ad_state = st.selectbox("配信状態", ["（すべて）", "有効のみ", "一時停止・終了"], index=0, key="ad_f_state")
        with fc3:
            verdict_opts = ["（すべて）", "🚨 赤字のみ(売上0円＋ROAS不足)", "🚨 赤字(売上0円・要停止)", "🚨 赤字(ROAS不足)", "⚠️ ギリギリ黒字(要注意)", "🌟 増額チャンス", "✅ 黒字(良好)"]
            sel_ad_verdict = st.selectbox("赤字・黒字判定", verdict_opts, key="ad_f_verdict")
        with fc4:
            kw_ad = st.text_input("🔍 品番(SKU)・キャンペーン名検索", placeholder="例: AKS-201, ADC-07, トイレ...", key="ad_f_kw")
        with fc5:
            sort_ad_col = st.selectbox("並び替え", ["広告費用 (高い順)", "広告純利益 (低い順=赤字優先)", "広告純利益 (高い順)", "広告売上 (高い順)", "ROAS (低い順)", "ROAS (高い順)"], index=0, key="ad_f_sort")

        chk_c1, chk_c2 = st.columns([2.5, 1.5])
        with chk_c1:
            only_spend_pos = st.checkbox("💸 費用が発生しているキャンペーンのみ表示（費用0円を隠す）", value=True, key="ad_only_spend_chk")

        w_ad = eval_df.copy()
        if sel_ad_ch != "（すべて）":
            w_ad = w_ad[w_ad["チャネル"] == sel_ad_ch]
        if sel_ad_state == "有効のみ":
            w_ad = w_ad[w_ad["状態"] == "有効"]
        elif sel_ad_state == "一時停止・終了":
            w_ad = w_ad[w_ad["状態"] != "有効"]
        if only_spend_pos:
            w_ad = w_ad[w_ad["広告費用"] > 0]
        if sel_ad_verdict == "🚨 赤字のみ(売上0円＋ROAS不足)":
            w_ad = w_ad[w_ad["判定"].str.contains("🚨")]
        elif sel_ad_verdict != "（すべて）":
            w_ad = w_ad[w_ad["判定"] == sel_ad_verdict]
        if kw_ad.strip():
            k_a = kw_ad.strip()
            w_ad = w_ad[w_ad["商品コード"].str.contains(k_a, case=False, na=False) | w_ad["キャンペーン名"].str.contains(k_a, case=False, na=False)]

        if sort_ad_col == "広告費用 (高い順)":
            w_ad = w_ad.sort_values(["広告費用", "広告純利益"], ascending=[False, True])
        elif sort_ad_col == "広告純利益 (低い順=赤字優先)":
            w_ad = w_ad.sort_values(["広告純利益", "広告費用"], ascending=[True, False])
        elif sort_ad_col == "広告純利益 (高い順)":
            w_ad = w_ad.sort_values("広告純利益", ascending=False)
        elif sort_ad_col == "広告売上 (高い順)":
            w_ad = w_ad.sort_values("広告売上", ascending=False)
        elif sort_ad_col == "ROAS (低い順)":
            w_ad = w_ad.sort_values(["ROAS", "広告費用"], ascending=[True, False])
        else:
            w_ad = w_ad.sort_values(["ROAS", "広告売上"], ascending=[False, False])

        w_ad = w_ad.reset_index(drop=True)
        disp_cols_ad = [
            "判定", "チャネル", "状態", "商品コード", "キャンペーン名",
            "日予算", "広告費用", "広告売上", "ROAS表示", "前回比ROAS", "損益分岐ROAS", "ACOS",
            "推定粗利額", "広告純利益", "購入数", "クリック数", "CPC", "CVR",
            "単価原価", "1個粗利", "実効粗利率", "検索上部IS", "原価根拠"
        ]
        out_ad_tbl = w_ad[[c for c in disp_cols_ad if c in w_ad.columns]].rename(columns={"ROAS表示": "ROAS"}).copy()
        out_ad_tbl.insert(0, "番号", range(1, len(out_ad_tbl) + 1))

        f_sp = int(w_ad["広告費用"].sum())
        f_sl = int(w_ad["広告売上"].sum())
        f_np = int(w_ad["広告純利益"].sum())
        f_roas = (f_sl / f_sp) if f_sp > 0 else 0.0
        with chk_c2:
            st.download_button(
                "📥 抽出結果をExcel保存",
                data=generate_excel_bytes(out_ad_tbl, f"Amazon広告_{sel_ad_ym}"),
                file_name=f"Amazon広告ROAS分析_{sel_ad_ym}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="dl_amz_ad_all_xlsx"
            )
        st.markdown(
            f"<div class='total-card' style='margin-bottom:6px;'>"
            f"<b>抽出件数:</b> {len(w_ad):,} 件 &nbsp;|&nbsp; "
            f"<b>広告費計:</b> ¥{f_sp:,} &nbsp;|&nbsp; "
            f"<b>広告売上計:</b> ¥{f_sl:,}（ROAS: <b>{f_roas:.2f}倍</b>） &nbsp;|&nbsp; "
            f"<b>推定広告純利益:</b> <span style='color:{'#16a34a' if f_np >= 0 else '#dc2626'}; font-weight:bold;'>¥{f_np:+,}</span>"
            f"</div>",
            unsafe_allow_html=True
        )
        st.caption("💡 表内の **「🔍 商品コード」** をクリックすると、ロジザード現在庫・弥生確保数の詳細POPが開きます（在庫が少ない商品の広告停止判断にも使えます）。")
        clicked_ad_sku = render_clickable_product_table(out_ad_tbl, comp_key=f"amz_ad_main_tbl_{sel_ad_ym}", max_h=560)
        if clicked_ad_sku and isinstance(clicked_ad_sku, dict) and clicked_ad_sku.get("sku"):
            last_ad_ts = st.session_state.get("_last_ad_sku_click_ts", 0)
            cur_ad_ts = clicked_ad_sku.get("ts", 0)
            if cur_ad_ts != last_ad_ts:
                st.session_state["_last_ad_sku_click_ts"] = cur_ad_ts
                c_sk = clicked_ad_sku["sku"]
                show_product_inventory_dialog(c_sk, jan_title_dict.get(c_sk, c_sk))

    elif ad_sub_view.startswith("🚨"):
        st.markdown("##### 🚨 ① 今すぐ停止・入札見直しすべき配信中キャンペーン（赤字・売上0円）")
        red_list = eval_df[(eval_df["状態"] == "有効") & (eval_df["判定"].str.contains("🚨"))].sort_values("広告純利益", ascending=True).reset_index(drop=True)
        if not red_list.empty:
            red_cols = ["判定", "チャネル", "ターゲティング", "商品コード", "キャンペーン名", "日予算", "広告費用", "広告売上", "ROAS表示", "前回比ROAS", "損益分岐ROAS", "広告純利益", "クリック数", "購入数", "CPC", "原価根拠"]
            red_out = red_list[red_cols].rename(columns={"ROAS表示": "ROAS"})
            red_out.insert(0, "優先", range(1, len(red_out) + 1))
            r_c1, r_c2 = st.columns([3.8, 1.2])
            with r_c1:
                st.markdown(f"<div class='total-card' style='border-left-color:#dc2626;'><b>配信中の赤字件数:</b> {len(red_list)} 件 &nbsp;|&nbsp; <b>ムダ広告費計:</b> <span style='color:#dc2626; font-weight:bold;'>¥{int(red_list['広告費用'].sum()):,}</span> &nbsp;|&nbsp; <b>推定赤字額:</b> <span style='color:#dc2626; font-weight:bold;'>¥{int(red_list['広告純利益'].sum()):+,}</span></div>", unsafe_allow_html=True)
            with r_c2:
                st.download_button("📥 停止候補Excel", data=generate_excel_bytes(red_out, "広告停止候補"), file_name=f"Amazon広告_停止候補_{sel_ad_ym}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_ad_red_xlsx")
            render_universal_table(red_out, max_h=340)
        else:
            st.success("✅ 現在配信中の赤字キャンペーンはありません。")

        st.markdown("---")
        st.markdown(f"##### 🌟 ② 日予算・検索上部入札を引き上げるべき主力キャンペーン（有効・ROAS {ad_star_roas}倍以上・検索上部露出5%未満）")
        star_list = eval_df[eval_df["判定"] == "🌟 増額チャンス"].sort_values("広告純利益", ascending=False).reset_index(drop=True)
        if not star_list.empty:
            star_cols = ["チャネル", "商品コード", "キャンペーン名", "日予算", "広告費用", "広告売上", "ROAS表示", "前回比ROAS", "損益分岐ROAS", "広告純利益", "購入数", "CPC", "CVR", "検索上部IS", "原価根拠"]
            star_out = star_list[star_cols].rename(columns={"ROAS表示": "ROAS"})
            star_out.insert(0, "順位", range(1, len(star_out) + 1))
            s_c1, s_c2 = st.columns([3.8, 1.2])
            with s_c1:
                st.markdown(f"<div class='total-card' style='border-left-color:#16a34a;'><b>増額チャンス:</b> {len(star_list)} 件 &nbsp;|&nbsp; <b>売上計:</b> ¥{int(star_list['広告売上'].sum()):,} &nbsp;|&nbsp; <b>平均ROAS:</b> <b>{(star_list['広告売上'].sum()/max(1, star_list['広告費用'].sum())):.2f}倍</b> &nbsp;|&nbsp; <b>推定純利益:</b> <span style='color:#16a34a; font-weight:bold;'>¥{int(star_list['広告純利益'].sum()):+,}</span></div>", unsafe_allow_html=True)
            with s_c2:
                st.download_button("📥 増額候補Excel", data=generate_excel_bytes(star_out, "広告増額チャンス"), file_name=f"Amazon広告_増額チャンス_{sel_ad_ym}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True, key="dl_ad_star_xlsx")
            render_universal_table(star_out, max_h=380)
        else:
            st.info("現在の基準に該当する増額チャンスはありません。パラメータのROAS下限を下げて確認してください。")

    elif ad_sub_view.startswith("📰"):
        st.markdown(f"##### 📰 ROAS変動NEWS 全件一覧（{compare_banner_label or '比較基準待ち'}）")
        if not selected_prev_snap or news_diff_df.empty:
            st.info("比較できる過去データとの差分がまだありません。同月のCSVを更新するか、前月ファイルを `広告済み` フォルダへ配置すると自動比較されます。")
        else:
            nd_f1, nd_f2, nd_f3 = st.columns([1.8, 1.2, 1.2])
            with nd_f1:
                nd_mode = st.radio("絞り込み", ["🔥 大きな変動NEWSのみ（悪化＋改善）", "🔻 悪化NEWSのみ", "🔺 改善NEWSのみ", "📋 変動あり全件"], horizontal=True, key="ad_nd_mode_radio")
            with nd_f2:
                nd_ch = st.selectbox("チャネル", ["（すべて）", "ベンダー", "セラー"], key="ad_nd_ch_sel")

            if nd_mode.startswith("🔥"):
                work_nd = pd.DataFrame(bad_news_list + good_news_list)
            elif nd_mode.startswith("🔻"):
                work_nd = pd.DataFrame(bad_news_list)
            elif nd_mode.startswith("🔺"):
                work_nd = pd.DataFrame(good_news_list)
            else:
                work_nd = news_diff_df.copy()

            if not work_nd.empty and nd_ch != "（すべて）":
                work_nd = work_nd[work_nd["チャネル"] == nd_ch]

            if not work_nd.empty:
                nd_cols = ["NEWS区分", "チャネル", "状態", "商品コード", "キャンペーン名", "前回ROAS", "今回ROAS", "ROAS変動", "変化率", "要因メモ", "今回費用", "費用増減", "今回売上", "売上増減", "今回純利益", "純利益増減"]
                nd_out = work_nd[[c for c in nd_cols if c in work_nd.columns]].reset_index(drop=True)
                nd_out.insert(0, "番号", range(1, len(nd_out) + 1))
                with nd_f3:
                    st.write("")
                    st.download_button(
                        "📥 変動NEWS一覧をExcel保存",
                        data=generate_excel_bytes(nd_out, "ROAS変動NEWS"),
                        file_name=f"Amazon広告_ROAS変動NEWS_{sel_ad_ym}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="dl_ad_news_diff_xlsx"
                    )
                render_universal_table(nd_out, max_h=540)
            else:
                st.info("該当する変動NEWSはありません。")

            with st.expander(f"📚 {sel_ad_ym} の日々更新スナップショット履歴（1年自動ローテーション）", expanded=False):
                same_all = [h for h in ad_hist_list if str(h.get("ym", "") or "") == sel_ad_ym]
                if same_all:
                    hist_tbl = pd.DataFrame([
                        {
                            "履歴": "最新" if i == 0 else f"{i}回前",
                            "月度": h.get("ym", "-"),
                            "記録日時": h.get("saved_at", ""),
                            "広告費用計": int(h.get("summary", {}).get("total_spend", 0)),
                            "広告売上計": int(h.get("summary", {}).get("total_sales", 0)),
                            "ROAS": f"{float(h.get('summary', {}).get('total_roas', 0)):.2f}倍",
                            "平均CPC": f"{float(h.get('summary', {}).get('avg_cpc', 0)):.1f}円",
                            "平均CVR": f"{float(h.get('summary', {}).get('avg_cvr', 0)):.1f}%",
                        }
                        for i, h in enumerate(same_all)
                    ])
                    render_universal_table(hist_tbl, max_h=240)

    elif ad_sub_view.startswith("⚖️"):
        st.markdown("##### ⚖️ ベンダー広告 × セラー広告 重複出稿SKUチェック（自社競合の洗い出し）")
        sp_pos = eval_df[(eval_df["広告費用"] > 0) & (eval_df["商品コード"] != "")]
        v_g = sp_pos[sp_pos["チャネル"] == "ベンダー"].groupby("商品コード", as_index=False).agg(
            V費用=("広告費用", "sum"), V売上=("広告売上", "sum"), V純利益=("広告純利益", "sum"), V有効=("状態", lambda x: int((x == "有効").sum()))
        )
        s_g = sp_pos[sp_pos["チャネル"] == "セラー"].groupby("商品コード", as_index=False).agg(
            S費用=("広告費用", "sum"), S売上=("広告売上", "sum"), S純利益=("広告純利益", "sum"), S有効=("状態", lambda x: int((x == "有効").sum()))
        )
        ov_df = pd.merge(v_g, s_g, on="商品コード", how="inner")
        if not ov_df.empty:
            ov_df["商品名"] = ov_df["商品コード"].map(lambda c: jan_title_dict.get(c, ""))
            ov_df["V_ROAS"] = ov_df.apply(lambda r: f"{(r['V売上']/r['V費用']):.2f}倍" if r["V費用"] > 0 else "-", axis=1)
            ov_df["S_ROAS"] = ov_df.apply(lambda r: f"{(r['S売上']/r['S費用']):.2f}倍" if r["S費用"] > 0 else "-", axis=1)
            ov_df["合計費用"] = ov_df["V費用"] + ov_df["S費用"]
            def _ov_rec(r):
                if r["V売上"] == 0 and r["S売上"] == 0:
                    return "🚨 両方売上0（両方停止）"
                if r["V売上"] == 0 and r["S売上"] > 0:
                    return "🛒 セラーへ一本化"
                if r["S売上"] == 0 and r["V売上"] > 0:
                    return "🏢 ベンダーへ一本化"
                return "🏢 ベンダー優勢" if r["V純利益"] >= r["S純利益"] else "🛒 セラー優勢"
            ov_df["整理方針"] = ov_df.apply(_ov_rec, axis=1)
            ov_df = ov_df.sort_values("合計費用", ascending=False).reset_index(drop=True)
            ov_df.insert(0, "番号", range(1, len(ov_df) + 1))
            ov_show = ov_df[["番号", "整理方針", "商品コード", "商品名", "V有効", "V費用", "V売上", "V_ROAS", "V純利益", "S有効", "S費用", "S売上", "S_ROAS", "S純利益"]]
            st.markdown(f"<div class='total-card'><b>両チャネル重複出稿SKU:</b> <span style='color:#d93025; font-weight:bold;'>{len(ov_df)} 品番</span> &nbsp;|&nbsp; <b>重複合計広告費:</b> ¥{int(ov_df['合計費用'].sum()):,}</div>", unsafe_allow_html=True)
            render_universal_table(ov_show, max_h=480)
        else:
            st.success("✅ ベンダー・セラー間で費用が重複しているSKUはありません。")

    elif ad_sub_view.startswith("📊"):
        st.markdown("##### 📊 ROAS帯別 パフォーマンス集計（どこで稼いで・どこで損しているか）")
        band_ch_filter = st.radio("集計対象チャネル", ["合計（ベンダー＋セラー）", "ベンダーのみ", "セラーのみ"], horizontal=True, key="ad_band_ch_radio")
        b_src = eval_df if band_ch_filter.startswith("合計") else eval_df[eval_df["チャネル"] == ("ベンダー" if "ベンダー" in band_ch_filter else "セラー")]
        b_agg = b_src.groupby("ROAS帯", as_index=False).agg(
            件数=("キャンペーン名", "count"),
            有効件数=("状態", lambda x: int((x == "有効").sum())),
            広告費用=("広告費用", "sum"),
            広告売上=("広告売上", "sum"),
            推定粗利額=("推定粗利額", "sum"),
            広告純利益=("広告純利益", "sum"),
            購入数=("購入数", "sum"),
            クリック数=("クリック数", "sum"),
        ).sort_values("ROAS帯")
        tot_b_sp = max(1, b_agg["広告費用"].sum())
        tot_b_sl = max(1, b_agg["広告売上"].sum())
        b_agg["ROAS"] = b_agg.apply(lambda r: f"{(r['広告売上']/r['広告費用']):.2f}倍" if r["広告費用"] > 0 else "-", axis=1)
        b_agg["ACOS"] = b_agg.apply(lambda r: f"{(r['広告費用']/r['広告売上']*100):.1f}%" if r["広告売上"] > 0 else "-", axis=1)
        b_agg["費用構成比"] = b_agg["広告費用"].map(lambda x: f"{x/tot_b_sp*100:.1f}%")
        b_agg["売上構成比"] = b_agg["広告売上"].map(lambda x: f"{x/tot_b_sl*100:.1f}%")
        render_universal_table(b_agg[["ROAS帯", "件数", "有効件数", "広告費用", "費用構成比", "広告売上", "売上構成比", "ROAS", "ACOS", "推定粗利額", "広告純利益", "購入数", "クリック数"]], max_h=380)

    else:
        st.markdown("##### 📆 月別推移・前月比較サマリー（直近1年分を自動集計）")
        st.caption("※`アマゾン売上`（進行中）と `アマゾン売上\\広告済み`（完了分）に格納されている直近12ヶ月分の広告CSVを自動集計しています。")
        m_trend_rows = []
        # 古い月から順に計算して前月比を付与し、最後に新しい月を上へ並べる
        prev_m_roas = None
        for ym_k in sorted(avail_ad_yms):
            ev_m = _eval_month_bundle(monthly_ad_map[ym_k])
            if ev_m.empty:
                continue
            sp_m = int(ev_m["広告費用"].sum())
            sl_m = int(ev_m["広告売上"].sum())
            gp_m = int(ev_m["推定粗利額"].sum())
            np_m = int(ev_m["広告純利益"].sum())
            clk_m = int(ev_m["クリック数"].sum())
            ord_m = int(ev_m["購入数"].sum())
            roas_m = (sl_m / sp_m) if sp_m > 0 else 0.0
            acos_m = (sp_m / sl_m * 100.0) if sl_m > 0 else 0.0
            vm = ev_m[ev_m["チャネル"] == "ベンダー"]
            sm = ev_m[ev_m["チャネル"] == "セラー"]
            vr_m = (vm["広告売上"].sum() / vm["広告費用"].sum()) if vm["広告費用"].sum() > 0 else 0.0
            sr_m = (sm["広告売上"].sum() / sm["広告費用"].sum()) if sm["広告費用"].sum() > 0 else 0.0
            if prev_m_roas is None or prev_m_roas <= 0:
                mom_str = "-"
            else:
                dm = roas_m - prev_m_roas
                mom_str = f"🔺+{dm:.2f}倍" if dm > 0.05 else (f"🔻{dm:.2f}倍" if dm < -0.05 else "→±0.00")
            prev_m_roas = roas_m

            m_trend_rows.append({
                "月度": ym_k,
                "区分": "📦 広告済み" if monthly_ad_map[ym_k].get("archived") else "🔥 進行中",
                "広告費用": sp_m,
                "広告売上": sl_m,
                "ROAS": f"{roas_m:.2f}倍",
                "前回比ROAS": mom_str,
                "ACOS": f"{acos_m:.1f}%",
                "推定粗利額": gp_m,
                "広告純利益": np_m,
                "ベンダーROAS": f"{vr_m:.2f}倍" if vm["広告費用"].sum() > 0 else "-",
                "セラーROAS": f"{sr_m:.2f}倍" if sm["広告費用"].sum() > 0 else "-",
                "平均CPC": f"{(sp_m/clk_m):.1f}円" if clk_m > 0 else "-",
                "平均CVR": f"{(ord_m/clk_m*100):.1f}%" if clk_m > 0 else "-",
                "購入数": ord_m,
            })

        if m_trend_rows:
            mt_df = pd.DataFrame(m_trend_rows[::-1])
            mc1, mc2 = st.columns([3.8, 1.2])
            with mc1:
                st.markdown(
                    f"<div class='total-card'><b>集計対象:</b> 直近 {len(mt_df)} ヶ月 &nbsp;|&nbsp; "
                    f"<b>期間広告費計:</b> ¥{int(mt_df['広告費用'].sum()):,} &nbsp;|&nbsp; "
                    f"<b>期間広告売上計:</b> ¥{int(mt_df['広告売上'].sum()):,} &nbsp;|&nbsp; "
                    f"<b>期間推定純利益計:</b> <span style='color:#16a34a; font-weight:bold;'>¥{int(mt_df['広告純利益'].sum()):+,}</span></div>",
                    unsafe_allow_html=True
                )
            with mc2:
                st.download_button(
                    "📥 月別推移をExcel保存",
                    data=generate_excel_bytes(mt_df, "Amazon広告_月別推移"),
                    file_name=f"Amazon広告_月別推移_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="dl_ad_monthly_trend_xlsx"
                )
            render_universal_table(mt_df, max_h=440)
        else:
            st.info("月別推移データがありません。")

    st.stop()
