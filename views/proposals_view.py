import io
import json
import os
import re
import time
from datetime import datetime

import pandas as pd
import streamlit as st

from core.normalizers import (
    STAFF_MAP,
    _now_jst_safe,
)
from exports.excel_export import generate_excel_bytes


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


PROPOSAL_STATUS_LIST = [
    "起案中",
    "市場調査中",
    "原価・仕様検討",
    "サンプル確認",
    "営業預かり",
    "上長確認",
    "採用・商品化",
    "ヒット商品化",
    "見送り",
]

PROPOSAL_POINT_MAP = {
    "起案中": 1,
    "見送り": 1,
    "市場調査中": 10,
    "原価・仕様検討": 10,
    "サンプル確認": 10,
    "営業預かり": 10,
    "上長確認": 10,
    "採用・商品化": 25,
    "ヒット商品化": 50,
}

PROPOSAL_CLOSED_STATUSES = {"採用・商品化", "ヒット商品化", "見送り"}


def _get_proposal_stale_days(item):
    if item.get("status") in PROPOSAL_CLOSED_STATUSES:
        return None
    raw_dt = str(item.get("updated_at", "") or "").strip()
    if not raw_dt:
        return None
    try:
        dt_val = pd.to_datetime(raw_dt, errors="coerce")
        if pd.isna(dt_val):
            return None
        diff_days = (datetime.now() - dt_val.to_pydatetime().replace(tzinfo=None)).days
        return max(0, diff_days)
    except Exception:
        return None


def _get_proposal_ym(item):
    t_dt = str(item.get("target_date", "") or "").strip()
    m1 = re.search(r'(20\d{2})[-/年](\d{1,2})', t_dt)
    if m1:
        return f"{m1.group(1)}-{int(m1.group(2)):02d}"
    u_dt = str(item.get("updated_at", "") or "").strip()
    m2 = re.search(r'(20\d{2})[-/年](\d{1,2})', u_dt)
    if m2:
        return f"{m2.group(1)}-{int(m2.group(2)):02d}"
    return "年月不明"


def _fetch_proposal_file_from_gdrive(ctx, rel_path):
    PROP_FILES_CACHE_DIR = os.path.join(ctx['GDRIVE_SYNC_DIR'], 'proposal_files')
    os.makedirs(PROP_FILES_CACHE_DIR, exist_ok=True)
    BASE_SHARE = ctx['BASE_SHARE']
    get_gdrive_service_and_folder = ctx['get_gdrive_service_and_folder']
    if not rel_path:
        return ""
    norm_rel = str(rel_path).replace("\\", "/").strip("/")
    safe_name = re.sub(r'[\\/:*?"<>|]', '_', norm_rel)
    local_cache_path = os.path.join(PROP_FILES_CACHE_DIR, safe_name)
    if os.path.exists(local_cache_path) and os.path.getsize(local_cache_path) > 0:
        return local_cache_path

    g_local = os.path.join(BASE_SHARE, "商品提案", norm_rel.replace("/", os.sep))
    if os.path.exists(g_local):
        return g_local

    service, root_folder_id = get_gdrive_service_and_folder()
    if not service or not root_folder_id:
        return ""
    try:
        from googleapiclient.http import MediaIoBaseDownload
        parts = ["商品提案"] + [p for p in norm_rel.split("/") if p]
        curr_parent = root_folder_id

        for idx, part_name in enumerate(parts):
            esc_name = part_name.replace("'", "\\'")
            is_last = (idx == len(parts) - 1)
            if is_last:
                q = f"'{curr_parent}' in parents and name = '{esc_name}' and trashed = false"
            else:
                q = f"'{curr_parent}' in parents and name = '{esc_name}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
            res = service.files().list(
                q=q,
                fields="files(id, name, mimeType)",
                supportsAllDrives=True,
                includeItemsFromAllDrives=True
            ).execute().get("files", [])
            if not res:
                return ""
            if is_last:
                fid = res[0]["id"]
                req = service.files().get_media(fileId=fid, supportsAllDrives=True)
                fh = io.BytesIO()
                dl = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = dl.next_chunk()
                with open(local_cache_path, "wb") as f_out:
                    f_out.write(fh.getvalue())
                return local_cache_path
            else:
                curr_parent = res[0]["id"]
    except Exception:
        return ""
    return ""


def _is_valid_proposal_drive_item(rel_path, file_name=""):
    """
    Googleドライブの『商品提案』フォルダ配下から、本来の商品提案資料のみを厳密抽出する純粋関数。
    【確定ルール】
      1) 拡張子が Excel (.xlsx / .xls) または PDF (.pdf) であること
      2) 没・ボツフォルダ（没 / botu / ボツ）配下でないこと
      3) 以下のいずれかを満たすこと：
         - ファイル名に「商品提案」が記載されている
         - 親フォルダ（相対パス）に「新商品の提案資料は」が記載されている
    """
    norm_p = str(rel_path or "").replace("\\", "/").strip("/")
    fn = str(file_name or (norm_p.rsplit("/", 1)[-1] if norm_p else "")).strip()
    ext = os.path.splitext(fn or norm_p)[1].lower()
    if ext not in (".xlsx", ".xls", ".pdf"):
        return False

    dir_parts = [seg.strip().lower() for seg in norm_p.split("/")[:-1] if seg.strip()]
    if any(seg in ("没", "botu", "ボツ") for seg in dir_parts):
        return False

    return ("商品提案" in fn) or ("新商品の提案資料は" in norm_p)


@st.cache_data(show_spinner=False, max_entries=1)
def _parse_drive_extracted_proposals_cached(cp_path, cp_mtime, cp_size):
    try:
        with open(cp_path, "r", encoding="utf-8") as fp:
            data = json.load(fp)
        raw_items = data.get("items", []) if isinstance(data, dict) else (data if isinstance(data, list) else [])
        converted = []
        for idx, it in enumerate(raw_items, 1):
            if not isinstance(it, dict):
                continue
            if it.get("missing"):
                continue
            rel_p = str(it.get("rel_path", "") or "").strip()
            fname = str(it.get("file_name", "") or "").strip()
            if not _is_valid_proposal_drive_item(rel_p, fname):
                continue
            ext_u = str(it.get("ext", "") or "").upper()
            ym_s = str(it.get("ym") or "").strip()
            short_ym = ym_s.replace("-", "")[2:] if len(ym_s) >= 7 else "DRV"
            pid = f"{short_ym}-{idx:03d}"
            par_obj = {
                "prop_id": pid,
                "prod_name": str(it.get("title") or os.path.splitext(fname)[0] or pid).strip(),
                "staff": str(it.get("member") or "未設定").strip(),
                "status": "起案中",
                "target_date": ym_s,
                "memo": "",
                "comments": [],
                "likes": [],
                "img_file": "",
                "excel_file": "",
                "pdf_file": "",
                "drive_rel_path": rel_p,
                "drive_ext": ext_u,
                "file_name": fname,
                "updated_at": str(it.get("updated_at") or "").strip(),
                "from_drive_scan": True,
            }
            converted.append(par_obj)

            sheets_in_json = it.get("sheets") or []
            if isinstance(sheets_in_json, list):
                for s_i, s_nm in enumerate(sheets_in_json, 1):
                    ch_obj = dict(par_obj)
                    ch_obj["prop_id"] = f"{pid}-S{s_i:02d}"
                    ch_obj["parent_id"] = pid
                    ch_obj["sheet_name"] = str(s_nm)
                    ch_obj["prod_name"] = str(s_nm)
                    ch_obj["comments"] = []
                    ch_obj["likes"] = []
                    converted.append(ch_obj)
        return converted, str(data.get("updated_at", "") if isinstance(data, dict) else "")
    except Exception:
        return [], ""


def _infer_proposal_ym_from_path(rel_path, mtime_dt=None):
    """商品提案フォルダの相対パス・ファイル名から年月（YYYY-MM）を推定する（フォルダ階層の6桁YYYYMMを最優先）"""
    s = str(rel_path or "").replace("\\", "/")
    dir_part = s.rsplit("/", 1)[0] if "/" in s else ""
    # 0) フォルダ階層の6桁 YYYYMM（例: 2026/202612/...）を最優先
    if dir_part:
        m_dir6 = re.search(r'(?:^|[/_\-\s])(20\d{2})(0[1-9]|1[0-2])(?:$|[/_\-\s年])', dir_part)
        if m_dir6:
            return f"{m_dir6.group(1)}-{m_dir6.group(2)}"
        m_dir_full = re.search(r'(20\d{2})\s*[-/_年\.]\s*(\d{1,2})(?:\s*月)?(?:\D|$)', dir_part)
        if m_dir_full:
            y, mo = int(m_dir_full.group(1)), int(m_dir_full.group(2))
            if 1 <= mo <= 12:
                return f"{y:04d}-{mo:02d}"
    # 1) フルパス内の6桁 YYYYMM（例: 202612）
    m_all6 = re.search(r'(?:^|[/_\-\s])(20\d{2})(0[1-9]|1[0-2])(?:$|[/_\-\s年\.])', s)
    if m_all6:
        return f"{m_all6.group(1)}-{m_all6.group(2)}"
    # 2) 明示的な YYYY-MM / YYYY年MM月 / YYYY/MM / YYYY_MM
    m_full = re.search(r'(20\d{2})\s*[-/_年\.]\s*(\d{1,2})(?:\s*月)?(?:\D|$)', s)
    if m_full:
        y, mo = int(m_full.group(1)), int(m_full.group(2))
        if 1 <= mo <= 12:
            return f"{y:04d}-{mo:02d}"
    # 3) パス内に年(20XX)と別階層に「12月」がある場合（例: 2026年/12月/xxx.xlsx）
    m_yr = re.search(r'(20\d{2})', s)
    m_mo = re.search(r'(?:^|[/_\-\s（(])(1[0-2]|0?[1-9])月', s)
    if m_mo:
        yr = int(m_yr.group(1)) if m_yr else (mtime_dt.year if mtime_dt else _now_jst_safe().year)
        return f"{yr:04d}-{int(m_mo.group(1)):02d}"
    # 4) 4桁コンパクト表記（2612 / 26年12月）
    m_s2 = re.search(r'(?:^|[/_\-\s])(2[4-9])年?(1[0-2]|0[1-9])(?:月|[/_\-\s.]|$)', s)
    if m_s2:
        return f"20{m_s2.group(1)}-{m_s2.group(2)}"
    if mtime_dt is not None:
        return mtime_dt.strftime("%Y-%m")
    return _now_jst_safe().strftime("%Y-%m")


def _infer_proposal_member_from_path(rel_path):
    """相対パス・ファイル名から担当者名を自動推定する（長い名前を優先し『水原』が『原』に誤一致するのを防止）"""
    s = str(rel_path or "")
    for nm in sorted({str(v).strip() for v in STAFF_MAP.values() if str(v).strip()}, key=len, reverse=True):
        if nm in s:
            return nm
    return "未設定"


def _extract_excel_sheet_names_fast(file_path):
    """Excelファイルからシート名一覧を高速・安全に取得する（ロック残し防止）"""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".xlsx":
        try:
            import openpyxl
            wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
            try:
                return [str(n) for n in wb.sheetnames]
            finally:
                wb.close()
        except Exception:
            pass
    try:
        with pd.ExcelFile(file_path) as xf:
            return [str(n) for n in xf.sheet_names]
    except Exception:
        return []


def _merge_scanned_proposal_items(existing_items, scanned_items, mark_missing=True):
    """
    既存の proposals_drive_cache.json のアイテム順序を100%維持しつつ、
    新規追加ファイル（12月分等）を末尾に追記・既存ファイルのシート/更新日時/年月を最新化し、
    ドライブから削除されたファイルには missing=True を立てて非表示化する純粋関数。
    ※順序維持により既存 prop_id（例: 2611-001）とコメント・ステータスの紐づけズレを完全防止。
    """
    def _norm_rel(p):
        return str(p or "").replace("\\", "/").strip("/").lower()

    merged = [dict(it) for it in (existing_items or []) if isinstance(it, dict)]
    by_rel = {}
    for idx, it in enumerate(merged):
        rk = _norm_rel(it.get("rel_path", ""))
        if rk:
            by_rel[rk] = idx

    added = 0
    updated = 0
    seen_scanned = set()
    new_additions = []
    for sc in (scanned_items or []):
        if not isinstance(sc, dict):
            continue
        rk = _norm_rel(sc.get("rel_path", ""))
        if not rk:
            continue
        seen_scanned.add(rk)
        if rk in by_rel:
            ex = merged[by_rel[rk]]
            changed = False
            if ex.get("missing"):
                ex["missing"] = False
                changed = True
            sc_upd = str(sc.get("updated_at") or "").strip()
            if sc_upd and sc_upd != str(ex.get("updated_at") or "").strip():
                ex["updated_at"] = sc_upd
                changed = True
            sc_sheets = sc.get("sheets") or []
            if sc_sheets and list(sc_sheets) != list(ex.get("sheets") or []):
                ex["sheets"] = list(sc_sheets)
                changed = True
            sc_ym = str(sc.get("ym") or "").strip()
            if sc_ym and sc_ym != str(ex.get("ym") or "").strip():
                ex["ym"] = sc_ym
                changed = True
            if str(ex.get("member") or "").strip() in ("", "未設定") and str(sc.get("member") or "").strip() not in ("", "未設定"):
                ex["member"] = sc["member"]
                changed = True
            if changed:
                updated += 1
        else:
            new_it = dict(sc)
            new_it["missing"] = False
            new_additions.append(new_it)
            by_rel[rk] = -1
            added += 1

    # フルスキャン結果に存在しない既存ファイル（ドライブから削除済み）は順序を保ったまま missing=True に設定
    if mark_missing and scanned_items is not None:
        for ex in merged:
            rk = _norm_rel(ex.get("rel_path", ""))
            if rk and rk not in seen_scanned and not ex.get("missing"):
                ex["missing"] = True
                updated += 1

    new_additions.sort(key=lambda x: (str(x.get("ym") or ""), str(x.get("rel_path") or "")))
    merged.extend(new_additions)
    return merged, added, updated


def _load_raw_proposals_drive_cache_items(ctx):
    candidates = [
        os.path.join(ctx['BASE_SHARE'], 'proposals_drive_cache.json'),
        os.path.join(ctx['GDRIVE_SYNC_DIR'], 'proposals_drive_cache.json'),
        os.path.join(ctx['BASE_DIR'], 'proposals_drive_cache.json'),
    ]
    best_items = []
    best_mtime = -1.0
    for cp in candidates:
        if os.path.exists(cp):
            try:
                mt = os.path.getmtime(cp)
                if mt >= best_mtime:
                    with open(cp, "r", encoding="utf-8") as fp:
                        raw = json.load(fp)
                    its = raw.get("items", []) if isinstance(raw, dict) else (raw if isinstance(raw, list) else [])
                    if isinstance(its, list):
                        best_items = its
                        best_mtime = mt
            except Exception:
                continue
    return best_items


def _count_unindexed_local_proposal_files(ctx):
    """ローカル『商品提案』フォルダの新規追加・削除済み・年月ズレを高速確認（Excelは開かない）"""
    prop_root = os.path.join(ctx.get('BASE_SHARE', ''), '商品提案')
    if not prop_root or not os.path.isdir(prop_root):
        return 0
    existing = _load_raw_proposals_drive_cache_items(ctx)
    active_known = {
        str(x.get("rel_path", "")).replace("\\", "/").strip("/").lower(): x
        for x in existing
        if isinstance(x, dict) and not x.get("missing")
    }
    valid_exts = {".xlsx", ".xls", ".pdf", ".png", ".jpg", ".jpeg"}
    disk_rels = set()
    diff_cnt = 0
    try:
        for cur_dir, dir_names, file_names in os.walk(prop_root):
            dir_names[:] = [d for d in dir_names if not d.startswith((".", "_"))]
            for fn in file_names:
                if fn.startswith(("~$", ".")):
                    continue
                ext = os.path.splitext(fn)[1].lower()
                if ext not in valid_exts:
                    continue
                rel = os.path.relpath(os.path.join(cur_dir, fn), prop_root).replace("\\", "/").strip("/")
                if not _is_valid_proposal_drive_item(rel, fn):
                    continue
                rk = rel.lower()
                disk_rels.add(rk)
                if rk not in active_known:
                    diff_cnt += 1
                else:
                    # フォルダ年月（例: 2026/202612/...）とのズレがあれば自動補正対象にする
                    ex_ym = str(active_known[rk].get("ym") or "").strip()
                    inf_ym = _infer_proposal_ym_from_path(rel)
                    if ex_ym and inf_ym and ex_ym != inf_ym:
                        diff_cnt += 1
        # ドライブから削除されたファイルがあるかも検知
        for rk in active_known.keys():
            if rk and rk not in disk_rels:
                diff_cnt += 1
    except Exception:
        return 0
    return diff_cnt


def scan_and_rebuild_proposals_drive_cache(ctx):
    """
    Googleドライブ（ローカルGドライブ直結 or Drive API）の「商品提案」フォルダを再帰スキャンし、
    12月等の新規追加ファイル・シート名を proposals_drive_cache.json へ安全に追記・同期する。
    """
    existing_items = _load_raw_proposals_drive_cache_items(ctx)
    ex_by_rel = {
        str(x.get("rel_path", "")).replace("\\", "/").strip("/").lower(): x
        for x in existing_items
        if isinstance(x, dict) and x.get("rel_path")
    }
    valid_exts = {".xlsx", ".xls", ".pdf", ".png", ".jpg", ".jpeg"}
    scanned = []
    source_lbl = ""

    prop_root = os.path.join(ctx.get("BASE_SHARE", ""), "商品提案")
    if prop_root and os.path.isdir(prop_root):
        source_lbl = "ローカルGドライブ（商品提案フォルダ）"
        for cur_dir, dir_names, file_names in os.walk(prop_root):
            dir_names[:] = [d for d in dir_names if not d.startswith((".", "_"))]
            for fn in file_names:
                if fn.startswith(("~$", ".")):
                    continue
                ext = os.path.splitext(fn)[1].lower()
                if ext not in valid_exts:
                    continue
                full_p = os.path.join(cur_dir, fn)
                rel = os.path.relpath(full_p, prop_root).replace("\\", "/").strip("/")
                if not _is_valid_proposal_drive_item(rel, fn):
                    continue
                try:
                    mtime_dt = datetime.fromtimestamp(os.path.getmtime(full_p))
                    upd_str = mtime_dt.strftime("%Y/%m/%d %H:%M")
                except Exception:
                    mtime_dt = None
                    upd_str = _now_jst_safe().strftime("%Y/%m/%d %H:%M")

                ex_hit = ex_by_rel.get(rel.lower())
                sheets = []
                if ext in (".xlsx", ".xls"):
                    if ex_hit and str(ex_hit.get("updated_at") or "") == upd_str and (ex_hit.get("sheets") or []):
                        sheets = list(ex_hit.get("sheets") or [])
                    else:
                        sheets = _extract_excel_sheet_names_fast(full_p)

                scanned.append({
                    "rel_path": rel,
                    "file_name": fn,
                    "ext": ext.lstrip(".").lower(),
                    "ym": _infer_proposal_ym_from_path(rel, mtime_dt=mtime_dt),
                    "title": os.path.splitext(fn)[0].strip(),
                    "member": _infer_proposal_member_from_path(rel),
                    "updated_at": upd_str,
                    "sheets": sheets,
                })
    else:
        # クラウド環境（Streamlit Cloud等）：Google Drive API で「商品提案」フォルダを再帰スキャン
        get_gdrive_service_and_folder = ctx.get("get_gdrive_service_and_folder")
        service, root_fid = get_gdrive_service_and_folder() if callable(get_gdrive_service_and_folder) else (None, None)
        if not service or not root_fid:
            return {"ok": False, "total": len(existing_items), "added": 0, "updated": 0, "source": "未接続", "message": "Googleドライブへ接続できませんでした。"}
        source_lbl = "Google Drive API（商品提案フォルダ）"
        try:
            q_root = f"'{root_fid}' in parents and name = '商品提案' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
            r_folders = service.files().list(
                q=q_root, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True
            ).execute().get("files", [])
            if not r_folders:
                return {"ok": False, "total": len(existing_items), "added": 0, "updated": 0, "source": source_lbl, "message": "Googleドライブに「商品提案」フォルダが見つかりませんでした。"}
            prop_fid = r_folders[0]["id"]

            def _walk_drive_folder(fid, prefix=""):
                page_tok = None
                while True:
                    resp = service.files().list(
                        q=f"'{fid}' in parents and trashed = false",
                        fields="nextPageToken, files(id, name, mimeType, modifiedTime)",
                        pageSize=200,
                        pageToken=page_tok,
                        supportsAllDrives=True,
                        includeItemsFromAllDrives=True,
                    ).execute()
                    for f_it in resp.get("files", []):
                        nm = str(f_it.get("name", "") or "")
                        if not nm or nm.startswith(("~$", ".")):
                            continue
                        mt = str(f_it.get("mimeType", "") or "")
                        rel_cur = f"{prefix}/{nm}" if prefix else nm
                        if mt == "application/vnd.google-apps.folder":
                            if not nm.startswith("_"):
                                _walk_drive_folder(f_it["id"], rel_cur)
                        else:
                            ext = os.path.splitext(nm)[1].lower()
                            if ext not in valid_exts:
                                continue
                            if not _is_valid_proposal_drive_item(rel_cur, nm):
                                continue
                            mod_raw = str(f_it.get("modifiedTime", "") or "")
                            mtime_dt = None
                            try:
                                mtime_dt = pd.to_datetime(mod_raw, utc=True).tz_convert("Asia/Tokyo").to_pydatetime().replace(tzinfo=None)
                                upd_str = mtime_dt.strftime("%Y/%m/%d %H:%M")
                            except Exception:
                                upd_str = _now_jst_safe().strftime("%Y/%m/%d %H:%M")

                            ex_hit = ex_by_rel.get(rel_cur.lower())
                            sheets = []
                            if ext in (".xlsx", ".xls"):
                                if ex_hit and str(ex_hit.get("updated_at") or "") == upd_str and (ex_hit.get("sheets") or []):
                                    sheets = list(ex_hit.get("sheets") or [])
                                else:
                                    dl_p = _fetch_proposal_file_from_gdrive(ctx, rel_cur)
                                    if dl_p and os.path.exists(dl_p):
                                        sheets = _extract_excel_sheet_names_fast(dl_p)

                            scanned.append({
                                "rel_path": rel_cur,
                                "file_name": nm,
                                "ext": ext.lstrip(".").lower(),
                                "ym": _infer_proposal_ym_from_path(rel_cur, mtime_dt=mtime_dt),
                                "title": os.path.splitext(nm)[0].strip(),
                                "member": _infer_proposal_member_from_path(rel_cur),
                                "updated_at": upd_str,
                                "sheets": sheets,
                            })
                    page_tok = resp.get("nextPageToken")
                    if not page_tok:
                        break

            _walk_drive_folder(prop_fid, "")
        except Exception as e_drv:
            return {"ok": False, "total": len(existing_items), "added": 0, "updated": 0, "source": source_lbl, "message": f"スキャンエラー: {e_drv}"}

    if not scanned:
        return {"ok": True, "total": len(existing_items), "added": 0, "updated": 0, "source": source_lbl, "message": "「商品提案」フォルダに対象ファイルが見つかりませんでした。"}

    merged_items, added_cnt, updated_cnt = _merge_scanned_proposal_items(existing_items, scanned)
    now_str = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    payload = {"updated_at": now_str, "items": merged_items}

    _atomic_write_json = ctx.get("_atomic_write_json")
    _mirror_json_to_sync_cache = ctx.get("_mirror_json_to_sync_cache")
    upload_file_to_gdrive = ctx.get("upload_file_to_gdrive")

    saved_path = ""
    target_candidates = []
    if ctx.get("BASE_SHARE") and os.path.isdir(ctx["BASE_SHARE"]):
        target_candidates.append(os.path.join(ctx["BASE_SHARE"], "proposals_drive_cache.json"))
    if ctx.get("GDRIVE_SYNC_DIR"):
        os.makedirs(ctx["GDRIVE_SYNC_DIR"], exist_ok=True)
        target_candidates.append(os.path.join(ctx["GDRIVE_SYNC_DIR"], "proposals_drive_cache.json"))
    if ctx.get("BASE_DIR"):
        target_candidates.append(os.path.join(ctx["BASE_DIR"], "proposals_drive_cache.json"))

    for tp in target_candidates:
        try:
            if callable(_atomic_write_json):
                _atomic_write_json(tp, payload, keep_backups=2)
            else:
                with open(tp, "w", encoding="utf-8") as fp:
                    json.dump(payload, fp, ensure_ascii=False, indent=2)
            if not saved_path:
                saved_path = tp
        except Exception:
            continue

    if callable(_mirror_json_to_sync_cache):
        try:
            _mirror_json_to_sync_cache(payload, "proposals_drive_cache.json")
        except Exception:
            pass
    if saved_path and callable(upload_file_to_gdrive):
        try:
            upload_file_to_gdrive(saved_path, "proposals_drive_cache.json")
        except Exception:
            pass

    try:
        _parse_drive_extracted_proposals_cached.clear()
    except Exception:
        pass

    return {
        "ok": True,
        "total": len(merged_items),
        "added": added_cnt,
        "updated": updated_cnt,
        "source": source_lbl,
        "message": f"✅ {source_lbl}をスキャン完了！（新規追加: {added_cnt}件 ／ 更新: {updated_cnt}件 ／ 合計: {len(merged_items)}ファイル）",
    }


def load_drive_extracted_proposals(ctx):
    PROPOSALS_DRIVE_CACHE_CANDIDATES = [
        os.path.join(ctx['BASE_SHARE'], 'proposals_drive_cache.json'),
        os.path.join(ctx['GDRIVE_SYNC_DIR'], 'proposals_drive_cache.json'),
        os.path.join(ctx['BASE_DIR'], 'proposals_drive_cache.json'),
    ]
    existing_paths = []
    for cp in PROPOSALS_DRIVE_CACHE_CANDIDATES:
        if os.path.exists(cp):
            try:
                existing_paths.append((os.path.getmtime(cp), cp))
            except Exception:
                pass
    existing_paths.sort(key=lambda x: x[0], reverse=True)
    for _, cp in existing_paths:
        try:
            converted, up_at = _parse_drive_extracted_proposals_cached(cp, os.path.getmtime(cp), os.path.getsize(cp))
            if converted or up_at:
                return [dict(x) for x in converted], up_at
        except Exception:
            pass
    return [], ""


def _load_raw_saved_proposals(ctx, prefer_drive=False):
    SAVED_PROPOSALS_FILE = os.path.join(ctx['BASE_SHARE'], 'saved_proposals.json')
    LOCAL_PROPOSALS_FILE = os.path.join(ctx['BASE_DIR'], 'saved_proposals.json')
    GDRIVE_SYNC_DIR = ctx['GDRIVE_SYNC_DIR']
    _fetch_latest_json_from_gdrive = ctx['_fetch_latest_json_from_gdrive']
    _load_newest_json_from_paths = ctx['_load_newest_json_from_paths']
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive("saved_proposals.json", list)
        if remote is not None:
            return [p for p in remote if isinstance(p, dict) and "/" not in str(p.get("prop_id", ""))]
    loaded = _load_newest_json_from_paths(
        [SAVED_PROPOSALS_FILE, LOCAL_PROPOSALS_FILE, os.path.join(GDRIVE_SYNC_DIR, "saved_proposals.json")],
        expected_type=list
    )
    if not loaded:
        return []
    return [p for p in loaded if isinstance(p, dict) and "/" not in str(p.get("prop_id", ""))]


def load_saved_proposals(ctx, prefer_drive=False, include_deleted=False):
    saved_list = _load_raw_saved_proposals(ctx, prefer_drive=prefer_drive)
    # ドライブキャッシュから「ドライブ削除済み(missing)パス」と「最新年月マップ」を取得
    raw_drive_items = _load_raw_proposals_drive_cache_items(ctx)
    missing_rels = set()
    ym_by_rel = {}
    for rit in raw_drive_items:
        if not isinstance(rit, dict):
            continue
        rk = str(rit.get("rel_path", "") or "").replace("\\", "/").strip("/").lower()
        if not rk:
            continue
        if rit.get("missing"):
            missing_rels.add(rk)
        elif str(rit.get("ym", "") or "").strip():
            ym_by_rel[rk] = str(rit["ym"]).strip()

    deleted_ids = set()
    deleted_rels = set()
    active_saved = []
    for p in saved_list:
        if p.get("_deleted"):
            pid_del = str(p.get("prop_id", "")).strip()
            rel_del = str(p.get("drive_rel_path", "")).replace("\\", "/").strip("/").lower()
            if pid_del:
                deleted_ids.add(pid_del)
            if rel_del:
                deleted_rels.add(rel_del)
            if include_deleted:
                active_saved.append(p)
            continue

        # ドライブ由来（drive_rel_pathあり）の旧保存レコードにも厳密フィルタ＆ドライブ削除除外＆年月補正を適用
        rel_raw = str(p.get("drive_rel_path", "") or "").strip()
        if rel_raw and not include_deleted:
            rel_norm = rel_raw.replace("\\", "/").strip("/").lower()
            fn_raw = str(p.get("file_name", "") or "").strip()
            if rel_norm in missing_rels:
                continue
            if not _is_valid_proposal_drive_item(rel_raw, fn_raw):
                continue
            # フォルダ年月（例: 2026/202612/... → 2026-12）の補正を反映
            if rel_norm in ym_by_rel and ym_by_rel[rel_norm]:
                p = dict(p)
                p["target_date"] = ym_by_rel[rel_norm]

        if not isinstance(p.get("comments"), list):
            p["comments"] = []
        if not isinstance(p.get("likes"), list):
            p["likes"] = []
        active_saved.append(p)

    drive_list, _ = load_drive_extracted_proposals(ctx)
    if not drive_list:
        return active_saved

    saved_by_id = {str(p.get("prop_id", "")).strip(): p for p in active_saved if str(p.get("prop_id", "")).strip()}
    saved_by_rel_parent = {
        str(p.get("drive_rel_path", "")).replace("\\", "/").strip("/").lower(): p
        for p in active_saved
        if str(p.get("drive_rel_path", "")).strip() and not str(p.get("parent_id", "") or "").strip()
    }
    saved_by_rel_sheet = {
        (
            str(p.get("drive_rel_path", "")).replace("\\", "/").strip("/").lower(),
            str(p.get("sheet_name", "") or "").strip(),
        )
        for p in active_saved
        if str(p.get("drive_rel_path", "")).strip() and str(p.get("sheet_name", "") or "").strip()
    }

    merged = list(active_saved)
    for d_item in drive_list:
        did = d_item["prop_id"]
        drel_norm = str(d_item.get("drive_rel_path", "") or "").replace("\\", "/").strip("/").lower()
        d_sh = str(d_item.get("sheet_name", "") or "").strip()
        is_child_item = bool(d_item.get("parent_id"))
        if did in deleted_ids or (drel_norm and drel_norm in deleted_rels):
            continue
        if did in saved_by_id:
            continue
        if (not is_child_item) and drel_norm and drel_norm in saved_by_rel_parent:
            continue
        if is_child_item and drel_norm and d_sh and (drel_norm, d_sh) in saved_by_rel_sheet:
            continue
        # 親がすでに saved_proposals に別 prop_id で存在する場合、子の parent_id を親に合わせてツリー整合性を保つ
        if is_child_item and drel_norm and drel_norm in saved_by_rel_parent:
            d_item = dict(d_item)
            d_item["parent_id"] = str(saved_by_rel_parent[drel_norm].get("prop_id") or d_item["parent_id"])
        merged.append(d_item)
    return merged


def save_proposals_list(ctx, p_list):
    SAVED_PROPOSALS_FILE = os.path.join(ctx['BASE_SHARE'], 'saved_proposals.json')
    LOCAL_PROPOSALS_FILE = os.path.join(ctx['BASE_DIR'], 'saved_proposals.json')
    _atomic_write_json = ctx['_atomic_write_json']
    _mirror_json_to_sync_cache = ctx['_mirror_json_to_sync_cache']
    upload_file_to_gdrive = ctx['upload_file_to_gdrive']
    target_f = SAVED_PROPOSALS_FILE if os.path.exists(os.path.dirname(SAVED_PROPOSALS_FILE)) else LOCAL_PROPOSALS_FILE
    try:
        _atomic_write_json(target_f, p_list, keep_backups=3)
        _mirror_json_to_sync_cache(p_list, "saved_proposals.json")
        upload_file_to_gdrive(target_f, "saved_proposals.json")
    except Exception:
        try:
            _atomic_write_json(LOCAL_PROPOSALS_FILE, p_list, keep_backups=3)
            _mirror_json_to_sync_cache(p_list, "saved_proposals.json")
            upload_file_to_gdrive(LOCAL_PROPOSALS_FILE, "saved_proposals.json")
        except Exception:
            pass


def apply_proposals_mutations(
    base_list,
    upsert_items=None,
    delete_ids=None,
    comment_add=None,
    comment_delete=None,
    like_toggle=None,
    status_update=None,
    insert_front=False,
    now_str=None,
):
    """提案リストに対する更新・削除・いいね・コメント操作を純粋関数として適用して返す"""
    res_list = [dict(p) for p in (base_list or [])]
    idx_map = {str(p.get("prop_id", "")).strip(): i for i, p in enumerate(res_list)}
    ts_now = now_str or _now_jst_safe().strftime("%Y/%m/%d %H:%M")

    if status_update:
        pid, new_st, ts_str = status_update
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            res_list[idx_map[pid_s]]["status"] = new_st
            res_list[idx_map[pid_s]]["updated_at"] = ts_str

    if like_toggle:
        pid, user_nm = like_toggle
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            cur_likes = list(res_list[idx_map[pid_s]].get("likes", []) or [])
            if user_nm in cur_likes:
                cur_likes = [u for u in cur_likes if u != user_nm]
            else:
                cur_likes.append(user_nm)
            res_list[idx_map[pid_s]]["likes"] = cur_likes

    if comment_add:
        pid, cm_obj = comment_add
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            cur_cms = list(res_list[idx_map[pid_s]].get("comments", []) or [])
            cur_cms.append(cm_obj)
            res_list[idx_map[pid_s]]["comments"] = cur_cms
            res_list[idx_map[pid_s]]["updated_at"] = cm_obj.get("dt", ts_now)

    if comment_delete:
        pid, target_cm, fallback_idx = comment_delete
        pid_s = str(pid).strip()
        if pid_s in idx_map:
            cur_cms = list(res_list[idx_map[pid_s]].get("comments", []) or [])
            removed = False
            if isinstance(target_cm, dict):
                for ci, c_it in enumerate(cur_cms):
                    if (
                        c_it.get("dt") == target_cm.get("dt")
                        and c_it.get("author") == target_cm.get("author")
                        and c_it.get("text") == target_cm.get("text")
                    ):
                        cur_cms.pop(ci)
                        removed = True
                        break
            if not removed and isinstance(fallback_idx, int) and 0 <= fallback_idx < len(cur_cms):
                cur_cms.pop(fallback_idx)
            res_list[idx_map[pid_s]]["comments"] = cur_cms

    if upsert_items:
        to_insert = []
        for u_item in upsert_items:
            u_pid = str(u_item.get("prop_id", "")).strip()
            if not u_pid:
                continue
            if u_pid in idx_map:
                existing_obj = res_list[idx_map[u_pid]]
                merged_obj = dict(existing_obj)
                merged_obj.update(u_item)
                merged_obj.pop("_deleted", None)
                if "comments" not in u_item:
                    merged_obj["comments"] = existing_obj.get("comments", [])
                if "likes" not in u_item:
                    merged_obj["likes"] = existing_obj.get("likes", [])
                res_list[idx_map[u_pid]] = merged_obj
            else:
                to_insert.append(dict(u_item))
        if to_insert:
            if insert_front:
                for it_new in reversed(to_insert):
                    res_list.insert(0, it_new)
            else:
                res_list.extend(to_insert)

    if delete_ids:
        del_set = {str(x).strip() for x in delete_ids if str(x).strip()}
        new_base = []
        for p in res_list:
            p_id = str(p.get("prop_id", "")).strip()
            if p_id in del_set:
                if p.get("from_drive_scan") or p.get("drive_rel_path"):
                    new_base.append({
                        "prop_id": p_id,
                        "drive_rel_path": p.get("drive_rel_path", ""),
                        "_deleted": True,
                        "deleted_at": ts_now,
                    })
                continue
            new_base.append(p)
        res_list = new_base

    return res_list


def merge_and_save_proposals(
    ctx,
    upsert_items=None,
    delete_ids=None,
    comment_add=None,
    comment_delete=None,
    like_toggle=None,
    status_update=None,
    insert_front=False,
):
    """保存直前に最新JSONを読み直し、変更対象だけをマージして安全に保存する（同時編集の上書き防止）"""
    base_list = load_saved_proposals(ctx, prefer_drive=True, include_deleted=True)
    updated = apply_proposals_mutations(
        base_list,
        upsert_items=upsert_items,
        delete_ids=delete_ids,
        comment_add=comment_add,
        comment_delete=comment_delete,
        like_toggle=like_toggle,
        status_update=status_update,
        insert_front=insert_front,
    )
    save_proposals_list(ctx, updated)
    return updated


def convert_excel_to_1page_pdf_via_gdrive(excel_bytes, temp_name="temp_proposal_xls"):
    import subprocess
    import tempfile

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            xlsx_path = os.path.join(tmpdir, f"{temp_name}.xlsx")
            with open(xlsx_path, "wb") as f:
                f.write(excel_bytes)

            cmd = [
                "libreoffice",
                "--headless",
                "--convert-to", "pdf",
                "--outdir", tmpdir,
                xlsx_path
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            pdf_path = os.path.join(tmpdir, f"{temp_name}.pdf")

            if os.path.exists(pdf_path):
                with open(pdf_path, "rb") as f_pdf:
                    return f_pdf.read(), "OK"
            else:
                return None, f"変換失敗: {res.stderr or res.stdout}"
    except FileNotFoundError:
        return None, "LibreOfficeが見つかりません。GitHubの packages.txt に libreoffice を追加してください。"
    except Exception as e:
        return None, str(e)


@st.cache_data(show_spinner=False, max_entries=12, ttl=600)
def get_excel_sheet_names_cached(excel_path, file_mtime):
    """Excelのシート名一覧をキャッシュ付きで超高速取得（詳細パネル開閉の高速化）"""
    return _extract_excel_sheet_names_fast(excel_path)


@st.cache_data(show_spinner=False, max_entries=4, ttl=300)
def read_excel_sheet_df_cached(excel_path, file_mtime, sheet_name):
    """ExcelシートのDataFrameをキャッシュ付きで取得"""
    with pd.ExcelFile(excel_path) as xf:
        sh_use = sheet_name if sheet_name in xf.sheet_names else xf.sheet_names[0]
        return pd.read_excel(xf, sheet_name=sh_use).round(2).fillna("")


@st.cache_data(show_spinner=False, max_entries=8, ttl=600)
def export_excel_sheet_to_1page_pdf_via_win_excel(excel_path, file_mtime, sheet_name, cache_dir=""):
    """
    Windows ローカルPC用：インストール済みの本物 Microsoft Excel（COM）を使い、
    対象シートを原本と100%同一レイアウト（画像・図形・サイズ感完全保持）の横向き1ページPDFへ書き出しキャッシュする。
    ※元ファイルは一時コピーを ReadOnly で開くため、ロックや編集競合は一切起きない。
    """
    import hashlib
    import shutil
    import subprocess
    import tempfile

    if os.name != "nt" or not excel_path or not os.path.exists(excel_path):
        return None, "Windows Excel非対応環境"

    # ディスクキャッシュ確認（2回目以降は 0.001秒で即返却！）
    cache_pdf = ""
    if cache_dir:
        try:
            os.makedirs(cache_dir, exist_ok=True)
            sig = hashlib.sha1(f"{os.path.abspath(excel_path)}|{file_mtime}|{sheet_name}".encode("utf-8")).hexdigest()[:18]
            cache_pdf = os.path.join(cache_dir, f"xl1p_{sig}.pdf")
            if os.path.exists(cache_pdf) and os.path.getsize(cache_pdf) > 500:
                return cache_pdf, "OK"
        except Exception:
            cache_pdf = ""

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            ext = os.path.splitext(excel_path)[1].lower() or ".xlsx"
            work_xl = os.path.join(tmpdir, f"work{ext}")
            shutil.copy2(excel_path, work_xl)
            out_pdf = os.path.join(tmpdir, "out_sheet.pdf")
            cfg_json = os.path.join(tmpdir, "cfg.json")
            with open(cfg_json, "w", encoding="utf-8") as fp:
                json.dump(
                    {
                        "work_xl": os.path.abspath(work_xl),
                        "out_pdf": os.path.abspath(out_pdf),
                        "sheet_name": str(sheet_name or ""),
                        "clear_print_area": ("水原" in os.path.basename(excel_path)),
                    },
                    fp,
                    ensure_ascii=False,
                )

            ps_code = (
                "$ErrorActionPreference = 'Stop'\n"
                "$cfg = Get-Content -LiteralPath $args[0] -Raw -Encoding UTF8 | ConvertFrom-Json\n"
                "$excel = $null\n"
                "$wb = $null\n"
                "$ws = $null\n"
                "try {\n"
                "  $excel = New-Object -ComObject Excel.Application\n"
                "  $excel.Visible = $false\n"
                "  $excel.DisplayAlerts = $false\n"
                "  $excel.ScreenUpdating = $false\n"
                "  $wb = $excel.Workbooks.Open($cfg.work_xl, 0, $true)\n"
                "  $ws = $null\n"
                "  if ($cfg.sheet_name) {\n"
                "    foreach ($s in $wb.Worksheets) {\n"
                "      if ($s.Name -eq $cfg.sheet_name) { $ws = $s; break }\n"
                "    }\n"
                "  }\n"
                "  if ($null -eq $ws) { $ws = $wb.Worksheets.Item(1) }\n"
                "  if ($cfg.clear_print_area) {\n"
                "    try { $ws.PageSetup.PrintArea = '' } catch {}\n"
                "  }\n"
                "  try {\n"
                "    $ws.PageSetup.Orientation = 2\n"
                "    $ws.PageSetup.Zoom = $false\n"
                "    $ws.PageSetup.FitToPagesWide = 1\n"
                "    $ws.PageSetup.FitToPagesTall = 1\n"
                "    $ws.PageSetup.LeftMargin = $excel.InchesToPoints(0.2)\n"
                "    $ws.PageSetup.RightMargin = $excel.InchesToPoints(0.2)\n"
                "    $ws.PageSetup.TopMargin = $excel.InchesToPoints(0.2)\n"
                "    $ws.PageSetup.BottomMargin = $excel.InchesToPoints(0.2)\n"
                "  } catch {}\n"
                "  $ws.ExportAsFixedFormat(0, $cfg.out_pdf)\n"
                "} finally {\n"
                "  if ($wb -ne $null) { try { $wb.Close($false) } catch {} }\n"
                "  if ($excel -ne $null) { try { $excel.Quit() } catch {} }\n"
                "  if ($ws -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ws) } catch {} }\n"
                "  if ($wb -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch {} }\n"
                "  if ($excel -ne $null) { try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch {} }\n"
                "  [GC]::Collect()\n"
                "  [GC]::WaitForPendingFinalizers()\n"
                "}\n"
            )
            ps_path = os.path.join(tmpdir, "export_sheet.ps1")
            with open(ps_path, "w", encoding="utf-8-sig") as fp:
                fp.write(ps_code)

            proc = subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path, cfg_json],
                capture_output=True,
                text=True,
                timeout=45,
            )
            if os.path.exists(out_pdf) and os.path.getsize(out_pdf) > 500:
                if cache_pdf:
                    shutil.copy2(out_pdf, cache_pdf)
                    return cache_pdf, "OK"
                # キャッシュディレクトリ未指定時はPDFバイト列を返す
                with open(out_pdf, "rb") as f_pdf:
                    return f_pdf.read(), "OK_BYTES"
            return None, (proc.stderr or proc.stdout or "Excel PDF変換失敗").strip()[:240]
    except Exception as e:
        return None, str(e)


@st.cache_data(show_spinner=False, max_entries=2, ttl=300)
def render_excel_sheet_as_1page_png(excel_path, file_mtime, sheet_name):
    import gc
    import shutil
    import subprocess
    import tempfile
    import openpyxl

    try:
        import fitz
    except ModuleNotFoundError:
        return None, "ローカル環境に pymupdf（fitz）が未インストールのためPNGプレビューをスキップしました（本番クラウドでは自動表示されます）。"
    if not shutil.which("libreoffice"):
        return None, "ローカル環境に LibreOffice が未インストールのためネイティブプレビューを表示します。"

    try:
        with tempfile.TemporaryDirectory() as tmpdir:
            ext = os.path.splitext(excel_path)[1].lower()
            work_xlsx = excel_path

            if ext != ".xlsx":
                conv_cmd = [
                    "libreoffice",
                    "--headless",
                    "--convert-to", "xlsx",
                    "--outdir", tmpdir,
                    excel_path
                ]
                subprocess.run(conv_cmd, capture_output=True, text=True, timeout=60)
                base_name = os.path.splitext(os.path.basename(excel_path))[0] + ".xlsx"
                converted_path = os.path.join(tmpdir, base_name)
                if os.path.exists(converted_path):
                    work_xlsx = converted_path

            target_for_pdf = work_xlsx
            if work_xlsx.lower().endswith(".xlsx"):
                wb = openpyxl.load_workbook(work_xlsx)
                if sheet_name in wb.sheetnames:
                    for name in list(wb.sheetnames):
                        if name != sheet_name:
                            del wb[name]
                    ws = wb[sheet_name]
                else:
                    ws = wb.active
                if "水原" in os.path.basename(excel_path):
                    ws.print_area = None
                ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
                ws.page_setup.paperSize = ws.PAPERSIZE_A4
                ws.sheet_properties.pageSetUpPr.fitToPage = True
                ws.page_setup.fitToWidth = 1
                ws.page_setup.fitToHeight = 1
                ws.page_margins.left = 0.2
                ws.page_margins.right = 0.2
                ws.page_margins.top = 0.2
                ws.page_margins.bottom = 0.2

                tmp_xlsx = os.path.join(tmpdir, "target_sheet.xlsx")
                wb.save(tmp_xlsx)
                wb.close()
                del wb
                target_for_pdf = tmp_xlsx

            cmd = [
                "libreoffice",
                "--headless",
                "--convert-to", "pdf",
                "--outdir", tmpdir,
                target_for_pdf
            ]
            res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
            base_pdf_name = os.path.splitext(os.path.basename(target_for_pdf))[0] + ".pdf"
            tmp_pdf = os.path.join(tmpdir, base_pdf_name)
            if not os.path.exists(tmp_pdf):
                return None, f"PDF変換失敗: {res.stderr or res.stdout}"

            doc = fitz.open(tmp_pdf)
            imgs = []
            for page in doc:
                pix = page.get_pixmap(dpi=120)
                imgs.append(pix.tobytes("png"))
            doc.close()
            del doc
            gc.collect()
            return imgs, "OK"
    except Exception as e:
        gc.collect()
        return None, str(e)


def _compress_img_to_data_uri(raw_bytes, max_side=680):
    """Excel埋め込み画像を軽量リサイズして高速な data URI へ変換する"""
    import base64

    if not raw_bytes:
        return ""
    try:
        from PIL import Image
        im = Image.open(io.BytesIO(raw_bytes))
        w, h = im.size
        if max(w, h) > max_side:
            im.thumbnail((max_side, max_side), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGB")
        im.save(buf, format="JPEG", quality=82, optimize=True)
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        return f"data:image/jpeg;base64,{b64}"
    except Exception:
        mime = "image/png" if raw_bytes[:4] == b"\x89PNG" else "image/jpeg"
        b64 = base64.b64encode(raw_bytes).decode("ascii")
        return f"data:{mime};base64,{b64}"


def _format_cell_text_html(text):
    import html as _html
    esc = _html.escape(str(text or "").strip())
    esc = re.sub(
        r'(https?://[^\s<>"\']+)',
        r'<a href="\1" target="_blank" style="color:#1d4ed8; text-decoration:underline; word-break:break-all;">\1</a>',
        esc,
    )
    return esc.replace("\n", "<br>")


def _build_proposal_form_sheet_html(ws, images_with_pos):
    """
    旭電機化成『新商品企画・改善提案・創り事用紙』（●タイトル／●商品図／●商品説明／●商品予想実売／●類似商品）
    のシートを自動認識し、本番1ページPDFと瓜二つの美しい2カラム1ページ帳票HTMLへ変換する。
    """
    import html as _html

    max_r = min(ws.max_row or 0, 120)
    max_c = min(ws.max_column or 0, 80)

    # 1) 主要見出しセルの座標（1-indexed）を探索
    markers = {}
    footer_texts = []
    for rr in range(1, max_r + 1):
        for cc in range(1, max_c + 1):
            v = ws.cell(rr, cc).value
            if v is None:
                continue
            s = str(v).strip()
            if not s:
                continue
            if "●タイトル" in s and "title" not in markers:
                markers["title"] = (rr, cc, s)
            elif "●商品図" in s and "fig" not in markers:
                markers["fig"] = (rr, cc, s)
            elif "●商品説明" in s and "desc" not in markers:
                markers["desc"] = (rr, cc, s)
            elif "●商品予想実売" in s and "price" not in markers:
                markers["price"] = (rr, cc, s)
            elif "●類似商品" in s and "similar" not in markers:
                markers["similar"] = (rr, cc, s)
            elif ("旭電機化成" in s or "改訂" in s) and rr >= 10:
                footer_texts.append((rr, s))

    # 提案用紙テンプレートでない場合は None を返して汎用HTMLへフォールバック
    if "fig" not in markers or "desc" not in markers:
        return None

    r_title = markers.get("title", (1, 1, "●タイトル"))[0]
    r_fig, c_fig, lbl_fig = markers["fig"]
    r_desc, c_desc, lbl_desc = markers["desc"]
    r_price = markers["price"][0] if "price" in markers else (r_desc + 14)
    lbl_price = markers["price"][2] if "price" in markers else "●商品予想実売・販売個数（分かれば）／課題の影響している人数"
    r_sim = markers["similar"][0] if "similar" in markers else (r_price + 6)
    lbl_sim = markers["similar"][2] if "similar" in markers else "●類似商品（商品名・商品画像・メーカー名・実売価格・売れ行きなど、分かる範囲の情報を記載）"

    # 用紙右端の境界列（右見出しセルの結合右端または左幅の約2倍）を推定
    paper_right_col = c_desc + max(c_desc - c_fig, 12) + 4
    for mr in ws.merged_cells.ranges:
        if mr.min_row == r_desc and mr.min_col <= c_desc <= mr.max_col:
            paper_right_col = max(paper_right_col, mr.max_col)
        if mr.min_row == r_title and mr.min_col <= c_fig <= mr.max_col:
            paper_right_col = max(paper_right_col, mr.max_col)

    r_footer = max([x[0] for x in footer_texts], default=max_r + 1)

    # 2) 各セクション内のテキストを収集（重複・見出し自身は除外）
    def _collect_texts(r1, r2, c1, c2):
        lines = []
        seen = set()
        for rr in range(max(1, r1), min(max_r, r2) + 1):
            row_parts = []
            for cc in range(max(1, c1), min(max_c, c2) + 1):
                v = ws.cell(rr, cc).value
                if v is None:
                    continue
                sv = str(v).strip()
                if not sv or sv.startswith(("●タイトル", "●商品図", "●商品説明", "●商品予想実売", "●類似商品")):
                    continue
                if "旭電機化成" in sv or "新商品企画・改善提案" in sv or "報奨金" in sv:
                    continue
                if sv not in row_parts:
                    row_parts.append(sv)
            if row_parts:
                joined = "  ".join(row_parts)
                if joined not in seen:
                    seen.add(joined)
                    lines.append(joined)
        return "\n".join(lines)

    title_txt = _collect_texts(r_title + 1, r_fig - 1, c_fig, paper_right_col)
    if not title_txt:
        title_txt = str(ws.title)
    left_txt = _collect_texts(r_fig + 1, r_footer - 1, c_fig, c_desc - 1)
    desc_txt = _collect_texts(r_desc + 1, r_price - 1, c_desc, paper_right_col)
    price_txt = _collect_texts(r_price + 1, r_sim - 1, c_desc, paper_right_col)
    sim_txt = _collect_texts(r_sim + 1, r_footer - 1, c_desc, paper_right_col)

    # 3) 埋め込み画像をアンカー座標 (row, col) に基づいて各枠へ自動振り分け！
    left_imgs, desc_imgs, price_imgs, sim_imgs = [], [], [], []
    for img_b, img_r, img_c in images_with_pos:
        uri = _compress_img_to_data_uri(img_b, max_side=640)
        if not uri:
            continue
        if img_c < c_desc:
            left_imgs.append(uri)
        else:
            if img_r < r_price:
                desc_imgs.append(uri)
            elif img_r < r_sim:
                price_imgs.append(uri)
            else:
                sim_imgs.append(uri)

    def _imgs_html(uri_list, max_h=240):
        if not uri_list:
            return ""
        n = len(uri_list)
        w_pct = "100%" if n == 1 else ("48%" if n == 2 else "31%")
        tags = [
            f'<img src="{u}" style="max-width:{w_pct}; max-height:{max_h}px; width:auto; height:auto; object-fit:contain; border:1px solid #e2e8f0; border-radius:4px; background:#fff;" />'
            for u in uri_list
        ]
        return f'<div style="display:flex; flex-wrap:wrap; gap:8px; align-items:flex-start; margin:8px 0;">{"".join(tags)}</div>'

    # 4) 用紙の右側外（paper_right_col + 1 以降）に売上推移表等の補足テーブルがあれば抽出
    side_rows_html = []
    if max_c > paper_right_col:
        side_cols = []
        for cc in range(paper_right_col + 1, max_c + 1):
            if any(ws.cell(rr, cc).value is not None and str(ws.cell(rr, cc).value).strip() != "" for rr in range(1, min(max_r, 50) + 1)):
                side_cols.append(cc)
        if side_cols:
            for rr in range(1, min(max_r, 45) + 1):
                vals = []
                has_v = False
                for cc in side_cols[:6]:
                    v = ws.cell(rr, cc).value
                    if v is None:
                        vals.append("")
                    elif isinstance(v, float) and v.is_integer():
                        vals.append(f"{int(v):,}")
                        has_v = True
                    elif isinstance(v, (int, float)):
                        vals.append(f"{v:,.1f}")
                        has_v = True
                    else:
                        s_v = str(v).strip()
                        vals.append(s_v)
                        if s_v:
                            has_v = True
                if has_v:
                    tds = "".join(
                        f"<td style='border:1px solid #94a3b8; padding:2px 6px; font-size:11px; white-space:nowrap; text-align:{'right' if re.match(r'^[\\d,.-]+$', x) else 'left'};'>{_html.escape(x)}</td>"
                        for x in vals
                    )
                    side_rows_html.append(f"<tr>{tds}</tr>")

    footer_disp = " ／ ".join(dict.fromkeys(x[1] for x in footer_texts)) if footer_texts else ""
    main_sheet_html = (
        '<div style="flex:1; min-width:640px; border:2px solid #0f172a; background:#ffffff; color:#0f172a; font-family:-apple-system,BlinkMacSystemFont,\'Segoe UI\',\'Yu Gothic UI\',sans-serif;">'
        # タイトル段
        '<div style="border-bottom:1.5px solid #0f172a; padding:6px 12px; background:#f8fafc;">'
        '<div style="font-size:12px; font-weight:800; color:#0f172a;">●タイトル</div>'
        f'<div style="font-size:17px; font-weight:800; color:#0f172a; margin-top:2px;">{_format_cell_text_html(title_txt)}</div>'
        '</div>'
        # 2カラム本体（左：商品図・概要 ／ 右：商品説明・予想実売・類似商品）
        '<div style="display:flex; flex-wrap:nowrap; align-items:stretch;">'
        # 左カラム
        '<div style="flex:1.0; min-width:300px; border-right:1.5px solid #0f172a; padding:8px 12px; display:flex; flex-direction:column;">'
        f'<div style="font-size:12.5px; font-weight:800; border-bottom:1px solid #cbd5e1; padding-bottom:4px; margin-bottom:6px;">{_html.escape(lbl_fig)}</div>'
        f'{_imgs_html(left_imgs, max_h=270)}'
        f'<div style="font-size:12.5px; line-height:1.55; color:#1e293b; margin-top:4px;">{_format_cell_text_html(left_txt) if left_txt else "<span style=\'color:#94a3b8;\'>（テキスト記載なし）</span>"}</div>'
        '</div>'
        # 右カラム
        '<div style="flex:1.1; min-width:320px; display:flex; flex-direction:column;">'
        # 右上：商品説明
        '<div style="flex:1.25; border-bottom:1.5px solid #0f172a; padding:8px 12px; min-height:140px;">'
        f'<div style="font-size:12.5px; font-weight:800; border-bottom:1px solid #cbd5e1; padding-bottom:4px; margin-bottom:6px;">{_html.escape(lbl_desc)}</div>'
        f'{_imgs_html(desc_imgs, max_h=180)}'
        f'<div style="font-size:12.5px; line-height:1.55; color:#1e293b;">{_format_cell_text_html(desc_txt)}</div>'
        '</div>'
        # 右中：商品予想実売
        '<div style="border-bottom:1.5px solid #0f172a; padding:8px 12px; min-height:66px;">'
        f'<div style="font-size:12.5px; font-weight:800; border-bottom:1px solid #cbd5e1; padding-bottom:4px; margin-bottom:5px;">{_html.escape(lbl_price)}</div>'
        f'{_imgs_html(price_imgs, max_h=140)}'
        f'<div style="font-size:12.5px; line-height:1.5; color:#1e293b;">{_format_cell_text_html(price_txt)}</div>'
        '</div>'
        # 右下：類似商品
        '<div style="flex:0.9; padding:8px 12px; min-height:110px;">'
        f'<div style="font-size:12.5px; font-weight:800; border-bottom:1px solid #cbd5e1; padding-bottom:4px; margin-bottom:5px;">{_html.escape(lbl_sim)}</div>'
        f'{_imgs_html(sim_imgs, max_h=180)}'
        f'<div style="font-size:12.5px; line-height:1.5; color:#1e293b;">{_format_cell_text_html(sim_txt)}</div>'
        '</div>'
        '</div>'
        '</div>'
        + (f'<div style="text-align:right; font-size:11px; color:#475569; padding:3px 10px; border-top:1px solid #e2e8f0; background:#f8fafc;">{_html.escape(footer_disp)}</div>' if footer_disp else '')
        + '</div>'
    )

    if side_rows_html:
        side_tbl_html = (
            '<div style="flex:0 0 auto; max-height:620px; overflow-y:auto; margin-left:12px;">'
            '<table style="border-collapse:collapse; background:#fff;">'
            + "".join(side_rows_html)
            + '</table></div>'
        )
        return f'<div style="display:flex; align-items:flex-start; overflow-x:auto; padding:4px 0;">{main_sheet_html}{side_tbl_html}</div>'
    return f'<div style="overflow-x:auto; padding:4px 0;">{main_sheet_html}</div>'


@st.cache_data(show_spinner=False, max_entries=6, ttl=300)
def extract_excel_sheet_preview_data(excel_path, file_mtime, sheet_name):
    """
    pymupdf(fitz) や LibreOffice が無いローカルPC環境でも提案書Excelを本番1ページPDFそっくりに閲覧できるよう、
    ①『新商品企画・改善提案・創り事用紙』フォーマットなら専用2カラム1ページ帳票HTML（画像も枠内に自動配置）
    ②一般Excelならコンパクトサムネイル画像＋空列除去済み表HTML
    をキャッシュ付きで高速抽出する。
    """
    import html as _html

    images_uris = []
    html_table = ""
    fallback_df = None
    is_proposal_form = False
    ext = os.path.splitext(str(excel_path or ""))[1].lower()

    if ext == ".xlsx":
        try:
            import openpyxl
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            try:
                ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

                # 埋め込み画像とアンカー座標 (row, col: 1-indexed) を取得
                images_with_pos = []
                for img_obj in getattr(ws, "_images", []) or []:
                    try:
                        img_b = img_obj._data()
                        if not img_b:
                            continue
                        anc = getattr(img_obj, "anchor", None)
                        fr = getattr(anc, "_from", None)
                        r_pos = int(getattr(fr, "row", 0)) + 1 if fr is not None else 1
                        c_pos = int(getattr(fr, "col", 0)) + 1 if fr is not None else 1
                        images_with_pos.append((img_b, r_pos, c_pos))
                    except Exception:
                        continue

                # 1) まず『新商品企画・改善提案・創り事用紙』専用1ページ帳票HTMLを試行！
                form_html = _build_proposal_form_sheet_html(ws, images_with_pos)
                if form_html:
                    is_proposal_form = True
                    html_table = form_html
                else:
                    # 2) 一般Excel：軽量圧縮画像＋実際に値がある列だけの見やすい表
                    for img_b, _, _ in images_with_pos[:6]:
                        u = _compress_img_to_data_uri(img_b, max_side=480)
                        if u:
                            images_uris.append(u)
                    max_r = min(ws.max_row or 0, 80)
                    max_c = min(ws.max_column or 0, 30)
                    active_cols = [
                        cc for cc in range(1, max_c + 1)
                        if any(ws.cell(rr, cc).value is not None and str(ws.cell(rr, cc).value).strip() != "" for rr in range(1, max_r + 1))
                    ]
                    tr_list = []
                    for rr in range(1, max_r + 1):
                        row_vals = [ws.cell(rr, cc).value for cc in active_cols]
                        if not any(v is not None and str(v).strip() != "" for v in row_vals):
                            continue
                        tds = []
                        for v in row_vals:
                            if v is None:
                                s_v = ""
                            elif isinstance(v, float) and v.is_integer():
                                s_v = f"{int(v):,}"
                            elif isinstance(v, (int, float)):
                                s_v = f"{v:,.2f}".rstrip("0").rstrip(".")
                            else:
                                s_v = str(v).strip()
                            al = "right" if isinstance(v, (int, float)) else "left"
                            tds.append(
                                f"<td style='border:1px solid #cbd5e1; padding:5px 8px; font-size:12.5px; text-align:{al}; white-space:nowrap;'>{_html.escape(s_v)}</td>"
                            )
                        tr_list.append(f"<tr>{''.join(tds)}</tr>")
                    if tr_list:
                        html_table = (
                            "<div style='overflow-x:auto; border:1px solid #94a3b8; border-radius:8px; background:#fff; padding:4px;'>"
                            "<table style='border-collapse:collapse; width:100%;'>"
                            + "".join(tr_list)
                            + "</table></div>"
                        )
            finally:
                wb.close()
        except Exception:
            pass

    if not html_table:
        try:
            fallback_df = read_excel_sheet_df_cached(excel_path, file_mtime, sheet_name)
        except Exception:
            fallback_df = None

    return {
        "is_proposal_form": is_proposal_form,
        "images_uris": images_uris,
        "html_table": html_table,
        "fallback_df": fallback_df,
    }


def render_excel_sheet_native_preview(excel_path, sheet_name, show_notice=True):
    """ローカルPCでも商品写真＋提案書1ページ帳票を本番そっくり・超高速で閲覧できるプレビューを描画"""
    if not excel_path or not os.path.exists(excel_path):
        st.info("Excelファイルが見つかりませんでした。")
        return
    try:
        mtime = os.path.getmtime(excel_path)
    except Exception:
        mtime = 0.0
    prev = extract_excel_sheet_preview_data(excel_path, mtime, sheet_name)
    html_tbl = prev.get("html_table") or ""
    imgs_uris = prev.get("images_uris") or []
    fb_df = prev.get("fallback_df")

    if prev.get("is_proposal_form") and html_tbl:
        if show_notice:
            st.caption(f"📄 新商品提案用紙 1ページプレビュー（シート：`{sheet_name}`）")
        st.markdown(html_tbl, unsafe_allow_html=True)
        return

    if imgs_uris:
        tags = "".join(
            f'<img src="{u}" style="max-height:200px; max-width:260px; object-fit:contain; border:1px solid #cbd5e1; border-radius:6px; background:#fff;" />'
            for u in imgs_uris
        )
        st.markdown(f'<div style="display:flex; flex-wrap:wrap; gap:10px; margin-bottom:8px;">{tags}</div>', unsafe_allow_html=True)

    if html_tbl:
        st.markdown(html_tbl, unsafe_allow_html=True)
    elif isinstance(fb_df, pd.DataFrame) and not fb_df.empty:
        st.dataframe(fb_df.head(150), use_container_width=True, height=400)
    elif not imgs_uris:
        st.info("このシートに表示できるテキスト・画像データが見つかりませんでした。上の「📥 原本ExcelをDL」からご確認ください。")


def render_pdf_inline_preview(pdf_path, height=680):
    """pymupdf(fitz)が無い環境でもブラウザ上でPDF提案資料をそのまま閲覧できるインライン表示"""
    import base64

    if not pdf_path or not os.path.exists(pdf_path):
        st.info("PDFファイルが見つかりませんでした。")
        return
    try:
        import fitz
        doc = fitz.open(pdf_path)
        for page_idx, page in enumerate(doc):
            pix = page.get_pixmap(dpi=120)
            st.image(pix.tobytes("png"), use_container_width=True)
            if len(doc) > 1:
                st.caption(f"ページ {page_idx + 1} / {len(doc)}")
        doc.close()
        return
    except Exception:
        pass
    try:
        with open(pdf_path, "rb") as fp:
            b64 = base64.b64encode(fp.read()).decode("ascii")
        st.markdown(
            f'<iframe src="data:application/pdf;base64,{b64}#toolbar=1&navpanes=0&view=FitH" width="100%" height="{int(height)}" '
            f'style="border:1px solid #cbd5e1; border-radius:8px; background:#fff;" type="application/pdf"></iframe>',
            unsafe_allow_html=True,
        )
    except Exception as e_pdf:
        st.warning(f"PDFインライン表示に失敗しました（上のダウンロードボタンから開けます）: {e_pdf}")


@st.cache_data(ttl=60, show_spinner=False, max_entries=1)
def _get_proposal_files_index(search_dirs):
    """提案資料フォルダのファイル一覧を60秒キャッシュし、毎回globスキャンする負荷を削減"""
    entries = []
    for d in search_dirs:
        if not os.path.exists(d):
            continue
        try:
            for fn in os.listdir(d):
                ext = os.path.splitext(fn)[1].lower()
                if ext in (".png", ".jpg", ".jpeg", ".xlsx", ".xls", ".pdf"):
                    entries.append((fn.lower(), ext, os.path.join(d, fn)))
        except Exception:
            continue
    return entries


def find_proposal_attachments_all(ctx, prop_id, img_hint="", xls_hint="", pdf_hint=""):
    search_dirs = tuple(d for d in (ctx['GDRIVE_SYNC_DIR'], ctx['BASE_DIR'], ctx['OTHER_DATA_DIR'], ctx['BASE_SHARE']) if d)
    found_imgs, found_excels, found_pdfs = [], [], []
    seen_names = set()

    def _add_unique(path_str, target_list):
        if not path_str or not os.path.exists(path_str):
            return
        bname = os.path.basename(path_str).lower()
        if bname not in seen_names:
            seen_names.add(bname)
            target_list.append(path_str)

    for hint, target_list in [(img_hint, found_imgs), (xls_hint, found_excels), (pdf_hint, found_pdfs)]:
        if hint:
            if os.path.isabs(hint) and os.path.exists(hint):
                _add_unique(hint, target_list)
            else:
                for d in search_dirs:
                    p = os.path.join(d, hint)
                    if os.path.exists(p):
                        _add_unique(p, target_list)
                        break

    pid_low = str(prop_id or "").lower()
    if pid_low:
        for fn_low, ext, full_p in _get_proposal_files_index(search_dirs):
            if pid_low in fn_low:
                if ext in (".png", ".jpg", ".jpeg"):
                    _add_unique(full_p, found_imgs)
                elif ext in (".xlsx", ".xls"):
                    _add_unique(full_p, found_excels)
                elif ext == ".pdf":
                    _add_unique(full_p, found_pdfs)

    return found_imgs, found_excels, found_pdfs


def render_proposal_tree_table(ctx, tree_rows, expanded_ids, selected_pid="", comp_key="proposal_tree_tbl_v1", max_h=380):
    _clickable_prod_table_func = ctx['_clickable_prod_table_func']
    """親コードを展開するとExcelのシート名が子行として表示され、進捗ステータスをプルダウン変更できるツリーテーブル"""
    import html as _html

    if not tree_rows:
        st.info("該当するデータがありません。")
        return None

    cols = ["商品コード", "提案商品名", "提案者", "進捗ステータス", "👍", "P", "資料", "目標時期", "進捗メモ", "更新日時"]
    center_cols = {"👍", "P", "目標時期", "更新日時"}

    header_html = "".join([
        f"<th style='text-align:{'center' if c in center_cols else 'left'};'>{c}</th>"
        for c in cols
    ])

    body_rows = []
    for r in tree_rows:
        is_child = bool(r.get("_is_child", False))
        is_excel_parent = bool(r.get("_is_excel_parent", False))
        pid = str(r.get("商品コード", ""))
        safe_pid = pid.replace('"', '&quot;')
        raw_status = str(r.get("_raw_status", "起案中"))
        is_exp = pid in expanded_ids
        is_sel = (pid == str(selected_pid))

        row_bg = "#dbeafe" if is_sel else ("#f0f9ff" if is_child else "")
        row_style = f" style='background:{row_bg};'" if row_bg else ""

        cells = []
        for c in cols:
            val_str = "" if pd.isna(r.get(c)) else str(r.get(c, ""))
            align = "center" if c in center_cols else "left"

            if c == "商品コード":
                if is_child:
                    cells.append(
                        f"<td style='text-align:left; padding-left:22px;'>"
                        f"<span class='sku-link' data-sku=\"{safe_pid}\" style='color:#0369a1;'>└ 📑 {val_str}</span></td>"
                    )
                elif is_excel_parent:
                    icon = "▼" if is_exp else "▶"
                    cells.append(
                        f"<td style='text-align:left;'>"
                        f"<span class='sku-link' data-sku=\"TOGGLE::{safe_pid}\" style='color:#1d4ed8; font-weight:bold;'>{icon} {val_str}</span></td>"
                    )
                else:
                    cells.append(
                        f"<td style='text-align:left;'>"
                        f"<span class='sku-link' data-sku=\"{safe_pid}\">🔍 {val_str}</span></td>"
                    )
            elif c == "提案商品名" and is_child:
                cells.append(
                    f"<td style='text-align:left;'>"
                    f"<span class='sku-link' data-sku=\"{safe_pid}\" style='color:#0369a1; font-weight:bold;'>{val_str}</span></td>"
                )
            elif c == "進捗ステータス":
                opts_html = []
                for st_opt in PROPOSAL_STATUS_LIST:
                    sel_attr = " selected" if st_opt == raw_status else ""
                    esc_opt = _html.escape(st_opt, quote=True)
                    opts_html.append(f"<option value=\"{esc_opt}\"{sel_attr}>{_html.escape(st_opt)}</option>")
                stale_note = ""
                if "⚠️" in val_str and "滞留" in val_str:
                    m_st = re.search(r'\((\d+日滞留)\)', val_str)
                    if m_st:
                        stale_note = f" <span style='color:#dc2626; font-size:11px; font-weight:bold;'>⚠️{m_st.group(1)}</span>"
                cells.append(
                    f"<td style='text-align:left;'>"
                    f"<select class='status-sel' data-pid=\"{safe_pid}\" style='padding:3px 6px; border:1px solid #94a3b8; border-radius:4px; background:#fff; color:#0f172a; font-size:12px; font-weight:600; cursor:pointer;'>"
                    f"{''.join(opts_html)}</select>{stale_note}</td>"
                )
            else:
                cells.append(f"<td style='text-align:{align};'>{val_str}</td>")
        body_rows.append(f"<tr{row_style}>{''.join(cells)}</tr>")

    full_html = (
        f"<div class='tbl-wrap' style='max-height:{max_h}px;'>"
        f"<table><thead><tr>{header_html}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody></table></div>"
        f"<script>"
        f"(function(){{"
        f"  const root = document.getElementById('root') || document;"
        f"  root.querySelectorAll('.status-sel').forEach(function(sel){{"
        f"    sel.addEventListener('change', function(){{"
        f"      sendValue({{action: 'status', pid: this.getAttribute('data-pid'), status: this.value, ts: Date.now()}});"
        f"    }});"
        f"  }});"
        f"}})();"
        f"</script>"
    )
    calc_h = min(max_h + 20, 80 + len(tree_rows) * 38)
    return _clickable_prod_table_func(table_html=full_html, height=calc_h, key=comp_key)


def render_proposal_detail_panel(ctx, prop_id, filtered_ids=None, current_user="水原", stale_threshold=14, proposals_override=None):
    GDRIVE_SYNC_DIR = ctx['GDRIVE_SYNC_DIR']
    upload_file_to_gdrive = ctx['upload_file_to_gdrive']
    proposals = proposals_override if proposals_override is not None else load_saved_proposals(ctx)
    target_idx = next((i for i, p in enumerate(proposals) if str(p.get("prop_id")) == str(prop_id)), None)
    if target_idx is None:
        st.session_state.pop("selected_prop_id", None)
        return

    item = proposals[target_idx]
    likes_list = list(item.get("likes", []) or [])
    comments_list = list(item.get("comments", []) or [])
    pts = PROPOSAL_POINT_MAP.get(item.get("status", "起案中"), 1)
    stale_days = _get_proposal_stale_days(item)
    stale_badge = (
        f" &nbsp;|&nbsp; <span style='background:#dc2626; padding:2px 7px; border-radius:4px; font-size:12px;'>⚠️ 滞留 {stale_days}日</span>"
        if (stale_days is not None and stale_days >= stale_threshold) else ""
    )

    nav_ids = filtered_ids if (filtered_ids and str(prop_id) in filtered_ids) else [str(p.get("prop_id")) for p in proposals]
    cur_pos = nav_ids.index(str(prop_id)) if str(prop_id) in nav_ids else 0
    has_prev = cur_pos > 0
    has_next = cur_pos < len(nav_ids) - 1

    _prop_del_key = f"_confirm_del_prop_{prop_id}"

    def _render_nav_bar(pos_suffix):
        nb1, nb2, nb3, nb4, nb5, nb6 = st.columns([1.1, 0.9, 1.1, 1.35, 0.95, 1.0])
        with nb1:
            if st.button("⬅️ 前の提案", disabled=not has_prev, use_container_width=True, key=f"nav_prev_{prop_id}_{pos_suffix}"):
                st.session_state["selected_prop_id"] = nav_ids[cur_pos - 1]
                st.rerun()
        with nb2:
            st.markdown(
                f"<div style='text-align:center; padding-top:6px; font-weight:bold; color:#334155;'>{cur_pos + 1} / {len(nav_ids)} 件</div>",
                unsafe_allow_html=True
            )
        with nb3:
            if st.button("次の提案 ➡️", disabled=not has_next, use_container_width=True, key=f"nav_next_{prop_id}_{pos_suffix}"):
                st.session_state["selected_prop_id"] = nav_ids[cur_pos + 1]
                st.rerun()
        with nb4:
            liked_by_me = current_user in likes_list
            like_lbl = f"👍 いいね済 ({len(likes_list)})" if liked_by_me else f"👍 いいね ({len(likes_list)})"
            if st.button(like_lbl, type=("primary" if liked_by_me else "secondary"), use_container_width=True, key=f"btn_like_{prop_id}_{pos_suffix}"):
                merge_and_save_proposals(ctx, like_toggle=(prop_id, current_user))
                st.rerun()
        with nb5:
            if st.button("🗑️ 削除", use_container_width=True, key=f"req_del_prop_{prop_id}_{pos_suffix}", help="この提案を削除（確認画面が出ます）"):
                st.session_state[_prop_del_key] = True
                st.rerun()
        with nb6:
            if st.button("✖️ 閉じる", use_container_width=True, key=f"close_prop_{prop_id}_{pos_suffix}"):
                st.session_state.pop("selected_prop_id", None)
                st.rerun()

    _render_nav_bar("top")

    if st.session_state.get(_prop_del_key):
        st.warning(f"⚠️ 提案 **【{item['prop_id']}】{item['prod_name']}** を本当に削除しますか？（誤操作防止の確認）")
        pd_c1, pd_c2 = st.columns([1.5, 1.5])
        with pd_c1:
            st.markdown("<span class='asahi-danger-btn-marker' style='display:none;'></span>", unsafe_allow_html=True)
            if st.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key=f"cfm_del_prop_yes_{prop_id}"):
                st.session_state.pop(_prop_del_key, None)
                child_del_ids = [
                    str(p.get("prop_id", "")).strip()
                    for p in proposals
                    if str(p.get("parent_id", "") or "").strip() == str(prop_id).strip()
                ]
                merge_and_save_proposals(ctx, delete_ids=[prop_id] + child_del_ids)
                st.session_state.pop("selected_prop_id", None)
                st.warning("🗑️ 削除しました。")
                time.sleep(0.4)
                st.rerun()
        with pd_c2:
            if st.button("キャンセル", use_container_width=True, key=f"cfm_del_prop_no_{prop_id}"):
                st.session_state.pop(_prop_del_key, None)
                st.rerun()

    like_members_txt = f" ｜ 👍 投票: {', '.join(likes_list)}" if likes_list else ""
    st.markdown(
        f"<div class='side-panel-header' style='margin-top:4px; margin-bottom:6px;'>"
        f"💡 【{item['prop_id']}】 {item['prod_name']} &nbsp;|&nbsp; "
        f"提案者: {item.get('staff','')} &nbsp;|&nbsp; ステータス: {item.get('status','')}（{pts}P）"
        f"{stale_badge}{like_members_txt}"
        f"</div>",
        unsafe_allow_html=True
    )

    with st.expander("✏️ 進捗ステータス・担当者・添付資料を編集する", expanded=False):
        with st.form(f"edit_prop_form_{prop_id}"):
            c1, c2, c3 = st.columns([1.2, 1.4, 1.2])
            staff_opts = list(STAFF_MAP.values()) + ["未設定"]
            cur_staff_idx = staff_opts.index(item.get("staff", "水原")) if item.get("staff") in staff_opts else 0
            cur_stat_idx = PROPOSAL_STATUS_LIST.index(item.get("status", "起案中")) if item.get("status") in PROPOSAL_STATUS_LIST else 0

            with c1: new_staff = st.selectbox("👤 提案者", staff_opts, index=cur_staff_idx)
            with c2: new_status = st.selectbox("🚦 進捗ステータス", PROPOSAL_STATUS_LIST, index=cur_stat_idx)
            with c3: new_target_dt = st.text_input("📅 目標発売・確認日", value=item.get("target_date", ""))

            new_memo = st.text_area("📝 概要・進捗メモ", value=item.get("memo", ""), height=70)
            new_file = st.file_uploader("📎 提案書（Excel / PDF / 画像）を追加・差し替え ※Excelは自動で1ページPDF化されます", type=["xlsx", "xls", "pdf", "png", "jpg", "jpeg"])

            submitted = st.form_submit_button("💾 進捗・内容を保存してGoogleドライブへ同期", type="primary", use_container_width=True)

            if submitted:
                upd_fields = {
                    "prop_id": item["prop_id"],
                    "staff": new_staff,
                    "status": new_status,
                    "target_date": new_target_dt,
                    "memo": new_memo,
                    "updated_at": _now_jst_safe().strftime("%Y/%m/%d %H:%M"),
                }

                if new_file is not None:
                    ext = os.path.splitext(new_file.name)[1].lower()
                    save_fname = f"proposal_{prop_id}{ext}"
                    save_path = os.path.join(GDRIVE_SYNC_DIR, save_fname)
                    with open(save_path, "wb") as f_out:
                        f_out.write(new_file.getbuffer())
                    upload_file_to_gdrive(save_path, save_fname)

                    if ext in (".png", ".jpg", ".jpeg"):
                        upd_fields["img_file"] = save_fname
                    elif ext == ".pdf":
                        upd_fields["pdf_file"] = save_fname
                    elif ext in (".xlsx", ".xls"):
                        upd_fields["excel_file"] = save_fname
                        with st.spinner("Excelを1ページPDFに自動変換しています..."):
                            pdf_bytes, conv_err = convert_excel_to_1page_pdf_via_gdrive(new_file.getvalue(), f"tmp_{prop_id}")
                            if pdf_bytes:
                                pdf_fname = f"proposal_{prop_id}.pdf"
                                pdf_path = os.path.join(GDRIVE_SYNC_DIR, pdf_fname)
                                with open(pdf_path, "wb") as f_pdf:
                                    f_pdf.write(pdf_bytes)
                                upload_file_to_gdrive(pdf_path, pdf_fname)
                                upd_fields["pdf_file"] = pdf_fname
                            else:
                                st.warning(f"PDF自動変換をスキップしました: {conv_err}")

                merge_and_save_proposals(ctx, upsert_items=[upd_fields])
                st.success("✅ マージ保存しました！")
                time.sleep(0.4)
                st.rerun()

    with st.expander(f"💬 会議コメント・時系列メモ履歴（{len(comments_list)}件）", expanded=bool(comments_list)):
        if comments_list:
            for c_idx, cm in enumerate(comments_list):
                cm_c1, cm_c2 = st.columns([5.5, 0.5])
                with cm_c1:
                    st.markdown(
                        f"<div style='background:#f8fafc; border-left:3px solid #2563eb; padding:6px 10px; border-radius:4px; margin-bottom:5px; font-size:13px;'>"
                        f"<span style='color:#64748b; font-size:11.5px;'>{cm.get('dt', '')}</span> &nbsp; "
                        f"<b style='color:#1e3a8a;'>{cm.get('author', '')}</b>： {cm.get('text', '')}"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                _cm_del_key = f"_confirm_del_cm_{prop_id}_{c_idx}"
                with cm_c2:
                    if not st.session_state.get(_cm_del_key):
                        if st.button("🗑️", key=f"del_cm_{prop_id}_{c_idx}", help="このコメントを削除"):
                            st.session_state[_cm_del_key] = True
                            st.rerun()
                    else:
                        st.markdown("<span class='asahi-danger-btn-marker' style='display:none;'></span>", unsafe_allow_html=True)
                        if st.button("⚠️確定", key=f"del_cm_yes_{prop_id}_{c_idx}", type="primary", help="クリックで削除確定"):
                            st.session_state.pop(_cm_del_key, None)
                            merge_and_save_proposals(ctx, comment_delete=(prop_id, cm, c_idx))
                            st.rerun()
                        if st.button("戻す", key=f"del_cm_no_{prop_id}_{c_idx}"):
                            st.session_state.pop(_cm_del_key, None)
                            st.rerun()
        else:
            st.caption("まだコメント履歴はありません。下から会議メモやフィードバックを追記できます。")

        with st.form(f"add_comment_form_{prop_id}", clear_on_submit=True):
            cm_in1, cm_in2, cm_in3 = st.columns([1.1, 3.6, 1.0])
            author_opts = list(STAFF_MAP.values()) + ["上長", "その他"]
            def_auth_idx = author_opts.index(current_user) if current_user in author_opts else 0
            with cm_in1:
                cm_author = st.selectbox("発言者", author_opts, index=def_auth_idx, label_visibility="collapsed")
            with cm_in2:
                cm_text = st.text_input("コメント入力", placeholder="例: 下代450円以下なら採用 / 工場に再見積依頼中...", label_visibility="collapsed")
            with cm_in3:
                cm_submit = st.form_submit_button("💬 追記", type="primary", use_container_width=True)

            if cm_submit and cm_text.strip():
                now_ts = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                new_cm_obj = {
                    "dt": now_ts,
                    "author": cm_author,
                    "text": cm_text.strip()
                }
                merge_and_save_proposals(ctx, comment_add=(prop_id, new_cm_obj))
                st.rerun()

    img_paths, excel_paths, pdf_paths = find_proposal_attachments_all(ctx, 
        prop_id, item.get("img_file", ""), item.get("excel_file", ""), item.get("pdf_file", "")
    )

    if item.get("drive_rel_path") and not (img_paths or excel_paths or pdf_paths):
        with st.spinner("☁️ Googleドライブから提案資料を取得しています..."):
            dl_path = _fetch_proposal_file_from_gdrive(ctx, item["drive_rel_path"])
        if dl_path and os.path.exists(dl_path):
            ext_dl = os.path.splitext(dl_path)[1].lower()
            if ext_dl in (".png", ".jpg", ".jpeg"):
                img_paths.append(dl_path)
            elif ext_dl == ".pdf":
                pdf_paths.append(dl_path)
            elif ext_dl in (".xlsx", ".xls"):
                excel_paths.append(dl_path)

    tab_pdf, tab_img, tab_xls = st.tabs([
        f"📄 1ページ資料プレビュー（{1 if (excel_paths or pdf_paths) else 0}件）",
        f"🖼️ キャプチャー画像（{len(img_paths)}件）",
        f"📊 Excel表データ（{len(excel_paths[:1])}件）"
    ])

    with tab_pdf:
        if excel_paths:
            ep = excel_paths[0]
            try:
                ep_mtime = os.path.getmtime(ep)
                sheet_names = get_excel_sheet_names_cached(ep, ep_mtime)
            except Exception as e:
                ep_mtime = 0.0
                sheet_names = []
                st.error(f"Excelシート読込エラー: {e}")

            if sheet_names:
                fixed_sheet = str(item.get("sheet_name", "") or "").strip()

                if len(sheet_names) > 1 and not fixed_sheet:
                    st.info(f"📑 このExcelには **{len(sheet_names)} シート** 入っています。シート（商品）ごとにステータス・いいね・コメントを個別管理できます。")
                    if st.button(f"✨ 全 {len(sheet_names)} シートを個別の提案として一覧に展開する", type="primary", key=f"btn_split_sheets_{prop_id}"):
                        existing_sheet_keys = {
                            (str(p.get("excel_file", "")), str(p.get("drive_rel_path", "")), str(p.get("sheet_name", "")))
                            for p in proposals
                        }
                        new_sub_items = []
                        for s_idx, s_name in enumerate(sheet_names, 1):
                            s_key = (str(item.get("excel_file", "")), str(item.get("drive_rel_path", "")), str(s_name))
                            if s_key in existing_sheet_keys:
                                continue
                            new_sub = dict(item)
                            new_sub["prop_id"] = f"{prop_id}-S{s_idx:02d}"
                            new_sub["prod_name"] = f"{s_name}（{item.get('prod_name', '')}）"
                            new_sub["sheet_name"] = s_name
                            new_sub["comments"] = []
                            new_sub["likes"] = []
                            new_sub["updated_at"] = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
                            new_sub_items.append(new_sub)
                        added_cnt = len(new_sub_items)
                        if added_cnt > 0:
                            merge_and_save_proposals(ctx, upsert_items=new_sub_items)
                            st.success(f"✅ {added_cnt} 件のシート別提案を一覧に追加しました！")
                            time.sleep(0.5)
                            st.rerun()
                        else:
                            st.warning("すでに全シート展開済みです。")

                def_sh_idx = sheet_names.index(fixed_sheet) if fixed_sheet in sheet_names else 0

                c_p1, c_p2 = st.columns([3.5, 1.2])
                with c_p1:
                    sel_pdf_sheet = st.selectbox(
                        "📑 表示するシートを選択（自動で横向き1ページに収めます）",
                        sheet_names,
                        index=def_sh_idx,
                        key=f"prop_pdf_sh_{prop_id}_{os.path.basename(ep)}"
                    )
                with c_p2:
                    st.write("")
                    with open(ep, "rb") as f_xdl:
                        st.download_button(
                            label="📥 原本ExcelをDL",
                            data=f_xdl.read(),
                            file_name=os.path.basename(ep),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key=f"dl_prop_xls_from_pdf_{prop_id}_{os.path.basename(ep)}"
                        )

                with st.spinner(f"シート「{sel_pdf_sheet}」を原本そのままの1ページ資料として描画しています..."):
                    mtime = os.path.getmtime(ep)
                    png_list, err_msg = render_excel_sheet_as_1page_png(ep, mtime, sel_pdf_sheet)
                if png_list:
                    for p_idx, png_bytes in enumerate(png_list):
                        st.image(png_bytes, use_container_width=True)
                        if len(png_list) > 1:
                            st.caption(f"ページ {p_idx + 1} / {len(png_list)}")
                else:
                    # ローカルWindows PC：本物のMicrosoft Excelで原本と100%同一の1ページPDFを直接生成＆キャッシュ表示！
                    pdf_cache_dir = os.path.join(GDRIVE_SYNC_DIR, "proposal_pdf_cache") if GDRIVE_SYNC_DIR else ""
                    with st.spinner(f"📄 Excel原本からシート「{sel_pdf_sheet}」を1ページ資料へ変換中（2回目以降は即時表示）..."):
                        win_pdf_res, win_pdf_st = export_excel_sheet_to_1page_pdf_via_win_excel(ep, mtime, sel_pdf_sheet, cache_dir=pdf_cache_dir)
                    if win_pdf_st == "OK" and isinstance(win_pdf_res, str) and os.path.exists(win_pdf_res):
                        render_pdf_inline_preview(win_pdf_res, height=740)
                    else:
                        render_excel_sheet_native_preview(ep, sel_pdf_sheet, show_notice=True)

        elif pdf_paths:
            for pp in pdf_paths:
                c_p1, c_p2 = st.columns([3.5, 1.2])
                with c_p1:
                    st.caption(f"📄 ファイル: `{os.path.basename(pp)}`")
                with c_p2:
                    with open(pp, "rb") as f_pdl:
                        st.download_button(
                            label="📥 PDFをダウンロード",
                            data=f_pdl.read(),
                            file_name=os.path.basename(pp),
                            mime="application/pdf",
                            use_container_width=True,
                            key=f"dl_prop_pdf_{prop_id}_{os.path.basename(pp)}"
                        )
                render_pdf_inline_preview(pp, height=680)
        else:
            st.info("まだ資料が見つかりませんでした。Googleドライブの「商品提案」フォルダにファイルがあるか確認してください。")

    with tab_img:
        if img_paths:
            for ip in img_paths:
                st.caption(f"📄 ファイル: `{os.path.basename(ip)}`")
                st.image(ip, use_container_width=True)
        else:
            st.info("まだキャプチャー画像が登録されていません。")

    with tab_xls:
        if excel_paths:
            for ep in excel_paths[:1]:
                ep_mt = os.path.getmtime(ep) if os.path.exists(ep) else 0.0
                sh_list_x = get_excel_sheet_names_cached(ep, ep_mt)
                fixed_x = str(item.get("sheet_name", "") or "").strip()
                def_x_idx = sh_list_x.index(fixed_x) if fixed_x in sh_list_x else 0
                c_x1, c_x2, c_x3 = st.columns([2.0, 1.8, 1.2])
                with c_x1:
                    sel_sheet = st.selectbox("表示するシートを選択", sh_list_x or ["Sheet1"], index=def_x_idx, key=f"prop_sh_{prop_id}_{os.path.basename(ep)}")
                with c_x2:
                    show_raw_df = st.checkbox("📊 生のExcel表データを読込・表示（高速化のため必要時のみON）", value=False, key=f"prop_show_raw_{prop_id}")
                with c_x3:
                    st.write("")
                    with open(ep, "rb") as f_dl:
                        st.download_button(
                            label="📥 原本ExcelをDL",
                            data=f_dl.read(),
                            file_name=os.path.basename(ep),
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key=f"dl_prop_xls_{prop_id}_{os.path.basename(ep)}"
                        )
                if show_raw_df:
                    try:
                        df_sheet = read_excel_sheet_df_cached(ep, ep_mt, sel_sheet)
                        st.dataframe(df_sheet, use_container_width=True, height=580)
                    except Exception as e:
                        st.error(f"Excel読込エラー: {e}")
                else:
                    st.caption("⚡ 高速動作のため、生のExcel表はチェックONのときだけ読み込みます（1ページ資料プレビューは左タブですぐ見られます）。")
        else:
            st.info("まだExcelファイルが登録されていません。")

    st.write("")
    _render_nav_bar("bottom")



def build_proposals_notebook_markdown(proposals_list, drive_cache_updated_at="", df_to_md_table_fn=None):
    _df_to_md_table = df_to_md_table_fn or _default_df_to_md_table
    """商品提案・進捗管理の全件履歴台帳（提案ID・日時・提案者・ステータス・メモ・社内コメント全文）を Gemini Notebook 用 Markdown へ出力"""
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    p_list = list(proposals_list or [])
    stat_counts = {s: sum(1 for p in p_list if p.get("status") == s) for s in PROPOSAL_STATUS_LIST}

    md_parts = [
        "# 商品提案・進捗管理 全履歴台帳（最新統合版）",
        "",
        "## 1. 台帳メタ情報（最新1本に差し替え運用推奨）",
        f"- **出力日時**: {now_s} JST",
        f"- **登録提案総数**: {len(p_list):,} 件",
        f"- **Googleドライブ抽出キャッシュ更新**: {drive_cache_updated_at or '未同期'}",
        "- **ステータス内訳**: " + " ／ ".join(f"{k}: {v}件" for k, v in stat_counts.items() if v > 0),
        "",
    ]

    if not p_list:
        md_parts.append("※現在登録されている商品提案はありません。")
        return "\n".join(md_parts)

    # 2. 担当者別 提出件数・ポイント集計
    pt_rows = []
    for p in p_list:
        st_nm = str(p.get("status", "起案中") or "起案中")
        pt_v = PROPOSAL_POINT_MAP.get(st_nm, 1)
        pt_rows.append({
            "提案者": str(p.get("staff", "未設定") or "未設定").strip(),
            "年月": _get_proposal_ym(p),
            "ステータス": st_nm,
            "ポイント": pt_v,
        })
    pt_df = pd.DataFrame(pt_rows)
    st_agg = pt_df.groupby("提案者", as_index=False).agg(
        提出件数=("ステータス", "count"),
        継続検討=("ポイント", lambda s: int((s == 10).sum())),
        商品化=("ポイント", lambda s: int((s == 25).sum())),
        ヒット=("ポイント", lambda s: int((s == 50).sum())),
        獲得ポイント=("ポイント", "sum"),
    ).sort_values(["獲得ポイント", "提出件数"], ascending=[False, False]).reset_index(drop=True)
    st_agg.insert(0, "順位", range(1, len(st_agg) + 1))

    md_parts += [
        "## 2. 担当者別 提案実績・報奨ポイント集計",
        _df_to_md_table(st_agg, max_rows=30),
        "",
    ]

    # 3. 全提案インデックス表（新しい順）
    def _prop_sort_key(p):
        ym_k = str(_get_proposal_ym(p) or "")
        up_k = str(p.get("updated_at", "") or "")
        pid_k = str(p.get("prop_id", "") or "")
        return (ym_k, up_k, pid_k)

    sorted_props = sorted(p_list, key=_prop_sort_key, reverse=True)
    idx_rows = []
    for p in sorted_props:
        cm_l = p.get("comments", []) or []
        files_s = ", ".join([x for x in [p.get("file_name"), p.get("pdf_file"), p.get("excel_file"), p.get("img_file")] if str(x or "").strip()]) or "-"
        idx_rows.append({
            "提案ID": str(p.get("prop_id", "")),
            "提案年月": _get_proposal_ym(p),
            "提案者": str(p.get("staff", "未設定") or "未設定"),
            "ステータス": str(p.get("status", "起案中") or "起案中"),
            "提案商品名": str(p.get("prod_name", "") or "").replace("\n", " "),
            "目標時期": str(p.get("target_date", "") or "-"),
            "コメント数": len(cm_l),
            "いいね数": len(p.get("likes", []) or []),
            "更新日": str(p.get("updated_at", "") or "-"),
            "関連資料": files_s[:50],
        })
    md_parts += [
        f"## 3. 商品提案 一覧インデックス（全 {len(sorted_props):,} 件・新しい順）",
        _df_to_md_table(pd.DataFrame(idx_rows), max_rows=500),
        "",
        "## 4. 個別提案 詳細履歴（提案メモ・社内コメント全文）",
    ]

    for p in sorted_props:
        pid = str(p.get("prop_id", "") or "")
        pname = str(p.get("prod_name", "") or "")
        staff_s = str(p.get("staff", "未設定") or "未設定")
        st_s = str(p.get("status", "起案中") or "起案中")
        ym_s = _get_proposal_ym(p)
        tgt_s = str(p.get("target_date", "") or "-")
        upd_s = str(p.get("updated_at", "") or "-")
        memo_s = str(p.get("memo", "") or "").strip() or "（メモなし）"
        sh_s = str(p.get("sheet_name", "") or "").strip()
        rel_s = str(p.get("drive_rel_path", "") or "").strip()
        fn_s = str(p.get("file_name", "") or "").strip()
        likes_l = [str(x) for x in (p.get("likes", []) or []) if str(x).strip()]
        cm_l = p.get("comments", []) or []

        md_parts.append(f"### [{pid}] {pname}")
        md_parts.append(f"- **提案年月**: {ym_s} ／ **提案者**: {staff_s} ／ **ステータス**: {st_s} ／ **目標時期**: {tgt_s} ／ **最終更新**: {upd_s}")
        if sh_s or fn_s or rel_s:
            md_parts.append(f"- **元資料**: ファイル=`{fn_s or '-'}` ／ シート=`{sh_s or '-'}` ／ パス=`{rel_s or '-'}`")
        if likes_l:
            md_parts.append(f"- **いいね ({len(likes_l)}名)**: {', '.join(likes_l)}")
        md_parts.append(f"- **概要・メモ**: {memo_s}")
        if cm_l:
            md_parts.append("- **社内コメント履歴**:")
            for cm in cm_l:
                if isinstance(cm, dict):
                    c_at = str(cm.get("at", cm.get("time", "")) or "")
                    c_au = str(cm.get("author", "") or "")
                    c_tx = str(cm.get("text", "") or "").replace("\n", " ")
                    md_parts.append(f"  - [{c_at}] **{c_au}**: {c_tx}")
        md_parts.append("")

    md_parts += [
        "## 5. Gemini Notebook 検索・企画活用プロンプト例",
        "- 「『防災』『防犯』『介護』に関連する過去の提案を、提案日・提案者・ステータス・コメント付きで一覧にして」",
        "- 「過去に見送りになった提案の主な理由を分類して、次の企画で避けるべきポイントをまとめて」",
        "- 「〇〇さんが過去に出した提案の傾向と、まだ商品化されていない有望案をピックアップして」",
    ]
    return "\n".join(md_parts)



def render_proposals_view(ctx):
    """💡 商品提案・進捗管理 画面を描画する"""
    BASE_DIR = ctx["BASE_DIR"]
    BASE_SHARE = ctx["BASE_SHARE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    active_bookmark_staff = ctx.get("active_bookmark_staff") or ""
    clear_all_app_caches = ctx["clear_all_app_caches"]
    sync_all_from_gdrive = ctx["sync_all_from_gdrive"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    render_universal_table = ctx["render_universal_table"]
    _df_to_md_table = ctx.get("_df_to_md_table") or _default_df_to_md_table

    st.markdown("<div class='pcs-main-title'>💡 商品提案・進捗管理</div>", unsafe_allow_html=True)

    # ✦ 新・商品提案カタログ＆進捗スタジオ切替（既存機能も1クリックでそのまま利用可能）
    _prop_top_mode = st.radio(
        "表示切替",
        ["🎨 企画カタログ＆進捗（新）", "📋 登録・月別ポイント表・旧ツリー（既存）"],
        horizontal=True,
        label_visibility="collapsed",
        key="prop_main_ui_mode_v2",
    )
    if _prop_top_mode == "🎨 企画カタログ＆進捗（新）":
        from views.proposal_studio_view import render_proposal_studio_workspace

        st.session_state.setdefault("studio_nav_mode", "gallery")
        # URLクエリパラメータ直通（?mode=slide&staff=〇〇）
        if not st.session_state.get("_pcs_qp_applied"):
            st.session_state["_pcs_qp_applied"] = True
            try:
                _qp_mode = str(st.query_params.get("mode", "") or "").strip().lower()
                _qp_staff = str(st.query_params.get("staff", "") or "").strip()
                _qp_cust = str(st.query_params.get("customer", "") or "").strip()
                if _qp_mode in ("gallery", "speed", "ideas", "slide"):
                    st.session_state["studio_nav_mode"] = _qp_mode
                if _qp_staff:
                    st.session_state["pcs_active_rep"] = _qp_staff
                    st.session_state["_pcs_bmk_staff_applied"] = True
                if _qp_cust:
                    st.session_state["pcs_main_customer_name"] = _qp_cust
            except Exception:
                pass
        if active_bookmark_staff and not st.session_state.get("_pcs_bmk_staff_applied"):
            st.session_state["pcs_active_rep"] = active_bookmark_staff
            st.session_state["_pcs_bmk_staff_applied"] = True
        st.session_state.setdefault("pcs_main_customer_name", "ご提案先企業様")

        cur_nav = st.session_state.get("studio_nav_mode", "gallery")
        open_ins = False
        if cur_nav != "slide":
            # 状態遷移の4択（一覧/仕分け/AI発想/商談）のみ st.pills（自動折り返し）＋ 🏆 成績 は1回限り発火の独立ボタンへ分離
            _nav_labels = {
                "gallery": "🏠 一覧",
                "speed": "📋 仕分け",
                "ideas": "💡 AI発想",
                "slide": "📖 商談",
            }
            _rev_nav = {v: k for k, v in _nav_labels.items()}
            _nav_opts = list(_nav_labels.values())
            _cur_pill_def = _nav_labels.get(cur_nav, "🏠 一覧")

            # 外部操作（フリップブック戻り・トレイからの商談遷移等）や再タップ解除(None)時にも表示を現在地へ同期
            if st.session_state.get("_pcs_last_synced_nav") != cur_nav or st.session_state.get("pm_nav_pills_v1") not in _nav_opts:
                st.session_state["pm_nav_pills_v1"] = _cur_pill_def
                st.session_state["_pcs_last_synced_nav"] = cur_nav

            sn1, sn2, sn3 = st.columns([1.45, 2.55, 0.78], vertical_alignment="center")
            with sn1:
                st.session_state["pcs_main_customer_name"] = st.text_input(
                    "提案先会社名",
                    value=st.session_state["pcs_main_customer_name"],
                    placeholder="提案先の会社名を入力（例：〇〇生協）",
                    label_visibility="collapsed",
                    key="pcs_main_cust_in",
                )
            with sn2:
                _picked_nav_lbl = st.pills(
                    "画面切替",
                    options=_nav_opts,
                    selection_mode="single",
                    label_visibility="collapsed",
                    key="pm_nav_pills_v1",
                )
            with sn3:
                if st.button("🏆 成績", use_container_width=True, key="pm_nav_ins_btn"):
                    open_ins = True

            if _picked_nav_lbl is not None:
                _picked_mode = _rev_nav.get(_picked_nav_lbl, cur_nav)
                if _picked_mode != cur_nav:
                    st.session_state["studio_nav_mode"] = _picked_mode
                    st.session_state["_pcs_last_synced_nav"] = _picked_mode
                    st.rerun()

        c_nm_active = str(st.session_state.get("pcs_main_customer_name") or "").strip() or "ご提案先企業様"
        render_proposal_studio_workspace(
            nav_mode=cur_nav,
            base_dir=BASE_DIR,
            base_share=BASE_SHARE,
            gdrive_sync_dir=GDRIVE_SYNC_DIR,
            active_company={"id": "MAIN-CUST", "name": c_nm_active, "client_label": c_nm_active, "rank": "標準"},
            oem_sets_for_bridge=[],
            open_insights_trigger=open_ins,
            upload_file_to_gdrive=upload_file_to_gdrive,
            get_gdrive_service_and_folder=ctx.get("get_gdrive_service_and_folder"),
            fetch_latest_json_from_gdrive=ctx.get("_fetch_latest_json_from_gdrive"),
            get_company_bestsellers_top50=ctx.get("get_company_bestsellers_top50"),
        )
        return

    # ローカルGドライブ直結時に未取込の新規提案ファイル（12月分など）があれば自動で初回1回取り込む
    if not st.session_state.get("_prop_auto_scan_checked"):
        st.session_state["_prop_auto_scan_checked"] = True
        _unindexed_n = _count_unindexed_local_proposal_files(ctx)
        if _unindexed_n > 0:
            with st.spinner(f"📂 新規追加された商品提案ファイル（{_unindexed_n}件）を自動スキャン＆反映しています..."):
                _auto_res = scan_and_rebuild_proposals_drive_cache(ctx)
            if _auto_res.get("ok") and (_auto_res.get("added", 0) > 0 or _auto_res.get("updated", 0) > 0):
                st.session_state["_prop_scan_flash_msg"] = _auto_res.get("message", "")

    _scan_flash = st.session_state.pop("_prop_scan_flash_msg", "")
    if _scan_flash:
        st.success(_scan_flash)

    _, drive_cache_updated_at = load_drive_extracted_proposals(ctx)
    proposals_list = load_saved_proposals(ctx)

    c_sync_p1, c_sync_p2, c_sync_p3, c_sync_p4 = st.columns([2.0, 1.15, 1.3, 1.25])
    with c_sync_p1:
        st.caption(
            f"📂 **Googleドライブ抽出データ連動中** ｜ 抽出キャッシュ更新: **{drive_cache_updated_at or '未同期'}**"
        )
    with c_sync_p2:
        staff_vals = list(STAFF_MAP.values())
        _prop_def_op = active_bookmark_staff if active_bookmark_staff in staff_vals else ("水原" if "水原" in staff_vals else staff_vals[0])
        if st.session_state.get("prop_current_operator") not in staff_vals:
            st.session_state["prop_current_operator"] = _prop_def_op
        cur_op_user = st.selectbox(
            "👤 操作ユーザー（いいね・コメント用）",
            staff_vals,
            key="prop_current_operator"
        )
    _prop_nb_sig = f"{len(proposals_list)}|{drive_cache_updated_at}|{sum(len(p.get('comments') or []) for p in proposals_list)}"
    if st.session_state.get("_prop_nb_md_sig") != _prop_nb_sig:
        st.session_state["_prop_nb_md_sig"] = _prop_nb_sig
        st.session_state.pop("_prop_nb_md_text", None)
    with c_sync_p3:
        st.write("")
        if st.session_state.get("_prop_nb_md_text"):
            st.download_button(
                "💾 全履歴台帳(.md)を保存",
                data=st.session_state["_prop_nb_md_text"].encode("utf-8"),
                file_name=f"商品提案_全履歴台帳_{_now_jst_safe().strftime('%Y%m%d')}.md",
                mime="text/markdown",
                type="primary",
                use_container_width=True,
                key="dl_prop_nb_md_go",
            )
        else:
            if st.button(
                "📘 Notebook用 全履歴台帳(.md)",
                use_container_width=True,
                key="prep_prop_nb_md_btn",
                help="全提案のID・提案年月・提案者・ステータス・メモ・社内コメント全文を1本のMarkdown台帳として出力します。Gemini Notebookの台帳ソースを差し替えると過去提案を即検索できます。",
            ):
                st.session_state["_prop_nb_md_text"] = build_proposals_notebook_markdown(proposals_list, drive_cache_updated_at)
                st.rerun()
    with c_sync_p4:
        st.write("")
        if st.button("🔄 最新スキャン＆再読込", type="primary", use_container_width=True, key="reload_prop_drive_cache", help="Googleドライブの『商品提案』フォルダ（12月など新規追加分）を再スキャンして最新状態に反映します"):
            with st.spinner("📂 『商品提案』フォルダの最新ファイル（12月等）をスキャンしています..."):
                scan_res = scan_and_rebuild_proposals_drive_cache(ctx)
            sync_all_from_gdrive(force=True)
            clear_all_app_caches()
            st.session_state["_prop_scan_flash_msg"] = scan_res.get("message", "✅ 最新データへ更新しました。")
            st.rerun()

    if st.session_state.get("_prop_nb_md_text"):
        with st.expander("📋 商品提案 全履歴台帳(.md) プレビュー（Gemini Notebookへ差し替え・コピー可）", expanded=False):
            st.caption("💡 Gemini Notebook の『商品企画・リサーチ整理』ノートブックにある旧台帳を消してこの `.md` に差し替えると、最新のステータス・コメント込みで「いつ誰が何を提案したか」を即検索できます。")
            st.code(st.session_state["_prop_nb_md_text"][:18000], language="markdown")

    with st.expander("➕ 新しい商品提案を登録する（Excelは自動で1ページPDFに変換されます）", expanded=False):
        with st.form("new_proposal_form", clear_on_submit=True):
            existing_nums = [int(re.sub(r'\D', '', str(p.get("prop_id", "0"))) or 0) for p in proposals_list if str(p.get("prop_id", "")).startswith("P")]
            next_id = f"P{(max(existing_nums) + 1 if existing_nums else 1):03d}"

            nc1, nc2, nc3, nc4 = st.columns([1.0, 2.2, 1.2, 1.3])
            with nc1: new_pid = st.text_input("提案ID", value=next_id)
            with nc2: new_pname = st.text_input("提案商品名", placeholder="例: シリカゲル乾燥剤")
            _np_staff_vals = list(STAFF_MAP.values())
            _np_def_idx = _np_staff_vals.index(active_bookmark_staff) if active_bookmark_staff in _np_staff_vals else (7 if len(_np_staff_vals) > 7 else 0)
            with nc3: new_pstaff = st.selectbox("提案者", _np_staff_vals, index=_np_def_idx)
            with nc4: new_pstat = st.selectbox("初期ステータス", PROPOSAL_STATUS_LIST, index=0)

            nc5, nc6 = st.columns([2.5, 1.5])
            with nc5: new_pmemo = st.text_input("概要・ポイント・社内サーバーパス等", placeholder="例: 想定下代480円 / サーバー場所: \\\\server\\企画\\...")
            with nc6: new_ptarget = st.text_input("目標確認・発売時期", placeholder="例: 2026-12")

            up_prop_files = st.file_uploader("📎 提案書（Excel / PDF / 画像・複数同時OK）", type=["xlsx", "xls", "pdf", "png", "jpg", "jpeg"], accept_multiple_files=True)
            split_sheets_on_reg = st.checkbox("📑 Excelに複数シートがある場合、シートごとに個別提案として登録する", value=True)

            if st.form_submit_button("✅ 商品提案を登録する", type="primary", use_container_width=True):
                if not new_pname.strip():
                    st.warning("提案商品名を入力してください。")
                else:
                    img_f, xls_f, pdf_f = "", "", ""
                    saved_xls_path = ""
                    for uf in (up_prop_files or []):
                        ext = os.path.splitext(uf.name)[1].lower()
                        save_fn = f"proposal_{new_pid.strip()}{ext}"
                        save_p = os.path.join(GDRIVE_SYNC_DIR, save_fn)
                        with open(save_p, "wb") as f_o:
                            f_o.write(uf.getbuffer())
                        upload_file_to_gdrive(save_p, save_fn)

                        if ext in (".png", ".jpg", ".jpeg"):
                            img_f = save_fn
                        elif ext == ".pdf":
                            pdf_f = save_fn
                        elif ext in (".xlsx", ".xls"):
                            xls_f = save_fn
                            saved_xls_path = save_p

                    reg_sheets = []
                    if split_sheets_on_reg and saved_xls_path and os.path.exists(saved_xls_path):
                        try:
                            reg_sheets = pd.ExcelFile(saved_xls_path).sheet_names
                        except Exception:
                            reg_sheets = []

                    now_str = datetime.now().strftime("%Y/%m/%d %H:%M")
                    if len(reg_sheets) > 1:
                        new_regs = []
                        for s_idx, s_name in enumerate(reg_sheets, 1):
                            new_regs.append({
                                "prop_id": f"{new_pid.strip()}-S{s_idx:02d}",
                                "prod_name": f"{s_name}（{new_pname.strip()}）",
                                "sheet_name": s_name,
                                "staff": new_pstaff,
                                "status": new_pstat,
                                "target_date": new_ptarget.strip(),
                                "memo": new_pmemo.strip(),
                                "comments": [],
                                "likes": [],
                                "img_file": img_f,
                                "excel_file": xls_f,
                                "pdf_file": pdf_f,
                                "updated_at": now_str
                            })
                        merge_and_save_proposals(ctx, upsert_items=new_regs, insert_front=True)
                        st.success(f"✅ {len(reg_sheets)} シート分を個別の提案としてマージ登録しました！")
                    else:
                        new_reg = {
                            "prop_id": new_pid.strip(),
                            "prod_name": new_pname.strip(),
                            "sheet_name": reg_sheets[0] if reg_sheets else "",
                            "staff": new_pstaff,
                            "status": new_pstat,
                            "target_date": new_ptarget.strip(),
                            "memo": new_pmemo.strip(),
                            "comments": [],
                            "likes": [],
                            "img_file": img_f,
                            "excel_file": xls_f,
                            "pdf_file": pdf_f,
                            "updated_at": now_str
                        }
                        merge_and_save_proposals(ctx, upsert_items=[new_reg], insert_front=True)
                        st.success(f"✅ 【{new_pid}】{new_pname} をマージ登録しました！")
                    time.sleep(0.4)
                    st.rerun()

    with st.expander("🏆 報奨金ポイント自動集計（担当者別・月別｜提出1P / 継続検討10P / 商品化25P / ヒット50P）", expanded=False):
        if proposals_list:
            show_pts_tbl = st.checkbox("📊 報奨金ポイント集計を表示する（画面軽量化のため必要時のみ集計）", value=False, key="prop_show_points_agg")
            if show_pts_tbl:
                pt_rows = []
                for p in proposals_list:
                    st_nm = p.get("status", "起案中")
                    pt_val = PROPOSAL_POINT_MAP.get(st_nm, 1)
                    pt_rows.append({
                        "提案者": p.get("staff", "未設定") or "未設定",
                        "年月": _get_proposal_ym(p),
                        "ステータス": st_nm,
                        "ポイント": pt_val,
                        "報奨金額(円)": pt_val * 100
                    })
                pt_df = pd.DataFrame(pt_rows)

                pt_tab1, pt_tab2 = st.tabs(["👤 担当者別 累計ポイント", "📅 月別 × 担当者別 ポイント表"])
                with pt_tab1:
                    staff_pt_agg = pt_df.groupby("提案者", as_index=False).agg(
                        提出件数=("ステータス", "count"),
                        継続検討数=("ポイント", lambda s: int((s == 10).sum())),
                        商品化数=("ポイント", lambda s: int((s == 25).sum())),
                        ヒット数=("ポイント", lambda s: int((s == 50).sum())),
                        獲得ポイント=("ポイント", "sum"),
                        報奨金見込_円=("報奨金額(円)", "sum")
                    ).sort_values("獲得ポイント", ascending=False).reset_index(drop=True)
                    staff_pt_agg.insert(0, "順位", range(1, len(staff_pt_agg) + 1))
                    staff_pt_agg.rename(columns={"報奨金見込_円": "報奨金見込(円)"}, inplace=True)
                    render_universal_table(staff_pt_agg, max_h=340)
                    st.download_button(
                        "📥 担当者別ポイント集計をExcel保存",
                        data=generate_excel_bytes(staff_pt_agg, "担当者別ポイント集計"),
                        file_name=f"商品提案_報奨金ポイント集計_{datetime.now().strftime('%Y%m%d')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_prop_points_staff"
                    )
                with pt_tab2:
                    ym_piv = pt_df.pivot_table(index="提案者", columns="年月", values="ポイント", aggfunc="sum", fill_value=0)
                    ym_piv["合計P"] = ym_piv.sum(axis=1)
                    ym_piv["報奨金見込(円)"] = ym_piv["合計P"] * 100
                    ym_piv = ym_piv.sort_values("合計P", ascending=False).reset_index()
                    render_universal_table(ym_piv, max_h=340)
        else:
            st.info("集計対象の提案データがありません。")

    stale_threshold_days = 14
    stale_count_all = sum(
        1 for p in proposals_list
        if (_get_proposal_stale_days(p) is not None and _get_proposal_stale_days(p) >= stale_threshold_days)
    )
    stat_counts = {s: sum(1 for p in proposals_list if p.get("status") == s) for s in PROPOSAL_STATUS_LIST}
    st.markdown(f"""
    <div class="total-card">
        <b>全提案数:</b> <span style="color:#1a73e8; font-size:16px; font-weight:bold;">{len(proposals_list)} 件</span> &nbsp;|&nbsp;
        起案中: <b>{stat_counts['起案中']}</b> &nbsp;|&nbsp;
        市場調査中: <b style="color:#0284c7;">{stat_counts['市場調査中']}</b> &nbsp;|&nbsp;
        原価・仕様検討: <b>{stat_counts['原価・仕様検討']}</b> &nbsp;|&nbsp;
        サンプル確認: <b>{stat_counts['サンプル確認']}</b> &nbsp;|&nbsp;
        営業預かり: <b style="color:#7c3aed;">{stat_counts['営業預かり']}</b> &nbsp;|&nbsp;
        上長確認: <b style="color:#ea580c;">{stat_counts['上長確認']}</b> &nbsp;|&nbsp;
        採用・商品化: <b style="color:#16a34a;">{stat_counts['採用・商品化']}</b> &nbsp;|&nbsp;
        ヒット: <b style="color:#d97706;">{stat_counts['ヒット商品化']}</b> &nbsp;|&nbsp;
        見送り: <b>{stat_counts['見送り']}</b> &nbsp;|&nbsp;
        <span style="color:#dc2626; font-weight:bold;">⚠️ 滞留({stale_threshold_days}日以上): {stale_count_all} 件</span>
    </div>
    """, unsafe_allow_html=True)

    all_prop_yms = sorted({_get_proposal_ym(p) for p in proposals_list if _get_proposal_ym(p) and _get_proposal_ym(p) != "年月不明"}, reverse=True)
    recent_2_yms = set(all_prop_yms[:2])
    ym_options = (["⚡ 直近2ヶ月（高速表示）"] if len(all_prop_yms) >= 2 else []) + all_prop_yms + ["（すべて表示・全件）"]
    pf0, pf1, pf2, pf3, pf4 = st.columns([1.25, 1.0, 1.1, 1.55, 0.95])
    with pf0:
        f_pym = st.selectbox("📅 提案年月", ym_options, index=0, key="prop_filt_ym")
    with pf1:
        f_pstaff = st.selectbox("👤 提案者で絞り込み", ["（すべて）"] + list(STAFF_MAP.values()) + ["未設定"], key="prop_filt_staff")
    with pf2:
        f_pstat = st.selectbox("🚦 進捗ステータスで絞り込み", ["（すべて）"] + PROPOSAL_STATUS_LIST, key="prop_filt_stat")
    with pf3:
        f_pkw = st.text_input("🔍 商品名・ID・メモ・コメントで検索", placeholder="キーワードを入力...", key="prop_filt_kw")
    with pf4:
        st.write("")
        only_stale_chk = st.checkbox(f"⚠️ 滞留({stale_threshold_days}日+)のみ", value=False, key="prop_only_stale")

    children_by_parent = {}
    parent_items = []
    for p in proposals_list:
        par_id = str(p.get("parent_id", "") or "").strip()
        if par_id:
            children_by_parent.setdefault(par_id, []).append(p)
        else:
            parent_items.append(p)
    # 新しい年月（2026-12等）が先頭に来るように表示順を整理
    parent_items.sort(
        key=lambda x: (str(_get_proposal_ym(x) or ""), str(x.get("updated_at") or ""), str(x.get("prop_id") or "")),
        reverse=True,
    )

    # 無関係ファイル除外により全提案数が約380件台へ軽量化されたため、初期状態からすべて展開してシート名を一覧表示
    collapsed_parents = st.session_state.setdefault("collapsed_prop_parents", set())
    expanded_parents = {pid for pid in children_by_parent.keys() if pid not in collapsed_parents}

    def _build_row_dict(p_obj, is_child=False, is_excel_parent=False):
        s_days = _get_proposal_stale_days(p_obj)
        is_stale = (s_days is not None and s_days >= stale_threshold_days)
        d_ext = str(p_obj.get("drive_ext", "")).upper()
        has_pdf = "📄" if (p_obj.get("pdf_file") or d_ext == "PDF") else "-"
        has_img = "🖼️" if (p_obj.get("img_file") or d_ext in ("PNG", "JPG", "JPEG")) else "-"
        has_xls = "📊" if (p_obj.get("excel_file") or d_ext in ("XLSX", "XLS")) else "-"

        st_label = p_obj.get("status", "起案中")
        if is_stale:
            st_label = f"⚠️ {st_label} ({s_days}日滞留)"

        likes_cnt = len(p_obj.get("likes", []) or [])
        cm_list = p_obj.get("comments", []) or []
        latest_memo = cm_list[-1]["text"] if cm_list else p_obj.get("memo", "")
        if cm_list:
            latest_memo = f"💬({len(cm_list)}) {cm_list[-1].get('author','')}: {latest_memo}"

        return {
            "_is_child": is_child,
            "_is_excel_parent": is_excel_parent,
            "_raw_status": p_obj.get("status", "起案中"),
            "商品コード": str(p_obj.get("prop_id", "")),
            "提案商品名": p_obj.get("prod_name", ""),
            "提案者": p_obj.get("staff", ""),
            "進捗ステータス": st_label,
            "👍": f"👍{likes_cnt}" if likes_cnt > 0 else "-",
            "P": PROPOSAL_POINT_MAP.get(p_obj.get("status", "起案中"), 1),
            "資料": f"{has_pdf} / {has_img} / {has_xls}",
            "目標時期": p_obj.get("target_date", ""),
            "進捗メモ": latest_memo,
            "更新日時": p_obj.get("updated_at", "")
        }

    tree_rows = []
    filtered_ids = []
    visible_props_for_del = []
    for p in parent_items:
        pid_str = str(p.get("prop_id", ""))
        my_children = children_by_parent.get(pid_str, [])

        def _match_filter(obj):
            if f_pym == "⚡ 直近2ヶ月（高速表示）":
                if not f_pkw.strip() and _get_proposal_ym(obj) not in recent_2_yms:
                    return False
            elif f_pym not in ("（すべて表示・全件）", "（すべて）"):
                if _get_proposal_ym(obj) != f_pym:
                    return False
            if f_pstaff != "（すべて）" and obj.get("staff") != f_pstaff:
                return False
            if f_pstat != "（すべて）" and obj.get("status") != f_pstat:
                return False
            if f_pkw.strip():
                kw_low = f_pkw.strip().lower()
                cm_txt = " ".join(str(c.get("text", "")) + " " + str(c.get("author", "")) for c in (obj.get("comments") or []))
                hay = f"{obj.get('prop_id','')} {obj.get('prod_name','')} {obj.get('staff','')} {obj.get('status','')} {obj.get('memo','')} {obj.get('target_date','')} {cm_txt}".lower()
                if kw_low not in hay:
                    return False
            if only_stale_chk:
                sd = _get_proposal_stale_days(obj)
                if not (sd is not None and sd >= stale_threshold_days):
                    return False
            return True

        matched_children = [ch for ch in my_children if _match_filter(ch)]
        if not _match_filter(p) and not matched_children:
            continue

        d_ext = str(p.get("drive_ext", "")).upper()
        is_excel_par = bool(p.get("excel_file")) or d_ext in ("XLSX", "XLS") or bool(my_children)
        # ドライブ由来のExcel親で、配下の子シートがすべて削除されて0件になった場合は空タイトルだけ残さない
        if is_excel_par and p.get("from_drive_scan") and not my_children:
            continue

        tree_rows.append(_build_row_dict(p, is_child=False, is_excel_parent=is_excel_par))
        visible_props_for_del.append(p)
        if not is_excel_par:
            filtered_ids.append(pid_str)

        if pid_str in expanded_parents:
            show_chs = matched_children if (f_pym not in ("（すべて表示・全件）", "（すべて）") or f_pstat != "（すべて）" or f_pkw.strip() or only_stale_chk) else my_children
            for ch in show_chs:
                tree_rows.append(_build_row_dict(ch, is_child=True, is_excel_parent=False))
                visible_props_for_del.append(ch)
                filtered_ids.append(str(ch.get("prop_id", "")))

    if tree_rows:
        st.caption("💡 Excelの親コード（**▶ 提案ID**）をクリックすると配下のシート名が展開されます。シート名をクリックすると下に1ページ資料が表示されます。")
        clicked_prop = render_proposal_tree_table(ctx, 
            tree_rows,
            expanded_ids=expanded_parents,
            selected_pid=st.session_state.get("selected_prop_id", ""),
            comp_key="proposal_tree_tbl_v1",
            max_h=380
        )

        if clicked_prop and isinstance(clicked_prop, dict):
            last_pr_ts = st.session_state.get("_last_prop_click_ts", 0)
            cur_pr_ts = clicked_prop.get("ts", 0)
            if cur_pr_ts != last_pr_ts:
                st.session_state["_last_prop_click_ts"] = cur_pr_ts

                # プルダウンからステータスが変更された場合
                if clicked_prop.get("action") == "status":
                    t_pid = str(clicked_prop.get("pid", ""))
                    new_st = str(clicked_prop.get("status", ""))
                    if t_pid and new_st in PROPOSAL_STATUS_LIST:
                        merge_and_save_proposals(ctx, status_update=(t_pid, new_st, _now_jst_safe().strftime("%Y/%m/%d %H:%M")))
                        st.rerun()

                elif clicked_prop.get("sku"):
                    clicked_sku = str(clicked_prop["sku"])

                    if clicked_sku.startswith("TOGGLE::"):
                        t_pid = clicked_sku.replace("TOGGLE::", "", 1)
                        if t_pid in children_by_parent:
                            if t_pid in collapsed_parents:
                                collapsed_parents.remove(t_pid)
                            else:
                                collapsed_parents.add(t_pid)
                        else:
                            collapsed_parents.discard(t_pid)
                            par_obj = next((x for x in proposals_list if str(x.get("prop_id")) == t_pid), None)
                            if par_obj:
                                _, xlss, _ = find_proposal_attachments_all(ctx, 
                                    t_pid, par_obj.get("img_file", ""), par_obj.get("excel_file", ""), par_obj.get("pdf_file", "")
                                )
                                ep_target = xlss[0] if xlss else ""
                                if not ep_target and par_obj.get("drive_rel_path"):
                                    with st.spinner("☁️ Excelのシート一覧を取得しています..."):
                                        ep_target = _fetch_proposal_file_from_gdrive(ctx, par_obj["drive_rel_path"])
                                if ep_target and os.path.exists(ep_target):
                                    try:
                                        s_names = pd.ExcelFile(ep_target).sheet_names
                                        new_children = []
                                        for s_i, s_nm in enumerate(s_names, 1):
                                            new_ch = dict(par_obj)
                                            new_ch["prop_id"] = f"{t_pid}-S{s_i:02d}"
                                            new_ch["parent_id"] = t_pid
                                            new_ch["sheet_name"] = s_nm
                                            new_ch["prod_name"] = s_nm
                                            new_ch["comments"] = []
                                            new_ch["likes"] = []
                                            new_children.append(new_ch)
                                        if new_children:
                                            merge_and_save_proposals(ctx, upsert_items=new_children)
                                    except Exception as e_sh:
                                        st.error(f"シート読込エラー: {e_sh}")
                        st.rerun()
                    else:
                        st.session_state["selected_prop_id"] = clicked_sku
                        st.rerun()

        with st.expander("🗑️ 提案を選んで削除（複数一括OK・誤登録の取り消し）", expanded=False):
            del_opts_map = {}
            del_source = visible_props_for_del[:200] if visible_props_for_del else proposals_list[:200]
            for p_it in del_source:
                pid_d = str(p_it.get("prop_id", "")).strip()
                if not pid_d:
                    continue
                lbl_d = f"【{pid_d}】{str(p_it.get('prod_name', ''))[:42]}（{p_it.get('staff', '')} / {p_it.get('status', '')} / {p_it.get('updated_at', '')}）"
                del_opts_map[lbl_d] = pid_d
            sel_del_lbls = st.multiselect(
                "削除する提案を選択（現在絞り込み中の案件が上に表示されます）",
                options=list(del_opts_map.keys()),
                key="prop_bulk_del_multiselect",
            )
            sel_del_ids = [del_opts_map[l] for l in sel_del_lbls if l in del_opts_map]
            if not sel_del_ids:
                st.session_state.pop("_confirm_bulk_del_props", None)
            else:
                if not st.session_state.get("_confirm_bulk_del_props"):
                    if st.button(f"🗑️ 選択した {len(sel_del_ids)} 件を削除する", key="req_bulk_del_props_btn"):
                        st.session_state["_confirm_bulk_del_props"] = True
                        st.rerun()
                else:
                    st.warning(f"⚠️ 選択した **{len(sel_del_ids)} 件** の提案を本当に削除しますか？（誤操作防止の確認）")
                    bd_c1, bd_c2 = st.columns([1.5, 1.5])
                    with bd_c1:
                        st.markdown("<span class='asahi-danger-btn-marker' style='display:none;'></span>", unsafe_allow_html=True)
                        if st.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key="cfm_bulk_del_props_yes"):
                            del_set_all = set(sel_del_ids)
                            for p_it in proposals_list:
                                if str(p_it.get("parent_id", "") or "").strip() in del_set_all:
                                    del_set_all.add(str(p_it.get("prop_id", "")).strip())
                            merge_and_save_proposals(ctx, delete_ids=list(del_set_all))
                            if str(st.session_state.get("selected_prop_id", "")).strip() in del_set_all:
                                st.session_state.pop("selected_prop_id", None)
                            st.session_state.pop("_confirm_bulk_del_props", None)
                            st.session_state.pop("prop_bulk_del_multiselect", None)
                            st.success(f"🗑️ {len(sel_del_ids)} 件の提案を削除しました。")
                            time.sleep(0.4)
                            st.rerun()
                    with bd_c2:
                        if st.button("キャンセル", use_container_width=True, key="cfm_bulk_del_props_no"):
                            st.session_state.pop("_confirm_bulk_del_props", None)
                            st.rerun()

        sel_pid = st.session_state.get("selected_prop_id")
        if sel_pid:
            st.divider()
            render_proposal_detail_panel(ctx,
                sel_pid,
                filtered_ids=filtered_ids,
                current_user=cur_op_user,
                stale_threshold=stale_threshold_days,
                proposals_override=proposals_list,
            )
    else:
        st.info("条件に一致する商品提案がありません。検索条件を変更するか、上の「➕ 新しい商品提案を登録する」から追加してください。")
    st.stop()
