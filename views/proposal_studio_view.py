# -*- coding: utf-8 -*-
"""
PROPOSAL & OEM STUDIO（柱②：土曜モック v2.7 デザイン＆遷移 本番統合ビュー）
========================================================================
- 上部1行ナビ：[提案先会社] | [🏠 ギャラリー＆トレイ] | [📋 スピード仕分け] | [📖 フリップブック] | [🧩 OEMパズル] | [🏆 成績]
- レイアウト：左トレイ30% × 右ギャラリー70%（1ページ18件ページング・画像キャッシュ max_entries=60）
- 2段階フォールバック Left Join（saved_proposals.json 正 × proposal_ai_catalog.json 従）
- ZIP解凍先：tempfile.gettempdir() 配下の modifiedTime ハッシュ付きフォルダ（衝突ゼロ・欠損時プレースホルダ）
- 詳細モーダル ＆ スピード仕分けから9段階進捗・部署・販路・動き・社内推しポイント・コメントを直接編集＆安全マージ保存
- ホワイトリスト物理クリーン変換によるお客様出力HTML（縦スクロール⇄scroll-snapスライド＋mailto:＆コピー）
"""
from __future__ import annotations

import html as _html
import json
import os
import threading
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd
import streamlit as st

from core.proposal_catalog_core import (
    ACTION_OPTIONS,
    CHANNEL_OPTIONS,
    DEPT_OPTIONS,
    PRICE_MODES,
    PROGRESS_OPTIONS,
    append_sent_history,
    build_clean_hybrid_catalog_payload,
    build_digest_summary_png,
    build_flipbook_catalog_html,
    build_hybrid_catalog_html,
    build_safe_mailto_payload,
    build_sales_email_draft,
    detect_duplicate_proposals,
    extract_zip_to_versioned_tempdir,
    get_proposal_points,
    left_join_saved_and_catalog,
    mark_proposals_deleted,
    merge_and_save_catalog_overrides,
    merge_and_save_rep_catalog,
    merge_and_save_saved_proposals,
    resolve_gallery_page,
    resolve_item_image_bytes,
    restore_deleted_proposals,
    run_locked_read_merge_write,
)


@st.cache_resource(show_spinner=False)
def _get_proposal_write_lock() -> threading.Lock:
    """プロセス共通の書き込み排他ロック（P0-1 同時編集保護）。"""
    return threading.Lock()


def _pull_latest_json_from_drive(paths: dict[str, Path], filename: str) -> Any:
    """
    P0-1：クラウド環境等で Drive 接続が可能な場合、書き込み直前に最新JSONを1回直接取得（Pull）する。
    取得不可・ローカル環境時は None を返してローカルJSON読込へフォールバック。
    """
    fetch_cb = paths.get("_fetch_json_cb")
    if callable(fetch_cb):
        try:
            val = fetch_cb(filename)
            if val is not None:
                return val
        except Exception:
            pass
    gdrive_cb = paths.get("_gdrive_cb")
    if callable(gdrive_cb):
        try:
            svc, root_fid = gdrive_cb()
            if svc and root_fid:
                esc_nm = str(filename).replace("'", "\\'")
                res = svc.files().list(
                    q=f"'{root_fid}' in parents and name = '{esc_nm}' and trashed = false",
                    fields="files(id, name)",
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                ).execute().get("files", [])
                if res:
                    from googleapiclient.http import MediaIoBaseDownload
                    import io as _io_pull
                    req = svc.files().get_media(fileId=res[0]["id"], supportsAllDrives=True)
                    fh = _io_pull.BytesIO()
                    dl = MediaIoBaseDownload(fh, req)
                    done = False
                    while not done:
                        _, done = dl.next_chunk()
                    return json.loads(fh.getvalue().decode("utf-8"))
        except Exception:
            pass
    return None

SALES_REPS_DEFAULT = ["水原", "佐藤", "鈴木", "高橋", "田中"]


# =========================================================================
# 1. データファイル探索 ＆ キャッシュ付画像解決（1GBメモリ保護）
# =========================================================================
def resolve_studio_data_paths(
    base_dir: str,
    base_share: str = "",
    gdrive_sync_dir: str = "",
) -> dict[str, Path]:
    """本番（Gドライブ同期キャッシュ／会社PC共有フォルダ）最優先でスタジオ用JSON・ZIPのパスを解決する。"""
    bdir = Path(base_dir)
    sync_dir = Path(gdrive_sync_dir) if gdrive_sync_dir else (bdir / "_gdrive_sync_cache")
    share_dir = Path(base_share) if base_share else Path(r"G:\マイドライブ\売上ダッシュボード")
    local_studio_dir = bdir / "_oem_local_data" / "studio"
    local_studio_dir.mkdir(parents=True, exist_ok=True)

    # 1) saved_proposals.json（既存正マスター優先：より新しい方を優先）
    saved_cands = [p for p in (sync_dir / "saved_proposals.json", share_dir / "saved_proposals.json", bdir / "saved_proposals.json", local_studio_dir / "saved_proposals.json") if p.is_file()]
    if saved_cands:
        saved_path = max(saved_cands, key=lambda p: p.stat().st_mtime)
    else:
        saved_path = (sync_dir if sync_dir.is_dir() else local_studio_dir) / "saved_proposals.json"

    # 2) proposal_ai_catalog.json（本番Gドライブ／同期キャッシュ優先 → テスト出力フォールバック）
    cat_cands: list[Path] = [
        share_dir / "proposal_ai_catalog.json",
        sync_dir / "proposal_ai_catalog.json",
        bdir / "proposal_ai_catalog.json",
    ]
    bkp_root = bdir / "_backups"
    if bkp_root.is_dir():
        try:
            for nm in sorted(os.listdir(bkp_root), reverse=True):
                if nm.startswith(("proposal_full_build", "proposal_studio_test", "proposal_dryrun")):
                    cand = bkp_root / nm / "proposal_ai_catalog.json"
                    if cand.is_file():
                        cat_cands.append(cand)
        except OSError:
            pass
    cat_cands.append(local_studio_dir / "proposal_ai_catalog.json")
    catalog_path = next((p for p in cat_cands if p.is_file()), local_studio_dir / "proposal_ai_catalog.json")
    catalog_dir = catalog_path.parent

    # 3) 2本ZIP（本番フォルダ／同期キャッシュ／カタログ同フォルダ）
    def _find_zip(fname: str) -> Path:
        for d in (share_dir, sync_dir, catalog_dir, local_studio_dir):
            p = d / fname
            if p.is_file():
                return p
        return (sync_dir if sync_dir.is_dir() else local_studio_dir) / fname

    # 4) 営業マイカタログ ＆ 送付履歴（本番フォルダ優先）
    rep_path = next(
        (d / "rep_catalogs.json" for d in (share_dir, sync_dir, local_studio_dir) if (d / "rep_catalogs.json").is_file()),
        (share_dir if share_dir.is_dir() else (sync_dir if sync_dir.is_dir() else local_studio_dir)) / "rep_catalogs.json",
    )
    hist_path = next(
        (d / "catalog_sent_history.json" for d in (share_dir, sync_dir, local_studio_dir) if (d / "catalog_sent_history.json").is_file()),
        (share_dir if share_dir.is_dir() else (sync_dir if sync_dir.is_dir() else local_studio_dir)) / "catalog_sent_history.json",
    )

    return {
        "saved_proposals": saved_path,
        "catalog": catalog_path,
        "thumbs_list_zip": _find_zip("proposal_thumbs_list.zip"),
        "thumbs_out_zip": _find_zip("proposal_thumbs_out.zip"),
        "thumbs_local_dir": catalog_dir / "proposal_thumbs",
        "rep_catalogs": rep_path,
        "sent_history": hist_path,
        "sync_dir": sync_dir,
        "share_dir": share_dir,
    }


def _load_json_file(path: Path, default: Any) -> Any:
    if not path or not path.is_file():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


@st.cache_data(show_spinner=False, max_entries=60)
def _cached_item_image_bytes(
    prop_id: str,
    title: str,
    category: str,
    catch_default: str,
    primary_img_json: str,
    thumbs_dir_str: str,
    prefer_hd: bool,
) -> bytes:
    """画像読込キャッシュ（max_entries=60 で1GBメモリ枠を保護）。"""
    _ = prop_id
    try:
        p_img = json.loads(primary_img_json) if primary_img_json else None
    except Exception:
        p_img = None
    dummy_item = {
        "title": title,
        "category": category,
        "catch_default": catch_default,
        "primary_img": p_img,
    }
    tdir = Path(thumbs_dir_str) if thumbs_dir_str else None
    return resolve_item_image_bytes(dummy_item, thumbs_dir=tdir, prefer_hd=prefer_hd)


def _get_item_img_bytes(item: dict[str, Any], thumbs_dir: Optional[Path], prefer_hd: bool = False) -> bytes:
    p_img = item.get("primary_img")
    return _cached_item_image_bytes(
        str(item.get("prop_id") or ""),
        str(item.get("title") or ""),
        str(item.get("category") or ""),
        str(item.get("catch_default") or ""),
        json.dumps(p_img, ensure_ascii=False, sort_keys=True) if isinstance(p_img, dict) else "",
        str(thumbs_dir) if thumbs_dir else "",
        prefer_hd,
    )


def _inject_studio_css() -> None:
    st.markdown(
        """
        <style>
        .studio-logo { font-size: 1.15rem; font-weight: 900; letter-spacing: 0.04em; color: #065f46; line-height: 1.2; }
        .studio-sub { font-size: 0.74rem; color: #64748b; font-weight: 600; }
        .card-title-1line {
            font-size: 0.90rem; font-weight: 800; color: #0f172a;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            margin: 5px 0 3px 0;
        }
        .card-point-1line {
            font-size: 0.76rem; color: #475569;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            margin: 2px 0 6px 0;
        }
        .mini-badge {
            display: inline-block; padding: 1px 7px; border-radius: 999px;
            font-size: 0.70rem; font-weight: 700; margin-right: 4px;
        }
        .badge-prog { background: #ecfdf5; color: #047857; }
        .badge-stale { background: #fef2f2; color: #b91c1c; }
        .badge-sheet { background: #eff6ff; color: #1d4ed8; }
        .badge-mkt { background: #fff7ed; color: #c2410c; border: 1px solid #fdba74; }
        .badge-sent { background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }
        .by-owner { font-size: 0.72rem; color: #64748b; font-weight: 600; float: right; }
        .tray-header {
            background: linear-gradient(120deg, #065f46 0%, #0f766e 100%);
            color: #ffffff; border-radius: 12px; padding: 12px 16px; margin-bottom: 10px;
        }
        .empty-guide {
            background: #ffffff; border: 1.5px dashed #94a3b8; border-radius: 10px;
            padding: 14px; font-size: 0.84rem; color: #334155; line-height: 1.7; margin-bottom: 12px;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _get_last_sent_map(sent_history: list[dict[str, Any]], customer_name: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for h in sent_history or []:
        if not isinstance(h, dict):
            continue
        if str(h.get("customer") or "") != str(customer_name):
            continue
        dt = str(h.get("date") or "")[-5:].replace("-", "/")
        for pid in (h.get("proposal_ids") or []):
            out[str(pid)] = dt
    return out


def _build_15sec_pitch(item: dict[str, Any], customer_name: str) -> str:
    return (
        f"①【導入フック】{customer_name}様向けに『{item.get('title','')}』を厳選しました。\n"
        f"②【売りポイント】{item.get('catch_default','')}（{item.get('features_text','')[:36]}）\n"
        f"③【次の一歩】サンプル確認・仕様調整も柔軟に対応可能です。"
    )


def _load_studio_state(paths: dict[str, Path]) -> tuple[list[dict[str, Any]], dict[str, Any], list[dict[str, Any]], Path]:
    """正マスター＋カタログキャッシュを2段階フォールバック Left Join して返す。"""
    saved_raw = _load_json_file(paths["saved_proposals"], [])
    cat_raw = _load_json_file(paths["catalog"], {})
    if not isinstance(cat_raw, dict):
        cat_raw = {}
    items = left_join_saved_and_catalog(saved_raw, cat_raw)

    rep_raw = _load_json_file(paths["rep_catalogs"], {})
    if not isinstance(rep_raw, dict):
        rep_raw = {}
    for rep in SALES_REPS_DEFAULT:
        if rep not in rep_raw:
            rep_raw[rep] = {"items": [], "updated_at": ""}

    hist_raw = _load_json_file(paths["sent_history"], [])
    if not isinstance(hist_raw, list):
        hist_raw = []

    # 一覧用ZIPを modifiedTime ハッシュ付き /tmp フォルダへ安全展開（欠損・空ZIPでも落ちない）
    list_zip = paths["thumbs_list_zip"]
    if list_zip.is_file():
        list_dir = extract_zip_to_versioned_tempdir(list_zip, kind="list")
    else:
        list_dir = paths["thumbs_local_dir"]

    return items, rep_raw, hist_raw, list_dir


def _sync_saved_json_to_cloud_and_mirror(
    target_path: Path,
    paths: dict[str, Path],
    upload_cb=None,
) -> None:
    """保存したJSONを同期キャッシュへミラーし、クラウド環境では upload_file_to_gdrive で安全上書き同期する。"""
    try:
        raw_b = target_path.read_bytes()
        for alt_dir in (paths.get("sync_dir"), paths.get("share_dir")):
            if alt_dir and Path(alt_dir).is_dir():
                alt_p = Path(alt_dir) / target_path.name
                if alt_p.resolve() != target_path.resolve():
                    try:
                        alt_p.write_bytes(raw_b)
                    except OSError:
                        pass
    except Exception:
        pass
    if callable(upload_cb):
        try:
            upload_cb(str(target_path), target_path.name)
        except Exception:
            pass


def _resolve_hd_thumbs_dir(paths: dict[str, Path], get_gdrive_cb=None) -> Path:
    """高画質1200px用ZIPは詳細拡大・HTML出力時のみ遅延展開（クラウド時はオンデマンドDL）。"""
    if get_gdrive_cb is None:
        get_gdrive_cb = paths.get("_gdrive_cb")
    out_zip = paths["thumbs_out_zip"]
    if not out_zip.is_file() and callable(get_gdrive_cb) and not st.session_state.get("_pcs_hd_zip_tried"):
        st.session_state["_pcs_hd_zip_tried"] = True
        try:
            svc, fid = get_gdrive_cb()
            if svc and fid:
                res = svc.files().list(
                    q=f"'{fid}' in parents and name = 'proposal_thumbs_out.zip' and trashed = false",
                    fields="files(id, name)",
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                ).execute().get("files", [])
                if res:
                    from googleapiclient.http import MediaIoBaseDownload
                    import io as _io
                    req = svc.files().get_media(fileId=res[0]["id"], supportsAllDrives=True)
                    fh = _io.BytesIO()
                    dl = MediaIoBaseDownload(fh, req)
                    done = False
                    while not done:
                        _, done = dl.next_chunk()
                    out_zip.parent.mkdir(parents=True, exist_ok=True)
                    out_zip.write_bytes(fh.getvalue())
        except Exception:
            pass
    if out_zip.is_file():
        return extract_zip_to_versioned_tempdir(out_zip, kind="out")
    list_zip = paths.get("thumbs_list_zip")
    if list_zip and list_zip.is_file():
        return extract_zip_to_versioned_tempdir(list_zip, kind="list")
    return paths["thumbs_local_dir"]


def _get_rep_items(rep_raw: dict[str, Any], rep_name: str) -> list[str]:
    ent = rep_raw.get(rep_name)
    if isinstance(ent, dict):
        return list(ent.get("items") or [])
    if isinstance(ent, list):
        return list(ent)
    return []


def _save_rep_items(paths: dict[str, Path], rep_name: str, item_ids: list[str], upload_cb=None) -> None:
    if upload_cb is None:
        upload_cb = paths.get("_upload_cb")
    run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=paths["rep_catalogs"],
        default_factory=dict,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        merge_op=lambda load_fn, save_fn: merge_and_save_rep_catalog(
            load_fn=load_fn,
            save_fn=save_fn,
            staff_name=rep_name,
            item_ids=item_ids,
        ),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, upload_cb=upload_cb),
    )
    _cached_item_image_bytes.clear()


def _save_proposal_edit(
    paths: dict[str, Path],
    item: dict[str, Any],
    field_updates: Optional[dict[str, Any]] = None,
    append_comment: Optional[dict[str, Any]] = None,
    toggle_like_user: Optional[str] = None,
    upsert_new: Optional[dict[str, Any]] = None,
    upload_cb=None,
) -> None:
    if upload_cb is None:
        upload_cb = paths.get("_upload_cb")
    pid = str(item.get("prop_id") or "")
    fallback_new = upsert_new or {
        "prop_id": pid,
        "parent_id": str(item.get("parent_id") or ""),
        "drive_rel_path": str(item.get("drive_rel_path") or ""),
        "sheet_name": str(item.get("sheet_name") or ""),
        "prod_name": str(item.get("title") or ""),
        "staff": str(item.get("staff") or "未設定"),
        "status": str(item.get("status") or "起案中"),
        "dept": str(item.get("dept") or "共通"),
        "channels": list(item.get("channels") or ["生協", "量販"]),
        "action_tag": str(item.get("action_tag") or "🔥 優先提案"),
        "push_point": str(item.get("push_point") or ""),
        "memo": str(item.get("memo") or ""),
        "comments": list(item.get("comments") or []),
        "likes": list(item.get("likes") or []),
        "pickup_count": int(item.get("pickup_count") or 0),
    }
    run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=paths["saved_proposals"],
        default_factory=list,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        merge_op=lambda load_fn, save_fn: merge_and_save_saved_proposals(
            load_fn=load_fn,
            save_fn=save_fn,
            prop_id=pid,
            field_updates=field_updates,
            append_comment=append_comment,
            toggle_like_user=toggle_like_user,
            upsert_new_record=fallback_new,
        ),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, upload_cb=upload_cb),
    )
    _cached_item_image_bytes.clear()


def _save_catalog_overrides_locked(
    paths: dict[str, Path],
    catalog_id: str,
    overrides_patch: dict[str, Any],
    lock_all: Optional[bool] = None,
) -> None:
    run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=paths["catalog"],
        default_factory=dict,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        merge_op=lambda load_fn, save_fn: merge_and_save_catalog_overrides(
            load_fn=load_fn,
            save_fn=save_fn,
            catalog_id=catalog_id,
            overrides_patch=overrides_patch,
            lock_all=lock_all,
        ),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, upload_cb=paths.get("_upload_cb")),
    )
    _cached_item_image_bytes.clear()


def _append_sent_history_locked(paths: dict[str, Path], entry: dict[str, Any]) -> None:
    run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=paths["sent_history"],
        default_factory=list,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        merge_op=lambda load_fn, save_fn: append_sent_history(
            load_fn=load_fn,
            save_fn=save_fn,
            entry=entry,
        ),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, upload_cb=paths.get("_upload_cb")),
    )


def _delete_proposals_safe(
    paths: dict[str, Path],
    prop_ids: list[str],
    items_map: dict[str, dict[str, Any]],
    rep_raw: Optional[dict[str, Any]] = None,
) -> int:
    """不要・重複企画を `_deleted: True` で排他ロック＋Drive最新Pull後マージ削除。"""
    cnt = run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=paths["saved_proposals"],
        default_factory=list,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        merge_op=lambda load_fn, save_fn: mark_proposals_deleted(
            load_fn=load_fn,
            save_fn=save_fn,
            prop_ids=prop_ids,
            fallback_items_map=items_map,
        ),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, upload_cb=paths.get("_upload_cb")),
    )
    if cnt > 0:
        del_set = {str(x) for x in prop_ids}
        if isinstance(rep_raw, dict):
            for rname in list(rep_raw.keys()):
                cur_ids = _get_rep_items(rep_raw, rname)
                nxt_ids = [x for x in cur_ids if x not in del_set]
                if len(nxt_ids) != len(cur_ids):
                    _save_rep_items(paths, rname, nxt_ids)
        _cached_item_image_bytes.clear()
    return cnt


def _restore_proposals_safe(paths: dict[str, Path], prop_ids: list[str]) -> int:
    cnt = run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=paths["saved_proposals"],
        default_factory=list,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        merge_op=lambda load_fn, save_fn: restore_deleted_proposals(
            load_fn=load_fn,
            save_fn=save_fn,
            prop_ids=prop_ids,
        ),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, upload_cb=paths.get("_upload_cb")),
    )
    if cnt > 0:
        _cached_item_image_bytes.clear()
    return cnt


def _resolve_original_proposal_file(paths: dict[str, Path], rel_path: str, fetch_remote: bool = False) -> Optional[Path]:
    """原本の企画Excel / PDFファイルをローカル共有フォルダ・キャッシュ・(必要時)Gドライブから解決する。"""
    if not rel_path:
        return None
    norm_rel = str(rel_path).replace("\\", "/").strip("/")
    share_dir = paths.get("share_dir")
    if share_dir:
        cand_local = Path(share_dir) / "商品提案" / norm_rel.replace("/", os.sep)
        if cand_local.is_file():
            return cand_local
    sync_dir = paths.get("sync_dir")
    if sync_dir:
        import re as _re_f
        safe_nm = _re_f.sub(r'[\\/:*?"<>|]', "_", norm_rel)
        cache_p = Path(sync_dir) / "proposal_files" / safe_nm
        if cache_p.is_file() and cache_p.stat().st_size > 0:
            return cache_p
        if fetch_remote and callable(paths.get("_gdrive_cb")):
            try:
                svc, root_fid = paths["_gdrive_cb"]()
                if svc and root_fid:
                    parts = ["商品提案"] + [p for p in norm_rel.split("/") if p]
                    curr = root_fid
                    for idx_p, part_nm in enumerate(parts):
                        esc_nm = part_nm.replace("'", "\\'")
                        is_last = (idx_p == len(parts) - 1)
                        q = (
                            f"'{curr}' in parents and name = '{esc_nm}' and trashed = false"
                            if is_last
                            else f"'{curr}' in parents and name = '{esc_nm}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
                        )
                        res = svc.files().list(
                            q=q, fields="files(id, name)", supportsAllDrives=True, includeItemsFromAllDrives=True
                        ).execute().get("files", [])
                        if not res:
                            return None
                        if is_last:
                            from googleapiclient.http import MediaIoBaseDownload
                            import io as _io_orig
                            req = svc.files().get_media(fileId=res[0]["id"], supportsAllDrives=True)
                            fh = _io_orig.BytesIO()
                            dl = MediaIoBaseDownload(fh, req)
                            done = False
                            while not done:
                                _, done = dl.next_chunk()
                            cache_p.parent.mkdir(parents=True, exist_ok=True)
                            cache_p.write_bytes(fh.getvalue())
                            return cache_p
                        curr = res[0]["id"]
            except Exception:
                return None
    return None


def _render_original_file_download_ui(paths: dict[str, Path], item: dict[str, Any], key_prefix: str) -> None:
    """企画の原本 Excel / PDF ダウンロードボタンを描画（ローカル即DL・クラウドは1クリック遅延取得）。"""
    rel_p = str(item.get("drive_rel_path") or "").strip()
    if not rel_p:
        return
    fname = os.path.basename(rel_p.replace("\\", "/")) or f"{item.get('prop_id', 'proposal')}.xlsx"
    ext = os.path.splitext(fname)[1].lower()
    mime = "application/pdf" if ext == ".pdf" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    icon_lbl = "📄 原本PDF" if ext == ".pdf" else "📊 原本Excel"

    local_p = _resolve_original_proposal_file(paths, rel_p, fetch_remote=False)
    if local_p and local_p.is_file():
        try:
            raw_b = local_p.read_bytes()
            st.download_button(
                f"📥 {icon_lbl}をダウンロード（{fname[:24]}）",
                data=raw_b,
                file_name=fname,
                mime=mime,
                use_container_width=True,
                key=f"{key_prefix}_dl_orig_{item.get('prop_id', '')}",
            )
            return
        except OSError:
            pass

    # クラウド環境等で未キャッシュの場合：押下時のみオンデマンド取得
    if st.button(f"☁️ {icon_lbl}を取得してダウンロード準備", use_container_width=True, key=f"{key_prefix}_fetch_orig_{item.get('prop_id', '')}"):
        with st.spinner("Googleドライブから原本ファイルを取得中..."):
            fetched = _resolve_original_proposal_file(paths, rel_p, fetch_remote=True)
        if fetched and fetched.is_file():
            st.toast("原本ファイルのダウンロード準備ができました！")
            st.rerun()
        else:
            st.warning("原本ファイルが見つかりませんでした（移動・削除済みの可能性があります）。")


def _render_sellersprite_market_panel(item: dict[str, Any]) -> None:
    """水原さんの企画書等に含まれるセラースプライト（Amazon売れ数）情報を分かりやすく表示（社内専用）。"""
    md = item.get("market_data") or {}
    tables = md.get("tables") or []
    if not tables:
        return
    st.markdown("##### 🛒 Amazon市場売れ数データ（セラースプライト・社内参考）")
    for idx_t, tb in enumerate(tables):
        lbl = str(tb.get("label") or f"競合 #{idx_t + 1}")
        m_cnt = int(tb.get("actual_months") or 0)
        ann_lbl = "年間販売数(12ヶ月)" if m_cnt >= 12 else f"年間換算({m_cnt}ヶ月実績)"
        if len(tables) > 1:
            st.caption(f"📌 **{lbl}**（最新月：{tb.get('latest_ym', '—')}）")
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("月平均販売数", f"{int(tb.get('avg_monthly_qty') or 0):,}個/月", delta=f"最新月 {int(tb.get('latest_qty') or 0):,}個", delta_color="off")
        k2.metric(ann_lbl, f"{int(tb.get('annual_qty') or 0):,}個/年")
        ann_s = int(tb.get("annual_sales") or 0)
        k3.metric("年間市場売上", f"約{ann_s / 10000:,.0f}万円" if ann_s >= 10000 else (f"¥{ann_s:,}" if ann_s > 0 else "—"))
        avg_p = int(tb.get("avg_unit_price") or 0)
        k4.metric("平均実売単価", f"¥{avg_p:,}" if avg_p > 0 else "—")

        m_rows = tb.get("monthly_rows") or []
        if m_rows:
            with st.expander(f"📅 {lbl} の月別販売推移を見る（直近{len(m_rows)}ヶ月）", expanded=(idx_t == 0 and len(tables) == 1)):
                df_m = pd.DataFrame([
                    {"年月": r["ym"], "販売数(個)": int(r["qty"]), "販売額(円)": int(r.get("sales") or 0)}
                    for r in m_rows
                ])
                st.dataframe(df_m, use_container_width=True, hide_index=True, height=min(240, 38 + len(df_m) * 35))


def _trigger_scroll_to_top_if_needed() -> None:
    """下部ページネーション押下直後に画面最上部へ自動スクロールする（1回のみ発火）。"""
    if st.session_state.pop("_pcs_scroll_top", False):
        st.components.v1.html(
            """
            <script>
            (function() {
              try {
                const doc = window.parent.document;
                const targets = [
                  doc.querySelector('[data-testid="stMain"]'),
                  doc.querySelector('section.main'),
                  doc.querySelector('.main'),
                  doc.documentElement,
                  doc.body
                ];
                targets.forEach(el => { if (el && el.scrollTo) el.scrollTo({top: 0, behavior: 'instant'}); if (el) el.scrollTop = 0; });
                window.parent.scrollTo(0, 0);
              } catch (e) {}
            })();
            </script>
            """,
            height=0,
        )


# =========================================================================
# 2. 🏆 成績モーダル（実集計ポイント＋提案者MVP＋60日放置アラート）
# =========================================================================
@st.dialog("🏆 社内インサイト（獲得ポイント・提案者MVP ＆ 60日放置アラート）", width="large")
def open_insights_dialog(items: list[dict[str, Any]], sent_history: list[dict[str, Any]]) -> None:
    if not items:
        st.info("集計対象の企画データがありません。")
        return

    cur_ym = datetime.now().strftime("%Y-%m")
    rows = []
    for it in items:
        rows.append({
            "企画ID": it["prop_id"],
            "企画名": it["title"],
            "提案者": it["staff"] or "未設定",
            "進捗": it["status"],
            "獲得ポイント": int(it["points"]),
            "今月ポイント": int(it["points"]) if str(it.get("updated_at") or "").startswith(cur_ym) else 0,
            "ピックアップ回数": int(it.get("pickup_count") or 0),
            "動き": it["action_tag"],
            "更新経過日": int(it.get("stale_days") or 0),
            "推しポイント": it.get("push_point") or "",
        })
    df_p = pd.DataFrame(rows)

    st.markdown("#### 🏅 提案者別ランキング（既存ポイント体系 1/10/25/50pt × 今月ポイント × ピックアップ数）")
    mvp_df = (
        df_p.groupby("提案者", as_index=False)
        .agg(
            企画数=("企画ID", "count"),
            累計獲得ポイント=("獲得ポイント", "sum"),
            今月獲得ポイント=("今月ポイント", "sum"),
            営業ピックアップ数=("ピックアップ回数", "sum"),
            優先提案件数=("動き", lambda s: int((s == "🔥 優先提案").sum())),
        )
        .sort_values(["累計獲得ポイント", "営業ピックアップ数"], ascending=False)
    )
    st.dataframe(mvp_df, use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("#### ⏰ 60日以上動いていない『放置企画』アラート（見送り除く）")
    stale = df_p[(df_p["更新経過日"] >= 60) & (df_p["動き"] != "🗃️ 見送り")].sort_values("更新経過日", ascending=False)
    if stale.empty:
        st.success("60日以上放置されている企画はありません！")
    else:
        st.dataframe(
            stale[["企画ID", "企画名", "提案者", "進捗", "動き", "更新経過日", "推しポイント"]],
            use_container_width=True,
            hide_index=True,
        )

    st.divider()
    st.markdown("#### 📨 最近のカタログ送付履歴（かぶり防止ログ）")
    if sent_history:
        st.dataframe(
            pd.DataFrame([
                {
                    "送付日": h.get("date", ""),
                    "担当": h.get("staff", ""),
                    "送付先会社": h.get("customer", ""),
                    "送付企画": ", ".join(h.get("proposal_ids") or []),
                }
                for h in reversed(sent_history[-15:])
            ]),
            use_container_width=True,
            hide_index=True,
        )
    else:
        st.caption("まだ送付履歴はありません。左トレイからHTMLカタログを保存すると自動記録されます。")


# =========================================================================
# 3. 🔍 企画詳細・社内編集 ＆ 15秒ピッチ モーダル（スクロール位置維持）
# =========================================================================
@st.dialog("🔍 企画詳細・社内編集 ＆ 15秒ピッチ", width="large")
def open_proposal_detail_dialog(
    item: dict[str, Any],
    paths: dict[str, Path],
    customer_name: str,
    active_rep: str,
) -> None:
    pid = item["prop_id"]
    hd_dir = _resolve_hd_thumbs_dir(paths)
    extra_sheets = item.get("extra_sheets") or []

    c_img, c_form = st.columns([1.15, 1.1], gap="medium")
    with c_img:
        st.image(_get_item_img_bytes(item, hd_dir, prefer_hd=True), use_container_width=True)
        pt_val = get_proposal_points(item["status"])
        st.info(
            f"👤 提案者：**{item['staff']}** ｜ 進捗：**{item['status']}（{pt_val}pt）** ｜ "
            f"経過：**{item['stale_days']}日** ｜ 👍 **{len(item.get('likes') or [])}**"
        )
        _render_original_file_download_ui(paths, item, key_prefix="dlg")
        _render_sellersprite_market_panel(item)

        # 未展開の複数シートExcel用：他シート切替確認 ＋ 個別案件展開ボタン
        if extra_sheets:
            with st.expander(f"📑 同じExcel内の他シート（他 {len(extra_sheets)} シート）を確認・個別展開", expanded=False):
                for s_idx, sh_rec in enumerate(extra_sheets):
                    sh_nm = sh_rec.get("sheet_name") or f"シート{s_idx+2}"
                    sh_ai = sh_rec.get("ai_fields") or {}
                    sc1, sc2 = st.columns([2.2, 1.1], vertical_alignment="center")
                    sc1.markdown(f"**{sh_nm}** — {sh_ai.get('title', '')}")
                    if sc2.button("個別案件として展開", key=f"expand_sh_{pid}_{s_idx}", use_container_width=True):
                        new_child_id = f"{pid}-S{s_idx+2:02d}"
                        child_rec = {
                            "prop_id": new_child_id,
                            "parent_id": pid,
                            "drive_rel_path": item["drive_rel_path"],
                            "sheet_name": sh_nm,
                            "prod_name": sh_ai.get("title") or sh_nm,
                            "staff": item["staff"],
                            "status": item["status"],
                            "dept": item["dept"],
                            "channels": list(sh_ai.get("channels") or item["channels"]),
                            "action_tag": item["action_tag"],
                            "push_point": "",
                            "memo": "",
                            "comments": [],
                            "likes": [],
                        }
                        _save_proposal_edit(
                            paths,
                            {"prop_id": new_child_id},
                            upsert_new=child_rec,
                        )
                        st.toast(f"シート『{sh_nm}』を個別案件として展開しました！")
                        st.rerun()

        st.markdown(f"**🎤 {customer_name} 向け「15秒ひとことピッチ」**")
        st.code(_build_15sec_pitch(item, customer_name), language=None)

        if item.get("clean_text"):
            with st.expander("📝 原価マスク済 抽出テキスト（確認用）", expanded=False):
                st.caption(f"🔴 マスク済：{len(item.get('masked_logs') or [])}件 ／ 🟡 確認：{len(item.get('needs_review_logs') or [])}件")
                st.text_area("clean", value=item["clean_text"][:2500], height=160, label_visibility="collapsed", key=f"dlg_cln_{pid}")

    with c_form:
        st.caption(f"ID：`{pid}` ｜ 年月：{item['target_ym']} ｜ シート：{item['sheet_name'] or '（代表）'}")
        new_title = st.text_input(
            "商品名（企画名）※「提案3」などの仮名もここで変更可",
            value=item["title"],
            key=f"dlg_title_main_{pid}",
        )

        r1, r2 = st.columns(2)
        new_staff = r1.text_input("提案者", value=item["staff"], key=f"dlg_own_{pid}")
        new_prog = r2.selectbox(
            "進捗ステータス（9段階）",
            PROGRESS_OPTIONS,
            index=PROGRESS_OPTIONS.index(item["status"]) if item["status"] in PROGRESS_OPTIONS else 0,
            key=f"dlg_prg_{pid}",
        )
        new_point = st.text_input(
            "社内推しポイント（一覧表示用・お客様出力時は物理カット）",
            value=item["push_point"],
            key=f"dlg_pt_{pid}",
        )
        new_dept = st.radio(
            "部署",
            DEPT_OPTIONS,
            index=DEPT_OPTIONS.index(item["dept"]) if item["dept"] in DEPT_OPTIONS else 0,
            horizontal=True,
            key=f"dlg_dept_{pid}",
        )
        new_channels = st.multiselect(
            "販路タグ",
            CHANNEL_OPTIONS,
            default=[c for c in item["channels"] if c in CHANNEL_OPTIONS],
            key=f"dlg_ch_{pid}",
        )
        new_action = st.selectbox(
            "今後の動き（見送りは進捗と自動連動）",
            ACTION_OPTIONS,
            index=ACTION_OPTIONS.index(item["action_tag"]) if item["action_tag"] in ACTION_OPTIONS else 0,
            key=f"dlg_act_{pid}",
        )
        new_memo = st.text_area("社内メモ（社外秘）", value=item["memo"], height=64, key=f"dlg_memo_{pid}")

        with st.expander("✏️ カタログ用キャッチコピー上書き（manual_overrides）", expanded=False):
            ov_catch = st.text_input("汎用キャッチコピー", value=item["catch_default"], key=f"dlg_ov_c_{pid}")
            ov_lock = st.checkbox("🔒 バッチ再実行で上書き禁止（lock_all）", value=bool(item.get("lock_all")), key=f"dlg_ov_lk_{pid}")

        b_save, b_like = st.columns([1.6, 1.0])
        if b_save.button("💾 商品名・進捗を保存", type="primary", use_container_width=True, key=f"dlg_save_{pid}"):
            clean_title = new_title.strip() or item["title"]
            _save_proposal_edit(
                paths,
                item,
                field_updates={
                    "prod_name": clean_title,
                    "custom_title": clean_title,
                    "staff": new_staff.strip() or item["staff"],
                    "status": new_prog,
                    "push_point": new_point.strip(),
                    "dept": new_dept,
                    "channels": new_channels or ["生協"],
                    "action_tag": new_action,
                    "memo": new_memo.strip(),
                },
            )
            if item.get("catalog_id"):
                _save_catalog_overrides_locked(
                    paths,
                    item["catalog_id"],
                    overrides_patch={"title": clean_title, "catch_default": ov_catch.strip()},
                    lock_all=ov_lock,
                )
            st.toast(f"『{clean_title}』を安全マージ保存しました！")
            st.rerun()

        liked_now = active_rep in (item.get("likes") or [])
        if b_like.button("👍 いいね済" if liked_now else "👍 いいね", use_container_width=True, key=f"dlg_like_{pid}"):
            _save_proposal_edit(paths, item, toggle_like_user=active_rep)
            st.rerun()

        # 不要・重複データの安全削除（2段階確認・原本Excelは削除しません）
        cfm_k = f"_dlg_del_cfm_{pid}"
        if not st.session_state.get(cfm_k):
            if st.button("🗑️ 不要・重複として一覧から削除", use_container_width=True, key=f"dlg_del_req_{pid}"):
                st.session_state[cfm_k] = True
                st.rerun()
        else:
            st.warning("一覧から削除しますか？（原本Excelは消えません・あとから復元も可能）")
            dc1, dc2 = st.columns(2)
            if dc1.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key=f"dlg_del_yes_{pid}"):
                _delete_proposals_safe(paths, [pid], {pid: item})
                st.session_state.pop(cfm_k, None)
                st.toast(f"『{item['title']}』を一覧から削除しました")
                st.rerun()
            if dc2.button("キャンセル", use_container_width=True, key=f"dlg_del_no_{pid}"):
                st.session_state.pop(cfm_k, None)
                st.rerun()

        # 社内コメント投稿（Read-Merge-Write）
        st.divider()
        st.markdown("**💬 社内コメント（社外出力には含まれません）**")
        for c in (item.get("comments") or [])[-5:]:
            if isinstance(c, dict):
                st.caption(f"・**{c.get('user','')}**（{c.get('at','')}）：{c.get('text','')}")
        cc1, cc2 = st.columns([2.6, 0.9], vertical_alignment="bottom")
        new_cmt = cc1.text_input("コメント入力", placeholder="確認メモや改良要望を1行入力...", label_visibility="collapsed", key=f"dlg_cmt_in_{pid}")
        if cc2.button("投稿", use_container_width=True, key=f"dlg_cmt_btn_{pid}"):
            if new_cmt.strip():
                _save_proposal_edit(paths, item, append_comment={"user": active_rep, "text": new_cmt.strip()})
                st.toast("社内コメントを追記しました！")
                st.rerun()


# =========================================================================
# 4. 🏠 ギャラリー＆左トレイ（左30%トレイ × 右70%ギャラリー・18件ページング）
# =========================================================================
def render_gallery_and_tray(
    items: list[dict[str, Any]],
    rep_raw: dict[str, Any],
    sent_history: list[dict[str, Any]],
    list_thumbs_dir: Path,
    paths: dict[str, Path],
    active_company: dict[str, Any],
    oem_sets_for_bridge: list[dict[str, Any]],
) -> None:
    cust_name = active_company["name"]
    sent_map = _get_last_sent_map(sent_history, cust_name)

    st.session_state.setdefault("pcs_active_rep", SALES_REPS_DEFAULT[0])
    st.session_state.setdefault("pcs_prop_comments", {})
    st.session_state.setdefault("pcs_page", 1)
    st.session_state.setdefault("pcs_buyer_name", "ご担当者様")
    st.session_state.setdefault("pcs_to_email", "")
    st.session_state.setdefault("pcs_reply_email", "sales@example.co.jp")
    st.session_state.setdefault("pcs_cat_title", "商品企画ご提案カタログ")
    st.session_state.setdefault("pcs_price_mode", "retail_only")

    # 左トレイをさらにスリムに抑え（約18.5% : 81.5%）、右の企画ギャラリーを広く表示
    left_tray, right_gallery = st.columns([1.85, 8.15], gap="medium")

    # ================================================================
    # 左ペイン（スリム23%）：商品提案・企画カタログ送付トレイ
    # ================================================================
    with left_tray:
        rep_names = list(rep_raw.keys())
        active_rep = st.session_state["pcs_active_rep"]
        if active_rep not in rep_names:
            active_rep = rep_names[0]
            st.session_state["pcs_active_rep"] = active_rep

        sel_rep = st.selectbox(
            "👤 担当マイカタログ",
            rep_names,
            index=rep_names.index(active_rep),
            format_func=lambda r: f"👤 {r}（{len(_get_rep_items(rep_raw, r))}点）",
            key="tray_rep_switcher_prod",
        )
        if sel_rep != active_rep:
            st.session_state["pcs_active_rep"] = sel_rep
            st.rerun()

        tray_p_ids = _get_rep_items(rep_raw, sel_rep)
        item_map = {it["prop_id"]: it for it in items}

        st.markdown(
            f"""
            <div class="tray-header" style="padding:10px 12px;">
              <div style="font-size:0.72rem; color:#a7f3d0; font-weight:700;">PROPOSAL TRAY ｜ {_html.escape(sel_rep)}</div>
              <div style="font-size:1.05rem; font-weight:900; margin-top:2px;">
                🛍️ 選択中の企画：{len(tray_p_ids)}点
              </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if st.button(
            "📖 提案カタログを開く（全画面）",
            key="top_open_flipbook_prod",
            use_container_width=True,
            type="primary",
            disabled=not tray_p_ids,
        ):
            st.session_state["studio_nav_mode"] = "slide"
            st.rerun()

        if not tray_p_ids:
            st.markdown(
                """
                <div class="empty-guide" style="padding:10px 12px; font-size:0.80rem;">
                  <b>✨ かんたん2ステップ</b><br>
                  ① 右の一覧から企画を <b>＋トレイ</b><br>
                  ② 下のボタンでHTML保存＆メール送信！
                </div>
                """,
                unsafe_allow_html=True,
            )

        if tray_p_ids:
            st.caption(f"選んだ企画（{len(tray_p_ids)}点）")
            for idx, pid in enumerate(list(tray_p_ids)):
                it = item_map.get(pid)
                if not it:
                    continue
                with st.container(border=True):
                    tc1, tc2 = st.columns([3.8, 1.0])
                    tc1.markdown(f"<div style='font-size:0.82rem; font-weight:800; line-height:1.3;'>{idx + 1}. {_html.escape(it['title'][:15])}</div>", unsafe_allow_html=True)
                    if tc2.button("✕", key=f"rm_p_prod_{pid}", use_container_width=True):
                        nxt = [x for x in tray_p_ids if x != pid]
                        _save_rep_items(paths, sel_rep, nxt)
                        st.rerun()
                    cm = st.text_input(
                        "ひとこと",
                        value=st.session_state["pcs_prop_comments"].get(pid, ""),
                        placeholder="お客様へのひとこと（任意）",
                        key=f"cmt_prod_{pid}",
                        label_visibility="collapsed",
                    )
                    st.session_state["pcs_prop_comments"][pid] = cm

        with st.expander("⚙️ 送付設定（宛先・タイトル・価格）", expanded=False):
            to_email = st.text_input("宛先メール（お客様）", value=st.session_state["pcs_to_email"], placeholder="buyer@example.co.jp", key="tray_to_mail_in")
            buyer_name = st.text_input("ご担当者様名", value=st.session_state["pcs_buyer_name"], key="tray_buyer_in")
            sales_rep_lbl = st.text_input("自社営業担当", value=f"旭電機化成 営業部 {sel_rep}", key="tray_srep_in")
            reply_email = st.text_input("返信先メール（自社）", value=st.session_state["pcs_reply_email"], key="tray_mail_in")
            cat_title = st.text_input("カタログタイトル", value=st.session_state["pcs_cat_title"], key="tray_title_in")
            price_mode = st.selectbox(
                "価格表示ルール",
                list(PRICE_MODES.keys()),
                index=list(PRICE_MODES.keys()).index(st.session_state["pcs_price_mode"]),
                format_func=lambda k: PRICE_MODES[k],
                key="tray_pmode_in",
            )
            st.session_state["pcs_to_email"] = to_email
            st.session_state["pcs_buyer_name"] = buyer_name
            st.session_state["pcs_reply_email"] = reply_email
            st.session_state["pcs_cat_title"] = cat_title
            st.session_state["pcs_price_mode"] = price_mode

        to_email = st.session_state["pcs_to_email"]
        buyer_name = st.session_state["pcs_buyer_name"]
        sales_rep_lbl = st.session_state.get("tray_srep_in") or f"旭電機化成 営業部 {sel_rep}"
        reply_email = st.session_state["pcs_reply_email"]
        cat_title = st.session_state["pcs_cat_title"]
        price_mode = st.session_state["pcs_price_mode"]

        clean_payload = build_clean_hybrid_catalog_payload(
            items=items,
            selected_prop_ids=tray_p_ids,
            prop_comments=st.session_state["pcs_prop_comments"],
            oem_sets=[],
            selected_oem_ids=[],
            price_mode=price_mode,
        )
        if clean_payload["proposals"]:
            m_subj, m_body = build_sales_email_draft(
                cust_name, buyer_name, sales_rep_lbl, cat_title, "", clean_payload
            )
            mailto_res = build_safe_mailto_payload(
                to=to_email.strip(),
                subject=m_subj,
                items=clean_payload["proposals"],
                full_body=m_body,
                customer_name=cust_name,
                buyer_name=buyer_name,
                sales_rep=sales_rep_lbl,
                catalog_title=cat_title,
                max_url_len=1800,
            )

            # ① HTMLカタログ出力
            if st.button("📄 ① 企画カタログHTMLを作成", type="primary", use_container_width=True, key="prep_html_prod"):
                hd_dir = _resolve_hd_thumbs_dir(paths)
                html_doc, html_len = build_hybrid_catalog_html(
                    customer_name=cust_name,
                    buyer_name=buyer_name,
                    sales_rep=sales_rep_lbl,
                    catalog_title=cat_title,
                    greeting="",
                    clean_payload=clean_payload,
                    thumbs_dir=hd_dir,
                    reply_email=reply_email,
                )
                st.session_state["_pcs_ready_html"] = (html_doc, html_len)
                _append_sent_history_locked(
                    paths,
                    {
                        "date": datetime.now().strftime("%Y-%m-%d"),
                        "staff": sel_rep,
                        "customer": cust_name,
                        "proposal_ids": list(tray_p_ids),
                    },
                )
                st.toast("社外秘ゼロの企画カタログHTMLを作成し、送付履歴を記録しました！")

            if st.session_state.get("_pcs_ready_html"):
                h_doc, h_len = st.session_state["_pcs_ready_html"]
                st.caption(f"📎 圧縮済：**約 {h_len / 1024:.0f} KB**（社外秘ゼロ）")
                st.download_button(
                    "⬇️ HTMLカタログを保存",
                    data=h_doc.encode("utf-8"),
                    file_name=f"企画カタログ_{cust_name[:12]}_{datetime.now().strftime('%Y%m%d')}.html",
                    mime="text/html",
                    use_container_width=True,
                    type="primary",
                    key="dl_html_prod",
                )

            # ② ワンクリックでメール作成画面を起動（エンコード後1,800文字厳密ガード済）
            st.link_button(
                "✉️ ② メールを送る（作成画面を開く）",
                url=mailto_res["mailto_url"],
                use_container_width=True,
                help="既定のメールソフト（Outlook/Gmail等）を宛先・件名・本文入りで開きます。保存したHTMLを添付して送信できます。",
            )
            if mailto_res["was_truncated"]:
                st.caption("ℹ️ 企画数が多いためメール起動本文を短縮しました（全文は下のコピー枠から貼り付けできます）")

            # ③ メール本文（全文）コピー ＆ まとめPNG（常設・短縮時は自動展開）
            with st.expander("📋 メール本文（全文）をコピー ／ 🖼️ まとめPNG", expanded=bool(mailto_res["was_truncated"])):
                st.caption("件名（1クリックコピー）")
                st.code(mailto_res["subject"], language=None)
                st.caption("本文・全文（1クリックコピー）")
                st.code(mailto_res["full_body"], language=None)
                if st.button("🖼️ まとめPNGを作成", use_container_width=True, key="prep_png_prod"):
                    st.session_state["_pcs_digest_png"] = build_digest_summary_png(
                        cust_name, cat_title, clean_payload, thumbs_dir=list_thumbs_dir
                    )
                if st.session_state.get("_pcs_digest_png"):
                    st.image(st.session_state["_pcs_digest_png"], use_container_width=True)
                    st.download_button(
                        "⬇️ まとめPNGを保存",
                        data=st.session_state["_pcs_digest_png"],
                        file_name=f"ダイジェスト_{cust_name[:12]}.png",
                        mime="image/png",
                        use_container_width=True,
                        key="dl_png_prod",
                    )

    # ================================================================
    # 右ペイン（70%）：3列ビジュアルギャラリー（18件ページング）
    # ================================================================
    with right_gallery:
        _trigger_scroll_to_top_if_needed()
        stale30_cnt = sum(1 for p in items if p["stale_days"] >= 30 and p["action_tag"] != "🗃️ 見送り")
        mkt_cnt = sum(1 for p in items if int(p.get("market_monthly_qty") or 0) > 0)
        ym_counts_g: dict[str, int] = {}
        for p in items:
            ym_v = str(p.get("target_ym") or "年月不明")
            ym_counts_g[ym_v] = ym_counts_g.get(ym_v, 0) + 1
        ym_opts_g = ["すべての年月"] + sorted(ym_counts_g.keys(), reverse=True)

        f1, f2, f3, f4, f5, f6 = st.columns([1.9, 1.15, 0.85, 0.95, 0.9, 0.85])
        kw = f1.text_input("検索", placeholder="🔍 スペースAND検索（商品名・仕様・担当）", label_visibility="collapsed", key="gal_kw_prod")
        f_ym = f2.selectbox(
            "提案年月",
            ym_opts_g,
            format_func=lambda v: f"📅 全期間({len(items)})" if v == "すべての年月" else f"📅 {v} ({ym_counts_g.get(v, 0)})",
            label_visibility="collapsed",
            key="gal_ym_prod",
        )
        f_dept = f3.selectbox("部署", ["全部署"] + DEPT_OPTIONS, label_visibility="collapsed", key="gal_dept_prod")
        f_ch = f4.selectbox("販路", ["全販路"] + CHANNEL_OPTIONS, label_visibility="collapsed", key="gal_ch_prod")
        only_hot = f5.toggle("🔥 優先のみ", value=False, key="gal_hot_prod")
        show_archived = f6.toggle("🗃️ 見送り", value=False, key="gal_arch_prod")

        qf1, qf2, qf3, qf4, qf5, qf6 = st.columns([1.05, 1.05, 1.0, 1.05, 1.15, 1.1], vertical_alignment="center")
        only_stale30 = qf1.toggle(f"🔥 滞留30日超 ({stale30_cnt})", value=False, key="gal_stale_prod")
        only_mine = qf2.toggle(f"👤 自分の担当 ({sel_rep})", value=False, key="gal_mine_prod")
        only_with_img = qf3.toggle("🖼️ 画像あり", value=False, key="gal_img_only_prod")
        only_with_mkt = qf4.toggle(f"🛒 売れ数あり ({mkt_cnt})", value=False, key="gal_mkt_only_prod")
        sort_by = qf5.selectbox(
            "並び順",
            ["📅 新着・更新順", "🛒 Amazon売れ数順", "⏰ 滞留日数が多い順", "🏅 ポイント順", "🔤 タイトル順"],
            label_visibility="collapsed",
            key="gal_sort_prod",
        )

        filtered: list[dict[str, Any]] = []
        for p in items:
            if not show_archived and (p["action_tag"] == "🗃️ 見送り" or p["status"] == "見送り"):
                continue
            if f_ym != "すべての年月" and str(p.get("target_ym") or "年月不明") != f_ym:
                continue
            if only_hot and p["action_tag"] != "🔥 優先提案":
                continue
            if only_stale30 and p["stale_days"] < 30:
                continue
            if only_mine and sel_rep not in str(p.get("staff") or ""):
                continue
            if only_with_img and not p.get("primary_img"):
                continue
            if only_with_mkt and int(p.get("market_monthly_qty") or 0) <= 0:
                continue
            if f_dept != "全部署" and p["dept"] != f_dept:
                continue
            if f_ch != "全販路" and f_ch not in p["channels"]:
                continue
            if kw.strip():
                blob = (
                    f"{p['prop_id']} {p['title']} {p['category']} {p['staff']} {p['status']} "
                    f"{p['dept']} {' '.join(p['channels'])} {p['push_point']} {p['catch_default']} {p['clean_text'][:400]}"
                ).lower()
                if any(tok.lower() not in blob for tok in kw.strip().split()):
                    continue
            filtered.append(p)

        # 🧹 重複・不要データの一括削除＆復元パネル（原本Excelは消さず _deleted フラグで安全管理）
        dup_groups = detect_duplicate_proposals(items)
        dup_cand_ids = [d["prop_id"] for g in dup_groups for d in g["duplicates"]]
        raw_saved_all = _load_json_file(paths["saved_proposals"], [])
        raw_saved_list = list(raw_saved_all.values()) if isinstance(raw_saved_all, dict) else (raw_saved_all if isinstance(raw_saved_all, list) else [])
        deleted_recs = [r for r in raw_saved_list if isinstance(r, dict) and r.get("_deleted") and r.get("prop_id")]

        with st.expander(
            f"🧹 重複・不要データを削除して整理（重複候補 {len(dup_cand_ids)}件 ／ 削除済 {len(deleted_recs)}件）",
            expanded=False,
        ):
            t_dup, t_any, t_res = st.tabs([
                f"♻️ 重複の自動整理 ({len(dup_cand_ids)}件)",
                "🗑️ 不要データを選んで一括削除",
                f"↩️ 削除済を復元 ({len(deleted_recs)}件)",
            ])
            with t_dup:
                if not dup_groups:
                    st.success("同じ商品名の重複データは見つかりませんでした！")
                else:
                    st.caption("同一タイトルの企画を自動検出しました（画像あり・高ポイント側を残し、2重側を削除候補にしています）。")
                    dup_opts = {}
                    for g in dup_groups[:120]:
                        keep_t = g["keep"]["title"][:24]
                        for d_it in g["duplicates"]:
                            dpid = d_it["prop_id"]
                            lbl = f"【重複】{keep_t} ｜ ID:{dpid}（{d_it['target_ym']} / {d_it['staff']} / {d_it['status']}）"
                            dup_opts[lbl] = dpid
                    sel_dup_lbls = st.multiselect(
                        "削除する重複企画（初期値：自動検出された2重側すべて）",
                        options=list(dup_opts.keys()),
                        default=list(dup_opts.keys())[:30],
                        key="gal_dup_del_ms",
                    )
                    sel_dup_ids = [dup_opts[l] for l in sel_dup_lbls if l in dup_opts]
                    if sel_dup_ids:
                        if not st.session_state.get("_gal_dup_cfm"):
                            if st.button(f"🗑️ 選択した重複 {len(sel_dup_ids)}件を削除", key="gal_dup_del_req"):
                                st.session_state["_gal_dup_cfm"] = True
                                st.rerun()
                        else:
                            st.warning(f"⚠️ 選択した **{len(sel_dup_ids)}件** の重複データを一覧から削除しますか？（原本Excelは消えません）")
                            dc1, dc2 = st.columns(2)
                            if dc1.button("⚠️ 重複削除を確定", type="primary", use_container_width=True, key="gal_dup_del_yes"):
                                _delete_proposals_safe(paths, sel_dup_ids, item_map, rep_raw=rep_raw)
                                st.session_state.pop("_gal_dup_cfm", None)
                                st.toast(f"重複データ {len(sel_dup_ids)}件 を削除しました")
                                st.rerun()
                            if dc2.button("キャンセル", use_container_width=True, key="gal_dup_del_no"):
                                st.session_state.pop("_gal_dup_cfm", None)
                                st.rerun()

            with t_any:
                any_opts = {}
                for p_it in filtered[:150]:
                    lbl = f"【{p_it['prop_id']}】{p_it['title'][:28]}（{p_it['target_ym']} / {p_it['staff']} / {p_it['status']}）"
                    any_opts[lbl] = p_it["prop_id"]
                sel_any_lbls = st.multiselect(
                    "現在絞り込み中の企画から不要なものを選択（最大150件表示）",
                    options=list(any_opts.keys()),
                    key="gal_any_del_ms",
                )
                sel_any_ids = [any_opts[l] for l in sel_any_lbls if l in any_opts]
                if sel_any_ids:
                    if not st.session_state.get("_gal_any_cfm"):
                        if st.button(f"🗑️ 選択した {len(sel_any_ids)}件を一括削除", key="gal_any_del_req"):
                            st.session_state["_gal_any_cfm"] = True
                            st.rerun()
                    else:
                        st.warning(f"⚠️ 選択した **{len(sel_any_ids)}件** を一覧から削除しますか？（原本Excelは消えません）")
                        ac1, ac2 = st.columns(2)
                        if ac1.button("⚠️ 一括削除を確定", type="primary", use_container_width=True, key="gal_any_del_yes"):
                            _delete_proposals_safe(paths, sel_any_ids, item_map, rep_raw=rep_raw)
                            st.session_state.pop("_gal_any_cfm", None)
                            st.toast(f"不要データ {len(sel_any_ids)}件 を削除しました")
                            st.rerun()
                        if ac2.button("キャンセル", use_container_width=True, key="gal_any_del_no"):
                            st.session_state.pop("_gal_any_cfm", None)
                            st.rerun()

            with t_res:
                if not deleted_recs:
                    st.caption("削除済みの企画はありません。")
                else:
                    res_opts = {
                        f"【{r.get('prop_id','')}】{str(r.get('prod_name') or r.get('drive_rel_path') or '')[:30]}（削除:{r.get('deleted_at','')}）": str(r.get("prop_id"))
                        for r in deleted_recs[:150]
                    }
                    sel_res_lbls = st.multiselect("復元する企画を選択", options=list(res_opts.keys()), key="gal_res_ms")
                    sel_res_ids = [res_opts[l] for l in sel_res_lbls if l in res_opts]
                    if sel_res_ids and st.button(f"↩️ 選択した {len(sel_res_ids)}件を復元", type="primary", key="gal_res_go"):
                        _restore_proposals_safe(paths, sel_res_ids)
                        st.toast(f"{len(sel_res_ids)}件 を一覧へ復元しました")
                        st.rerun()

        if sort_by == "🛒 Amazon売れ数順":
            filtered.sort(key=lambda x: (-int(x.get("market_annual_qty") or 0), -int(x.get("market_monthly_qty") or 0), x["prop_id"]))
        elif sort_by == "⏰ 滞留日数が多い順":
            filtered.sort(key=lambda x: (-x["stale_days"], x["prop_id"]))
        elif sort_by == "🏅 ポイント順":
            filtered.sort(key=lambda x: (-x["points"], -x["pickup_count"]))
        elif sort_by == "🔤 タイトル順":
            filtered.sort(key=lambda x: x["title"])
        else:
            filtered.sort(key=lambda x: x["updated_at"], reverse=True)

        with qf6:
            if st.button("⚡ 上位4件を一括追加", use_container_width=True, key="gal_add4_prod"):
                nxt = list(tray_p_ids)
                added = 0
                for p in filtered[:4]:
                    if p["prop_id"] not in nxt:
                        nxt.append(p["prop_id"])
                        added += 1
                _save_rep_items(paths, sel_rep, nxt)
                st.toast(f"上位から {added}件 を {sel_rep} のトレイへ追加しました！")
                st.rerun()

        per_page = 18
        filter_sig = (
            kw.strip().lower(),
            f_ym,
            f_dept,
            f_ch,
            bool(only_hot),
            bool(show_archived),
            bool(only_stale30),
            bool(only_mine),
            bool(only_with_img),
            bool(only_with_mkt),
            sort_by,
        )
        cur_pg, total_pages = resolve_gallery_page(
            current_page=int(st.session_state.get("pcs_page", 1)),
            total_items=len(filtered),
            per_page=per_page,
            filter_signature=filter_sig,
            prev_signature=st.session_state.get("_pcs_gal_filter_sig"),
        )
        st.session_state["_pcs_gal_filter_sig"] = filter_sig
        st.session_state["pcs_page"] = cur_pg

        pg1, pg2, pg3 = st.columns([2.6, 0.8, 0.8], vertical_alignment="center")
        pg1.caption(f"展示中：**{len(filtered)}企画**（{cur_pg} / {total_pages} ページ ｜ 提案先：**{cust_name}**）")
        if pg2.button("◀ 前へ", disabled=(cur_pg <= 1), use_container_width=True, key="gal_prev_pg"):
            st.session_state["pcs_page"] = cur_pg - 1
            st.rerun()
        if pg3.button("次へ ▶", disabled=(cur_pg >= total_pages), use_container_width=True, key="gal_next_pg"):
            st.session_state["pcs_page"] = cur_pg + 1
            st.rerun()

        if not filtered:
            st.info("条件に合う企画がありません。検索条件を緩めてみてください。")
            return

        page_slice = filtered[(cur_pg - 1) * per_page : cur_pg * per_page]
        for row_start in range(0, len(page_slice), 3):
            row_items = page_slice[row_start : row_start + 3]
            gcols = st.columns(3, gap="medium")
            for c_idx, item in enumerate(row_items):
                pid = item["prop_id"]
                in_tray = pid in tray_p_ids
                sent_dt = sent_map.get(pid)
                extra_n = len(item.get("extra_sheets") or [])
                point_src = item["push_point"] or item["catch_default"]
                point_short = point_src[:25] + ("…" if len(point_src) > 25 else "")

                chips = [f"<span class='mini-badge badge-prog'>{_html.escape(item['status'])} {item['points']}pt</span>"]
                m_mo = int(item.get("market_monthly_qty") or 0)
                m_yr = int(item.get("market_annual_qty") or 0)
                if m_mo > 0:
                    chips.append(f"<span class='mini-badge badge-mkt'>🛒 月{m_mo:,}個／年{m_yr:,}個</span>")
                if extra_n > 0:
                    chips.append(f"<span class='mini-badge badge-sheet'>📑 他{extra_n}シートあり</span>")
                if item["stale_days"] >= 30 and item["action_tag"] != "🗃️ 見送り":
                    chips.append(f"<span class='mini-badge badge-stale'>⏰ {item['stale_days']}日</span>")
                if sent_dt:
                    chips.append(f"<span class='mini-badge badge-sent'>✓ {_html.escape(sent_dt)} 提案済</span>")

                with gcols[c_idx]:
                    with st.container(border=True):
                        st.image(_get_item_img_bytes(item, list_thumbs_dir, prefer_hd=False), use_container_width=True)
                        st.markdown(
                            f"""
                            <div class="card-title-1line" title="{_html.escape(item['title'])}">{_html.escape(item['title'])}</div>
                            <div style="margin-bottom:2px;">
                              {"".join(chips)}
                              <span class="by-owner">by {_html.escape(item['staff'])}</span>
                            </div>
                            <div class="card-point-1line" title="{_html.escape(point_src)}">💡 {_html.escape(point_short)}</div>
                            """,
                            unsafe_allow_html=True,
                        )
                        b1, b2 = st.columns([1, 1.35])
                        if b1.button("🔍 詳細", key=f"open_prod_{pid}_{row_start}_{c_idx}", use_container_width=True):
                            open_proposal_detail_dialog(item, paths, cust_name, sel_rep)
                        if b2.button(
                            "✓ 追加済" if in_tray else "＋ トレイ",
                            key=f"tray_prod_{pid}_{row_start}_{c_idx}",
                            use_container_width=True,
                            type="primary" if in_tray else "secondary",
                        ):
                            nxt = [x for x in tray_p_ids if x != pid] if in_tray else (list(tray_p_ids) + [pid])
                            _save_rep_items(paths, sel_rep, nxt)
                            st.rerun()

        # 下部ページネーション（一覧をスクロールした最下部でも押下後にTOPへ自動スクロール）
        st.divider()
        bp1, bp2, bp3 = st.columns([2.6, 0.9, 0.9], vertical_alignment="center")
        bp1.caption(f"ページ **{cur_pg} / {total_pages}**（全 {len(filtered)}企画）")
        if bp2.button("◀ 前へ", disabled=(cur_pg <= 1), use_container_width=True, key="gal_prev_pg_bottom"):
            st.session_state["pcs_page"] = cur_pg - 1
            st.session_state["_pcs_scroll_top"] = True
            st.rerun()
        if bp3.button("次へ ▶", disabled=(cur_pg >= total_pages), use_container_width=True, key="gal_next_pg_bottom"):
            st.session_state["pcs_page"] = cur_pg + 1
            st.session_state["_pcs_scroll_top"] = True
            st.rerun()


# =========================================================================
# 5. 📋 スピード仕分けモード（1タップ進捗＆動き更新＋営業マイカタログ編成）
# =========================================================================
def render_speed_triage_mode(
    items: list[dict[str, Any]],
    rep_raw: dict[str, Any],
    list_thumbs_dir: Path,
    paths: dict[str, Path],
) -> None:
    st.markdown("### 📋 スピード仕分け（企画提案リスト・1タップ進捗更新 ＆ マイカタログ編成）")
    if not items:
        st.info("対象企画がありません。")
        return

    rep_names = list(rep_raw.keys())
    active_rep = st.session_state.get("pcs_active_rep", rep_names[0])
    if active_rep not in rep_names:
        active_rep = rep_names[0]
        st.session_state["pcs_active_rep"] = active_rep

    with st.container(border=True):
        rc = st.columns([1.8] + [1.0] * len(rep_names) + [1.5])
        rc[0].markdown("<div style='padding-top:7px; font-weight:800; font-size:0.86rem; color:#065f46;'>📂 編集中カタログ：</div>", unsafe_allow_html=True)
        for i, rname in enumerate(rep_names):
            rcnt = len(_get_rep_items(rep_raw, rname))
            if rc[i + 1].button(
                f"{rname} ({rcnt})",
                key=f"sp_rep_{rname}",
                use_container_width=True,
                type="primary" if active_rep == rname else "secondary",
            ):
                st.session_state["pcs_active_rep"] = rname
                st.rerun()
        if rc[-1].button(f"📖 {active_rep}のカタログ", key="sp_open_fb", use_container_width=True, type="primary"):
            st.session_state["studio_nav_mode"] = "slide"
            st.rerun()

    active_tray = _get_rep_items(rep_raw, active_rep)
    cur_dept = st.session_state.setdefault("pcs_list_dept", "すべて")
    cur_staff = st.session_state.setdefault("pcs_list_staff", "全員")
    cur_ym = st.session_state.setdefault("pcs_list_ym", "すべての年月")

    f_row1 = st.columns([0.9, 1.0, 1.0, 1.0, 0.3, 2.2])
    for i, d_lbl in enumerate(["すべて"] + DEPT_OPTIONS):
        cnt = len(items) if d_lbl == "すべて" else sum(1 for p in items if p["dept"] == d_lbl)
        if f_row1[i].button(f"{d_lbl} ({cnt})", key=f"sp_dept_{d_lbl}", use_container_width=True, type="primary" if cur_dept == d_lbl else "secondary"):
            st.session_state["pcs_list_dept"] = d_lbl
            st.session_state["pcs_speed_idx"] = 0
            st.rerun()

    yms = ["すべての年月"] + sorted({str(p["target_ym"]) for p in items}, reverse=True)
    if cur_ym not in yms:
        cur_ym = "すべての年月"
    sel_ym = f_row1[5].selectbox("提案年月", yms, index=yms.index(cur_ym), label_visibility="collapsed", key="sp_ym_sel")
    if sel_ym != cur_ym:
        st.session_state["pcs_list_ym"] = sel_ym
        st.session_state["pcs_speed_idx"] = 0
        st.rerun()

    staff_opts = ["全員"] + sorted({str(p["staff"] or "未設定") for p in items})
    if cur_staff not in staff_opts:
        cur_staff = "全員"
    s_cols = st.columns(min(8, len(staff_opts)))
    for i, sn in enumerate(staff_opts[:8]):
        scnt = len(items) if sn == "全員" else sum(1 for p in items if p["staff"] == sn)
        if s_cols[i].button(f"{sn} ({scnt})", key=f"sp_stf_{sn}", use_container_width=True, type="primary" if cur_staff == sn else "secondary"):
            st.session_state["pcs_list_staff"] = sn
            st.session_state["pcs_speed_idx"] = 0
            st.rerun()

    props = [
        p for p in items
        if (cur_dept == "すべて" or p["dept"] == cur_dept)
        and (cur_staff == "全員" or p["staff"] == cur_staff)
        and (cur_ym == "すべての年月" or str(p["target_ym"]) == cur_ym)
    ]
    if not props:
        st.info("選択条件に一致する企画がありません。")
        return

    idx = int(st.session_state.get("pcs_speed_idx", 0)) % len(props)
    item = props[idx]
    pid = item["prop_id"]

    st.progress(
        (idx + 1) / len(props),
        text=f"表示中：{idx + 1} / {len(props)} 件目（`{pid}` ｜ {item['target_ym']} ｜ 部署：{item['dept']} ｜ 提案者：{item['staff']} ｜ {item['status']} {item['points']}pt）",
    )

    c_img, c_ctrl = st.columns([1.3, 1.05], gap="large")
    with c_img:
        st.image(_get_item_img_bytes(item, list_thumbs_dir, prefer_hd=False), use_container_width=True)
        st.caption(f"📂 元ファイル：`{item['drive_rel_path']}` ／ シート：`{item['sheet_name'] or '代表'}`")
        _render_original_file_download_ui(paths, item, key_prefix="spd")
        _render_sellersprite_market_panel(item)
        if item.get("clean_text"):
            st.text_area("マスク済仕様プレビュー", value=item["clean_text"][:1400], height=160, key=f"sp_cln_{pid}")
    with c_ctrl:
        st.markdown(f"#### {item['title']}")
        in_rep = pid in active_tray
        if st.button(
            f"✓ {active_rep} の提案カタログに追加済（解除）" if in_rep else f"⭐ 『{active_rep}』の提案カタログへ追加",
            key=f"sp_add_rep_{active_rep}_{pid}",
            use_container_width=True,
            type="primary" if not in_rep else "secondary",
        ):
            nxt = [x for x in active_tray if x != pid] if in_rep else (list(active_tray) + [pid])
            _save_rep_items(paths, active_rep, nxt)
            st.rerun()

        st.divider()
        sel_title = st.text_input("商品名（企画名）", value=item["title"], key=f"sp_title_{pid}")
        sel_prog = st.selectbox("進捗ステータス（9段階）", PROGRESS_OPTIONS, index=PROGRESS_OPTIONS.index(item["status"]) if item["status"] in PROGRESS_OPTIONS else 0, key=f"sp_prg_{pid}")
        sel_dept = st.radio("部署", DEPT_OPTIONS, index=DEPT_OPTIONS.index(item["dept"]) if item["dept"] in DEPT_OPTIONS else 0, horizontal=True, key=f"sp_d_{pid}")
        sel_ch = st.multiselect("販路", CHANNEL_OPTIONS, default=[c for c in item["channels"] if c in CHANNEL_OPTIONS], key=f"sp_ch_{pid}")
        sel_act = st.selectbox("今後の動き（見送りは進捗と自動連動）", ACTION_OPTIONS, index=ACTION_OPTIONS.index(item["action_tag"]) if item["action_tag"] in ACTION_OPTIONS else 0, key=f"sp_act_{pid}")
        sel_pt = st.text_input("社内推しポイント", value=item["push_point"], key=f"sp_pt_{pid}")
        sel_memo = st.text_area("社内メモ", value=item["memo"], height=64, key=f"sp_memo_{pid}")

        n1, n2, n3 = st.columns([1.0, 1.8, 1.0])
        if n1.button("◀ 前へ", use_container_width=True, key=f"sp_prev_{pid}"):
            st.session_state["pcs_speed_idx"] = (idx - 1) % len(props)
            st.rerun()
        if n2.button("💾 保存して次へ ▶", type="primary", use_container_width=True, key=f"sp_save_next_{pid}"):
            clean_sp_title = sel_title.strip() or item["title"]
            _save_proposal_edit(
                paths,
                item,
                field_updates={
                    "prod_name": clean_sp_title,
                    "custom_title": clean_sp_title,
                    "status": sel_prog,
                    "dept": sel_dept,
                    "channels": sel_ch or ["生協"],
                    "action_tag": sel_act,
                    "push_point": sel_pt.strip(),
                    "memo": sel_memo.strip(),
                },
            )
            if item.get("catalog_id"):
                _save_catalog_overrides_locked(
                    paths,
                    item["catalog_id"],
                    overrides_patch={"title": clean_sp_title},
                )
            st.session_state["pcs_speed_idx"] = (idx + 1) % len(props)
            st.toast(f"『{clean_sp_title}』を保存しました！")
            st.rerun()
        if n3.button("スキップ ▶", use_container_width=True, key=f"sp_skip_{pid}"):
            st.session_state["pcs_speed_idx"] = (idx + 1) % len(props)
            st.rerun()

        # スピード仕分けからの1タップ不要・重複削除（2段階確認付）
        sp_del_k = f"_sp_del_cfm_{pid}"
        if not st.session_state.get(sp_del_k):
            if st.button("🗑️ この企画を削除（不要・重複）", use_container_width=True, key=f"sp_del_req_{pid}"):
                st.session_state[sp_del_k] = True
                st.rerun()
        else:
            st.warning("この企画を一覧から削除しますか？（原本Excelは消えません）")
            sd1, sd2 = st.columns(2)
            if sd1.button("⚠️ 削除確定して次へ", type="primary", use_container_width=True, key=f"sp_del_yes_{pid}"):
                _delete_proposals_safe(paths, [pid], {pid: item}, rep_raw=rep_raw)
                st.session_state.pop(sp_del_k, None)
                st.toast(f"『{item['title']}』を削除しました")
                st.rerun()
            if sd2.button("キャンセル", use_container_width=True, key=f"sp_del_no_{pid}"):
                st.session_state.pop(sp_del_k, None)
                st.rerun()


# =========================================================================
# 6. 📖 全画面フリップブック商談モード（?mode=slide&staff=〇〇 直通対応）
# =========================================================================
def render_fullscreen_flipbook_mode(
    items: list[dict[str, Any]],
    rep_raw: dict[str, Any],
    paths: dict[str, Path],
    active_company: dict[str, Any],
    oem_sets_for_bridge: list[dict[str, Any]],
) -> None:
    cust_name = active_company["name"]
    rep_names = list(rep_raw.keys())
    active_rep = st.session_state.get("pcs_active_rep", rep_names[0])
    if active_rep not in rep_names:
        active_rep = rep_names[0]

    tray_p_ids = _get_rep_items(rep_raw, active_rep)
    if not tray_p_ids:
        tray_p_ids = [it["prop_id"] for it in items[:6]]

    clean_payload = build_clean_hybrid_catalog_payload(
        items=items,
        selected_prop_ids=tray_p_ids,
        prop_comments=st.session_state.get("pcs_prop_comments", {}),
        oem_sets=[],
        selected_oem_ids=[],
        price_mode=st.session_state.get("pcs_price_mode", "retail_only"),
    )

    c_back, c_title = st.columns([1.0, 5.0])
    with c_back:
        if st.button("← ギャラリーへ戻る", key="fb_back_prod", use_container_width=True):
            st.session_state["studio_nav_mode"] = "gallery"
            st.rerun()
    with c_title:
        st.markdown(
            f"<div style='font-size:0.95rem; font-weight:800; color:#065f46; padding-top:7px; text-align:right;'>"
            f"✦ {_html.escape(cust_name)} 様 ｜ {_html.escape(active_rep)} の企画提案カタログ（商談モード・社外秘物理遮断）</div>",
            unsafe_allow_html=True,
        )

    hd_dir = _resolve_hd_thumbs_dir(paths)
    flip_html = build_flipbook_catalog_html(
        customer_name=cust_name,
        buyer_name=st.session_state.get("pcs_buyer_name", "ご担当者様"),
        sales_rep=f"旭電機化成 営業部 {active_rep}",
        catalog_title=st.session_state.get("pcs_cat_title", "商品企画ご提案カタログ"),
        greeting="",
        clean_payload=clean_payload,
        thumbs_dir=hd_dir,
        reply_email=st.session_state.get("pcs_reply_email", "sales@example.co.jp"),
    )
    st.components.v1.html(flip_html, height=780, scrolling=False)


# =========================================================================
# 7. エントリポイント（oem_puzzle_app.py の上部1行ナビから呼び出し）
# =========================================================================
def render_proposal_studio_workspace(
    *,
    nav_mode: str,
    base_dir: str,
    base_share: str,
    active_company: dict[str, Any],
    oem_sets_for_bridge: list[dict[str, Any]],
    open_insights_trigger: bool = False,
    gdrive_sync_dir: str = "",
    upload_file_to_gdrive=None,
    get_gdrive_service_and_folder=None,
    fetch_latest_json_from_gdrive=None,
) -> None:
    _inject_studio_css()
    paths = resolve_studio_data_paths(base_dir=base_dir, base_share=base_share, gdrive_sync_dir=gdrive_sync_dir)
    # クラウド保存・遅延DL・最新Pullコールバックを paths 辞書に安全添付（既存シグネチャ互換維持）
    paths["_upload_cb"] = upload_file_to_gdrive  # type: ignore[assignment]
    paths["_gdrive_cb"] = get_gdrive_service_and_folder  # type: ignore[assignment]
    paths["_fetch_json_cb"] = fetch_latest_json_from_gdrive  # type: ignore[assignment]
    items, rep_raw, sent_history, list_thumbs_dir = _load_studio_state(paths)

    if open_insights_trigger:
        open_insights_dialog(items, sent_history)

    if nav_mode == "slide":
        render_fullscreen_flipbook_mode(items, rep_raw, paths, active_company, oem_sets_for_bridge)
    elif nav_mode == "speed":
        render_speed_triage_mode(items, rep_raw, list_thumbs_dir, paths)
    else:
        render_gallery_and_tray(items, rep_raw, sent_history, list_thumbs_dir, paths, active_company, oem_sets_for_bridge)
