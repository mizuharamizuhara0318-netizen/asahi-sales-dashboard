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

import base64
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
    DEFAULT_GALLERY_FILTER_VALUES,
    DEPT_OPTIONS,
    IDEA_SHUFFLE_ANGLES,
    PRICE_MODES,
    PROGRESS_OPTIONS,
    REP_AI_IDEA_GEMINI_MAX_CHARS,
    append_sent_history,
    build_clean_hybrid_catalog_payload,
    build_digest_summary_png,
    build_flipbook_catalog_html,
    build_hybrid_catalog_html,
    build_idea_lab_prompts,
    build_safe_mailto_payload,
    build_sales_email_draft,
    build_shuffle_topic_and_prompt,
    build_topic_and_prompt_from_selection,
    build_tray_mashup_prompt,
    compute_modal_nav_state,
    count_active_detail_filters,
    detect_duplicate_proposals,
    extract_zip_to_versioned_tempdir,
    find_similar_proposal_titles,
    format_customer_honorific,
    get_proposal_points,
    is_treasure_proposal,
    left_join_saved_and_catalog,
    mark_proposals_deleted,
    merge_and_save_ai_ideas,
    merge_and_save_catalog_overrides,
    merge_and_save_rep_ai_ideas,
    merge_and_save_rep_catalog,
    merge_and_save_saved_proposals,
    promote_my_idea_to_saved_proposals_idempotent,
    reset_gallery_filters_in_state,
    resolve_gallery_page,
    resolve_item_image_bytes,
    restore_deleted_proposals,
    run_locked_read_merge_write,
    strip_client_exclusive_tag,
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

SALES_REPS_DEPT1 = ["小泉", "水原", "西山", "松平"]
SALES_REPS_DEPT2 = ["鈴木", "穴山", "川村", "田中", "原"]
SALES_REPS_DEFAULT = SALES_REPS_DEPT1 + SALES_REPS_DEPT2
_LEGACY_DUMMY_REPS = {"佐藤", "高橋"}


def _rep_dept_tag(rep_name: str) -> str:
    if rep_name in SALES_REPS_DEPT1:
        return "1課"
    if rep_name in SALES_REPS_DEPT2:
        return "2課"
    return "他"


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
    ai_ideas_path = next(
        (d / "ai_generated_ideas.json" for d in (share_dir, sync_dir, bdir, local_studio_dir) if (d / "ai_generated_ideas.json").is_file()),
        (share_dir if share_dir.is_dir() else (sync_dir if sync_dir.is_dir() else local_studio_dir)) / "ai_generated_ideas.json",
    )
    rep_ai_ideas_path = next(
        (d / "rep_ai_ideas.json" for d in (share_dir, sync_dir, bdir, local_studio_dir) if (d / "rep_ai_ideas.json").is_file()),
        (share_dir if share_dir.is_dir() else (sync_dir if sync_dir.is_dir() else local_studio_dir)) / "rep_ai_ideas.json",
    )
    bestsellers_path = next(
        (d / "company_bestsellers_top50.json" for d in (share_dir, sync_dir, bdir, local_studio_dir) if (d / "company_bestsellers_top50.json").is_file()),
        (share_dir if share_dir.is_dir() else (sync_dir if sync_dir.is_dir() else local_studio_dir)) / "company_bestsellers_top50.json",
    )

    return {
        "saved_proposals": saved_path,
        "catalog": catalog_path,
        "thumbs_list_zip": _find_zip("proposal_thumbs_list.zip"),
        "thumbs_out_zip": _find_zip("proposal_thumbs_out.zip"),
        "thumbs_local_dir": catalog_dir / "proposal_thumbs",
        "rep_catalogs": rep_path,
        "sent_history": hist_path,
        "ai_ideas": ai_ideas_path,
        "rep_ai_ideas": rep_ai_ideas_path,
        "bestsellers": bestsellers_path,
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


def _img_bytes_to_data_uri(raw_bytes: bytes) -> str:
    """カードサムネイル用バイト列を軽量 Data URI へ変換（st.image の固定幅・DOM依存を完全回避）。"""
    if not raw_bytes:
        return ""
    mime = "image/png" if raw_bytes[:4] == b"\x89PNG" else "image/jpeg"
    return f"data:{mime};base64,{base64.b64encode(raw_bytes).decode('ascii')}"


def _inject_studio_css() -> None:
    st.markdown(
        """
        <style>
        .studio-logo { font-size: 1.15rem; font-weight: 900; letter-spacing: 0.04em; color: #065f46; line-height: 1.2; }
        .studio-sub { font-size: 0.74rem; color: #64748b; font-weight: 600; }
        .pcs-main-title { font-size: 1.35rem; font-weight: 800; color: #0f172a; line-height: 1.3; margin: 0 0 6px 0; }
        .pcs-sec-title { font-size: 1.25rem; font-weight: 800; color: #0f172a; line-height: 1.35; margin: 4px 0 4px 0; }
        .pcs-card-marker, .pcs-nav-marker, .pcs-pager-marker { display: none; }
        /* ギャラリーカード画像ラッパー（Streamlit DOMバージョンに一切依存せず100%確実に収める） */
        .pcs-card-thumb {
            width: 100%;
            max-width: 100%;
            height: 175px;
            background: #ffffff;
            border-radius: 6px;
            overflow: hidden;
            display: flex;
            align-items: center;
            justify-content: center;
            box-sizing: border-box;
            margin-bottom: 4px;
        }
        .pcs-card-thumb img {
            width: 100%;
            height: 100%;
            max-width: 100%;
            max-height: 175px;
            object-fit: contain;
            display: block;
            background: #ffffff;
        }
        /* スピード仕分け用画像ラッパー（PCでは大きめ・スマホでは170px上限で縦積み） */
        .pcs-speed-thumb {
            width: 100%;
            max-width: 100%;
            max-height: 360px;
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
            overflow: hidden;
            display: flex;
            align-items: center;
            justify-content: center;
            box-sizing: border-box;
            margin-bottom: 6px;
        }
        .pcs-speed-thumb img {
            width: 100%;
            max-width: 100%;
            max-height: 356px;
            height: auto;
            object-fit: contain;
            display: block;
            background: #ffffff;
        }
        .card-title-1line {
            font-size: 0.88rem; font-weight: 800; color: #0f172a;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            max-width: 100%;
            margin: 4px 0 2px 0;
        }
        .card-meta-row {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 3px 6px;
            max-width: 100%;
            box-sizing: border-box;
            margin-bottom: 3px;
        }
        .card-chips {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 3px;
            min-width: 0;
            max-width: 100%;
        }
        .card-point-1line {
            font-size: 0.75rem; color: #475569;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            max-width: 100%;
            margin: 2px 0 5px 0;
        }
        .tray-item-title {
            font-size: 0.82rem; font-weight: 800; color: #0f172a; line-height: 1.35;
            white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            max-width: 100%; display: block; padding-top: 4px;
        }
        .mini-badge {
            display: inline-block; padding: 1px 6px; border-radius: 999px;
            font-size: 0.69rem; font-weight: 700;
            max-width: 100%; box-sizing: border-box;
        }
        .badge-prog { background: #ecfdf5; color: #047857; }
        .badge-stale { background: #fef2f2; color: #b91c1c; }
        .badge-sheet { background: #eff6ff; color: #1d4ed8; }
        .badge-mkt { background: #fff7ed; color: #c2410c; border: 1px solid #fdba74; }
        .badge-peak { background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; }
        .badge-treasure { background: #f3e8ff; color: #7e22ce; border: 1px solid #d8b4fe; }
        .badge-sent { background: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }
        .by-owner {
            font-size: 0.71rem; color: #64748b; font-weight: 600;
            margin-left: auto; max-width: 100%;
        }
        .tray-header {
            background: linear-gradient(120deg, #065f46 0%, #0f766e 100%);
            color: #ffffff; border-radius: 10px; padding: 9px 12px; margin-bottom: 8px;
            max-width: 100%; box-sizing: border-box;
        }
        .empty-guide {
            background: #ffffff; border: 1.5px dashed #94a3b8; border-radius: 10px;
            padding: 9px 11px; font-size: 0.78rem; color: #334155; line-height: 1.55; margin-bottom: 8px;
            max-width: 100%; box-sizing: border-box;
        }
        /* スマホ（iPhone 12 mini 375px含む）専用：Streamlit標準の縦積み(stColumn)は一切阻害せず安全に調整 */
        @media (max-width: 768px) {
            html, body, .stApp,
            [data-testid="stAppViewContainer"],
            section.main,
            [data-testid="stMain"] {
                overflow-x: hidden !important;
                max-width: 100vw !important;
                box-sizing: border-box !important;
            }
            [data-testid="stMainBlockContainer"],
            .block-container {
                padding-left: 0.6rem !important;
                padding-right: 0.6rem !important;
                max-width: 100vw !important;
                box-sizing: border-box !important;
            }
            .pcs-main-title,
            .pcs-sec-title {
                font-size: 1.15rem !important;
                line-height: 1.35 !important;
                margin: 0.15rem 0 0.35rem 0 !important;
            }
            div[role="radiogroup"] {
                flex-wrap: wrap !important;
                max-width: 100% !important;
            }
            .pcs-card-thumb,
            .pcs-speed-thumb {
                height: auto !important;
                max-height: 170px !important;
                width: 100% !important;
                max-width: 100% !important;
                background: #ffffff !important;
                margin-bottom: 4px !important;
            }
            .pcs-card-thumb img,
            .pcs-speed-thumb img,
            [data-testid="stImage"] img {
                max-height: 170px !important;
                width: 100% !important;
                max-width: 100% !important;
                height: auto !important;
                object-fit: contain !important;
                background: #ffffff !important;
                display: block !important;
                margin: 0 auto !important;
            }
            [data-testid="stImage"] {
                max-width: 100% !important;
                width: 100% !important;
                overflow: hidden !important;
            }
            .card-meta-row, .card-chips {
                flex-wrap: wrap !important;
                max-width: 100% !important;
            }
            .card-title-1line { font-size: 0.85rem !important; margin: 3px 0 2px 0 !important; }
            .card-point-1line { font-size: 0.73rem !important; margin: 1px 0 4px 0 !important; }
            .mini-badge { font-size: 0.66rem !important; padding: 1px 5px !important; }
            .by-owner { font-size: 0.69rem !important; margin-left: auto !important; }
            /* タップ領域確保＆375pxでの折り返し安全化 */
            div.stButton > button {
                min-height: 40px !important;
                max-width: 100% !important;
                box-sizing: border-box !important;
            }
            /* iOS Safari フォーカス時自動ズーム防止（16px以上） */
            input, textarea, select,
            [data-baseweb="input"] input,
            [data-baseweb="textarea"] textarea,
            [data-baseweb="select"] input {
                font-size: 16px !important;
            }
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


def _render_oneclick_copy_box(
    text: str,
    *,
    button_label: str = "📋 この相談文をワンクリックコピー",
    height: int = 160,
    key: str = "copy_box",
) -> None:
    """
    HTTP（LAN IP）・HTTPS（Streamlit Cloud）・iPhone Safari すべてで確実に動くワンクリックコピーUI。
    - </script> 混入によるHTML破損をエスケープで物理防止
    - iOS Safari でユーザージェスチャー失効を防ぐため、タップ直後の同期 execCommand('copy') を優先試行し、
      失敗時のみ navigator.clipboard.writeText() を試行・双方失敗時は明確に手動コピー案内を表示
    """
    safe_json_txt = json.dumps(str(text or ""), ensure_ascii=False).replace("</", "<\\/")
    safe_btn_lbl = _html.escape(button_label)
    btn_id = f"pcs_cp_{abs(hash((key, len(text))))}"
    st.components.v1.html(
        f"""
        <div style="margin:0; padding:0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;">
          <button id="{btn_id}" type="button" style="
            width: 100%; padding: 9px 14px; border: none; border-radius: 8px;
            background: #2563eb; color: #ffffff; font-size: 14px; font-weight: 800;
            cursor: pointer; transition: background 0.15s ease; box-sizing: border-box;
          ">{safe_btn_lbl}</button>
        </div>
        <script>
        (function() {{
          const btn = document.getElementById("{btn_id}");
          const text = {safe_json_txt};
          const origLabel = btn.textContent;
          function markDone(ok) {{
            if (ok) {{
              btn.textContent = "✅ コピーしました！そのまま貼り付けできます";
              btn.style.background = "#059669";
            }} else {{
              btn.textContent = "⚠️ 下の欄を長押し（または全選択）してコピーしてください";
              btn.style.background = "#d97706";
            }}
            setTimeout(() => {{
              btn.textContent = origLabel;
              btn.style.background = "#2563eb";
            }}, 2600);
          }}
          function syncExecCopy(val) {{
            try {{
              const ta = document.createElement("textarea");
              ta.value = val;
              ta.style.position = "fixed";
              ta.style.top = "0";
              ta.style.left = "-9999px";
              ta.style.opacity = "0";
              ta.style.fontSize = "16px";
              document.body.appendChild(ta);
              ta.focus();
              ta.select();
              ta.setSelectionRange(0, 999999);
              const ok = document.execCommand("copy");
              document.body.removeChild(ta);
              return !!ok;
            }} catch (e) {{
              return false;
            }}
          }}
          btn.addEventListener("click", function() {{
            if (syncExecCopy(text)) {{
              markDone(true);
              return;
            }}
            if (navigator.clipboard && window.isSecureContext) {{
              navigator.clipboard.writeText(text).then(
                () => markDone(true),
                () => markDone(false)
              );
            }} else {{
              markDone(false);
            }}
          }});
        }})();
        </script>
        """,
        height=46,
    )
    st.text_area(
        "プロンプト内容",
        value=str(text or ""),
        height=height,
        label_visibility="collapsed",
        key=f"ta_{key}",
    )


def _save_ai_idea_interaction(
    paths: dict[str, Path],
    idea_id: str,
    *,
    toggle_like_user: Optional[str] = None,
    append_comment: Optional[dict[str, Any]] = None,
) -> None:
    """ai_generated_ideas.json への『👍 面白い！』『社内コメント』を同時編集ロック＋Drive最新Pullで安全保存。"""
    ideas_path = paths["ai_ideas"]
    run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=ideas_path,
        default_factory=list,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, paths.get("_upload_cb")),
        merge_op=lambda load_fn, save_fn: merge_and_save_ai_ideas(
            load_fn=load_fn,
            save_fn=save_fn,
            idea_id=idea_id,
            toggle_like_user=toggle_like_user,
            append_comment=append_comment,
        ),
    )


def _save_rep_ai_ideas_locked(
    paths: dict[str, Path],
    staff_name: str,
    *,
    add_entry: Optional[dict[str, Any]] = None,
    delete_my_idea_id: Optional[str] = None,
    promote_update: Optional[tuple[str, str]] = None,
) -> dict[str, Any]:
    """rep_ai_ideas.json（営業キー単位マージ）を同時編集ロック＋Drive最新Pullで安全保存。"""
    rep_ideas_path = paths["rep_ai_ideas"]
    return run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=rep_ideas_path,
        default_factory=dict,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, paths.get("_upload_cb")),
        merge_op=lambda load_fn, save_fn: merge_and_save_rep_ai_ideas(
            load_fn=load_fn,
            save_fn=save_fn,
            staff_name=staff_name,
            add_entry=add_entry,
            delete_my_idea_id=delete_my_idea_id,
            promote_update=promote_update,
        ),
    )


def _promote_my_idea_two_phase_locked(
    paths: dict[str, Path],
    *,
    owner_staff: str,
    my_idea_id: str,
    title: str,
    staff: str,
    dept: str,
    memo: str,
    push_point: str,
    channels: list[str],
) -> dict[str, Any]:
    """
    冪等2段階昇格：
      第1段階：saved_proposals.json へ先行書込（origin_my_idea_id で重複起案・1pt二重計上を物理防止）
      第2段階：rep_ai_ideas.json 側の promoted_prop_id を更新
    """
    saved_path = paths["saved_proposals"]
    res1 = run_locked_read_merge_write(
        lock=_get_proposal_write_lock(),
        local_path=saved_path,
        default_factory=list,
        pull_remote_fn=lambda fn: _pull_latest_json_from_drive(paths, fn),
        post_write_fn=lambda p: _sync_saved_json_to_cloud_and_mirror(p, paths, paths.get("_upload_cb")),
        merge_op=lambda load_fn, save_fn: promote_my_idea_to_saved_proposals_idempotent(
            saved_load_fn=load_fn,
            saved_save_fn=save_fn,
            my_idea_id=my_idea_id,
            title=title,
            staff=staff,
            dept=dept,
            memo=memo,
            push_point=push_point,
            channels=channels,
        ),
    )
    prop_id = str(res1.get("prop_id") or "")
    if prop_id:
        _save_rep_ai_ideas_locked(
            paths,
            owner_staff,
            promote_update=(my_idea_id, prop_id),
        )
    _cached_item_image_bytes.clear()
    return res1


def _load_studio_state(paths: dict[str, Path]) -> tuple[list[dict[str, Any]], dict[str, Any], list[dict[str, Any]], Path]:
    """正マスター＋カタログキャッシュを2段階フォールバック Left Join して返す。"""
    saved_raw = _load_json_file(paths["saved_proposals"], [])
    cat_raw = _load_json_file(paths["catalog"], {})
    if not isinstance(cat_raw, dict):
        cat_raw = {}
    items = left_join_saved_and_catalog(saved_raw, cat_raw)

    rep_raw_loaded = _load_json_file(paths["rep_catalogs"], {})
    if not isinstance(rep_raw_loaded, dict):
        rep_raw_loaded = {}
    # 1課・2課の営業メンバー順で整列（旧ダミー名は空なら除外、データありのみ末尾保持）
    rep_raw: dict[str, Any] = {}
    for rep in SALES_REPS_DEFAULT:
        val = rep_raw_loaded.get(rep)
        rep_raw[rep] = val if isinstance(val, dict) else {"items": [], "updated_at": ""}
    for k, v in rep_raw_loaded.items():
        if k in rep_raw or not isinstance(v, dict):
            continue
        if k in _LEGACY_DUMMY_REPS and not (v.get("items") or []):
            continue
        rep_raw[k] = v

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


def _rerun_dialog_fragment() -> None:
    """モーダルを閉じずに中身だけ再描画する（未対応バージョンは通常rerunへフォールバック）。"""
    try:
        st.rerun(scope="fragment")
    except TypeError:
        st.rerun()


# =========================================================================
# 3. 🔍 企画詳細・社内編集 ＆ 新商品発想ラボ モーダル（閉じずに連続送り対応）
# =========================================================================
@st.dialog("🔍 企画詳細・社内編集 ＆ 新商品発想ラボ", width="large")
def open_proposal_detail_dialog(
    item: dict[str, Any],
    paths: dict[str, Path],
    customer_name: str,
    active_rep: str,
    nav_item_ids: Optional[list[str]] = None,
    items_by_id: Optional[dict[str, dict[str, Any]]] = None,
) -> None:
    pool = items_by_id if isinstance(items_by_id, dict) and items_by_id else {str(item["prop_id"]): item}
    ordered_ids = [str(x) for x in (nav_item_ids or [item["prop_id"]]) if str(x) in pool]
    if not ordered_ids:
        ordered_ids = [str(item["prop_id"])]

    cur_pid = str(st.session_state.get("_pcs_dlg_prop_id") or item["prop_id"])
    if cur_pid not in pool:
        cur_pid = str(item["prop_id"])
        st.session_state["_pcs_dlg_prop_id"] = cur_pid

    # モーダル内連続編集中の最新値（保存・いいね・コメント）を即時反映
    live_ov = (st.session_state.get("_pcs_dlg_live_overrides") or {}).get(cur_pid)
    cur_item = dict(pool[cur_pid])
    if isinstance(live_ov, dict):
        cur_item.update(live_ov)

    nav = compute_modal_nav_state(ordered_ids, cur_pid)

    # 最上部：◀ 前の企画 / 3 / 24 / 次の企画 ▶（モーダルを閉じずに連続送り）
    if nav["total"] > 1:
        st.markdown("<span class='pcs-pager-marker'></span>", unsafe_allow_html=True)
        mn1, mn2, mn3 = st.columns([1.2, 1.0, 1.2], vertical_alignment="center")
        if mn1.button("◀ 前の企画", disabled=(nav["prev_id"] is None), use_container_width=True, key=f"dlg_nav_prev_{cur_pid}"):
            st.session_state["_pcs_dlg_prop_id"] = nav["prev_id"]
            _rerun_dialog_fragment()
        mn2.markdown(
            f"<div style='text-align:center; font-weight:800; font-size:0.9rem; color:#0f172a;'>{nav['pos_label']}</div>",
            unsafe_allow_html=True,
        )
        if mn3.button("次の企画 ▶", disabled=(nav["next_id"] is None), use_container_width=True, key=f"dlg_nav_next_{cur_pid}"):
            st.session_state["_pcs_dlg_prop_id"] = nav["next_id"]
            _rerun_dialog_fragment()
        st.divider()

    pid = cur_item["prop_id"]
    hd_dir = _resolve_hd_thumbs_dir(paths)
    extra_sheets = cur_item.get("extra_sheets") or []

    c_img, c_form = st.columns([1.15, 1.1], gap="medium")
    with c_img:
        st.image(_get_item_img_bytes(cur_item, hd_dir, prefer_hd=True), use_container_width=True)
        pt_val = get_proposal_points(cur_item["status"])
        st.info(
            f"👤 提案者：**{cur_item['staff']}** ｜ 進捗：**{cur_item['status']}（{pt_val}pt）** ｜ "
            f"経過：**{cur_item['stale_days']}日** ｜ 👍 **{len(cur_item.get('likes') or [])}**"
        )
        _render_original_file_download_ui(paths, cur_item, key_prefix="dlg")
        _render_sellersprite_market_panel(cur_item)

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
                            "drive_rel_path": cur_item["drive_rel_path"],
                            "sheet_name": sh_nm,
                            "prod_name": sh_ai.get("title") or sh_nm,
                            "staff": cur_item["staff"],
                            "status": cur_item["status"],
                            "dept": cur_item["dept"],
                            "channels": list(sh_ai.get("channels") or cur_item["channels"]),
                            "action_tag": cur_item["action_tag"],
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

        st.markdown("**🧪 新商品発想・改良ラボ（ワンクリックコピー → Geminiへ貼るだけ・無料）**")
        lab_prompts = build_idea_lab_prompts(cur_item)
        lt1, lt2, lt3 = st.tabs(["💡 改良・派生", "🔄 ボツ敗者復活", "🛡️ 提案書・商談武装"])
        with lt1:
            st.caption("競合の不満解消・ターゲットずらし・派生新商品3案を相談（原価・個人名なし）")
            _render_oneclick_copy_box(lab_prompts["improve"], button_label="📋 『改良・派生』相談文をコピー", height=150, key=f"lab_imp_{pid}")
        with lt2:
            st.caption("見送り・停滞企画の別販路／仕様チェンジによる復活案3案を相談")
            _render_oneclick_copy_box(lab_prompts["revive"], button_label="📋 『ボツ敗者復活』相談文をコピー", height=150, key=f"lab_rev_{pid}")
        with lt3:
            st.caption("市場実売データ根拠の価格帯目安・企画書狙い3行・想定ツッコミ切り返しを作成")
            _render_oneclick_copy_box(lab_prompts["arm"], button_label="📋 『提案書・商談武装』相談文をコピー", height=150, key=f"lab_arm_{pid}")

        if cur_item.get("clean_text"):
            with st.expander("📝 原価マスク済 抽出テキスト（確認用）", expanded=False):
                st.caption(f"🔴 マスク済：{len(cur_item.get('masked_logs') or [])}件 ／ 🟡 確認：{len(cur_item.get('needs_review_logs') or [])}件")
                st.text_area("clean", value=cur_item["clean_text"][:2500], height=160, label_visibility="collapsed", key=f"dlg_cln_{pid}")

    with c_form:
        st.caption(f"ID：`{pid}` ｜ 年月：{cur_item['target_ym']} ｜ シート：{cur_item['sheet_name'] or '（代表）'}")
        new_title = st.text_input(
            "商品名（企画名）※「提案3」などの仮名もここで変更可",
            value=cur_item["title"],
            key=f"dlg_title_main_{pid}",
        )

        r1, r2 = st.columns(2)
        new_staff = r1.text_input("提案者", value=cur_item["staff"], key=f"dlg_own_{pid}")
        new_prog = r2.selectbox(
            "進捗ステータス（9段階）",
            PROGRESS_OPTIONS,
            index=PROGRESS_OPTIONS.index(cur_item["status"]) if cur_item["status"] in PROGRESS_OPTIONS else 0,
            key=f"dlg_prg_{pid}",
        )
        new_point = st.text_input(
            "社内推しポイント（一覧表示用・お客様出力時は物理カット）",
            value=cur_item["push_point"],
            key=f"dlg_pt_{pid}",
        )
        new_dept = st.radio(
            "部署",
            DEPT_OPTIONS,
            index=DEPT_OPTIONS.index(cur_item["dept"]) if cur_item["dept"] in DEPT_OPTIONS else 0,
            horizontal=True,
            key=f"dlg_dept_{pid}",
        )
        new_channels = st.multiselect(
            "販路タグ",
            CHANNEL_OPTIONS,
            default=[c for c in cur_item["channels"] if c in CHANNEL_OPTIONS],
            key=f"dlg_ch_{pid}",
        )
        new_action = st.selectbox(
            "今後の動き（見送りは進捗と自動連動）",
            ACTION_OPTIONS,
            index=ACTION_OPTIONS.index(cur_item["action_tag"]) if cur_item["action_tag"] in ACTION_OPTIONS else 0,
            key=f"dlg_act_{pid}",
        )
        new_memo = st.text_area("社内メモ（社外秘）", value=cur_item["memo"], height=64, key=f"dlg_memo_{pid}")

        with st.expander("✏️ カタログ用キャッチコピー上書き（manual_overrides）", expanded=False):
            ov_catch = st.text_input("汎用キャッチコピー", value=cur_item["catch_default"], key=f"dlg_ov_c_{pid}")
            ov_lock = st.checkbox("🔒 バッチ再実行で上書き禁止（lock_all）", value=bool(cur_item.get("lock_all")), key=f"dlg_ov_lk_{pid}")

        b_save, b_like = st.columns([1.6, 1.0])
        if b_save.button("💾 商品名・進捗を保存", type="primary", use_container_width=True, key=f"dlg_save_{pid}"):
            clean_title = new_title.strip() or cur_item["title"]
            clean_staff = new_staff.strip() or cur_item["staff"]
            clean_ch = new_channels or ["生協"]
            _save_proposal_edit(
                paths,
                cur_item,
                field_updates={
                    "prod_name": clean_title,
                    "custom_title": clean_title,
                    "staff": clean_staff,
                    "status": new_prog,
                    "push_point": new_point.strip(),
                    "dept": new_dept,
                    "channels": clean_ch,
                    "action_tag": new_action,
                    "memo": new_memo.strip(),
                },
            )
            if cur_item.get("catalog_id"):
                _save_catalog_overrides_locked(
                    paths,
                    cur_item["catalog_id"],
                    overrides_patch={"title": clean_title, "catch_default": ov_catch.strip()},
                    lock_all=ov_lock,
                )
            ov_map = dict(st.session_state.get("_pcs_dlg_live_overrides") or {})
            ov_map[pid] = {
                "title": clean_title,
                "staff": clean_staff,
                "status": new_prog,
                "points": get_proposal_points(new_prog),
                "push_point": new_point.strip(),
                "dept": new_dept,
                "channels": clean_ch,
                "action_tag": new_action,
                "memo": new_memo.strip(),
                "catch_default": ov_catch.strip() or cur_item["catch_default"],
                "lock_all": ov_lock,
            }
            st.session_state["_pcs_dlg_live_overrides"] = ov_map
            st.toast(f"『{clean_title}』を安全マージ保存しました！")
            # 裏のギャラリーカード（タイトル・進捗・ポイント）へ即時反映させるため通常リランを実行
            st.rerun()

        liked_now = active_rep in (cur_item.get("likes") or [])
        if b_like.button("👍 いいね済" if liked_now else "👍 いいね", use_container_width=True, key=f"dlg_like_{pid}"):
            _save_proposal_edit(paths, cur_item, toggle_like_user=active_rep)
            nxt_likes = [x for x in (cur_item.get("likes") or []) if x != active_rep] if liked_now else (list(cur_item.get("likes") or []) + [active_rep])
            ov_map = dict(st.session_state.get("_pcs_dlg_live_overrides") or {})
            prev_ov = dict(ov_map.get(pid) or {})
            prev_ov["likes"] = nxt_likes
            ov_map[pid] = prev_ov
            st.session_state["_pcs_dlg_live_overrides"] = ov_map
            _rerun_dialog_fragment()

        # 社内コメント投稿（Read-Merge-Write・モーダルを閉じずに即時反映）
        st.divider()
        st.markdown("**💬 社内コメント（社外出力には含まれません）**")
        for c in (cur_item.get("comments") or [])[-5:]:
            if isinstance(c, dict):
                st.caption(f"・**{c.get('user','')}**（{c.get('at','')}）：{c.get('text','')}")
        cc1, cc2 = st.columns([2.6, 0.9], vertical_alignment="bottom")
        new_cmt = cc1.text_input("コメント入力", placeholder="確認メモや改良要望を1行入力...", label_visibility="collapsed", key=f"dlg_cmt_in_{pid}")
        if cc2.button("投稿", use_container_width=True, key=f"dlg_cmt_btn_{pid}"):
            if new_cmt.strip():
                cmt_obj = {"user": active_rep, "text": new_cmt.strip(), "at": datetime.now().strftime("%Y-%m-%d %H:%M")}
                _save_proposal_edit(paths, cur_item, append_comment=cmt_obj)
                ov_map = dict(st.session_state.get("_pcs_dlg_live_overrides") or {})
                prev_ov = dict(ov_map.get(pid) or {})
                prev_ov["comments"] = list(cur_item.get("comments") or []) + [cmt_obj]
                ov_map[pid] = prev_ov
                st.session_state["_pcs_dlg_live_overrides"] = ov_map
                st.toast("社内コメントを追記しました！")
                _rerun_dialog_fragment()

        # 最下部折りたたみへ隔離：誤タップ防止の個別削除（保存・いいね・コメントから物理分離）
        st.write("")
        with st.expander("🗑️ この企画を削除・整理", expanded=False):
            st.caption("一覧から非表示にします（原本Excelは削除されず、あとから復元も可能です）。")
            cfm_k = f"_dlg_del_cfm_{pid}"
            if not st.session_state.get(cfm_k):
                if st.button("🗑️ 不要・重複として一覧から削除", use_container_width=True, key=f"dlg_del_req_{pid}"):
                    st.session_state[cfm_k] = True
                    _rerun_dialog_fragment()
            else:
                st.warning("本当に一覧から削除しますか？")
                dc1, dc2 = st.columns(2)
                if dc1.button("⚠️ 削除を確定する", type="primary", use_container_width=True, key=f"dlg_del_yes_{pid}"):
                    _delete_proposals_safe(paths, [pid], {pid: cur_item})
                    st.session_state.pop(cfm_k, None)
                    st.toast(f"『{cur_item['title']}』を一覧から削除しました")
                    st.rerun()
                if dc2.button("キャンセル", use_container_width=True, key=f"dlg_del_no_{pid}"):
                    st.session_state.pop(cfm_k, None)
                    _rerun_dialog_fragment()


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

    st.session_state.setdefault("pcs_active_rep", "水原" if "水原" in SALES_REPS_DEFAULT else SALES_REPS_DEFAULT[0])
    st.session_state.setdefault("pcs_prop_comments", {})
    st.session_state.setdefault("pcs_page", 1)
    st.session_state.setdefault("pcs_buyer_name", "ご担当者様")
    st.session_state.setdefault("pcs_to_email", "")
    st.session_state.setdefault("pcs_reply_email", "sales@example.co.jp")
    st.session_state.setdefault("pcs_cat_title", "商品企画ご提案カタログ")
    st.session_state.setdefault("pcs_price_mode", "retail_only")

    # フィルタリセット要求をウィジェット描画前に安全適用（Streamlitキー競合回避）
    pending_reset = st.session_state.pop("_pcs_pending_filter_reset", None)
    if pending_reset in ("all", "detail"):
        reset_gallery_filters_in_state(st.session_state, detail_only=(pending_reset == "detail"))
    for _fk, _fv in DEFAULT_GALLERY_FILTER_VALUES.items():
        st.session_state.setdefault(_fk, _fv)

    # PCの「📱 スマホ表示」トグルON時もスマホ用レイアウト（上段折りたたみトレイ＋1列カード）で表示
    is_mobile_opt = bool(st.session_state.get("mobile_opt_toggle", False))
    if is_mobile_opt:
        left_tray = st.container()
        right_gallery = st.container()
    else:
        # ノートPC最適化：左23%トレイ × 右77%ギャラリー（窮屈な折り返しを解消）
        left_tray, right_gallery = st.columns([2.3, 7.7], gap="medium")

    # ================================================================
    # 左ペイン（23%）：折りたたみ対応・提案トレイ（スマホで1タップ開閉可能）
    # ================================================================
    with left_tray:
        rep_names = list(rep_raw.keys())
        active_rep = st.session_state["pcs_active_rep"]
        if active_rep not in rep_names:
            active_rep = rep_names[0]
            st.session_state["pcs_active_rep"] = active_rep

        item_map = {it["prop_id"]: it for it in items}
        tray_p_ids_preview = [pid for pid in _get_rep_items(rep_raw, active_rep) if pid in item_map]

        with st.expander(f"🛒 提案トレイ（{len(tray_p_ids_preview)}件）", expanded=(not is_mobile_opt)):
            sel_rep = st.selectbox(
                "👤 担当マイカタログ（1課・2課）",
                rep_names,
                index=rep_names.index(active_rep),
                format_func=lambda r: f"👤 [{_rep_dept_tag(r)}] {r}（{sum(1 for pid in _get_rep_items(rep_raw, r) if pid in item_map)}点）",
                key="tray_rep_switcher_prod",
            )
            if sel_rep != active_rep:
                st.session_state["pcs_active_rep"] = sel_rep
                st.rerun()

            tray_p_ids = [pid for pid in _get_rep_items(rep_raw, sel_rep) if pid in item_map]

            if not tray_p_ids:
                st.markdown(
                    """
                    <div class="empty-guide">
                      <b>✨ かんたん2ステップ</b>：右から <b>＋トレイ</b> → 下でHTML保存＆メール送信
                    </div>
                    """,
                    unsafe_allow_html=True,
                )
            else:
                st.markdown(
                    f"""
                    <div class="tray-header">
                      <div style="font-size:0.71rem; color:#a7f3d0; font-weight:700;">PROPOSAL TRAY ｜ {_html.escape(sel_rep)}</div>
                      <div style="font-size:1.0rem; font-weight:900; margin-top:2px;">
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
                ):
                    st.session_state["studio_nav_mode"] = "slide"
                    st.rerun()

                st.caption(f"選んだ企画（{len(tray_p_ids)}点）")
                for idx, pid in enumerate(list(tray_p_ids)):
                    it = item_map.get(pid)
                    if not it:
                        continue
                    with st.container(border=True):
                        tc1, tc2 = st.columns([4.0, 1.0], vertical_alignment="center")
                        tc1.markdown(
                            f"<div class='tray-item-title' title='{_html.escape(it['title'])}'>{idx + 1}. {_html.escape(it['title'])}</div>",
                            unsafe_allow_html=True,
                        )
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
                    _render_oneclick_copy_box(mailto_res["subject"], button_label="📋 件名をコピー", height=54, key="tray_mail_subj_cp")
                    _render_oneclick_copy_box(mailto_res["full_body"], button_label="📋 メール本文（全文）をコピー", height=140, key="tray_mail_body_cp")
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

                # ④ 選択中企画（2〜5件）の掛け合わせ新商品・セット案発想（AI相談コピー）
                tray_items_objs = [item_map[p] for p in tray_p_ids if p in item_map]
                with st.expander("✨ 選択中で掛け合わせ新商品・セット案を考える", expanded=False):
                    if len(tray_items_objs) < 2:
                        st.caption("企画を2〜5件トレイに入れると、掛け合わせ新商品・セット案のAI相談文を自動生成します。")
                    else:
                        st.caption(f"選択中の先頭 {min(5, len(tray_items_objs))}件 を掛け合わせる相談文（コピー→Geminiへ貼付）")
                        _render_oneclick_copy_box(
                            build_tray_mashup_prompt(tray_items_objs[:5], customer_name=cust_name),
                            button_label="📋 掛け合わせ相談文をコピー",
                            height=150,
                            key="tray_mashup_cp",
                        )

    # ================================================================
    # 右ペイン（77%）：1行フィルタ＋popover詳細絞り込み＋3列ギャラリー（18件ページング）
    # ================================================================
    with right_gallery:
        _trigger_scroll_to_top_if_needed()
        stale30_cnt = sum(1 for p in items if p["stale_days"] >= 30 and p["action_tag"] != "🗃️ 見送り")
        mkt_cnt = sum(1 for p in items if int(p.get("market_monthly_qty") or 0) > 0)
        treasure_cnt = sum(1 for p in items if is_treasure_proposal(p))
        ym_counts_g: dict[str, int] = {}
        for p in items:
            ym_v = str(p.get("target_ym") or "年月不明")
            ym_counts_g[ym_v] = ym_counts_g.get(ym_v, 0) + 1
        ym_opts_g = ["すべての年月"] + sorted(ym_counts_g.keys(), reverse=True)
        if st.session_state.get("gal_ym_prod") not in ym_opts_g:
            st.session_state["gal_ym_prod"] = "すべての年月"

        # 現在の詳細絞り込み適用件数を算出（popoverラベルにバッジ反映）
        active_detail_cnt = count_active_detail_filters(
            f_ym=str(st.session_state.get("gal_ym_prod", "すべての年月")),
            f_dept=str(st.session_state.get("gal_dept_prod", "全部署")),
            only_hot=bool(st.session_state.get("gal_hot_prod", False)),
            show_archived=bool(st.session_state.get("gal_arch_prod", False)),
            only_stale30=bool(st.session_state.get("gal_stale_prod", False)),
            only_mine=bool(st.session_state.get("gal_mine_prod", False)),
            only_with_img=bool(st.session_state.get("gal_img_only_prod", False)),
            only_with_mkt=bool(st.session_state.get("gal_mkt_only_prod", False)),
            only_treasure=bool(st.session_state.get("gal_treasure_prod", False)),
        )
        detail_pop_lbl = f"⚙️ 詳細絞り込み ({active_detail_cnt})" if active_detail_cnt > 0 else "⚙️ 詳細絞り込み"

        # 常時表示は主要3項目（検索・販路・並び順）＋詳細絞り込みpopoverの1行のみ！
        f1, f2, f3, f4 = st.columns([2.25, 1.0, 1.25, 1.2], vertical_alignment="center")
        kw = f1.text_input("検索", placeholder="🔍 スペースAND検索（商品名・仕様・担当）", label_visibility="collapsed", key="gal_kw_prod")
        f_ch = f2.selectbox("販路", ["全販路"] + CHANNEL_OPTIONS, label_visibility="collapsed", key="gal_ch_prod")
        sort_by = f3.selectbox(
            "並び順",
            ["📅 新着・更新順", "🛒 Amazon売れ数順", "⏰ 滞留日数が多い順", "🏅 ポイント順", "🔤 タイトル順"],
            label_visibility="collapsed",
            key="gal_sort_prod",
        )
        with f4:
            with st.popover(detail_pop_lbl, use_container_width=True):
                p_c1, p_c2 = st.columns(2)
                f_ym = p_c1.selectbox(
                    "提案年月",
                    ym_opts_g,
                    format_func=lambda v: f"📅 全期間({len(items)})" if v == "すべての年月" else f"📅 {v} ({ym_counts_g.get(v, 0)})",
                    key="gal_ym_prod",
                )
                f_dept = p_c2.selectbox("部署", ["全部署"] + DEPT_OPTIONS, key="gal_dept_prod")

                only_treasure = st.toggle(
                    f"💎 お宝発掘（市場大×未商品化: {treasure_cnt}）",
                    key="gal_treasure_prod",
                    help="Amazon月販300個以上（または年販3,000個以上）あるのに起案中・見送り・60日滞留で眠っている企画を抽出します",
                )

                pt1, pt2 = st.columns(2)
                only_hot = pt1.toggle("🔥 優先のみ", key="gal_hot_prod")
                show_archived = pt2.toggle("🗃️ 見送り表示", key="gal_arch_prod")

                pt3, pt4 = st.columns(2)
                only_stale30 = pt3.toggle(f"⏰ 滞留30日超 ({stale30_cnt})", key="gal_stale_prod")
                only_mine = pt4.toggle(f"👤 自分の担当 ({sel_rep})", key="gal_mine_prod")

                pt5, pt6 = st.columns(2)
                only_with_img = pt5.toggle("🖼️ 画像あり", key="gal_img_only_prod")
                only_with_mkt = pt6.toggle(f"🛒 売れ数あり ({mkt_cnt})", key="gal_mkt_only_prod")

                if st.button("🧹 詳細条件だけクリア", use_container_width=True, key="gal_clear_detail_btn"):
                    st.session_state["_pcs_pending_filter_reset"] = "detail"
                    st.rerun()

        filtered: list[dict[str, Any]] = []
        for p in items:
            if only_treasure:
                if not is_treasure_proposal(p):
                    continue
            elif not show_archived and (p["action_tag"] == "🗃️ 見送り" or p["status"] == "見送り"):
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
            bool(only_treasure),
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

        st.markdown("<span class='pcs-pager-marker'></span>", unsafe_allow_html=True)
        pg1, pg_add, pg2, pg3 = st.columns([2.2, 1.15, 0.75, 0.75], vertical_alignment="center")
        pg1.caption(f"展示中：**{len(filtered)}企画**（{cur_pg} / {total_pages} ページ ｜ 提案先：**{cust_name}**）")
        if pg_add.button("⚡ 上位4件を追加", use_container_width=True, key="gal_add4_prod", disabled=not filtered):
            nxt = list(tray_p_ids)
            added = 0
            for p in filtered[:4]:
                if p["prop_id"] not in nxt:
                    nxt.append(p["prop_id"])
                    added += 1
            _save_rep_items(paths, sel_rep, nxt)
            st.toast(f"上位から {added}件 を {sel_rep} のトレイへ追加しました！")
            st.rerun()
        if pg2.button("◀ 前へ", disabled=(cur_pg <= 1), use_container_width=True, key="gal_prev_pg"):
            st.session_state["pcs_page"] = cur_pg - 1
            st.rerun()
        if pg3.button("次へ ▶", disabled=(cur_pg >= total_pages), use_container_width=True, key="gal_next_pg"):
            st.session_state["pcs_page"] = cur_pg + 1
            st.rerun()

        if not filtered:
            st.info("条件に合う企画がありません。検索条件をリセットするか緩めてみてください。")
            if st.button("🔄 絞り込みをすべてリセット", type="primary", key="gal_reset_all_zero_btn"):
                st.session_state["_pcs_pending_filter_reset"] = "all"
                st.rerun()
        else:
            filtered_ids = [it["prop_id"] for it in filtered]
            filtered_map = {it["prop_id"]: it for it in filtered}
            page_slice = filtered[(cur_pg - 1) * per_page : cur_pg * per_page]
            cards_per_row = 1 if is_mobile_opt else 3
            for row_start in range(0, len(page_slice), cards_per_row):
                row_items = page_slice[row_start : row_start + cards_per_row]
                gcols = [st.container()] if cards_per_row == 1 else st.columns(3, gap="medium")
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
                    peak_bdg = str(item.get("market_peak_badge") or "")
                    if peak_bdg:
                        chips.append(f"<span class='mini-badge badge-peak'>{_html.escape(peak_bdg)}</span>")
                    if is_treasure_proposal(item):
                        chips.append("<span class='mini-badge badge-treasure'>💎 お宝</span>")
                    if extra_n > 0:
                        chips.append(f"<span class='mini-badge badge-sheet'>📑 他{extra_n}シートあり</span>")
                    if item["stale_days"] >= 30 and item["action_tag"] != "🗃️ 見送り":
                        chips.append(f"<span class='mini-badge badge-stale'>⏰ {item['stale_days']}日</span>")
                    if sent_dt:
                        chips.append(f"<span class='mini-badge badge-sent'>✓ {_html.escape(sent_dt)} 提案済</span>")

                    with gcols[c_idx]:
                        with st.container(border=True):
                            img_uri = _img_bytes_to_data_uri(_get_item_img_bytes(item, list_thumbs_dir, prefer_hd=False))
                            st.markdown(
                                f"""
                                <div class="pcs-card-thumb">
                                  <img src="{img_uri}" alt="{_html.escape(item['title'])}" loading="lazy" />
                                </div>
                                <div class="card-title-1line" title="{_html.escape(item['title'])}">{_html.escape(item['title'])}</div>
                                <div class="card-meta-row">
                                  <div class="card-chips">{"".join(chips)}</div>
                                  <span class="by-owner">by {_html.escape(item['staff'])}</span>
                                </div>
                                <div class="card-point-1line" title="{_html.escape(point_src)}">💡 {_html.escape(point_short)}</div>
                                """,
                                unsafe_allow_html=True,
                            )
                            b1, b2 = st.columns([1, 1.35])
                            if b1.button("🔍 詳細", key=f"open_prod_{pid}_{row_start}_{c_idx}", use_container_width=True):
                                st.session_state["_pcs_dlg_prop_id"] = pid
                                st.session_state["_pcs_dlg_live_overrides"] = {}
                                open_proposal_detail_dialog(
                                    item,
                                    paths,
                                    cust_name,
                                    sel_rep,
                                    nav_item_ids=filtered_ids,
                                    items_by_id=filtered_map,
                                )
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
            st.markdown("<span class='pcs-pager-marker'></span>", unsafe_allow_html=True)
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

        # 🧹 重複・不要データの一括削除＆復元パネル（ファーストビューを圧迫しないよう最下部へ配置）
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


# =========================================================================
# 5. 📋 スピード仕分けモード（1タップ進捗＆動き更新＋営業マイカタログ編成）
# =========================================================================
def render_speed_triage_mode(
    items: list[dict[str, Any]],
    rep_raw: dict[str, Any],
    list_thumbs_dir: Path,
    paths: dict[str, Path],
) -> None:
    st.markdown("<div class='pcs-sec-title'>📋 スピード仕分け</div>", unsafe_allow_html=True)
    st.caption("1タップ進捗更新 ＆ マイカタログ編成")
    if not items:
        st.info("対象企画がありません。")
        return

    item_map = {it["prop_id"]: it for it in items}
    rep_names = list(rep_raw.keys())
    active_rep = st.session_state.get("pcs_active_rep", rep_names[0])
    if active_rep not in rep_names:
        active_rep = rep_names[0]
        st.session_state["pcs_active_rep"] = active_rep

    # 編集中カタログ（多列st.columnsを廃止し、自動折り返し st.pills へ変更・再タップNone時は直前営業名を維持）
    if st.session_state.get("sp_rep_pills_v1") not in rep_names:
        st.session_state["sp_rep_pills_v1"] = active_rep
    with st.container(border=True):
        rep_c1, rep_c2 = st.columns([3.0, 1.3], vertical_alignment="bottom")
        with rep_c1:
            picked_rep = st.pills(
                "📂 編集中カタログ（営業担当）",
                options=rep_names,
                format_func=lambda r: f"{r} ({sum(1 for pid in _get_rep_items(rep_raw, r) if pid in item_map)})",
                selection_mode="single",
                key="sp_rep_pills_v1",
            )
            eff_rep = picked_rep if (picked_rep in rep_names) else active_rep
            if eff_rep != active_rep:
                st.session_state["pcs_active_rep"] = eff_rep
                st.rerun()
        with rep_c2:
            if st.button(f"📖 {active_rep}のカタログ", key="sp_open_fb", use_container_width=True, type="primary"):
                st.session_state["studio_nav_mode"] = "slide"
                st.rerun()

    active_tray = [pid for pid in _get_rep_items(rep_raw, active_rep) if pid in item_map]
    cur_dept = st.session_state.setdefault("pcs_list_dept", "すべて")
    cur_staff = st.session_state.setdefault("pcs_list_staff", "全員")
    cur_ym = st.session_state.setdefault("pcs_list_ym", "すべての年月")

    # 部署フィルタ：自動折り返し st.pills（再タップで None になった場合は安全に "すべて" へフォールバック）
    dept_opts = ["すべて"] + DEPT_OPTIONS
    if cur_dept not in dept_opts:
        cur_dept = "すべて"
        st.session_state["pcs_list_dept"] = "すべて"
    if st.session_state.get("sp_dept_pills_v1") not in dept_opts:
        st.session_state["sp_dept_pills_v1"] = cur_dept
    picked_dept = st.pills(
        "🏢 部署で絞り込み",
        options=dept_opts,
        format_func=lambda d: f"{d} ({len(items) if d == 'すべて' else sum(1 for p in items if p['dept'] == d)})",
        selection_mode="single",
        key="sp_dept_pills_v1",
    )
    eff_dept = picked_dept if (picked_dept in dept_opts) else "すべて"
    if eff_dept != cur_dept:
        st.session_state["pcs_list_dept"] = eff_dept
        st.session_state["pcs_speed_idx"] = 0
        st.rerun()

    # 提案者＆提案年月：8列ボタンを廃止し、コンパクトな selectbox 2列（スマホでは自動で縦積み）
    staff_opts = ["全員"] + sorted({str(p["staff"] or "未設定") for p in items})
    if cur_staff not in staff_opts:
        cur_staff = "全員"
    yms = ["すべての年月"] + sorted({str(p["target_ym"]) for p in items}, reverse=True)
    if cur_ym not in yms:
        cur_ym = "すべての年月"

    sf1, sf2 = st.columns(2)
    sel_staff = sf1.selectbox(
        "👤 提案者",
        staff_opts,
        index=staff_opts.index(cur_staff),
        format_func=lambda s: f"{s} ({len(items) if s == '全員' else sum(1 for p in items if p['staff'] == s)})",
        key="sp_stf_sel_v1",
    )
    if sel_staff != cur_staff:
        st.session_state["pcs_list_staff"] = sel_staff
        st.session_state["pcs_speed_idx"] = 0
        st.rerun()

    sel_ym = sf2.selectbox("📅 提案年月", yms, index=yms.index(cur_ym), key="sp_ym_sel")
    if sel_ym != cur_ym:
        st.session_state["pcs_list_ym"] = sel_ym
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
        text=f"{idx + 1} / {len(props)} 件目（{item['target_ym']} ｜ {item['dept']} ｜ {item['staff']} ｜ {item['status']} {item['points']}pt）",
    )

    is_mobile_opt = bool(st.session_state.get("mobile_opt_toggle", False))
    if is_mobile_opt:
        c_img = st.container()
        c_ctrl = st.container()
    else:
        c_img, c_ctrl = st.columns([1.3, 1.05], gap="large")

    with c_img:
        sp_img_uri = _img_bytes_to_data_uri(_get_item_img_bytes(item, list_thumbs_dir, prefer_hd=False))
        st.markdown(
            f'<div class="pcs-speed-thumb"><img src="{sp_img_uri}" alt="{_html.escape(item["title"])}" /></div>',
            unsafe_allow_html=True,
        )
        st.caption(f"📂 元ファイル：`{item['drive_rel_path']}` ／ シート：`{item['sheet_name'] or '代表'}`")
        _render_original_file_download_ui(paths, item, key_prefix="spd")
        _render_sellersprite_market_panel(item)
        if item.get("clean_text"):
            with st.expander("📝 マスク済仕様プレビュー", expanded=False):
                st.text_area("マスク済仕様プレビュー", value=item["clean_text"][:1400], height=160, label_visibility="collapsed", key=f"sp_cln_{pid}")
    with c_ctrl:
        st.markdown(f"<div class='pcs-sec-title'>{_html.escape(item['title'])}</div>", unsafe_allow_html=True)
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

        # スピード仕分けからの不要・重複削除も最下部折りたたみへ隔離（スマホ誤タップ防止）
        st.write("")
        with st.expander("🗑️ この企画を削除・整理", expanded=False):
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
# 5.5 💡 AI発想ラボ（2択 st.pills：💡 発想する ／ ⭐ マイ案ストック (N)）
# =========================================================================
@st.dialog("🚀 マイ案を正式起案へ昇格（起案中 1pt）", width="large")
def open_promote_my_idea_dialog(
    my_idea: dict[str, Any],
    owner_staff: str,
    existing_items: list[dict[str, Any]],
    paths: dict[str, Path],
) -> None:
    mid = str(my_idea.get("my_idea_id") or "")
    default_title = strip_client_exclusive_tag(str(my_idea.get("title") or ""))
    default_dept = "1課" if owner_staff in SALES_REPS_DEPT1 else ("2課" if owner_staff in SALES_REPS_DEPT2 else "共通")
    ans_raw = str(my_idea.get("gemini_answer") or "").strip()
    concept_raw = str(my_idea.get("concept_snapshot") or "").strip()
    memo_base = str(my_idea.get("memo") or "").strip()

    st.caption(f"元マイ案ID：`{mid}` ｜ 保存担当：**{owner_staff}**（確認後に `saved_proposals.json` へ『起案中 1pt』として登録します）")

    p_title = st.text_input("商品名（企画名・必須）", value=default_title, key=f"prm_title_{mid}")
    sim_hits = find_similar_proposal_titles(existing_items, p_title)
    if sim_hits:
        sim_names = " ／ ".join(f"{x.get('title','')}（{x.get('status','')}）" for x in sim_hits[:3])
        st.warning(f"⚠️ 類似タイトルの既存企画があります：{sim_names}（重複起案にご注意ください）")

    pc1, pc2 = st.columns(2)
    p_staff = pc1.selectbox(
        "提案者",
        SALES_REPS_DEFAULT,
        index=SALES_REPS_DEFAULT.index(owner_staff) if owner_staff in SALES_REPS_DEFAULT else 0,
        key=f"prm_staff_{mid}",
    )
    p_dept = pc2.radio(
        "部署",
        DEPT_OPTIONS,
        index=DEPT_OPTIONS.index(default_dept) if default_dept in DEPT_OPTIONS else 0,
        horizontal=True,
        key=f"prm_dept_{mid}",
    )
    p_channels = st.multiselect("想定販路", CHANNEL_OPTIONS, default=["生協", "Amazon・EC"], key=f"prm_ch_{mid}")
    p_push = st.text_input(
        "社内推しポイント（一覧表示用）",
        value=(concept_raw or memo_base)[:70],
        key=f"prm_push_{mid}",
    )
    inc_ans = False
    if ans_raw:
        inc_ans = st.checkbox("Gemini回答の冒頭400字も社内メモへ追記する", value=True, key=f"prm_inc_{mid}")
    p_memo = st.text_area("社内メモ", value=memo_base, height=80, key=f"prm_memo_{mid}")

    bc1, bc2 = st.columns([1.6, 1.0])
    if bc1.button("🚀 正式起案を確定する（起案中 1pt）", type="primary", use_container_width=True, key=f"prm_go_{mid}"):
        clean_t = strip_client_exclusive_tag(p_title.strip())
        if not clean_t:
            st.error("商品名を入力してください。")
            return
        final_memo_parts = [p_memo.strip()] if p_memo.strip() else []
        if inc_ans and ans_raw:
            final_memo_parts.append("【AI発想メモ】\n" + ans_raw[:400])
        elif concept_raw and not final_memo_parts:
            final_memo_parts.append(concept_raw)
        res = _promote_my_idea_two_phase_locked(
            paths,
            owner_staff=owner_staff,
            my_idea_id=mid,
            title=clean_t,
            staff=p_staff,
            dept=p_dept,
            memo="\n\n".join(final_memo_parts),
            push_point=p_push.strip() or clean_t,
            channels=p_channels or ["生協", "Amazon・EC"],
        )
        pid_out = res.get("prop_id", "")
        if res.get("created"):
            st.toast(f"『{clean_t}』を正式起案（{pid_out}・起案中 1pt）として登録しました！")
        else:
            st.toast(f"すでに起案済み（{pid_out}）のため重複作成せずリンクを同期しました！")
        st.rerun()
    if bc2.button("キャンセル", use_container_width=True, key=f"prm_cancel_{mid}"):
        st.rerun()


def render_ai_ideation_mode(
    items: list[dict[str, Any]],
    paths: dict[str, Path],
    bestsellers: list[dict[str, Any]],
) -> None:
    st.markdown("<div class='pcs-sec-title'>💡 AI新商品発想スタジオ</div>", unsafe_allow_html=True)
    st.caption("自社売れ筋（直近1年・数量順位のみ）× 過去企画 × 市場データから新商品の種を広げるコーナー（追加API課金0円・原価/個人名ゼロ）")

    active_rep = str(st.session_state.get("pcs_active_rep") or ("水原" if "水原" in SALES_REPS_DEFAULT else SALES_REPS_DEFAULT[0]))
    if active_rep not in SALES_REPS_DEFAULT:
        active_rep = "水原" if "水原" in SALES_REPS_DEFAULT else SALES_REPS_DEFAULT[0]
        st.session_state["pcs_active_rep"] = active_rep
    is_mobile_opt = bool(st.session_state.get("mobile_opt_toggle", False))

    # 営業別マイ案ストック読込（rep_ai_ideas.json）
    rep_ideas_raw = _load_json_file(paths["rep_ai_ideas"], {})
    rep_ideas_map: dict[str, list[dict[str, Any]]] = dict(rep_ideas_raw) if isinstance(rep_ideas_raw, dict) else {}
    my_stock_list = [x for x in (rep_ideas_map.get(active_rep) or []) if isinstance(x, dict)]
    my_clipped_ref_ids = {
        str(x.get("ref_idea_id"))
        for x in my_stock_list
        if str(x.get("source_type")) == "ai_clip" and x.get("ref_idea_id")
    }
    total_stock_all = sum(len([x for x in v if isinstance(x, dict)]) for v in rep_ideas_map.values() if isinstance(v, list))

    # 2択サブナビ（💡 発想する ／ ⭐ マイ案ストック (N)）＋ 操作中担当者の明示＆即切替
    sub_opts = ["ideate", "stock"]
    cur_sub = st.session_state.get("_pcs_ai_sub_mode", "ideate")
    if cur_sub not in sub_opts:
        cur_sub = "ideate"
    if st.session_state.get("ai_sub_nav_pills_v1") not in sub_opts:
        st.session_state["ai_sub_nav_pills_v1"] = cur_sub

    sn_a, sn_b = st.columns([2.3, 1.5], vertical_alignment="center")
    with sn_a:
        picked_sub = st.pills(
            "AI発想切替",
            options=sub_opts,
            format_func=lambda k: "💡 発想する" if k == "ideate" else f"⭐ マイ案ストック ({len(my_stock_list)}／全体{total_stock_all})",
            selection_mode="single",
            label_visibility="collapsed",
            key="ai_sub_nav_pills_v1",
        )
        eff_sub = picked_sub if picked_sub in sub_opts else cur_sub
        if eff_sub != cur_sub:
            st.session_state["_pcs_ai_sub_mode"] = eff_sub
            st.rerun()
    with sn_b:
        sel_op_rep = st.selectbox(
            "👤 保存先マイ案",
            SALES_REPS_DEFAULT,
            index=SALES_REPS_DEFAULT.index(active_rep),
            format_func=lambda r: f"👤 保存先：[{_rep_dept_tag(r)}] {r}（{len([x for x in (rep_ideas_map.get(r) or []) if isinstance(x, dict)])}件）",
            label_visibility="collapsed",
            key="ai_active_rep_sel_v1",
        )
        if sel_op_rep != active_rep:
            st.session_state["pcs_active_rep"] = sel_op_rep
            st.rerun()

    # ============================================================
    # ビューB：⭐ マイ案ストック（部署絞り込み＋9名 st.pills＋確認付き昇格）
    # ============================================================
    if eff_sub == "stock":
        if not paths["rep_ai_ideas"].is_file():
            st.caption("ℹ️ `rep_ai_ideas.json` は初回保存時に自動作成されます（クラウド同期時はGoogleドライブへ空JSON `{}` を事前配置＋SA共有してください）。")

        d_opts = ["全員", "1課", "2課"]
        cur_d = st.session_state.get("_pcs_stock_dept", "全員")
        if cur_d not in d_opts:
            cur_d = "全員"
        if st.session_state.get("ai_stock_dept_pills") not in d_opts:
            st.session_state["ai_stock_dept_pills"] = cur_d
        picked_d = st.pills(
            "部署絞り込み",
            options=d_opts,
            selection_mode="single",
            key="ai_stock_dept_pills",
        )
        eff_d = picked_d if picked_d in d_opts else cur_d
        if eff_d != cur_d:
            st.session_state["_pcs_stock_dept"] = eff_d
            st.rerun()

        visible_reps = (
            SALES_REPS_DEPT1 if eff_d == "1課" else (SALES_REPS_DEPT2 if eff_d == "2課" else SALES_REPS_DEFAULT)
        )
        rep_filter_opts = ["全員表示"] + visible_reps
        cur_view_rep = st.session_state.get("_pcs_stock_view_rep", active_rep)
        if cur_view_rep not in rep_filter_opts:
            cur_view_rep = active_rep if active_rep in rep_filter_opts else "全員表示"
        if st.session_state.get("ai_stock_rep_pills") not in rep_filter_opts:
            st.session_state["ai_stock_rep_pills"] = cur_view_rep

        picked_vrep = st.pills(
            "営業メンバー選択（みんなの保存案も閲覧できます）",
            options=rep_filter_opts,
            format_func=lambda r: (
                f"全員 ({sum(len([x for x in (rep_ideas_map.get(m) or []) if isinstance(x, dict)]) for m in visible_reps)})"
                if r == "全員表示"
                else f"{r} ({len([x for x in (rep_ideas_map.get(r) or []) if isinstance(x, dict)])})"
            ),
            selection_mode="single",
            key="ai_stock_rep_pills",
        )
        eff_vrep = picked_vrep if picked_vrep in rep_filter_opts else cur_view_rep
        if eff_vrep != cur_view_rep:
            st.session_state["_pcs_stock_view_rep"] = eff_vrep
            st.rerun()

        target_reps = visible_reps if eff_vrep == "全員表示" else [eff_vrep]
        stock_cards: list[tuple[str, dict[str, Any]]] = []
        for r_nm in target_reps:
            for entry in (rep_ideas_map.get(r_nm) or []):
                if isinstance(entry, dict) and entry.get("my_idea_id"):
                    stock_cards.append((r_nm, entry))
        stock_cards.sort(key=lambda pair: str(pair[1].get("updated_at") or pair[1].get("created_at") or ""), reverse=True)

        if not stock_cards:
            st.info(
                f"現在、選択中のメンバーに保存されたマイ案はまだありません。\n\n"
                "左上の **`💡 発想する`** から、お題シャッフルのGemini回答を保存するか、AI独自提案の **`⭐ マイ案保存`** を押すとここにストックされます。"
            )
            return

        st.caption(f"保存済みマイ案：**{len(stock_cards)}件**")
        cols_n = 1 if is_mobile_opt else 2
        for row_i in range(0, len(stock_cards), cols_n):
            row_slice = stock_cards[row_i : row_i + cols_n]
            c_boxes = [st.container()] if cols_n == 1 else st.columns(2, gap="medium")
            for ci, (owner_nm, rec) in enumerate(row_slice):
                mid = str(rec.get("my_idea_id"))
                stype = str(rec.get("source_type") or "shuffle_gemini")
                st_badge = "🎲 シャッフル＋Gemini" if stype == "shuffle_gemini" else f"🤖 AI独自クリップ ({rec.get('ref_idea_id', '')})"
                prom_pid = str(rec.get("promoted_prop_id") or "").strip()
                t_snap = rec.get("topic_snapshot") or {}
                c_snap = str(rec.get("concept_snapshot") or "").strip()
                memo_s = str(rec.get("memo") or "").strip()
                g_ans = str(rec.get("gemini_answer") or "").strip()

                with c_boxes[ci]:
                    with st.container(border=True):
                        st.markdown(
                            f"""
                            <div class="card-meta-row">
                              <div class="card-chips">
                                <span class="mini-badge badge-prog">👤 {_html.escape(owner_nm)}</span>
                                <span class="mini-badge badge-sheet">{_html.escape(st_badge)}</span>
                                {"<span class='mini-badge badge-treasure'>✅ 起案済 (" + _html.escape(prom_pid) + ")</span>" if prom_pid else ""}
                              </div>
                              <span class="by-owner">{_html.escape(str(rec.get('created_at') or '')[:10])}</span>
                            </div>
                            <div style="font-size:1.0rem; font-weight:900; color:#0f172a; margin:5px 0 6px 0; line-height:1.35;">
                              {_html.escape(str(rec.get('title') or ''))}
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )
                        if t_snap:
                            snap_lines = []
                            if t_snap.get("bestseller"):
                                snap_lines.append(f"①売れ筋：{t_snap['bestseller']}")
                            if t_snap.get("past_idea"):
                                snap_lines.append(f"②過去企画：{t_snap['past_idea']}")
                            if t_snap.get("angle"):
                                snap_lines.append(f"③切り口：{t_snap['angle']}")
                            if snap_lines:
                                st.markdown(
                                    "<div style='background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; padding:7px 9px; "
                                    "margin:4px 0 8px 0; font-size:0.82rem; color:#1e293b; line-height:1.45;'>"
                                    + "<br>".join(_html.escape(x) for x in snap_lines)
                                    + "</div>",
                                    unsafe_allow_html=True,
                                )
                        elif c_snap:
                            st.markdown(
                                f"<div style='background:#f0fdf4; border:1px solid #bbf7d0; border-radius:8px; padding:7px 9px; "
                                f"margin:4px 0 8px 0; font-size:0.84rem; color:#065f46; font-weight:600;'>{_html.escape(c_snap)}</div>",
                                unsafe_allow_html=True,
                            )
                        if memo_s:
                            st.markdown(f"**📝 メモ**：{memo_s}")

                        if g_ans:
                            with st.expander(f"📄 Gemini回答を見る（{len(g_ans):,}文字）", expanded=False):
                                st.markdown(g_ans)

                        st.markdown("<div style='height:4px;'></div>", unsafe_allow_html=True)
                        if prom_pid:
                            st.button(
                                f"✅ 起案済（{prom_pid}）",
                                disabled=True,
                                use_container_width=True,
                                key=f"stk_prom_done_{mid}",
                            )
                        else:
                            if st.button(
                                "🚀 正式起案へ（起案中 1pt）",
                                type="primary",
                                use_container_width=True,
                                key=f"stk_prom_btn_{mid}",
                            ):
                                open_promote_my_idea_dialog(rec, owner_nm, items, paths)

                        with st.expander("🗑️ このマイ案を削除", expanded=False):
                            del_k = f"_stk_del_cfm_{mid}"
                            if not st.session_state.get(del_k):
                                if st.button("🗑️ マイ案一覧から削除する", use_container_width=True, key=f"stk_del_req_{mid}"):
                                    st.session_state[del_k] = True
                                    st.rerun()
                            else:
                                st.warning("このマイ案を削除しますか？（昇格済みの正式企画は消えません）")
                                d1, d2 = st.columns(2)
                                if d1.button("⚠️ 削除確定", type="primary", use_container_width=True, key=f"stk_del_yes_{mid}"):
                                    _save_rep_ai_ideas_locked(paths, owner_nm, delete_my_idea_id=mid)
                                    st.session_state.pop(del_k, None)
                                    st.toast("マイ案を削除しました")
                                    st.rerun()
                                if d2.button("キャンセル", use_container_width=True, key=f"stk_del_no_{mid}"):
                                    st.session_state.pop(del_k, None)
                                    st.rerun()
        return

    # ============================================================
    # ビューA：💡 発想する（デフォルト）
    # ============================================================
    # 上段：🎲 お題シャッフル ＆ 自由組み合わせ（自社売れ筋 × 過去企画 × 切り口）＋ Gemini回答マイ案保存
    with st.container(border=True):
        sh_h1, sh_h2 = st.columns([2.5, 1.3], vertical_alignment="center")
        sh_h1.markdown("#### 🎲 お題シャッフル ＆ 自由組み合わせ")
        if sh_h2.button("🎲 ランダムでお題をシャッフル", type="primary", use_container_width=True, key="ai_shuffle_btn"):
            st.session_state["_pcs_shuffle_seed"] = int(st.session_state.get("_pcs_shuffle_seed", 100)) + 1
            st.session_state["_pcs_pending_shuffle_apply"] = True
            st.rerun()

        # 選択候補プールを準備（①自社売れ筋TOP50 / ②過去企画・市場売れ数順 / ③発想切り口10種＋自由入力）
        bs_pool = [
            {
                "rank": int(b.get("rank") or i),
                "sku": str(b.get("sku") or ""),
                "name": strip_client_exclusive_tag(str(b.get("name") or "")),
                "category": str(b.get("category") or "生活便利"),
            }
            for i, b in enumerate((bestsellers or []), 1)
            if isinstance(b, dict) and strip_client_exclusive_tag(str(b.get("name") or ""))
        ]
        if not bs_pool:
            bs_pool = [
                {"rank": 1, "sku": "", "name": "リュック防災セット", "category": "防災セット"},
                {"rank": 2, "sku": "", "name": "災害時の緊急トイレ（防臭・抗菌）", "category": "防災トイレ"},
                {"rank": 3, "sku": "", "name": "防雨LEDセンサーライト", "category": "防災ライト"},
                {"rank": 4, "sku": "", "name": "しっぷ貼りひとりでペッタンコ", "category": "介護・安全"},
                {"rank": 5, "sku": "", "name": "耳かけ集音器", "category": "介護・安全"},
            ]

        prop_pool = sorted(
            list(items or []),
            key=lambda x: (-int(x.get("market_monthly_qty") or 0), -int(x.get("market_annual_qty") or 0), str(x.get("title") or "")),
        )
        if not prop_pool:
            prop_pool = [{
                "prop_id": "SAMPLE",
                "title": "省スペース生活便利アイテム企画",
                "category": "生活便利",
                "features_text": "日常のちょっとした不便を解消するアイデア雑貨",
                "market_monthly_qty": 0,
                "market_annual_qty": 0,
                "status": "起案中",
            }]

        angle_opts = list(IDEA_SHUFFLE_ANGLES) + [("✏️ 自由に切り口を入力...", "独自に指定した切り口・ターゲットで新商品を考える")]

        # 初回またはシャッフル押下時に、ウィジェット描画前で安全にランダムインデックスを適用
        if st.session_state.pop("_pcs_pending_shuffle_apply", False) or ("ai_sel_bs_idx" not in st.session_state):
            import random as _rnd_shuf
            _rng = _rnd_shuf.Random(int(st.session_state.setdefault("_pcs_shuffle_seed", 101)))
            st.session_state["ai_sel_bs_idx"] = _rng.randrange(min(30, len(bs_pool)))
            mkt_indices = [i for i, p in enumerate(prop_pool) if int(p.get("market_monthly_qty") or 0) > 0 or p.get("status") == "見送り"]
            st.session_state["ai_sel_pr_idx"] = _rng.choice(mkt_indices) if mkt_indices else _rng.randrange(len(prop_pool))
            st.session_state["ai_sel_ag_idx"] = _rng.randrange(len(IDEA_SHUFFLE_ANGLES))

        # 範囲ガード
        if not (0 <= int(st.session_state.get("ai_sel_bs_idx", 0)) < len(bs_pool)):
            st.session_state["ai_sel_bs_idx"] = 0
        if not (0 <= int(st.session_state.get("ai_sel_pr_idx", 0)) < len(prop_pool)):
            st.session_state["ai_sel_pr_idx"] = 0
        if not (0 <= int(st.session_state.get("ai_sel_ag_idx", 0)) < len(angle_opts)):
            st.session_state["ai_sel_ag_idx"] = 0

        st.caption("シャッフルで偶然の組み合わせを探すことも、下の①〜③プルダウンで好きな組み合わせを自分で選ぶこともできます。")

        if is_mobile_opt:
            tc1, tc2, tc3 = st.container(), st.container(), st.container()
        else:
            tc1, tc2, tc3 = st.columns(3, gap="small")

        with tc1:
            bs_idx = st.selectbox(
                "① 自社売れ筋（直近1年TOP50）",
                options=list(range(len(bs_pool))),
                format_func=lambda i: f"{bs_pool[i]['rank']}位：{bs_pool[i]['name']}",
                key="ai_sel_bs_idx",
            )
            picked_bs = bs_pool[bs_idx]
            st.info(f"**① 自社売れ筋（直近1年 {picked_bs['rank']}位）**\n\n**{picked_bs['name']}**\n\nカテゴリ：{picked_bs['category']}")

        with tc2:
            def _fmt_prop_opt(i: int) -> str:
                p_o = prop_pool[i]
                mo = int(p_o.get("market_monthly_qty") or 0)
                t_o = strip_client_exclusive_tag(str(p_o.get("title") or ""))[:24]
                return f"[月{mo:,}個] {t_o}" if mo > 0 else t_o

            pr_idx = st.selectbox(
                "② 過去企画・市場のタネ（検索選択可）",
                options=list(range(len(prop_pool))),
                format_func=_fmt_prop_opt,
                key="ai_sel_pr_idx",
            )
            picked_prop = prop_pool[pr_idx]

        with tc3:
            ag_idx = st.selectbox(
                "③ 発想の切り口（自由入力も可）",
                options=list(range(len(angle_opts))),
                format_func=lambda i: angle_opts[i][0],
                key="ai_sel_ag_idx",
            )
            sel_ag_title, sel_ag_desc = angle_opts[ag_idx]
            if ag_idx == len(angle_opts) - 1:
                custom_ag = st.text_input(
                    "独自の切り口を入力",
                    value=st.session_state.get("ai_custom_ag_txt", ""),
                    placeholder="例：一人暮らし女性向け・おしゃれくすみカラー化",
                    key="ai_custom_ag_txt",
                )
                sel_ag_title = custom_ag.strip() or "独自カスタム切り口"
                sel_ag_desc = "担当者指定の独自切り口で差別化した新商品企画にする"

        topic = build_topic_and_prompt_from_selection(picked_bs, picked_prop, sel_ag_title, sel_ag_desc)
        bs = topic["bestseller"]
        pr = topic["proposal"]
        ag = topic["angle"]

        with tc2:
            st.success(f"**② 過去企画・タネ**\n\n**{pr['title']}**\n\n{pr['market_summary']}")
        with tc3:
            st.warning(f"**③ 発想の切り口**\n\n**{ag['title']}**\n\n{ag['desc']}")

        # 何と何と何の組み合わせか一目で分かるサマリーバー
        st.markdown(
            f"""
            <div style="background:#f0fdf4; border:1px solid #86efac; border-radius:8px; padding:8px 12px;
                        margin:6px 0 8px 0; font-size:0.86rem; color:#0f172a; line-height:1.5;">
              <span style="font-weight:800; color:#065f46;">🔗 現在の組み合わせ：</span>
              <b>① {_html.escape(bs['name'])}</b>
              <span style="color:#059669; font-weight:900;"> × </span>
              <b>② {_html.escape(pr['title'])}</b>
              <span style="color:#059669; font-weight:900;"> × </span>
              <b>③ {_html.escape(ag['short'])}</b>
            </div>
            """,
            unsafe_allow_html=True,
        )

        combo_sig = abs(hash((bs["name"], pr["title"], ag["title"])))
        with st.expander("📋 この組み合わせでGeminiに相談する（ワンクリックコピー・無料）", expanded=True):
            _render_oneclick_copy_box(
                topic["prompt"],
                button_label="📋 この組み合わせのGemini相談文をワンクリックコピー",
                height=190,
                key=f"shuf_prompt_cp_{combo_sig}",
            )

        with st.expander(f"📝 このお題のGemini回答をマイ案へ保存（保存先：{active_rep}）", expanded=False):
            st.caption(
                f"👤 保存先マイ案：**[{_rep_dept_tag(active_rep)}] {active_rep}**（右上のプルダウンから別担当へ切替可 ／ 最大{REP_AI_IDEA_GEMINI_MAX_CHARS:,}文字）\n\n"
                "※上の①〜③の組み合わせを変更すると入力中の内容はリセットされます。"
            )
            with st.form(key=f"shuf_save_form_{combo_sig}", clear_on_submit=True):
                def_shuf_title = topic["default_idea_title"]
                s_title = st.text_input("アイデア名（①売れ筋 × ②過去企画 × ③切り口・編集可）", value=def_shuf_title)
                s_ans = st.text_area("Geminiの回答をここに貼り付け", placeholder="Geminiから返ってきた面白い新商品案をそのままコピペ...", height=140)
                s_memo = st.text_input("ひとことメモ（狙う得意先・進めたい理由など）", placeholder="例：〇〇生協の夏企画に提案したい")
                submitted = st.form_submit_button(f"💾 {active_rep} のマイ案へ保存", type="primary", use_container_width=True)
            if submitted:
                if not s_title.strip() and not s_ans.strip():
                    st.warning("アイデア名またはGeminiの回答を入力してから保存してください。")
                else:
                    save_res = _save_rep_ai_ideas_locked(
                        paths,
                        active_rep,
                        add_entry={
                            "source_type": "shuffle_gemini",
                            "ref_idea_id": "",
                            "title": s_title.strip() or def_shuf_title,
                            "memo": s_memo.strip(),
                            "topic_snapshot": {
                                "bestseller": f"{bs['name']}（直近1年 {bs['rank']}位）",
                                "past_idea": f"{pr['title']}（{pr['market_summary']}）",
                                "angle": ag["title"],
                            },
                            "gemini_answer": s_ans.strip(),
                        },
                    )
                    if save_res.get("trimmed"):
                        st.toast(f"『{active_rep}』のマイ案へ保存しました（6,000文字を超えた分は自動トリムしました）")
                    else:
                        st.toast(f"『{active_rep}』のマイ案ストックへ保存しました！")
                    st.rerun()

    st.divider()

    # 下段：🤖 AI独自の新商品提案コーナー（ai_generated_ideas.json）
    st.markdown("#### 🤖 AI独自の新商品提案（自社売れ筋 × 過去企画 × 市場トレンド）")
    raw_ideas = _load_json_file(paths["ai_ideas"], [])
    ideas = [x for x in raw_ideas if isinstance(x, dict) and x.get("idea_id") and x.get("title")] if isinstance(raw_ideas, list) else []

    if not ideas:
        st.info(
            "まだ `ai_generated_ideas.json` に提案が登録されていません。\n\n"
            "上の **🎲 お題シャッフル** からすぐ発想できるほか、会社PCで "
            "`python scripts/extract_proposals_batch.py --export-idea-seed ...` を実行して生成したAI提案JSONを配置すると、ここに一覧カードが並びます。"
        )
        return

    cats = ["すべて"] + sorted({str(x.get("category") or "生活便利") for x in ideas})
    if st.session_state.get("ai_idea_cat_pill") not in cats:
        st.session_state["ai_idea_cat_pill"] = "すべて"

    cf1, cf2 = st.columns([2.6, 1.2], vertical_alignment="bottom")
    with cf1:
        picked_cat = st.pills("カテゴリ絞り込み", options=cats, selection_mode="single", key="ai_idea_cat_pill")
        eff_cat = picked_cat if picked_cat in cats else "すべて"
    with cf2:
        idea_sort = st.selectbox("並び順", ["👍 面白い！が多い順", "✨ おすすめ順（番号順）"], label_visibility="collapsed", key="ai_idea_sort")

    shown = [x for x in ideas if eff_cat == "すべて" or str(x.get("category") or "生活便利") == eff_cat]
    if idea_sort == "👍 面白い！が多い順":
        shown.sort(key=lambda x: (-len(x.get("likes") or []), str(x.get("idea_id") or "")))
    else:
        shown.sort(key=lambda x: str(x.get("idea_id") or ""))

    st.caption(f"表示中：**{len(shown)}案**（操作中：**{active_rep}** ｜ 👍 面白い！・⭐ マイ案保存・コメントは同時編集安全）")

    cols_n = 1 if is_mobile_opt else 2
    for row_i in range(0, len(shown), cols_n):
        row_cards = shown[row_i : row_i + cols_n]
        cols_box = [st.container()] if cols_n == 1 else st.columns(2, gap="medium")
        for c_i, idea in enumerate(row_cards):
            iid = str(idea.get("idea_id"))
            likes_l = list(idea.get("likes") or [])
            liked_me = active_rep in likes_l
            clipped_me = iid in my_clipped_ref_ids
            cmts_l = list(idea.get("comments") or [])
            chs_l = list(idea.get("channels") or [])
            basis = str(idea.get("basis") or "")
            target_s = str(idea.get("target") or "")
            why_us = str(idea.get("why_our_company") or "")
            pitch_s = str(idea.get("concept") or "")
            specs_l = list(idea.get("key_specs") or [])

            ch_badges = "".join(f"<span class='mini-badge badge-sheet'>{_html.escape(str(c))}</span>" for c in chs_l)
            with cols_box[c_i]:
                with st.container(border=True):
                    st.markdown(
                        f"""
                        <div class="card-meta-row">
                          <div class="card-chips">
                            <span class="mini-badge badge-prog">{_html.escape(iid)}</span>
                            <span class="mini-badge badge-treasure">{_html.escape(str(idea.get('category') or '生活便利'))}</span>
                            {ch_badges}
                          </div>
                        </div>
                        <div style="font-size:1.0rem; font-weight:900; color:#0f172a; margin:4px 0 4px 0; line-height:1.35;">
                          {_html.escape(str(idea.get('title') or ''))}
                        </div>
                        <div style="font-size:0.82rem; color:#065f46; font-weight:700; margin-bottom:6px;">
                          {_html.escape(pitch_s)}
                        </div>
                        """,
                        unsafe_allow_html=True,
                    )
                    if basis:
                        st.markdown(f"**🔗 着想の根拠**：{basis}")
                    if target_s:
                        st.markdown(f"**🎯 狙うターゲット**：{target_s}")
                    if why_us:
                        st.markdown(f"**🏆 なぜ自社で売れるか**：{why_us}")
                    if specs_l:
                        spec_items_html = "".join(
                            f"<div style='margin:2px 0;'>・{_html.escape(str(s))}</div>"
                            for s in specs_l[:3]
                        )
                        st.markdown(
                            f"""
                            <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px; padding:9px 11px;
                                        margin:8px 0 12px 0; font-size:0.84rem; color:#1e293b; line-height:1.55; font-weight:500;">
                              {spec_items_html}
                            </div>
                            """,
                            unsafe_allow_html=True,
                        )

                    ab1, ab2 = st.columns([1.05, 1.15], vertical_alignment="center")
                    if ab1.button(
                        f"👍 面白い！済 ({len(likes_l)})" if liked_me else f"👍 面白い！ ({len(likes_l)})",
                        type="primary" if liked_me else "secondary",
                        use_container_width=True,
                        key=f"ai_like_{iid}",
                    ):
                        _save_ai_idea_interaction(paths, iid, toggle_like_user=active_rep)
                        st.rerun()

                    if clipped_me:
                        ab2.button(
                            f"✅ {active_rep}へ保存済",
                            disabled=True,
                            use_container_width=True,
                            key=f"ai_clip_done_{iid}",
                        )
                    else:
                        if ab2.button(
                            "⭐ マイ案保存",
                            use_container_width=True,
                            key=f"ai_clip_btn_{iid}",
                        ):
                            _save_rep_ai_ideas_locked(
                                paths,
                                active_rep,
                                add_entry={
                                    "source_type": "ai_clip",
                                    "ref_idea_id": iid,
                                    "title": str(idea.get("title") or ""),
                                    "concept_snapshot": pitch_s,
                                    "memo": f"【着想】{basis[:160]}" if basis else "",
                                },
                            )
                            st.toast(f"『{idea.get('title', '')[:18]}』を {active_rep} のマイ案へ保存しました！")
                            st.rerun()

                    st.markdown(
                        f"<div style='font-size:0.82rem; font-weight:700; color:#334155; margin:4px 0 4px 0;'>💬 社内コメント {len(cmts_l)}件</div>",
                        unsafe_allow_html=True,
                    )

                    with st.expander(f"💬 コメント({len(cmts_l)}) ／ 🧪 Geminiで深掘りコピー", expanded=False):
                        for cm in cmts_l[-5:]:
                            if isinstance(cm, dict):
                                st.caption(f"・**{cm.get('user','')}**（{cm.get('at','')}）：{cm.get('text','')}")
                        ic1, ic2 = st.columns([2.6, 0.9], vertical_alignment="bottom")
                        new_ic = ic1.text_input("ブレストメモ", placeholder="これ膨らませよう・〇〇生協に合いそう等...", label_visibility="collapsed", key=f"ai_cmt_in_{iid}")
                        if ic2.button("投稿", use_container_width=True, key=f"ai_cmt_btn_{iid}"):
                            if new_ic.strip():
                                _save_ai_idea_interaction(paths, iid, append_comment={"user": active_rep, "text": new_ic.strip()})
                                st.toast("ブレストコメントを保存しました！")
                                st.rerun()
                        deep_prompt = (
                            f"以下の自社オリジナル新商品案について、企画書に落とし込むための【具体的な商品仕様・差別化ポイント3点・初回テスト販売の進め方】を提案してください。\n\n"
                            f"【新商品案】{idea.get('title', '')}\n"
                            f"【コンセプト】{pitch_s}\n"
                            f"【着想の根拠】{basis}\n"
                            f"【狙うターゲット・販路】{target_s}（{'・'.join(chs_l)}）\n"
                            f"【自社の勝ち筋】{why_us}"
                        )
                        st.caption("🧪 この案をさらに深掘りする（右上コピーアイコン→Geminiへ貼付）")
                        st.code(deep_prompt, language=None)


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
            f"✦ {_html.escape(format_customer_honorific(cust_name))} ｜ {_html.escape(active_rep)} の企画提案カタログ（商談モード・社外秘物理遮断）</div>",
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
    get_company_bestsellers_top50=None,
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
    elif nav_mode == "ideas":
        bs_list: list[dict[str, Any]] = []
        if callable(get_company_bestsellers_top50):
            try:
                bs_list = list(get_company_bestsellers_top50() or [])
            except Exception:
                bs_list = []
        if not bs_list:
            loaded_bs = _load_json_file(paths["bestsellers"], [])
            if isinstance(loaded_bs, list):
                bs_list = loaded_bs
        render_ai_ideation_mode(items, paths, bs_list)
    else:
        render_gallery_and_tray(items, rep_raw, sent_history, list_thumbs_dir, paths, active_company, oem_sets_for_bridge)
