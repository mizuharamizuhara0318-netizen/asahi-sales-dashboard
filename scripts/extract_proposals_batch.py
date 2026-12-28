# -*- coding: utf-8 -*-
"""
企画書Excel 完全無料抽出＆カタログ生成バッチ（--mode local 標準）
========================================================================
- Gemini API 課金ゼロ：純粋Python抽出＋ルールベース整形（--mode local）で全380件対応
- 複数シート対応：可視かつ社外秘シート名以外の全シートをシート単位IDで出力
- 画像外出し：thumb_b64 直埋めを完全廃止し、個別JPEG（420px / 1200px）＋2本ZIPを自動生成
- 磨き込み口：--export-polish（30件単位JSON出力） / --import-polish（検閲付き安全反映）
- 空ファイル仕込み：--init-empty-drive-files（空JSON 3本＋22バイト有効空ZIP 2本）
"""
from __future__ import annotations

import argparse
import csv
import html as _html
import io
import json
import os
import re
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any

# プロジェクトルートを sys.path へ追加
_ROOT = Path(__file__).resolve().parent.parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

import openpyxl
from PIL import Image

from core.proposal_catalog_core import (
    analyze_market_seasonality,
    atomic_write_json,
    build_company_bestsellers_top50_from_df,
    build_empty_valid_zip_bytes,
    calc_bytes_md5,
    convert_image_to_clean_jpeg,
    extract_and_mask_worksheet,
    extract_drawing_texts_from_xlsx,
    extract_sellersprite_market_data,
    find_secret_hits,
    is_non_proposal_sheet_or_title,
    is_valid_proposal_source,
    iter_target_proposal_sheets,
    make_proposal_sheet_key,
    make_sheet_join_key,
    normalize_rel_path,
    post_redact_ai_output,
    rule_based_polish_fields,
    sanitize_text_for_ai_prompt,
    strip_client_exclusive_tag,
    write_empty_drive_init_files,
)

DEFAULT_INPUT_DIR = r"G:\マイドライブ\売上ダッシュボード\商品提案"
DEFAULT_OUTPUT_DIR = str(_ROOT / "_backups" / "proposal_studio_test_20261228")

SKIP_FOLDER_KEYWORDS = ("没", "ボツ", "botu", "_backup", "archive", "旧版")


def is_target_proposal_excel(rel_path: str) -> bool:
    """既存 views/proposals_view.py と完全同一の厳密ルールで本来の商品提案 .xlsx のみ抽出する。"""
    norm = rel_path.replace("\\", "/")
    bn = os.path.basename(norm)
    if not bn.lower().endswith(".xlsx"):
        return False
    parts = [p.lower() for p in norm.split("/")]
    for p in parts[:-1]:
        if any(kw in p for kw in SKIP_FOLDER_KEYWORDS):
            return False
    return is_valid_proposal_source(norm, bn)


def collect_excel_files(input_dir: Path, limit: int = 0) -> list[tuple[Path, str]]:
    """更新日時が新しい順に商品提案Excelを収集する。"""
    found: list[tuple[float, Path, str]] = []
    if not input_dir.is_dir():
        return []
    for root, dirs, files in os.walk(input_dir):
        dirs[:] = [d for d in dirs if not any(kw in d.lower() for kw in SKIP_FOLDER_KEYWORDS) and not d.startswith(".")]
        for fn in files:
            full_p = Path(root) / fn
            try:
                rel_p = str(full_p.relative_to(input_dir)).replace("\\", "/")
            except ValueError:
                rel_p = fn
            if not is_target_proposal_excel(rel_p):
                continue
            try:
                mt = full_p.stat().st_mtime
            except OSError:
                mt = 0.0
            found.append((mt, full_p, rel_p))
    found.sort(key=lambda x: x[0], reverse=True)
    if limit and limit > 0:
        found = found[:limit]
    return [(p, rel) for _, p, rel in found]


def save_sheet_image_candidates(
    ws,
    proposal_id: str,
    thumbs_dir: Path,
    max_candidates: int = 3,
) -> tuple[list[dict[str, Any]], list[str]]:
    """
    シート内画像からアスペクト比ガード付き上位3枚を個別JPEG（420px一覧用＋1200px出力用）で外出し保存。
    JSONには相対パスとサイズのみ返す（thumb_b64 は絶対に入れない）。
    """
    thumbs_dir.mkdir(parents=True, exist_ok=True)
    raw_candidates: list[tuple[int, int, int, bytes]] = []
    skip_logs: list[str] = []

    for idx_raw, img_obj in enumerate(getattr(ws, "_images", [])):
        try:
            raw_b = img_obj._data()
            im = Image.open(io.BytesIO(raw_b))
            w, h = im.size
            if w < 80 or h < 80:
                skip_logs.append(f"img#{idx_raw}: 極小画像スキップ ({w}x{h})")
                continue
            aspect = w / max(h, 1)
            if not (0.28 <= aspect <= 3.5):
                skip_logs.append(f"img#{idx_raw}: 帯/枠線アスペクト比スキップ ({w}x{h}, r={aspect:.2f})")
                continue
            raw_candidates.append((w * h, w, h, raw_b))
        except Exception as exc:
            skip_logs.append(f"img#{idx_raw}: 非対応画像スキップ ({type(exc).__name__})")
            continue

    raw_candidates.sort(key=lambda x: x[0], reverse=True)
    saved: list[dict[str, Any]] = []
    for idx, (_area, w, h, raw_b) in enumerate(raw_candidates[:max_candidates]):
        list_name = f"{proposal_id}_{idx}_list.jpg"
        out_name = f"{proposal_id}_{idx}_out.jpg"
        try:
            list_bytes, orig_w, orig_h = convert_image_to_clean_jpeg(raw_b, max_width=420, quality=78)
            out_bytes, _, _ = convert_image_to_clean_jpeg(raw_b, max_width=1200, quality=82)
            (thumbs_dir / list_name).write_bytes(list_bytes)
            (thumbs_dir / out_name).write_bytes(out_bytes)
            saved.append({
                "index": idx,
                "orig_w": orig_w,
                "orig_h": orig_h,
                "list_jpg_rel": f"proposal_thumbs/{list_name}",
                "out_jpg_rel": f"proposal_thumbs/{out_name}",
                "list_bytes": len(list_bytes),
                "out_bytes": len(out_bytes),
                "adopted": idx == 0,
            })
        except Exception as exc:
            skip_logs.append(f"cand#{idx}: JPEG変換失敗 ({type(exc).__name__})")
            continue
    return saved, skip_logs


def build_two_thumb_zips(catalog: dict[str, dict[str, Any]], output_dir: Path) -> tuple[Path, Path]:
    """
    採用1枚（adopted=True）のみを詰めた2本ZIPを自動生成する：
      - proposal_thumbs_list.zip (420px 一覧用)
      - proposal_thumbs_out.zip  (1200px 出力用)
    画像0枚でも必ず22バイトの有効ZIPとして生成する。
    """
    list_zip = output_dir / "proposal_thumbs_list.zip"
    out_zip = output_dir / "proposal_thumbs_out.zip"

    list_added = 0
    out_added = 0
    with zipfile.ZipFile(list_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf_l, \
         zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf_o:
        seen_l: set[str] = set()
        seen_o: set[str] = set()
        for rec in catalog.values():
            if not isinstance(rec, dict):
                continue
            imgs = rec.get("img_candidates") or []
            adopted = next((c for c in imgs if isinstance(c, dict) and c.get("adopted")), None) or (imgs[0] if imgs else None)
            if not isinstance(adopted, dict):
                continue
            for rel_k, zf, seen, counter_flag in (
                ("list_jpg_rel", zf_l, seen_l, "l"),
                ("out_jpg_rel", zf_o, seen_o, "o"),
            ):
                rel_v = str(adopted.get(rel_k) or "").strip()
                if not rel_v:
                    continue
                fp = output_dir / rel_v
                if fp.is_file():
                    arc_nm = os.path.basename(rel_v)
                    if arc_nm not in seen:
                        zf.write(fp, arcname=arc_nm)
                        seen.add(arc_nm)
                        if counter_flag == "l":
                            list_added += 1
                        else:
                            out_added += 1

    if list_added == 0:
        list_zip.write_bytes(build_empty_valid_zip_bytes())
    if out_added == 0:
        out_zip.write_bytes(build_empty_valid_zip_bytes())
    return list_zip, out_zip


def _guess_proposer_from_relpath(rel_path: str) -> str:
    parts = rel_path.replace("\\", "/").split("/")
    for p in parts:
        for nm in ("水原", "佐藤", "鈴木", "高橋", "田中", "伊藤", "渡辺", "山本", "中村", "小林"):
            if nm in p:
                return nm
    return ""


def process_single_excel_file(
    full_path: Path,
    rel_path: str,
    output_dir: Path,
    existing_catalog: dict[str, dict[str, Any]],
    force: bool = False,
) -> tuple[list[dict[str, Any]], int]:
    """1つのExcelから可視・非社外秘シートすべてをシート単位レコードへ抽出する。"""
    t0 = time.perf_counter()
    raw_bytes = full_path.read_bytes()
    file_md5 = calc_bytes_md5(raw_bytes)
    thumbs_dir = output_dir / "proposal_thumbs"

    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    try:
        target_sheets, skipped_sheets = iter_target_proposal_sheets(wb)
        tb_clean, tb_masked = extract_drawing_texts_from_xlsx(raw_bytes)
        records_out: list[dict[str, Any]] = []
        skipped_cache_cnt = 0

        for ws in target_sheets:
            sh_nm = str(ws.title or "").strip()
            pid = make_proposal_sheet_key(rel_path, sh_nm)
            join_key = make_sheet_join_key(rel_path, sh_nm)
            prev = existing_catalog.get(pid)

            # source_hash 一致かつ 自動OK なら差分スキップ（manual_overrides / lock_all 保護）
            if (
                not force
                and isinstance(prev, dict)
                and prev.get("source_hash") == file_md5
                and prev.get("status") == "自動OK"
            ):
                records_out.append(prev)
                skipped_cache_cnt += 1
                continue

            ext_res = extract_and_mask_worksheet(ws)
            clean_lines = list(ext_res["clean_lines"])
            if tb_clean:
                clean_lines.extend(tb_clean)
            clean_text = "\n".join(clean_lines)

            masked_logs = list(ext_res["masked_logs"]) + list(tb_masked)
            protected_logs = list(ext_res["protected_logs"])
            needs_review_logs = list(ext_res["needs_review_logs"])

            img_cands, img_skip_logs = save_sheet_image_candidates(ws, pid, thumbs_dir, max_candidates=3)
            market_data = extract_sellersprite_market_data(ws)
            ai_fields, post_hits = rule_based_polish_fields(rel_path, sh_nm, clean_lines)

            reasons: list[str] = []
            if not img_cands:
                reasons.append("有効画像なし（WMFのみ/未貼付）")
            if post_hits:
                reasons.append(f"後検閲ヒット: {','.join(post_hits)}")
            if len(needs_review_logs) >= 5:
                reasons.append(f"残存数値要確認が多い({len(needs_review_logs)}件)")
            if not clean_lines:
                reasons.append("抽出テキストが空")

            status = "要手動確認" if reasons else "自動OK"

            # 既存の手動修正層（manual_overrides / lock_all）は絶対に上書きしない
            prev_overrides = dict(prev.get("manual_overrides") or {}) if isinstance(prev, dict) else {}
            prev_lock = bool(prev.get("lock_all", False)) if isinstance(prev, dict) else False
            if prev_lock and isinstance(prev, dict) and isinstance(prev.get("ai_fields"), dict):
                ai_fields = dict(prev["ai_fields"])

            elapsed_ms = int(round((time.perf_counter() - t0) * 1000))
            rec = {
                "proposal_id": pid,
                "join_key": join_key,
                "source_file": rel_path,
                "sheet_name": sh_nm,
                "source_hash": file_md5,
                "proposer": _guess_proposer_from_relpath(rel_path),
                "sheet_logs": [f"採用: {sh_nm}"] + [f"スキップ: {s}" for s in skipped_sheets],
                "masked_logs": masked_logs,
                "protected_logs": protected_logs,
                "needs_review_logs": needs_review_logs,
                "img_candidates": img_cands,
                "img_skip_logs": img_skip_logs,
                "textbox_count": len(tb_clean) + len(tb_masked),
                "ai_prompt_clean_text": clean_text,
                "ai_fields": ai_fields,
                "market_data": market_data,
                "manual_overrides": prev_overrides,
                "lock_all": prev_lock,
                "post_redact_hits": post_hits,
                "manual_check_reasons": reasons,
                "status": status,
                "mode": "local",
                "elapsed_ms": elapsed_ms,
                "processed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
            records_out.append(rec)

        return records_out, skipped_cache_cnt
    finally:
        try:
            wb.close()
        except Exception:
            pass


def write_manual_check_csv(catalog: dict[str, dict[str, Any]], csv_path: Path) -> int:
    rows = []
    for rec in catalog.values():
        if not isinstance(rec, dict):
            continue
        if rec.get("status") != "自動OK" or rec.get("needs_review_logs"):
            rows.append({
                "proposal_id": rec.get("proposal_id", ""),
                "source_file": rec.get("source_file", ""),
                "sheet_name": rec.get("sheet_name", ""),
                "status": rec.get("status", ""),
                "img_count": len(rec.get("img_candidates") or []),
                "masked_count": len(rec.get("masked_logs") or []),
                "needs_review_count": len(rec.get("needs_review_logs") or []),
                "reasons": " / ".join(rec.get("manual_check_reasons") or []),
            })
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(
            f,
            fieldnames=["proposal_id", "source_file", "sheet_name", "status", "img_count", "masked_count", "needs_review_count", "reasons"],
        )
        w.writeheader()
        w.writerows(rows)
    return len(rows)


def write_extract_test_report_html(catalog: dict[str, dict[str, Any]], output_dir: Path) -> Path:
    """1分目視用HTMLレポート（市松背景での画像3候補比較・赤マスク/青保護/黄残存数値ログ・ルール整形結果）。"""
    esc = _html.escape
    recs = list(catalog.values())
    ok_n = sum(1 for r in recs if r.get("status") == "自動OK")
    warn_n = len(recs) - ok_n
    mask_n = sum(len(r.get("masked_logs") or []) for r in recs)
    img_n = sum(len(r.get("img_candidates") or []) for r in recs)

    cards: list[str] = []
    for r in recs:
        st_str = r.get("status", "")
        b_cls = "ok" if st_str == "自動OK" else "warn"
        imgs_html = []
        for ic in (r.get("img_candidates") or [])[:3]:
            rel_img = str(ic.get("list_jpg_rel") or "")
            mark = "⭐ 採用" if ic.get("adopted") else f"候補{int(ic.get('index', 0)) + 1}"
            imgs_html.append(
                f"<div class='img-box'>"
                f"<div class='checker'><img src='{esc(rel_img)}' alt='thumb' /></div>"
                f"<div class='img-cap'>{mark} ({ic.get('orig_w', 0)}x{ic.get('orig_h', 0)})</div>"
                f"</div>"
            )
        if not imgs_html:
            imgs_html.append("<div class='no-img'>画像候補なし</div>")

        ai_f = r.get("ai_fields") or {}
        m_li = "".join(f"<li class='red'>{esc(str(x))}</li>" for x in (r.get("masked_logs") or [])[:15])
        p_li = "".join(f"<li class='blue'>{esc(str(x))}</li>" for x in (r.get("protected_logs") or [])[:10])
        y_li = "".join(f"<li class='yellow'>{esc(str(x))}</li>" for x in (r.get("needs_review_logs") or [])[:15])
        reasons_s = " ／ ".join(r.get("manual_check_reasons") or [])
        sheets_s = " ｜ ".join(r.get("sheet_logs") or [])

        cards.append(
            f"""
            <article class="card {b_cls}">
              <div class="head">
                <span class="badge {b_cls}">{esc(st_str)}</span>
                <strong>{esc(str(ai_f.get('title') or ''))}</strong>
                <span class="meta">ID: {esc(str(r.get('proposal_id','')))} ｜ シート: {esc(str(r.get('sheet_name','')))}</span>
              </div>
              <div class="path">📂 {esc(str(r.get('source_file','')))}</div>
              <div class="sheets">📑 {esc(sheets_s)}</div>
              {f"<div class='reason'>⚠️ {esc(reasons_s)}</div>" if reasons_s else ""}
              <div class="imgs">{"".join(imgs_html)}</div>
              <div class="ai-box">
                <div><b>カテゴリ：</b>{esc(str(ai_f.get('category','')))} ／ <b>参考上代：</b>{esc(str(ai_f.get('msrp') or '未明記'))} ／ <b>販路：</b>{esc(', '.join(ai_f.get('channels') or []))}</div>
                <div><b>汎用キャッチ：</b>{esc(str(ai_f.get('catch_default','')))}</div>
              </div>
              <div class="logs">
                <div><b>🔴 マスク ({len(r.get('masked_logs') or [])})</b><ul>{m_li or '<li>なし</li>'}</ul></div>
                <div><b>🔵 保護 ({len(r.get('protected_logs') or [])})</b><ul>{p_li or '<li>なし</li>'}</ul></div>
                <div><b>🟡 残存要確認 ({len(r.get('needs_review_logs') or [])})</b><ul>{y_li or '<li>なし</li>'}</ul></div>
              </div>
            </article>
            """
        )

    html_out = f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8" />
<title>企画書ローカル抽出テストレポート（{len(recs)}シート）</title>
<style>
  body {{ font-family: "Yu Gothic UI", "Meiryo", sans-serif; background: #f8fafc; color: #0f172a; margin: 0; padding: 20px; }}
  .summary {{ background: #0f172a; color: #fff; border-radius: 12px; padding: 16px 20px; margin-bottom: 18px; display: flex; gap: 20px; flex-wrap: wrap; }}
  .card {{ background: #fff; border: 1px solid #cbd5e1; border-radius: 12px; padding: 14px 16px; margin-bottom: 14px; }}
  .card.warn {{ border-left: 5px solid #f59e0b; }}
  .card.ok {{ border-left: 5px solid #10b981; }}
  .head {{ display: flex; gap: 10px; align-items: center; flex-wrap: wrap; margin-bottom: 4px; }}
  .badge {{ font-size: 12px; font-weight: 800; padding: 2px 9px; border-radius: 999px; }}
  .badge.ok {{ background: #dcfce7; color: #166534; }}
  .badge.warn {{ background: #fef3c7; color: #92400e; }}
  .meta, .path, .sheets {{ font-size: 12px; color: #475569; margin-bottom: 4px; }}
  .reason {{ background: #fffbeb; color: #92400e; padding: 6px 10px; border-radius: 6px; font-size: 12px; font-weight: 700; margin: 6px 0; }}
  .imgs {{ display: flex; gap: 10px; flex-wrap: wrap; margin: 8px 0; }}
  .img-box {{ width: 210px; }}
  .checker {{ background-image: linear-gradient(45deg,#e2e8f0 25%,transparent 25%),linear-gradient(-45deg,#e2e8f0 25%,transparent 25%),linear-gradient(45deg,transparent 75%,#e2e8f0 75%),linear-gradient(-45deg,transparent 75%,#e2e8f0 75%); background-size: 14px 14px; background-position: 0 0,0 7px,7px -7px,-7px 0; border: 1px solid #cbd5e1; border-radius: 8px; padding: 6px; text-align: center; }}
  .checker img {{ max-width: 100%; max-height: 150px; object-fit: contain; }}
  .img-cap {{ font-size: 11px; color: #475569; text-align: center; margin-top: 3px; }}
  .no-img {{ background: #f1f5f9; border: 1px dashed #cbd5e1; padding: 18px 24px; border-radius: 8px; color: #64748b; font-size: 12px; }}
  .ai-box {{ background: #f0fdf4; border: 1px solid #bbf7d0; border-radius: 8px; padding: 8px 10px; font-size: 12px; margin: 8px 0; }}
  .logs {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; font-size: 11px; }}
  .logs ul {{ margin: 4px 0 0 0; padding-left: 16px; max-height: 140px; overflow-y: auto; }}
  .red {{ color: #b91c1c; }}
  .blue {{ color: #1d4ed8; }}
  .yellow {{ color: #a16207; background: #fef9c3; }}
</style>
</head>
<body>
  <div class="summary">
    <div><strong>📊 企画書完全無料ローカル抽出レポート（--mode local）</strong></div>
    <div>総シート数：{len(recs)}</div>
    <div>✅ 自動OK：{ok_n}</div>
    <div>⚠️ 要手動確認：{warn_n}</div>
    <div>🔴 原価系マスク：{mask_n}箇所</div>
    <div>🖼️ 抽出画像：{img_n}枚</div>
  </div>
  {"".join(cards)}
</body>
</html>"""
    report_path = output_dir / "extract_test_report.html"
    report_path.write_text(html_out, encoding="utf-8")
    return report_path


def export_polish_batches(catalog_json_path: Path, export_dir: Path, batch_size: int = 30) -> list[str]:
    """
    アンチグラビティ定額枠で3販路キャッチへ磨くための30件単位クリーンJSONを書き出す。
    原価・社外秘は一切含めず、マスク済テキストと基本枠のみ出力する。
    """
    if not catalog_json_path.is_file():
        return []
    catalog = json.loads(catalog_json_path.read_text(encoding="utf-8"))
    export_dir.mkdir(parents=True, exist_ok=True)
    items = []
    for pid, rec in catalog.items():
        if not isinstance(rec, dict) or rec.get("lock_all"):
            continue
        items.append({
            "proposal_id": pid,
            "source_file": rec.get("source_file", ""),
            "sheet_name": rec.get("sheet_name", ""),
            "clean_text": str(rec.get("ai_prompt_clean_text") or "")[:1200],
            "current_ai_fields": rec.get("ai_fields") or {},
        })
    written: list[str] = []
    step = max(1, int(batch_size))
    for i in range(0, len(items), step):
        chunk = items[i : i + step]
        out_p = export_dir / f"polish_batch_{(i // step) + 1:03d}.json"
        atomic_write_json(out_p, {"batch_no": (i // step) + 1, "count": len(chunk), "items": chunk})
        written.append(str(out_p))
    return written


def import_polished_batch(catalog_json_path: Path, polish_json_path: Path) -> dict[str, int]:
    """磨いたJSONをサンドイッチ後検閲付きで proposal_ai_catalog.json へ安全取り込みする。"""
    catalog = json.loads(catalog_json_path.read_text(encoding="utf-8")) if catalog_json_path.is_file() else {}
    payload = json.loads(polish_json_path.read_text(encoding="utf-8"))
    entries = payload.get("items", payload) if isinstance(payload, dict) else payload
    updated = 0
    flagged = 0
    skipped_locked = 0

    for ent in (entries if isinstance(entries, list) else []):
        if not isinstance(ent, dict):
            continue
        pid = str(ent.get("proposal_id") or "").strip()
        new_fields = ent.get("ai_fields") or ent.get("polished_fields")
        if not pid or pid not in catalog or not isinstance(new_fields, dict):
            continue
        rec = catalog[pid]
        if rec.get("lock_all"):
            skipped_locked += 1
            continue
        hits = post_redact_ai_output(new_fields)
        if hits:
            rec["post_redact_hits"] = hits
            rec["status"] = "要手動確認"
            reasons = list(rec.get("manual_check_reasons") or [])
            reasons.append(f"polish取り込み後検閲ヒット: {','.join(hits)}")
            rec["manual_check_reasons"] = sorted(set(reasons))
            flagged += 1
            continue
        cur_ai = dict(rec.get("ai_fields") or {})
        cur_ai.update(new_fields)
        rec["ai_fields"] = cur_ai
        rec["polished_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        updated += 1

    atomic_write_json(catalog_json_path, catalog)
    return {"updated": updated, "flagged": flagged, "skipped_locked": skipped_locked}


def run_batch(
    input_dir: Path,
    output_dir: Path,
    limit: int = 0,
    force: bool = False,
) -> dict[str, Any]:
    t_start = time.perf_counter()
    output_dir.mkdir(parents=True, exist_ok=True)
    catalog_path = output_dir / "proposal_ai_catalog.json"

    existing: dict[str, dict[str, Any]] = {}
    if catalog_path.is_file():
        try:
            loaded = json.loads(catalog_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                existing = loaded
        except Exception:
            existing = {}

    excel_files = collect_excel_files(input_dir, limit=limit)
    catalog = dict(existing)
    processed_sheets = 0
    skipped_cached = 0
    errors: list[str] = []

    for idx_f, (full_p, rel_p) in enumerate(excel_files, 1):
        try:
            recs, sk_c = process_single_excel_file(full_p, rel_p, output_dir, existing, force=force)
            skipped_cached += sk_c
            for r in recs:
                catalog[r["proposal_id"]] = r
                processed_sheets += 1
        except Exception as exc:
            errors.append(f"{rel_p}: {type(exc).__name__}: {exc}")
        # 10ファイルごとに中間アトミック保存（途中中断しても即再開可能）
        if idx_f % 10 == 0:
            atomic_write_json(catalog_path, catalog)

    atomic_write_json(catalog_path, catalog)
    list_zip, out_zip = build_two_thumb_zips(catalog, output_dir)
    report_html = write_extract_test_report_html(catalog, output_dir)
    manual_csv = output_dir / "manual_check_list.csv"
    manual_cnt = write_manual_check_csv(catalog, manual_csv)

    ok_cnt = sum(1 for r in catalog.values() if isinstance(r, dict) and r.get("status") == "自動OK")
    warn_cnt = len(catalog) - ok_cnt
    masked_total = sum(len(r.get("masked_logs") or []) for r in catalog.values() if isinstance(r, dict))
    img_total = sum(len(r.get("img_candidates") or []) for r in catalog.values() if isinstance(r, dict))

    return {
        "mode": "local",
        "files_scanned": len(excel_files),
        "sheets_total": len(catalog),
        "sheets_processed": processed_sheets,
        "sheets_skipped_cached": skipped_cached,
        "ok_count": ok_cnt,
        "warn_count": warn_cnt,
        "masked_total": masked_total,
        "img_total": img_total,
        "manual_csv_rows": manual_cnt,
        "catalog_kb": round(catalog_path.stat().st_size / 1024, 1),
        "list_zip_kb": round(list_zip.stat().st_size / 1024, 1),
        "out_zip_kb": round(out_zip.stat().st_size / 1024, 1),
        "report_html": str(report_html),
        "manual_csv": str(manual_csv),
        "catalog_json": str(catalog_path),
        "errors": errors,
        "elapsed_sec": round(time.perf_counter() - t_start, 2),
    }


def _is_archive_year_or_rejected_excel(rel_path: str, include_archive_years: bool = False, include_rejected: bool = False) -> tuple[bool, bool]:
    """
    2024年以前の過去年フォルダ・没/ボツフォルダを --export-idea-seed 用に安全判定する。
    戻り値: (対象か, is_rejectedフラグ)
    """
    norm = rel_path.replace("\\", "/").strip("/")
    bn = os.path.basename(norm)
    if not bn.lower().endswith(".xlsx") or bn.startswith("~$") or bn.startswith("."):
        return False, False
    if is_non_proposal_sheet_or_title(os.path.splitext(bn)[0]):
        return False, False
    parts = [p.strip().lower() for p in norm.split("/")[:-1] if p.strip()]
    is_rej = any(any(kw in p for kw in ("没", "ボツ", "botu")) for p in parts)
    if is_rej and not include_rejected:
        return False, True
    if any(any(kw in p for kw in ("_backup", "archive", "旧版")) for p in parts):
        return False, is_rej
    if is_valid_proposal_source(norm, bn):
        return True, is_rej
    if is_rej and include_rejected:
        return True, True
    if include_archive_years:
        # 2018〜2024等の過去年フォルダ配下の企画書Excelを、売上系ファイルだけ除外して採用
        if any(re.search(r"20(?:1\d|2[0-4])", p) for p in parts) or re.search(r"20(?:1\d|2[0-4])", bn):
            return True, is_rej
    return False, is_rej


def export_idea_seed_bundle(
    *,
    catalog_json_path: Path,
    saved_proposals_path: Optional[Path] = None,
    sales_parquet_path: Optional[Path] = None,
    bestsellers_json_path: Optional[Path] = None,
    extra_dirs: Optional[list[Path]] = None,
    include_archive_years: bool = False,
    include_rejected: bool = False,
    input_dir_for_rejected: Optional[Path] = None,
    output_seed_path: Path,
    write_bestsellers_out: Optional[Path] = None,
) -> dict[str, Any]:
    """
    自社売れ筋TOP50（直近12ヶ月・ホワイトリスト4項目のみ）＋ 過去全企画サマリー（原価・個人名完全カット）を
    1本の軽量種ファイル（idea_seed_bundle.json）へ書き出す。
    """
    # 1. 自社売れ筋TOP50（既存JSON優先、なければ Parquet からホワイトリスト4項目のみ集計）
    bestsellers: list[dict[str, Any]] = []
    if bestsellers_json_path and bestsellers_json_path.is_file():
        try:
            loaded_bs = json.loads(bestsellers_json_path.read_text(encoding="utf-8"))
            if isinstance(loaded_bs, list) and loaded_bs:
                bestsellers = [
                    {
                        "rank": int(r.get("rank") or i),
                        "sku": str(r.get("sku") or ""),
                        "name": sanitize_text_for_ai_prompt(strip_client_exclusive_tag(str(r.get("name") or "")), max_len=60),
                        "category": str(r.get("category") or "生活便利"),
                    }
                    for i, r in enumerate(loaded_bs[:50], 1)
                    if isinstance(r, dict) and r.get("name") and not find_secret_hits(str(r.get("name") or ""))
                ]
        except Exception:
            bestsellers = []

    if not bestsellers and sales_parquet_path and sales_parquet_path.is_file():
        try:
            import pandas as _pd
            df_sales = _pd.read_parquet(sales_parquet_path)
            bestsellers = build_company_bestsellers_top50_from_df(df_sales, top_n=50, months=12)
        except Exception:
            bestsellers = []

    if write_bestsellers_out and bestsellers:
        atomic_write_json(write_bestsellers_out, bestsellers)

    # 2. saved_proposals.json からステータス・見送りメモを補完マップ化（個人名は絶対に入れない）
    saved_by_key: dict[str, dict[str, Any]] = {}
    if saved_proposals_path and saved_proposals_path.is_file():
        try:
            sraw = json.loads(saved_proposals_path.read_text(encoding="utf-8"))
            slist = list(sraw.values()) if isinstance(sraw, dict) else (sraw if isinstance(sraw, list) else [])
            for rec in slist:
                if not isinstance(rec, dict) or rec.get("_deleted"):
                    continue
                rk = make_sheet_join_key(str(rec.get("drive_rel_path") or ""), str(rec.get("sheet_name") or ""))
                if rk:
                    saved_by_key[rk] = rec
        except Exception:
            saved_by_key = {}

    # 3. 既存 proposal_ai_catalog.json から安全要約を作成
    seed_proposals: list[dict[str, Any]] = []
    seen_keys: set[str] = set()
    catalog = json.loads(catalog_json_path.read_text(encoding="utf-8")) if catalog_json_path.is_file() else {}
    if isinstance(catalog, dict):
        for pid, rec in catalog.items():
            if not isinstance(rec, dict):
                continue
            src = str(rec.get("source_file") or "")
            sh = str(rec.get("sheet_name") or "")
            jk = make_sheet_join_key(src, sh)
            if jk in seen_keys:
                continue
            seen_keys.add(jk)

            ai_f = rec.get("ai_fields") or {}
            ov_f = rec.get("manual_overrides") or {}
            title_raw = str(ov_f.get("title") or ai_f.get("title") or sh or pid)
            title_safe = sanitize_text_for_ai_prompt(title_raw, max_len=60)
            if not title_safe or find_secret_hits(title_safe):
                continue

            feats_raw = ai_f.get("features") or []
            feats_safe = sanitize_text_for_ai_prompt(
                " / ".join(str(x) for x in feats_raw) if isinstance(feats_raw, list) else str(feats_raw),
                max_len=160,
            )
            clean_safe = sanitize_text_for_ai_prompt(str(rec.get("ai_prompt_clean_text") or ""), max_len=180)
            s_rec = saved_by_key.get(jk) or {}
            memo_safe = sanitize_text_for_ai_prompt(str(s_rec.get("memo") or ""), max_len=100)
            status = str(s_rec.get("status") or "起案中")

            md = rec.get("market_data") or {}
            seas = analyze_market_seasonality(md)
            ym_match = re.search(r"(20\d{2})[/\-_]?(\d{2})?", src)
            year_s = ym_match.group(1) if ym_match else ""

            entry = {
                "proposal_id": str(pid),
                "year": year_s,
                "title": title_safe,
                "category": str(ai_f.get("category") or "生活便利"),
                "channels": list(ai_f.get("channels") or [])[:3],
                "status": status,
                "is_rejected": status == "見送り",
                "summary": feats_safe or clean_safe[:140],
                "memo": memo_safe,
                "market_monthly_qty": int(md.get("avg_monthly_qty") or 0),
                "market_annual_qty": int(md.get("annual_qty") or 0),
                "market_peak_month": seas.get("peak_month"),
            }
            if post_redact_ai_output(entry):
                continue
            seed_proposals.append(entry)

    # 4. 追加の過去年フォルダ（--extra-dir）または没・ボツフォルダ（--include-rejected）から直接安全抽出
    scan_roots: list[Path] = []
    for ed in (extra_dirs or []):
        if ed and ed.is_dir():
            scan_roots.append(ed)
    if (include_rejected or include_archive_years) and input_dir_for_rejected and input_dir_for_rejected.is_dir():
        if input_dir_for_rejected not in scan_roots:
            scan_roots.append(input_dir_for_rejected)

    extra_added = 0
    rejected_added = 0
    for root_d in scan_roots:
        for cur_r, dirs, files in os.walk(root_d):
            dirs[:] = [d for d in dirs if not d.startswith(".") and not any(kw in d.lower() for kw in ("_backup", "旧版"))]
            for fn in files:
                full_p = Path(cur_r) / fn
                try:
                    rel_p = str(full_p.relative_to(root_d)).replace("\\", "/")
                except ValueError:
                    rel_p = fn
                ok_flag, is_rej = _is_archive_year_or_rejected_excel(
                    rel_p,
                    include_archive_years=include_archive_years or (root_d in (extra_dirs or [])),
                    include_rejected=include_rejected,
                )
                if not ok_flag:
                    continue
                try:
                    raw_b = full_p.read_bytes()
                    wb = openpyxl.load_workbook(io.BytesIO(raw_b), data_only=True)
                    try:
                        sheets, _ = iter_target_proposal_sheets(wb)
                        for ws in sheets:
                            sh_nm = str(ws.title or "").strip()
                            jk = make_sheet_join_key(rel_p, sh_nm)
                            if jk in seen_keys:
                                continue
                            seen_keys.add(jk)
                            ext_res = extract_and_mask_worksheet(ws)
                            clean_txt = "\n".join(ext_res["clean_lines"])
                            ai_f, post_hits = rule_based_polish_fields(rel_p, sh_nm, ext_res["clean_lines"])
                            if post_hits:
                                continue
                            title_safe = sanitize_text_for_ai_prompt(str(ai_f.get("title") or sh_nm), max_len=60)
                            summary_safe = sanitize_text_for_ai_prompt(clean_txt, max_len=180)
                            if not title_safe or find_secret_hits(title_safe) or find_secret_hits(summary_safe):
                                continue
                            mkt = extract_sellersprite_market_data(ws)
                            seas = analyze_market_seasonality(mkt)
                            ym_m = re.search(r"(20\d{2})", rel_p)
                            entry = {
                                "proposal_id": make_proposal_sheet_key(rel_p, sh_nm),
                                "year": ym_m.group(1) if ym_m else "",
                                "title": title_safe,
                                "category": str(ai_f.get("category") or "生活便利"),
                                "channels": list(ai_f.get("channels") or [])[:3],
                                "status": "見送り" if is_rej else "過去企画",
                                "is_rejected": bool(is_rej),
                                "summary": summary_safe,
                                "memo": "",
                                "market_monthly_qty": int(mkt.get("avg_monthly_qty") or 0),
                                "market_annual_qty": int(mkt.get("annual_qty") or 0),
                                "market_peak_month": seas.get("peak_month"),
                            }
                            if post_redact_ai_output(entry):
                                continue
                            seed_proposals.append(entry)
                            extra_added += 1
                            if is_rej:
                                rejected_added += 1
                    finally:
                        wb.close()
                except Exception:
                    continue

    # 市場売れ数上位・ボツ企画が見やすい順にソート
    seed_proposals.sort(key=lambda x: (-int(x.get("market_annual_qty") or 0), -int(x.get("market_monthly_qty") or 0), str(x.get("year") or "")))

    bundle = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "privacy_guarantee": "原価・仕入先・粗利・販売金額・取引先名・個人名を完全除外したAI発想用種データ",
        "bestsellers_count": len(bestsellers),
        "proposals_count": len(seed_proposals),
        "extra_archive_added": extra_added,
        "rejected_included": rejected_added,
        "company_bestsellers_top50": bestsellers,
        "past_proposals": seed_proposals,
    }
    atomic_write_json(output_seed_path, bundle)
    return {
        "seed_path": str(output_seed_path),
        "seed_kb": round(output_seed_path.stat().st_size / 1024, 1),
        "bestsellers_count": len(bestsellers),
        "proposals_count": len(seed_proposals),
        "extra_archive_added": extra_added,
        "rejected_included": rejected_added,
    }


def main():
    parser = argparse.ArgumentParser(description="企画書Excel 完全無料ローカル抽出バッチ")
    parser.add_argument("--mode", choices=["local"], default="local", help="抽出モード（完全無料 local 固定）")
    parser.add_argument("--input-dir", default=DEFAULT_INPUT_DIR, help="商品提案Excelフォルダ")
    parser.add_argument("--output-dir", default=DEFAULT_OUTPUT_DIR, help="出力先フォルダ")
    parser.add_argument("--limit", type=int, default=0, help="処理ファイル上限（0=全件）")
    parser.add_argument("--force", action="store_true", help="source_hashキャッシュを無視して強制再抽出")
    parser.add_argument("--export-polish", default="", help="30件単位の磨き込み用JSONを書き出すフォルダ")
    parser.add_argument("--batch-size", type=int, default=30, help="--export-polish の1ファイルあたり件数")
    parser.add_argument("--import-polish", default="", help="磨いたJSONを検閲付きでカタログへ取り込むパス")
    parser.add_argument("--init-empty-drive-files", default="", help="Googleドライブ事前配置用の空ファイル群を生成するフォルダ")
    parser.add_argument("--export-idea-seed", default="", help="自社売れ筋TOP50＋過去全企画のAI発想用種JSONを出力するパス")
    parser.add_argument("--extra-dir", action="append", default=[], help="2024年以前などの追加過去企画フォルダ（複数指定可）")
    parser.add_argument("--include-archive-years", action="store_true", help="2024年以前の年別フォルダ配下も --export-idea-seed の対象にする")
    parser.add_argument("--include-rejected", action="store_true", help="没・ボツフォルダも敗者復活種データとして --export-idea-seed へ含める")
    parser.add_argument("--sales-parquet", default=str(_ROOT / "sales_cache.parquet"), help="自社売れ筋TOP50集計用の売上Parquetパス")
    parser.add_argument("--bestsellers-out", default="", help="company_bestsellers_top50.json の同時書き出しパス")
    args = parser.parse_args()

    out_dir = Path(args.output_dir)
    if args.init_empty_drive_files:
        created = write_empty_drive_init_files(args.init_empty_drive_files, include_ai_idea_files=True)
        print(json.dumps({"action": "init_empty_drive_files", "created": created}, ensure_ascii=False, indent=2))
        return

    if args.export_idea_seed:
        cat_p = next(
            (p for p in (
                out_dir / "proposal_ai_catalog.json",
                _ROOT / "_gdrive_sync_cache" / "proposal_ai_catalog.json",
                Path(r"G:\マイドライブ\売上ダッシュボード\proposal_ai_catalog.json"),
            ) if p.is_file()),
            out_dir / "proposal_ai_catalog.json",
        )
        saved_p = next(
            (p for p in (
                _ROOT / "_gdrive_sync_cache" / "saved_proposals.json",
                Path(r"G:\マイドライブ\売上ダッシュボード\saved_proposals.json"),
                _ROOT / "saved_proposals.json",
            ) if p.is_file()),
            None,
        )
        bs_in = next(
            (p for p in (
                _ROOT / "_gdrive_sync_cache" / "company_bestsellers_top50.json",
                Path(r"G:\マイドライブ\売上ダッシュボード\company_bestsellers_top50.json"),
            ) if p.is_file()),
            None,
        )
        res = export_idea_seed_bundle(
            catalog_json_path=cat_p,
            saved_proposals_path=saved_p,
            sales_parquet_path=Path(args.sales_parquet) if args.sales_parquet else None,
            bestsellers_json_path=bs_in,
            extra_dirs=[Path(x) for x in (args.extra_dir or []) if x],
            include_archive_years=bool(args.include_archive_years),
            include_rejected=bool(args.include_rejected),
            input_dir_for_rejected=Path(args.input_dir),
            output_seed_path=Path(args.export_idea_seed),
            write_bestsellers_out=Path(args.bestsellers_out) if args.bestsellers_out else None,
        )
        print(json.dumps({"action": "export_idea_seed", **res}, ensure_ascii=False, indent=2))
        return

    if args.export_polish:
        written = export_polish_batches(out_dir / "proposal_ai_catalog.json", Path(args.export_polish), batch_size=args.batch_size)
        print(json.dumps({"action": "export_polish", "files": written}, ensure_ascii=False, indent=2))
        return

    if args.import_polish:
        res = import_polished_batch(out_dir / "proposal_ai_catalog.json", Path(args.import_polish))
        print(json.dumps({"action": "import_polish", **res}, ensure_ascii=False, indent=2))
        return

    summary = run_batch(Path(args.input_dir), out_dir, limit=args.limit, force=args.force)
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
