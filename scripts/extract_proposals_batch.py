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
    atomic_write_json,
    build_empty_valid_zip_bytes,
    calc_bytes_md5,
    convert_image_to_clean_jpeg,
    extract_and_mask_worksheet,
    extract_drawing_texts_from_xlsx,
    extract_sellersprite_market_data,
    find_secret_hits,
    is_valid_proposal_source,
    iter_target_proposal_sheets,
    make_proposal_sheet_key,
    make_sheet_join_key,
    normalize_rel_path,
    post_redact_ai_output,
    rule_based_polish_fields,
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
    parser.add_argument("--init-empty-drive-files", default="", help="Googleドライブ事前配置用の空ファイル5本を生成するフォルダ")
    args = parser.parse_args()

    out_dir = Path(args.output_dir)
    if args.init_empty_drive_files:
        created = write_empty_drive_init_files(args.init_empty_drive_files)
        print(json.dumps({"action": "init_empty_drive_files", "created": created}, ensure_ascii=False, indent=2))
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
