# -*- coding: utf-8 -*-
"""
企画提案書 Excel テスト抽出 ＆ AI加工バッチ（会社PC検証用 CLI）
================================================================
使用例（会社PC・まずは外部送信ゼロの dryrun で5〜10件確認）:
    python scripts/test_proposal_ai_extract.py --input-dir "G:\\マイドライブ\\売上ダッシュボード\\商品提案" --limit 10 --mode dryrun

精度OK後に Gemini API で3販路キャッチ等を生成する場合:
    python scripts/test_proposal_ai_extract.py --input-dir "G:\\マイドライブ\\売上ダッシュボード\\商品提案" --limit 10 --mode gemini --model gemini-2.5-flash-lite

出力ファイル（--output-dir 配下）:
    - proposal_ai_catalog.json  : ai_fields / manual_overrides 物理分離＆source_hash管理JSON
    - manual_check_list.csv     : 要手動確認ファイル一覧（UTF-8 BOM付）
    - extract_test_report.html  : 1分一発判定HTMLレポート（赤マスク・青保護・黄チェック・画像3候補）
"""
from __future__ import annotations

import argparse
import json
import os
import sys
import time
from datetime import datetime
from typing import Any

# プロジェクトルートを sys.path へ追加
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_ROOT not in sys.path:
    sys.path.insert(0, PROJECT_ROOT)

from core.proposal_extractor import (
    build_extract_test_report_html,
    compute_source_hash,
    detect_moved_record_by_hash,
    enrich_with_gemini_api,
    extract_excel_proposal_for_batch,
    make_proposal_id,
    post_redact_scan_ai_output,
    write_manual_check_csv,
)


def discover_xlsx_files(input_dir: str, limit: int = 10) -> list[tuple[str, str]]:
    """一時ファイル(~$*)や没フォルダを除いて .xlsx ファイルを相対パス順で収集する。"""
    found: list[tuple[str, str]] = []
    for root, dirs, files in os.walk(input_dir):
        dirs[:] = sorted(d for d in dirs if "没" not in d and not d.startswith("."))
        for fname in sorted(files):
            if fname.startswith("~$") or not fname.lower().endswith(".xlsx"):
                continue
            full_path = os.path.join(root, fname)
            rel_path = os.path.relpath(full_path, input_dir).replace("\\", "/")
            found.append((rel_path, full_path))
            if limit > 0 and len(found) >= limit:
                return found
    return found


def run_test_extract_batch(
    input_dir: str,
    output_dir: str,
    mode: str = "dryrun",
    limit: int = 10,
    model_name: str = "gemini-2.5-flash-lite",
) -> dict[str, Any]:
    t0 = time.perf_counter()
    os.makedirs(output_dir, exist_ok=True)
    catalog_json_path = os.path.join(output_dir, "proposal_ai_catalog.json")
    csv_path = os.path.join(output_dir, "manual_check_list.csv")
    html_path = os.path.join(output_dir, "extract_test_report.html")

    existing_catalog: dict[str, dict[str, Any]] = {}
    if os.path.exists(catalog_json_path):
        try:
            with open(catalog_json_path, "r", encoding="utf-8") as f:
                existing_catalog = json.load(f)
        except Exception:
            existing_catalog = {}

    targets = discover_xlsx_files(input_dir, limit=limit)
    results: list[dict[str, Any]] = []
    skipped_unchanged = 0
    moved_detected = 0

    for rel_path, full_path in targets:
        with open(full_path, "rb") as f:
            file_bytes = f.read()

        prop_id = make_proposal_id(rel_path)
        src_hash = compute_source_hash(file_bytes)

        # 移動・リネーム検知（source_hash一致の旧レコードがあれば manual_overrides を継承）
        moved_from = detect_moved_record_by_hash(existing_catalog, prop_id, src_hash)
        inherited_manual: dict[str, Any] = {}
        if moved_from:
            moved_detected += 1
            inherited_manual = dict(existing_catalog[moved_from].get("manual_overrides") or {})

        # 既存と source_hash が完全一致＆lock_all または dryrun外での再処理不要時チェック
        prev_rec = existing_catalog.get(prop_id)
        if prev_rec and prev_rec.get("source_hash") == src_hash and prev_rec.get("lock_all"):
            skipped_unchanged += 1
            results.append(prev_rec)
            continue

        rec = extract_excel_proposal_for_batch(rel_path=rel_path, file_bytes=file_bytes, existing_id=prop_id)
        if prev_rec:
            rec["manual_overrides"] = dict(prev_rec.get("manual_overrides") or {})
            rec["lock_all"] = bool(prev_rec.get("lock_all", False))
        elif inherited_manual:
            rec["manual_overrides"] = inherited_manual
            rec["manual_check_reasons"].append(f"ファイル移動検知(旧ID:{moved_from}から手動修正を継承)")
            rec["status"] = "要手動確認"

        if mode == "gemini":
            ai_res, ai_msg = enrich_with_gemini_api(rec["ai_prompt_clean_text"], model_name=model_name)
            if ai_res:
                post_hits = post_redact_scan_ai_output(ai_res)
                rec["post_redact_hits"] = post_hits
                if post_hits:
                    rec["manual_check_reasons"].extend(post_hits)
                    rec["status"] = "要手動確認"
                else:
                    rec["ai_fields"] = ai_res
            else:
                rec["manual_check_reasons"].append(ai_msg)
                rec["status"] = "要手動確認"

        rec["processed_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        existing_catalog[prop_id] = rec
        results.append(rec)

    # JSON保存（サムネイルBase64はレポート専用なのでJSONを軽量に保つため任意縮小）
    with open(catalog_json_path, "w", encoding="utf-8") as f:
        json.dump(existing_catalog, f, ensure_ascii=False, indent=2)

    flagged_cnt = write_manual_check_csv(results, csv_path)
    total_sec = time.perf_counter() - t0
    report_html = build_extract_test_report_html(
        results=results,
        mode=mode,
        model_name=model_name if mode == "gemini" else "dryrun(ルール検証のみ)",
        total_sec=total_sec,
    )
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(report_html)

    return {
        "total": len(results),
        "ok": sum(1 for r in results if r["status"] == "自動OK"),
        "flagged": flagged_cnt,
        "skipped_unchanged": skipped_unchanged,
        "moved_detected": moved_detected,
        "catalog_json": catalog_json_path,
        "manual_csv": csv_path,
        "report_html": html_path,
        "elapsed_sec": round(total_sec, 2),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="企画提案書Excel テスト抽出＆サンドイッチ検閲バッチ")
    parser.add_argument("--input-dir", required=True, help="企画書 .xlsx が入っているフォルダパス")
    parser.add_argument("--output-dir", default="_test_extract_out", help="テスト結果の出力先フォルダ")
    parser.add_argument("--mode", choices=["dryrun", "gemini"], default="dryrun", help="dryrun=外部送信ゼロ検証 / gemini=API構造化")
    parser.add_argument("--limit", type=int, default=10, help="テスト処理する最大ファイル数（0で全件）")
    parser.add_argument("--model", default="gemini-2.5-flash-lite", help="Gemini利用時のモデル名")
    args = parser.parse_args()

    summary = run_test_extract_batch(
        input_dir=args.input_dir,
        output_dir=args.output_dir,
        mode=args.mode,
        limit=args.limit,
        model_name=args.model,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
