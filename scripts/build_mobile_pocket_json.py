# -*- coding: utf-8 -*-
"""
スマホ版「外出営業ポケット」事前集計JSON 2本の生成バッチ（読み取り専用→アトミック書き出し）
- 会社PC上の sales_cache.parquet から以下2本（合計1MB未満）をアトミック生成する：
    1) mobile_customer_brief.json
    2) mobile_sales_summary.json
- 既存の売上ファイル・マスターファイルには一切書き込みを行わない。

実行例:
  python scripts/build_mobile_pocket_json.py --parquet sales_cache.parquet --out-dir "G:\\マイドライブ\\売上ダッシュボード"
"""
from __future__ import annotations

import argparse
import json
import os
import sys

import pandas as pd

_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

from core.mobile_pocket_builder import build_mobile_brief_jsons  # noqa: E402


def _atomic_write_json(path: str, payload: dict) -> int:
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    tmp = f"{path}.tmp"
    text = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(text)
    os.replace(tmp, path)
    return os.path.getsize(path)


def main():
    parser = argparse.ArgumentParser(description="スマホ版「外出営業ポケット」事前集計JSON生成")
    parser.add_argument("--parquet", default="sales_cache.parquet", help="売上キャッシュParquetパス")
    parser.add_argument(
        "--out-dir",
        default=os.environ.get("ASAHI_DATA_DIR", "").strip() or r"G:\マイドライブ\売上ダッシュボード",
        help="JSON出力先ディレクトリ",
    )
    args = parser.parse_args()

    if not os.path.exists(args.parquet):
        print(json.dumps({"ok": False, "error": f"Parquet not found: {args.parquet}"}, ensure_ascii=False))
        sys.exit(1)

    df = pd.read_parquet(args.parquet)
    cust_json, sales_json = build_mobile_brief_jsons(df)

    p_cust = os.path.join(args.out_dir, "mobile_customer_brief.json")
    p_sales = os.path.join(args.out_dir, "mobile_sales_summary.json")
    sz_cust = _atomic_write_json(p_cust, cust_json)
    sz_sales = _atomic_write_json(p_sales, sales_json)

    print(json.dumps({
        "ok": True,
        "target_month": sales_json.get("target_month"),
        "sales_max_date": sales_json.get("sales_max_date"),
        "is_month_start_empty": sales_json.get("is_month_start_empty"),
        "customer_count": cust_json.get("customer_count", 0),
        "staff_count": len(sales_json.get("by_staff", [])),
        "cust_kb": round(sz_cust / 1024.0, 1),
        "sales_kb": round(sz_sales / 1024.0, 1),
        "total_kb": round((sz_cust + sz_sales) / 1024.0, 1),
        "out_dir": args.out_dir,
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
