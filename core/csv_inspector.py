# -*- coding: utf-8 -*-
"""
Phase 2-1: 総合CSV/Excel検品モジュール（Streamlit非依存・純粋関数）

- 共有「投入箱」自動仕分けバッチとダッシュボード画面ドロップ検品で100%同一ロジックを共用する。
- 先頭行の列名セット＋文字コード（CP932 / UTF-8-SIG / UTF-8）から中身ベースで自動判別する。
- 戻り値は常に以下の辞書形式：
  {
      "ok": bool,                  # True: エラー0件（警告ありでも通過） / False: エラーあり（配置ブロック）
      "detected_type": str,        # logizard_aoyama / logizard_nagoya / smaregi_order / lotmember_price / yayoi_sales / amazon_seller / excel_kakuho / excel_hacchu / excel_order_r / unknown
      "detected_label": str,       # 日本語表示名
      "target_filename": str,      # 自動配置時の正規ファイル名（未定時は空文字）
      "encoding": str,             # 検出文字コード（Excel時は "xlsx"）
      "row_count": int,            # データ行数
      "errors": list[str],         # 🔴 エラー（配置ブロック）
      "warnings": list[str],       # 🟡 警告（配置通過＋注意喚起）
      "summary": str,              # 平易な日本語サマリー
  }
"""
from __future__ import annotations

import io
import os
import re
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple, Union

import pandas as pd

from core.b2b_overwrite_guard import norm_company_for_overwrite
from core.normalizers import _now_jst_safe, clean_code_str, clean_num


CSV_TRY_ENCODINGS = ("utf-8-sig", "cp932", "utf-8")

TYPE_LABELS = {
    "logizard_aoyama": "ロジザード在庫CSV（青山）",
    "logizard_nagoya": "ロジザード在庫CSV（名古屋）",
    "smaregi_order": "スマレジ注文CSV",
    "lotmember_price": "スマレジ価格変更CSV（lotmember）",
    "yayoi_sales": "弥生売上CSV",
    "amazon_seller": "アマゾンセラー売上CSV",
    "excel_kakuho": "弥生・在庫確保Excel",
    "excel_hacchu": "発注検討表Excel",
    "excel_order_r": "order_r（マスター）Excel",
    "unknown": "不明なファイル形式",
}

TARGET_FILENAMES = {
    "logizard_aoyama": "ロジザード在庫 (青山).csv",
    "logizard_nagoya": "ロジザード在庫 (名古屋).csv",
    "excel_kakuho": "在庫確保.xlsx",
    "excel_hacchu": "発注検討表.xlsx",
    "excel_order_r": "order_r（マスター）.xlsx",
}

LARGE_QTY_WARN_THRESHOLD = 5000
PRICE_DIFF_WARN_RATIO = 0.25

_DATE_PATTERNS = (
    re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$"),
    re.compile(r"^\d{8}$"),
)


def _to_bytes_and_name(source: Union[str, bytes, bytearray, io.IOBase], filename: str = "") -> Tuple[Optional[bytes], str]:
    fname = str(filename or "").strip()
    if isinstance(source, (bytes, bytearray)):
        return bytes(source), fname
    if isinstance(source, str):
        fname = fname or os.path.basename(source)
        if not os.path.exists(source):
            return None, fname
        with open(source, "rb") as f:
            return f.read(), fname
    if hasattr(source, "getvalue"):
        fname = fname or str(getattr(source, "name", "") or "")
        return bytes(source.getvalue()), fname
    if hasattr(source, "read"):
        fname = fname or str(getattr(source, "name", "") or "")
        pos = source.tell() if hasattr(source, "tell") else None
        raw = source.read()
        if pos is not None and hasattr(source, "seek"):
            source.seek(pos)
        if isinstance(raw, str):
            raw = raw.encode("utf-8")
        return bytes(raw), fname
    return None, fname


def _decode_csv_bytes(raw: bytes) -> Tuple[Optional[str], str]:
    """UTF-8-SIG / CP932 / UTF-8 の順で厳密デコードを試行し、(text, encoding) を返す。"""
    if not raw:
        return None, ""
    # BOM付きUTF-8を最優先
    if raw.startswith(b"\xef\xbb\xbf"):
        try:
            return raw.decode("utf-8-sig"), "utf-8-sig"
        except UnicodeDecodeError:
            pass
    # 文字化け検知：CP932 / UTF-8 を厳密デコードで試行
    for enc in ("utf-8", "cp932"):
        try:
            txt = raw.decode(enc)
            if "\ufffd" in txt:
                continue
            return txt, enc
        except UnicodeDecodeError:
            continue
    return None, ""


def _is_valid_date_str(val: Any) -> bool:
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return True  # 空欄自体は必須チェック側で扱う
    if not any(p.match(s) for p in _DATE_PATTERNS):
        return False
    # 月・日の妥当性チェック
    nums = re.findall(r"\d+", s)
    if len(nums) == 1 and len(nums[0]) == 8:
        y, m, d = int(nums[0][:4]), int(nums[0][4:6]), int(nums[0][6:8])
    elif len(nums) >= 3:
        y, m, d = int(nums[0]), int(nums[1]), int(nums[2])
    else:
        return False
    if not (2000 <= y <= 2099 and 1 <= m <= 12 and 1 <= d <= 31):
        return False
    try:
        pd.Timestamp(year=y, month=m, day=d)
        return True
    except Exception:
        return False


def _parse_strict_number(val: Any) -> Optional[float]:
    s = str(val or "").strip()
    if not s or s.lower() in ("nan", "none"):
        return None
    s_clean = s.replace(",", "").replace("¥", "").replace("\\", "").replace("円", "").strip()
    try:
        return float(s_clean)
    except Exception:
        return None


def _detect_csv_type_from_df(df: pd.DataFrame, filename: str = "") -> Tuple[str, List[str]]:
    """列名セットと中身からCSV種別を自動判別する。戻り値: (detected_type, detect_warnings)"""
    cols = {str(c).strip() for c in df.columns}
    fname_l = str(filename or "").lower()
    warns: List[str] = []

    # 1. ロジザード在庫CSV
    if {"商品ID", "在庫数(引当数を含む)", "出荷可能数"}.issubset(cols) or {"商品ID", "倉庫名", "品質区分"}.issubset(cols):
        wh_vals = set()
        if "倉庫名" in df.columns:
            wh_vals = {str(v).strip() for v in df["倉庫名"].dropna().unique() if str(v).strip()}
        wh_ids = set()
        if "倉庫ID" in df.columns:
            wh_ids = {str(v).strip().replace(".0", "") for v in df["倉庫ID"].dropna().unique() if str(v).strip()}
        has_ao = any(("青山" in w or "三重" in w) for w in wh_vals) or ("1" in wh_ids)
        has_ng = any(("名古屋" in w) for w in wh_vals) or ("2" in wh_ids)
        if has_ao and not has_ng:
            return "logizard_aoyama", warns
        if has_ng and not has_ao:
            return "logizard_nagoya", warns
        if has_ao and has_ng:
            warns.append("ロジザードCSV内に青山と名古屋の両方の倉庫行が混在しています。")
            if "名古屋" in filename:
                return "logizard_nagoya", warns
            return "logizard_aoyama", warns
        # 倉庫列から判別不可時はファイル名フォールバック
        if "名古屋" in filename:
            warns.append("倉庫名列から倉庫を判別できなかったためファイル名から「名古屋」と判定しました。")
            return "logizard_nagoya", warns
        if "青山" in filename or "三重" in filename:
            warns.append("倉庫名列から倉庫を判別できなかったためファイル名から「青山」と判定しました。")
            return "logizard_aoyama", warns
        return "logizard_aoyama", ["倉庫名列から青山/名古屋を判別できませんでした（仮で青山扱い）。"]

    # 2. スマレジ注文CSV
    if {"EC注文番号", "ご購入明細商品コード", "ご購入明細数量"}.issubset(cols) or {"ご購入明細商品コード", "ご購入明細税抜単価"}.issubset(cols):
        return "smaregi_order", warns

    # 3. スマレジ価格変更CSV（item_class_lotmember）
    if {"コントロールカラム", "商品番号", "グループ連番", "ロット単価"}.issubset(cols):
        return "lotmember_price", warns

    # 4. アマゾンセラー売上CSV
    amz_hints = {"SKU", "（子）ASIN", "注文された商品点数", "注文商品売上", "セッション - 合計"}
    if len(cols & amz_hints) >= 2:
        return "amazon_seller", warns

    # 5. 弥生売上CSV（ヘッダあり）
    yayoi_hints = {"得意先名", "商品コード", "数量", "単価", "金額", "売上日", "伝票日付"}
    if len(cols & yayoi_hints) >= 3:
        return "yayoi_sales", warns

    # 6. 弥生売上CSV（ヘッダ無し形式：18列以上かつ先頭付近に8桁日付 `20YYMMDD`）
    if len(df.columns) >= 18:
        first_row_vals = [str(c).strip() for c in df.columns]
        if any(re.match(r"^20\d{6}$", v) for v in first_row_vals[:6]):
            return "yayoi_sales", warns
        if "yayoi" in fname_l:
            return "yayoi_sales", warns

    return "unknown", warns


def _build_b2b_ec_order_company_index(b2b_orders_map: Optional[dict]) -> Dict[str, Tuple[str, str]]:
    """既存 b2b_orders_cache の orders_map から {ec_order_id: (norm_comp, raw_comp)} 辞書を構築する。"""
    idx: Dict[str, Tuple[str, str]] = {}
    if not isinstance(b2b_orders_map, dict):
        return idx
    for od in b2b_orders_map.values():
        if not isinstance(od, dict):
            continue
        if str(od.get("group_order_type", "0") or "0").strip() == "1":
            continue
        ec_oid = str(od.get("ec_order_id") or "").strip()
        if not ec_oid:
            continue
        comp = str(od.get("order_company_name") or "").strip()
        if not comp:
            n1 = str(od.get("order_name01") or "").strip()
            n2 = str(od.get("order_name02") or "").strip()
            comp = f"{n1} {n2}".strip()
        nk = norm_company_for_overwrite(comp)
        if nk:
            idx[ec_oid] = (nk, comp)
    return idx


def _build_summary_text(
    ok: bool,
    detected_label: str,
    row_count: int,
    encoding: str,
    errors: List[str],
    warnings: List[str],
) -> str:
    if ok and not warnings:
        return f"✅ 検品OK：{detected_label}（{row_count:,}行 / {encoding}）— 問題ありません。"
    if ok and warnings:
        top_w = " / ".join(warnings[:2])
        return f"⚠️ 検品通過（注意あり）：{detected_label}（{row_count:,}行 / {encoding}）— {top_w}"
    top_e = " / ".join(errors[:3])
    return f"🔴 検品NG（配置ブロック）：{detected_label} — {top_e}"


def _inspect_excel_bytes(raw: bytes, filename: str) -> Dict[str, Any]:
    """投入箱経由のExcel（在庫確保・発注検討表・order_r）の基本破損・空チェック。"""
    fname = str(filename or "")
    errors: List[str] = []
    warnings: List[str] = []
    det_type = "unknown"
    if "在庫確保" in fname:
        det_type = "excel_kakuho"
    elif "発注検討" in fname:
        det_type = "excel_hacchu"
    elif "order_r" in fname.lower() or "マスター" in fname:
        det_type = "excel_order_r"

    if not raw or len(raw) < 100:
        errors.append("Excelファイルが空、または破損しています（ファイルサイズが極端に小さいです）。")
        return {
            "ok": False,
            "detected_type": det_type,
            "detected_label": TYPE_LABELS.get(det_type, "Excelファイル"),
            "target_filename": TARGET_FILENAMES.get(det_type, ""),
            "encoding": "xlsx",
            "row_count": 0,
            "errors": errors,
            "warnings": warnings,
            "summary": _build_summary_text(False, TYPE_LABELS.get(det_type, "Excel"), 0, "xlsx", errors, warnings),
        }

    row_count = 0
    try:
        with pd.ExcelFile(io.BytesIO(raw)) as xf:
            sheets = list(xf.sheet_names or [])
            if not sheets:
                errors.append("Excelファイルにシートが存在しません。")
            else:
                if det_type == "unknown":
                    if any("注文者会社名" in s or "lotmember" in s.lower() for s in sheets):
                        det_type = "excel_order_r"
                    elif any("発注検討" in s for s in sheets):
                        det_type = "excel_hacchu"
                first_df = xf.parse(sheets[0])
                row_count = len(first_df)
                if row_count == 0:
                    errors.append(f"先頭シート「{sheets[0]}」にデータ行がありません（0行）。")
    except Exception as e:
        errors.append(f"Excelファイルの読込に失敗しました（破損または保護ファイル）：{str(e)[:120]}")

    if det_type == "unknown" and not errors:
        errors.append("Excelの種別（在庫確保 / 発注検討表 / order_r）を判別できませんでした。ファイル名を確認してください。")

    ok = len(errors) == 0
    lbl = TYPE_LABELS.get(det_type, "Excelファイル")
    return {
        "ok": ok,
        "detected_type": det_type,
        "detected_label": lbl,
        "target_filename": TARGET_FILENAMES.get(det_type, ""),
        "encoding": "xlsx",
        "row_count": row_count,
        "errors": errors,
        "warnings": warnings,
        "summary": _build_summary_text(ok, lbl, row_count, "xlsx", errors, warnings),
    }


def inspect_csv_or_excel(
    source: Union[str, bytes, bytearray, io.IOBase],
    *,
    filename: str = "",
    known_skus: Optional[Iterable[str]] = None,
    cost_master_dict: Optional[Dict[str, float]] = None,
    registered_price_map: Optional[Dict[str, float]] = None,
    b2b_orders_map: Optional[dict] = None,
    large_qty_threshold: int = LARGE_QTY_WARN_THRESHOLD,
) -> Dict[str, Any]:
    """
    CSV または Excel を総合検品し、統一フォーマット辞書を返す純粋関数。

    - known_skus: マスタ登録済み品番の集合（渡された場合のみ未登録品番チェックを実施）
    - cost_master_dict: {sku: unit_cost}（渡された場合のみ原価割れチェックを実施）
    - registered_price_map: {sku: reg_price} または {(norm_comp, sku): reg_price}（±25%ズレ警告に使用）
    - b2b_orders_map: b2b_orders_cache.json の orders_map（別会社上書きの事前ブロックに使用）
    """
    raw, fname = _to_bytes_and_name(source, filename=filename)
    if raw is None:
        errs = ["ファイルが存在しないか、読み取りできませんでした。"]
        return {
            "ok": False,
            "detected_type": "unknown",
            "detected_label": TYPE_LABELS["unknown"],
            "target_filename": "",
            "encoding": "",
            "row_count": 0,
            "errors": errs,
            "warnings": [],
            "summary": _build_summary_text(False, TYPE_LABELS["unknown"], 0, "", errs, []),
        }

    ext = os.path.splitext(fname.lower())[1]
    if ext in (".xlsx", ".xls"):
        return _inspect_excel_bytes(raw, fname)

    errors: List[str] = []
    warnings: List[str] = []

    if len(raw) == 0:
        errors.append("CSVファイルが空です（0バイト）。")
        return {
            "ok": False,
            "detected_type": "unknown",
            "detected_label": TYPE_LABELS["unknown"],
            "target_filename": "",
            "encoding": "",
            "row_count": 0,
            "errors": errors,
            "warnings": warnings,
            "summary": _build_summary_text(False, TYPE_LABELS["unknown"], 0, "", errors, warnings),
        }

    text, enc = _decode_csv_bytes(raw)
    if text is None:
        errors.append("文字コードが判別できないか文字化けしています（CP932 / UTF-8-SIG で保存してください）。")
        return {
            "ok": False,
            "detected_type": "unknown",
            "detected_label": TYPE_LABELS["unknown"],
            "target_filename": "",
            "encoding": "",
            "row_count": 0,
            "errors": errors,
            "warnings": warnings,
            "summary": _build_summary_text(False, TYPE_LABELS["unknown"], 0, "", errors, warnings),
        }

    try:
        df = pd.read_csv(io.StringIO(text), dtype=str, keep_default_na=False)
    except Exception as e:
        errors.append(f"CSVの解析に失敗しました（カンマ数・引用符崩れ等）：{str(e)[:120]}")
        return {
            "ok": False,
            "detected_type": "unknown",
            "detected_label": TYPE_LABELS["unknown"],
            "target_filename": "",
            "encoding": enc,
            "row_count": 0,
            "errors": errors,
            "warnings": warnings,
            "summary": _build_summary_text(False, TYPE_LABELS["unknown"], 0, enc, errors, warnings),
        }

    df.columns = [str(c).strip() for c in df.columns]
    row_count = len(df)
    if row_count == 0:
        errors.append("データ行が0行です（ヘッダ行のみ、または中身が空です）。")
        det_t, _ = _detect_csv_type_from_df(df, fname)
        lbl = TYPE_LABELS.get(det_t, TYPE_LABELS["unknown"])
        return {
            "ok": False,
            "detected_type": det_t,
            "detected_label": lbl,
            "target_filename": TARGET_FILENAMES.get(det_t, ""),
            "encoding": enc,
            "row_count": 0,
            "errors": errors,
            "warnings": warnings,
            "summary": _build_summary_text(False, lbl, 0, enc, errors, warnings),
        }

    det_type, det_warns = _detect_csv_type_from_df(df, fname)
    warnings.extend(det_warns)

    known_sku_set: Optional[Set[str]] = None
    if known_skus is not None:
        known_sku_set = {clean_code_str(s).upper() for s in known_skus if clean_code_str(s)}

    cost_upper: Dict[str, float] = {}
    if isinstance(cost_master_dict, dict):
        for k, v in cost_master_dict.items():
            ck = clean_code_str(k).upper()
            cv = clean_num(v)
            if ck and cv > 0:
                cost_upper[ck] = float(cv)

    def _lookup_reg_price(norm_comp: str, sku_up: str) -> Optional[float]:
        if not isinstance(registered_price_map, dict) or not registered_price_map:
            return None
        if norm_comp and (norm_comp, sku_up) in registered_price_map:
            v = clean_num(registered_price_map[(norm_comp, sku_up)])
            return float(v) if v > 0 else None
        if sku_up in registered_price_map:
            v = clean_num(registered_price_map[sku_up])
            return float(v) if v > 0 else None
        return None

    # ==========================================================
    # 種別ごとの詳細検品ルール
    # ==========================================================
    if det_type == "unknown":
        errors.append("CSVの種別を判別できませんでした（必須列が欠けているか対象外のCSVです）。")

    elif det_type in ("logizard_aoyama", "logizard_nagoya"):
        req_cols = ["商品ID", "在庫数(引当数を含む)", "出荷可能数"]
        miss = [c for c in req_cols if c not in df.columns]
        if miss:
            errors.append(f"ロジザード在庫CSVの必須列が不足しています：{', '.join(miss)}")
        else:
            valid_skus = [clean_code_str(v) for v in df["商品ID"] if clean_code_str(v)]
            if not valid_skus:
                errors.append("商品ID列に有効な品番が1件もありません。")
            bad_num_rows = []
            for idx, v in enumerate(df["出荷可能数"], start=2):
                if str(v).strip() != "" and _parse_strict_number(v) is None:
                    bad_num_rows.append(str(idx))
            if bad_num_rows:
                errors.append(f"出荷可能数に数値でない値が含まれています（行: {', '.join(bad_num_rows[:5])}）。")

    elif det_type == "smaregi_order":
        req_cols = ["EC注文番号", "ご購入明細商品コード", "ご購入明細数量", "ご購入明細税抜単価"]
        miss = [c for c in req_cols if c not in df.columns]
        if miss:
            errors.append(f"スマレジ注文CSVの必須列が不足しています：{', '.join(miss)}")
        else:
            b2b_idx = _build_b2b_ec_order_company_index(b2b_orders_map)
            csv_oid_comp: Dict[str, Tuple[str, str]] = {}
            seen_oid_sku: Dict[Tuple[str, str], int] = {}
            comp_col = "注文者会社名" if "注文者会社名" in df.columns else None

            unknown_sku_hits: List[str] = []
            bad_qty_hits: List[str] = []
            bad_date_hits: List[str] = []
            price_99999_hits: List[str] = []
            below_cost_hits: List[str] = []
            diff_company_in_csv: List[str] = []
            diff_company_vs_b2b: List[str] = []
            dup_line_hits: List[str] = []
            large_qty_hits: List[str] = []
            price_gap_hits: List[str] = []

            for r_i, row in df.iterrows():
                line_no = int(r_i) + 2
                ec_oid = str(row.get("EC注文番号", "") or "").strip()
                sku = clean_code_str(row.get("ご購入明細商品コード", ""))
                sku_up = sku.upper()
                comp_raw = str(row.get(comp_col, "") or "").strip() if comp_col else ""
                comp_norm = norm_company_for_overwrite(comp_raw)

                # 1) 同一注文番号で別会社混在 / 既存B2B別会社上書き
                if ec_oid and comp_norm:
                    if ec_oid in csv_oid_comp and csv_oid_comp[ec_oid][0] != comp_norm:
                        diff_company_in_csv.append(f"{ec_oid}（{csv_oid_comp[ec_oid][1]} vs {comp_raw}）")
                    else:
                        csv_oid_comp[ec_oid] = (comp_norm, comp_raw)

                    if ec_oid in b2b_idx and b2b_idx[ec_oid][0] != comp_norm:
                        diff_company_vs_b2b.append(f"{ec_oid}（既存:{b2b_idx[ec_oid][1]} → CSV:{comp_raw}）")

                # 2) 品番マスタ未登録
                if not sku:
                    unknown_sku_hits.append(f"{line_no}行目:品番空欄")
                elif known_sku_set is not None and sku_up not in known_sku_set:
                    unknown_sku_hits.append(f"{line_no}行目:{sku}")

                # 3) 数量0・マイナス・非数値・異常大口
                qty_v = _parse_strict_number(row.get("ご購入明細数量", ""))
                if qty_v is None or qty_v <= 0:
                    bad_qty_hits.append(f"{line_no}行目({sku or '-'}):「{row.get('ご購入明細数量', '')}」")
                elif qty_v > large_qty_threshold:
                    large_qty_hits.append(f"{line_no}行目({sku}):{int(qty_v):,}個")

                # 4) 日付形式不正
                for d_col in ("注文日時", "出荷予定日", "お届け日"):
                    if d_col in df.columns:
                        d_val = str(row.get(d_col, "") or "").strip()
                        if d_val and not _is_valid_date_str(d_val):
                            bad_date_hits.append(f"{line_no}行目({d_col}):「{d_val}」")

                # 5) 単価 99999 / 原価割れ / 登録単価±25%ズレ
                price_v = _parse_strict_number(row.get("ご購入明細税抜単価", ""))
                if price_v is None or price_v < 0:
                    price_99999_hits.append(f"{line_no}行目({sku}):単価不正「{row.get('ご購入明細税抜単価', '')}」")
                else:
                    if int(round(price_v)) == 99999:
                        price_99999_hits.append(f"{line_no}行目({sku}):¥99,999")
                    unit_cost = cost_upper.get(sku_up, 0.0)
                    if unit_cost > 0 and price_v < unit_cost:
                        below_cost_hits.append(f"{line_no}行目({sku}):単価¥{int(round(price_v)):,}<原価¥{int(round(unit_cost)):,}")
                    reg_p = _lookup_reg_price(comp_norm, sku_up)
                    if reg_p and reg_p > 0 and int(round(price_v)) != 99999:
                        gap = abs(price_v - reg_p) / reg_p
                        if gap >= PRICE_DIFF_WARN_RATIO:
                            pct = (price_v - reg_p) / reg_p * 100.0
                            price_gap_hits.append(f"{line_no}行目({sku}):¥{int(round(price_v)):,}（登録¥{int(round(reg_p)):,}比 {pct:+.0f}%）")

                # 6) 同一CSV内の同一注文×同一品番重複行（警告）
                if ec_oid and sku_up:
                    pair_k = (ec_oid, sku_up)
                    if pair_k in seen_oid_sku:
                        dup_line_hits.append(f"{ec_oid}×{sku}（{seen_oid_sku[pair_k]}行目・{line_no}行目）")
                    else:
                        seen_oid_sku[pair_k] = line_no

            if diff_company_in_csv:
                errors.append(f"CSV内で同じ注文番号に別会社が混在しています：{', '.join(dict.fromkeys(diff_company_in_csv[:4]))}")
            if diff_company_vs_b2b:
                errors.append(f"既存の楽楽B2B注文と番号が重複し別会社を上書きします：{', '.join(dict.fromkeys(diff_company_vs_b2b[:4]))}")
            if unknown_sku_hits:
                errors.append(f"マスタ未登録または空欄の品番があります（{len(unknown_sku_hits)}件）：{', '.join(unknown_sku_hits[:5])}")
            if bad_qty_hits:
                errors.append(f"数量が0以下または数値でない行があります（{len(bad_qty_hits)}件）：{', '.join(bad_qty_hits[:5])}")
            if bad_date_hits:
                errors.append(f"日付の形式が不正な行があります（{len(bad_date_hits)}件）：{', '.join(bad_date_hits[:5])}")
            if price_99999_hits:
                errors.append(f"単価が未登録(99999)または不正な行があります（{len(price_99999_hits)}件）：{', '.join(price_99999_hits[:5])}")
            if below_cost_hits:
                errors.append(f"原価割れしている行があります（{len(below_cost_hits)}件）：{', '.join(below_cost_hits[:5])}")

            if dup_line_hits:
                warnings.append(f"同一注文番号×同一品番の重複行があります（{len(dup_line_hits)}件）：{', '.join(dup_line_hits[:4])}")
            if large_qty_hits:
                warnings.append(f"大口数量（{large_qty_threshold:,}個超）の行があります：{', '.join(large_qty_hits[:4])}")
            if price_gap_hits:
                warnings.append(f"登録単価と±25%以上ズレている行があります（{len(price_gap_hits)}件）：{', '.join(price_gap_hits[:4])}")

    elif det_type == "lotmember_price":
        bad_ctrl_hits: List[str] = []
        bad_price_hits: List[str] = []
        below_cost_hits = []
        unknown_sku_hits = []
        price_gap_hits = []
        seen_lot_skus: Dict[str, int] = {}
        dup_sku_hits: List[str] = []

        for r_i, row in df.iterrows():
            line_no = int(r_i) + 2
            ctrl = str(row.get("コントロールカラム", "") or "").strip().lower()
            sku = clean_code_str(row.get("商品番号", "") or row.get("商品管理番号", ""))
            sku_up = sku.upper()
            lot_price_raw = str(row.get("ロット単価", "") or "").strip()

            if ctrl not in ("n", "u", "d"):
                bad_ctrl_hits.append(f"{line_no}行目:「{ctrl}」")
            if known_sku_set is not None and sku_up and sku_up not in known_sku_set:
                unknown_sku_hits.append(f"{line_no}行目:{sku}")

            # ロット単価が入る行（2行1組の1行目）のみ単価検品
            if lot_price_raw != "":
                pv = _parse_strict_number(lot_price_raw)
                if pv is None or pv <= 0 or int(round(pv)) == 99999:
                    bad_price_hits.append(f"{line_no}行目({sku}):「{lot_price_raw}」")
                else:
                    unit_cost = cost_upper.get(sku_up, 0.0)
                    if unit_cost > 0 and pv < unit_cost:
                        below_cost_hits.append(f"{line_no}行目({sku}):¥{int(round(pv)):,}<原価¥{int(round(unit_cost)):,}")
                    reg_p = _lookup_reg_price("", sku_up)
                    if reg_p and reg_p > 0:
                        if abs(pv - reg_p) / reg_p >= PRICE_DIFF_WARN_RATIO:
                            pct = (pv - reg_p) / reg_p * 100.0
                            price_gap_hits.append(f"{line_no}行目({sku}):¥{int(round(pv)):,}（現行比 {pct:+.0f}%）")
                if sku_up:
                    if sku_up in seen_lot_skus:
                        dup_sku_hits.append(f"{sku}（{seen_lot_skus[sku_up]}・{line_no}行目）")
                    else:
                        seen_lot_skus[sku_up] = line_no

        if bad_ctrl_hits:
            errors.append(f"コントロールカラムが n/u/d 以外の行があります：{', '.join(bad_ctrl_hits[:5])}")
        if unknown_sku_hits:
            errors.append(f"マスタ未登録の品番があります（{len(unknown_sku_hits)}件）：{', '.join(unknown_sku_hits[:5])}")
        if bad_price_hits:
            errors.append(f"ロット単価が不正または99999の行があります（{len(bad_price_hits)}件）：{', '.join(bad_price_hits[:5])}")
        if below_cost_hits:
            errors.append(f"原価割れしている価格変更行があります（{len(below_cost_hits)}件）：{', '.join(below_cost_hits[:5])}")
        if dup_sku_hits:
            warnings.append(f"同一品番の価格設定行が重複しています：{', '.join(dup_sku_hits[:4])}")
        if price_gap_hits:
            warnings.append(f"現行登録単価と±25%以上ズレている行があります：{', '.join(price_gap_hits[:4])}")

    elif det_type == "yayoi_sales":
        # ヘッダあり弥生CSVの場合は日付・数量をチェック
        date_col = next((c for c in ("売上日", "伝票日付", "日付") if c in df.columns), None)
        qty_col = next((c for c in ("数量",) if c in df.columns), None)
        if date_col:
            bad_d = [str(int(i) + 2) for i, v in enumerate(df[date_col]) if str(v).strip() and not _is_valid_date_str(v)]
            if bad_d:
                errors.append(f"弥生売上CSVの日付形式が不正な行があります（行: {', '.join(bad_d[:5])}）。")
        if qty_col:
            bad_q = [str(int(i) + 2) for i, v in enumerate(df[qty_col]) if str(v).strip() and _parse_strict_number(v) is None]
            if bad_q:
                errors.append(f"弥生売上CSVの数量が数値でない行があります（行: {', '.join(bad_q[:5])}）。")

    elif det_type == "amazon_seller":
        sku_col = next((c for c in ("SKU", "出品者SKU", "商品コード") if c in df.columns), None)
        if not sku_col:
            errors.append("アマゾンセラーCSVにSKU列が見つかりません。")
        else:
            date_like_skus = [str(v).strip() for v in df[sku_col] if re.match(r"^20\d{6}$", str(v).strip())]
            if date_like_skus:
                errors.append(f"SKU列に8桁日付（{date_like_skus[0]}等）が含まれています。弥生売上CSVを誤投入していないか確認してください。")

    ok = len(errors) == 0
    lbl = TYPE_LABELS.get(det_type, TYPE_LABELS["unknown"])
    return {
        "ok": ok,
        "detected_type": det_type,
        "detected_label": lbl,
        "target_filename": TARGET_FILENAMES.get(det_type, ""),
        "encoding": enc,
        "row_count": row_count,
        "errors": errors,
        "warnings": warnings,
        "summary": _build_summary_text(ok, lbl, row_count, enc, errors, warnings),
    }


def format_error_reason_txt(filename: str, result: Dict[str, Any], checked_at: str = "") -> str:
    """投入箱NG時に『要修正\元ファイル名_エラー理由.txt』（UTF-8 BOM付）へ書く平易な日本語3〜5行を生成。"""
    ts = checked_at or _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    lbl = str(result.get("detected_label") or "不明なファイル")
    errs = list(result.get("errors") or [])
    warns = list(result.get("warnings") or [])
    lines = [
        f"【ファイル検品NGのお知らせ】対象ファイル：{filename}（検品日時：{ts}）",
        f"判定された種類：{lbl}（データ行数：{int(result.get('row_count', 0)):,}行）",
    ]
    if errs:
        lines.append("■ 修正が必要なエラー（配置を停止しました）：" + " ／ ".join(errs[:3]))
    if warns:
        lines.append("■ あわせて確認してほしい注意：" + " ／ ".join(warns[:2]))
    lines.append("■ 対応手順：上記を修正して保存し直し、もう一度『投入箱』フォルダへ入れてください。")
    return "\n".join(lines) + "\n"
