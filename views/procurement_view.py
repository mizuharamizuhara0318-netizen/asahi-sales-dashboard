"""📦 発注検討表（hattyu-dashboard タブ1 の移植 / Step B）。

- 集計・計算は Streamlit 非依存の純粋関数（単体テスト対象）、UI 描画は render_procurement_view のみ。
- 在庫（free_stock / incoming_qty / logizard_reserved_qty）と原価欠損(cost_missing)は
  core/inventory_logic.py の関数で統一（不良・未検の混入防止、重複SKU合算、三重=青山判定）。
- 弥生確保は表示のみ（弥生売上との自動紐づけ・自動差引はしない）。
  次ステップでスマレジ注文との重複注意バッジを足せるよう build_procurement_data(extra_badges=...) を用意。
- 在庫金額（倉庫在庫金額）の計算・表示は行わない。
"""
from __future__ import annotations

import datetime
import io
import json
import math
import os
import re
import unicodedata
import zipfile
from typing import Dict, Iterable, List, Optional, Tuple

import numpy as np
import pandas as pd

from core.inventory_calc import extract_smaregi_kakuho_rows
from core.inventory_logic import (
    COL_SKU,
    aggregate_inventory,
    attach_cost,
    read_inventory_csv,
)

PROCUREMENT_VIEW_NAME = "📦 発注検討表"

# ---- 期（会計年度）定義: 77期 = 2025/7〜2026/6、今期 = 2026/7〜 ----
FY_START = pd.Timestamp("2026-07-01")
KI_NOW_KEY = "今期(26/7〜)"  # テンプレート(JS)側のキーと一致させること
PAST_KI = ["77期", "76期", "75期", "74期"]
KI_BASE_YEAR = 1948  # 期 = 会計年度開始年 - 1948
HISTORY_START = pd.Timestamp("2022-07-01")  # 74期開始
_TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "procurement_tab1.html")


# =============================================================================
# 基本ユーティリティ
# =============================================================================
def is_na_val(val) -> bool:
    if val is None:
        return True
    try:
        if pd.isna(val):
            return True
    except (TypeError, ValueError):
        pass
    return str(val).strip().lower() in ("#n/a", "#ref!", "#div/0!", "#value!", "#name?", "none", "nan", "<na>", "")


def clean_str(val) -> str:
    if is_na_val(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].lstrip("-").isdigit():
        return s[:-2]
    return s


def normalize_code(val) -> str:
    s = clean_str(val).upper()
    return s.replace(" ", "").replace("\u3000", "").replace("－", "-").replace("ー", "-").replace("―", "-")


def to_num(val) -> float:
    if isinstance(val, bool):
        return float(int(val))
    if isinstance(val, (int, float, np.integer, np.floating)):
        v = float(val)
        return 0.0 if (math.isnan(v) or math.isinf(v)) else v
    if is_na_val(val):
        return 0.0
    try:
        s = unicodedata.normalize("NFKC", str(val)).strip()
        s = s.replace("−", "-").replace("ー", "-").replace("―", "-")
        neg = False
        if s.startswith(("▲", "△")):
            neg, s = True, s[1:].strip()
        elif s.startswith("(") and s.endswith(")") and len(s) >= 3:
            neg, s = True, s[1:-1].strip()
        s = s.replace(",", "").replace("%", "").replace("円", "").replace("¥", "").replace("\\", "").strip()
        v = float(s)
        return -abs(v) if neg else v
    except Exception:
        return 0.0


def to_int(val) -> int:
    return int(round(to_num(val)))


def _to_bytes(src) -> Optional[bytes]:
    """bytes / ファイルパス / UploadedFile のいずれかから bytes を得る。"""
    if src is None:
        return None
    if isinstance(src, (bytes, bytearray)):
        return bytes(src)
    if hasattr(src, "getvalue"):
        return src.getvalue()
    if isinstance(src, str) and os.path.exists(src):
        with open(src, "rb") as f:
            return f.read()
    return None


def fix_corrupted_xlsx_filters(xlsx_bytes: bytes) -> io.BytesIO:
    in_mem = io.BytesIO(xlsx_bytes)
    out_mem = io.BytesIO()
    try:
        with zipfile.ZipFile(in_mem, "r") as zin, zipfile.ZipFile(out_mem, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                content = zin.read(item.filename)
                if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                    text = content.decode("utf-8", errors="ignore")
                    text = re.sub(r"<autoFilter[^>]*>.*?</autoFilter>", "", text, flags=re.DOTALL)
                    text = re.sub(r"<autoFilter[^>]*/>", "", text)
                    content = text.encode("utf-8")
                zout.writestr(item, content)
        out_mem.seek(0)
        return out_mem
    except Exception:
        in_mem.seek(0)
        return in_mem


def ki_label_series(dt: pd.Series) -> pd.Series:
    """日付 → 期ラベル（2026/7/1以降は KI_NOW_KEY、それ以前は『NN期』）。"""
    fy = dt.dt.year - (dt.dt.month < 7).astype(int)
    ki = (fy - KI_BASE_YEAR).astype(str) + "期"
    return ki.where(dt < FY_START, KI_NOW_KEY)


# =============================================================================
# 発注検討表.xlsx 読込（マスターシート＋会議履歴）
# =============================================================================

def _extract_excel_row_bg_map(raw_src):
    import io, os, zipfile, colorsys, openpyxl
    import xml.etree.ElementTree as ET
    default_theme = {
        0: "FFFFFF", 1: "000000", 2: "E7E6E6", 3: "44546A",
        4: "5B9BD5", 5: "ED7D31", 6: "A5A5A5", 7: "FFC000",
        8: "4472C4", 9: "70AD47",
    }
    try:
        if isinstance(raw_src, (bytes, bytearray)):
            raw_bytes = bytes(raw_src)
        elif hasattr(raw_src, "read"):
            pos = raw_src.tell() if hasattr(raw_src, "tell") else None
            if hasattr(raw_src, "seek"):
                raw_src.seek(0)
            raw_bytes = raw_src.read()
            if pos is not None and hasattr(raw_src, "seek"):
                raw_src.seek(pos)
        elif isinstance(raw_src, (str, os.PathLike)):
            with open(raw_src, "rb") as f:
                raw_bytes = f.read()
        else:
            return {}
        theme_hex = dict(default_theme)
        try:
            with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
                if "xl/theme/theme1.xml" in zf.namelist():
                    root = ET.fromstring(zf.read("xl/theme/theme1.xml"))
                    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
                    clr = root.find(".//a:clrScheme", ns)
                    if clr is not None:
                        order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
                        for idx, tag in enumerate(order):
                            el = clr.find(f"a:{tag}", ns)
                            if el is not None and len(el):
                                val = el[0].attrib.get("lastClr") or el[0].attrib.get("val")
                                if val and len(val) == 6:
                                    theme_hex[idx] = val.upper()
        except Exception:
            pass
        def _tint(hex6, tint):
            r, g, b = int(hex6[0:2], 16) / 255.0, int(hex6[2:4], 16) / 255.0, int(hex6[4:6], 16) / 255.0
            h_, l_, s_ = colorsys.rgb_to_hls(r, g, b)
            l_ = l_ * (1.0 + tint) if tint < 0 else l_ * (1.0 - tint) + tint
            r2, g2, b2 = colorsys.hls_to_rgb(h_, max(0.0, min(1.0, l_)), s_)
            return f"#{int(round(r2*255)):02X}{int(round(g2*255)):02X}{int(round(b2*255)):02X}"
        def _cell_hex(cell):
            fl = getattr(cell, "fill", None)
            if not fl or fl.fill_type != "solid":
                return ""
            fg = fl.fgColor
            if fg is None:
                return ""
            hx = ""
            if fg.type == "rgb" and isinstance(fg.rgb, str) and len(fg.rgb) >= 6:
                rgb = fg.rgb.upper()
                if rgb not in ("00000000", "FFFFFFFF", "000000"):
                    hx = "#" + rgb[-6:]
            elif fg.type == "theme" and fg.theme in theme_hex:
                hx = _tint(theme_hex[fg.theme], float(fg.tint or 0.0))
            if not hx or len(hx) != 7:
                return ""
            r, g, b = int(hx[1:3], 16), int(hx[3:5], 16), int(hx[5:7], 16)
            if r >= 250 and g >= 250 and b >= 250:
                return ""
            if max(r, g, b) < 120 and (max(r, g, b) - min(r, g, b)) < 20:
                return "#9CA3AF"
            return hx
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
        ws = wb[wb.sheetnames[0]]
        bg_map = {}
        c_sku = 2
        k_hinban = "品番"
        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_col=6)):
            if r_idx == 0:
                for ci, cell in enumerate(row):
                    if str(cell.value or "").strip() == k_hinban:
                        c_sku = ci
                        break
                continue
            if c_sku >= len(row):
                continue
            sku_val = row[c_sku].value
            if not sku_val:
                continue
            sku_s = str(sku_val).strip()
            if not sku_s or sku_s == k_hinban:
                continue
            hx = _cell_hex(row[c_sku])
            if not hx and c_sku > 0:
                hx = _cell_hex(row[c_sku - 1])
            if hx:
                bg_map[normalize_code(sku_s)] = hx
        wb.close()
        return bg_map
    except Exception:
        return {}

def parse_order_master(src) -> Tuple[pd.DataFrame, pd.DataFrame, str, dict]:
    """発注検討表.xlsx から (df_main, df_hist, 前回決定事項の列見出し, extra) を返す。

    extra: z_free_sum / z_sec_sum / nyuka_sum（Excel貼付の在庫・入荷。CSV無し時のフォールバック）、
           lot_map, prod_name_sheet_map, sheet_yayoi_sum, sheet_yayoi_rows
    """
    import openpyxl

    empty = (pd.DataFrame(), pd.DataFrame(), "前回決定事項", {})
    raw = _to_bytes(src)
    if raw is None:
        return empty
    all_sheets: Dict[str, pd.DataFrame] = {}
    row_numfmts: List[List[str]] = []
    try:
        try:
            wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        except Exception:
            wb = openpyxl.load_workbook(fix_corrupted_xlsx_filters(raw), read_only=True, data_only=True)
        req = ["マスター (新) (3)", "在庫貼り付け", "入荷予定貼り付け", "確保貼り付け", "商品一覧表 (3)"]
        digit_sheets = [s for s in wb.sheetnames if str(s).strip().isdigit() and len(str(s).strip()) == 5]
        targets = [s for s in wb.sheetnames if str(s) in req]
        if not any("マスター" in s for s in targets):
            targets.append(wb.sheetnames[0])
        targets.extend(digit_sheets[-5:])  # 会議履歴は直近5シートのみ
        targets = list(dict.fromkeys(targets))
        main_name = "マスター (新) (3)" if "マスター (新) (3)" in targets else next(
            (c for c in reversed(targets) if "マスター" in str(c) or (str(c).strip().isdigit() and len(str(c).strip()) == 5)),
            targets[0],
        )
        for sname in targets:
            ws = wb[sname]
            if sname == main_name:
                vals = []
                for row_cells in ws.iter_rows(values_only=False):
                    vals.append([c.value for c in row_cells])
                    row_numfmts.append([str(getattr(c, "number_format", "") or "") for c in row_cells])
                all_sheets[sname] = pd.DataFrame(vals)
            else:
                all_sheets[sname] = pd.DataFrame(list(ws.iter_rows(values_only=True)))
        wb.close()
    except Exception as _ex:
        import traceback as _tb
        globals()["_LAST_PARSE_ERR"] = (
            f"{type(_ex).__name__}: {_ex} | size={len(raw) if isinstance(raw, (bytes, bytearray)) else -1} "
            f"| head={repr(raw[:16]) if isinstance(raw, (bytes, bytearray)) else type(raw).__name__}\n"
            + _tb.format_exc()[-500:]
        )
        return empty

    target_name = main_name if main_name in all_sheets else list(all_sheets.keys())[0]
    target_df = all_sheets[target_name]
    if target_df.empty:
        return empty

    z_free_sum: Dict[str, int] = {}
    z_sec_sum: Dict[str, int] = {}
    has_zaiko_sheet = "在庫貼り付け" in all_sheets
    if has_zaiko_sheet:
        for vals in all_sheets["在庫貼り付け"].iloc[4:].values:
            if len(vals) > 2 and clean_str(vals[1]):
                c = normalize_code(vals[1])
                z_free_sum[c] = z_free_sum.get(c, 0) + to_int(vals[2])
            if len(vals) > 6 and clean_str(vals[5]):
                c2 = normalize_code(vals[5])
                z_sec_sum[c2] = z_sec_sum.get(c2, 0) + to_int(vals[6])

    nyuka_sum: Dict[str, int] = {}
    if "入荷予定貼り付け" in all_sheets:
        for vals in all_sheets["入荷予定貼り付け"].iloc[4:].values:
            if len(vals) > 2 and clean_str(vals[1]):
                c = normalize_code(vals[1])
                nyuka_sum[c] = nyuka_sum.get(c, 0) + to_int(vals[2])

    lot_map: Dict[str, int] = {}
    prod_name_sheet_map: Dict[str, str] = {}
    if "商品一覧表 (3)" in all_sheets:
        for vals in all_sheets["商品一覧表 (3)"].iloc[2:].values:
            if len(vals) > 6 and clean_str(vals[3]):
                c = normalize_code(vals[3])
                lot_v = to_int(vals[6])
                if lot_v > 0:
                    lot_map[c] = lot_v
                if clean_str(vals[4]):
                    prod_name_sheet_map[c] = clean_str(vals[4])

    sheet_yayoi_sum: Dict[str, int] = {}
    sheet_yayoi_rows: List[dict] = []
    if "確保貼り付け" in all_sheets:
        for idx_k, vals in zip(all_sheets["確保貼り付け"].index[4:], all_sheets["確保貼り付け"].iloc[4:].values):
            if len(vals) > 14 and clean_str(vals[13]) and clean_str(vals[13]) not in ("行ラベル", "総計", "(空白)"):
                c = normalize_code(vals[13])
                q = to_int(vals[14])
                sheet_yayoi_sum[c] = sheet_yayoi_sum.get(c, 0) + q
                sheet_yayoi_rows.append({"受注番号": f"YAYOI-{idx_k:04d}", "得意先名": "弥生確保（確保貼付シート分）",
                                         "商品コード": clean_str(vals[13]), "数量": q})

    header_idx = 0
    for idx in range(min(15, len(target_df))):
        if any("品番" in str(x) for x in target_df.iloc[idx].values):
            header_idx = idx
            break
    h_row = [str(x).replace("\n", "").replace(" ", "").replace("\u3000", "") for x in target_df.iloc[header_idx].values]
    col_map: Dict[str, int] = {}
    for i, c in enumerate(h_row):
        if "商品センター" in c and "center" not in col_map: col_map["center"] = i
        elif "品番" in c and "code" not in col_map: col_map["code"] = i
        elif "商品区分" in c and "name" not in col_map: col_map["name"] = i
        elif "73期" in c and "k73" not in col_map: col_map["k73"] = i
        elif "74期" in c and "k74" not in col_map: col_map["k74"] = i
        elif "75期" in c and "k75" not in col_map: col_map["k75"] = i
        elif "76期" in c and "k76" not in col_map: col_map["k76"] = i
        elif "77期" in c and "k77" not in col_map: col_map["k77"] = i
        elif ("2課発注点" in c or "２課発注点" in c) and "point2" not in col_map: col_map["point2"] = i
        elif "発注点" in c and "point1" not in col_map: col_map["point1"] = i
        elif "在庫数" in c and "roji_stock" not in col_map: col_map["roji_stock"] = i
        elif "入荷予定日" in c and "ndate" not in col_map: col_map["ndate"] = i
        elif "入荷予定" in c and "roji_in" not in col_map: col_map["roji_in"] = i
        elif "ロジザード" in c and ("確保" in c or "在庫確保" in c) and "roji_sec" not in col_map: col_map["roji_sec"] = i
        elif ("在庫確保" in c or "弥生" in c) and "ロジザード" not in c and "丸藤" not in c and "yayoi_sec" not in col_map: col_map["yayoi_sec"] = i
        elif ("フリー在庫" in c or "有効数量" in c) and "free" not in col_map: col_map["free"] = i
        elif "回転率" in c and "rate" not in col_map: col_map["rate"] = i
        elif ("リンベル" in c or "ﾘﾝﾍﾞﾙ" in c) and "rinbell" not in col_map: col_map["rinbell"] = i
        elif "前回決定事項" in c and "prev_dec" not in col_map: col_map["prev_dec"] = i
        elif "決定事項" in c and "curr_dec" not in col_map: col_map["curr_dec"] = i

    g = col_map.get
    c_center, c_code, c_name = g("center", 1), g("code", 2), g("name", 3)
    c_k73, c_k74, c_k75, c_k76, c_k77 = g("k73", 6), g("k74", 7), g("k75", 9), g("k76", 10), g("k77", 11)
    c_p1, c_p2 = g("point1", 14), g("point2", -1)
    c_stock, c_in, c_ndate, c_sec, c_ysec = g("roji_stock", 16), g("roji_in", 17), g("ndate", -1), g("roji_sec", 19), g("yayoi_sec", 20)
    c_rate, c_rin, c_prev, c_curr = g("rate", 26), g("rinbell", 27), g("prev_dec", 28), g("curr_dec", 29)

    raw_h = target_df.iloc[header_idx].values
    prev_col_title = clean_str(raw_h[c_prev]) if c_prev < len(raw_h) and clean_str(raw_h[c_prev]) else "前回決定事項"

    items = []
    for idx in range(header_idx + 1, len(target_df)):
        r = target_df.iloc[idx].values
        if len(r) <= c_code:
            continue
        hinban = clean_str(r[c_code])
        if not hinban or hinban == "品番":
            continue
        cn = normalize_code(hinban)
        k77 = to_int(r[c_k77]) if c_k77 < len(r) and not is_na_val(r[c_k77]) else 0
        p1 = to_int(r[c_p1]) if c_p1 < len(r) and not is_na_val(r[c_p1]) else int(round(k77 / 12 * 5, 0))
        p2 = to_int(r[c_p2]) if 0 <= c_p2 < len(r) and not is_na_val(r[c_p2]) else 0
        stock = max(0, to_int(r[c_stock]) if c_stock < len(r) else 0)
        incoming = to_int(r[c_in]) if c_in < len(r) else 0
        sec = to_int(r[c_sec]) if c_sec < len(r) else 0
        y_sec = to_int(r[c_ysec]) if 0 <= c_ysec < len(r) else 0

        raw_rate = r[c_rate] if c_rate < len(r) else None
        fmt = row_numfmts[idx][c_rate] if (idx < len(row_numfmts) and c_rate < len(row_numfmts[idx])) else ""
        rate_raw = to_num(raw_rate)
        if isinstance(raw_rate, str) and "%" in raw_rate:
            rate_val = int(round(rate_raw, 0))
        elif "%" in fmt:
            rate_val = int(round(rate_raw * 100, 0))
        else:
            rate_val = int(round(rate_raw * 100, 0)) if abs(rate_raw) <= 5.0 else int(round(rate_raw, 0))
        ndate = _clean_arrival_date(r[c_ndate]) if 0 <= c_ndate < len(r) else ""

        items.append({
            "行背景色": "",
            "No": to_int(r[0]) if not is_na_val(r[0]) else idx,
            "商品センター": clean_str(r[c_center]) if c_center < len(r) else "",
            "品番": hinban,
            "品番_正規化": cn,
            "商品区分": clean_str(r[c_name]) if c_name < len(r) else prod_name_sheet_map.get(cn, ""),
            "入数": lot_map.get(cn, 1),
            "73期": to_int(r[c_k73]) if c_k73 < len(r) else 0,
            "74期": to_int(r[c_k74]) if c_k74 < len(r) else 0,
            "75期": to_int(r[c_k75]) if c_k75 < len(r) else 0,
            "76期": to_int(r[c_k76]) if c_k76 < len(r) else 0,
            "77期": k77,
            "今期出荷": 0, "先週売数": 0, "今週売数": 0,
            "新原価": 0, "新原価_精密": 0.0, "原価未設定": True, "cost_missing": True, "最低下代": 0,
            "平均単価": 0, "売上高": 0, "粗利額": 0, "粗利率": 0.0,
            "ABCランク": "C", "新商品": False, "急増": False, "滞留": False, "バッジ表示": "",
            "1課発注点": p1, "2課発注点": p2,
            "良品在庫_ロジザード": stock, "未検在庫_ロジザード": 0,
            "在庫数_ロジザード": stock, "入荷予定数_ロジザード": incoming, "入荷予定日_ロジザード": ndate,
            "確保数_ロジザード": sec, "在庫確保_弥生": y_sec,
            "確保数のズレ": sec - y_sec, "入荷後のフリー在庫": (stock + incoming) - y_sec,
            "発注検討フラグ": (stock + incoming) - y_sec - (p1 + p2),
            "在庫回転率": rate_val,
            "リンベル確保数": clean_str(r[c_rin]) if c_rin < len(r) else "",
            "前回決定事項": clean_str(r[c_prev]) if c_prev < len(r) else "",
            "決定事項": clean_str(r[c_curr]) if c_curr < len(r) else "",
            "発注日": "", "関連会社検索用": "",
        })
    df_main = pd.DataFrame(items)
    # _extract_excel_row_bg_map applied
    if not df_main.empty:
        _bg_map = _extract_excel_row_bg_map(src)
        if _bg_map:
            df_main["行背景色"] = df_main["品番_正規化"].map(_bg_map).fillna("")

    hist_list = []
    for s_name, df_s in all_sheets.items():
        s_str = str(s_name).strip()
        if not (s_str.isdigit() and len(s_str) == 5) or df_s.empty:
            continue
        h_vals = [clean_str(x) for x in df_s.iloc[0].values]
        h_col = next((i for i, c in enumerate(h_vals) if c == "品番"), 2)
        k_cols = [i for i, c in enumerate(h_vals) if c and "決定事項" in c and "前回" not in c]
        s_clean = s_str.lstrip("0")
        if len(s_clean) in (4, 5) and s_clean[0] in ("6", "7", "8", "9"):
            h_year, rest = 2018 + int(s_clean[0]), s_clean[1:]
        else:
            h_year, rest = datetime.date.today().year, s_clean
        dt_str = f"{h_year}-{rest[:2]}-{rest[2:]}" if len(rest) == 4 else (f"{h_year}-0{rest[0]}-{rest[1:]}" if len(rest) == 3 else s_str)
        for r_vals in df_s.iloc[1:].values:
            if len(r_vals) <= h_col:
                continue
            c_val = clean_str(r_vals[h_col])
            if not c_val:
                continue
            for kc in k_cols:
                if kc < len(r_vals) and clean_str(r_vals[kc]) not in ("", "0"):
                    hist_list.append({"会議日": dt_str, "シート": s_str, "品番": c_val, "決定事項": clean_str(r_vals[kc])})
    df_hist = (pd.DataFrame(hist_list).drop_duplicates(subset=["会議日", "品番", "決定事項"])
               if hist_list else pd.DataFrame(columns=["会議日", "シート", "品番", "決定事項"]))
    extra = {"z_free_sum": z_free_sum, "z_sec_sum": z_sec_sum, "nyuka_sum": nyuka_sum, "lot_map": lot_map,
             "prod_name_sheet_map": prod_name_sheet_map, "sheet_yayoi_sum": sheet_yayoi_sum,
             "sheet_yayoi_rows": sheet_yayoi_rows}
    return df_main, df_hist, prev_col_title, extra


def _clean_arrival_date(val) -> str:
    """入荷予定日セル → 表示用文字列（日付型は m/d、数値のみ(数量の誤入力)は空）。"""
    if is_na_val(val):
        return ""
    if isinstance(val, (datetime.datetime, datetime.date, pd.Timestamp)):
        ts = pd.Timestamp(val)
        return f"{ts.month}/{ts.day}"
    s = str(val).strip()
    if re.fullmatch(r"[0-9,.]+", s):
        return ""
    return s


# =============================================================================
# 弥生確保（在庫確保.xlsx）— 表示専用。売上との紐づけ・差引はしない
# =============================================================================
YAYOI_COLUMNS = ["受注番号", "得意先名", "商品コード", "数量", "受注日", "納入期日", "倉庫名", "備考", "担当者名"]


def load_yayoi_reservations(src, fallback_rows: Optional[List[dict]] = None) -> Tuple[pd.DataFrame, str]:
    """在庫確保.xlsx（無ければ発注検討表の『確保貼り付け』）を読み、YAYOI_COLUMNS の DataFrame を返す。"""
    raw = _to_bytes(src)
    df = pd.DataFrame()
    label = ""
    if raw:
        try:
            clean = fix_corrupted_xlsx_filters(raw)
            df_raw = pd.read_excel(clean, sheet_name=0, header=None)
            h_idx = 0
            for i in range(min(20, len(df_raw))):
                row_v = [clean_str(x) for x in df_raw.iloc[i].values]
                if any(k in row_v for k in ["商品コード", "品番", "型番", "得意先名", "得意先名称", "受注残数"]):
                    h_idx = i
                    break
            clean.seek(0)
            cand = pd.read_excel(clean, sheet_name=0, header=h_idx)
            df = _normalize_yayoi_frame(cand)
            label = "在庫確保.xlsx"
        except Exception:
            df = pd.DataFrame()
    if df.empty and fallback_rows:
        df = pd.DataFrame(fallback_rows)
        for c in YAYOI_COLUMNS:
            if c not in df.columns:
                df[c] = ""
        label = "発注検討表内『確保貼り付け』シート"
    if df.empty:
        return pd.DataFrame(columns=YAYOI_COLUMNS + ["品番_正規化"]), label
    df["品番_正規化"] = df["商品コード"].map(normalize_code)
    return df[YAYOI_COLUMNS + ["品番_正規化"]].reset_index(drop=True), label


def _normalize_yayoi_frame(df: pd.DataFrame) -> pd.DataFrame:
    cols_str = [clean_str(c) for c in df.columns]

    def find_col(cands, fallback_idx=None):
        for cand in cands:
            for orig, cs in zip(df.columns, cols_str):
                if cand == cs or cand in cs:
                    return orig
        if fallback_idx is not None and len(df.columns) > fallback_idx:
            return df.columns[fallback_idx]
        return None

    c_code = find_col(["商品コード", "品番", "型番", "機種名"], 13)
    c_qty = find_col(["受注残数", "数量", "確保数", "残数"], 21)
    c_cust = find_col(["得意先名", "得意先名称", "会社名", "得意先"], 5)
    c_ord = find_col(["受注番号", "伝票番号"], 2)
    c_od = find_col(["受注日", "伝票日付"], 1)
    c_dd = find_col(["納入期日", "納期"], 32)
    c_wh = find_col(["倉庫名", "倉庫"], 19)
    c_st = find_col(["担当者", "担当者名", "入力者"], 10)
    c_nt = find_col(["備考", "摘要", "メモ"], 30)
    if c_code is None or c_qty is None:
        return pd.DataFrame()
    d = df[df[c_code].notna()].copy()
    out = pd.DataFrame(index=d.index)
    out["商品コード"] = d[c_code].map(clean_str)
    out["得意先名"] = d[c_cust].map(lambda x: clean_str(x) or "一般確保") if c_cust is not None else "一般確保"
    out["数量"] = d[c_qty].map(lambda x: int(to_num(x)))
    out["受注番号"] = d[c_ord].map(clean_str) if c_ord is not None else ""
    out["受注日"] = d[c_od].map(_fmt_date) if c_od is not None else ""
    out["納入期日"] = d[c_dd].map(_fmt_date) if c_dd is not None else ""
    out["倉庫名"] = d[c_wh].map(clean_str) if c_wh is not None else ""
    out["担当者名"] = d[c_st].map(clean_str) if c_st is not None else ""
    out["備考"] = d[c_nt].map(clean_str) if c_nt is not None else ""
    out = out[~out["商品コード"].isin(["", "商品コード", "品番", "型番", "合計", "総計"])]
    out = out[out["数量"] != 0].copy()
    empty_no = out["受注番号"] == ""
    if empty_no.any():
        out.loc[empty_no, "受注番号"] = [f"K-{i:05d}" for i in range(1, int(empty_no.sum()) + 1)]
    return out.sort_values(["受注日", "納入期日"], ascending=[False, False]).reset_index(drop=True)


def _fmt_date(val) -> str:
    if is_na_val(val):
        return ""
    if isinstance(val, (datetime.datetime, datetime.date, pd.Timestamp)):
        return pd.Timestamp(val).strftime("%Y/%m/%d")
    ts = pd.to_datetime(str(val).strip(), errors="coerce")
    return ts.strftime("%Y/%m/%d") if pd.notna(ts) else clean_str(val)


def build_yayoi_maps(df_yayoi: pd.DataFrame) -> Tuple[Dict[str, int], dict, dict, dict]:
    """弥生確保の (品番別合計, 明細dict, 得意先ランクdict, 検索用会社名dict)。"""
    totals: Dict[str, int] = {}
    detail: dict = {}
    rank: dict = {}
    search: dict = {}
    if df_yayoi is None or df_yayoi.empty:
        return totals, detail, rank, search
    totals = {k: int(v) for k, v in df_yayoi.groupby("品番_正規化")["数量"].sum().items()}
    for code, grp in df_yayoi.groupby("品番_正規化", sort=False):
        detail[code] = [
            {k: (int(v) if k == "数量" else str(v)) for k, v in rec.items()}
            for rec in grp[["受注番号", "得意先名", "数量", "受注日", "納入期日", "倉庫名", "備考", "担当者名"]].to_dict("records")
        ]
        search[code] = " ".join(grp["得意先名"].unique())
        c_rank = (grp.groupby("得意先名", as_index=False)
                  .agg(qty=("数量", "sum"), cnt=("受注番号", "count"), last_dt=("受注日", "max"))
                  .sort_values("qty", ascending=False))
        tot = c_rank["qty"].sum()
        rank[code] = [{
            "得意先名": str(r["得意先名"]), "数量": int(r["qty"]),
            "構成比": f"{round(r['qty'] / tot * 100, 1) if tot > 0 else 0}%",
            "伝票回数": int(r["cnt"]), "最終受注日": str(r["last_dt"] or "—"),
        } for _, r in c_rank.iterrows()]
    return totals, detail, rank, search


# =============================================================================
# 在庫（Step A: core/inventory_logic.py を使用）
# =============================================================================
def load_inventory_agg(sources: Iterable) -> pd.DataFrame:
    """ロジザード在庫CSV（青山・名古屋の path / bytes）を SKU 単位で集計する。

    SKU は normalize_code で正規化してから core.inventory_logic.aggregate_inventory に渡す
    （良品のみフリー在庫・未検/確保の分離・重複SKU合算・三重=青山判定は同関数に統一）。
    """
    frames = []
    for src in sources:
        raw = _to_bytes(src)
        if not raw:
            continue
        try:
            f = read_inventory_csv(raw)
        except Exception:
            continue
        if COL_SKU not in f.columns:
            continue
        f = f.copy()
        f[COL_SKU] = f[COL_SKU].map(normalize_code)
        frames.append(f)
    return aggregate_inventory(frames)


def apply_inventory(df_main: pd.DataFrame, agg: Optional[pd.DataFrame]) -> Tuple[pd.DataFrame, bool]:
    """集計済みロジザード在庫CSVを発注検討表へ反映（商品別POP・AIとロジザード基準で統一）。"""
    if agg is None or agg.empty or df_main.empty:
        return df_main, False
    try:
        from core.inventory_calc import resolve_valid_incoming_qty
    except Exception:
        def resolve_valid_incoming_qty(li, si, nd, ref_dt=None):
            return int(li) if int(li) > 0 else int(si)
    m = agg.drop_duplicates(COL_SKU).set_index(COL_SKU)
    out = df_main.copy()
    # T列『在庫数(引当数を含む)』の良品在庫＋未検在庫を合算（出荷可能数のマイナスは使わず0未満にしない）
    good_s = (
        out["品番_正規化"].map(m["good_total_stock"]).fillna(0).astype(int)
        if "good_total_stock" in m.columns
        else pd.Series(0, index=out.index)
    ).clip(lower=0).astype(int)
    uninsp_s = (
        out["品番_正規化"].map(m["uninspected_qty"]).fillna(0).astype(int)
        if "uninspected_qty" in m.columns
        else pd.Series(0, index=out.index)
    ).clip(lower=0).astype(int)
    out["良品在庫_ロジザード"] = good_s
    out["未検在庫_ロジザード"] = uninsp_s
    out["在庫数_ロジザード"] = (good_s + uninsp_s).astype(int)
    out["確保数_ロジザード"] = out["品番_正規化"].map(m["logizard_reserved_qty"]).fillna(0).astype(int)
    logi_inc_s = out["品番_正規化"].map(m["incoming_qty"]).fillna(0).astype(int) if "incoming_qty" in m.columns else pd.Series(0, index=out.index)
    sheet_inc_s = pd.to_numeric(out["入荷予定数_ロジザード"], errors="coerce").fillna(0).astype(int)
    ndate_s = out["入荷予定日_ロジザード"].fillna("").astype(str) if "入荷予定日_ロジザード" in out.columns else pd.Series("", index=out.index)
    # 未検在庫は在庫数_ロジザードへ含めたため、入荷予定数側での二重加算を防止
    out["入荷予定数_ロジザード"] = [
        int(resolve_valid_incoming_qty(li, si, nd))
        for li, si, nd in zip(logi_inc_s, sheet_inc_s, ndate_s)
    ]
    return out, True


def recompute_stock_flags(df: pd.DataFrame) -> pd.DataFrame:
    """確保ズレ・入荷後フリー在庫・発注検討フラグを再計算する。

    入荷後のフリー在庫 = 在庫数 + 入荷予定数 - 在庫確保(弥生＋スマレジ)
    発注検討フラグ     = 入荷後のフリー在庫 - (1課発注点 + 2課発注点)（マイナスなら要発注）
    """
    out = df.copy()
    out["確保数のズレ"] = out["確保数_ロジザード"] - out["在庫確保_弥生"]
    out["入荷後のフリー在庫"] = (out["在庫数_ロジザード"]
                          + out["入荷予定数_ロジザード"]) - out["在庫確保_弥生"]
    out["発注検討フラグ"] = out["入荷後のフリー在庫"] - (out["1課発注点"] + out["2課発注点"])  # =Z2-O2（マイナス=要発注）
    return out


# =============================================================================
# 原価（cost_missing）・粗利・バッジ
# =============================================================================
def attach_cost_flags(df_main: pd.DataFrame, cost_by_code: Optional[dict]) -> pd.DataFrame:
    """core.inventory_logic.attach_cost で 原価 / cost_missing を付与する（原価0・欠損も行は残す）。"""
    base = pd.DataFrame({COL_SKU: df_main["品番_正規化"].drop_duplicates().tolist()})
    cost_by_code = cost_by_code or {}
    cdf = pd.DataFrame({
        COL_SKU: [normalize_code(k) for k in cost_by_code.keys()],
        "原価": [to_num(v) for v in cost_by_code.values()],
    })
    merged = attach_cost(base, cdf)
    cost_map = {r[COL_SKU]: (0.0 if pd.isna(r["cost"]) else float(r["cost"])) for _, r in merged.iterrows()}
    miss_map = {r[COL_SKU]: bool(r["cost_missing"]) for _, r in merged.iterrows()}
    out = df_main.copy()
    out["新原価_精密"] = out["品番_正規化"].map(cost_map).fillna(0.0).astype(float).round(2)
    out["新原価"] = out["新原価_精密"].round().astype(int)
    out["cost_missing"] = out["品番_正規化"].map(miss_map).fillna(True).astype(bool)
    out["原価未設定"] = out["cost_missing"]
    return out


def compute_profit_columns(df: pd.DataFrame, konki_qty: dict, konki_amt: dict) -> pd.DataFrame:
    """今期の売上高・粗利額・粗利率。cost_missing 行は一覧に残すが粗利は 0（集計から除外）。"""
    out = df.copy()
    q = out["品番_正規化"].map(konki_qty).fillna(0).astype(int)
    amt = out["品番_正規化"].map(konki_amt).fillna(0).astype(float).round().astype(int)
    has_sales = (q != 0) | (amt != 0)
    ok = has_sales & (~out["cost_missing"])
    gross = (amt - (q * out["新原価_精密"]).round()).where(ok, 0).astype(int)
    rate = ((gross / amt.where(amt > 0, np.nan)) * 100).round(1).where(ok & (amt > 0), 0.0).fillna(0.0)
    avg = (amt / q.where(q != 0, np.nan)).round(0).where(has_sales, 0.0).fillna(0.0).astype(int)
    out["今期出荷"] = q
    out["売上高"] = amt.where(has_sales, 0)
    out["粗利額"] = gross
    out["粗利率"] = rate
    out["平均単価"] = avg
    return out


def assign_abc(df: pd.DataFrame) -> pd.Series:
    """粗利額上位75%=A, 92%=B, 他=C（同一品番の重複計上は先頭行のみ）。"""
    uniq = df.drop_duplicates(subset=["品番_正規化"], keep="first").sort_values("粗利額", ascending=False)
    total_pos = uniq.loc[uniq["粗利額"] > 0, "粗利額"].sum()
    abc: Dict[str, str] = {}
    cum = 0
    for code, gp in zip(uniq["品番_正規化"], uniq["粗利額"]):
        if gp <= 0 or total_pos <= 0:
            abc[code] = "C"
            continue
        cum += gp
        ratio = cum / total_pos
        abc[code] = "A" if ratio <= 0.75 else ("B" if ratio <= 0.92 else "C")
    return df["品番_正規化"].map(abc).fillna("C")


def make_badge_str(row, extra: str = "") -> str:
    b = []
    if row["ABCランク"] == "A":
        b.append("👑A")
    elif row["ABCランク"] == "B":
        b.append("B")
    if row["新商品"]:
        b.append("🆕新")
    if row["急増"]:
        b.append("⚡急増")
    if row["滞留"]:
        b.append("❄️滞留")
    if extra:  # 次ステップ: スマレジ注文との重複注意などの追加バッジ
        b.append(extra)
    return " ".join(b) if b else "C"


def apply_trend_flags(df: pd.DataFrame, elapsed_weeks: float) -> pd.DataFrame:
    """新商品 / 急増 / 滞留（在庫数量ベースのみ。在庫金額は使わない）。"""
    out = df.copy()
    konki = out["今期出荷"].astype(int)
    k77 = out["77期"].astype(int)
    out["新商品"] = ((out["74期"] == 0) & (out["75期"] == 0)
                  & ((out["76期"] > 0) | (k77 > 0) | (konki > 0)))
    avg_weekly = np.maximum(np.where(konki > 0, konki / max(elapsed_weeks, 1.0), k77 / 52.0), 10.0)
    w_this, w_prev = out["今週売数"].astype(int), out["先週売数"].astype(int)
    out["急増"] = (w_this >= 30) & (w_this >= np.maximum(w_prev * 1.5, avg_weekly * 1.8))
    out["滞留"] = (out["入荷後のフリー在庫"] >= 1000) & (out["在庫回転率"] <= 15) & (konki == 0)
    return out


# =============================================================================
# 売上集計（既存アプリの売上DataFrame から週次・期別・購入先内訳を作る）
# =============================================================================
def _empty_sales_stats() -> dict:
    return {"this_w_qty": {}, "prev_w_qty": {}, "konki_qty": {}, "konki_amt": {}, "ki_qty_maps": {},
            "comp_map": {}, "det_map": {}, "max_dt": None,
            "this_w_label": "今週(直近7日)", "prev_w_label": "先週(前週7日)",
            "this_w_start": "", "this_w_end": "", "prev_w_start": "", "prev_w_end": ""}


def build_sales_stats(sales_df: Optional[pd.DataFrame], target_codes: Iterable[str]) -> dict:
    """売上DF（日付_dt/商品コード/数量/金額/得意先名/担当者 等）→ 週次・期別集計と購入先POP用マップ。"""
    st_ = _empty_sales_stats()
    if sales_df is None or sales_df.empty or "日付_dt" not in sales_df.columns or "商品コード" not in sales_df.columns:
        return st_
    cols = [c for c in ("日付_dt", "商品コード", "得意先名", "数量", "金額", "担当者", "伝票番号") if c in sales_df.columns]
    d = sales_df[cols]
    if "得意先名" in d.columns:
        d = d[d["得意先名"].astype(str) != "アマゾンセラー"]  # 弥生売上のみ（発注検討表の従来仕様）
    d = d[d["日付_dt"].notna()]
    if d.empty:
        return st_
    max_dt = pd.Timestamp(d["日付_dt"].max()).normalize()
    targets = set(target_codes)
    code_str = d["商品コード"].astype(str)
    mp = {u: normalize_code(u) for u in code_str.unique()}
    d = d.assign(_c=code_str.map(mp))
    d = d[d["_c"].isin(targets) & (d["日付_dt"] >= HISTORY_START)].copy()
    if "得意先名" not in d.columns:
        d["得意先名"] = ""
    if "担当者" not in d.columns:
        d["担当者"] = ""
    d["得意先名"] = d["得意先名"].fillna("").astype(str)
    d["担当者"] = d["担当者"].fillna("").astype(str)
    for _nc in ("数量", "金額"):
        if _nc not in d.columns:
            d[_nc] = 0
        d[_nc] = pd.to_numeric(d[_nc], errors="coerce").fillna(0)
    dt_col = d["日付_dt"] if pd.api.types.is_datetime64_any_dtype(d["日付_dt"]) else pd.to_datetime(d["日付_dt"])
    d["_ki"] = ki_label_series(dt_col)

    this_start = max_dt - pd.Timedelta(days=6)
    prev_start = this_start - pd.Timedelta(days=7)
    prev_end = this_start - pd.Timedelta(days=1)
    dn = dt_col.dt.normalize()
    m_this = (dn >= this_start) & (dn <= max_dt)
    m_prev = (dn >= prev_start) & (dn <= prev_end)
    m_now = d["_ki"] == KI_NOW_KEY

    st_["max_dt"] = max_dt
    st_["this_w_start"], st_["this_w_end"] = this_start.strftime("%Y-%m-%d"), max_dt.strftime("%Y-%m-%d")
    st_["prev_w_start"], st_["prev_w_end"] = prev_start.strftime("%Y-%m-%d"), prev_end.strftime("%Y-%m-%d")
    st_["this_w_label"] = f"今週({this_start:%m/%d}〜{max_dt:%m/%d})"
    st_["prev_w_label"] = f"先週({prev_start:%m/%d}〜{prev_end:%m/%d})"

    def _sum(mask, col):
        return {k: v for k, v in d.loc[mask].groupby("_c")[col].sum().items()}

    st_["this_w_qty"], st_["prev_w_qty"] = _sum(m_this, "数量"), _sum(m_prev, "数量")
    st_["konki_qty"], st_["konki_amt"] = _sum(m_now, "数量"), _sum(m_now, "金額")
    st_["ki_qty_maps"] = {ki: _sum(d["_ki"] == ki, "数量") for ki in PAST_KI}

    voucher = "伝票番号" if "伝票番号" in d.columns else None
    periods = {KI_NOW_KEY: m_now, "THIS_WEEK": m_this, "PREV_WEEK": m_prev, "ALL": pd.Series(True, index=d.index)}
    for ki in PAST_KI:
        periods[ki] = d["_ki"] == ki
    comp_map: dict = {}
    for key, mask in periods.items():
        for code, lst in _build_comp_lists(d.loc[mask], voucher).items():
            comp_map.setdefault(code, {})[key] = lst
    st_["comp_map"] = comp_map

    det = d.sort_values("日付_dt", ascending=False).groupby("_c").head(200)
    det_map: dict = {}
    for c, ki, dt, cust, q, a, stf in zip(det["_c"], det["_ki"], det["日付_dt"], det["得意先名"],
                                          det["数量"], det["金額"], det["担当者"]):
        det_map.setdefault(c, []).append({"期": ki, "日付": pd.Timestamp(dt).strftime("%Y-%m-%d"),
                                          "得意先名": cust, "数量": int(q), "金額": int(round(a)), "担当者": stf})
    st_["det_map"] = det_map
    return st_


def _build_comp_lists(sub: pd.DataFrame, voucher: Optional[str], limit: int = 100) -> dict:
    if sub.empty:
        return {}
    cnt_col, cnt_fn = (voucher, "nunique") if voucher else ("数量", "count")
    agg = (sub.groupby(["_c", "得意先名"], as_index=False)
           .agg(qty=("数量", "sum"), amt=("金額", "sum"), cnt=(cnt_col, cnt_fn), last=("日付_dt", "max")))
    agg["tot"] = agg.groupby("_c")["qty"].transform("sum")
    agg = agg.sort_values(["_c", "qty"], ascending=[True, False]).groupby("_c").head(limit)
    out: dict = {}
    for c, cust, q, a, n, last, tot in zip(agg["_c"], agg["得意先名"], agg["qty"], agg["amt"],
                                           agg["cnt"], agg["last"], agg["tot"]):
        out.setdefault(c, []).append({
            "得意先名": cust, "数量": int(q), "構成比": f"{round(q / tot * 100, 1)}%" if tot > 0 else "—",
            "金額": int(round(a)), "伝票回数": int(n), "最終売上日": pd.Timestamp(last).strftime("%Y-%m-%d"),
        })
    return out


def reconcile_past_ki(df_main: pd.DataFrame, ki_qty_maps: dict, comp_map: dict) -> pd.DataFrame:
    """74〜77期の表の数字とPOP内訳合計をそろえる（77期は売上DB優先、過去期はExcel記録が多ければ差額行を補完）。"""
    out = df_main.copy()
    for ki in PAST_KI:
        k_map = ki_qty_maps.get(ki, {})
        if not k_map:
            continue
        vals = []
        for cn, excel_v in zip(out["品番_正規化"], out[ki]):
            excel_v, csv_v = int(excel_v), int(k_map.get(cn, 0))
            if ki == "77期" and csv_v > 0:
                vals.append(csv_v)
            elif csv_v > 0 and excel_v == 0:
                vals.append(csv_v)
            else:
                vals.append(excel_v)
                if excel_v > csv_v > 0:
                    lst = list(comp_map.setdefault(cn, {}).get(ki, []))
                    lst.append({"得意先名": "📁（売上DB保管前の過去出荷分 / Excel台帳記録分）", "数量": excel_v - csv_v,
                                "構成比": "—", "金額": 0, "伝票回数": 0, "最終売上日": "—"})
                    for item in lst:
                        item["構成比"] = f"{round(item['数量'] / excel_v * 100, 1)}%"
                    comp_map[cn][ki] = lst
        out[ki] = vals
    return out


# =============================================================================
# 集計サマリー・フィルタ（JS applyInstantFilter と同一仕様のPython版）
# =============================================================================
def summarize_procurement(m_df: pd.DataFrame) -> dict:
    """警告・要約用。粗利集計は cost_missing を除外、同一品番の重複計上を除く。"""
    if m_df is None or m_df.empty:
        return {"rows": 0, "need_order": 0, "total_gross_profit": 0, "cost_missing_count": 0,
                "cost_missing_sold_count": 0, "dup_code_rows": 0}
    uniq = m_df.drop_duplicates(subset=["品番_正規化"], keep="first")
    ok = uniq[~uniq["cost_missing"]]
    missing = uniq[uniq["cost_missing"]]
    need_order = int((m_df["発注検討フラグ"] < 0).sum()) if "発注検討フラグ" in m_df.columns else 0
    return {
        "rows": int(len(m_df)),
        "need_order": need_order,
        "total_gross_profit": int(ok["粗利額"].sum()),
        "cost_missing_count": int(len(missing)),
        "cost_missing_sold_count": int((missing["売上高"] > 0).sum()),
        "dup_code_rows": int(len(m_df) - len(uniq)),
    }


FILTER_MODES = ("all", "need_order", "need_order_a", "this_week_sold", "surge", "new_prod",
                "profit_rank", "konki_sold", "zure", "incoming", "secured")


def filter_procurement_rows(df: pd.DataFrame, mode: str = "all", center: str = "すべて", keyword: str = "") -> pd.DataFrame:
    """絞り込み＋並び替え（画面のJS版と同じ条件。単体テスト・CSV用の仕様ミラー）。"""
    m = pd.Series(True, index=df.index)
    if mode == "need_order":
        m &= df["発注検討フラグ"] < 0
    elif mode == "need_order_a":
        m &= (df["発注検討フラグ"] < 0) & (df["ABCランク"] == "A")
    elif mode == "this_week_sold":
        m &= df["今週売数"] > 0
    elif mode == "surge":
        m &= df["急増"].astype(bool)
    elif mode == "new_prod":
        m &= df["新商品"].astype(bool)
    elif mode == "profit_rank":
        m &= df["粗利額"] > 0
    elif mode == "konki_sold":
        m &= df["今期出荷"] > 0
    elif mode == "zure":
        m &= df["確保数のズレ"] != 0
    elif mode == "incoming":
        m &= (df["入荷予定数_ロジザード"] > 0) | (df["入荷予定日_ロジザード"].astype(str) != "")
    elif mode == "secured":
        m &= df["在庫確保_弥生"] > 0
    if center and center != "すべて":
        m &= df["商品センター"] == center
    kw = (keyword or "").strip().lower()
    if kw:
        cols = ["品番", "商品区分", "バッジ表示", "前回決定事項", "決定事項", "関連会社検索用"]
        hay = df[cols].astype(str).agg(" ".join, axis=1).str.lower()
        m &= hay.str.contains(re.escape(kw), na=False)
    out = df[m]
    sort_col = {"this_week_sold": "今週売数", "surge": "今週売数", "profit_rank": "粗利額", "konki_sold": "今期出荷"}.get(mode)
    return out.sort_values(sort_col, ascending=False, kind="stable") if sort_col else out


# =============================================================================
# 全体組み立て
# =============================================================================
DEPT1_STAFF_KEYS = ("小泉", "水原", "西山", "松平", "河端")
DEPT2_STAFF_KEYS = ("鈴木", "穴山", "川村", "田中", "壯太", "壮太", "社長")
DEPT1_ORDER_POINT_EXCLUDED_COOP_VENDORS = (
    "丸藤",
    "トップ産業",
    "カワタキ",
    "くらし企画",
    "清水産業",
    "オバタ",
    "アーネスト",
)
ALLOC_RECENT_START = pd.Timestamp("2025-07-01")


def _is_dept1_coop_vendor(name) -> bool:
    s = clean_str(name)
    if not s:
        return False
    norm = unicodedata.normalize("NFKC", s).replace(" ", "").replace("\u3000", "")
    return any(k in norm for k in DEPT1_ORDER_POINT_EXCLUDED_COOP_VENDORS)


def _classify_staff_dept(name) -> int:
    s = clean_str(name)
    if not s:
        return 0
    for k in DEPT1_STAFF_KEYS:
        if k in s:
            return 1
    for k in DEPT2_STAFF_KEYS:
        if k in s:
            return 2
    if s == "原" or s.startswith("原 ") or s.startswith("原　") or "原壮太" in s or "原壯太" in s:
        return 2
    return 0


def _compute_dept_weight_breakdown(
    sales_df: Optional[pd.DataFrame],
    df_yayoi: Optional[pd.DataFrame],
    target_codes: Iterable[str],
) -> Dict[str, Tuple[float, float, float]]:
    """品番ごとの (1課通常, 2課, 1課生協ベンダー除外分) の重みを算出する。"""
    targets = set(target_codes)
    rec_d1: Dict[str, float] = {}
    rec_d2: Dict[str, float] = {}
    rec_coop: Dict[str, float] = {}
    all_d1: Dict[str, float] = {}
    all_d2: Dict[str, float] = {}
    all_coop: Dict[str, float] = {}
    if (
        sales_df is not None
        and not sales_df.empty
        and "商品コード" in sales_df.columns
        and "担当者" in sales_df.columns
        and "数量" in sales_df.columns
    ):
        cols = [c for c in ("日付_dt", "商品コード", "得意先名", "数量", "担当者") if c in sales_df.columns]
        d = sales_df[cols]
        if "得意先名" in d.columns:
            d = d[d["得意先名"].astype(str) != "アマゾンセラー"]
        if "日付_dt" in d.columns:
            d = d[d["日付_dt"].notna() & (d["日付_dt"] >= HISTORY_START)]
        if not d.empty:
            c_str = d["商品コード"].astype(str)
            c_mp = {u: normalize_code(u) for u in c_str.unique()}
            s_str = d["担当者"].fillna("").astype(str)
            s_mp = {u: _classify_staff_dept(u) for u in s_str.unique()}
            if "得意先名" in d.columns:
                cu_str = d["得意先名"].fillna("").astype(str)
                cu_mp = {u: _is_dept1_coop_vendor(u) for u in cu_str.unique()}
                is_coop = cu_str.map(cu_mp)
            else:
                is_coop = pd.Series(False, index=d.index)
            dept_s = s_str.map(s_mp)
            bucket = np.where(dept_s == 2, 2, np.where(is_coop, 3, np.where(dept_s == 1, 1, 0)))
            d = d.assign(_c=c_str.map(c_mp), _bucket=bucket)
            d = d[d["_c"].isin(targets) & d["_bucket"].isin((1, 2, 3))].copy()
            if not d.empty:
                d["_q"] = pd.to_numeric(d["数量"], errors="coerce").fillna(0.0)
                for (code, bkt), qv in d.groupby(["_c", "_bucket"])["_q"].sum().items():
                    if qv > 0:
                        if bkt == 1:
                            all_d1[code] = float(qv)
                        elif bkt == 2:
                            all_d2[code] = float(qv)
                        else:
                            all_coop[code] = float(qv)
                if "日付_dt" in d.columns:
                    dr = d[d["日付_dt"] >= ALLOC_RECENT_START]
                    if not dr.empty:
                        for (code, bkt), qv in dr.groupby(["_c", "_bucket"])["_q"].sum().items():
                            if qv > 0:
                                if bkt == 1:
                                    rec_d1[code] = float(qv)
                                elif bkt == 2:
                                    rec_d2[code] = float(qv)
                                else:
                                    rec_coop[code] = float(qv)

    kak_d1: Dict[str, float] = {}
    kak_d2: Dict[str, float] = {}
    kak_coop: Dict[str, float] = {}
    if (
        df_yayoi is not None
        and not df_yayoi.empty
        and "品番_正規化" in df_yayoi.columns
        and "担当者名" in df_yayoi.columns
        and "数量" in df_yayoi.columns
    ):
        y_cols = [c for c in ("品番_正規化", "担当者名", "得意先名", "数量") if c in df_yayoi.columns]
        ky = df_yayoi[y_cols].copy()
        ky_dept = ky["担当者名"].map(_classify_staff_dept)
        ky_coop = ky["得意先名"].map(_is_dept1_coop_vendor) if "得意先名" in ky.columns else pd.Series(False, index=ky.index)
        ky["_bucket"] = np.where(ky_dept == 2, 2, np.where(ky_coop, 3, np.where(ky_dept == 1, 1, 0)))
        ky = ky[ky["品番_正規化"].isin(targets) & ky["_bucket"].isin((1, 2, 3))]
        if not ky.empty:
            ky["_q"] = pd.to_numeric(ky["数量"], errors="coerce").fillna(0.0)
            for (code, bkt), qv in ky.groupby(["品番_正規化", "_bucket"])["_q"].sum().items():
                if qv > 0:
                    if bkt == 1:
                        kak_d1[code] = float(qv)
                    elif bkt == 2:
                        kak_d2[code] = float(qv)
                    else:
                        kak_coop[code] = float(qv)

    breakdown: Dict[str, Tuple[float, float, float]] = {}
    for code in targets:
        r1, r2, rc = rec_d1.get(code, 0.0), rec_d2.get(code, 0.0), rec_coop.get(code, 0.0)
        if r1 + r2 + rc > 0:
            s1, s2, sc = r1, r2, rc
        else:
            s1, s2, sc = all_d1.get(code, 0.0), all_d2.get(code, 0.0), all_coop.get(code, 0.0)
        w1_normal = max(0.0, s1) + max(0.0, kak_d1.get(code, 0.0))
        w2 = max(0.0, s2) + max(0.0, kak_d2.get(code, 0.0))
        w1_coop = max(0.0, sc) + max(0.0, kak_coop.get(code, 0.0))
        breakdown[code] = (w1_normal, w2, w1_coop)
    return breakdown


def compute_dept_weights(
    sales_df: Optional[pd.DataFrame],
    df_yayoi: Optional[pd.DataFrame],
    target_codes: Iterable[str],
) -> Dict[str, Tuple[float, float]]:
    breakdown = _compute_dept_weight_breakdown(sales_df, df_yayoi, target_codes)
    return {code: (w1_n + w_c, w2) for code, (w1_n, w2, w_c) in breakdown.items()}


def allocate_dept_order_points(
    df_main: pd.DataFrame,
    dept_weights: Dict[str, Tuple[float, float]],
    dept1_excluded_weights: Optional[Dict[str, float]] = None,
) -> pd.DataFrame:
    if df_main.empty:
        return df_main
    out = df_main.copy()
    excl_map = dept1_excluded_weights or {}
    p1_list, p2_list = [], []
    for cn, raw_p1, raw_p2 in zip(out["品番_正規化"], out["1課発注点"], out["2課発注点"]):
        p1 = int(to_int(raw_p1))
        p2 = int(to_int(raw_p2))
        w1_all, w2 = dept_weights.get(cn, (0.0, 0.0))
        w1_all = max(0.0, float(w1_all))
        w2 = max(0.0, float(w2))
        w_excl = max(0.0, min(w1_all, float(excl_map.get(cn, 0.0))))
        w1_normal = max(0.0, w1_all - w_excl)

        if p1 <= 0:
            p1_list.append(p1)
            p2_list.append(p2)
            continue

        if p2 > 0:
            if w_excl > 0 and w1_all > 0:
                np1 = int(round(p1 * (w1_normal / w1_all)))
            else:
                np1 = p1
            p1_list.append(np1)
            p2_list.append(p2)
            continue

        if w1_all + w2 <= 0 or w2 <= 0:
            base_p1 = p1
            np2 = 0
        elif w1_all <= 0:
            base_p1 = 0
            np2 = p1
        else:
            base_p1 = int(round(p1 * (w1_all / (w1_all + w2))))
            np2 = p1 - base_p1

        if base_p1 > 0 and w_excl > 0 and w1_all > 0:
            np1 = int(round(base_p1 * (w1_normal / w1_all)))
        else:
            np1 = base_p1

        p1_list.append(np1)
        p2_list.append(np2)
    out["1課発注点"] = p1_list
    out["2課発注点"] = p2_list
    return out


def apply_shared_edits(df_main: pd.DataFrame, shared_edits: Optional[dict]) -> pd.DataFrame:
    if df_main.empty or not isinstance(shared_edits, dict) or not shared_edits:
        return df_main
    norm_edits = {}
    for k, v in shared_edits.items():
        if isinstance(v, dict):
            norm_edits[normalize_code(k)] = v
    if not norm_edits:
        return df_main
    out = df_main.copy()
    for idx in out.index:
        cn = out.at[idx, "品番_正規化"]
        ed = norm_edits.get(cn)
        if not ed:
            continue
        if "p1" in ed and ed["p1"] is not None:
            out.at[idx, "1課発注点"] = to_int(ed["p1"])
        if "p2" in ed and ed["p2"] is not None:
            out.at[idx, "2課発注点"] = to_int(ed["p2"])
        if "ndate" in ed and ed["ndate"] is not None:
            out.at[idx, "入荷予定日_ロジザード"] = str(ed["ndate"]).strip()
        if "prev_dec" in ed and ed["prev_dec"] is not None:
            out.at[idx, "前回決定事項"] = str(ed["prev_dec"]).strip()
        if "dec" in ed and ed["dec"] is not None:
            out.at[idx, "決定事項"] = str(ed["dec"]).strip()
        if "odate" in ed and ed["odate"] is not None:
            out.at[idx, "発注日"] = str(ed["odate"]).strip()
    return out


def build_rollover_decision_updates(
    df_main: pd.DataFrame,
    target_skus: Optional[Iterable[str]] = None,
    updated_at: str = "",
    updated_by: str = "staff",
) -> dict:
    """決定事項が入力されている品番だけ『前回決定事項←決定事項／決定事項←空欄』へ移し替える更新辞書を作る。

    - 決定事項が空欄の品番は対象外（元の前回決定事項を消さない）。
    - p1/p2/ndate/odate は含めないため、既存の手動修正は残しつつ自動計算の発注点もロックしない。
    """
    if df_main is None or df_main.empty:
        return {}
    if "品番_正規化" not in df_main.columns or "決定事項" not in df_main.columns:
        return {}
    allowed = {normalize_code(s) for s in target_skus if normalize_code(s)} if target_skus is not None else None
    updates: dict = {}
    for _, row in df_main.iterrows():
        cn = normalize_code(row.get("品番_正規化") or row.get("品番", ""))
        if not cn:
            continue
        if allowed is not None and cn not in allowed:
            continue
        cur_dec = clean_str(row.get("決定事項", ""))
        if not cur_dec:
            continue
        updates[cn] = {
            "sku": clean_str(row.get("品番", "")) or cn,
            "prev_dec": cur_dec,
            "dec": "",
            "updated_at": str(updated_at or ""),
            "updated_by": str(updated_by or "staff"),
        }
    return updates


_SM_KAKUHO_MEM_CACHE: dict = {}


def _find_b2b_cache_path_and_sig():
    _root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    cands = [
        os.path.join("G:\\", "マイドライブ", "売上ダッシュボード", "b2b_orders_cache.json"),
        os.path.join(_root, "_gdrive_sync_cache", "b2b_orders_cache.json"),
        os.path.join("_gdrive_sync_cache", "b2b_orders_cache.json"),
        os.path.join(_root, "b2b_orders_cache.json"),
        "b2b_orders_cache.json",
    ]
    best_p, best_mt, best_sz = None, 0.0, 0
    for cp in cands:
        if cp and os.path.exists(cp):
            try:
                mt = os.path.getmtime(cp)
                if mt > best_mt:
                    best_mt, best_p, best_sz = mt, cp, os.path.getsize(cp)
            except Exception:
                pass
    return best_p, (best_p, round(best_mt, 1), best_sz) if best_p else ("", 0.0, 0)


def _build_cust_to_staff_map_from_sales(sales_df) -> Dict[str, str]:
    if sales_df is None or sales_df.empty:
        return {}
    if "得意先名" not in sales_df.columns or "担当者" not in sales_df.columns:
        return {}
    try:
        sub = sales_df[["得意先名", "担当者"]].dropna()
        sub = sub[sub["担当者"].astype(str).str.strip().ne("")]
        if sub.empty:
            return {}
        return sub.groupby("得意先名")["担当者"].last().to_dict()
    except Exception:
        return {}


def _load_smaregi_kakuho_rows(cust_to_staff_map=None):
    b_path, sig = _find_b2b_cache_path_and_sig()
    if not b_path or not os.path.exists(b_path):
        return pd.DataFrame(columns=YAYOI_COLUMNS + ["品番_正規化"]), ""
    c2s_len = len(cust_to_staff_map) if isinstance(cust_to_staff_map, dict) else 0
    cache_key = (sig, c2s_len)
    cached = _SM_KAKUHO_MEM_CACHE.get(cache_key)
    if cached is not None:
        return cached
    try:
        with open(b_path, "r", encoding="utf-8") as fp:
            data = json.load(fp)
    except Exception:
        return pd.DataFrame(columns=YAYOI_COLUMNS + ["品番_正規化"]), ""
    orders_map = data.get("orders_map") if isinstance(data, dict) else {}
    raw_rows = extract_smaregi_kakuho_rows(orders_map, style="procurement", cust_to_staff_map=cust_to_staff_map)
    rows = []
    for r in raw_rows:
        r_copy = dict(r)
        r_copy["品番_正規化"] = normalize_code(r_copy.get("商品コード", ""))
        rows.append(r_copy)
    if not rows:
        res = (pd.DataFrame(columns=YAYOI_COLUMNS + ["品番_正規化"]), "")
    else:
        df_sm = pd.DataFrame(rows)
        sm_sig = "|".join(sorted(f"{r['受注番号']}:{r['品番_正規化']}:{r['数量']}:{r.get('倉庫名', '')}:{r.get('担当者名', '')}" for r in rows))
        res = (df_sm, sm_sig)
    _SM_KAKUHO_MEM_CACHE.clear()
    _SM_KAKUHO_MEM_CACHE[cache_key] = res
    return res


def _overlay_shared_edits_on_data(base_data: Optional[dict], shared_edits: Optional[dict], df_sm_kk: Optional[pd.DataFrame] = None) -> Optional[dict]:
    if base_data is None:
        return None
    has_edits = isinstance(shared_edits, dict) and bool(shared_edits)
    has_sm = df_sm_kk is not None and not df_sm_kk.empty
    if not has_edits and not has_sm:
        return base_data
    out = dict(base_data)
    m_df = base_data["m_df"].copy()
    if has_sm:
        sm_totals = df_sm_kk.groupby("品番_正規化")["数量"].sum().to_dict()
        _main_skus = set(m_df["品番_正規化"].astype(str))
        _miss_skus = sorted(set(sm_totals.keys()) - _main_skus)
        m_df["在庫確保_弥生"] = m_df["在庫確保_弥生"] + m_df["品番_正規化"].map(sm_totals).fillna(0).astype(int)
        y_det = dict(base_data.get("yayoi_detail") or {})
        y_rk = dict(base_data.get("yayoi_rank") or {})
        sm_cust_by_code = {}
        for code, grp in df_sm_kk.groupby("品番_正規化", sort=False):
            new_recs = [
                {k: (int(v) if k == "数量" else str(v)) for k, v in rec.items()}
                for rec in grp[["受注番号", "得意先名", "数量", "受注日", "納入期日", "倉庫名", "備考", "担当者名"]].to_dict("records")
            ]
            merged_recs = list(y_det.get(code) or []) + new_recs
            y_det[code] = merged_recs
            sm_cust_by_code[code] = " ".join(sorted({str(r["得意先名"]) for r in new_recs if r.get("得意先名")}))
            _tmp_df = pd.DataFrame(merged_recs)
            c_rank = (_tmp_df.groupby("得意先名", as_index=False)
                      .agg(qty=("数量", "sum"), cnt=("受注番号", "count"), last_dt=("受注日", "max"))
                      .sort_values("qty", ascending=False))
            tot = c_rank["qty"].sum()
            y_rk[code] = [{
                "得意先名": str(r["得意先名"]), "数量": int(r["qty"]),
                "構成比": f"{round(r['qty'] / tot * 100, 1) if tot > 0 else 0}%",
                "伝票回数": int(r["cnt"]), "最終受注日": str(r["last_dt"] or "—"),
            } for _, r in c_rank.iterrows()]
        if "関連会社検索用" in m_df.columns:
            m_df["関連会社検索用"] = m_df["関連会社検索用"].astype(str) + " " + m_df["品番_正規化"].map(sm_cust_by_code).fillna("")
        out["yayoi_detail"] = y_det
        out["yayoi_rank"] = y_rk
        _miss_note = f"(表外{len(_miss_skus)}品番)" if _miss_skus else ""
        base_lbl = str(base_data.get("yayoi_label") or "")
        out["yayoi_label"] = (base_lbl + f" ＋ スマレジ{len(sm_totals)}品番{_miss_note}") if (base_lbl and base_lbl != "未検出") else f"スマレジ{len(sm_totals)}品番{_miss_note}"
        out["yayoi_rows"] = int(base_data.get("yayoi_rows", 0)) + int(len(df_sm_kk))
        if _miss_skus:
            out["smaregi_missing_df"] = df_sm_kk[df_sm_kk["品番_正規化"].isin(_miss_skus)][
                [c for c in YAYOI_COLUMNS if c in df_sm_kk.columns]
            ].reset_index(drop=True)
        else:
            out["smaregi_missing_df"] = pd.DataFrame(columns=YAYOI_COLUMNS)
    if has_edits:
        m_df = apply_shared_edits(m_df, shared_edits)
    m_df = recompute_stock_flags(m_df)
    out["m_df"] = m_df
    out["summary"] = summarize_procurement(m_df)
    return out


def build_procurement_data(main_src, kakuho_src, inv_sources, cost_by_code, sales_df,
                           extra_badges: Optional[Dict[str, str]] = None,
                           shared_edits: Optional[dict] = None) -> Optional[dict]:
    """発注検討表の表示データ一式を作る。発注検討表.xlsx が読めなければ None。

    extra_badges: {正規化品番: バッジ文字列}（スマレジ注文との重複注意など、次ステップ用フック）
    """
    df_main, df_hist, prev_title, extra = parse_order_master(main_src)
    if df_main.empty:
        return None

    agg = load_inventory_agg(inv_sources or [])
    df_main, used_csv = apply_inventory(df_main, agg)

    df_yayoi, yayoi_label = load_yayoi_reservations(kakuho_src, extra.get("sheet_yayoi_rows"))
    y_totals, yayoi_detail, yayoi_rank, yayoi_search = build_yayoi_maps(df_yayoi)
    if not df_yayoi.empty:
        pass  # Excel priority
    dept_breakdown = _compute_dept_weight_breakdown(sales_df, df_yayoi, df_main["品番_正規化"].unique())
    dept_weights = {c: (w1_n + w_c, w2) for c, (w1_n, w2, w_c) in dept_breakdown.items()}
    dept1_coop_weights = {c: w_c for c, (_, _, w_c) in dept_breakdown.items() if w_c > 0}
    df_main = allocate_dept_order_points(df_main, dept_weights, dept1_excluded_weights=dept1_coop_weights)
    df_main = apply_shared_edits(df_main, shared_edits)
    df_main = recompute_stock_flags(df_main)

    stats = build_sales_stats(sales_df, df_main["品番_正規化"].unique())
    df_main["先週売数"] = df_main["品番_正規化"].map(stats["prev_w_qty"]).fillna(0).astype(int)
    df_main["今週売数"] = df_main["品番_正規化"].map(stats["this_w_qty"]).fillna(0).astype(int)
    comp_map = stats["comp_map"]
    df_main = reconcile_past_ki(df_main, stats["ki_qty_maps"], comp_map)

    df_main = attach_cost_flags(df_main, cost_by_code)
    df_main = compute_profit_columns(df_main, stats["konki_qty"], stats["konki_amt"])

    ref = stats["max_dt"] if stats["max_dt"] is not None else pd.Timestamp.today().normalize()
    elapsed_weeks = min(max((ref - FY_START).days / 7.0, 1.0), 52.0)
    df_main = apply_trend_flags(df_main, elapsed_weeks)
    df_main["ABCランク"] = assign_abc(df_main)
    eb = extra_badges or {}
    df_main["バッジ表示"] = [make_badge_str(r, eb.get(c, "")) for r, c in
                         zip(df_main.to_dict("records"), df_main["品番_正規化"])]

    comp_names = {c: " ".join(x["得意先名"] for x in kd.get("ALL", [])) for c, kd in comp_map.items()}
    df_main["関連会社検索用"] = (df_main["品番_正規化"].map(yayoi_search).fillna("") + " "
                           + df_main["品番_正規化"].map(comp_names).fillna(""))

    hist: dict = {}
    if df_hist is not None and not df_hist.empty:
        for code, grp in df_hist.groupby("品番", sort=False):
            hist[code] = grp.sort_values("会議日", ascending=False)[["会議日", "決定事項"]].to_dict("records")

    return {
        "m_df": df_main, "prev_title": prev_title, "hist": hist, "stats": stats,
        "yayoi_detail": yayoi_detail, "yayoi_rank": yayoi_rank,
        "inventory_source": "ロジザード在庫CSV（inventory_logic集計）" if used_csv else "発注検討表Excel貼付値（CSV未検出のため参考）",
        "yayoi_label": yayoi_label or "未検出", "yayoi_rows": int(len(df_yayoi)),
        "summary": summarize_procurement(df_main),
    }


# =============================================================================
# HTML 生成（procurement_tab1.html テンプレートへ埋め込み）
# =============================================================================
def _js_json(obj) -> str:
    return json.dumps(obj, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")


def render_html(data: dict, initial_search: str = "") -> str:
    with open(_TEMPLATE_PATH, encoding="utf-8") as f:
        tpl = f.read()
    m_df = data["m_df"]
    stats = data["stats"]
    centers = sorted(x for x in m_df["商品センター"].unique() if x)
    records_json = m_df.to_json(orient="records", force_ascii=False).replace("</", "<\\/")
    repl = {
        "__RECORDS_JSON__": records_json,
        "__CENTERS_JSON__": _js_json(centers),
        "__YAYOI_JSON__": _js_json(data["yayoi_detail"]),
        "__YAYOI_RANK_JSON__": _js_json(data["yayoi_rank"]),
        "__SALES_COMP_JSON__": _js_json(stats["comp_map"]),
        "__SALES_DET_JSON__": _js_json(stats["det_map"]),
        "__HIST_JSON__": _js_json(data["hist"]),
        "__THIS_W_LABEL__": stats["this_w_label"], "__PREV_W_LABEL__": stats["prev_w_label"],
        "__THIS_W_START__": stats["this_w_start"], "__THIS_W_END__": stats["this_w_end"],
        "__PREV_W_START__": stats["prev_w_start"], "__PREV_W_END__": stats["prev_w_end"],
        "__PREV_TITLE_HTML__": data["prev_title"].replace("(", "<br>("),
    }
    for k, v in repl.items():
        tpl = tpl.replace(k, v)
    if initial_search:
        _init_js = (
            "<script>(function(){try{var q=" + _js_json(str(initial_search)) + ";"
            "var el=document.getElementById('js-search-kw');"
            "if(el&&q){el.value=q;el.dispatchEvent(new Event('input',{bubbles:true}));}"
            "}catch(e){}})();</script>"
        )
        tpl = tpl.replace("</body>", _init_js + "</body>") if "</body>" in tpl else (tpl + _init_js)
    return tpl


# =============================================================================
# UI（Streamlit）— 発注検討表が選択されたときだけ呼ばれる
# =============================================================================
_GDRIVE_FETCHER = None


def _get_gdrive_fetcher(st):
    global _GDRIVE_FETCHER
    if _GDRIVE_FETCHER is None:
        @st.cache_data(ttl=600, show_spinner=False, max_entries=2)
        def _fetch_gdrive_file(keyword: str, exact_name: str):
            import io, json, os, tempfile
            if os.name == "nt":
                return None, "", ""
            try:
                folder_id = str(st.secrets.get("folder_id", "")).strip()
                raw_json = st.secrets.get("gcp_service_account_json", "")
                if not folder_id:
                    return None, "", "no folder_id"
                if raw_json:
                    info = json.loads(raw_json, strict=False)
                elif "gcp_service_account" in st.secrets:
                    info = dict(st.secrets["gcp_service_account"])
                else:
                    return None, "", "no service_account"
                from google.oauth2 import service_account
                from googleapiclient.discovery import build
                from googleapiclient.http import MediaIoBaseDownload

                creds = service_account.Credentials.from_service_account_info(
                    info, scopes=["https://www.googleapis.com/auth/drive.readonly"]
                )
                service = build("drive", "v3", credentials=creds, cache_discovery=False)
                esc_kw = keyword.replace("'", chr(92) + "'")
                q = f"'{folder_id}' in parents and name contains '{esc_kw}' and trashed = false"
                res = service.files().list(
                    q=q,
                    fields="files(id, name, mimeType, modifiedTime, shortcutDetails)",
                    orderBy="modifiedTime desc",
                    pageSize=20,
                    supportsAllDrives=True,
                    includeItemsFromAllDrives=True,
                ).execute()
                files = [f for f in res.get("files", []) if f.get("mimeType") != "application/vnd.google-apps.folder"]
                if not files:
                    return None, "", f"not found in folder: {keyword}"
                picked = next((f for f in files if f.get("name") == exact_name), files[0])
                fid = picked["id"]
                mtype = picked.get("mimeType", "")
                mtime = picked.get("modifiedTime", "")
                if mtype == "application/vnd.google-apps.shortcut":
                    sc = picked.get("shortcutDetails") or {}
                    if sc.get("targetId"):
                        fid = sc["targetId"]
                        mtype = sc.get("targetMimeType", mtype)
                buf = io.BytesIO()
                if mtype == "application/vnd.google-apps.spreadsheet":
                    req = service.files().export_media(
                        fileId=fid,
                        mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                else:
                    req = service.files().get_media(fileId=fid, supportsAllDrives=True)
                dl = MediaIoBaseDownload(buf, req)
                done = False
                while not done:
                    _, done = dl.next_chunk()
                data_bytes = buf.getvalue()
                if not data_bytes:
                    return None, "", "empty download"
                out_path = os.path.join(tempfile.gettempdir(), f"proc_gdrive_{exact_name}")
                tmp_path = out_path + ".part"
                with open(tmp_path, "wb") as wf:
                    wf.write(data_bytes)
                os.replace(tmp_path, out_path)
                return out_path, mtime, ""
            except Exception as ex:
                return None, "", f"{type(ex).__name__}: {ex}"
        _GDRIVE_FETCHER = _fetch_gdrive_file
    return _GDRIVE_FETCHER


_PROC_EDITS_LOADER = None


def _get_proc_edits_loader(st):
    global _PROC_EDITS_LOADER
    if _PROC_EDITS_LOADER is None:
        @st.cache_data(ttl=30, show_spinner=False, max_entries=2)
        def _load_edits(_load_fn, nonce: int):
            if _load_fn is None:
                return {}
            try:
                res = _load_fn(prefer_drive=True)
                return res if isinstance(res, dict) else {}
            except Exception:
                return {}
        _PROC_EDITS_LOADER = _load_edits
    return _PROC_EDITS_LOADER


_PROC_TABLE_COMP = None


def _get_proc_table_component():
    global _PROC_TABLE_COMP
    if _PROC_TABLE_COMP is None:
        import streamlit.components.v1 as _components
        _cdir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_proc_table_comp_v1")
        _PROC_TABLE_COMP = _components.declare_component("procurement_table_v1", path=_cdir)
    return _PROC_TABLE_COMP


_BUILDER = None


_HTML_RENDER_CACHE: dict = {}


def _render_html_cached(cache_key: str, data: dict, initial_search: str = "") -> str:
    cached = _HTML_RENDER_CACHE.get(cache_key)
    if cached is not None:
        return cached
    html_s = render_html(data, initial_search=initial_search)
    _HTML_RENDER_CACHE.clear()
    _HTML_RENDER_CACHE[cache_key] = html_s
    return html_s


def _get_cached_builder(st):
    global _BUILDER
    if _BUILDER is None:
        @st.cache_resource(show_spinner="📦 発注検討表を集計中...", max_entries=1)
        def _builder(sig, _args):  # sig 以外はハッシュ対象外（巨大DFの再ハッシュ回避）
            return build_procurement_data(**_args)
        _BUILDER = _builder
    return _BUILDER


def _src_sig(src, label: str):
    if src is None:
        return (label, None)
    if isinstance(src, str):
        try:
            return (label, src, os.path.getmtime(src))
        except OSError:
            return (label, src, 0)
    return (label, getattr(src, "name", ""), len(_to_bytes(src) or b""))


def _format_mobile_kakuho_summary(yayoi_rank_rows=None, yayoi_detail_rows=None, max_items: int = 4) -> str:
    """スマホ発注カード用の弥生・スマレジ在庫確保の得意先内訳テキストを生成する（最大max_items社＋他○社）"""
    pairs = []
    if yayoi_rank_rows:
        for rec in yayoi_rank_rows:
            cname = str(rec.get("得意先名", "") or "").strip() or "得意先未設定"
            qty = to_int(rec.get("数量", 0))
            if qty > 0:
                pairs.append((cname, qty))
    elif yayoi_detail_rows:
        agg: Dict[str, int] = {}
        for rec in yayoi_detail_rows:
            cname = str(rec.get("得意先名", "") or "").strip() or "得意先未設定"
            qty = to_int(rec.get("数量", 0))
            if qty > 0:
                agg[cname] = agg.get(cname, 0) + qty
        pairs = sorted(agg.items(), key=lambda kv: (-kv[1], kv[0]))
    if not pairs:
        return ""
    head = [f"{c}({q:,})" for c, q in pairs[:max_items]]
    rest = len(pairs) - len(head)
    text = " ／ ".join(head)
    if rest > 0:
        text += f" 他{rest}社"
    return text


def _render_mobile_procurement_cards(st, data: dict, jump_sku_q: str = "", client_safe_mode: bool = False) -> None:
    """iPhone 12 mini (375px) 向けの超軽量・発注検討カードビュー（WebSocket 負荷を数MB→数KBへ削減）"""
    import html as _html

    m_df = data.get("m_df")
    if m_df is None or m_df.empty:
        st.info("表示できる発注検討データがありません。")
        return

    s = data.get("summary") or {}
    need_cnt = int(s.get("need_order", 0))
    total_cnt = int(len(m_df))

    st.markdown(
        f"<div style='display:grid; grid-template-columns:1fr 1fr; gap:6px; margin:4px 0 8px 0;'>"
        f"<div style='background:#fef2f2; border:1.5px solid #fca5a5; border-radius:9px; padding:8px 10px;'>"
        f"<div style='font-size:11px; font-weight:700; color:#991b1b;'>🚨 要発注品番</div>"
        f"<div style='font-size:22px; font-weight:900; color:#dc2626;'>{need_cnt:,} 件</div>"
        f"</div>"
        f"<div style='background:#eff6ff; border:1.5px solid #bfdbfe; border-radius:9px; padding:8px 10px;'>"
        f"<div style='font-size:11px; font-weight:700; color:#1e3a8a;'>📦 対象全品番</div>"
        f"<div style='font-size:22px; font-weight:900; color:#1d4ed8;'>{total_cnt:,} 件</div>"
        f"</div></div>",
        unsafe_allow_html=True,
    )

    if jump_sku_q:
        st.session_state["mob_proc_kw_v1"] = jump_sku_q
        st.session_state["mob_proc_mode_v1"] = "all"
    if "mob_proc_mode_v1" not in st.session_state:
        st.session_state["mob_proc_mode_v1"] = "need"
    if st.session_state.pop("_mob_proc_clear_kw", False):
        st.session_state["mob_proc_kw_v1"] = ""
    if "mob_proc_kw_v1" not in st.session_state:
        st.session_state["mob_proc_kw_v1"] = ""
    if "mob_proc_limit_v1" not in st.session_state:
        st.session_state["mob_proc_limit_v1"] = 30

    cur_mode = st.session_state["mob_proc_mode_v1"]
    mf1, mf2 = st.columns(2)
    with mf1:
        st.markdown("<span class='mob-keep-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
        if st.button(
            f"🚨 要発注のみ ({need_cnt})",
            key="mob_proc_btn_need",
            type="primary" if cur_mode == "need" else "secondary",
            use_container_width=True,
        ):
            st.session_state["mob_proc_mode_v1"] = "need"
            st.session_state["mob_proc_limit_v1"] = 30
            st.rerun()
    with mf2:
        if st.button(
            f"📦 全品番 ({total_cnt})",
            key="mob_proc_btn_all",
            type="primary" if cur_mode == "all" else "secondary",
            use_container_width=True,
        ):
            st.session_state["mob_proc_mode_v1"] = "all"
            st.session_state["mob_proc_limit_v1"] = 30
            st.rerun()

    ks1, ks2 = st.columns([4.6, 0.9])
    with ks1:
        st.markdown("<span class='mob-ratio-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
        kw = st.text_input(
            "品番・商品名で絞り込み",
            key="mob_proc_kw_v1",
            placeholder="🔍 品番・商品名・決定事項で絞り込み",
            label_visibility="collapsed",
        )
    with ks2:
        st.markdown("<span class='mob-ratio-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
        if st.button("✕", key="mob_proc_kw_clr", use_container_width=True):
            st.session_state["_mob_proc_clear_kw"] = True
            st.rerun()

    sub = m_df.copy()
    if cur_mode == "need" and "発注検討フラグ" in sub.columns:
        sub = sub[pd.to_numeric(sub["発注検討フラグ"], errors="coerce").fillna(0) < 0]

    kw_s = str(kw or "").strip()
    if kw_s:
        tokens = [t.lower() for t in re.split(r"[\s\u3000]+", kw_s) if t]
        if tokens:
            blob = (
                sub.get("品番", pd.Series("", index=sub.index)).astype(str)
                + " " + sub.get("品番_正規化", pd.Series("", index=sub.index)).astype(str)
                + " " + sub.get("商品区分", pd.Series("", index=sub.index)).astype(str)
                + " " + sub.get("決定事項", pd.Series("", index=sub.index)).astype(str)
                + " " + sub.get("関連会社検索用", pd.Series("", index=sub.index)).astype(str)
            ).str.lower()
            mask = pd.Series(True, index=sub.index)
            for tok in tokens:
                mask &= blob.str.contains(tok, regex=False, na=False)
            sub = sub[mask]

    if "発注検討フラグ" in sub.columns:
        sub = sub.sort_values(by=["発注検討フラグ", "品番"], ascending=[True, True], kind="mergesort")

    hit_cnt = len(sub)
    if hit_cnt == 0:
        st.info("条件に一致する品番がありません。")
        return

    lim = int(st.session_state.get("mob_proc_limit_v1", 30))
    show_df = sub.head(lim)
    st.caption(f"📋 表示中：**{len(show_df):,} / {hit_cnt:,} 件**（発注検討差が小さい順・スマホ軽量版）")

    # 気になる品番を1タップで在庫チャット（4箱カード）へ送るショートカット
    top_sku_opts = ["（品番を選んで4箱在庫チャットへ）"] + [
        f"{str(r.get('品番', '')).strip()} ｜ {str(r.get('商品区分', '')).strip()[:16]}"
        for _, r in show_df.head(30).iterrows()
    ]
    sel_jump = st.selectbox("💬 詳細を見たい品番を在庫チャットで開く", top_sku_opts, key="mob_proc_jump_chat_sel", label_visibility="collapsed")
    if sel_jump and sel_jump != top_sku_opts[0]:
        _jump_sk = sel_jump.split("｜")[0].strip()
        st.session_state["_ai_pending_prompt"] = f"{_jump_sk} の在庫数"
        st.session_state["_ai_pending_fresh"] = True
        st.session_state["_ai_stock_quick_mode"] = True
        st.session_state["active_view_mode"] = "🤖 AI営業アシスタント（チャット抽出）"
        st.session_state["mobile_view_mode_sel"] = "🤖 AI営業アシスタント（チャット抽出）"
        st.session_state["_last_synced_mob_view"] = "🤖 AI営業アシスタント（チャット抽出）"
        st.rerun()

    cards = []
    y_rank_map = data.get("yayoi_rank") or {}
    y_det_map = data.get("yayoi_detail") or {}
    for _, r in show_df.iterrows():
        sku_raw = str(r.get("品番", "") or "").strip()
        norm_sku = str(r.get("品番_正規化") or normalize_code(sku_raw)).strip()
        sku = _html.escape(sku_raw)
        name = _html.escape(str(r.get("商品区分", "") or "").strip())
        center = _html.escape(str(r.get("商品センター", "") or "").strip())
        stock_v = max(0, to_int(r.get("在庫数_ロジザード", 0)))
        good_v = max(0, to_int(r.get("良品在庫_ロジザード", stock_v)))
        uninsp_v = max(0, to_int(r.get("未検在庫_ロジザード", 0)))
        inc_v = to_int(r.get("入荷予定数_ロジザード", 0))
        ndate_v = _html.escape(str(r.get("入荷予定日_ロジザード", "") or "").strip() or "-")
        kk_v = to_int(r.get("在庫確保_弥生", 0))
        free_v = to_int(r.get("入荷後のフリー在庫", 0))
        flag_v = to_int(r.get("発注検討フラグ", 0))
        dec_v = _html.escape(str(r.get("決定事項", "") or "").strip())
        pdec_v = _html.escape(str(r.get("前回決定事項", "") or "").strip())
        odate_v = _html.escape(str(r.get("発注日", "") or "").strip())
        kk_summary_txt = "" if client_safe_mode else _format_mobile_kakuho_summary(
            y_rank_map.get(norm_sku),
            y_det_map.get(norm_sku),
            max_items=4,
        )

        is_need = flag_v < 0
        bd_col = "#fca5a5" if is_need else "#cbd5e1"
        flag_bg = "#dc2626" if is_need else "#16a34a"
        flag_txt = f"🚨 要発注 {flag_v:+,}" if is_need else f"✅ 余裕 {flag_v:+,}"
        kk_val_col = "#dc2626" if kk_v > 0 else "#475569"
        kk_box_bg = "#fef2f2" if kk_v > 0 else "#f8fafc"
        kk_detail_html = (
            f"<div style='margin-top:5px; background:#fff1f2; border:1px solid #fecdd3; border-radius:6px; padding:4px 7px; font-size:11.5px; color:#9f1239; line-height:1.4;'>"
            f"🔒 <b>確保内訳:</b> {_html.escape(kk_summary_txt)}</div>"
            if kk_summary_txt else ""
        )
        memo_parts = []
        if odate_v:
            memo_parts.append(f"📅 発注日: <b>{odate_v}</b>")
        if dec_v:
            memo_parts.append(f"📝 決定: <b>{dec_v}</b>")
        elif pdec_v:
            memo_parts.append(f"📝 前回: {pdec_v}")
        memo_html = (
            f"<div style='margin-top:6px; padding-top:5px; border-top:1px dashed #e2e8f0; font-size:12px; color:#334155;'>{' ｜ '.join(memo_parts)}</div>"
            if memo_parts else ""
        )

        cards.append(
            f"<div style='background:#ffffff; border:1.5px solid {bd_col}; border-radius:10px; padding:9px 11px; margin-bottom:7px; box-shadow:0 1px 2px rgba(15,23,42,0.05);'>"
            f"<div style='display:flex; justify-content:space-between; align-items:flex-start; gap:6px;'>"
            f"<div style='min-width:0;'>"
            f"<div style='font-size:15px; font-weight:900; color:#0f172a;'>{sku} <span style='font-size:11px; font-weight:600; color:#64748b;'>{center}</span></div>"
            f"<div style='font-size:12px; color:#334155; margin-top:1px;'>{name}</div>"
            f"</div>"
            f"<span style='background:{flag_bg}; color:#ffffff; font-size:11.5px; font-weight:800; padding:3px 8px; border-radius:999px; white-space:nowrap;'>{flag_txt}</span>"
            f"</div>"
            f"<div style='display:grid; grid-template-columns:1fr 1fr; gap:5px; margin-top:7px; font-size:12px;'>"
            f"<div style='background:#f8fafc; border-radius:6px; padding:4px 7px; line-height:1.35;'>🏭 良品: <b>{good_v:,}</b><br><span style='color:{'#b45309' if uninsp_v > 0 else '#64748b'};'>📦 未検: <b>{uninsp_v:,}</b></span></div>"
            f"<div style='background:#eff6ff; border-radius:6px; padding:4px 7px;'>🚢 入荷: <b>{inc_v:,}</b>（{ndate_v}）</div>"
            f"<div style='background:#f0fdf4; border-radius:6px; padding:4px 7px;'>✅ 入荷後フリー: <b>{free_v:,}</b></div>"
            f"<div style='background:{kk_box_bg}; border-radius:6px; padding:4px 7px;'>🔒 弥生在庫確保: <b style='color:{kk_val_col};'>{kk_v:,}</b></div>"
            f"</div>"
            f"{kk_detail_html}"
            f"{memo_html}"
            f"</div>"
        )

    st.markdown("".join(cards), unsafe_allow_html=True)

    if hit_cnt > lim:
        if st.button(f"👇 さらに30件表示（残り {hit_cnt - lim:,} 件）", key="mob_proc_more_btn", use_container_width=True):
            st.session_state["mob_proc_limit_v1"] = lim + 30
            st.rerun()

    st.caption("💡 決定事項・発注点の直接編集は PC 画面（🖥️ PC表示へ戻す）から行えます。")


def render_procurement_view(ctx: dict) -> None:
    """ctx: df（売上DF）, cost_master_dict, inv_files（get_inventory_files_info() の戻り値）,
    sync_fn（sync_all_from_gdrive：既存のGoogleドライブ同期）, is_mobile_view"""
    import streamlit as st
    import streamlit.components.v1 as components

    is_mobile_view = bool(ctx.get("is_mobile_view", False))
    client_safe_mode = bool(ctx.get("client_safe_mode", False))
    builder = _get_cached_builder(st)
    inv_files = ctx.get("inv_files") or ((None, 0),) * 4
    (p_ao, _), (p_ng, _), (p_kk, _), (p_hc, _) = inv_files

    up_main = up_kk = up_ao = up_ng = None
    _is_admin_p = (str(ctx.get("auth_role") or "") == "admin")
    if not is_mobile_view:
        head1, head2 = st.columns([1.3, 2.2])
        with head1:
            if st.button("🔄 Googleドライブから最新データを同期", type="primary", key="proc_sync_btn"):
                try:
                    if ctx.get("sync_fn"):
                        ctx["sync_fn"](force=True, ignore_interval=True)  # 既存の認証・同期処理を再利用
                except Exception as e:
                    st.warning(f"同期に失敗しました: {e}")
                _get_gdrive_fetcher(st).clear()
                _get_proc_edits_loader(st).clear()
                _HTML_RENDER_CACHE.clear()
                st.session_state["_proc_reload_nonce"] = int(st.session_state.get("_proc_reload_nonce", 0)) + 1
                builder.clear()
                st.rerun()
        with head2:
            if _is_admin_p:
                with st.expander("📂 手動アップロード（未指定なら Googleドライブ同期済みファイルを使用）", expanded=False):
                    u1, u2 = st.columns(2)
                    up_main = u1.file_uploader("📋 発注検討表.xlsx", type=["xlsx"], key="proc_up_main")
                    up_kk = u2.file_uploader("📑 在庫確保.xlsx", type=["xlsx"], key="proc_up_kk")
                    u3, u4 = st.columns(2)
                    up_ao = u3.file_uploader("🏭 ロジザード在庫CSV（青山）", type=["csv"], key="proc_up_ao")
                    up_ng = u4.file_uploader("🏭 ロジザード在庫CSV（名古屋）", type=["csv"], key="proc_up_ng")

    _gd_fetch = _get_gdrive_fetcher(st)
    _is_fresh_synced = lambda p: bool(
        p and isinstance(p, str) and os.path.exists(p)
        and (os.name == "nt" or "_gdrive_sync_cache" in p.replace("\\", "/"))
    )
    _has_local_hc = _is_fresh_synced(p_hc)
    _has_local_kk = _is_fresh_synced(p_kk)
    _gd_main, _gd_mt, _gd_err = (None, "", "") if (up_main is not None or _has_local_hc) else _gd_fetch("発注検討表", "発注検討表.xlsx")
    _gd_kk, _, _ = (None, "", "") if (up_kk is not None or _has_local_kk) else _gd_fetch("在庫確保", "在庫確保.xlsx")
    if _gd_err and _is_admin_p:
        st.caption(f"Drive direct fetch fallback: {_gd_err}")
    main_src = up_main if up_main is not None else (p_hc if _has_local_hc else (_gd_main or p_hc))
    kk_src = up_kk if up_kk is not None else (p_kk if _has_local_kk else (_gd_kk or p_kk))
    inv_srcs = [s for s in ((up_ao if up_ao is not None else p_ao), (up_ng if up_ng is not None else p_ng)) if s]
    if main_src is None:
        st.error("⚠️ 発注検討表.xlsx が見つかりません。Googleドライブ同期ボタンか、上の手動アップロードをご利用ください。")
        return

    sales_df = ctx.get("df")
    cost = ctx.get("cost_master_dict") or {}
    try:
        _max_dt = str(sales_df["日付_dt"].max()) if sales_df is not None and not sales_df.empty and "日付_dt" in sales_df.columns else ""
    except Exception:
        _max_dt = ""
    load_edits_fn = ctx.get("load_proc_edits_fn")
    save_edits_fn = ctx.get("save_proc_edits_fn")
    edits_nonce = int(st.session_state.get("_proc_edits_nonce", 0))
    shared_edits = _get_proc_edits_loader(st)(load_edits_fn, edits_nonce) if load_edits_fn else {}
    sig = ("t_col_good_uninsp_v4_coop_excl", _src_sig(main_src, "main"), _src_sig(kk_src, "kk"),
           tuple(_src_sig(s, f"inv{i}") for i, s in enumerate(inv_srcs)),
           len(sales_df) if sales_df is not None else 0, _max_dt, len(cost))
    args = {"main_src": main_src, "kakuho_src": kk_src, "inv_sources": inv_srcs,
            "cost_by_code": cost, "sales_df": sales_df}
    base_data = builder(sig, args)
    if callable(ctx.get("sync_b2b_cache_fn")):
        try:
            ctx["sync_b2b_cache_fn"](min_check_interval=60)
        except Exception:
            pass
    _proc_c2s_map = ctx.get("cached_cust_to_staff_map") or _build_cust_to_staff_map_from_sales(sales_df)
    df_sm_kk, _sm_sig = _load_smaregi_kakuho_rows(cust_to_staff_map=_proc_c2s_map)
    data = _overlay_shared_edits_on_data(base_data, shared_edits, df_sm_kk)
    if data is None:
        st.error("⚠️ 『発注検討表.xlsx』を読み込めませんでした。ファイル形式・共有権限を確認してください。")
        _det = globals().get("_LAST_PARSE_ERR", "")
        _sz, _hd = -1, b""
        try:
            import os as _os
            if isinstance(main_src, (str, bytes)) and _os.path.exists(main_src):
                _sz = _os.path.getsize(main_src)
                with open(main_src, "rb") as _f:
                    _hd = _f.read(16)
        except Exception:
            pass
        st.code(f"src={main_src!r}\nsize={_sz}\nhead={_hd!r}\nerr={_det or '(empty df or raw=None)'}")
        builder.clear()
        return

    # ★ スマホ表示時は数MBのPC用巨大HTMLを送らず、超軽量カードビューを描画して WebSocket エラーを根絶
    if is_mobile_view:
        _jump_sku_mob = str(st.session_state.pop("_jump_proc_sku", "") or "").strip()
        _render_mobile_procurement_cards(st, data, jump_sku_q=_jump_sku_mob, client_safe_mode=client_safe_mode)
        return

    s = data["summary"]
    _gp_cap_part = "" if client_safe_mode else f"👑 総粗利(原価登録済のみ): **¥{s['total_gross_profit']:,}** ｜ "
    st.caption(
        f"📦 在庫元: **{data['inventory_source']}** ｜ 📑 確保元(表示のみ): **{data['yayoi_label']}** ({data['yayoi_rows']:,}行) ｜ "
        f"🔥 売上: **既存の売上データ**（〜{data['stats']['this_w_end'] or '未取得'}） ｜ "
        f"{_gp_cap_part}🚨 要発注: **{s['need_order']:,}** 件"
    )
    _sm_miss_df = data.get("smaregi_missing_df")
    if (not client_safe_mode) and isinstance(_sm_miss_df, pd.DataFrame) and not _sm_miss_df.empty:
        _miss_n_sku = int(_sm_miss_df["商品コード"].nunique()) if "商品コード" in _sm_miss_df.columns else len(_sm_miss_df)
        with st.expander(f"⚠️ 発注検討表に掲載されていない品番のスマレジ在庫確保（{_miss_n_sku}品番 / {len(_sm_miss_df)}明細・見落とし防止）", expanded=False):
            st.caption("発注検討表Excelのマスターに未掲載のため下の表には表示されませんが、スマレジ在庫確保フォルダに入っている注文です。")
            st.dataframe(_sm_miss_df, use_container_width=True, hide_index=True)
    if s["dup_code_rows"] > 0:
        st.caption(f"ℹ️ マスター重複品番: {s['dup_code_rows']:,} 行（総粗利は重複除外済）")
    if not inv_srcs:
        st.info("ℹ️ ロジザード在庫CSVが未検出のため、在庫・入荷・確保は発注検討表Excelの貼付値（参考）を表示しています。")

    # --- Direct Table Save & Share (Google Drive) ---
    _rollover_msg = str(st.session_state.pop("_proc_rollover_msg", "") or "").strip()
    if _rollover_msg:
        st.success(_rollover_msg)
    n_saved = len(shared_edits) if isinstance(shared_edits, dict) else 0
    _dec_col_s = data["m_df"]["決定事項"].map(clean_str) if "決定事項" in data["m_df"].columns else pd.Series("", index=data["m_df"].index)
    n_has_dec = int(_dec_col_s.ne("").sum())
    _bar1, _bar2, _bar3 = st.columns([2.5, 1.35, 1.15])
    with _bar1:
        st.caption(
            f"☁️ 表の「決定事項・発注日・1課/2課発注点・入荷予定日」に直接入力（各行の `◀` で前回へ移し替え可）し、「💾 入力を保存・全員共有」ボタン（または Ctrl+S）で Googleドライブ保存＆全員共有されます（現在 {n_saved} 品番共有済み）"
        )
    if not bool(st.session_state.get("_proc_last_save_ok", True)):
        _err_txt = str(st.session_state.get("_proc_last_save_err", "") or "Googleドライブへの書き込みに失敗しました")
        st.error(
            f"🚨 **Googleドライブへの保存に失敗しています（このまま画面更新・コード更新すると入力が消えます）**\n\n"
            f"原因: `{_err_txt}`\n\n"
            f"※ 入力内容は画面の赤い「未保存」ボタンに保持されています。Googleドライブの `procurement_shared_edits.json` の編集権限（サービスアカウントが編集者になっているか）等を確認の上、再度「💾 入力を保存・全員共有」を押してください。"
        )
    with _bar2:
        if save_edits_fn is not None:
            with st.popover(f"◀ 決定事項→前回へ一括移し替え ({n_has_dec})"):
                if n_has_dec <= 0:
                    st.caption("現在、決定事項が入力されている品番はありません。")
                else:
                    st.caption(
                        f"現在「決定事項」が入っている **{n_has_dec:,} 品番** を「前回決定事項」へ移し替え、決定事項欄を空欄にします。"
                        "（決定事項が空欄の品番は、元の前回決定事項をそのまま残します）"
                    )
                    st.caption("※ 表に入力中の未保存内容がある場合は、先に右下の「💾 入力を保存・全員共有」を押してから実行してください。")
                    if st.button("◀ 一括移し替えを実行して全員共有", type="primary", key="proc_rollover_all_dec_btn"):
                        _jst_now = (datetime.datetime.utcnow() + datetime.timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
                        _who = str(ctx.get("auth_role") or "staff")
                        _roll_updates = build_rollover_decision_updates(
                            data["m_df"], updated_at=_jst_now, updated_by=_who
                        )
                        if _roll_updates:
                            _, _ok = save_edits_fn(sku_updates=_roll_updates)
                            _get_err_fn = ctx.get("get_proc_save_err_fn")
                            _save_err_msg = ""
                            if not _ok:
                                try:
                                    _save_err_msg = str(_get_err_fn() or "") if callable(_get_err_fn) else ""
                                except Exception:
                                    _save_err_msg = ""
                                if not _save_err_msg:
                                    _save_err_msg = "Googleドライブへのアップロードが False を返しました"
                            st.session_state["_proc_last_save_ok"] = bool(_ok)
                            st.session_state["_proc_last_save_err"] = _save_err_msg
                            if _ok:
                                st.session_state["_proc_rollover_msg"] = (
                                    f"✅ {len(_roll_updates):,} 品番の決定事項を「前回決定事項」へ移し替えて保存・全員共有しました。"
                                )
                            st.session_state["_proc_edits_nonce"] = edits_nonce + 1
                            st.session_state["_proc_reload_nonce"] = int(st.session_state.get("_proc_reload_nonce", 0)) + 1
                            _get_proc_edits_loader(st).clear()
                            _HTML_RENDER_CACHE.clear()
                            st.rerun()
    with _bar3:
        if save_edits_fn is not None and n_saved > 0 and ctx.get("auth_role") == "admin":
            with st.popover("🗑️ 共有メモを全件リセット"):
                st.caption("会議後に新しい発注検討表Excelへ切り替える際に使います。")
                if st.button("全件クリアを実行", type="primary", key="proc_clear_all_direct_btn"):
                    save_edits_fn(clear_all=True)
                    st.session_state["_proc_edits_nonce"] = edits_nonce + 1
                    st.session_state["_proc_reload_nonce"] = int(st.session_state.get("_proc_reload_nonce", 0)) + 1
                    _get_proc_edits_loader(st).clear()
                    st.rerun()

    _jump_sku_q = str(st.session_state.pop("_jump_proc_sku", "") or "").strip()
    if _jump_sku_q:
        st.info(f"🔍 商品POPから **{_jump_sku_q}** で絞り込み表示中（検索欄を消すと全件に戻ります）")
    _reload_nonce = int(st.session_state.get("_proc_reload_nonce", 0))
    _render_key = json.dumps(
        {
            "v": "t_col_good_uninsp_v5_prev_dec",
            "main": _src_sig(main_src, "main"),
            "kk": _src_sig(kk_src, "kk"),
            "inv": [_src_sig(s, f"inv{i}") for i, s in enumerate(inv_srcs)],
            "sales_len": len(sales_df) if sales_df is not None else 0,
            "max_dt": _max_dt,
            "reload_nonce": _reload_nonce,
            "sm_sig": _sm_sig,
            "jump_sku": _jump_sku_q,
        },
        ensure_ascii=False,
        default=str,
    )
    _proc_comp = _get_proc_table_component()
    _edits_sig = ""
    if isinstance(shared_edits, dict) and shared_edits:
        _edits_sig = f"{len(shared_edits)}:{max((str(v.get('updated_at', '')) for v in shared_edits.values() if isinstance(v, dict)), default='')}"
    _html_cache_key = f"{_render_key}|ed:{edits_nonce}:{_edits_sig}"
    _comp_ret = _proc_comp(
        html=_render_html_cached(_html_cache_key, data, initial_search=_jump_sku_q),
        render_key=_render_key,
        height=660,
        ack_save_id=str(st.session_state.get("_proc_last_save_id", "")),
        ack_ok=bool(st.session_state.get("_proc_last_save_ok", True)),
        ack_err=str(st.session_state.get("_proc_last_save_err", "")),
        key="proc_table_interactive_v1",
    )
    if (
        save_edits_fn is not None
        and isinstance(_comp_ret, dict)
        and _comp_ret.get("save_id")
        and str(_comp_ret.get("save_id")) != str(st.session_state.get("_proc_last_save_id", ""))
    ):
        _sid = str(_comp_ret.get("save_id"))
        _raw_ed = _comp_ret.get("edits") or {}
        if isinstance(_raw_ed, dict) and _raw_ed:
            _jst_now = (datetime.datetime.utcnow() + datetime.timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
            _who = str(ctx.get("auth_role") or "staff")
            _updates = {}
            for _k, _v in _raw_ed.items():
                if not isinstance(_v, dict):
                    continue
                _cn = normalize_code(_k)
                if not _cn:
                    continue
                _upd_rec = {
                    "sku": clean_str(_v.get("sku") or _k),
                    "p1": to_int(_v.get("p1", 0)),
                    "p2": to_int(_v.get("p2", 0)),
                    "ndate": clean_str(_v.get("ndate", "")),
                    "dec": clean_str(_v.get("dec", "")),
                    "odate": clean_str(_v.get("odate", "")),
                    "updated_at": _jst_now,
                    "updated_by": _who,
                }
                if "prev_dec" in _v and _v.get("prev_dec") is not None:
                    _upd_rec["prev_dec"] = clean_str(_v.get("prev_dec", ""))
                _updates[_cn] = _upd_rec
            if _updates:
                _, _ok = save_edits_fn(sku_updates=_updates)
                _get_err_fn = ctx.get("get_proc_save_err_fn")
                _save_err_msg = ""
                if not _ok:
                    try:
                        _save_err_msg = str(_get_err_fn() or "") if callable(_get_err_fn) else ""
                    except Exception:
                        _save_err_msg = ""
                    if not _save_err_msg:
                        _save_err_msg = "Googleドライブへのアップロードが False を返しました"
                st.session_state["_proc_last_save_id"] = _sid
                st.session_state["_proc_last_save_ok"] = bool(_ok)
                st.session_state["_proc_last_save_err"] = _save_err_msg
                st.session_state["_proc_edits_nonce"] = edits_nonce + 1
                _get_proc_edits_loader(st).clear()
                st.rerun()

