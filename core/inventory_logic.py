"""共通在庫集計ロジック（Step A）。

ロジザード在庫CSV（青山・名古屋）を SKU（商品ID）単位で統一集計する純粋関数群。
Streamlit等のUI依存なし。
"""
from __future__ import annotations

import io
from typing import Iterable, Optional, Union

import pandas as pd

COL_SKU = "商品ID"
COL_NAME = "商品名"
COL_WH = "倉庫名"
COL_WH_ID = "倉庫ID"
COL_Q_ID = "品質区分ID"
COL_Q = "品質区分"
COL_STOCK = "在庫数(引当数を含む)"
COL_SCHED_SHIP = "出荷予定数"
COL_AVAIL = "出荷可能数"
COL_INCOMING = "入荷予定数"
COL_BANNED = "出庫禁止数"

NUM_COLS = [COL_STOCK, COL_SCHED_SHIP, COL_AVAIL, COL_INCOMING, COL_BANNED]
ENCODINGS = ("cp932", "utf-8-sig", "utf-8")

Q_GOOD, Q_GOOD_ID = "良品", 1
Q_RESERVED, Q_RESERVED_ID = "在庫確保分", 13
Q_UNINSPECTED, Q_UNINSPECTED_ID = "未検", 2

WAREHOUSE_KEYS = ("aoyama", "nagoya")  # 判定: 青山=倉庫ID1/青山/三重, 名古屋=倉庫ID2/名古屋

AGG_COLUMNS = [
    COL_SKU, COL_NAME,
    "free_stock", "free_stock_aoyama", "free_stock_nagoya",
    "good_total_stock", "scheduled_ship_qty",
    "logizard_reserved_qty", "uninspected_qty", "incoming_qty",
]


def normalize_sku(value) -> str:
    """商品IDを前後空白除去した文字列に正規化する。"""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    return str(value).strip()


def read_inventory_csv(source: Union[str, bytes, io.IOBase]) -> pd.DataFrame:
    """パス／bytes／ファイルライクから在庫CSVを読む（cp932 / utf-8-sig / utf-8 を順に試行）。"""
    if isinstance(source, str):
        with open(source, "rb") as f:
            raw = f.read()
    elif isinstance(source, bytes):
        raw = source
    else:
        raw = source.read()
        if isinstance(raw, str):
            return pd.read_csv(io.StringIO(raw), dtype=str)
    last_err: Optional[Exception] = None
    for enc in ENCODINGS:
        try:
            return pd.read_csv(io.StringIO(raw.decode(enc)), dtype=str)
        except (UnicodeDecodeError, pd.errors.ParserError) as e:
            last_err = e
    raise ValueError(f"在庫CSVの文字コードを判定できません: {last_err}")


def _prepare(df: pd.DataFrame) -> pd.DataFrame:
    """列の正規化（SKU、数値化、良品/確保/未検の判定列付与）。元DataFrameは変更しない。"""
    d = df.copy()
    d[COL_SKU] = d[COL_SKU].map(normalize_sku)
    d = d[d[COL_SKU] != ""]
    for c in NUM_COLS:
        if c not in d.columns:
            d[c] = 0
        d[c] = pd.to_numeric(
            d[c].astype(str).str.replace(",", "", regex=False).str.strip(),
            errors="coerce",
        ).fillna(0)
    if COL_NAME not in d.columns:
        d[COL_NAME] = ""
    if COL_WH not in d.columns:
        d[COL_WH] = ""
    q = d[COL_Q].astype(str).str.strip() if COL_Q in d.columns else pd.Series("", index=d.index)
    qid = (
        pd.to_numeric(d[COL_Q_ID], errors="coerce")
        if COL_Q_ID in d.columns
        else pd.Series(float("nan"), index=d.index)
    )
    d["_good"] = (q == Q_GOOD) | (qid == Q_GOOD_ID)
    d["_reserved"] = (q == Q_RESERVED) | (qid == Q_RESERVED_ID)
    d["_uninsp"] = q.isin((Q_UNINSPECTED, "未検品")) | (qid == Q_UNINSPECTED_ID)
    d[COL_WH] = d[COL_WH].astype(str)
    wid = (
        pd.to_numeric(d[COL_WH_ID], errors="coerce")
        if COL_WH_ID in d.columns
        else pd.Series(float("nan"), index=d.index)
    )
    d["_aoyama"] = (wid == 1) | d[COL_WH].str.contains("青山|三重", na=False)
    d["_nagoya"] = (wid == 2) | d[COL_WH].str.contains("名古屋", na=False)
    return d


def aggregate_inventory(frames: Union[pd.DataFrame, Iterable[pd.DataFrame]]) -> pd.DataFrame:
    """在庫CSV（1つ以上のDataFrame）を SKU 単位に集計する。

    - free_stock: 良品のみの出荷可能数合計（マイナスは保持）
    - free_stock_aoyama / free_stock_nagoya: 倉庫別の良品フリー在庫
    - good_total_stock / scheduled_ship_qty: 良品の在庫数 / 出荷予定数
    - logizard_reserved_qty: 在庫確保分の在庫数
    - uninspected_qty: 未検の在庫数
    - incoming_qty: 全品質区分の入荷予定数合計
    """
    if isinstance(frames, pd.DataFrame):
        frames = [frames]
    frames = list(frames)
    if not frames:
        return pd.DataFrame(columns=AGG_COLUMNS)
    d = _prepare(pd.concat(frames, ignore_index=True))
    if d.empty:
        return pd.DataFrame(columns=AGG_COLUMNS)

    g, z = d["_good"], 0
    d["free_stock"] = d[COL_AVAIL].where(g, z)
    for key in WAREHOUSE_KEYS:
        d[f"free_stock_{key}"] = d["free_stock"].where(d[f"_{key}"], z)
    d["good_total_stock"] = d[COL_STOCK].where(g, z)
    d["scheduled_ship_qty"] = d[COL_SCHED_SHIP].where(g, z)
    d["logizard_reserved_qty"] = d[COL_STOCK].where(d["_reserved"], z)
    d["uninspected_qty"] = d[COL_STOCK].where(d["_uninsp"], z)
    d["incoming_qty"] = d[COL_INCOMING]

    sum_cols = [c for c in AGG_COLUMNS if c not in (COL_SKU, COL_NAME)]
    out = d.groupby(COL_SKU, as_index=False, sort=True).agg(
        {COL_NAME: "first", **{c: "sum" for c in sum_cols}}
    )
    out[sum_cols] = out[sum_cols].astype("int64")
    return out[AGG_COLUMNS]


def attach_cost(
    agg: pd.DataFrame,
    cost_df: pd.DataFrame,
    sku_col: str = COL_SKU,
    cost_col: str = "原価",
) -> pd.DataFrame:
    """order_r 由来の原価を結合する。原価0/欠損は除外せず cost_missing=True を付与。"""
    c = cost_df[[sku_col, cost_col]].copy()
    c[sku_col] = c[sku_col].map(normalize_sku)
    c[cost_col] = pd.to_numeric(c[cost_col], errors="coerce")
    c = c[c[sku_col] != ""].drop_duplicates(subset=sku_col, keep="first")
    c = c.rename(columns={sku_col: COL_SKU, cost_col: "cost"})
    out = agg.merge(c, on=COL_SKU, how="left")
    out["cost_missing"] = out["cost"].isna() | (out["cost"] == 0)
    return out


# ---- Phase 2 準備: 確保データの共通正規化 ----
RESERVATION_SOURCES = ("yayoi", "dashboard")
RESERVATION_COLUMNS = [COL_SKU, "reserved_qty", "source"]


def normalize_reservations(
    df: Optional[pd.DataFrame],
    source: str,
    sku_col: str = COL_SKU,
    qty_col: str = "reserved_qty",
) -> pd.DataFrame:
    """確保データを [商品ID, reserved_qty, source] に正規化する（紐づけロジックは含まない）。"""
    if source not in RESERVATION_SOURCES:
        raise ValueError(f"source は {RESERVATION_SOURCES} のいずれか: {source!r}")
    if df is None or df.empty:
        return pd.DataFrame(columns=RESERVATION_COLUMNS)
    out = pd.DataFrame(
        {
            COL_SKU: df[sku_col].map(normalize_sku),
            "reserved_qty": pd.to_numeric(df[qty_col], errors="coerce").fillna(0),
        }
    )
    out = out[out[COL_SKU] != ""]
    out["source"] = source
    return out.reset_index(drop=True)[RESERVATION_COLUMNS]
