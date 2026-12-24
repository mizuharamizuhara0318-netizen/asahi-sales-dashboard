import os
import re
from datetime import datetime
import pandas as pd

from core.normalizers import (
    clean_cust_name,
    clean_num,
    clean_product_name,
    convert_staff_name,
    _now_jst_safe,
    _infer_fiscal_year_for_month,
)


def _parse_ym_from_filename_or_override(fname, override_ym=None):
    if override_ym:
        m_ov = re.search(r'(20\d{2})\D+(\d{1,2})', str(override_ym))
        if m_ov:
            return int(m_ov.group(1)), int(m_ov.group(2))
    norm_f = str(fname).replace("\\", "/")
    bname = norm_f.rsplit("/", 1)[-1]
    dir_p = norm_f.rsplit("/", 1)[0] if "/" in norm_f else ""

    # 1) ファイル名単体から YYYY年M月 / YYYY-MM / YYYYMM を最優先抽出（親フォルダ「2025年/2025年12月.csv」の誤結合を防止）
    for pat in (
        r'(20\d{2})[年/\-_ ]*(1[0-2]|0?[1-9])月',
        r'(20\d{2})[年/\-_ ]+(1[0-2]|0?[1-9])(?!\d)',
        r'(?<!\d)(20\d{2})(1[0-2]|0[1-9])(?!\d)',
    ):
        m_bn = re.search(pat, bname)
        if m_bn:
            return int(m_bn.group(1)), int(m_bn.group(2))

    # 2) ファイル名に月のみ（例: 2025年/12月.csv）の場合、親フォルダの年と組み合わせる
    m_month_bn = re.search(r'(?<!\d)(1[0-2]|0?[1-9])月', bname)
    if m_month_bn:
        m_i = int(m_month_bn.group(1))
        m_yr_dir = re.search(r'(?:^|/)(20\d{2})年?(?:/|$)', dir_p)
        if m_yr_dir:
            return int(m_yr_dir.group(1)), m_i
        return _infer_fiscal_year_for_month(m_i), m_i

    # 3) パス全体から YYYY/MM を厳密抽出（4桁年の先頭2桁への誤マッチを防止）
    m_full = re.search(r'(20\d{2})[年/\-_ ]+(1[0-2]|0?[1-9])(?:月|(?!\d))', norm_f)
    if m_full:
        return int(m_full.group(1)), int(m_full.group(2))

    m_month_only = re.search(r'(?<!\d)(1[0-2]|0?[1-9])月', norm_f)
    if m_month_only:
        m_i = int(m_month_only.group(1))
        return _infer_fiscal_year_for_month(m_i), m_i
    now_dt = datetime.now()
    return now_dt.year, now_dt.month


def _parse_raw_df_to_standard(df_all):
    if df_all.empty:
        return pd.DataFrame()

    def find_col(candidates, cols):
        for cand in candidates:
            for c in cols:
                if cand == c or cand in c:
                    return c
        return None

    all_cols = [str(c).strip() for c in df_all.columns]
    c_date = find_col(["納品日", "伝票日付", "売上日", "日付"], all_cols)
    c_pcode = find_col(["商品コード", "商品CD", "品番"], all_cols)
    c_pname = find_col(["商品名/入金内容", "商品名", "商品名_摘要", "品名"], all_cols)
    c_cname = find_col(["得意先名称", "得意先名", "納品先", "得意先"], all_cols)
    c_staff = find_col(["担当者コード", "担当者CD", "担当者名", "担当者", "担当", "営業担当"], all_cols)

    res = pd.DataFrame()
    if c_pcode:
        res["商品コード"] = df_all[c_pcode].fillna("").astype(str).str.strip()
    else:
        res["商品コード"] = ""
    if c_pname:
        res["元商品名"] = df_all[c_pname].fillna("").astype(str).str.strip()
        res["商品名"] = df_all[c_pname].fillna("").astype(str).map(clean_product_name)
    else:
        res["元商品名"], res["商品名"] = "", ""
    res["得意先名"] = df_all[c_cname].fillna("").astype(str).str.strip().map(clean_cust_name) if c_cname else ""

    # ★修正：M列（_m_col_staff）または担当者コード列からそのまま変換し、得意先名での書き換えは一切行わない！
    if "_m_col_staff" in df_all.columns:
        res["担当者"] = df_all["_m_col_staff"].fillna("").astype(str).replace("nan", "")
    elif c_staff:
        res["担当者"] = df_all[c_staff].map(convert_staff_name).fillna("").astype(str).replace("nan", "")
    else:
        res["担当者"] = ""

    res["数量"] = df_all["_auto_qty"].fillna(0).astype(int)
    res["単価"] = df_all["_auto_price"].fillna(0).astype(int)
    res["金額"] = df_all["_auto_amt"].fillna(res["数量"] * res["単価"]).astype(int)
    if "_source_file" in df_all.columns:
        res["_source_file"] = df_all["_source_file"].fillna("").astype(str)

    raw_s = df_all[c_date].fillna("").astype(str).str.strip() if c_date else pd.Series([""] * len(df_all))
    clean_date = raw_s.str.replace(r'\.0$', '', regex=True).str.replace(r'[-/.\s年月日]', '', regex=True)
    dt = pd.to_datetime(clean_date, format="%Y%m%d", errors="coerce").fillna(pd.to_datetime(raw_s, errors="coerce"))
    if "_fallback_date" in df_all.columns:
        fb_dt = pd.to_datetime(df_all["_fallback_date"].fillna("").astype(str), format="%Y%m%d", errors="coerce")
        dt = dt.fillna(fb_dt)

    res["日付_dt"] = dt
    res["日付"] = dt.dt.strftime('%Y/%m/%d').fillna("")
    res["年月"] = dt.dt.strftime('%Y年%m月').fillna("")
    res = res[(res["商品コード"] != "") & ~res["商品コード"].isin(["nan", "None"])].copy()
    if "商品名" in res.columns:
        res = res[~res["商品名"].str.contains("送料", na=False)].copy()
    return res


def finalize_sales_df(df, cost_master, code_name_dict=None):
    if df.empty:
        return df
    df["日付_dt"] = pd.to_datetime(df["日付_dt"], errors="coerce")
    for s_col in ["商品コード", "商品名", "元商品名", "得意先名", "担当者", "日付", "年月", "_source_file"]:
        if s_col in df.columns:
            df[s_col] = df[s_col].fillna("").astype(str).replace({"nan": "", "None": ""})
        else:
            df[s_col] = ""

    if code_name_dict:
        mask_same = (df["商品名"] == df["商品コード"]) | (df["商品名"] == "")
        df.loc[mask_same, "商品名"] = df.loc[mask_same, "商品コード"].map(lambda c: code_name_dict.get(c, c))

    if "担当者" in df.columns:
        df["担当者"] = df["担当者"].map(convert_staff_name)

    for n_col in ["数量", "単価", "金額"]:
        if n_col in df.columns:
            df[n_col] = df[n_col].apply(clean_num).round().astype(int)

    if "商品コード" in df.columns:
        df["単価原価"] = df["商品コード"].map(lambda c: cost_master.get(str(c).strip(), 0.0))
        df["原価合計"] = (df["数量"] * df["単価原価"]).round().astype(int)
        df["粗利額"] = df["金額"] - df["原価合計"]
    return df


def _dedupe_amazon_seller_monthly(df_in):
    """
    同一「年月」に複数のアマゾンセラー売上CSV（例: 手動DLの12月.csv と SP-API出力の2026年12月_アマゾンセラー売上.csv、
    または amz_ プレフィックス有無の違い）が混在して二重計上されるのを自動検出し、最新・最優先の1ファイル分のみ残す。
    """
    if df_in is None or df_in.empty or "得意先名" not in df_in.columns or "年月" not in df_in.columns:
        return df_in, False
    mask_amz = df_in["得意先名"].astype(str).eq("アマゾンセラー")
    if not mask_amz.any():
        return df_in, False

    amz_part = df_in[mask_amz].copy()
    other_part = df_in[~mask_amz].copy()
    changed = False
    kept_groups = []

    for ym, grp in amz_part.groupby("年月", sort=False):
        if "_source_file" in grp.columns:
            src_series = grp["_source_file"].fillna("").astype(str).str.strip()
            uniq_srcs = [s for s in src_series.unique() if s]
        else:
            src_series = pd.Series([""] * len(grp), index=grp.index)
            uniq_srcs = []

        # 複数ソースファイルが同一月に混在している場合は最優先の1ファイルだけを残す
        if len(uniq_srcs) > 1:
            changed = True
            best_src = None
            best_score = None
            for sf in uniq_srcs:
                sub_g = grp[src_series == sf]
                norm_sf = re.sub(r'^amz_', '', sf)
                is_sp_api = 1 if ("アマゾンセラー売上" in norm_sf) else 0
                tot_qty = int(sub_g["数量"].apply(clean_num).sum()) if "数量" in sub_g.columns else len(sub_g)
                tot_amt = int(sub_g["金額"].apply(clean_num).sum()) if "金額" in sub_g.columns else 0
                score = (tot_qty, tot_amt, len(sub_g), is_sp_api, norm_sf)
                if best_score is None or score > best_score:
                    best_score = score
                    best_src = sf
            grp = grp[src_series == best_src].copy()
            src_series = grp["_source_file"].fillna("").astype(str).str.strip()

        # _source_file の先頭 amz_ を正規化
        if "_source_file" in grp.columns:
            normed = src_series.map(lambda s: re.sub(r'^amz_', '', s))
            if not normed.equals(src_series):
                grp["_source_file"] = normed
                changed = True

        # 同一(年月, 商品コード)に重複行がある場合は最新/最大行のみ残す
        if "商品コード" in grp.columns and grp["商品コード"].duplicated().any():
            changed = True
            grp = grp.sort_values(by=["数量", "金額"], ascending=[False, False]).drop_duplicates(subset=["商品コード"], keep="first")

        kept_groups.append(grp)

    if not changed:
        return df_in, False
    cleaned_amz = pd.concat(kept_groups, ignore_index=True) if kept_groups else amz_part.iloc[0:0]
    return pd.concat([other_part, cleaned_amz], ignore_index=True), True


def _purge_future_amazon_seller_rows(df_in, ref_dt=None):
    """現在年月(JST)より未来の年月に誤登録されたアマゾンセラー行を自動除去する"""
    if df_in is None or df_in.empty or "得意先名" not in df_in.columns or "年月" not in df_in.columns:
        return df_in, False
    cur_ym = (ref_dt or _now_jst_safe()).strftime("%Y年%m月")
    ym_s = df_in["年月"].fillna("").astype(str).str.strip()
    is_valid_ym = ym_s.str.match(r'^20\d{2}年\d{2}月$', na=False)
    mask_future_amz = df_in["得意先名"].astype(str).eq("アマゾンセラー") & is_valid_ym & (ym_s > cur_ym)
    if not mask_future_amz.any():
        return df_in, False
    return df_in[~mask_future_amz].copy(), True


def _purge_mismatched_year_amazon_seller_rows(df_in):
    """_source_file に明示された YYYY年MM月 と 年月 列が食い違っているアマゾンセラー誤取込行を除去する"""
    if df_in is None or df_in.empty or not all(c in df_in.columns for c in ("得意先名", "年月", "_source_file")):
        return df_in, False
    mask_amz = df_in["得意先名"].astype(str).eq("アマゾンセラー")
    if not mask_amz.any():
        return df_in, False
    bad_mask = pd.Series(False, index=df_in.index)
    amz_sub = df_in[mask_amz]
    for idx_r, ym_v, sf_v in zip(
        amz_sub.index,
        amz_sub["年月"].fillna("").astype(str),
        amz_sub["_source_file"].fillna("").astype(str),
    ):
        m_sf = re.search(r'(20\d{2})[年/\-_ ]*(1[0-2]|0?[1-9])月', sf_v)
        if m_sf:
            exp_ym = f"{int(m_sf.group(1))}年{int(m_sf.group(2)):02d}月"
            if ym_v.strip() and ym_v.strip() != exp_ym:
                bad_mask.at[idx_r] = True
    if not bad_mask.any():
        return df_in, False
    return df_in[~bad_mask].copy(), True


def _is_date_like_sku_series(sku_series):
    """商品コード列の過半数が YYYYMMDD / YYYY-MM-DD 等の日付文字列になっていないか判定する"""
    if sku_series is None:
        return False
    vals = [
        str(v).strip()
        for v in sku_series
        if pd.notna(v) and str(v).strip() not in ("", "nan", "None")
    ]
    if not vals:
        return False
    date_re = re.compile(
        r'^(?:20\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])|20\d{2}[/-](?:0?[1-9]|1[0-2])[/-](?:0?[1-9]|[12]\d|3[01]))$'
    )
    date_hits = sum(1 for v in vals if date_re.match(v))
    return (date_hits / len(vals)) >= 0.5


def _parse_amazon_seller_dataframe(d, fname, override_ym=None):
    """アマゾンセラー売上CSVのDataFrameを検証・整形する（弥生CSV等の誤読を拒否）"""
    if d is None or d.empty:
        return None
    _col_set = {str(c).strip() for c in d.columns}
    if {"キャンペーン名", "キャンペーンID", "合計費用", "ROAS"} & _col_set:
        return None
    if {"伝票日付", "伝票番号", "得意先コード", "得意先名称", "売上日", "納品日"} & _col_set:
        return None

    sku_col = next((c for c in d.columns if str(c).strip().upper() == "SKU"), None)
    qty_col = next(
        (
            c for c in d.columns
            if any(k in str(c) for k in ("点数", "数量", "個数"))
            or any(k in str(c).lower() for k in ("units ordered", "unit ordered", "quantity"))
        ),
        None,
    )
    amt_col = next(
        (
            c for c in d.columns
            if any(k in str(c) for k in ("売上額", "売上金額", "売上", "金額"))
            or any(k in str(c).lower() for k in ("ordered product sales", "product sales"))
        ),
        None,
    )
    has_amz_hint_col = any(
        any(k in str(c) for k in ("ASIN", "セッション", "タイトル", "ページビュー"))
        or any(k in str(c).lower() for k in ("asin", "sessions", "title", "page views"))
        for c in d.columns
    )
    if sku_col is None and qty_col is None and amt_col is None and not has_amz_hint_col:
        return None

    sku_series = (
        d[sku_col].astype(str).str.strip()
        if sku_col is not None
        else (d.iloc[:, 3].astype(str).str.strip() if len(d.columns) >= 4 else d.iloc[:, 0].astype(str).str.strip())
    )
    if _is_date_like_sku_series(sku_series):
        return None

    if qty_col is not None:
        qty_series = d[qty_col].apply(clean_num).astype(int)
    elif len(d.columns) >= 15:
        qty_series = d.iloc[:, 14].apply(clean_num).astype(int)
    elif len(d.columns) >= 3:
        qty_series = d.iloc[:, 2].apply(clean_num).astype(int)
    else:
        qty_series = pd.Series([1] * len(d), index=d.index)

    if amt_col is not None:
        amt_series = (d[amt_col].apply(clean_num) / 1.10).round().astype(int)
    elif len(d.columns) >= 19:
        amt_series = (d.iloc[:, 18].apply(clean_num) / 1.10).round().astype(int)
    elif len(d.columns) >= 2:
        amt_series = (d.iloc[:, 1].apply(clean_num) / 1.10).round().astype(int)
    else:
        return None

    y_i, m_i = _parse_ym_from_filename_or_override(fname, override_ym)
    target_ym = f"{y_i}年{m_i:02d}月"
    try:
        dt_last = pd.Timestamp(year=y_i, month=m_i, day=1) + pd.offsets.MonthEnd(1)
    except Exception:
        dt_last = pd.Timestamp(year=y_i, month=m_i, day=28)

    norm_src_name = re.sub(r'^amz_', '', os.path.basename(str(fname)))
    res = pd.DataFrame({
        "商品コード": sku_series,
        "元商品名": sku_series,
        "商品名": sku_series,
        "得意先名": "アマゾンセラー",
        "担当者": "水原",
        "数量": qty_series,
        "金額": amt_series,
        "日付_dt": dt_last,
        "日付": dt_last.strftime('%Y/%m/%d'),
        "年月": target_ym,
        "_source_file": norm_src_name,
    })
    res = res[res["商品コード"].astype(str).str.strip().ne("") & ~res["商品コード"].astype(str).isin(["nan", "None"])].copy()
    if res.empty or _is_date_like_sku_series(res["商品コード"]):
        return None
    res["単価"] = (res["金額"] / res["数量"].replace(0, 1)).round().astype(int)
    return res


def _is_amazon_monthly_csv_candidate(file_path):
    """ファイルパスがアマゾンセラー月次売上CSV候補かを安全に判定する（'月'単体での弥生CSV誤判定を防止）"""
    norm_p = str(file_path or "").replace("\\", "/")
    bname = os.path.basename(norm_p)
    bname_l = bname.lower()
    if "yayoi" in bname_l:
        return False
    if bname_l.startswith("amz_"):
        return True
    if "アマゾン売上" in norm_p:
        return True
    return any(k in bname_l for k in ("アマゾン", "amazon", "businessreport"))


def _should_replace_amazon_monthly_cache(old_m, new_m):
    """同一月のアマゾンセラーキャッシュを新データで置換してよいか判定する（異常激減・日付誤読の上書きを防止）"""
    if new_m is None or new_m.empty:
        return False
    if "商品コード" in new_m.columns and _is_date_like_sku_series(new_m["商品コード"]):
        return False
    if old_m is None or old_m.empty:
        return True
    if "商品コード" in old_m.columns and _is_date_like_sku_series(old_m["商品コード"]):
        return True

    old_cnt = len(old_m)
    old_qty = int(old_m["数量"].apply(clean_num).sum()) if "数量" in old_m.columns else 0
    old_amt = int(old_m["金額"].apply(clean_num).sum()) if "金額" in old_m.columns else 0
    new_cnt = len(new_m)
    new_qty = int(new_m["数量"].apply(clean_num).sum()) if "数量" in new_m.columns else 0
    new_amt = int(new_m["金額"].apply(clean_num).sum()) if "金額" in new_m.columns else 0

    if (old_cnt, old_qty, old_amt) == (new_cnt, new_qty, new_amt):
        return False
    if old_cnt >= 10 and old_amt >= 10000 and new_cnt < 5 and new_amt < int(old_amt * 0.1):
        return False
    return True


def build_customer_all_products_df(sub_df):
    if sub_df is None or sub_df.empty:
        return pd.DataFrame()
    p_agg = sub_df.groupby(["商品コード", "商品名"]).agg(
        数量=("数量", "sum"), 販売金額=("金額", "sum"), 粗利額=("粗利額", "sum"),
        単価_min=("単価", "min"), 単価_max=("単価", "max")
    ).reset_index().sort_values(by="販売金額", ascending=False)
    p_agg["販売価格帯"] = p_agg.apply(lambda r: f"¥{int(r['単価_min']):,}" if r['単価_min'] == r['単価_max'] else f"¥{int(r['単価_min']):,}〜¥{int(r['単価_max']):,}", axis=1)
    p_agg["粗利率"] = p_agg.apply(lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r['販売金額'] > 0 else "-", axis=1)
    p_agg.insert(0, "順位", range(1, len(p_agg) + 1))
    return p_agg[["順位", "商品コード", "商品名", "数量", "販売価格帯", "販売金額", "粗利額", "粗利率"]]


def build_product_customers_df(sub_df):
    """対象商品の導入会社別集計（導入社数と行数が1対1で一致する集計表）を返す"""
    if sub_df is None or sub_df.empty:
        return pd.DataFrame()
    agg_dict = {
        "販売数": ("数量", "sum"),
        "売上合計金額": ("金額", "sum"),
    }
    if "担当者" in sub_df.columns:
        agg_dict["担当者"] = (
            "担当者",
            lambda s: next(
                (str(x).strip() for x in reversed(list(s)) if pd.notna(x) and str(x).strip() not in ("", "nan", "None")),
                "",
            ),
        )
    cust_agg = sub_df.groupby("得意先名", as_index=False).agg(**agg_dict)
    cust_agg = cust_agg.sort_values(by=["売上合計金額", "販売数"], ascending=[False, False]).reset_index(drop=True)
    tot_cnt = len(cust_agg)
    tot_s = int(cust_agg["売上合計金額"].sum()) if tot_cnt > 0 else 0
    cust_agg["構成比"] = (cust_agg["売上合計金額"] / tot_s * 100).round(1).map(lambda x: f"{x:.1f}%") if tot_s > 0 else "-"
    cust_agg.insert(0, "順位", range(1, tot_cnt + 1))
    disp_cols = [c for c in ["順位", "得意先名", "担当者", "販売数", "売上合計金額", "構成比"] if c in cust_agg.columns]
    return cust_agg[disp_cols].copy()


def _extract_top5_and_other(sub_df):
    if sub_df is None or sub_df.empty:
        return [{"sku": "", "price": 0, "qty": 0, "amt": 0} for _ in range(5)], 0, 0
    agg = sub_df.groupby("商品コード").agg(数量=("数量", "sum"), 金額=("金額", "sum")).reset_index().sort_values(by="金額", ascending=False)
    total_amt = int(agg["金額"].sum())
    top5_df = agg.head(5)
    top5_sum = int(top5_df["金額"].sum())
    other_amt = max(0, total_amt - top5_sum)
    rows = []
    for _, r in top5_df.iterrows():
        q, a = int(r["数量"]), int(r["金額"])
        rows.append({"sku": str(r["商品コード"]), "price": int(round(a / q)) if q > 0 else 0, "qty": q, "amt": a})
    while len(rows) < 5:
        rows.append({"sku": "", "price": 0, "qty": 0, "amt": 0})
    return rows, other_amt, total_amt


def _build_meeting_inventory_alert_summary(logi_map, kakuho_map, hacchu_map, name_map):
    """営業会議トピック＆PPTX用の在庫不足・要発注アラート集計表を生成する"""
    all_skus = sorted(set(list((logi_map or {}).keys()) + list((kakuho_map or {}).keys()) + list((hacchu_map or {}).keys())))
    rows = []
    shortage_cnt = 0
    reorder_cnt = 0
    for sku in all_skus:
        if not sku or sku in ("nan", "None"):
            continue
        l_i = (logi_map or {}).get(sku, {})
        h_i = (hacchu_map or {}).get(sku, {})
        if h_i.get("discontinued") == "処分品":
            continue
        y_res = (kakuho_map or {}).get(sku, h_i.get("sheet_yayoi_res", 0))
        if sku in (logi_map or {}):
            good_q = int(l_i.get("good_qty", 0))
            uninsp_q = int(l_i.get("uninspected_qty", 0))
            inc_q = max(int(l_i.get("incoming_qty", 0)), int(h_i.get("sheet_incoming", 0)))
            wh_s = "/".join(sorted(list(l_i.get("wh_set", set())))) or h_i.get("center", "-")
        else:
            good_q = int(h_i.get("sheet_logi_stock", 0))
            uninsp_q = 0
            inc_q = int(h_i.get("sheet_incoming", 0))
            wh_s = h_i.get("center", "-")
        free_q = (good_q + uninsp_q + inc_q) - int(y_res)
        ord_pt = int(round(h_i.get("order_point", 0)))
        ord_diff = free_q - ord_pt

        if free_q < 0:
            shortage_cnt += 1
            st_lbl = "🚨 確保割れ(不足)"
        elif ord_pt > 0 and ord_diff < 0:
            reorder_cnt += 1
            st_lbl = "⚠️ 要発注検討"
        else:
            continue

        pname = (name_map or {}).get(sku, h_i.get("category", clean_product_name(l_i.get("name", sku))))
        rows.append({
            "判定": st_lbl,
            "倉庫": wh_s,
            "商品コード": sku,
            "商品名": str(pname)[:28],
            "良品在庫": good_q,
            "入荷予定": inc_q,
            "弥生確保数": int(y_res),
            "有効フリー在庫": free_q,
            "発注点": ord_pt,
            "発注検討差": ord_diff,
            "入荷予定日": str(h_i.get("incoming_date", "") or ""),
        })
    alert_df = pd.DataFrame(rows)
    if not alert_df.empty:
        alert_df = alert_df.sort_values(by=["有効フリー在庫", "発注検討差"], ascending=[True, True]).reset_index(drop=True)
    return alert_df, shortage_cnt, reorder_cnt


def build_staff_customers_sales_df(sub_df, sort_by="販売数"):
    """担当者別の会社（得意先）ごとの売れ数・販売金額・粗利内訳を集計する純粋関数"""
    cols = ["順位", "得意先名", "販売数", "販売金額", "粗利額", "粗利率", "取扱品目数", "構成比"]
    if sub_df is None or sub_df.empty or "得意先名" not in sub_df.columns:
        return pd.DataFrame(columns=cols)
    work = sub_df.copy()
    work["得意先名"] = work["得意先名"].fillna("").astype(str).str.strip()
    work = work[work["得意先名"] != ""]
    if work.empty:
        return pd.DataFrame(columns=cols)
    work["数量"] = pd.to_numeric(work["数量"], errors="coerce").fillna(0) if "数量" in work.columns else 0
    work["金額"] = pd.to_numeric(work["金額"], errors="coerce").fillna(0) if "金額" in work.columns else 0
    work["粗利額"] = pd.to_numeric(work["粗利額"], errors="coerce").fillna(0) if "粗利額" in work.columns else 0
    if "商品コード" not in work.columns:
        work["商品コード"] = ""

    agg = work.groupby("得意先名", as_index=False).agg(
        販売数=("数量", "sum"),
        販売金額=("金額", "sum"),
        粗利額=("粗利額", "sum"),
        取扱品目数=("商品コード", "nunique"),
    )
    agg["販売数"] = agg["販売数"].round().astype(int)
    agg["販売金額"] = agg["販売金額"].round().astype(int)
    agg["粗利額"] = agg["粗利額"].round().astype(int)
    agg["取扱品目数"] = agg["取扱品目数"].astype(int)
    tot_amt = int(agg["販売金額"].sum())
    agg["粗利率"] = agg.apply(
        lambda r: f"{(r['粗利額'] / r['販売金額'] * 100):.1f}%" if r["販売金額"] > 0 else "-",
        axis=1,
    )
    agg["構成比"] = (
        (agg["販売金額"] / tot_amt * 100).round(1).map(lambda x: f"{x:.1f}%")
        if tot_amt > 0
        else "0.0%"
    )
    primary_sort = "販売数" if sort_by == "販売数" else "販売金額"
    secondary_sort = "販売金額" if primary_sort == "販売数" else "販売数"
    agg = agg.sort_values(by=[primary_sort, secondary_sort, "得意先名"], ascending=[False, False, True]).reset_index(drop=True)
    agg.insert(0, "順位", range(1, len(agg) + 1))
    return agg[cols]

