# -*- coding: utf-8 -*-
"""
アマゾン日別注文数＆利益計算出力ビュー
(app.py から Step 3-10 として分離)
"""
from datetime import datetime, timedelta
import glob
import io
import json
import os
import re
import time

import pandas as pd
import streamlit as st

from core.normalizers import (
    _infer_fiscal_year_for_month,
    _now_jst_safe,
    clean_num,
)
from views.amazon_orders_view import (
    load_amz_order_detail_df,
    load_amz_order_summary_df,
)


def parse_month_day_from_csv_name(fname, default_month=None):
    bname = os.path.basename(fname)
    # Amazonセラーセントラル標準の BusinessReport-DD-MM-YY.csv はダウンロード日（日-月-年）であり
    # MM-DD として誤認しないよう除外（アップロード時に明示的な対象日を指定して {M}-{D}.csv 保存する）
    if re.match(r'^BusinessReport[-_]\d{2}[-_]\d{2}[-_]\d{2,4}\.csv$', bname, re.IGNORECASE):
        return None, None
    m_ymd = re.search(r'20\d{2}[年/\-_](\d{1,2})[月/\-_](\d{1,2})', bname)
    if m_ymd: return int(m_ymd.group(1)), int(m_ymd.group(2))
    m_md = re.search(r'(?<!\d)(\d{1,2})[月/\-_](\d{1,2})(?!\d)', bname)
    if m_md: return int(m_md.group(1)), int(m_md.group(2))
    m_d = re.search(r'^(\d{1,2})日?\.csv$', bname, re.IGNORECASE)
    if m_d and default_month: return int(default_month), int(m_d.group(1))
    return None, None

def parse_ymd_from_daily_csv_path(fpath, default_year=None, default_month=None):
    """
    日別CSVのフルパス（例: アマゾン売上/日別/2026年/12月/12-3.csv や 2025年/5月/5.csv）から
    (year, month, day) を正確に抽出する。
    """
    norm_p = str(fpath).replace("\\", "/")
    bname = norm_p.rsplit("/", 1)[-1]
    dir_p = norm_p.rsplit("/", 1)[0] if "/" in norm_p else ""
    if re.match(r'^BusinessReport[-_]\d{2}[-_]\d{2}[-_]\d{2,4}\.csv$', bname, re.IGNORECASE):
        return None, None, None

    # フォルダパスから年・月を抽出（例: .../2025年/11月/... または .../2025/11/...）
    y_path, m_path = None, None
    m_yp = re.search(r'(?:^|/)(20\d{2})年?(?:/|$)', dir_p)
    if m_yp:
        y_path = int(m_yp.group(1))
    m_mp = re.search(r'(?:^|/)(1[0-2]|0?[1-9])月(?:/|$)', dir_p)
    if m_mp:
        m_path = int(m_mp.group(1))

    # ファイル名から年月日を抽出
    m_ymd = re.search(r'(20\d{2})[年/\-_](\d{1,2})[月/\-_](\d{1,2})', bname)
    if m_ymd:
        y_i, m_i, d_i = int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3))
        if 1 <= m_i <= 12 and 1 <= d_i <= 31:
            return y_i, m_i, d_i

    m_md = re.search(r'(?<!\d)(\d{1,2})[月/\-_](\d{1,2})日?(?!\d)', bname)
    if m_md:
        m_i, d_i = int(m_md.group(1)), int(m_md.group(2))
        if 1 <= m_i <= 12 and 1 <= d_i <= 31:
            y_res = y_path if y_path is not None else default_year
            if y_res is None and os.path.exists(fpath):
                try:
                    mt_d = (datetime.utcfromtimestamp(os.path.getmtime(fpath)) + timedelta(hours=9)).date()
                    y_res = mt_d.year
                    if m_i == 12 and mt_d.month == 1:
                        y_res -= 1
                    elif m_i == 1 and mt_d.month == 12:
                        y_res += 1
                except Exception:
                    y_res = _infer_fiscal_year_for_month(m_i)
            elif y_res is None:
                y_res = _infer_fiscal_year_for_month(m_i)
            return y_res, m_i, d_i

    m_d = re.search(r'^(\d{1,2})日?\.csv$', bname, re.IGNORECASE)
    if m_d:
        d_i = int(m_d.group(1))
        m_res = m_path if m_path is not None else default_month
        y_res = y_path if y_path is not None else default_year
        if m_res and 1 <= m_res <= 12 and 1 <= d_i <= 31:
            if y_res is None:
                y_res = _infer_fiscal_year_for_month(m_res)
            return y_res, m_res, d_i

    return None, None, None

def read_seller_daily_business_report(f_obj):
    for enc in ["utf-8-sig", "utf-8", "cp932", "shift_jis"]:
        try:
            if hasattr(f_obj, "seek"): f_obj.seek(0)
            d = pd.read_csv(f_obj, encoding=enc, low_memory=False)
            if d.empty: continue
            c_child = next((c for c in d.columns if "子" in str(c) and "ASIN" in str(c)), None)
            if not c_child: c_child = next((c for c in d.columns if "ASIN" in str(c)), d.columns[1] if len(d.columns) > 1 else d.columns[0])
            c_sku = next((c for c in d.columns if str(c).strip().upper() == "SKU"), None)
            c_qty = next((c for c in d.columns if ("注文された商品点数" in str(c) or "注文点数" in str(c)) and "B2B" not in str(c)), None)
            if not c_qty: c_qty = next((c for c in d.columns if "注文された商品点数" in str(c) or "注文点数" in str(c)), None)
            c_sales = next((c for c in d.columns if "注文商品の売上額" in str(c) and "B2B" not in str(c)), None)
            c_sess = next((c for c in d.columns if "セッション数" in str(c) and "B2B" not in str(c)), None)
            c_pv = next((c for c in d.columns if "ページビュー" in str(c) and "B2B" not in str(c)), None)
            c_buybox = next((c for c in d.columns if "おすすめ出品" in str(c) and "B2B" not in str(c)), None)
            c_title = next((c for c in d.columns if "タイトル" in str(c) or "商品名" in str(c)), None)

            rows = []
            for _, r in d.iterrows():
                asin = str(r.get(c_child, "")).strip()
                sku_raw = str(r.get(c_sku, "")).strip() if c_sku else ""
                if sku_raw in ["nan", "None"]: sku_raw = ""
                if (not asin or asin in ["nan", "None"]) and not sku_raw: continue
                qty = int(clean_num(r.get(c_qty, 0))) if c_qty else 0
                sales = int(clean_num(r.get(c_sales, 0))) if c_sales else 0
                sess = int(clean_num(r.get(c_sess, 0))) if c_sess else 0
                pv = int(clean_num(r.get(c_pv, 0))) if c_pv else 0
                bb_raw = str(r.get(c_buybox, "0")).strip() if c_buybox else "0"
                bb_val = clean_num(bb_raw) / 100.0 if "%" in bb_raw or clean_num(bb_raw) > 1.0 else clean_num(bb_raw)
                rows.append({
                    "asin": asin, "sku": sku_raw, "raw_title": str(r.get(c_title, "")).strip() if c_title else "",
                    "qty": qty, "sales": sales, "sess": sess, "pv": pv, "buybox": bb_val, "raw_row": r.to_dict()
                })
            return pd.DataFrame(rows), d
        except Exception: continue
    return pd.DataFrame(), pd.DataFrame()

def _load_amazon_sp_api_config(ctx):
    """SP-API認証情報を st.secrets または amazon_sp_config.json（Gドライブ/ローカル）から取得する"""
    BASE_SHARE = ctx["BASE_SHARE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    BASE_DIR = ctx["BASE_DIR"]
    try:
        cid = str(st.secrets.get("sp_api_client_id", "") or "").strip()
        csec = str(st.secrets.get("sp_api_client_secret", "") or "").strip()
        rtok = str(st.secrets.get("sp_api_refresh_token", "") or "").strip()
        if not (cid and csec and rtok) and "amazon_sp_api" in st.secrets:
            sec_d = dict(st.secrets["amazon_sp_api"])
            cid = str(sec_d.get("client_id", "") or "").strip()
            csec = str(sec_d.get("client_secret", "") or "").strip()
            rtok = str(sec_d.get("refresh_token", "") or "").strip()
        if cid and csec and rtok:
            return {"client_id": cid, "client_secret": csec, "refresh_token": rtok}, "st.secrets"
    except Exception:
        pass

    cands = [
        p for p in [
            os.path.join(BASE_SHARE, "amazon_sp_config.json"),
            os.path.join(GDRIVE_SYNC_DIR, "amazon_sp_config.json"),
            os.path.join(BASE_DIR, "amazon_sp_config.json"),
        ]
        if os.path.exists(p)
    ]
    cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    for cp in cands:
        try:
            with open(cp, "r", encoding="utf-8") as fp:
                cfg = json.load(fp)
            cid = str(cfg.get("client_id", "") or "").strip()
            csec = str(cfg.get("client_secret", "") or "").strip()
            rtok = str(cfg.get("refresh_token", "") or "").strip()
            if cid and csec and rtok:
                return {"client_id": cid, "client_secret": csec, "refresh_token": rtok}, os.path.basename(cp)
        except Exception:
            continue
    return None, ""


def _calc_sp_tax_inc_amount(item_price, item_tax):
    p = float(item_price or 0.0)
    t = float(item_tax or 0.0)
    if p <= 0 or t <= 0:
        return p + max(0.0, t) if p <= 0 else p
    diff_ext_10 = abs(t - p * 0.10)
    diff_inc_10 = abs(t - p * (10.0 / 110.0))
    diff_ext_8 = abs(t - p * 0.08)
    diff_inc_8 = abs(t - p * (8.0 / 108.0))
    if min(diff_ext_10, diff_ext_8) < min(diff_inc_10, diff_inc_8):
        return p + t
    return p


def _parse_sp_all_orders_tsv_app(raw_bytes):
    import csv as _csv_mod
    from datetime import timezone as _tz_mod
    if not raw_bytes:
        return []
    text = None
    for enc in ("utf-8-sig", "cp932", "shift_jis", "utf-8"):
        try:
            text = raw_bytes.decode(enc)
            break
        except Exception:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    jst_tz = _tz_mod(timedelta(hours=9))
    reader = _csv_mod.DictReader(io.StringIO(text), delimiter="\t")
    rows = []
    for r in reader:
        rl = {str(k or "").strip().lower(): str(v or "").strip() for k, v in r.items()}
        oid = rl.get("amazon-order-id", "")
        sku = rl.get("sku", "")
        if not oid and not sku:
            continue
        ord_st = rl.get("order-status", "").lower()
        itm_st = rl.get("item-status", "").lower()
        if "cancel" in ord_st or "cancel" in itm_st:
            continue
        sales_ch = rl.get("sales-channel", "")
        if sales_ch and "non-amazon" in sales_ch.lower():
            continue
        qty = int(round(clean_num(rl.get("quantity", "0"))))
        if qty <= 0:
            continue

        item_price = clean_num(rl.get("item-price", "0"))
        item_tax = clean_num(rl.get("item-tax", "0"))
        ship_price = clean_num(rl.get("shipping-price", "0"))
        tax_inc_amt = _calc_sp_tax_inc_amount(item_price, item_tax)

        p_raw = rl.get("purchase-date", "")
        p_dt_jst, p_ymd = p_raw, p_raw[:10]
        if p_raw:
            try:
                dt_o = datetime.fromisoformat(p_raw.replace("Z", "+00:00"))
                if dt_o.tzinfo is None:
                    dt_o = dt_o.replace(tzinfo=_tz_mod.utc)
                dt_j = dt_o.astimezone(jst_tz)
                p_dt_jst = dt_j.strftime("%Y/%m/%d %H:%M:%S")
                p_ymd = dt_j.strftime("%Y-%m-%d")
            except Exception:
                pass

        rows.append({
            "order_id": oid,
            "purchase_dt_jst": p_dt_jst,
            "purchase_ymd": p_ymd,
            "order_status": rl.get("order-status", ""),
            "item_status": rl.get("item-status", ""),
            "sku": sku or rl.get("asin", ""),
            "asin": rl.get("asin", ""),
            "title": rl.get("product-name", "") or sku,
            "qty": qty,
            "currency": rl.get("currency", "JPY") or "JPY",
            "amount": tax_inc_amt,
            "item_tax": item_tax,
            "shipping_price": ship_price,
            "is_b2b": rl.get("is-business-order", "").lower() in ("true", "1", "yes"),
            "fulfillment_channel": rl.get("fulfillment-channel", ""),
            "ship_service_level": rl.get("ship-service-level", ""),
            "ship_state": rl.get("ship-state", ""),
            "sales_channel": sales_ch or "Amazon.co.jp",
        })
    return rows


def _fetch_sp_api_realtime_orders_for_month(ctx, y_int, m_int, fallback_price_map=None, progress_cb=None):
    """Amazon SP-APIから対象月のリアルタイム全注文を取得し、注文明細CSV＆SKU集計CSVを即時保存する"""
    AMZ_SHIP_CACHE_DIR = ctx["AMZ_SHIP_CACHE_DIR"]
    BASE_SHARE = ctx["BASE_SHARE"]
    LOCAL_MEETING_MODE = ctx["LOCAL_MEETING_MODE"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    import calendar as _cal_mod
    import gzip as _gzip_mod
    import urllib.request as _ureq
    import urllib.parse as _uparse
    import urllib.error as _uerr

    cfg, cfg_src = _load_amazon_sp_api_config(ctx)
    if not cfg:
        return False, "SP-API認証設定（`amazon_sp_config.json` または `st.secrets` の `sp_api_*`）が見つかりません。"

    def _sp_http(url, method="GET", headers=None, data_bytes=None, timeout=45):
        for attempt in range(4):
            req = _ureq.Request(url, data=data_bytes, headers=dict(headers or {}), method=method)
            try:
                with _ureq.urlopen(req, timeout=timeout) as resp:
                    return resp.status, resp.read()
            except _uerr.HTTPError as e:
                eb = b""
                try:
                    eb = e.read()
                except Exception:
                    pass
                if e.code in (429, 500, 502, 503, 504) and attempt < 3:
                    time.sleep(min(30, (attempt + 1) * 6))
                    continue
                return e.code, eb
            except Exception:
                if attempt < 3:
                    time.sleep(4)
                    continue
                raise
        return 500, b""

    try:
        if progress_cb:
            progress_cb(f"🔑 SP-API認証トークン取得中（{cfg_src}）...")
        tok_payload = _uparse.urlencode({
            "grant_type": "refresh_token",
            "refresh_token": cfg["refresh_token"],
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
        }).encode("utf-8")
        st_tok, b_tok = _sp_http(
            "https://api.amazon.com/auth/o2/token",
            method="POST",
            headers={"Content-Type": "application/x-www-form-urlencoded;charset=UTF-8"},
            data_bytes=tok_payload,
        )
        if st_tok != 200:
            return False, f"LWAトークン取得失敗 (HTTP {st_tok}): {b_tok.decode('utf-8', errors='replace')[:180]}"
        access_token = json.loads(b_tok.decode("utf-8"))["access_token"]

        sp_base = "https://sellingpartnerapi-fe.amazon.com"
        jp_mkt = "A1VC38T7YXB528"
        now_j = _now_jst_safe()
        last_day = _cal_mod.monthrange(y_int, m_int)[1]
        start_d = datetime(y_int, m_int, 1).date()
        end_d = datetime(y_int, m_int, last_day).date()
        if end_d > now_j.date():
            end_d = now_j.date()
        if start_d > end_d:
            return False, f"{y_int}年{m_int}月は未来の月のため取得できません。"

        chunks = []
        cur_c = start_d
        while cur_c <= end_d:
            nxt_c = min(cur_c + timedelta(days=14), end_d)
            chunks.append((cur_c, nxt_c))
            cur_c = nxt_c + timedelta(days=1)

        target_ym_prefix = f"{y_int:04d}-{m_int:02d}-"
        all_orders = []
        seen_keys = set()

        for ci, (c_s, c_e) in enumerate(chunks, 1):
            start_iso = f"{c_s.isoformat()}T00:00:00+09:00"
            end_iso = now_j.strftime("%Y-%m-%dT%H:%M:%S+09:00") if c_e == now_j.date() else f"{c_e.isoformat()}T23:59:59+09:00"
            if progress_cb:
                progress_cb(f"📡 リアルタイム全注文レポート要求中 ({ci}/{len(chunks)}：{c_s.strftime('%m/%d')}〜{c_e.strftime('%m/%d')})...")
            rep_body = json.dumps({
                "reportType": "GET_FLAT_FILE_ALL_ORDERS_DATA_BY_ORDER_DATE_GENERAL",
                "marketplaceIds": [jp_mkt],
                "dataStartTime": start_iso,
                "dataEndTime": end_iso,
            }).encode("utf-8")
            st_c, b_c = _sp_http(
                f"{sp_base}/reports/2021-06-30/reports",
                method="POST",
                headers={"x-amz-access-token": access_token, "Content-Type": "application/json", "Accept": "application/json"},
                data_bytes=rep_body,
            )
            if st_c not in (200, 202):
                return False, f"レポート作成失敗 (HTTP {st_c}): {b_c.decode('utf-8', errors='replace')[:180]}"
            rep_id = json.loads(b_c.decode("utf-8")).get("reportId")

            raw_bytes = None
            deadline = time.time() + 180
            poll_n = 0
            while time.time() < deadline:
                poll_n += 1
                st_p, b_p = _sp_http(
                    f"{sp_base}/reports/2021-06-30/reports/{rep_id}",
                    method="GET",
                    headers={"x-amz-access-token": access_token, "Accept": "application/json"},
                )
                if st_p != 200:
                    return False, f"レポート確認失敗 (HTTP {st_p})"
                p_info = json.loads(b_p.decode("utf-8"))
                p_st = str(p_info.get("processingStatus", "")).upper()
                if p_st == "DONE":
                    doc_id = p_info.get("reportDocumentId")
                    if doc_id:
                        st_d, b_d = _sp_http(
                            f"{sp_base}/reports/2021-06-30/documents/{doc_id}",
                            method="GET",
                            headers={"x-amz-access-token": access_token, "Accept": "application/json"},
                        )
                        if st_d == 200:
                            doc_info = json.loads(b_d.decode("utf-8"))
                            dl_url = doc_info.get("url")
                            comp = str(doc_info.get("compressionAlgorithm", "")).upper()
                            if dl_url:
                                st_dl, b_dl = _sp_http(dl_url, method="GET", headers={}, timeout=90)
                                if st_dl == 200:
                                    raw_bytes = _gzip_mod.decompress(b_dl) if (comp == "GZIP" or b_dl[:2] == b"\x1f\x8b") else b_dl
                    break
                elif p_st == "DONE_NO_DATA":
                    raw_bytes = None
                    break
                elif p_st in ("CANCELLED", "FATAL"):
                    return False, f"Amazonレポート生成エラー ({p_st})"
                if progress_cb:
                    progress_cb(f"⏳ Amazon側で最新注文を集計中... ({ci}/{len(chunks)} / {poll_n * 5}秒経過)")
                time.sleep(5)
            else:
                return False, "SP-APIレポート生成がタイムアウトしました（少し時間を置いて再試行してください）。"

            for r in _parse_sp_all_orders_tsv_app(raw_bytes):
                if r["purchase_ymd"] and not r["purchase_ymd"].startswith(target_ym_prefix):
                    continue
                b_key = f"{r['order_id']}|{r['sku']}|{r['qty']}|{int(round(r['amount']))}|{r['purchase_dt_jst']}"
                if b_key in seen_keys:
                    continue
                seen_keys.add(b_key)
                all_orders.append(r)

        # Pending（金額未確定0円）注文の単価補完
        sku_amt_s, sku_qty_s = {}, {}
        for r in all_orders:
            if r["amount"] > 0 and r["qty"] > 0:
                sk = r["sku"]
                sku_amt_s[sk] = sku_amt_s.get(sk, 0.0) + float(r["amount"])
                sku_qty_s[sk] = sku_qty_s.get(sk, 0) + int(r["qty"])
        avg_up = {sk: (sku_amt_s[sk] / sku_qty_s[sk]) for sk in sku_amt_s if sku_qty_s.get(sk, 0) > 0}
        if fallback_price_map:
            for sk_fb, p_fb in fallback_price_map.items():
                if sk_fb not in avg_up and p_fb > 0:
                    avg_up[sk_fb] = float(p_fb)

        det_rows = []
        agg_sku = {}
        for r in all_orders:
            sk = r["sku"]
            qty = int(r["qty"])
            amt_raw = float(r["amount"])
            if amt_raw <= 0 and sk in avg_up:
                amt_inc = avg_up[sk] * qty
                amt_kind = "保留単価補完"
            else:
                amt_inc = amt_raw
                amt_kind = "確定" if amt_inc > 0 else "未確定"
            amt_inc_i = int(round(amt_inc))
            amt_ex_i = int(round(amt_inc / 1.10))
            tax_i = int(round(float(r.get("item_tax", 0.0) or 0.0)))
            ship_i = int(round(float(r.get("shipping_price", 0.0) or 0.0)))
            fc_r = str(r.get("fulfillment_channel", "") or "").strip()
            fc_l = "FBA" if fc_r.lower() == "amazon" else ("自社出荷" if fc_r.lower() == "merchant" else fc_r)
            det_rows.append({
                "注文日時(JST)": r["purchase_dt_jst"],
                "注文日": r["purchase_ymd"],
                "Amazon注文番号": r["order_id"],
                "注文ステータス": r["order_status"],
                "明細ステータス": r["item_status"],
                "SKU": sk,
                "ASIN": r["asin"],
                "商品名": r["title"],
                "注文数量": qty,
                "通貨": r["currency"],
                "商品金額(税込)": amt_inc_i,
                "商品金額(税抜)": amt_ex_i,
                "商品税額": tax_i,
                "配送料": ship_i,
                "金額種別": amt_kind,
                "B2B注文": "B2B" if r["is_b2b"] else "一般",
                "配送経路": fc_l,
                "配送レベル": r["ship_service_level"],
                "都道府県": r["ship_state"],
                "販売チャネル": r["sales_channel"],
            })
            if sk not in agg_sku:
                agg_sku[sk] = {"SKU": sk, "ASIN": r["asin"], "商品名": r["title"], "注文明細件数": 0, "注文数量合計": 0, "商品金額合計(税込)": 0, "商品金額合計(税抜)": 0, "商品税額合計": 0, "配送料合計": 0, "B2B数量合計": 0}
            a = agg_sku[sk]
            a["注文明細件数"] += 1
            a["注文数量合計"] += qty
            a["商品金額合計(税込)"] += amt_inc_i
            a["商品金額合計(税抜)"] += amt_ex_i
            a["商品税額合計"] += tax_i
            a["配送料合計"] += ship_i
            if r["is_b2b"]:
                a["B2B数量合計"] += qty

        det_df_out = pd.DataFrame(det_rows, columns=[
            "注文日時(JST)", "注文日", "Amazon注文番号", "注文ステータス", "明細ステータス",
            "SKU", "ASIN", "商品名", "注文数量", "通貨", "商品金額(税込)", "商品金額(税抜)",
            "商品税額", "配送料", "金額種別", "B2B注文", "配送経路", "配送レベル", "都道府県", "販売チャネル"
        ])
        sum_df_out = pd.DataFrame(sorted(agg_sku.values(), key=lambda x: (-x["注文数量合計"], -x["商品金額合計(税込)"])), columns=[
            "SKU", "ASIN", "商品名", "注文明細件数", "注文数量合計",
            "商品金額合計(税込)", "商品金額合計(税抜)", "商品税額合計", "配送料合計", "B2B数量合計"
        ])

        det_fn = f"{y_int:04d}年{m_int:02d}月_Amazon注文明細.csv"
        sum_fn = f"{y_int:04d}年{m_int:02d}月_Amazon注文集計_SKU別.csv"
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        det_cache_p = os.path.join(AMZ_SHIP_CACHE_DIR, det_fn)
        sum_cache_p = os.path.join(AMZ_SHIP_CACHE_DIR, sum_fn)
        det_df_out.to_csv(det_cache_p, index=False, encoding="utf-8-sig")
        sum_df_out.to_csv(sum_cache_p, index=False, encoding="utf-8-sig")

        local_ship_d = os.path.join(BASE_SHARE, "アマゾン出荷")
        if os.path.exists(BASE_SHARE):
            try:
                os.makedirs(local_ship_d, exist_ok=True)
                det_df_out.to_csv(os.path.join(local_ship_d, det_fn), index=False, encoding="utf-8-sig")
                sum_df_out.to_csv(os.path.join(local_ship_d, sum_fn), index=False, encoding="utf-8-sig")
            except Exception:
                pass
        elif not LOCAL_MEETING_MODE:
            try:
                upload_file_to_gdrive(det_cache_p, det_fn, subfolder_parts=["アマゾン出荷"])
                upload_file_to_gdrive(sum_cache_p, sum_fn, subfolder_parts=["アマゾン出荷"])
            except Exception:
                pass

        for _fo_c in (_load_amazon_daily_month_cached, load_amz_order_detail_df, load_amz_order_summary_df):
            if _fo_c is not None and hasattr(_fo_c, "clear"):
                try:
                    _fo_c.clear()
                except Exception:
                    pass

        tot_q_f = int(det_df_out["注文数量"].sum()) if not det_df_out.empty else 0
        tot_s_f = int(det_df_out["商品金額(税込)"].sum()) if not det_df_out.empty else 0
        return True, f"✅ SP-APIリアルタイム取得完了（{_now_jst_safe().strftime('%H:%M:%S')} JST）：{y_int}年{m_int}月 合計 **{tot_q_f:,}個 / 税込 ¥{tot_s_f:,}**（{len(det_df_out):,}明細）"
    except Exception as e:
        return False, f"❌ SP-APIリアルタイム取得エラー: {e}"


def _sync_amz_order_detail_month_from_gdrive(ctx, y_int, m_int, force=False):
    """Googleドライブ『アマゾン出荷』から対象月の Amazon注文明細.csv だけを1ファイル高速取得する"""
    BASE_SHARE = ctx["BASE_SHARE"]
    AMZ_SHIP_CACHE_DIR = ctx["AMZ_SHIP_CACHE_DIR"]
    IS_STAFF_ROLE = ctx["IS_STAFF_ROLE"]
    get_gdrive_service_and_folder = ctx["get_gdrive_service_and_folder"]
    _find_direct_subfolder_ids_global = ctx["_find_direct_subfolder_ids_global"]
    _list_drive_children_all_global = ctx["_list_drive_children_all_global"]
    _download_gdrive_file_atomic = ctx["_download_gdrive_file_atomic"]
    _atomic_write_json = ctx["_atomic_write_json"]
    if os.path.exists(BASE_SHARE):
        return False
    target_fn = f"{y_int:04d}年{m_int:02d}月_Amazon注文明細.csv"
    dst_p = os.path.join(AMZ_SHIP_CACHE_DIR, target_fn)
    if IS_STAFF_ROLE and (not force) and os.path.exists(dst_p):
        return False
    ts_k = f"_amz_od_sync_ts_{y_int:04d}_{m_int:02d}"
    now_t = time.time()
    if (not force) and (now_t - float(st.session_state.get(ts_k, 0.0)) < 300):
        return False
    service, folder_id = get_gdrive_service_and_folder(timeout_sec=20)
    if not service or not folder_id:
        return False
    try:
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        meta_p = os.path.join(AMZ_SHIP_CACHE_DIR, "_od_month_meta.json")
        l_meta = {}
        if os.path.exists(meta_p):
            try:
                with open(meta_p, "r", encoding="utf-8") as fm:
                    l_meta = json.load(fm)
            except Exception:
                l_meta = {}
        downloaded = False
        for sh_fid in _find_direct_subfolder_ids_global(service, folder_id, "アマゾン出荷"):
            for it in _list_drive_children_all_global(service, sh_fid):
                if it.get("name") == target_fn:
                    fid = it["id"]
                    mt = it.get("modifiedTime", "")
                    if force or (not os.path.exists(dst_p)) or l_meta.get(fid) != mt:
                        _download_gdrive_file_atomic(service, fid, dst_p, copy_to_base=False, is_gsheet=False)
                        l_meta[fid] = mt
                        downloaded = True
                    break
        if downloaded:
            _atomic_write_json(meta_p, l_meta, keep_backups=0)
            _load_amazon_daily_month_cached.clear()
        st.session_state[ts_k] = now_t
        return downloaded
    except Exception:
        st.session_state[ts_k] = now_t - 240
        return False


@st.cache_data(show_spinner=False, max_entries=6, ttl=300)
def _load_amazon_daily_month_cached(tgt_y_int, tgt_m_int, cand_tuples_sig, best_od_p, best_od_mt, prefer_realtime=True):
    """選択した1ヶ月分の日別CSV＋SP-APIリアルタイム注文明細を統合して高速読込する"""
    daily_csv_map, raw_daily_df_map, daily_csv_meta = {}, {}, {}
    for prio, mt_c, c_path in cand_tuples_sig:
        y_num, m_num, d_num = parse_ymd_from_daily_csv_path(c_path)
        if y_num == tgt_y_int and m_num == tgt_m_int and d_num and 1 <= d_num <= 31:
            parsed_d, raw_d = read_seller_daily_business_report(c_path)
            if not parsed_d.empty:
                daily_csv_map[d_num] = parsed_d
                raw_daily_df_map[d_num] = raw_d
                src_lbl = f"日別/{y_num}年/{m_num}月/{os.path.basename(c_path)}" if prio == 1 else f"直下/{os.path.basename(c_path)}"
                daily_csv_meta[d_num] = {
                    "src": src_lbl,
                    "mtime": mt_c,
                    "qty": int(parsed_d["qty"].sum()),
                    "sales": int(parsed_d["sales"].sum()),
                }

    if best_od_p and os.path.exists(best_od_p):
        try:
            _od_df = pd.read_csv(best_od_p, encoding="utf-8-sig", low_memory=False)
            if not _od_df.empty and "注文日" in _od_df.columns and "SKU" in _od_df.columns:
                _od_dt_s = pd.to_datetime(_od_df["注文日"], errors="coerce")
                _od_df = _od_df[(_od_dt_s.dt.year == tgt_y_int) & (_od_dt_s.dt.month == tgt_m_int)].copy()
                _od_df["_day_num"] = _od_dt_s.loc[_od_df.index].dt.day
                for _d_val, _grp in _od_df.dropna(subset=["_day_num"]).groupby("_day_num"):
                    _d_int = int(_d_val)
                    if not (1 <= _d_int <= 31):
                        continue
                    _cur_meta = daily_csv_meta.get(_d_int)
                    _od_qty_day = int(_grp["注文数量"].apply(clean_num).sum()) if "注文数量" in _grp.columns else 0
                    _od_sales_day = int(_grp["商品金額(税込)"].apply(clean_num).sum()) if "商品金額(税込)" in _grp.columns else 0
                    use_od_day = (
                        (_cur_meta is None)
                        or prefer_realtime
                        or (best_od_mt > _cur_meta["mtime"] + 5 and _od_qty_day >= _cur_meta["qty"])
                    )
                    if use_od_day:
                        # 既存ビジネスレポートCSVがあればセッション・PV・おすすめ率を引き継ぐ
                        br_traffic_by_sku, br_traffic_by_asin = {}, {}
                        if _d_int in daily_csv_map and not daily_csv_map[_d_int].empty:
                            for _, br_r in daily_csv_map[_d_int].iterrows():
                                tr_t = (int(br_r.get("sess", 0)), int(br_r.get("pv", 0)), float(br_r.get("buybox", 0.0)))
                                b_sk = str(br_r.get("sku", "") or "").strip()
                                b_as = str(br_r.get("asin", "") or "").strip()
                                if b_sk:
                                    br_traffic_by_sku[b_sk] = tr_t
                                if b_as:
                                    br_traffic_by_asin[b_as] = tr_t

                        _agg_day = _grp.groupby("SKU", as_index=False).agg(
                            asin=("ASIN", lambda s: next((str(x).strip() for x in s if str(x).strip() and str(x).strip() != "nan"), "")),
                            raw_title=("商品名", lambda s: next((str(x).strip() for x in s if str(x).strip() and str(x).strip() != "nan"), "")),
                            qty=("注文数量", lambda s: int(s.apply(clean_num).sum())),
                            sales=("商品金額(税込)", lambda s: int(s.apply(clean_num).sum())),
                        )
                        _agg_day["sku"] = _agg_day["SKU"].astype(str).str.strip()
                        sess_l, pv_l, bb_l = [], [], []
                        for _, ar in _agg_day.iterrows():
                            tr_hit = br_traffic_by_sku.get(ar["sku"]) or br_traffic_by_asin.get(ar["asin"]) or (0, 0, 0.0)
                            sess_l.append(tr_hit[0])
                            pv_l.append(tr_hit[1])
                            bb_l.append(tr_hit[2])
                        _agg_day["sess"] = sess_l
                        _agg_day["pv"] = pv_l
                        _agg_day["buybox"] = bb_l
                        _agg_day["raw_row"] = [{} for _ in range(len(_agg_day))]
                        daily_csv_map[_d_int] = _agg_day[["asin", "sku", "raw_title", "qty", "sales", "sess", "pv", "buybox", "raw_row"]]
                        raw_daily_df_map[_d_int] = _agg_day.rename(columns={"asin": "（子）ASIN", "sku": "SKU", "raw_title": "タイトル", "qty": "注文された商品点数", "sales": "注文商品の売上額"})[["（子）ASIN", "SKU", "タイトル", "注文された商品点数", "注文商品の売上額"]]
                        has_br = bool(br_traffic_by_sku or br_traffic_by_asin)
                        daily_csv_meta[_d_int] = {
                            "src": "⚡SP-APIリアルタイム+BR" if has_br else "⚡SP-APIリアルタイム",
                            "mtime": best_od_mt,
                            "qty": _od_qty_day,
                            "sales": _od_sales_day,
                        }
        except Exception:
            pass
    return daily_csv_map, raw_daily_df_map, daily_csv_meta


def render_amazon_daily_view(ctx):
    """🛒 アマゾン日別注文数＆利益計算出力画面を描画"""
    BASE_DIR = ctx["BASE_DIR"]
    BASE_SHARE = ctx["BASE_SHARE"]
    GDRIVE_SYNC_DIR = ctx["GDRIVE_SYNC_DIR"]
    AMZ_DAILY_STORE_DIR = ctx["AMZ_DAILY_STORE_DIR"]
    AMZ_DAILY_SYNC_DIR = ctx["AMZ_DAILY_SYNC_DIR"]
    AMZ_SHIP_CACHE_DIR = ctx["AMZ_SHIP_CACHE_DIR"]
    IS_ADMIN_ROLE = ctx["IS_ADMIN_ROLE"]
    df = ctx["df"]
    _data_sig = ctx["_data_sig"]
    desc_valid_ym = ctx["desc_valid_ym"]
    cost_master_dict = ctx["cost_master_dict"]
    jan_title_dict = ctx["jan_title_dict"]

    load_amazon_sku_and_profit_masters = ctx["load_amazon_sku_and_profit_masters"]
    _get_code_to_name_fast = ctx["_get_code_to_name_fast"]
    _list_amazon_daily_ym_folders_from_gdrive = ctx["_list_amazon_daily_ym_folders_from_gdrive"]
    _sync_amazon_daily_month_from_gdrive = ctx["_sync_amazon_daily_month_from_gdrive"]
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    render_month_calendar_picker = ctx["render_month_calendar_picker"]
    render_universal_table = ctx["render_universal_table"]

    asin_map, sku_name_map, seller_prof_map, vendor_prof_map = load_amazon_sku_and_profit_masters()
    code_to_name_local = _get_code_to_name_fast(len(df), _data_sig, len(jan_title_dict or {}))

    local_daily_root = os.path.join(BASE_SHARE, "アマゾン売上", "日別")
    daily_avail_yms = set(desc_valid_ym)
    daily_avail_yms.add(_now_jst_safe().strftime("%Y年%m月"))
    if IS_ADMIN_ROLE and (not os.path.exists(BASE_SHARE)):
        for _ym_d in _list_amazon_daily_ym_folders_from_gdrive():
            daily_avail_yms.add(_ym_d)
    for s_root in [AMZ_DAILY_STORE_DIR, AMZ_DAILY_SYNC_DIR, local_daily_root]:
        if os.path.exists(s_root):
            for _y_dn in os.listdir(s_root):
                _ym_m = re.match(r'^(20\d{2})年?$', _y_dn)
                if not _ym_m:
                    continue
                _y_full = os.path.join(s_root, _y_dn)
                if not os.path.isdir(_y_full):
                    continue
                for _m_dn in os.listdir(_y_full):
                    _mm_m = re.match(r'^(1[0-2]|0?[1-9])月$', _m_dn)
                    if _mm_m:
                        daily_avail_yms.add(f"{int(_ym_m.group(1)):04d}年{int(_mm_m.group(1)):02d}月")
    for _od_sc_d in [os.path.join(BASE_SHARE, "アマゾン出荷"), AMZ_SHIP_CACHE_DIR]:
        if os.path.exists(_od_sc_d):
            for _fn_od in os.listdir(_od_sc_d):
                _m_od = re.match(r'^(20\d{2})年(\d{2})月_Amazon注文明細\.csv$', _fn_od)
                if _m_od:
                    daily_avail_yms.add(f"{_m_od.group(1)}年{_m_od.group(2)}月")
    amz_ym_options = sorted(daily_avail_yms, reverse=True)

    st.markdown("#### 🛒 アマゾン日別注文数 ＆『アマゾン利益計算』シート自動作成")
    st.caption("※セラーの日別注文数・合計売上は **Amazon SP-API リアルタイム注文データ** と自動連動します（セッション・PVはビジネスレポート日別CSVから自動補完）。")

    _sp_cfg_ready, _sp_cfg_src = _load_amazon_sp_api_config(ctx)

    col_ym_sel, col_rt_ctrl, col_up_daily = st.columns([1.85, 1.45, 1.8])
    with col_ym_sel:
        _amz_d_cur = st.session_state.get("amz_daily_ym_sel", amz_ym_options[0])
        if _amz_d_cur not in amz_ym_options:
            _amz_d_cur = amz_ym_options[0]
        amz_target_ym = render_month_calendar_picker(
            "📅 集計対象の年月を選択", amz_ym_options, _amz_d_cur, mode="single", key="amz_daily_ym_sel"
        )
        st.session_state["amz_daily_ym_sel"] = amz_target_ym
        tgt_y_int, tgt_m_int = int(amz_target_ym[:4]), int(amz_target_ym[5:7])
        _sync_amazon_daily_month_from_gdrive(tgt_y_int, tgt_m_int, force=False)
        _sync_amz_order_detail_month_from_gdrive(ctx, tgt_y_int, tgt_m_int, force=False)
        prefer_rt_orders = st.toggle(
            "⚡ SP-APIリアルタイム優先",
            value=True,
            key="amz_daily_prefer_rt_toggle",
            help="ONにするとSP-API注文明細の最新売れ数・売上を各日へ優先反映します（OFFにするとビジネスレポートCSVを優先）。",
        )

    with col_rt_ctrl:
        st.write("")
        if st.button(
            f"⚡ {tgt_m_int}月の最新売れ数をSP-APIから今すぐ取得",
            type="primary",
            use_container_width=True,
            key="amz_daily_sp_rt_fetch_btn",
            disabled=(_sp_cfg_ready is None),
            help="Amazon SP-APIへ直接接続し、本日分を含む最新の注文数・売上をリアルタイム取得して即反映します。",
        ):
            _sp_msg_box = st.empty()
            _fb_p_map = {k: float(v.get("asahi_price", 0) or 0) * 1.1 for k, v in (seller_prof_map or {}).items() if v.get("asahi_price", 0)}
            _ok_sp, _msg_sp = _fetch_sp_api_realtime_orders_for_month(
                ctx, tgt_y_int, tgt_m_int, fallback_price_map=_fb_p_map,
                progress_cb=lambda m: _sp_msg_box.info(m),
            )
            _sp_msg_box.empty()
            st.session_state["_amz_daily_sp_last_msg"] = (_ok_sp, _msg_sp)
            if _ok_sp:
                st.rerun()

        if st.button(f"🔄 {tgt_y_int}年{tgt_m_int}月の日別＆注文CSVを再取得", use_container_width=True, key="sync_amz_daily_month_btn"):
            _sync_amazon_daily_month_from_gdrive(tgt_y_int, tgt_m_int, force=True)
            _sync_amz_order_detail_month_from_gdrive(ctx, tgt_y_int, tgt_m_int, force=True)
            _load_amazon_daily_month_cached.clear()
            st.rerun()

        if _sp_cfg_ready is None:
            st.caption("⚠️ SP-API直結未設定（`amazon_sp_config.json` をGドライブ直下に配置するとボタン有効化）")

    if st.session_state.get("_amz_daily_sp_last_msg"):
        _ok_prev, _msg_prev = st.session_state.pop("_amz_daily_sp_last_msg")
        if _ok_prev:
            st.success(_msg_prev)
        else:
            st.error(_msg_prev)

    with col_up_daily:
        with st.expander(f"📥 セラー日次CSV（BusinessReport等）を手動追加（任意）", expanded=False):
            up_c1, up_c2 = st.columns([2.0, 1.0])
            with up_c1:
                up_daily_csvs = st.file_uploader(
                    f"日次CSV（`{tgt_m_int}-3.csv` や `BusinessReport-*.csv`）をドロップ",
                    type=["csv"], accept_multiple_files=True, key="amz_daily_csv_uploader"
                )
            with up_c2:
                _yest_d = (_now_jst_safe() - timedelta(days=1)).date()
                br_target_date = st.date_input(
                    "📅 BusinessReport対象日",
                    value=_yest_d,
                    key="amz_daily_br_date_input",
                    help="ファイル名に対象日を含まない場合、この日付として保存します。"
                )
            if up_daily_csvs:
                saved_names_up = []
                for u_f in up_daily_csvs:
                    m_u, d_u = parse_month_day_from_csv_name(u_f.name, default_month=tgt_m_int)
                    if m_u and d_u and 1 <= m_u <= 12 and 1 <= d_u <= 31:
                        save_y, save_m, save_d = tgt_y_int, m_u, d_u
                    else:
                        save_y, save_m, save_d = br_target_date.year, br_target_date.month, br_target_date.day
                    save_fn = f"{save_m}-{save_d}.csv"
                    y_folder, m_folder = f"{save_y}年", f"{save_m}月"
                    raw_buf = u_f.getbuffer()

                    save_d_p = os.path.join(AMZ_DAILY_STORE_DIR, y_folder, m_folder, save_fn)
                    os.makedirs(os.path.dirname(save_d_p), exist_ok=True)
                    with open(save_d_p, "wb") as f_out:
                        f_out.write(raw_buf)
                    for _base_d in [AMZ_DAILY_SYNC_DIR, local_daily_root]:
                        if _base_d == AMZ_DAILY_SYNC_DIR or os.path.exists(BASE_SHARE):
                            try:
                                dst_p2 = os.path.join(_base_d, y_folder, m_folder, save_fn)
                                os.makedirs(os.path.dirname(dst_p2), exist_ok=True)
                                with open(dst_p2, "wb") as f_out2:
                                    f_out2.write(raw_buf)
                            except Exception:
                                pass
                    try:
                        upload_file_to_gdrive(save_d_p, save_fn, subfolder_parts=["アマゾン売上", "日別", y_folder, m_folder])
                    except Exception:
                        pass
                    saved_names_up.append(f"{u_f.name} → 日別/{y_folder}/{m_folder}/{save_fn}")
                _load_amazon_daily_month_cached.clear()
                st.success(f"✅ {len(saved_names_up)} 件の日次CSVを保存・反映しました: {', '.join(saved_names_up)}")
        st.caption(f"📁 `SKU.xlsx`: **{len(sku_name_map):,} 品番** ｜ 参照: `アマゾン出荷/{tgt_y_int:04d}年{tgt_m_int:02d}月_Amazon注文明細.csv` ＋ `日別/{tgt_y_int}年/{tgt_m_int}月`")

    # 選択中の1ヶ月フォルダのみを直接スキャン（他23ヶ月分を毎回走査しない）
    cand_tuples = []
    seen_norm_p = set()
    for leg_dir in [GDRIVE_SYNC_DIR, BASE_DIR, BASE_SHARE]:
        if os.path.exists(leg_dir):
            for cp in glob.glob(os.path.join(leg_dir, "*.csv")):
                if not re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', os.path.basename(cp)):
                    continue
                np = os.path.normpath(cp)
                if np not in seen_norm_p:
                    seen_norm_p.add(np)
                    cand_tuples.append((0, os.path.getmtime(cp) if os.path.exists(cp) else 0.0, cp))

    y_sub, m_sub = f"{tgt_y_int}年", f"{tgt_m_int}月"
    for s_root in [AMZ_DAILY_STORE_DIR, AMZ_DAILY_SYNC_DIR, local_daily_root]:
        for target_m_dir in [os.path.join(s_root, y_sub, m_sub), os.path.join(s_root, str(tgt_y_int), m_sub), os.path.join(s_root, y_sub, f"{tgt_m_int:02d}月")]:
            if os.path.exists(target_m_dir):
                for cp in glob.glob(os.path.join(target_m_dir, "*.csv")):
                    np = os.path.normpath(cp)
                    if np not in seen_norm_p:
                        seen_norm_p.add(np)
                        cand_tuples.append((1, os.path.getmtime(cp) if os.path.exists(cp) else 0.0, cp))
    cand_tuples.sort(key=lambda x: (x[0], x[1]))

    _ord_detail_cands = []
    for _od_dir in [os.path.join(BASE_SHARE, "アマゾン出荷"), AMZ_SHIP_CACHE_DIR]:
        _od_p = os.path.join(_od_dir, f"{tgt_y_int:04d}年{tgt_m_int:02d}月_Amazon注文明細.csv")
        if os.path.exists(_od_p):
            _ord_detail_cands.append(_od_p)
    _best_od_p = ""
    _best_od_mt = 0.0
    if _ord_detail_cands:
        _ord_detail_cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
        _best_od_p = _ord_detail_cands[0]
        _best_od_mt = os.path.getmtime(_best_od_p)

    daily_csv_map, raw_daily_df_map, daily_csv_meta = _load_amazon_daily_month_cached(
        tgt_y_int, tgt_m_int, tuple(cand_tuples), _best_od_p, _best_od_mt, prefer_realtime=prefer_rt_orders
    )
    seller_sku_days, seller_metrics = {}, {}
    for d_num, p_df in daily_csv_map.items():
        for _, r in p_df.iterrows():
            asin = str(r.get("asin", "") or "").strip()
            sk = str(r.get("sku", "") or "").strip()
            mapped_sk, clean_nm = asin_map.get(asin, ("", "")) if asin else ("", "")
            if not sk:
                sk = mapped_sk
            if not sk:
                m_sk = re.search(r'([A-Z]{2,4}-\d{2,5}[A-Z0-9]*)', str(r.get("raw_title", "")))
                sk = m_sk.group(1) if m_sk else asin
            if not clean_nm: clean_nm = sku_name_map.get(sk, code_to_name_local.get(sk, str(r.get("raw_title", ""))[:25]))
            if sk not in seller_sku_days:
                seller_sku_days[sk] = {"asin": asin, "name": clean_nm, "days": {d: 0 for d in range(1, 32)}}
                seller_metrics[sk] = {"sales": 0, "sess": 0, "pv": 0, "bb_sum": 0.0, "bb_cnt": 0}
            seller_sku_days[sk]["days"][d_num] += int(r["qty"])
            seller_metrics[sk]["sales"] += int(r["sales"])
            seller_metrics[sk]["sess"] += int(r["sess"])
            seller_metrics[sk]["pv"] += int(r["pv"])
            if r["buybox"] > 0:
                seller_metrics[sk]["bb_sum"] += float(r["buybox"])
                seller_metrics[sk]["bb_cnt"] += 1

    seller_rows = []
    for sk, info in seller_sku_days.items():
        tot_q = sum(info["days"].values())
        m_info, p_info = seller_metrics[sk], seller_prof_map.get(sk, {})
        u_prof, m_rate, asahi_p = p_info.get("unit_profit", 0.0), p_info.get("margin_rate", 0.0), p_info.get("asahi_price", 0.0)
        avg_bb = round(m_info["bb_sum"] / m_info["bb_cnt"], 4) if m_info["bb_cnt"] > 0 else 0.0
        row_dict = {"（子）ASIN": info["asin"], "タイトル": sk, "商品名": info["name"]}
        for d in range(1, 32): row_dict[f"{d}日"] = info["days"][d] if d in daily_csv_map else None
        row_dict.update({"合計": tot_q, "売上額": m_info["sales"], "粗利": round(u_prof, 1), "粗利率": f"{m_rate*100:.1f}%" if m_rate else "-", "粗利合計": int(round(u_prof * tot_q)), "セッション": m_info["sess"], "ページビュー": m_info["pv"], "おすすめ率": f"{avg_bb*100:.1f}%" if avg_bb else "-", "旭電機売上計": int(round(asahi_p * tot_q))})
        seller_rows.append(row_dict)

    seller_summary_df = pd.DataFrame(seller_rows)
    if not seller_summary_df.empty: seller_summary_df = seller_summary_df.sort_values(by=["合計", "売上額"], ascending=[False, False]).reset_index(drop=True)

    v_df_month = df[(df["年月"] == amz_target_ym) & (df["得意先名"].str.contains("アマゾンベンダー", na=False))].copy()
    v_active_days, v_sku_days = set(), {sk: {d: 0 for d in range(1, 32)} for sk in (list(vendor_prof_map.keys()) if vendor_prof_map else list(sku_name_map.keys()))}
    if not v_df_month.empty:
        for _, r in v_df_month.iterrows():
            sk, dt_val = str(r["商品コード"]).strip(), r["日付_dt"]
            if pd.isna(dt_val) or not sk: continue
            d_num = int(dt_val.day)
            v_active_days.add(d_num)
            if sk not in v_sku_days: v_sku_days[sk] = {d: 0 for d in range(1, 32)}
            v_sku_days[sk][d_num] += int(r["数量"])

    max_v_day = max(v_active_days) if v_active_days else 0
    vendor_rows = []
    for sk, d_map in v_sku_days.items():
        tot_q = sum(d_map.values())
        if tot_q == 0 and sk not in vendor_prof_map and sk not in sku_name_map: continue
        vp = vendor_prof_map.get(sk, {})
        clean_nm = sku_name_map.get(sk, vp.get("name", code_to_name_local.get(sk, sk)))
        sell_p = int(vp.get("sell_price", 0))
        if sell_p == 0 and not v_df_month[v_df_month["商品コード"] == sk].empty: sell_p = int(v_df_month[v_df_month["商品コード"] == sk]["単価"].iloc[-1])
        cost_p = int(vp.get("cost", cost_master_dict.get(sk, 0)))
        u_prof = sell_p - cost_p if sell_p > 0 else 0
        r_dict = {"SKU": sk, "商品名": clean_nm}
        for d in range(1, 32): r_dict[f"{d}日"] = d_map[d] if (d <= max_v_day or d in v_active_days) else None
        r_dict.update({"合計": tot_q, "売値": sell_p, "原価": cost_p, "利益率": f"{(u_prof/sell_p)*100:.1f}%" if sell_p > 0 else "-", "粗利": u_prof, "売上合計": tot_q * sell_p, "粗利合計": tot_q * u_prof})
        vendor_rows.append(r_dict)

    vendor_summary_df = pd.DataFrame(vendor_rows)
    if not vendor_summary_df.empty: vendor_summary_df = vendor_summary_df.sort_values(by=["合計", "売上合計"], ascending=[False, False]).reset_index(drop=True)

    # ★ 合計売上・合計注文数・粗利合計の集計サマリーKPI帯を表示
    s_tot_qty = int(seller_summary_df["合計"].sum()) if not seller_summary_df.empty else 0
    s_tot_sales = int(seller_summary_df["売上額"].sum()) if not seller_summary_df.empty else 0
    s_tot_sales_ex = int(round(s_tot_sales / 1.10))
    s_tot_profit = int(seller_summary_df["粗利合計"].sum()) if not seller_summary_df.empty else 0
    s_tot_asahi = int(seller_summary_df["旭電機売上計"].sum()) if not seller_summary_df.empty else 0
    s_tot_skus = int((seller_summary_df["合計"] > 0).sum()) if not seller_summary_df.empty else 0

    v_tot_qty = int(vendor_summary_df["合計"].sum()) if not vendor_summary_df.empty else 0
    v_tot_sales = int(vendor_summary_df["売上合計"].sum()) if not vendor_summary_df.empty else 0
    v_tot_profit = int(vendor_summary_df["粗利合計"].sum()) if not vendor_summary_df.empty else 0
    v_tot_skus = int((vendor_summary_df["合計"] > 0).sum()) if not vendor_summary_df.empty else 0

    amz_all_sales = s_tot_sales + v_tot_sales
    amz_all_qty = s_tot_qty + v_tot_qty
    amz_all_profit = s_tot_profit + v_tot_profit

    latest_s_day = max(daily_csv_meta.keys()) if daily_csv_meta else None
    if latest_s_day is not None:
        _l_meta = daily_csv_meta[latest_s_day]
        _l_upd_s = (datetime.utcfromtimestamp(_l_meta["mtime"]) + timedelta(hours=9)).strftime("%m/%d %H:%M") if _l_meta.get("mtime", 0) > 0 else "-"
        _latest_day_note = f"最新 {tgt_m_int}/{latest_s_day}: <b>{_l_meta.get('qty', 0):,}個</b> / <b>¥{int(_l_meta.get('sales', 0)):,}</b>（{_l_upd_s}）"
    else:
        _latest_day_note = "データ未取得（上のSP-APIボタンで即取得可）"

    st.markdown(f"""
    <div style="display:grid; grid-template-columns: repeat(4, 1fr); gap:10px; margin:6px 0 10px 0;">
        <div style="border:1px solid #cbd5e1; border-top:4px solid #2563eb; border-radius:7px; padding:9px 12px; background:#ffffff;">
            <div style="font-size:11.5px; font-weight:700; color:#475569;">🛒 セラー 合計売上（税込 / {amz_target_ym}）</div>
            <div style="font-size:21px; font-weight:800; color:#1d4ed8; font-variant-numeric:tabular-nums; margin-top:2px;">¥{s_tot_sales:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:3px;">税抜目安 ¥{s_tot_sales_ex:,} ｜ 注文数 <b>{s_tot_qty:,}個</b>（{s_tot_skus}SKU）</div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #16a34a; border-radius:7px; padding:9px 12px; background:#ffffff;">
            <div style="font-size:11.5px; font-weight:700; color:#475569;">📈 セラー 推定粗利計 ＆ 最新日速報</div>
            <div style="font-size:21px; font-weight:800; color:#15803d; font-variant-numeric:tabular-nums; margin-top:2px;">¥{s_tot_profit:,} <span style="font-size:12px; color:#475569;">(旭電機計 ¥{s_tot_asahi:,})</span></div>
            <div style="font-size:11px; color:#334155; margin-top:3px;">{_latest_day_note}</div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:7px; padding:9px 12px; background:#ffffff;">
            <div style="font-size:11.5px; font-weight:700; color:#475569;">🏢 ベンダー 合計売上（弥生連動）</div>
            <div style="font-size:21px; font-weight:800; color:#0369a1; font-variant-numeric:tabular-nums; margin-top:2px;">¥{v_tot_sales:,}</div>
            <div style="font-size:11px; color:#64748b; margin-top:3px;">注文数 <b>{v_tot_qty:,}個</b>（{v_tot_skus}SKU） ｜ 粗利計 <b>¥{v_tot_profit:,}</b></div>
        </div>
        <div style="border:1px solid #cbd5e1; border-top:4px solid #dc2626; border-radius:7px; padding:9px 12px; background:#fff5f5;">
            <div style="font-size:11.5px; font-weight:700; color:#991b1b;">💰 Amazon全体 合計売上（セラー＋ベンダー）</div>
            <div style="font-size:21px; font-weight:800; color:#dc2626; font-variant-numeric:tabular-nums; margin-top:2px;">¥{amz_all_sales:,}</div>
            <div style="font-size:11px; color:#7f1d1d; margin-top:3px;">注文数合計 <b>{amz_all_qty:,}個</b> ｜ 推定粗利合計 <b>¥{amz_all_profit:,}</b></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    def _build_seller_total_row(s_df):
        if s_df is None or s_df.empty:
            return pd.DataFrame()
        t_row = {"（子）ASIN": "", "タイトル": "合計", "商品名": f"全 {len(s_df):,} SKU 合計"}
        for d in range(1, 32):
            c_d = f"{d}日"
            t_row[c_d] = int(s_df[c_d].fillna(0).sum()) if (c_d in s_df.columns and d in daily_csv_map) else None
        t_row["合計"] = int(s_df["合計"].sum())
        t_row["売上額"] = int(s_df["売上額"].sum())
        t_row["粗利"] = ""
        t_row["粗利率"] = f"{(s_df['粗利合計'].sum() / s_df['売上額'].sum() * 100):.1f}%" if s_df["売上額"].sum() > 0 else "-"
        t_row["粗利合計"] = int(s_df["粗利合計"].sum())
        t_row["セッション"] = int(s_df["セッション"].sum())
        t_row["ページビュー"] = int(s_df["ページビュー"].sum())
        t_row["おすすめ率"] = "-"
        t_row["旭電機売上計"] = int(s_df["旭電機売上計"].sum())
        return pd.DataFrame([t_row])

    def _build_vendor_total_row(v_df):
        if v_df is None or v_df.empty:
            return pd.DataFrame()
        t_row = {"SKU": "合計", "商品名": f"全 {len(v_df):,} SKU 合計"}
        for d in range(1, 32):
            c_d = f"{d}日"
            t_row[c_d] = int(v_df[c_d].fillna(0).sum()) if (c_d in v_df.columns and (d <= max_v_day or d in v_active_days)) else None
        t_row["合計"] = int(v_df["合計"].sum())
        t_row["売値"] = ""
        t_row["原価"] = ""
        t_row["利益率"] = f"{(v_df['粗利合計'].sum() / v_df['売上合計'].sum() * 100):.1f}%" if v_df["売上合計"].sum() > 0 else "-"
        t_row["粗利"] = ""
        t_row["売上合計"] = int(v_df["売上合計"].sum())
        t_row["粗利合計"] = int(v_df["粗利合計"].sum())
        return pd.DataFrame([t_row])

    def generate_amazon_profit_sheets_excel(s_df, v_df):
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            if not s_df.empty:
                s_xl = pd.concat([s_df, _build_seller_total_row(s_df)], ignore_index=True)
                s_xl.drop(columns=["（子）ASIN"], errors="ignore").rename(columns={"商品名": ""}).to_excel(writer, index=False, sheet_name="注文数")
            else:
                pd.DataFrame(columns=["タイトル", ""] + [f"{d}日" for d in range(1, 32)] + ["合計", "売上額", "粗利", "粗利率", "粗利合計", "セッション", "ページビュー", "おすすめ率", "旭電機売上計"]).to_excel(writer, index=False, sheet_name="注文数")
            if not v_df.empty:
                v_xl = pd.concat([v_df, _build_vendor_total_row(v_df)], ignore_index=True)
                v_xl.to_excel(writer, index=False, sheet_name="ベンダー注文数")
            else:
                pd.DataFrame(columns=["SKU", "商品名"] + [f"{d}日" for d in range(1, 32)] + ["合計", "売値", "原価", "利益率", "粗利", "売上合計", "粗利合計"]).to_excel(writer, index=False, sheet_name="ベンダー注文数")
        return out.getvalue()

    def generate_monthly_31_sheets_excel(mode_type, s_df, v_df, raw_s_map, v_month_df):
        out = io.BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            for d in range(1, 32):
                if mode_type == "seller":
                    (raw_s_map[d] if d in raw_s_map else pd.DataFrame()).to_excel(writer, index=False, sheet_name=str(d))
                else:
                    sub_v = v_month_df[v_month_df["日付_dt"].dt.day == d] if not v_month_df.empty else pd.DataFrame()
                    piv_v = sub_v.groupby("商品コード", as_index=False)["数量"].sum().rename(columns={"商品コード": "行ラベル", "数量": "合計 / ご購入明細数量"}) if not sub_v.empty else pd.DataFrame()
                    piv_v.to_excel(writer, index=False, sheet_name=str(d))
            if mode_type == "seller":
                cols_g = ["（子）ASIN", "タイトル", "商品名"] + [f"{d}日" for d in range(1, 32)] + ["合計", "売上額"]
                if not s_df.empty:
                    s_g = pd.concat([s_df, _build_seller_total_row(s_df)], ignore_index=True)
                    s_g[[c for c in cols_g if c in s_g.columns]].rename(columns={"商品名": ""}).to_excel(writer, index=False, sheet_name="合計")
                else:
                    pd.DataFrame(columns=cols_g).to_excel(writer, index=False, sheet_name="合計")
            else:
                cols_vg = ["SKU", "商品名"] + [f"{d}日" for d in range(1, 32)] + ["合計", "売上合計"]
                if not v_df.empty:
                    v_g = pd.concat([v_df, _build_vendor_total_row(v_df)], ignore_index=True)
                    v_g[[c for c in cols_vg if c in v_g.columns]].to_excel(writer, index=False, sheet_name="合計")
                else:
                    pd.DataFrame(columns=cols_vg).to_excel(writer, index=False, sheet_name="合計")
        return out.getvalue()

    # ★高速化：66シート分のExcelを毎リラン自動生成せず、ボタンを押した時だけオンデマンド作成！
    _daily_xls_sig = f"{amz_target_ym}|{len(daily_csv_map)}|{s_tot_qty}|{s_tot_sales}|{v_tot_qty}|{v_tot_sales}"
    if st.session_state.get("_amz_daily_xls_sig") != _daily_xls_sig:
        st.session_state["_amz_daily_xls_sig"] = _daily_xls_sig
        st.session_state.pop("_amz_daily_xls_1", None)
        st.session_state.pop("_amz_daily_xls_2", None)
        st.session_state.pop("_amz_daily_xls_3", None)

    dl_c1, dl_c2, dl_c3 = st.columns(3)
    with dl_c1:
        if st.session_state.get("_amz_daily_xls_1"):
            st.download_button("💾 ① 利益計算用Excelを保存", data=st.session_state["_amz_daily_xls_1"], file_name=f"アマゾン利益計算_注文数シート_{amz_target_ym}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True, key="dl_amz_daily_1_go")
        else:
            if st.button("📥 ① アマゾン利益計算用Excelを作成", type="primary", use_container_width=True, key="prep_amz_daily_1"):
                with st.spinner("利益計算用Excelを作成中..."):
                    st.session_state["_amz_daily_xls_1"] = generate_amazon_profit_sheets_excel(seller_summary_df, vendor_summary_df)
                st.rerun()
    with dl_c2:
        if st.session_state.get("_amz_daily_xls_2"):
            st.download_button(f"💾 ② セラー日別（{tgt_m_int}月.xlsx）を保存", data=st.session_state["_amz_daily_xls_2"], file_name=f"{tgt_m_int}月.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True, key="dl_amz_daily_2_go")
        else:
            if st.button(f"📥 ② セラー日別（{tgt_m_int}月.xlsx）を作成", use_container_width=True, key="prep_amz_daily_2"):
                with st.spinner("セラー日別31日シートExcelを作成中..."):
                    st.session_state["_amz_daily_xls_2"] = generate_monthly_31_sheets_excel("seller", seller_summary_df, vendor_summary_df, raw_daily_df_map, v_df_month)
                st.rerun()
    with dl_c3:
        if st.session_state.get("_amz_daily_xls_3"):
            st.download_button(f"💾 ③ ベンダー日別（{tgt_m_int}月ベンダー.xlsx）を保存", data=st.session_state["_amz_daily_xls_3"], file_name=f"{tgt_m_int}月ベンダー.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", use_container_width=True, key="dl_amz_daily_3_go")
        else:
            if st.button(f"📥 ③ ベンダー日別（{tgt_m_int}月ベンダー.xlsx）を作成", use_container_width=True, key="prep_amz_daily_3"):
                with st.spinner("ベンダー日別31日シートExcelを作成中..."):
                    st.session_state["_amz_daily_xls_3"] = generate_monthly_31_sheets_excel("vendor", seller_summary_df, vendor_summary_df, raw_daily_df_map, v_df_month)
                st.rerun()

    _daily_sub_opt = st.radio(
        "表示シート",
        [
            f"🛒 セラー『注文数』シート（{len(daily_csv_map)}日分 / {s_tot_qty:,}個 / 売上 ¥{s_tot_sales:,}）",
            f"🏢 ベンダー『ベンダー注文数』シート（弥生連動 / {v_tot_qty:,}個 / 売上 ¥{v_tot_sales:,}）",
        ],
        horizontal=True,
        label_visibility="collapsed",
        key="amz_daily_sub_view_radio",
    )
    if _daily_sub_opt.startswith("🛒"):
        if daily_csv_meta:
            day_rows_sum = []
            for _dk in sorted(daily_csv_meta.keys()):
                _mi = daily_csv_meta[_dk]
                _p_day = daily_csv_map.get(_dk, pd.DataFrame())
                _mt_s = (datetime.utcfromtimestamp(_mi["mtime"]) + timedelta(hours=9)).strftime("%m/%d %H:%M") if _mi.get("mtime", 0) > 0 else "-"
                _d_sales = int(_mi.get("sales", 0))
                day_rows_sum.append({
                    "日付": f"{tgt_m_int}月{_dk}日",
                    "データ元": _mi.get("src", "-"),
                    "注文数": int(_mi.get("qty", 0)),
                    "売上額(税込)": _d_sales,
                    "税抜目安": int(round(_d_sales / 1.10)),
                    "稼働SKU数": int((_p_day["qty"] > 0).sum()) if not _p_day.empty else 0,
                    "セッション": int(_p_day["sess"].sum()) if not _p_day.empty else 0,
                    "ページビュー": int(_p_day["pv"].sum()) if not _p_day.empty else 0,
                    "更新日時": _mt_s,
                })
            with st.expander(f"📅 日別 注文数・売上合計一覧（{len(day_rows_sum)}日分 ／ 合計 {s_tot_qty:,}個 ・ 税込 ¥{s_tot_sales:,}）", expanded=False):
                _day_tot_df = pd.DataFrame([{
                    "日付": "合計",
                    "データ元": f"{len(day_rows_sum)}日合計",
                    "注文数": s_tot_qty,
                    "売上額(税込)": s_tot_sales,
                    "税抜目安": s_tot_sales_ex,
                    "稼働SKU数": s_tot_skus,
                    "セッション": sum(r["セッション"] for r in day_rows_sum),
                    "ページビュー": sum(r["ページビュー"] for r in day_rows_sum),
                    "更新日時": "-",
                }])
                render_universal_table(pd.concat([_day_tot_df, pd.DataFrame(day_rows_sum[::-1])], ignore_index=True), max_h=340)

        if not seller_summary_df.empty:
            _s_disp = pd.concat([_build_seller_total_row(seller_summary_df), seller_summary_df], ignore_index=True)
            render_universal_table(_s_disp, max_h=560)
        else:
            st.info(f"まだ {amz_target_ym} のセラー注文データがありません。上の **「⚡ {tgt_m_int}月の最新売れ数をSP-APIから今すぐ取得」** を押すか、日次CSVをアップロードしてください。")
    else:
        if not vendor_summary_df.empty:
            _v_only_pos = st.checkbox("注文数1個以上の商品のみ画面表示（Excelには全件出力されます）", value=True, key="amz_daily_vendor_pos_only")
            _v_base = vendor_summary_df[vendor_summary_df["合計"] > 0] if _v_only_pos else vendor_summary_df
            _v_disp = pd.concat([_build_vendor_total_row(_v_base), _v_base], ignore_index=True) if not _v_base.empty else _v_base
            render_universal_table(_v_disp, max_h=560)
        else:
            st.info(f"{amz_target_ym} のアマゾンベンダー売上データがまだありません。")
    st.stop()
