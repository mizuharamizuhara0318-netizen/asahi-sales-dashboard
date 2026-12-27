# -*- coding: utf-8 -*-
"""
スマホ版「外出営業ポケット（?mobile=2）」コア純粋エンジン
- 朝バッチ事前集計JSON 2本（mobile_customer_brief.json / mobile_sales_summary.json、合計1MB未満）の構築
- 月初0件ガード・24時間鮮度チェック・4系統得意先名寄せ（core.normalizers 流用）
- 色違いSKUファミリー自動抽出（例外辞書つき）
- 99999異常単価・0円以下を「別途お見積」へ強制ガード
- Linux (fonts-noto-cjk .ttc) / Windows 共通の日本語フォント解決 ＆ 幅1000px Retina見積PNG生成
"""
from __future__ import annotations

import calendar
from datetime import datetime, timedelta
import io
import json
import os
import re
import unicodedata

import pandas as pd
from PIL import Image, ImageDraw, ImageFont

from core.normalizers import (
    DEFAULT_STAFF_TARGETS,
    _exclude_smilekids_cust,
    clean_code_str,
    clean_cust_name,
    clean_num,
    convert_staff_name,
    normalize_target_staff_name,
)


# ==========================================================
# 1. 安全単価ガード・在庫判定・色違いSKU抽出
# ==========================================================
def sanitize_client_price(price_val) -> tuple[int, bool]:
    """99999等の未登録異常単価・0円以下がお客様画面や見積PNGへ出ないよう強制ガード"""
    try:
        p = int(round(float(price_val or 0)))
    except Exception:
        return 0, False
    if p <= 0 or p >= 90000:
        return 0, False
    return p, True


def format_client_price_text(price_val) -> str:
    p, ok = sanitize_client_price(price_val)
    return f"¥{p:,}" if ok else "別途お見積"


_COLOR_SUFFIX_RE = re.compile(r"^([A-Z]{2,5}-?\d{2,5})(BK|WH|W|B|R|BL|PK|YE|GR|GY|SV|GD|BR|NV|OR|IV|BE|CG|SL|A|N)$", re.IGNORECASE)
_COLOR_LABELS = {
    "BK": "ブラック", "B": "ブラック", "WH": "ホワイト", "W": "ホワイト",
    "R": "レッド", "BL": "ブルー", "PK": "ピンク", "YE": "イエロー",
    "GR": "グリーン", "GY": "グレー", "SV": "シルバー", "SL": "シルバー",
    "GD": "ゴールド", "BR": "ブラウン", "NV": "ネイビー", "OR": "オレンジ",
    "IV": "アイボリー", "BE": "ベージュ",
}


def extract_color_family_map(skus: list[str]) -> dict[str, list[str]]:
    """
    実マスター品番一覧から色違い・姉妹品ファミリー（2色以上存在するもの）を安全抽出する。
    Returns: {sku: [sibling_sku1, sibling_sku2, ...]}
    """
    by_base: dict[str, list[str]] = {}
    clean_skus = sorted({clean_code_str(s) for s in (skus or []) if clean_code_str(s)})
    sku_set = set(clean_skus)

    for sk in clean_skus:
        m = _COLOR_SUFFIX_RE.match(sk)
        if m:
            base = m.group(1).upper()
            by_base.setdefault(base, []).append(sk)
            if base in sku_set and base not in by_base[base]:
                by_base[base].insert(0, base)

    out: dict[str, list[str]] = {}
    for _base, members in by_base.items():
        if len(members) >= 2:
            uniq = list(dict.fromkeys(members))
            for sk in uniq:
                out[sk] = uniq
    return out


def get_color_short_label(sku: str) -> str:
    m = _COLOR_SUFFIX_RE.match(str(sku or "").strip())
    if not m:
        return "標準"
    suf = m.group(2).upper()
    return _COLOR_LABELS.get(suf, suf)


def calc_mobile_stock_status(
    *,
    free_now: int,
    uninspected: int = 0,
    next_qty: int = 0,
    next_eta: str = "",
    safety_stock: int = 0,
    req_qty: int = 100,
) -> dict:
    req_qty = max(1, int(req_qty or 1))
    free_now = max(0, int(free_now or 0))
    uninspected = max(0, int(uninspected or 0))
    next_qty = max(0, int(next_qty or 0))
    safety_stock = max(0, int(safety_stock or 0))

    free_with_uninsp = free_now + uninspected
    free_with_eta = free_with_uninsp + next_qty
    safety_warn = (safety_stock > 0) and ((free_with_uninsp - req_qty) < safety_stock)

    if free_now >= req_qty:
        level, badge = "ok", "🟢 即納OK"
        client_eta = "最短当日〜翌営業日出荷可"
        bg, fg, bd = "#ecfdf5", "#065f46", "#6ee7b7"
    elif free_with_uninsp >= req_qty:
        level, badge = "check", "🟡 要検品確認"
        client_eta = "1〜2営業日以内の出荷目安（検品後）"
        bg, fg, bd = "#fffbeb", "#b45309", "#fcd34d"
    elif next_qty > 0 and free_with_eta >= req_qty:
        level, badge = "split", "🟠 分納・入荷待ち"
        eta_lbl = next_eta or "次回入荷"
        client_eta = f"先出し{free_now:,}個即納／残は{eta_lbl}後" if free_now > 0 else f"{eta_lbl}後の出荷"
        bg, fg, bd = "#fff7ed", "#c2410c", "#fdba74"
    else:
        level, badge = "short", "🔴 在庫不足"
        client_eta = f"一部納期ご相談（現即納 {free_now:,}個）"
        bg, fg, bd = "#fef2f2", "#b91c1c", "#fca5a5"

    return {
        "req_qty": req_qty,
        "free_now": free_now,
        "uninspected": uninspected,
        "free_with_uninsp": free_with_uninsp,
        "free_with_eta": free_with_eta,
        "safety_warn": safety_warn,
        "level": level,
        "badge": badge,
        "client_eta": client_eta,
        "bg": bg,
        "fg": fg,
        "bd": bd,
    }


# ==========================================================
# 2. 朝バッチ事前集計JSON 2本の構築（合計1MB未満・月初0件ガード）
# ==========================================================
def _calc_bizday_progress_pct(ref_dt: datetime) -> float:
    """月内の平日（月〜金）消化率(%)を算出"""
    yr, mo = ref_dt.year, ref_dt.month
    last_day = calendar.monthrange(yr, mo)[1]
    total_bd = sum(1 for d in range(1, last_day + 1) if datetime(yr, mo, d).weekday() < 5)
    passed_bd = sum(1 for d in range(1, min(ref_dt.day, last_day) + 1) if datetime(yr, mo, d).weekday() < 5)
    return round(passed_bd / max(total_bd, 1) * 100.0, 1)


def _fiscal_start_ym(ref_dt: datetime) -> int:
    """7月期首（7月〜翌6月）の期首 YYYYMM を返す"""
    fy_start_yr = ref_dt.year if ref_dt.month >= 7 else (ref_dt.year - 1)
    return fy_start_yr * 100 + 7


def build_mobile_brief_jsons(
    sales_df: pd.DataFrame | None,
    *,
    staff_targets: dict | None = None,
    now_dt: datetime | None = None,
    max_customers: int = 350,
) -> tuple[dict, dict]:
    """
    売上DFからスマホ版用の超軽量事前集計JSON 2本を構築する純粋関数（合計1MB未満設計）。
    - mobile_customer_brief.json : 得意先別カルテ（売上・前年比・粗利率・直近6ヶ月推移・休眠3品・未導入3品）
    - mobile_sales_summary.json  : 全社＆担当者別の当月・期累計・進捗ペース・要フォローTOP5・商品TOP10
    """
    now = now_dt or datetime.now()
    gen_iso = now.strftime("%Y-%m-%d %H:%M:%S")
    cur_ym = now.year * 100 + now.month
    prev_yr_ym = (now.year - 1) * 100 + now.month
    targets = staff_targets if staff_targets is not None else DEFAULT_STAFF_TARGETS
    biz_pct = _calc_bizday_progress_pct(now)

    empty_cust = {
        "schema_version": 1,
        "generated_at": gen_iso,
        "target_month": f"{now.year}/{now.month:02d}",
        "is_month_start_empty": True,
        "customers": {},
    }
    empty_sales = {
        "schema_version": 1,
        "generated_at": gen_iso,
        "target_month": f"{now.year}/{now.month:02d}",
        "sales_max_date": "",
        "is_month_start_empty": True,
        "bizday_progress_pct": biz_pct,
        "company_total": {"sales": 0, "target": 0, "ach_pct": 0.0, "yoy_pct": None, "margin_pct": 0.0, "fiscal_ytd_sales": 0, "fiscal_ytd_target": 0},
        "by_staff": [],
        "down_customers": [],
        "top_customers": [],
        "top_products": [],
        "new_products": [],
    }
    if sales_df is None or sales_df.empty:
        return empty_cust, empty_sales

    d = _exclude_smilekids_cust(sales_df).copy()
    if d.empty:
        return empty_cust, empty_sales

    # 日付列・金額列・粗利列・得意先列・担当列の柔軟解決
    date_col = next((c for c in ("伝票日付", "売上日", "日付", "date") if c in d.columns), None)
    amt_col = next((c for c in ("売上金額", "販売金額", "金額") if c in d.columns), None)
    prof_col = next((c for c in ("粗利額", "粗利") if c in d.columns), None)
    cost_col = next((c for c in ("原価合計", "原価金額") if c in d.columns), None)
    cust_col = next((c for c in ("得意先名", "会社名") if c in d.columns), None)
    staff_col = next((c for c in ("担当者名", "担当者") if c in d.columns), None)
    sku_col = next((c for c in ("商品コード", "品番", "商品番号") if c in d.columns), None)
    pname_col = next((c for c in ("商品名",) if c in d.columns), None)

    if not date_col or not amt_col or not cust_col:
        return empty_cust, empty_sales

    d["_dt"] = pd.to_datetime(d[date_col], errors="coerce")
    d = d.dropna(subset=["_dt"]).copy()
    if d.empty:
        return empty_cust, empty_sales

    d["_ym"] = d["_dt"].dt.year * 100 + d["_dt"].dt.month
    d["_amt"] = pd.to_numeric(d[amt_col], errors="coerce").fillna(0.0)
    if prof_col:
        d["_prof"] = pd.to_numeric(d[prof_col], errors="coerce").fillna(0.0)
    elif cost_col:
        d["_prof"] = d["_amt"] - pd.to_numeric(d[cost_col], errors="coerce").fillna(0.0)
    else:
        d["_prof"] = 0.0
    d["_cust"] = d[cust_col].map(clean_cust_name)
    d = d[d["_cust"] != ""].copy()
    d["_staff"] = (
        d[staff_col].map(lambda v: normalize_target_staff_name(convert_staff_name(v)))
        if staff_col else ""
    )
    d["_sku"] = d[sku_col].map(clean_code_str) if sku_col else ""
    d["_pname"] = d[pname_col].fillna("").astype(str).str.strip() if pname_col else ""

    max_dt = d["_dt"].max()
    sales_max_date = max_dt.strftime("%Y/%m/%d") if pd.notna(max_dt) else ""

    # 基準月：当月データが0件（月初1日等）でもクラッシュせず is_month_start_empty=True で記録
    df_cur = d[d["_ym"] == cur_ym]
    is_month_start_empty = df_cur.empty
    df_prev = d[d["_ym"] == prev_yr_ym]
    fy_start = _fiscal_start_ym(now)
    df_ytd = d[(d["_ym"] >= fy_start) & (d["_ym"] <= cur_ym)]

    # 全社サマリー
    cur_sales = int(round(df_cur["_amt"].sum()))
    cur_prof = int(round(df_cur["_prof"].sum()))
    prev_sales = int(round(df_prev["_amt"].sum()))
    ytd_sales = int(round(df_ytd["_amt"].sum()))

    total_m_target = sum(int((v.get("monthly") or {}).get(now.month, 0)) for v in targets.values())
    fy_months = []
    y_c, m_c = fy_start // 100, fy_start % 100
    while (y_c * 100 + m_c) <= cur_ym:
        fy_months.append(m_c)
        m_c += 1
        if m_c > 12:
            m_c = 1
            y_c += 1
    total_ytd_target = sum(sum(int((v.get("monthly") or {}).get(mm, 0)) for mm in fy_months) for v in targets.values())

    # 担当者別サマリー
    by_staff = []
    all_staffs = list(dict.fromkeys(list(targets.keys()) + [s for s in df_cur["_staff"].unique() if s]))
    for stf in all_staffs:
        s_cur = df_cur[df_cur["_staff"] == stf]
        s_prev = df_prev[df_prev["_staff"] == stf]
        s_ytd = df_ytd[df_ytd["_staff"] == stf]
        amt_s = int(round(s_cur["_amt"].sum()))
        prof_s = int(round(s_cur["_prof"].sum()))
        prev_s = int(round(s_prev["_amt"].sum()))
        ytd_s = int(round(s_ytd["_amt"].sum()))
        t_m = int((targets.get(stf, {}).get("monthly") or {}).get(now.month, 0))
        t_ytd = sum(int((targets.get(stf, {}).get("monthly") or {}).get(mm, 0)) for mm in fy_months)
        if amt_s == 0 and t_m == 0 and ytd_s == 0:
            continue
        by_staff.append({
            "staff": stf,
            "sales": amt_s,
            "target": t_m,
            "ach_pct": round(amt_s / t_m * 100.0, 1) if t_m > 0 else None,
            "yoy_pct": round(amt_s / prev_s * 100.0, 1) if prev_s > 0 else None,
            "margin_pct": round(prof_s / amt_s * 100.0, 1) if amt_s > 0 else 0.0,
            "fiscal_ytd_sales": ytd_s,
            "fiscal_ytd_target": t_ytd,
        })
    by_staff.sort(key=lambda x: -x["sales"])

    # 直近6ヶ月リスト（YYYY/MM）
    ym_6 = []
    yy, mm = now.year, now.month
    for _ in range(6):
        ym_6.append(yy * 100 + mm)
        mm -= 1
        if mm == 0:
            mm = 12
            yy -= 1
    ym_6.reverse()

    # 他社導入の多い定番人気SKU TOP30（未導入提案の母集団）
    recent_12m_ym = (now.year - 1) * 100 + now.month
    df_12m = d[d["_ym"] >= recent_12m_ym]
    sku_to_name = (
        d[d["_sku"] != ""].drop_duplicates(subset=["_sku"]).set_index("_sku")["_pname"].to_dict()
        if not d.empty else {}
    )
    pop_skus = []
    if not df_12m.empty and sku_col:
        pop_g = (
            df_12m[df_12m["_sku"] != ""]
            .groupby("_sku")
            .agg(cust_cnt=("_cust", "nunique"), sales=("_amt", "sum"))
            .sort_values(["cust_cnt", "sales"], ascending=[False, False])
            .head(30)
        )
        pop_skus = [(sk, int(r["cust_cnt"]), sku_to_name.get(sk, sk)) for sk, r in pop_g.iterrows()]

    # 得意先カルテ（直近12ヶ月売上上位 max_customers 社を収録して1MB未満に厳密制御）
    cust_12m = (
        df_12m.groupby("_cust")["_amt"].sum().sort_values(ascending=False).head(max_customers)
        if not df_12m.empty else pd.Series(dtype=float)
    )
    cur_by_c = df_cur.groupby("_cust").agg(sales=("_amt", "sum"), prof=("_prof", "sum")).to_dict("index")
    prev_by_c = df_prev.groupby("_cust")["_amt"].sum().to_dict()

    customers_dict = {}
    down_customers = []
    for rank_i, (cname, _s12) in enumerate(cust_12m.items(), 1):
        sub_c = d[d["_cust"] == cname]
        sub_12 = df_12m[df_12m["_cust"] == cname]
        stf_mode = sub_12["_staff"].mode().iloc[0] if (not sub_12.empty and not sub_12["_staff"].mode().empty) else ""
        c_cur = int(round(cur_by_c.get(cname, {}).get("sales", 0.0)))
        c_prof = int(round(cur_by_c.get(cname, {}).get("prof", 0.0)))
        c_prev = int(round(prev_by_c.get(cname, 0.0)))
        yoy_p = round(c_cur / c_prev * 100.0, 1) if c_prev > 0 else None

        s12_sum = float(sub_12["_amt"].sum())
        p12_sum = float(sub_12["_prof"].sum())
        avg_mgn = round(p12_sum / s12_sum * 100.0, 1) if s12_sum > 0 else 0.0
        last_dt = sub_c["_dt"].max()
        last_dt_s = last_dt.strftime("%Y/%m/%d") if pd.notna(last_dt) else ""

        # 直近6ヶ月推移
        m6_map = sub_c[sub_c["_ym"].isin(ym_6)].groupby("_ym")["_amt"].sum().to_dict()
        trend_6m = [{"ym": f"{ym // 100}/{ym % 100:02d}", "sales": int(round(m6_map.get(ym, 0.0)))} for ym in ym_6]

        # 以前買っていたが直近3ヶ月止まっている商品（上位3）
        recent_3m_ym = ym_6[-3] if len(ym_6) >= 3 else cur_ym
        bought_12_skus = set(sub_12["_sku"].unique()) - {""}
        bought_3m_skus = set(sub_c[sub_c["_ym"] >= recent_3m_ym]["_sku"].unique()) - {""}
        stopped = []
        if bought_12_skus:
            stop_cands = bought_12_skus - bought_3m_skus
            if stop_cands:
                sg = (
                    sub_12[sub_12["_sku"].isin(stop_cands)]
                    .groupby("_sku")
                    .agg(sales=("_amt", "sum"), last_ym=("_ym", "max"))
                    .sort_values("sales", ascending=False)
                    .head(3)
                )
                for sk_s, sr in sg.iterrows():
                    ly = int(sr["last_ym"])
                    stopped.append({
                        "sku": sk_s,
                        "name": sku_to_name.get(sk_s, sk_s)[:24],
                        "last_month": f"{ly // 100}/{ly % 100:02d}",
                    })

        # 他社人気だが未導入の商品（上位3）
        unadopted = []
        for sk_p, c_cnt, nm_p in pop_skus:
            if sk_p not in bought_12_skus:
                unadopted.append({"sku": sk_p, "name": nm_p[:24], "adopted_companies": c_cnt})
                if len(unadopted) >= 3:
                    break

        customers_dict[cname] = {
            "name": cname,
            "staff": stf_mode,
            "rank_order": rank_i,
            "month_sales": c_cur,
            "yoy_prev_sales": c_prev,
            "yoy_pct": yoy_p,
            "last_order_date": last_dt_s,
            "avg_margin_pct": avg_mgn,
            "trend_6m": trend_6m,
            "stopped_items": stopped,
            "unadopted_items": unadopted,
        }
        if c_prev >= 100000 and c_cur < c_prev:
            down_customers.append({
                "name": cname,
                "staff": stf_mode,
                "month_sales": c_cur,
                "yoy_prev_sales": c_prev,
                "diff": c_cur - c_prev,
                "yoy_pct": yoy_p,
            })

    down_customers.sort(key=lambda x: x["diff"])

    top_customers = [
        {"name": cn, "sales": int(round(val))}
        for cn, val in df_cur.groupby("_cust")["_amt"].sum().sort_values(ascending=False).head(10).items()
    ]
    top_products = [
        {"sku": sk, "name": sku_to_name.get(sk, sk)[:26], "sales": int(round(val))}
        for sk, val in df_cur[df_cur["_sku"] != ""].groupby("_sku")["_amt"].sum().sort_values(ascending=False).head(10).items()
    ]

    cust_brief_json = {
        "schema_version": 1,
        "generated_at": gen_iso,
        "target_month": f"{now.year}/{now.month:02d}",
        "is_month_start_empty": bool(is_month_start_empty),
        "customer_count": len(customers_dict),
        "customers": customers_dict,
    }
    sales_summary_json = {
        "schema_version": 1,
        "generated_at": gen_iso,
        "target_month": f"{now.year}/{now.month:02d}",
        "sales_max_date": sales_max_date,
        "is_month_start_empty": bool(is_month_start_empty),
        "bizday_progress_pct": biz_pct,
        "company_total": {
            "sales": cur_sales,
            "target": total_m_target,
            "ach_pct": round(cur_sales / total_m_target * 100.0, 1) if total_m_target > 0 else 0.0,
            "yoy_pct": round(cur_sales / prev_sales * 100.0, 1) if prev_sales > 0 else None,
            "margin_pct": round(cur_prof / cur_sales * 100.0, 1) if cur_sales > 0 else 0.0,
            "fiscal_ytd_sales": ytd_sales,
            "fiscal_ytd_target": total_ytd_target,
        },
        "by_staff": by_staff,
        "down_customers": down_customers[:5],
        "top_customers": top_customers,
        "top_products": top_products,
        "new_products": top_products[:5],
    }
    return cust_brief_json, sales_summary_json


def is_brief_json_stale(generated_at_str: str, max_hours: int = 24, now_dt: datetime | None = None) -> bool:
    if not generated_at_str:
        return True
    try:
        dt = datetime.strptime(str(generated_at_str).strip()[:19], "%Y-%m-%d %H:%M:%S")
        ref = now_dt or datetime.now()
        return (ref - dt) > timedelta(hours=max_hours)
    except Exception:
        return True


# ==========================================================
# 3. Linux / Windows 共通フォント解決 ＆ 幅1000px Retina見積PNG生成
# ==========================================================
def resolve_jp_font_paths() -> tuple[str | None, str | None]:
    bold_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKjp-Bold.otf",
        "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
        r"C:\Windows\Fonts\YuGothB.ttc",
        r"C:\Windows\Fonts\meiryob.ttc",
        r"C:\Windows\Fonts\msgothic.ttc",
    ]
    reg_candidates = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJKjp-Regular.otf",
        "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
        r"C:\Windows\Fonts\YuGothM.ttc",
        r"C:\Windows\Fonts\meiryo.ttc",
        r"C:\Windows\Fonts\msgothic.ttc",
    ]
    b_path = next((p for p in bold_candidates if os.path.exists(p)), None)
    r_path = next((p for p in reg_candidates if os.path.exists(p)), b_path)
    return r_path, b_path


def _load_jp_font(size: int, bold: bool = False):
    reg_p, bold_p = resolve_jp_font_paths()
    path = bold_p if bold else reg_p
    if path:
        try:
            return ImageFont.truetype(path, size=size)
        except Exception:
            pass
    return ImageFont.load_default()


def _wrap_px(draw, text: str, font, max_width: int) -> list[str]:
    lines = []
    for para in str(text or "").split("\n"):
        buf = ""
        for ch in para:
            if draw.textlength(buf + ch, font=font) <= max_width:
                buf += ch
            else:
                if buf:
                    lines.append(buf)
                buf = ch
        if buf or not para:
            lines.append(buf)
    return lines or [""]


def _strip_emoji_pil(text: str) -> str:
    for k, v in (("🟢 ", "● "), ("🟡 ", "▲ "), ("🟠 ", "◆ "), ("🔴 ", "■ "), ("🟢", "●"), ("🟡", "▲"), ("🟠", "◆"), ("🔴", "■")):
        text = str(text or "").replace(k, v)
    return text


def generate_mobile_quote_png_bytes(company_name: str, client_rows: list[dict]) -> bytes:
    """iPhone長押しコピー→LINE貼付向け 幅1000px Retina見積PNG（99999は必ず『別途お見積』、原価/粗利ゼロ）"""
    W = 1000
    today_str = datetime.now().strftime("%Y/%m/%d")
    valid_str = (datetime.now() + timedelta(days=14)).strftime("%Y/%m/%d")
    is_single = (len(client_rows) == 1)

    f_hdr_sub = _load_jp_font(28, bold=True)
    f_hdr_main = _load_jp_font(44, bold=True)
    f_hdr_co = _load_jp_font(25, bold=False)
    f_sec = _load_jp_font(30, bold=True)
    f_prod = _load_jp_font(38 if is_single else 34, bold=True)
    f_sku = _load_jp_font(26, bold=True)
    f_detail = _load_jp_font(29, bold=True)
    f_price_xl = _load_jp_font(70, bold=True)
    f_price_lg = _load_jp_font(44, bold=True)
    f_badge = _load_jp_font(26, bold=True)
    f_note = _load_jp_font(24, bold=False)

    dd = ImageDraw.Draw(Image.new("RGB", (W, 100), "#f8fafc"))
    safe_rows = []
    for r in client_rows:
        up, ok = sanitize_client_price(r.get("unit_price", 0))
        qty = max(1, int(r.get("qty", 1)))
        safe_rows.append({**r, "unit_price": up, "price_ok": ok, "qty": qty, "subtotal": up * qty if ok else 0})

    total_ex = sum(r["subtotal"] for r in safe_rows)
    total_inc = int(round(total_ex * 1.10))
    all_price_ok = all(r["price_ok"] for r in safe_rows)

    if is_single:
        r = safe_rows[0]
        name_lines = _wrap_px(dd, r["name"], f_prod, W - 120)
        eta_lines = _wrap_px(dd, r.get("client_eta", ""), f_detail, 390)
        box_h = 248 + max(1, len(eta_lines)) * 42
        H = 218 + (116 + len(name_lines) * 50) + 24 + box_h + 24 + 220 + 150
    else:
        row_hs = []
        for r in safe_rows:
            nl = _wrap_px(dd, r["name"], f_prod, W - 130)
            el = _wrap_px(dd, f"納期目安: {r.get('client_eta', '')}", f_detail, W - 130)
            row_hs.append(210 + len(nl) * 44 + max(1, len(el)) * 38)
        H = 218 + 195 + sum(row_hs) + len(safe_rows) * 20 + 155

    img = Image.new("RGB", (W, H), "#f1f5f9")
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, W, 192], fill="#0f766e")
    draw.rectangle([0, 192, W, 200], fill="#14b8a6")
    title_top = "商品単価・納期のご案内" if is_single else "御見積・納期回答（仮）"
    draw.text((44, 24), f"{title_top}  |  {today_str}", fill="#ccfbf1", font=f_hdr_sub)
    to_lbl = f"{company_name} 様" if (company_name and "未指定" not in company_name) else "お取引先様 御中"
    draw.text((44, 72), to_lbl[:22], fill="#ffffff", font=f_hdr_main)
    draw.text((44, 142), "旭電機化成株式会社  営業担当", fill="#99f6e4", font=f_hdr_co)

    status_colors = {
        "ok": ("#ecfdf5", "#047857", "#6ee7b7"),
        "check": ("#fffbeb", "#b45309", "#fcd34d"),
        "split": ("#fff7ed", "#c2410c", "#fdba74"),
        "short": ("#fef2f2", "#b91c1c", "#fca5a5"),
    }
    y = 224
    if is_single:
        r = safe_rows[0]
        nl = _wrap_px(draw, r["name"], f_prod, W - 120)
        ch = 110 + len(nl) * 50
        draw.rounded_rectangle([36, y, W - 36, y + ch], radius=22, fill="#ffffff", outline="#cbd5e1", width=2)
        draw.text((62, y + 24), f"品番: {r['sku']}   /   JAN: {r.get('jan') or '-'}", fill="#475569", font=f_sku)
        ny = y + 70
        for line in nl:
            draw.text((62, ny), line, fill="#0f172a", font=f_prod)
            ny += 50
        y += ch + 24

        el = _wrap_px(draw, r.get("client_eta", ""), f_detail, 390)
        bh = 244 + max(1, len(el)) * 40
        draw.rounded_rectangle([36, y, 488, y + bh], radius=22, fill="#ffffff", outline="#0f766e", width=4)
        draw.text((62, y + 26), "御社ご提供単価（税別）", fill="#0f766e", font=f_sec)
        draw.text((62, y + 84), format_client_price_text(r["unit_price"]), fill="#0f172a", font=f_price_xl)
        if r.get("msrp"):
            draw.text((62, y + 186), f"参考上代 ¥{int(r['msrp']):,}", fill="#334155", font=f_detail)

        s_bg, s_fg, s_bd = status_colors.get(r.get("level", "ok"), ("#f8fafc", "#334155", "#cbd5e1"))
        draw.rounded_rectangle([512, y, W - 36, y + bh], radius=22, fill=s_bg, outline=s_bd, width=4)
        draw.text((538, y + 26), "在庫・ご納期目安", fill=s_fg, font=f_sec)
        draw.text((538, y + 84), _strip_emoji_pil(r.get("badge", "")), fill=s_fg, font=f_price_lg)
        ey = y + 160
        for line in el:
            draw.text((538, ey), line, fill="#0f172a", font=f_detail)
            ey += 40
        y += bh + 24

        draw.rounded_rectangle([36, y, W - 36, y + 210], radius=22, fill="#0f172a", outline="#0f172a", width=2)
        draw.text((64, y + 24), f"ご依頼数量 {r['qty']:,}個 の合計金額目安（税別）", fill="#cbd5e1", font=f_sec)
        tot_s = f"¥{total_ex:,}" if r["price_ok"] else "別途お見積"
        draw.text((64, y + 72), tot_s, fill="#ffffff", font=f_price_xl)
        sub_ln = f"単価 {format_client_price_text(r['unit_price'])} × {r['qty']:,}個 ／ 税込目安 ¥{total_inc:,}" if r["price_ok"] else "担当より正式単価をご案内いたします"
        draw.text((64, y + 158), sub_ln, fill="#5eead4", font=f_detail)
        y += 232
    else:
        draw.rounded_rectangle([36, y, W - 36, y + 182], radius=22, fill="#0f172a", outline="#0f172a", width=2)
        draw.text((64, y + 22), f"合計金額目安（全{len(safe_rows)}品目・税別）", fill="#cbd5e1", font=f_sec)
        draw.text((64, y + 66), f"¥{total_ex:,}" if all_price_ok else f"¥{total_ex:,}＋別途見積品", fill="#ffffff", font=f_price_xl)
        draw.text((64, y + 142), f"税込合計目安：¥{total_inc:,}", fill="#5eead4", font=f_detail)
        y += 204
        for idx, r in enumerate(safe_rows, 1):
            nl = _wrap_px(draw, r["name"], f_prod, W - 130)
            el = _wrap_px(draw, f"納期目安: {r.get('client_eta', '')}", f_detail, W - 130)
            rh = 204 + len(nl) * 44 + max(1, len(el)) * 38
            draw.rounded_rectangle([36, y, W - 36, y + rh], radius=20, fill="#ffffff", outline="#cbd5e1", width=2)
            draw.text((62, y + 22), f"No.{idx}  {r['sku']}  /  JAN:{r.get('jan') or '-'}", fill="#475569", font=f_sku)
            s_bg, s_fg, s_bd = status_colors.get(r.get("level", "ok"), ("#f8fafc", "#334155", "#cbd5e1"))
            bt = _strip_emoji_pil(r.get("badge", ""))
            bw = int(draw.textlength(bt, font=f_badge)) + 34
            draw.rounded_rectangle([W - 58 - bw, y + 14, W - 58, y + 58], radius=12, fill=s_bg, outline=s_bd, width=2)
            draw.text((W - 58 - bw + 17, y + 20), bt, fill=s_fg, font=f_badge)
            ny = y + 68
            for line in nl:
                draw.text((62, ny), line, fill="#0f172a", font=f_prod)
                ny += 44
            draw.line([62, ny + 6, W - 62, ny + 6], fill="#e2e8f0", width=2)
            up_d = format_client_price_text(r["unit_price"])
            sub_d = f"¥{r['subtotal']:,}" if r["price_ok"] else "別途お見積"
            draw.text((62, ny + 18), f"単価 {up_d} × {r['qty']:,}個 ＝ 小計 {sub_d}", fill="#0f172a", font=f_sec)
            ey = ny + 66
            for line in el:
                draw.text((62, ey), line, fill=s_fg, font=f_detail)
                ey += 38
            y += rh + 20

    draw.line([44, y + 6, W - 44, y + 6], fill="#cbd5e1", width=2)
    draw.text((44, y + 22), f"※ 表示価格は税別です。本ご案内の有効目安：{valid_str} まで", fill="#475569", font=f_note)
    draw.text((44, y + 56), "※ 在庫は流動的のため、ご発注確定時に正式確保いたします。", fill="#475569", font=f_note)
    draw.text((44, y + 90), "※ 正式な社印付き御見積書が必要な際はお申し付けください。", fill="#64748b", font=f_note)

    out = io.BytesIO()
    img.save(out, format="PNG", optimize=True)
    return out.getvalue()


def build_mobile_reply_texts(company_name: str, staff_name: str, rows_enriched: list[dict]) -> tuple[str, str]:
    to_hdr = f"{company_name}\nご担当者様\n\n" if (company_name and "未指定" not in company_name) else ""
    lines_cli = [f"{to_hdr}お疲れ様です！お問い合わせありがとうございます。", "ご提供単価と現在の在庫・納期目安をご案内いたします。", ""]
    lines_int = ["【在庫確保依頼】（外出先より・弥生/スマレジ正規登録お願い）", f"得意先：{company_name}（担当：{staff_name or '-'}）", ""]
    total_ex = 0
    for r in rows_enriched:
        up, ok = sanitize_client_price(r.get("unit_price", 0))
        sub = up * int(r["qty"]) if ok else 0
        total_ex += sub
        lines_cli.append(f"■ {r['name']}（{r['sku']}）")
        lines_cli.append(f"  御社単価：{format_client_price_text(up)}（税別） × {r['qty']:,}個 ＝ {f'¥{sub:,}' if ok else '別途お見積'}")
        lines_cli.append(f"  納期目安：{r.get('client_eta', '')}")
        lines_cli.append("")
        lines_int.append(f"・{r['sku']} {r['name']} × {r['qty']:,}個（単価{format_client_price_text(up)}） / 即納フリー:{r.get('free_now', 0):,}")
    lines_cli.append(f"合計金額目安：¥{total_ex:,}（税別）／ 税込目安 ¥{int(round(total_ex * 1.10)):,}")
    lines_cli.append("※在庫は流動的ですので、ご確定の際はすぐ確保手配いたします。\nよろしくお願いいたします！")
    lines_int.append(f"\n合計：¥{total_ex:,}（税別）\n※弥生またはスマレジ在庫確保への登録をお願いします。")
    return "\n".join(lines_cli), "\n".join(lines_int)
