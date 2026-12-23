# -*- coding: utf-8 -*-
"""
疑似リアルタイム在庫コアエンジン（完全無料・社外送信ゼロ・純粋関数設計）
- 現行コードの5大落とし穴修正：
  1. ロジザードCSVの incoming_qty 複数品質行重複加算バグ修正 ＆ 入庫後二重計上防止（未来日検証）
  2. avail_qty（出荷可能数）と good_qty / 未検品 / 入荷予定の厳密分離（青山・名古屋別）
  3. 青山・名古屋それぞれの基準時刻アンカー（Drive modifiedTime 優先・min判定で片倉庫遅れ検知）
  4. ロジザード読込成功時は未掲載SKUを古い発注検討表へフォールバックせず 0 扱い
  5. B2Bキャッシュの76日超ゾンビ未出荷隔離・group_order_type 親子重複ガード・clean_code_str 統一
- 4ソース鮮度ガード（確信度 A / B / C：C時は 🟢即納OK を強制ロック）
- 翌朝8:30 自動答え合わせログ（予測 vs 実在庫の差分Δを記録）
"""
from datetime import datetime, timedelta
import json
import os
import re
import unicodedata

import pandas as pd

from core.normalizers import (
    _now_jst_safe,
    clean_code_str,
    clean_cust_name,
    clean_num,
    clean_product_name,
    normalize_target_staff_name,
)


SMAREGI_KAKUHO_WAREHOUSE_LABEL = "スマレジB2B(在庫確保)"
SMAREGI_KAKUHO_DEPT1_LABEL = "スマレジB2B(1課確保)"
SMAREGI_KAKUHO_DEPT2_LABEL = "スマレジB2B(2課確保)"

KAKUHO_DEPT1_STAFF_KEYS = ("小泉", "水原", "西山", "松平", "河端")
KAKUHO_DEPT2_STAFF_KEYS = ("鈴木", "穴山", "川村", "田中", "壯太", "壮太", "社長")
_KNOWN_SALES_STAFF_NAMES = (
    "小泉", "水原", "西山", "松平", "河端",
    "鈴木", "穴山", "川村", "田中", "安部", "萩原", "壯太", "壮太", "社長",
)
_SENSITIVE_NOTE_LINE_RE = re.compile(r'(?:パスワード|password|passwd|pass\s*[:：]|pw\s*[:：]|ログインid)', re.IGNORECASE)
_SALES_STAFF_LABEL_RE = re.compile(r'営業担当(?:者)?\s*[:：]\s*([^\s\r\n/／,、()（）\[\]【】]+)')


def sanitize_kakuho_note(raw_note, *, max_len=300):
    """備考・メモからパスワード等の機密行を除外し安全な表示用テキストのみ返す"""
    txt = str(raw_note or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not txt:
        return ""
    safe_lines = []
    for ln in txt.split("\n"):
        s_ln = ln.strip()
        if not s_ln:
            continue
        if _SENSITIVE_NOTE_LINE_RE.search(s_ln):
            continue
        safe_lines.append(s_ln)
    return " / ".join(safe_lines)[:int(max_len)]


def _extract_staff_name_from_text(raw_text, *, require_label=False):
    """『営業担当：水原』や担当者名文字列から正規化済み営業担当名を抽出（パスワード行は無視）"""
    safe_txt = sanitize_kakuho_note(raw_text, max_len=600)
    if not safe_txt:
        return ""
    m = _SALES_STAFF_LABEL_RE.search(safe_txt)
    if m:
        cand = str(m.group(1) or "").strip()
        if cand and cand not in ("--", "-", "なし", "未設定", "選択してください"):
            return normalize_target_staff_name(cand)
    if require_label:
        return ""
    if safe_txt in ("--", "-", "なし", "未設定", "選択してください"):
        return ""
    for k in _KNOWN_SALES_STAFF_NAMES:
        if k in safe_txt:
            return normalize_target_staff_name(k)
    if safe_txt == "原" or safe_txt.startswith("原 ") or safe_txt.startswith("原　") or "原壮太" in safe_txt or "原壯太" in safe_txt:
        return "原"
    return ""


def classify_kakuho_staff_dept(staff_name):
    """営業担当者名から '1課' / '2課' / ''（未分類）を判定する純粋関数"""
    s = str(staff_name or "").strip()
    if not s:
        return ""
    for k in KAKUHO_DEPT1_STAFF_KEYS:
        if k in s:
            return "1課"
    for k in KAKUHO_DEPT2_STAFF_KEYS:
        if k in s:
            return "2課"
    if s == "原" or s.startswith("原 ") or s.startswith("原　") or "原壮太" in s or "原壯太" in s:
        return "2課"
    return ""


def format_smaregi_kakuho_warehouse_label(dept):
    """1課/2課区分に応じたスマレジ在庫確保の倉庫ラベルを返す"""
    if dept == "1課":
        return SMAREGI_KAKUHO_DEPT1_LABEL
    if dept == "2課":
        return SMAREGI_KAKUHO_DEPT2_LABEL
    return SMAREGI_KAKUHO_WAREHOUSE_LABEL


def extract_sales_staff_from_b2b_order(od, *, cust_to_staff_map=None):
    """
    スマレジEC・B2Bの1伝票辞書から営業担当名を安全抽出する純粋関数。
    優先順位：
      1) 営業担当者フィールド（sales_staff / sales_charge / charge / staff_name / customer_charge 等）
      2) 顧客備考・ひとことメモ等の「営業担当：〇〇」（パスワード行は完全除外）
      3) 得意先名 → 弥生売上担当マスタ（cust_to_staff_map）による補完
    """
    if not isinstance(od, dict):
        return ""
    # 1) 営業担当者系フィールド（明示優先キー → 汎用キー名一致）
    priority_staff_keys = (
        "sales_staff", "sales_charge", "sales_charge_name", "sales_staff_name",
        "charge_name", "staff_name", "order_charge", "plg_raku2_sales_charge",
        "plg_raku2_charge", "customer_charge",
    )
    checked_keys = set()
    for k in priority_staff_keys:
        checked_keys.add(k)
        v = od.get(k)
        if isinstance(v, (str, int, float)) and str(v).strip():
            stf = _extract_staff_name_from_text(str(v), require_label=False)
            if stf:
                return stf
    for k, v in od.items():
        if k in checked_keys or not isinstance(v, str) or not v.strip():
            continue
        kl = str(k).lower()
        if any(tok in kl for tok in ("charge", "staff", "tanto", "sales_rep")):
            stf = _extract_staff_name_from_text(v, require_label=False)
            if stf:
                return stf

    # 2) 赤枠「顧客備考」「ひとことメモ」等のテキストから『営業担当：〇〇』を抽出
    priority_note_keys = (
        "customer_note", "customer_memo", "customer_remark", "customer_biko",
        "plg_raku2_customer_note", "note", "shop_memo", "order_message", "message",
    )
    checked_note_keys = set()
    for k in priority_note_keys:
        checked_note_keys.add(k)
        v = od.get(k)
        if isinstance(v, str) and v.strip():
            stf = _extract_staff_name_from_text(v, require_label=True)
            if stf:
                return stf
    for k, v in od.items():
        if k in checked_note_keys or not isinstance(v, str) or not v.strip():
            continue
        kl = str(k).lower()
        if any(tok in kl for tok in ("note", "memo", "biko", "remark")):
            stf = _extract_staff_name_from_text(v, require_label=True)
            if stf:
                return stf

    # 3) フォールバック：弥生売上の得意先→担当者マスタから補完
    if isinstance(cust_to_staff_map, dict) and cust_to_staff_map:
        raw_comp = str(od.get("order_company_name") or od.get("order_name01") or "").strip()
        if raw_comp:
            cand_keys = [raw_comp, clean_cust_name(raw_comp)]
            nfkc_comp = re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", raw_comp))
            if nfkc_comp and nfkc_comp not in cand_keys:
                cand_keys.append(nfkc_comp)
            for ck in cand_keys:
                if ck and ck in cust_to_staff_map and str(cust_to_staff_map[ck] or "").strip():
                    return normalize_target_staff_name(str(cust_to_staff_map[ck]).strip())
            # 正規化キー照合（スペースや全半角差吸収）
            for mk, mv in cust_to_staff_map.items():
                if not mv:
                    continue
                mk_n = re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", str(mk or "")))
                if mk_n and mk_n == nfkc_comp:
                    return normalize_target_staff_name(str(mv).strip())
    return ""


def format_smaregi_dept_breakdown_text(brk, *, compact=False):
    """split_kakuho_breakdown_for_sku() の結果から1課/2課内訳ラベルを生成する"""
    if not isinstance(brk, dict):
        return ""
    d1 = int(brk.get("smaregi_dept1_qty", 0) or 0)
    d2 = int(brk.get("smaregi_dept2_qty", 0) or 0)
    d_oth = int(brk.get("smaregi_other_qty", 0) or 0)
    if (d1 + d2) <= 0:
        return ""
    if compact:
        parts = []
        if d1 > 0:
            parts.append(f"1課{d1:,}")
        if d2 > 0:
            parts.append(f"2課{d2:,}")
        if d_oth > 0:
            parts.append(f"他{d_oth:,}")
        return "・".join(parts)
    parts = [f"1課：{d1:,}個", f"2課：{d2:,}個"]
    if d_oth > 0:
        parts.append(f"未分類：{d_oth:,}個")
    return " ／ ".join(parts)


def is_smaregi_kakuho_order(od):
    """
    スマレジEC・B2Bの1伝票が「有効な在庫確保フォルダ(ID=17)」伝票かを厳密判定する純粋関数。
    - キャンセル・取消・親まとめ伝票(group_order_type==1)・出荷済(commit_dateあり)は除外する。
    """
    if not isinstance(od, dict):
        return False
    st_cd = str(od.get("order_status", "") or "").strip().lower()
    st_nm = str(od.get("order_status_name", "") or "").strip()
    if st_cd in ("cancel", "cancelled", "71") or "キャンセル" in st_nm or "取消" in st_nm:
        return False
    if str(od.get("group_order_type", "0") or "0").strip() == "1":
        return False
    c_dt = str(od.get("commit_date", "") or "").strip()
    if c_dt and len(c_dt) >= 10 and not c_dt.startswith("0000"):
        return False
    return (st_cd == "17") or ("在庫確保" in st_nm)


def _fmt_smaregi_ymd_slash(val):
    s = str(val or "").strip()
    if len(s) < 10 or s.startswith("0000"):
        return ""
    return s[:10].replace("-", "/")


def _check_kakuho_row_stale(ord_dt_str, due_dt_str, *, ref_dt=None, stale_days=30):
    """受注日から stale_days 超経過、または納入期日超過かを判定し (is_stale, reason_str) を返す"""
    now = ref_dt or _now_jst_safe()
    today_d = now.date()
    reasons = []
    due_dt = _parse_any_dt(due_dt_str, ref_year=now.year)
    if due_dt is not None and due_dt.date() < today_d:
        over_d = (today_d - due_dt.date()).days
        reasons.append(f"期日超過{over_d}日")
    ord_dt = _parse_any_dt(ord_dt_str, ref_year=now.year)
    if ord_dt is not None:
        age_d = (today_d - ord_dt.date()).days
        if age_d > int(stale_days):
            reasons.append(f"{age_d}日経過")
    return bool(reasons), "・".join(reasons)


def extract_smaregi_kakuho_rows(orders_map, *, style="standard", now_dt=None, stale_days=30, cust_to_staff_map=None):
    """
    b2b_orders_cache.json の orders_map（辞書またはリスト）から
    スマレジ「在庫確保(ID=17)」フォルダの有効明細を正確に抽出する共通純粋関数。
    - 正規表現4,000文字窓スキャンを廃止し、通常JSON辞書走査で取りこぼしゼロを保証。
    - キャンセル・出荷済(commit_dateあり)・親まとめ伝票・数量<=0は除外。
    - 営業担当名（営業担当者欄・赤枠の顧客備考/ひとことメモ・弥生得意先担当補完）から1課/2課を自動振り分け。
    - style="standard": app.py / 在庫チャット / 在庫アラート / POP 用の列名
    - style="procurement": views/procurement_view.py 用の列名
    """
    if isinstance(orders_map, dict):
        order_iter = orders_map.values()
    elif isinstance(orders_map, (list, tuple)):
        order_iter = orders_map
    else:
        return []

    seen_oids = set()
    rows = []
    for od in order_iter:
        if not is_smaregi_kakuho_order(od):
            continue
        oid_key = str(od.get("serial_order_id") or od.get("ec_order_id") or "").strip()
        if oid_key:
            if oid_key in seen_oids:
                continue
            seen_oids.add(oid_key)
        ord_no = clean_code_str(oid_key)
        cust = str(od.get("order_company_name") or od.get("order_name01") or "スマレジ確保").strip()
        ord_dt = _fmt_smaregi_ymd_slash(
            od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or ""
        )
        due_dt = _fmt_smaregi_ymd_slash(
            od.get("hasso_date") or od.get("shipping_date") or od.get("deliv_date") or ""
        )
        staff = extract_sales_staff_from_b2b_order(od, cust_to_staff_map=cust_to_staff_map)
        dept = classify_kakuho_staff_dept(staff)
        wh_label = format_smaregi_kakuho_warehouse_label(dept)
        note = sanitize_kakuho_note(
            od.get("note") or od.get("order_message") or od.get("message") or od.get("shop_memo") or "",
            max_len=300,
        )
        is_stale, stale_reason = _check_kakuho_row_stale(ord_dt, due_dt, ref_dt=now_dt, stale_days=stale_days)
        note_disp = (f"⏰要確認({stale_reason}) " + note).strip() if is_stale else note

        for dt_i in (od.get("details") or []):
            if not isinstance(dt_i, dict):
                continue
            sku = clean_code_str(dt_i.get("product_code") or dt_i.get("order_product_code") or "")
            if not sku or sku in ("nan", "None"):
                continue
            qty = int(clean_num(dt_i.get("product_quantity", 0)))
            if qty <= 0:
                continue
            if style == "procurement":
                rows.append({
                    "受注番号": ord_no,
                    "得意先名": cust,
                    "商品コード": sku,
                    "数量": qty,
                    "受注日": ord_dt,
                    "納入期日": due_dt,
                    "倉庫名": wh_label,
                    "備考": note_disp,
                    "担当者名": staff,
                })
            else:
                rows.append({
                    "商品コード": sku,
                    "商品名": str(dt_i.get("product_name", "") or "").strip(),
                    "受注日": ord_dt,
                    "受注番号": ord_no,
                    "得意先名": cust,
                    "担当者": staff,
                    "倉庫": wh_label,
                    "確保残数": qty,
                    "納入期日": due_dt,
                    "備考": note_disp,
                })
    return rows


def _is_smaregi_kakuho_wh(val):
    return "スマレジ" in str(val or "")


def _detect_row_dept(wh_val, staff_val):
    """倉庫ラベル（1課確保/2課確保）または担当者名から '1課' / '2課' / '' を判定"""
    wh_s = str(wh_val or "")
    if "1課" in wh_s or "１課" in wh_s:
        return "1課"
    if "2課" in wh_s or "２課" in wh_s:
        return "2課"
    return classify_kakuho_staff_dept(staff_val)


def split_kakuho_breakdown_for_sku(yayoi_kakuho_df, target_sku, *, total_kakuho_qty=None, now_dt=None, stale_days=30):
    """
    指定SKUの確保内訳（弥生確保 vs スマレジ在庫確保フォルダ、および1課/2課別）と長期放置件数を算出する純粋関数。
    """
    sk_clean = clean_code_str(target_sku)
    yayoi_only = 0
    smaregi_qty = 0
    smaregi_d1 = 0
    smaregi_d2 = 0
    smaregi_oth = 0
    dept1_tot = 0
    dept2_tot = 0
    other_dept_tot = 0
    yayoi_rows = 0
    smaregi_rows = 0
    stale_items = []

    if sk_clean and yayoi_kakuho_df is not None and (not yayoi_kakuho_df.empty) and "商品コード" in yayoi_kakuho_df.columns:
        sub = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str) == sk_clean]
        for _, r in sub.iterrows():
            q = int(clean_num(r.get("確保残数", r.get("受注残数", r.get("数量", 0)))))
            if q <= 0:
                continue
            wh_v = r.get("倉庫", r.get("倉庫名", ""))
            stf_v = r.get("担当者", r.get("担当者名", ""))
            r_dept = _detect_row_dept(wh_v, stf_v)
            if r_dept == "1課":
                dept1_tot += q
            elif r_dept == "2課":
                dept2_tot += q
            else:
                other_dept_tot += q

            if _is_smaregi_kakuho_wh(wh_v):
                smaregi_qty += q
                smaregi_rows += 1
                if r_dept == "1課":
                    smaregi_d1 += q
                elif r_dept == "2課":
                    smaregi_d2 += q
                else:
                    smaregi_oth += q
                is_st, reason = _check_kakuho_row_stale(
                    r.get("受注日", ""), r.get("納入期日", ""), ref_dt=now_dt, stale_days=stale_days
                )
                if is_st:
                    stale_items.append({
                        "受注番号": str(r.get("受注番号", "") or ""),
                        "得意先名": str(r.get("得意先名", "") or ""),
                        "数量": q,
                        "受注日": str(r.get("受注日", "") or ""),
                        "納入期日": str(r.get("納入期日", "") or ""),
                        "理由": reason,
                    })
            else:
                yayoi_only += q
                yayoi_rows += 1

    # 弥生詳細DFが空でも合算マップ値がある場合は安全に弥生側へ寄せる
    if total_kakuho_qty is not None:
        tot_i = max(0, int(clean_num(total_kakuho_qty)))
        if (yayoi_only + smaregi_qty) == 0 and tot_i > 0:
            yayoi_only = tot_i
            other_dept_tot += tot_i
        elif tot_i > (yayoi_only + smaregi_qty):
            diff_y = tot_i - (yayoi_only + smaregi_qty)
            yayoi_only += diff_y
            other_dept_tot += diff_y

    return {
        "yayoi_only_qty": yayoi_only,
        "smaregi_qty": smaregi_qty,
        "smaregi_dept1_qty": smaregi_d1,
        "smaregi_dept2_qty": smaregi_d2,
        "smaregi_other_qty": smaregi_oth,
        "dept1_qty": dept1_tot,
        "dept2_qty": dept2_tot,
        "other_dept_qty": other_dept_tot,
        "total_qty": yayoi_only + smaregi_qty,
        "yayoi_rows": yayoi_rows,
        "smaregi_rows": smaregi_rows,
        "stale_count": len(stale_items),
        "stale_items": stale_items,
    }


def parse_logizard_dataframe_into_map(ldf, logi_map):
    """
    ロジザード在庫CSVの1ファイル分DataFrameを logi_map へ安全統合する純粋関数。
    重要バグ修正：
      - 同一(SKU, 倉庫)の複数品質行(良品/未検品/確保/不良)に同じ入荷予定数が繰り返し記載されるため、
        単純加算(+=)ではなく倉庫ごとに max() を取り、最後に青山+名古屋を合算する。
      - avail_qty（出荷可能数）を青山・名古屋別に厳密保持する。
      - SKUは clean_code_str() で統一正規化する。
    """
    if ldf is None or ldf.empty:
        return logi_map
    has_avail_col = "出荷可能数" in ldf.columns
    for _, r in ldf.iterrows():
        sku = clean_code_str(r.get("商品ID", ""))
        if not sku or sku in ("nan", "None"):
            continue
        wh = str(r.get("倉庫名", "")).strip()
        wh_short = "青山" if ("三重" in wh or "青山" in wh) else ("名古屋" if "名古屋" in wh else (wh or "その他"))
        q_id = int(clean_num(r.get("品質区分ID", 0)))
        qty = int(clean_num(r.get("在庫数(引当数を含む)", 0)))
        avail = int(clean_num(r.get("出荷可能数", 0))) if has_avail_col else qty
        inc = int(clean_num(r.get("入荷予定数", 0)))

        raw_nm = r.get("商品名", "")
        clean_nm = "" if (raw_nm is None or (isinstance(raw_nm, float) and pd.isna(raw_nm))) else str(raw_nm).strip()
        if clean_nm.lower() in ("nan", "none"):
            clean_nm = ""
        if sku not in logi_map:
            logi_map[sku] = {
                "name": clean_nm,
                "wh_set": set(),
                "has_avail_col": has_avail_col,
                "good_qty": 0,
                "avail_qty": 0,
                "uninspected_qty": 0,
                "reserved_logi": 0,
                "defective_qty": 0,
                "incoming_qty": 0,
                "incoming_by_wh": {},
                "aoyama_good": 0,
                "nagoya_good": 0,
                "aoyama_avail": 0,
                "nagoya_avail": 0,
                "aoyama_uninsp": 0,
                "nagoya_uninsp": 0,
            }
        rec = logi_map[sku]
        if (not rec.get("name")) and clean_nm:
            rec["name"] = clean_nm
        if has_avail_col:
            rec["has_avail_col"] = True
        if wh_short and wh_short != "その他":
            rec["wh_set"].add(wh_short)

        # ★ バグ修正①：同一倉庫の複数品質行での incoming_qty 重複加算を防止
        inc_map = rec.setdefault("incoming_by_wh", {})
        if inc > inc_map.get(wh_short, 0):
            inc_map[wh_short] = inc
        rec["incoming_qty"] = sum(inc_map.values())

        if q_id == 1:
            rec["good_qty"] += qty
            rec["avail_qty"] += avail
            if wh_short == "青山":
                rec["aoyama_good"] += qty
                rec["aoyama_avail"] += avail
            elif wh_short == "名古屋":
                rec["nagoya_good"] += qty
                rec["nagoya_avail"] += avail
        elif q_id == 2:
            rec["uninspected_qty"] += qty
            if wh_short == "青山":
                rec["aoyama_uninsp"] += qty
            elif wh_short == "名古屋":
                rec["nagoya_uninsp"] += qty
        elif q_id == 13:
            rec["reserved_logi"] += qty
        elif q_id in (3, 4, 7):
            rec["defective_qty"] += qty
    return logi_map


def _parse_any_dt(val, ref_year=None):
    """ISO文字列・YYYY/MM/DD HH:MM:SS・YYYY/MM/DD・MM/DD・Unix timestamp 等を datetime(naive JST) へ安全変換"""
    if val is None or val == "" or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        if val <= 0:
            return None
        try:
            # Streamlit Cloud(UTC)でもローカル(JST)でも常にJSTに揃える
            return datetime.utcfromtimestamp(float(val)) + timedelta(hours=9)
        except Exception:
            return None
    if isinstance(val, datetime):
        if val.tzinfo is not None:
            from datetime import timezone
            jst = timezone(timedelta(hours=9))
            return val.astimezone(jst).replace(tzinfo=None)
        return val.replace(tzinfo=None)
    s = unicodedata.normalize("NFKC", str(val)).strip()
    if not s or s in ("-", "nan", "None") or s.startswith("0000"):
        return None
    # ISO 8601 TZ付き ("...Z" / "+00:00" / "+09:00" / 小数秒あり) はすべて正確に JST へ変換
    if "T" in s and (s.endswith("Z") or re.search(r'[+-]\d{2}:?\d{2}$', s)):
        try:
            from datetime import timezone
            s_iso = s[:-1] + "+00:00" if s.endswith("Z") else s
            # Python 3.10 互換：小数秒が1〜6桁以外のとき6桁へ丸め
            s_iso = re.sub(r'\.(\d{1,9})([+-])', lambda m: "." + (m.group(1) + "000000")[:6] + m.group(2), s_iso)
            dt_u = datetime.fromisoformat(s_iso)
            jst = timezone(timedelta(hours=9))
            return dt_u.astimezone(jst).replace(tzinfo=None)
        except Exception:
            pass
    # YYYY/MM/DD HH:MM(:SS) または YYYY-MM-DD HH:MM(:SS)（時刻を絶対に切り捨てない！）
    m_ymdhms = re.search(
        r'(20\d{2})\s*[/\-年]\s*(1[0-2]|0?[1-9])\s*[/\-月]\s*(3[01]|[12]\d|0?[1-9])日?'
        r'(?:[\sT]+([01]?\d|2[0-3]):([0-5]\d)(?::([0-5]\d))?)?',
        s,
    )
    if m_ymdhms:
        try:
            hh = int(m_ymdhms.group(4)) if m_ymdhms.group(4) is not None else 0
            mi = int(m_ymdhms.group(5)) if m_ymdhms.group(5) is not None else 0
            ss = int(m_ymdhms.group(6)) if m_ymdhms.group(6) is not None else 0
            return datetime(int(m_ymdhms.group(1)), int(m_ymdhms.group(2)), int(m_ymdhms.group(3)), hh, mi, ss)
        except Exception:
            pass
    # MM/DD や M月D日 形式（発注検討表の入荷予定日）
    m_md = re.search(r'(?<!\d)(1[0-2]|0?[1-9])\s*[/月\-]\s*(3[01]|[12]\d|0?[1-9])日?', s)
    if m_md:
        yy = int(ref_year or _now_jst_safe().year)
        try:
            return datetime(yy, int(m_md.group(1)), int(m_md.group(2)))
        except Exception:
            pass
    try:
        ts = pd.to_datetime(s, errors="coerce")
        if pd.notna(ts):
            if getattr(ts, "tzinfo", None) is not None:
                from datetime import timezone
                return ts.to_pydatetime().astimezone(timezone(timedelta(hours=9))).replace(tzinfo=None)
            return ts.to_pydatetime().replace(tzinfo=None)
    except Exception:
        pass
    return None


def resolve_valid_incoming_qty(logi_inc, sheet_inc, inc_date_str, ref_dt=None):
    """
    ★ バグ修正①b：発注検討表の入荷予定数がすでに入庫完了して過去日になっている場合の二重計上防止。
    入荷予定日が基準日より2日以上過去なら、発注表の古い入荷予定数は加算せずロジザード側を正とする。
    """
    l_q = max(0, int(clean_num(logi_inc)))
    s_q = max(0, int(clean_num(sheet_inc)))
    if s_q <= 0:
        return l_q
    ref = ref_dt or _now_jst_safe()
    raw_s = unicodedata.normalize("NFKC", str(inc_date_str or "")).strip()
    has_explicit_year = bool(re.search(r'20\d{2}', raw_s))
    inc_dt = _parse_any_dt(raw_s, ref_year=ref.year)
    if inc_dt is not None:
        # 年またぎ補正は年省略（MM/DD）のときのみ適用（明示年ありの過去日を翌年へ書き換えない！）
        if not has_explicit_year:
            if (ref.month >= 11 and inc_dt.month <= 2) and inc_dt < ref - timedelta(days=180):
                inc_dt = inc_dt.replace(year=ref.year + 1)
            elif (ref.month <= 2 and inc_dt.month >= 11) and inc_dt > ref + timedelta(days=180):
                inc_dt = inc_dt.replace(year=ref.year - 1)
        if inc_dt.date() < (ref.date() - timedelta(days=2)):
            return l_q
    return max(l_q, s_q)


def sanitize_b2b_orders_for_rt_stock(
    b2b_orders_map,
    anchor_dt=None,
    now_dt=None,
    *,
    max_zombie_days=76,
    linked_ec_order_ids=None,
):
    """
    楽楽B2B注文キャッシュを疑似リアルタイム在庫差引用に集計する純粋関数。
    - キャンセル除外
    - group_order_type == "1"（親まとめ伝票）重複ガード
    - max_zombie_days（76日）超のゾンビ未出荷注文を自動隔離
    - anchor_dt（朝8:30ロジザード基準日 D）以降の当日出荷済B2B ＋ 有効未出荷B2B を SKU別に集計
      ※14:00出荷完了〜翌朝8:30の間で在庫が戻って見える構造ズレをゼロにする！
    """
    now = now_dt or _now_jst_safe()
    anc = anchor_dt or now.replace(hour=8, minute=30, second=0, microsecond=0)
    anc_date = anc.date()
    zombie_cutoff = (now - timedelta(days=int(max_zombie_days))).date()
    linked_set = {str(x).strip() for x in (linked_ec_order_ids or []) if str(x).strip()}

    today_shipped_map = {}
    unshipped_map = {}
    today_ordered_map = {}
    past_unshipped_map = {}
    unshipped_by_sku_comp_raw = {}
    matched_linked_ids = set()
    shipped_linked_ids = set()
    zombie_order_count = 0
    active_order_count = 0

    for _, od in (b2b_orders_map or {}).items():
        if not isinstance(od, dict):
            continue
        st_cd = str(od.get("order_status", "") or "").strip().lower()
        st_nm = str(od.get("order_status_name", "") or "").strip()
        # ★ 重要：番号 "3" のハードコード除外は廃止（店舗独自ステータス誤除外防止）。名称判定で厳密除外！
        if st_cd in ("cancel", "cancelled", "17") or "キャンセル" in st_nm or "取消" in st_nm or "在庫確保" in st_nm:
            continue
        # 親まとめ注文の二重計上ガード
        if str(od.get("group_order_type", "0") or "0").strip() == "1":
            continue

        ec_id = str(od.get("ec_order_id", "") or "").strip()
        commit_s = str(od.get("commit_date", "") or "").strip()
        order_s = str(
            od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or ""
        ).strip()
        commit_dt = _parse_any_dt(commit_s, ref_year=now.year)
        order_dt = _parse_any_dt(order_s, ref_year=now.year)

        if ec_id and ec_id in linked_set:
            matched_linked_ids.add(ec_id)
            if commit_dt is not None:
                shipped_linked_ids.add(ec_id)

        bucket = None
        if commit_dt is not None:
            # 基準日 D 以降に出荷完了した分（時刻付きなら日時比較、日付のみ／00:00:00 ゼロ埋めなら日付比較）
            has_nonzero_time = (":" in commit_s) and not (commit_dt.hour == 0 and commit_dt.minute == 0 and commit_dt.second == 0)
            if (has_nonzero_time and commit_dt >= anc) or ((not has_nonzero_time) and commit_dt.date() >= anc_date):
                bucket = today_shipped_map
        else:
            # 未出荷分：76日超ゾンビ注文は隔離
            if order_dt is not None and order_dt.date() < zombie_cutoff:
                zombie_order_count += 1
                continue
            bucket = unshipped_map

        if bucket is None:
            continue
        active_order_count += 1
        raw_comp_nm = str(od.get("order_company_name") or od.get("order_name01") or "").strip()
        is_unshipped_bucket = (bucket is unshipped_map)
        is_ordered_today = (order_dt is not None and order_dt.date() == now.date())
        display_bucket = today_ordered_map if is_ordered_today else past_unshipped_map
        for dt_row in (od.get("details") or []):
            sk = clean_code_str(dt_row.get("product_code") or dt_row.get("order_product_code") or "")
            if not sk or sk in ("nan", "None"):
                continue
            q = int(clean_num(dt_row.get("product_quantity", 0)))
            if q > 0:
                bucket[sk] = bucket.get(sk, 0) + q
                display_bucket[sk] = display_bucket.get(sk, 0) + q
                if is_unshipped_bucket and raw_comp_nm:
                    comp_d = unshipped_by_sku_comp_raw.setdefault(sk, {})
                    comp_d[raw_comp_nm] = comp_d.get(raw_comp_nm, 0) + q

    is_same_day_anchor = (anc_date == now.date())
    return {
        "today_shipped_map": today_shipped_map,
        "unshipped_map": unshipped_map,
        "today_ordered_map": today_ordered_map,
        "past_unshipped_map": past_unshipped_map,
        "unshipped_by_sku_comp_raw": unshipped_by_sku_comp_raw,
        "zombie_order_count": zombie_order_count,
        "active_order_count": active_order_count,
        "matched_linked_ids": matched_linked_ids,
        "shipped_linked_ids": shipped_linked_ids,
        "anchor_date_str": anc_date.strftime("%Y/%m/%d"),
        "b2b_shipped_label": "B2B当日済" if is_same_day_anchor else f"B2B({anc_date.strftime('%m/%d')}以降済)",
    }


def _default_norm_comp_for_overlap(name):
    """かぶり検知用の会社名正規化（法人格・空白・記号を除去）"""
    s = unicodedata.normalize("NFKC", str(name or "")).strip()
    if not s or s.lower() in ("nan", "none"):
        return ""
    s = re.sub(r"(株式会社|有限会社|合同会社|合資会社|合名会社|\(株\)|（株）|\(有\)|（有）|㈱|㈲)", "", s)
    s = re.sub(r"[\s\u3000\(\)（）・･\-－ー]+", "", s)
    return s.lower()


def detect_yayoi_b2b_overlaps(
    yayoi_kakuho_df,
    target_sku,
    *,
    b2b_rt_summary=None,
    b2b_orders_map=None,
    norm_comp_fn=None,
    max_zombie_days=76,
    now_dt=None,
):
    """
    対策①：(正規化得意先名 × 商品コード) で「弥生確保」と「スマレジ未出荷（発送待ち）」のかぶりを検知する純粋関数。
    - b2b_rt_summary["unshipped_by_sku_comp_raw"] があればそのまま高速参照（ゾンビ隔離・親伝票除外済み）。
    - b2b_orders_map が直接渡された場合は sanitize_b2b_orders_for_rt_stock と同一ルールで未出荷分を抽出。
    返り値: (overlap_total_qty, overlap_details_list)
    """
    sk_clean = clean_code_str(target_sku)
    if not sk_clean or yayoi_kakuho_df is None or yayoi_kakuho_df.empty or "商品コード" not in yayoi_kakuho_df.columns:
        return 0, []

    sub_y = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str) == sk_clean]
    if sub_y.empty:
        return 0, []

    def _norm(val):
        if norm_comp_fn:
            try:
                nv = str(norm_comp_fn(val) or "").strip()
                if nv:
                    return nv
            except Exception:
                pass
        return _default_norm_comp_for_overlap(val)

    yayoi_by_comp = {}
    yayoi_disp_name = {}
    for _, r in sub_y.iterrows():
        # スマレジ在庫確保フォルダ由来行は「弥生確保」から除外（誤カウント防止）
        if _is_smaregi_kakuho_wh(r.get("倉庫", r.get("倉庫名", ""))):
            continue
        raw_c = str(r.get("得意先名", "") or "").strip()
        nc = _norm(raw_c)
        q = int(clean_num(r.get("確保残数", r.get("受注残数", r.get("数量", 0)))))
        if nc and q > 0:
            yayoi_by_comp[nc] = yayoi_by_comp.get(nc, 0) + q
            yayoi_disp_name.setdefault(nc, raw_c)
    if not yayoi_by_comp:
        return 0, []

    b2b_unship_by_comp = {}
    raw_by_sku = (b2b_rt_summary or {}).get("unshipped_by_sku_comp_raw")
    if isinstance(raw_by_sku, dict):
        for raw_c, q in (raw_by_sku.get(sk_clean) or {}).items():
            nc = _norm(raw_c)
            qi = int(clean_num(q))
            if nc and qi > 0:
                b2b_unship_by_comp[nc] = b2b_unship_by_comp.get(nc, 0) + qi
    elif b2b_orders_map:
        san = sanitize_b2b_orders_for_rt_stock(
            b2b_orders_map,
            now_dt=now_dt,
            max_zombie_days=max_zombie_days,
        )
        for raw_c, q in ((san.get("unshipped_by_sku_comp_raw") or {}).get(sk_clean) or {}).items():
            nc = _norm(raw_c)
            qi = int(clean_num(q))
            if nc and qi > 0:
                b2b_unship_by_comp[nc] = b2b_unship_by_comp.get(nc, 0) + qi

    if not b2b_unship_by_comp:
        return 0, []

    overlaps = []
    tot_ov = 0
    for nc, yq in yayoi_by_comp.items():
        bq = b2b_unship_by_comp.get(nc, 0)
        if bq > 0:
            ov = min(yq, bq)
            tot_ov += ov
            overlaps.append({
                "得意先名": yayoi_disp_name.get(nc, nc),
                "弥生確保": yq,
                "スマレジ発送待ち": bq,
                "かぶり疑い": ov,
            })
    return tot_ov, overlaps


def detect_yayoi_smaregi_kakuho_overlaps(yayoi_kakuho_df, target_sku, *, norm_comp_fn=None):
    """
    移行期ガード：(正規化得意先名 × 商品コード) で「弥生確保」と「スマレジ在庫確保フォルダ」の
    二重登録（両方に確保が入っている状態）を検知する純粋関数。
    返り値: (overlap_total_qty, overlap_details_list)
    """
    sk_clean = clean_code_str(target_sku)
    if not sk_clean or yayoi_kakuho_df is None or yayoi_kakuho_df.empty or "商品コード" not in yayoi_kakuho_df.columns:
        return 0, []

    sub = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str) == sk_clean]
    if sub.empty:
        return 0, []

    def _norm(val):
        if norm_comp_fn:
            try:
                nv = str(norm_comp_fn(val) or "").strip()
                if nv:
                    return nv
            except Exception:
                pass
        return _default_norm_comp_for_overlap(val)

    yayoi_by_comp = {}
    smaregi_by_comp = {}
    disp_name = {}
    for _, r in sub.iterrows():
        raw_c = str(r.get("得意先名", "") or "").strip()
        nc = _norm(raw_c)
        q = int(clean_num(r.get("確保残数", r.get("受注残数", r.get("数量", 0)))))
        if not nc or q <= 0:
            continue
        disp_name.setdefault(nc, raw_c)
        if _is_smaregi_kakuho_wh(r.get("倉庫", r.get("倉庫名", ""))):
            smaregi_by_comp[nc] = smaregi_by_comp.get(nc, 0) + q
        else:
            yayoi_by_comp[nc] = yayoi_by_comp.get(nc, 0) + q

    if not yayoi_by_comp or not smaregi_by_comp:
        return 0, []

    overlaps = []
    tot_ov = 0
    for nc, yq in yayoi_by_comp.items():
        sq = smaregi_by_comp.get(nc, 0)
        if sq > 0:
            ov = min(yq, sq)
            tot_ov += ov
            overlaps.append({
                "得意先名": disp_name.get(nc, nc),
                "弥生確保": yq,
                "スマレジ在庫確保": sq,
                "かぶり疑い": ov,
            })
    return tot_ov, overlaps


def evaluate_four_source_freshness(
    *,
    aoyama_ts=None,
    nagoya_ts=None,
    b2b_updated_at=None,
    kakuho_ts=None,
    hacchu_ts=None,
    now_dt=None,
):
    """
    4ソース鮮度ガード（確信度 A / B / C）。
    - 青山・名古屋の古い方（min）をロジザード基準アンカーとし、片倉庫遅れも検知する。
    - 確信度 C のときは「🟢 即納OK」を強制ロックし、古い在庫による誤回答をゼロにする。
    """
    now = now_dt or _now_jst_safe()
    dt_ao = _parse_any_dt(aoyama_ts, ref_year=now.year)
    dt_ng = _parse_any_dt(nagoya_ts, ref_year=now.year)
    dt_b2b = _parse_any_dt(b2b_updated_at, ref_year=now.year)
    dt_kk = _parse_any_dt(kakuho_ts, ref_year=now.year)
    dt_hc = _parse_any_dt(hacchu_ts, ref_year=now.year)

    logi_dts = [d for d in (dt_ao, dt_ng) if d is not None]
    anchor_dt = min(logi_dts) if logi_dts else None

    def _age_hours(dt_v):
        if dt_v is None:
            return None
        return max(0.0, (now - dt_v).total_seconds() / 3600.0)

    def _fmt_dt(dt_v):
        return dt_v.strftime("%m/%d %H:%M") if dt_v is not None else "未取得"

    ao_h = _age_hours(dt_ao)
    ng_h = _age_hours(dt_ng)
    logi_h = _age_hours(anchor_dt)
    b2b_h = _age_hours(dt_b2b)
    kk_h = _age_hours(dt_kk)

    reasons = []
    if not logi_dts:
        grade = "C"
        reasons.append("ロジザード在庫CSVが未取得です")
    else:
        if dt_ao is None:
            reasons.append("青山倉庫CSVが未取得")
        if dt_ng is None:
            reasons.append("名古屋倉庫CSVが未取得")
        wh_gap_over_24h = (dt_ao is not None and dt_ng is not None and abs((dt_ao - dt_ng).total_seconds()) > 24 * 3600)
        if wh_gap_over_24h:
            reasons.append("青山と名古屋で更新日時に24時間以上のズレあり")
        if logi_h is not None and logi_h > 48:
            reasons.append(f"ロジザード在庫が {int(logi_h)}時間前のデータです")
        if b2b_h is None:
            reasons.append("B2Bリアルタイム受注キャッシュ未取得（当日注文の差引なし）")
        elif b2b_h > 24:
            reasons.append(f"B2B受注キャッシュが {int(b2b_h)}時間前です")
        if kk_h is not None and kk_h > 48:
            reasons.append(f"弥生在庫確保ファイルが {int(kk_h)}時間前です")

        if (dt_ao is None or dt_ng is None) or (logi_h is not None and logi_h > 48) or (b2b_h is not None and b2b_h > 36):
            grade = "C"
        elif (not wh_gap_over_24h) and (logi_h is not None and logi_h <= 26) and (b2b_h is not None and b2b_h <= 6):
            grade = "A"
        else:
            grade = "B"

    grade_labels = {
        "A": "🟢 確信度A（最新・高精度）",
        "B": "🟡 確信度B（通常・参考可）",
        "C": "🔴 確信度C（更新遅れ：即納OKロック中）",
    }
    return {
        "grade": grade,
        "grade_label": grade_labels[grade],
        "lock_immediate_ok": (grade == "C"),
        "anchor_dt": anchor_dt,
        "reasons": reasons,
        "sources": {
            "青山ロジザード": _fmt_dt(dt_ao),
            "名古屋ロジザード": _fmt_dt(dt_ng),
            "B2B受注キャッシュ": _fmt_dt(dt_b2b),
            "弥生在庫確保": _fmt_dt(dt_kk),
            "発注検討表": _fmt_dt(dt_hc),
        },
        "summary_line": (
            f"{grade_labels[grade]} ｜ 青山:{_fmt_dt(dt_ao)} / 名古屋:{_fmt_dt(dt_ng)} / "
            f"B2B:{_fmt_dt(dt_b2b)} / 確保:{_fmt_dt(dt_kk)}"
        ),
    }


def compute_pseudo_rt_sku_stock(
    sku,
    *,
    req_qty=1,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    jan_title_dict=None,
    b2b_rt_summary=None,
    dashboard_res_map=None,
    freshness_info=None,
    logi_loaded=None,
    now_dt=None,
):
    """
    1品番の疑似リアルタイム在庫・大口4段階判定・1行計算根拠を算出する純粋関数。
    """
    sk = clean_code_str(sku)
    req_q = max(1, int(clean_num(req_qty)))
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hacchu = hacchu_master_map or {}
    titles = jan_title_dict or {}
    b2b = b2b_rt_summary or {}
    dash_res = dashboard_res_map or {}
    fresh = freshness_info or {"grade": "B", "lock_immediate_ok": False, "summary_line": ""}
    is_logi_loaded = bool(logi) if logi_loaded is None else bool(logi_loaded)

    l_inf = logi.get(sk, {})
    h_inf = hacchu.get(sk, {})
    y_res = int(clean_num(yayoi.get(sk, h_inf.get("sheet_yayoi_res", 0))))
    d_res = int(clean_num(dash_res.get(sk, 0)))

    # ★ バグ修正④：ロジザードCSV読込成功時は未掲載SKUを古い発注表へフォールバックせず 0 扱い
    # ★ バグ修正②：avail_qty == 0（全数引当済）を絶対に good_qty へ誤フォールバックしない！
    if sk in logi:
        good_q = int(clean_num(l_inf.get("good_qty", 0)))
        if l_inf.get("has_avail_col") or ("avail_qty" in l_inf and l_inf.get("avail_qty") is not None):
            avail_q = int(clean_num(l_inf.get("avail_qty", 0)))
        else:
            avail_q = good_q
        ao_good = int(clean_num(l_inf.get("aoyama_good", 0)))
        ng_good = int(clean_num(l_inf.get("nagoya_good", 0)))
        ao_avail = int(clean_num(l_inf.get("aoyama_avail", ao_good)))
        ng_avail = int(clean_num(l_inf.get("nagoya_avail", ng_good)))
        uninsp_q = int(clean_num(l_inf.get("uninspected_qty", 0)))
        logi_res_q = int(clean_num(l_inf.get("reserved_logi", 0)))
        logi_inc = int(clean_num(l_inf.get("incoming_qty", 0)))
        wh_str = "/".join(sorted(list(l_inf.get("wh_set", set())))) or h_inf.get("center", "-")
    elif is_logi_loaded:
        good_q = avail_q = ao_good = ng_good = ao_avail = ng_avail = uninsp_q = logi_res_q = logi_inc = 0
        wh_str = h_inf.get("center", "-") or "-"
    else:
        good_q = avail_q = int(clean_num(h_inf.get("sheet_logi_stock", 0)))
        ao_good = ng_good = ao_avail = ng_avail = uninsp_q = logi_inc = 0
        logi_res_q = int(clean_num(h_inf.get("sheet_logi_res", 0)))
        wh_str = h_inf.get("center", "-") or "-"

    inc_date = str(h_inf.get("incoming_date", "") or "").strip()
    valid_inc = resolve_valid_incoming_qty(logi_inc, h_inf.get("sheet_incoming", 0), inc_date, ref_dt=now_dt)

    # 疑似RTのスマレジ注文差引：ロジザード既引当との相殺は行わず、アクティブ注文合計をそのまま差し引く（安全側・表示と式を完全一致）
    # 内訳：注文日が今日の日付＝「当日」、それ以外の残分＝「未出荷」（当日 + 未出荷 = 合計）
    b2b_shipped_today = int(clean_num((b2b.get("today_shipped_map") or {}).get(sk, 0)))
    b2b_unshipped = int(clean_num((b2b.get("unshipped_map") or {}).get(sk, 0)))
    b2b_order_total = b2b_shipped_today + b2b_unshipped
    if ("today_ordered_map" in b2b) or ("past_unshipped_map" in b2b):
        b2b_today_ordered = int(clean_num((b2b.get("today_ordered_map") or {}).get(sk, 0)))
        b2b_past_unshipped = int(clean_num((b2b.get("past_unshipped_map") or {}).get(sk, 0)))
    else:
        b2b_today_ordered = b2b_shipped_today
        b2b_past_unshipped = b2b_unshipped
    b2b_net_deduct = b2b_order_total

    tot_kakuho = y_res + d_res
    rt_imm_free = avail_q - b2b_net_deduct - tot_kakuho
    after_uninsp = rt_imm_free + uninsp_q
    after_inc = after_uninsp + valid_inc
    is_disc = (str(h_inf.get("discontinued", "") or "").strip() == "処分品")
    pname = str(titles.get(sk) or clean_product_name(l_inf.get("name", sk)) or sk)

    # 大口4段階判定（確信度C時は🟢即納OKを強制ロック！）
    locked_by_freshness = False
    if rt_imm_free >= req_q:
        if fresh.get("lock_immediate_ok"):
            status_code = "WARN_STALE"
            status_label = "🟡 要確認（データ鮮度Cのため即納ロック）"
            status_color = "#d97706"
            locked_by_freshness = True
        else:
            status_code = "OK"
            status_label = "🟢 即納OK"
            status_color = "#16a34a"
    elif after_uninsp >= req_q:
        status_code = "UNINSPECTED"
        status_label = "🟡 要検品・確認"
        status_color = "#d97706"
    elif after_inc >= req_q:
        status_code = "INCOMING"
        status_label = "🟠 次回入荷待ち・分納OK"
        status_color = "#ea580c"
    else:
        status_code = "SHORT"
        status_label = "🔴 在庫不足"
        status_color = "#dc2626"

    formula_parts = [f"朝出荷可能 {avail_q:,}"]
    if tot_kakuho > 0:
        formula_parts.append(f"弥生確保 {tot_kakuho:,}")
    if b2b_net_deduct > 0:
        formula_parts.append(f"B2B差引 {b2b_net_deduct:,}")
    formula_line = " − ".join(formula_parts) + f" ＝ 疑似RT即納可能 {rt_imm_free:,}個"
    if logi_res_q > 0:
        formula_line += f"（参考：ロジ区分13確保 {logi_res_q:,}個）"

    split_plan = ""
    if status_code in ("INCOMING", "SHORT") and (rt_imm_free > 0 or valid_inc > 0):
        now_send = max(0, min(req_q, rt_imm_free))
        rem_q = max(0, req_q - now_send)
        eta_txt = f"（{inc_date}予定 / 入荷{valid_inc:,}個）" if inc_date else f"（入荷予定 {valid_inc:,}個）"
        if now_send > 0 and valid_inc > 0:
            split_plan = f"分納案：今すぐ **{now_send:,}個** 出荷 → 残り **{rem_q:,}個** は次回入荷後{eta_txt}"
        elif valid_inc > 0:
            split_plan = f"入荷案内：全数 **{req_q:,}個** は次回入荷後{eta_txt}"
        elif now_send > 0:
            split_plan = f"一部即納：最大 **{now_send:,}個** まで即納可能（不足 {rem_q:,}個・次回入荷未定）"

    return {
        "sku": sk,
        "name": pname,
        "req_qty": req_q,
        "status_code": status_code,
        "status_label": status_label,
        "status_color": status_color,
        "locked_by_freshness": locked_by_freshness,
        "good_qty": good_q,
        "avail_qty": avail_q,
        "aoyama_avail": ao_avail,
        "nagoya_avail": ng_avail,
        "aoyama_good": ao_good,
        "nagoya_good": ng_good,
        "uninspected_qty": uninsp_q,
        "yayoi_res": y_res,
        "dashboard_res": d_res,
        "b2b_shipped_today": b2b_shipped_today,
        "b2b_unshipped": b2b_unshipped,
        "b2b_today_ordered": b2b_today_ordered,
        "b2b_past_unshipped": b2b_past_unshipped,
        "b2b_order_total": b2b_order_total,
        "b2b_net_deduct": b2b_net_deduct,
        "b2b_shipped_label": b2b.get("b2b_shipped_label", "B2B当日済"),
        "reserved_logi": logi_res_q,
        "order_point": int(round(clean_num(h_inf.get("order_point", 0)))),
        "safety_stock": int(clean_num(h_inf.get("safety_stock", 0))),
        "incoming_qty": valid_inc,
        "incoming_date": inc_date,
        "rt_imm_free": rt_imm_free,
        "after_uninsp": after_uninsp,
        "after_inc": after_inc,
        "is_discontinued": is_disc,
        "wh_str": wh_str,
        "decision_memo": str(h_inf.get("decision") or h_inf.get("prev_note") or "").strip(),
        "formula_line": formula_line,
        "split_plan": split_plan,
        "freshness": fresh,
    }


def find_same_series_skus(sku, all_skus, max_items=6):
    """
    色違い・同シリーズ品番を厳密境界で抽出（例：ABO-08PK → ABO-08BL、ADS-001BK → ADS-001WH）
    ※ADS-0010 のように数字桁が続く別品番は絶対に混ぜない！
    """
    sk = clean_code_str(sku)
    if not sk or not all_skus:
        return []
    m = re.match(r'^([A-Z]{2,5}[-_]?\d{2,5})', sk.upper())
    if not m:
        return []
    base = m.group(1)
    b_len = len(base)
    siblings = []
    for s in all_skus:
        ss = str(s).strip()
        su = ss.upper()
        if not ss or ss == sk or not su.startswith(base):
            continue
        # 数字終わりの直後に数字が続く別品番（例：ADS-001 → ADS-0010）を厳密除外
        if len(su) > b_len and su[b_len].isdigit():
            continue
        siblings.append(ss)
    return sorted(set(siblings))[:max_items]


def find_instock_alternative_skus(
    sku,
    *,
    all_skus,
    jan_title_dict=None,
    logi_inv_map=None,
    yayoi_kakuho_map=None,
    hacchu_master_map=None,
    b2b_rt_summary=None,
    freshness_info=None,
    min_free=1,
    max_items=5,
):
    """
    不足・処分品時のみ、同シリーズまたは商品名キーワード一致で即納可能な代替品を提案する純粋関数。
    即答カードと完全同一の compute_pseudo_rt_sku_stock で即納数を算出する。
    """
    sk = clean_code_str(sku)
    titles = jan_title_dict or {}
    logi = logi_inv_map or {}
    yayoi = yayoi_kakuho_map or {}
    hacchu = hacchu_master_map or {}

    cands = []
    # 1) 同シリーズ優先
    for sib in find_same_series_skus(sk, all_skus, max_items=12):
        cands.append((2, sib))
    # 2) 同じカテゴリ・品番プレフィックス（例：ABO-28...）または商品名コア語一致
    my_name = str(titles.get(sk, "") or "")
    core_words = [w for w in ("トイレ", "ライト", "チェッカー", "ブザー", "カバー", "電池", "ランタン", "バッグ", "ハンガー", "ストッカー", "レバー") if w in my_name]
    pref3 = sk.split("-")[0] if "-" in sk else sk[:3]
    for other in (all_skus or []):
        o = str(other).strip()
        if not o or o == sk or any(x[1] == o for x in cands):
            continue
        o_nm = str(titles.get(o, "") or "")
        if core_words and any(w in o_nm for w in core_words):
            cands.append((1, o))
        elif pref3 and len(pref3) >= 3 and o.startswith(pref3 + "-") and not core_words:
            cands.append((0, o))

    results = []
    for prio, o_sk in cands:
        if (hacchu.get(o_sk) or {}).get("discontinued") == "処分品":
            continue
        inf_o = compute_pseudo_rt_sku_stock(
            o_sk,
            req_qty=1,
            logi_inv_map=logi,
            yayoi_kakuho_map=yayoi,
            hacchu_master_map=hacchu,
            jan_title_dict=titles,
            b2b_rt_summary=b2b_rt_summary,
            freshness_info=freshness_info,
        )
        free_q = int(inf_o["rt_imm_free"])
        if free_q >= max(1, int(min_free)):
            results.append((prio, free_q, o_sk, inf_o["name"]))
    results.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return [{"sku": r[2], "name": r[3], "free_qty": r[1]} for r in results[:max_items]]


def build_stock_quick_reply_and_internal_memo(stock_info, *, customer_name="", unit_price=None, staff_name=""):
    """
    外出先スマホ用：
      ① 社外秘マスク済み お客様返信文
      ② 社内確保依頼メモ（担当者・倉庫・数量入り）
    を1発生成する純粋関数。
    """
    sk = stock_info["sku"]
    nm = stock_info["name"]
    rq = int(stock_info["req_qty"])
    imm = max(0, int(stock_info["rt_imm_free"]))
    inc_q = int(stock_info["incoming_qty"])
    inc_d = stock_info.get("incoming_date") or ""
    st_cd = stock_info["status_code"]
    cust_hd = f"{customer_name} ご担当者様\n\n" if customer_name else ""
    price_line = f"・ご提供単価：¥{int(unit_price):,}（税抜）\n" if (unit_price and int(unit_price) > 0 and int(unit_price) != 99999) else ""

    if st_cd == "OK":
        body = f"お問い合わせいただきました下記商品、ご希望数量（{rq:,}個）にて即納可能です。\n"
    elif st_cd in ("UNINSPECTED", "WARN_STALE"):
        body = f"お問い合わせいただきました下記商品（ご希望 {rq:,}個）ですが、在庫確認・検品手配のうえ回答いたします（現在即納目安：{imm:,}個）。\n"
    elif st_cd == "INCOMING":
        eta_s = f"（次回入荷予定：{inc_d}）" if inc_d else "（次回入荷予定あり）"
        body = f"お問い合わせいただきました下記商品（ご希望 {rq:,}個）ですが、現在即納可能分は {imm:,}個 となり、残数は次回入荷後のお届けとなります{eta_s}。\n"
    else:
        eta_s = f"（次回入荷予定：{inc_d} / {inc_q:,}個）" if inc_d else ""
        body = f"お問い合わせいただきました下記商品（ご希望 {rq:,}個）ですが、現在在庫不足のため納期調整が必要となります（即納目安：{imm:,}個{eta_s}）。\n"

    customer_reply = (
        f"{cust_hd}いつもお世話になっております。\n"
        f"{body}\n"
        f"・商品：{sk} {nm}\n"
        f"{price_line}"
        f"※在庫は日々変動いたしますため、ご注文確定時点での確保となります。"
    )

    wh_hint = "青山" if stock_info["aoyama_avail"] >= stock_info["nagoya_avail"] else "名古屋"
    internal_memo = (
        f"【在庫確保依頼】担当:{staff_name or '営業'} / 得意先:{customer_name or '（要確認）'}\n"
        f"・品番：{sk}（{nm}）\n"
        f"・希望確保数：{rq:,}個（推奨倉庫：{wh_hint} ｜ 青山即納:{stock_info['aoyama_avail']:,} / 名古屋即納:{stock_info['nagoya_avail']:,} / 既存確保:{stock_info['yayoi_res']:,}）"
    )
    return customer_reply, internal_memo


def record_and_verify_rt_stock_log(
    log_path,
    *,
    anchor_date_str,
    sku_predictions,
    actual_logi_map=None,
    now_dt=None,
):
    """
    翌朝8:30 自動答え合わせログ：
    前日の疑似RT予測と翌朝実在庫の差分 Δ を記録し、抜け出庫・二重引きを自動検知する純粋ファイルヘルパー。
    """
    now = now_dt or _now_jst_safe()
    today_s = now.strftime("%Y-%m-%d")
    data = {"snapshots": {}, "diffs": []}
    if log_path and os.path.exists(log_path):
        try:
            with open(log_path, "r", encoding="utf-8") as fp:
                loaded = json.load(fp)
            if isinstance(loaded, dict):
                data["snapshots"] = dict(loaded.get("snapshots") or {})
                data["diffs"] = list(loaded.get("diffs") or [])[-30:]
        except Exception:
            pass

    # 過去日のスナップショットがあり、当日実在庫があれば差分 Δ を検証
    latest_diff_summary = None
    if actual_logi_map and data["snapshots"]:
        prev_dates = sorted([d for d in data["snapshots"].keys() if d < today_s])
        if prev_dates:
            prev_d = prev_dates[-1]
            already_checked = any(x.get("prev_date") == prev_d and x.get("check_date") == today_s for x in data["diffs"])
            if not already_checked:
                prev_snap = data["snapshots"][prev_d]
                anomalies = []
                for sk, pred_q in prev_snap.items():
                    if sk in actual_logi_map:
                        act_q = int(clean_num(actual_logi_map[sk].get("avail_qty", actual_logi_map[sk].get("good_qty", 0))))
                        delta = act_q - int(pred_q)
                        if abs(delta) >= 5:
                            anomalies.append({"sku": sk, "pred": int(pred_q), "actual": act_q, "delta": delta})
                anomalies.sort(key=lambda x: abs(x["delta"]), reverse=True)
                latest_diff_summary = {
                    "prev_date": prev_d,
                    "check_date": today_s,
                    "checked_skus": len(prev_snap),
                    "anomaly_count": len(anomalies),
                    "top_anomalies": anomalies[:10],
                }
                data["diffs"].append(latest_diff_summary)
                data["diffs"] = data["diffs"][-30:]

    if sku_predictions:
        day_snap = dict(data["snapshots"].get(today_s) or {})
        for k, v in sku_predictions.items():
            day_snap[str(k)] = int(v)
        # 1日あたり最大200品番まで保持（同日複数回の照会を上書き消去せずマージ）
        if len(day_snap) > 200:
            day_snap = dict(list(day_snap.items())[-200:])
        data["snapshots"][today_s] = day_snap
        # 最新14日分だけ保持して肥大化防止
        keep_keys = sorted(data["snapshots"].keys())[-14:]
        data["snapshots"] = {k: data["snapshots"][k] for k in keep_keys}

    if log_path:
        try:
            os.makedirs(os.path.dirname(os.path.abspath(log_path)), exist_ok=True)
            with open(log_path, "w", encoding="utf-8") as fp:
                json.dump(data, fp, ensure_ascii=False, indent=2)
        except Exception:
            pass

    return latest_diff_summary or (data["diffs"][-1] if data["diffs"] else None)
