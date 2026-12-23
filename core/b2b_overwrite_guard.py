# -*- coding: utf-8 -*-
"""
スマレジEC・B2B 注文番号の「別会社への上書き」自動検知＆元データ退避コア（純粋関数）
- 同じ会社（表記ゆれ含む）の内容修正・数量変更はスルー（誤報ゼロ）
- 同じ受注ID（serial_order_id）または同じEC注文番号（ec_order_id）で注文会社が変わったときだけ検知
- 上書き前の元の注文（会社名・注文日・出荷状態・金額・商品明細）を丸ごと退避し、手動で対応済み消込できる
"""
import re
import unicodedata

from core.normalizers import _now_jst_safe, clean_code_str, clean_num


B2B_OVERWRITE_ALERTS_FILENAME = "b2b_overwrite_alerts.json"
MAX_OVERWRITE_ALERT_HISTORY = 200


def norm_company_for_overwrite(name):
    """会社名の表記ゆれ（全半角・空白・法人格）を吸収して同一会社判定用のキーを返す"""
    if name is None:
        return ""
    s = unicodedata.normalize("NFKC", str(name)).strip().lower()
    if not s or s in ("nan", "none", "-"):
        return ""
    s = re.sub(r"[\s\u3000\xa0]+", "", s)
    s = s.replace("株式会社", "㈱").replace("(株)", "㈱").replace("（株）", "㈱")
    s = s.replace("有限会社", "㈲").replace("(有)", "㈲").replace("（有）", "㈲")
    return s


def _extract_order_company_name(od):
    if not isinstance(od, dict):
        return ""
    comp = str(od.get("order_company_name") or "").strip()
    if comp and comp.lower() not in ("nan", "none"):
        return comp
    n1 = str(od.get("order_name01") or "").strip()
    n2 = str(od.get("order_name02") or "").strip()
    full = f"{n1} {n2}".strip()
    return "" if full.lower() in ("nan", "none") else full


def _is_parent_summary_order(od):
    if not isinstance(od, dict):
        return False
    return str(od.get("group_order_type", "0") or "0").strip() == "1"


def summarize_b2b_order_snapshot(od):
    """上書き前後の比較・復元用に1伝票の要点をコンパクト辞書化する"""
    if not isinstance(od, dict):
        return {}
    oid = str(od.get("serial_order_id", "") or "").strip()
    ec_oid = str(od.get("ec_order_id", "") or "").strip()
    comp = _extract_order_company_name(od)
    order_dt = str(od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or "").strip()
    commit_dt = str(od.get("commit_date") or "").strip()
    if commit_dt.startswith("0000"):
        commit_dt = ""
    st_nm = str(od.get("order_status_name") or "").strip()
    if not st_nm:
        st_nm = f"ステータス:{od.get('order_status', '')}" if od.get("order_status") else "未設定"
    shipped = bool(commit_dt and len(commit_dt) >= 10)

    items = []
    tot_qty = 0
    tot_amt = 0
    for dt in (od.get("details") or []):
        if not isinstance(dt, dict):
            continue
        code = clean_code_str(dt.get("product_code") or dt.get("order_product_code") or "")
        pname = str(dt.get("product_name") or "").strip()
        qty = int(clean_num(dt.get("product_quantity", 0)))
        raw_price = (
            dt.get("product_price_notax")
            if dt.get("product_price_notax") not in (None, "")
            else dt.get("product_price", 0)
        )
        price = int(round(clean_num(raw_price)))
        amt = qty * price
        tot_qty += qty
        tot_amt += amt
        items.append({
            "code": code,
            "name": pname,
            "qty": qty,
            "price": price,
            "amount": amt,
        })
    hdr_total = int(round(clean_num(od.get("total") or od.get("subtotal") or 0)))
    if tot_amt <= 0 and hdr_total > 0:
        tot_amt = hdr_total

    return {
        "serial_order_id": oid,
        "ec_order_id": ec_oid,
        "company": comp,
        "order_date": order_dt[:16],
        "status": st_nm,
        "commit_date": commit_dt[:10],
        "shipped": shipped,
        "total_qty": tot_qty,
        "total_amount": tot_amt,
        "items": items[:40],
    }


def detect_b2b_company_overwrites(
    prev_orders_map,
    new_orders_map,
    *,
    existing_alerts=None,
    detected_at=None,
):
    """
    更新前(prev_orders_map)と更新後(new_orders_map)を比較し、
    同一 serial_order_id または同一 ec_order_id で「注文会社が変わった」伝票を検知する。
    戻り値: (merged_alerts_list, newly_added_alerts_list)
    """
    prev_map = prev_orders_map if isinstance(prev_orders_map, dict) else {}
    new_map = new_orders_map if isinstance(new_orders_map, dict) else {}
    base_alerts = [dict(a) for a in (existing_alerts or []) if isinstance(a, dict)]
    known_ids = {str(a.get("alert_id", "")).strip() for a in base_alerts if a.get("alert_id")}
    now_s = str(detected_at or _now_jst_safe().strftime("%Y/%m/%d %H:%M:%S"))

    # 旧キャッシュの ec_order_id インデックスを構築（同一EC注文番号で別受注IDへ変わったケースも捕捉）
    prev_by_ec = {}
    for p_oid, p_od in prev_map.items():
        if not isinstance(p_od, dict) or _is_parent_summary_order(p_od):
            continue
        p_ec = str(p_od.get("ec_order_id", "") or "").strip()
        if p_ec:
            prev_by_ec.setdefault(p_ec, []).append((str(p_oid).strip(), p_od))

    newly_added = []
    for n_oid_raw, n_od in new_map.items():
        if not isinstance(n_od, dict) or _is_parent_summary_order(n_od):
            continue
        n_oid = str(n_oid_raw or n_od.get("serial_order_id", "") or "").strip()
        n_ec = str(n_od.get("ec_order_id", "") or "").strip()
        n_comp = _extract_order_company_name(n_od)
        n_norm = norm_company_for_overwrite(n_comp)
        if not n_norm:
            continue

        matched_old = None
        match_by = ""

        # 1) 同一受注ID（serial_order_id）で会社名が変わったケース
        if n_oid and n_oid in prev_map:
            p_od = prev_map[n_oid]
            if isinstance(p_od, dict) and not _is_parent_summary_order(p_od):
                p_norm = norm_company_for_overwrite(_extract_order_company_name(p_od))
                if p_norm and p_norm != n_norm:
                    matched_old = p_od
                    match_by = "受注ID一致"

        # 2) 同一EC注文番号（AR列）で会社名が変わったケース
        if matched_old is None and n_ec and n_ec in prev_by_ec:
            for p_oid_e, p_od_e in prev_by_ec[n_ec]:
                p_norm_e = norm_company_for_overwrite(_extract_order_company_name(p_od_e))
                if p_norm_e and p_norm_e != n_norm:
                    matched_old = p_od_e
                    match_by = "EC注文番号一致" if p_oid_e != n_oid else "受注ID・EC注文番号一致"
                    break

        if matched_old is None:
            continue

        old_snap = summarize_b2b_order_snapshot(matched_old)
        new_snap = summarize_b2b_order_snapshot(n_od)
        old_norm = norm_company_for_overwrite(old_snap.get("company", ""))
        key_no = n_ec or old_snap.get("ec_order_id") or n_oid or old_snap.get("serial_order_id")
        alert_id = f"{key_no}|{old_norm}->{n_norm}"
        if alert_id in known_ids:
            continue

        known_ids.add(alert_id)
        newly_added.append({
            "alert_id": alert_id,
            "detected_at": now_s,
            "match_by": match_by,
            "serial_order_id": n_oid or old_snap.get("serial_order_id", ""),
            "ec_order_id": n_ec or old_snap.get("ec_order_id", ""),
            "resolved": False,
            "resolved_at": "",
            "old_order": old_snap,
            "new_order": new_snap,
        })

    if not newly_added:
        return base_alerts, []

    merged = newly_added + base_alerts
    merged = merged[:MAX_OVERWRITE_ALERT_HISTORY]
    return merged, newly_added


def mark_overwrite_alert_resolved(alerts, alert_id, *, resolved_at=None):
    """指定 alert_id を対応済み(resolved=True)にしてアラート表示から消す純粋関数"""
    ts = str(resolved_at or _now_jst_safe().strftime("%Y/%m/%d %H:%M:%S"))
    target_id = str(alert_id or "").strip()
    out = []
    for a in (alerts or []):
        if not isinstance(a, dict):
            continue
        item = dict(a)
        if str(item.get("alert_id", "")).strip() == target_id:
            item["resolved"] = True
            item["resolved_at"] = ts
        out.append(item)
    return out


def mark_all_overwrite_alerts_resolved(alerts, *, resolved_at=None):
    """未対応アラートをすべて対応済み(resolved=True)にする純粋関数"""
    ts = str(resolved_at or _now_jst_safe().strftime("%Y/%m/%d %H:%M:%S"))
    out = []
    for a in (alerts or []):
        if not isinstance(a, dict):
            continue
        item = dict(a)
        if not item.get("resolved"):
            item["resolved"] = True
            item["resolved_at"] = ts
        out.append(item)
    return out


def delete_overwrite_alert(alerts, alert_id):
    """指定 alert_id を履歴から完全削除する純粋関数"""
    target_id = str(alert_id or "").strip()
    return [dict(a) for a in (alerts or []) if isinstance(a, dict) and str(a.get("alert_id", "")).strip() != target_id]
