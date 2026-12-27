# -*- coding: utf-8 -*-
"""
OEM防災セット＆部材パズル 統合採算・法人提案・入札要件チェック 純粋計算エンジン
- Streamlit UI依存なし（100%単体テスト可能）。
- 実マスター（1,696品番・527社・実フリー在庫・99999/原価0ガード）と
  法人提案フル装備（税込総額・保管スペース・5年更新圧縮・ガイドライン4要素・ロット別単価）および
  入札仕様・試験DB（target_skus複数紐づけ・6大ガード・NFKC正規化）を統合提供する。
"""
from __future__ import annotations

from datetime import datetime
import html as _html
import re
import unicodedata

from core.oem_data_loader import (
    CAT_META,
    DISASTER_CATEGORIES,
    get_company_unit_price,
)


# ==========================================================
# 1. 包材スペック・法人案件カルテ既定値・仕様DB定義
# ==========================================================
PACKAGING_SPEC_MAP = {
    "不織布防災巾着袋": {"dims": "W210×D60×H270mm", "case_qty": 20, "copy_box_ratio": 0.65, "cab_per_case": 0.06},
    "A4ファイル型 備蓄BOX": {"dims": "W240×D75×H315mm", "case_qty": 10, "copy_box_ratio": 0.95, "cab_per_case": 0.08},
    "撥水防災リュック（反射板付）": {"dims": "W320×D150×H430mm", "case_qty": 6, "copy_box_ratio": 1.45, "cab_per_case": 0.13},
    "車載用ハードケース": {"dims": "W300×D140×H240mm", "case_qty": 8, "copy_box_ratio": 1.25, "cab_per_case": 0.11},
}

DEFAULT_PROPOSAL_META = {
    "channel": "direct",  # "direct"=法人直販(ご提供単価) / "wholesale"=卸・代理店(ご提供下代＋参考上代)
    "case_type": "normal",  # "normal"=通常法人 / "tender"=入札・仕様指定
    "status": "作成中",  # "作成中" | "提案済" | "成約" | "見送り"
    "contact_name": "ご担当者様",
    "purpose": "従業員の帰宅困難対策（オフィス備蓄）",
    "delivery_due": "ご発注後 約2〜3週間",
    "budget_cap": 0,
    "hearing_memo": "デスク・書庫に収まりやすく、5年後も無駄なく更新できる構成をご希望。",
    "tender_req_memo": "",
    "valid_days": 30,
    "delivery_note": "原則1箇所一括納品（北海道・沖縄・離島・分納は別途御見積）",
    "payment_terms": "貴社規定に準ずる（初回お取引時は別途ご相談）",
    "allow_branding": True,
    "allow_sample": True,
    "show_volume_tiers": False,
}

SPEC_CAT_LABEL = {
    "toilet": "防災トイレ",
    "odor_bag": "防臭袋",
    "air_mat": "エアマット",
    "other": "その他防災品",
}

SPEC_CAT_FIELDS = {
    "toilet": [
        ("shelf_years", "保存年数"),
        ("antibacterial", "抗菌試験"),
        ("deodorant", "消臭試験"),
        ("absorption", "凝固・吸水量"),
        ("bag_shield", "汚物袋遮光・厚み"),
    ],
    "odor_bag": [
        ("odor_test", "臭気透過試験"),
        ("material_layer", "多層フィルム素材"),
        ("bag_size", "サイズ・厚み"),
        ("temp_range", "耐熱・耐冷温度"),
    ],
    "air_mat": [
        ("load_kg", "耐荷重（kg）"),
        ("mat_size", "膨張後サイズ・厚み"),
        ("inflate_type", "空気入れ方式"),
        ("flame_insul", "防炎・断熱性能"),
        ("quietness", "静音性"),
    ],
    "other": [
        ("general_spec", "主要仕様・試験項目"),
    ],
}

TENDER_REQ_RULES = [
    ("antibacterial", "抗菌試験", "toilet", ["抗菌", "除菌", "jis z 2801", "抗菌試験"]),
    ("deodorant", "消臭試験", "toilet", ["消臭", "アンモニア", "消臭試験"]),
    ("shelf_years", "10年保存", "toilet", ["10年", "15年", "長期保存", "保存年数"]),
    ("absorption", "凝固・吸水量", "toilet", ["凝固", "吸水", "500ml"]),
    ("bag_shield", "汚物袋遮光・厚み", "toilet", ["遮光", "透け", "汚物袋", "0.04"]),
    ("odor_test", "臭気透過試験", "odor_bag", ["臭気", "防臭袋", "臭気透過", "におい漏れ", "臭い漏れ"]),
    ("material_layer", "多層フィルム素材", "odor_bag", ["多層", "evoh", "フィルム"]),
    ("temp_range", "耐熱・耐冷温度", "odor_bag", ["耐熱", "耐冷"]),
    ("load_kg", "耐荷重150kg以上", "air_mat", ["耐荷重", "150kg", "200kg", "エアマット", "エアーマット"]),
    ("flame_insul", "防炎・断熱性能", "air_mat", ["防炎", "難燃", "断熱"]),
    ("quietness", "静音性", "air_mat", ["静音", "低騒音", "音が出ない", "カサカサ"]),
]

DEFAULT_SPEC_EVIDENCE_SEED = [
    {
        "id": "EV-SEED-01",
        "sku": "DMY-HY01",
        "target_skus": ["DMY-HY01", "DMY-HY02"],
        "target_part_ids": [],
        "product_name": "非常用簡易トイレ（10回/30回共通）",
        "spec_cat": "toilet",
        "field_key": "antibacterial",
        "field_label": "抗菌試験",
        "judge": "◎",
        "value": "JIS Z 2801 準拠 抗菌活性値 2.0以上（第三者機関済）",
        "test_date": "2025-04",
        "external_share_ok": True,
        "needs_recheck": False,
        "alt_sku": "",
        "pdf_url": "",
        "drive_file_id": "",
        "file_name": "",
        "updated_at": "2026/12/26",
        "updated_by": "初期サンプル",
    },
    {
        "id": "EV-SEED-02",
        "sku": "DMY-HY01",
        "target_skus": ["DMY-HY01", "DMY-HY02"],
        "target_part_ids": [],
        "product_name": "非常用簡易トイレ（10回/30回共通）",
        "spec_cat": "toilet",
        "field_key": "deodorant",
        "field_label": "消臭試験",
        "judge": "◎",
        "value": "アンモニア消臭率 98%（2時間後・試験成績書あり）",
        "test_date": "2025-04",
        "external_share_ok": True,
        "needs_recheck": False,
        "alt_sku": "",
        "pdf_url": "",
        "drive_file_id": "",
        "file_name": "",
        "updated_at": "2026/12/26",
        "updated_by": "初期サンプル",
    },
    {
        "id": "EV-SEED-03",
        "sku": "DMY-WM02",
        "target_skus": ["DMY-WM02"],
        "target_part_ids": [],
        "product_name": "コンパクト防災エアマット",
        "spec_cat": "air_mat",
        "field_key": "load_kg",
        "field_label": "耐荷重（kg）",
        "judge": "◎",
        "value": "静荷重 200kg 耐久試験クリア（第三者機関）",
        "test_date": "2024-11",
        "external_share_ok": True,
        "needs_recheck": False,
        "alt_sku": "",
        "pdf_url": "",
        "drive_file_id": "",
        "file_name": "",
        "updated_at": "2026/12/26",
        "updated_by": "初期サンプル",
    },
]


# ==========================================================
# 2. 汎用ヘルパー（NFKC・鮮度・ファイル名・エビデンス正規化）
# ==========================================================
def get_price_label(channel: str) -> str:
    return "ご提供単価" if channel == "direct" else "ご提供下代"


def sanitize_fname_token(text: str) -> str:
    norm = unicodedata.normalize("NFKC", str(text or ""))
    return re.sub(r'[\\/:*?"<>|\s（）()]+', "_", norm).strip("_")[:28] or "spec"


def clean_public_item_note(raw_note: str) -> str:
    """社外向け出力から社内アラート語句（⚠️ 原価未登録 / ⚠️ 単価未確定）を物理除去"""
    s = str(raw_note or "")
    s = s.replace("⚠️ 原価未登録", "").replace("⚠️ 単価未確定", "")
    s = re.sub(r"\s*/\s*/\s*", " / ", s).strip(" /")
    return s


def is_evidence_stale(test_date_str: str, years: int = 3, ref_dt: datetime | None = None) -> bool:
    """試験実施年月（YYYY-MM または YYYY/MM）が現在から years 年以上経過しているか判定"""
    m = re.match(r"^\s*(\d{4})[-/](\d{1,2})", str(test_date_str or ""))
    if not m:
        return False
    ty, tm = int(m.group(1)), int(m.group(2))
    now = ref_dt or datetime.now()
    months_diff = (now.year - ty) * 12 + (now.month - tm)
    return months_diff >= years * 12


def normalize_evidence_rec(e: dict) -> dict:
    """
    Phase 1/2 共通スキーマ正規化（target_skus 複数品番配列 ＋ 単一 sku 後方互換 ＋ target_part_ids 空枠）。
    """
    raw_targets = e.get("target_skus")
    sk_single = str(e.get("sku", "") or "").strip()
    target_skus = []
    if isinstance(raw_targets, list):
        for s in raw_targets:
            sc = str(s or "").strip()
            if sc and sc not in target_skus:
                target_skus.append(sc)
    if sk_single and sk_single not in target_skus:
        target_skus.insert(0, sk_single)
    primary_sku = target_skus[0] if target_skus else sk_single

    raw_parts = e.get("target_part_ids")
    target_parts = [str(p).strip() for p in raw_parts if str(p or "").strip()] if isinstance(raw_parts, list) else []

    return {
        "id": str(e.get("id", "") or ""),
        "sku": primary_sku,
        "target_skus": target_skus,
        "target_part_ids": target_parts,
        "product_name": str(e.get("product_name", "") or primary_sku),
        "spec_cat": str(e.get("spec_cat", "other") or "other"),
        "field_key": str(e.get("field_key", "general_spec") or "general_spec"),
        "field_label": str(e.get("field_label", "") or ""),
        "judge": str(e.get("judge", "？") or "？"),
        "value": str(e.get("value", "") or ""),
        "drive_file_id": str(e.get("drive_file_id", "") or ""),
        "file_name": str(e.get("file_name", "") or ""),
        "pdf_url": str(e.get("pdf_url", "") or ""),
        "test_date": str(e.get("test_date", "") or ""),
        "external_share_ok": bool(e.get("external_share_ok", True)),
        "needs_recheck": bool(e.get("needs_recheck", False)),
        "alt_sku": str(e.get("alt_sku", "") or ""),
        "updated_at": str(e.get("updated_at", "") or ""),
        "updated_by": str(e.get("updated_by", "") or ""),
    }


def collect_plan_evidences(
    items_detail: list[dict],
    evidence_list: list[dict],
    *,
    include_unknown: bool = False,
    only_shareable: bool = True,
) -> list[dict]:
    """
    カート内商品に紐づく試験エビデンスを抽出（target_skus 複数品番配列対応）。
    既定（社外出力用）は「◎対応 かつ external_share_ok=True かつ needs_recheck=False」のみ返す。
    """
    skus = {it["sku"] for it in (items_detail or []) if isinstance(it, dict) and it.get("sku")}
    if not skus:
        return []
    out = []
    seen_ids = set()
    for raw_e in (evidence_list or []):
        e = normalize_evidence_rec(raw_e)
        e_skus = set(e["target_skus"])
        if not (e_skus & skus):
            continue
        eid = e["id"] or f"{e['sku']}_{e['field_key']}"
        if eid in seen_ids:
            continue
        jdg = e["judge"]
        if include_unknown:
            if jdg in ("◎", "？"):
                seen_ids.add(eid)
                out.append(e)
        elif jdg == "◎":
            if only_shareable and (not e["external_share_ok"] or e["needs_recheck"]):
                continue
            seen_ids.add(eid)
            out.append(e)
    return out


# ==========================================================
# 3. セット採算 ＆ 法人提案フル計算エンジン
# ==========================================================
def calc_set_metrics_pro(
    set_obj: dict,
    company_obj: dict,
    catalog_map: dict,
    *,
    target_margin: int = 30,
    order_qty: int = 100,
    rank_price_map: dict | None = None,
    price_cache: dict | None = None,
) -> dict:
    """
    実マスターの安全ガード（99999除外・原価0/単価未確定検知・実フリー在庫）と
    法人提案フル装備（税込総額・保管スペース・5年更新圧縮・ガイドライン4要素・ロット別単価）を統合計算する純粋関数。
    """
    items_detail = []
    goods_cost = 0
    goods_sell_total = 0
    food_cost = 0
    total_pcs = 0
    covered_cats = set()
    expiry_months_list = []
    max_buildable = None
    bottleneck_item = None
    shortages = []
    temp_item_names = []
    unconfirmed_items = []
    order_qty = max(1, int(order_qty or 1))

    for row in set_obj.get("items", []):
        sku = row["sku"]
        qty = max(1, int(row.get("qty", 1)))
        info = catalog_map.get(sku)
        if not info:
            continue
        cost_u = int(info.get("cost", 0) or 0)
        sub_cost = cost_u * qty
        if price_cache is not None and sku in price_cache:
            unit_sell, price_basis = price_cache[sku]
        else:
            unit_sell, price_basis = get_company_unit_price(info, company_obj, rank_price_map=rank_price_map)
        sub_sell = unit_sell * qty
        unit_profit = unit_sell - cost_u
        sub_profit = sub_sell - sub_cost

        if cost_u <= 0 or unit_sell <= 0:
            unconfirmed_items.append({
                "sku": sku,
                "name": info["name"],
                "cost_missing": (cost_u <= 0),
                "price_missing": (unit_sell <= 0),
            })

        goods_cost += sub_cost
        goods_sell_total += sub_sell
        if info.get("tax_rate") == 8:
            food_cost += sub_cost
        total_pcs += qty
        cat_k = info.get("cat", "other")
        if cat_k not in CAT_META:
            cat_k = "other"
        covered_cats.add(cat_k)
        if info.get("has_expiry") and info.get("shelf_life_months"):
            expiry_months_list.append((int(info["shelf_life_months"]), info["name"]))

        if info.get("stock") is None:
            temp_item_names.append(info["name"])
        else:
            st_q = int(info["stock"])
            possible = st_q // qty
            if max_buildable is None or possible < max_buildable:
                max_buildable = possible
                bottleneck_item = f"{info['name']}（残{st_q:,}）"
            need_total = qty * order_qty
            if need_total > st_q:
                shortages.append({
                    "name": info["name"],
                    "need": need_total,
                    "stock": st_q,
                    "short": need_total - st_q,
                })

        sm = info.get("shelf_life_months")
        shelf_txt = (
            f"{int(sm) // 12}年" if (info.get("has_expiry") and sm and int(sm) % 12 == 0)
            else (f"{int(sm)}ヶ月" if (info.get("has_expiry") and sm) else "期限なし")
        )
        items_detail.append({
            **info,
            "cat": cat_k,
            "qty": qty,
            "sub_cost": sub_cost,
            "unit_sell": unit_sell,
            "price_basis": price_basis,
            "sub_sell": sub_sell,
            "unit_profit": unit_profit,
            "sub_profit": sub_profit,
            "cat_label": CAT_META[cat_k][0],
            "shelf_txt": shelf_txt,
        })

    pack_cost = int(set_obj.get("pack_cost", 0) or 0)
    labor_cost = int(set_obj.get("labor_cost", 0) or 0)
    raw_ship_cost = int(set_obj.get("ship_cost", 0) or 0)
    shipping_included = bool(set_obj.get("shipping_included", True))
    ship_cost = raw_ship_cost if shipping_included else 0
    overhead_cost = pack_cost + labor_cost + ship_cost
    total_cost = goods_cost + overhead_cost

    overhead_markup = bool(set_obj.get("overhead_markup", False))
    if overhead_markup and overhead_cost > 0:
        safe_mgn = min(max(float(target_margin), 0.0), 85.0) / 100.0
        overhead_sell = int(round((overhead_cost / (1.0 - safe_mgn)) / 10.0) * 10)
    else:
        overhead_sell = overhead_cost

    company_stacked_price = goods_sell_total + overhead_sell
    price_mode = set_obj.get("price_mode", "company_stack")
    price_adjust = int(set_obj.get("price_adjust", 0) or 0)
    price = max(0, company_stacked_price + price_adjust) if price_mode == "company_stack" else int(set_obj.get("price", 0) or 0)
    diff_vs_company_stack = price - company_stacked_price
    profit = price - total_cost
    margin_pct = round(profit / price * 100.0, 1) if price > 0 else 0.0

    if expiry_months_list:
        expiry_months_list.sort(key=lambda x: x[0])
        min_m, min_nm = expiry_months_list[0]
        min_shelf_txt = f"最短 {min_m // 12}年（{min_nm}）" if min_m % 12 == 0 else f"最短 {min_m}ヶ月（{min_nm}）"
        min_shelf_short = f"最短{min_m // 12}年保存" if min_m % 12 == 0 else f"最短{min_m}ヶ月"
    else:
        min_shelf_txt = "期限管理対象なし（長期雑貨のみ）"
        min_shelf_short = "期限対象なし"

    food_ratio = (food_cost / goods_cost * 100.0) if goods_cost > 0 else 0.0
    if food_cost <= 0:
        tax_rate_applied = 10
        tax_note = "標準税率10%"
    elif price <= 10000 and food_ratio >= 66.7:
        tax_rate_applied = 8
        tax_note = f"軽減8%目安(食品{food_ratio:.0f}%)"
    else:
        tax_rate_applied = 10
        tax_note = f"標準10%目安(食品{food_ratio:.0f}%)"

    price_inc_tax = int(round(price * (1.0 + tax_rate_applied / 100.0)))
    order_sales_total = price * order_qty
    order_sales_inc_tax = int(round(order_sales_total * (1.0 + tax_rate_applied / 100.0)))
    msrp_est = int(round((price * 1.45) / 100.0) * 100) if price > 0 else 0

    monthly_per_person = int(round(price_inc_tax / 60.0)) if price_inc_tax > 0 else 0
    expiry_sell_total = sum(int(it["sub_sell"]) for it in items_detail if it.get("has_expiry"))
    renewal_save_pct = (
        max(0, min(95, int(round((1.0 - (expiry_sell_total / max(price, 1))) * 100.0))))
        if (price > 0 and expiry_sell_total > 0) else 0
    )

    pk_spec = PACKAGING_SPEC_MAP.get(
        set_obj.get("pack_name", ""),
        {"dims": "W240×D75×H315mm", "case_qty": 10, "copy_box_ratio": 1.0, "cab_per_case": 0.08},
    )
    case_qty = max(1, int(pk_spec["case_qty"]))
    storage_cases = max(1, int((order_qty + case_qty - 1) // case_qty))
    storage_copy_boxes = max(1, int(round(storage_cases * pk_spec["copy_box_ratio"])))
    storage_cabinets = round(max(0.2, storage_cases * pk_spec["cab_per_case"]), 1)

    all_names_joined = " ".join(it["name"] for it in items_detail)
    g_water = ("水" in all_names_joined) or ("給水" in all_names_joined)
    g_food = any(it["cat"] == "food" and ("水" not in it["name"]) for it in items_detail)
    g_toilet = ("トイレ" in all_names_joined)
    g_light = ("light" in covered_cats)
    guideline_checks = [
        ("飲料水", g_water),
        ("非常食", g_food),
        ("簡易トイレ", g_toilet),
        ("明かり", g_light),
    ]

    volume_tiers = [
        {"qty": 100, "disc": 0, "unit": price, "total_inc": int(round(price * 100 * (1.0 + tax_rate_applied / 100.0)))},
        {"qty": 300, "disc": 3, "unit": int(round(price * 0.97 / 10.0) * 10), "total_inc": int(round(round(price * 0.97 / 10.0) * 10 * 300 * (1.0 + tax_rate_applied / 100.0)))},
        {"qty": 500, "disc": 5, "unit": int(round(price * 0.95 / 10.0) * 10), "total_inc": int(round(round(price * 0.95 / 10.0) * 10 * 500 * (1.0 + tax_rate_applied / 100.0)))},
    ]

    return {
        "items_detail": items_detail,
        "item_kinds": len(items_detail),
        "total_pcs": total_pcs,
        "goods_cost": goods_cost,
        "goods_sell_total": goods_sell_total,
        "pack_cost": pack_cost,
        "labor_cost": labor_cost,
        "ship_cost": ship_cost,
        "raw_ship_cost": raw_ship_cost,
        "shipping_included": shipping_included,
        "overhead_cost": overhead_cost,
        "overhead_sell": overhead_sell,
        "overhead_markup": overhead_markup,
        "total_cost": total_cost,
        "company_stacked_price": company_stacked_price,
        "diff_vs_company_stack": diff_vs_company_stack,
        "price": price,
        "price_inc_tax": price_inc_tax,
        "msrp_est": msrp_est,
        "tax_rate_applied": tax_rate_applied,
        "profit": profit,
        "margin_pct": margin_pct,
        "order_qty": order_qty,
        "order_sales_total": order_sales_total,
        "order_sales_inc_tax": order_sales_inc_tax,
        "order_profit_total": profit * order_qty,
        "monthly_per_person": monthly_per_person,
        "has_food": (food_cost > 0),
        "expiry_sell_total": expiry_sell_total,
        "renewal_save_pct": renewal_save_pct,
        "storage_dims": pk_spec["dims"],
        "storage_case_qty": case_qty,
        "storage_cases": storage_cases,
        "storage_copy_boxes": storage_copy_boxes,
        "storage_cabinets": storage_cabinets,
        "guideline_checks": guideline_checks,
        "volume_tiers": volume_tiers,
        "shortages": shortages,
        "temp_item_names": temp_item_names,
        "unconfirmed_items": unconfirmed_items,
        "has_stock_managed_items": (max_buildable is not None),
        "covered_cats": covered_cats,
        "min_shelf_txt": min_shelf_txt,
        "min_shelf_short": min_shelf_short,
        "max_buildable": 0 if max_buildable is None else max_buildable,
        "bottleneck_item": bottleneck_item or ("仮/自作アイテムのみ（別途手配）" if temp_item_names else "-"),
        "tax_note": tax_note,
    }


# ==========================================================
# 4. 入札仕様書・要件照合マトリクス（target_skus複数紐づけ対応）
# ==========================================================
def match_tender_requirements(spec_text: str, catalog_all: list[dict], evidence_list: list[dict]) -> dict:
    """仕様書メール・要件テキスト（NFKC正規化）から対象要件を抽出し、候補商品×要件の ◎/△/✕/？ 適合表と社内確認文を生成"""
    norm_text = unicodedata.normalize("NFKC", str(spec_text or ""))
    low = norm_text.lower()
    detected = []
    for fk, flbl, scat, kws in TENDER_REQ_RULES:
        if any(kw in low for kw in kws):
            detected.append((fk, flbl, scat))
    if not detected:
        detected = [
            ("antibacterial", "抗菌試験", "toilet"),
            ("deodorant", "消臭試験", "toilet"),
            ("odor_test", "臭気透過試験", "odor_bag"),
            ("load_kg", "耐荷重150kg以上", "air_mat"),
            ("flame_insul", "防炎・断熱性能", "air_mat"),
        ]

    target_cats = {scat for _, _, scat in detected}
    ev_by_sku = {}
    sku_cats = {}
    for raw_e in (evidence_list or []):
        e = normalize_evidence_rec(raw_e)
        for sk in e["target_skus"]:
            sku_cats[sk] = e["spec_cat"]
            ev_by_sku.setdefault(sk, {})[e["field_key"]] = e

    m_kg = re.search(r"(\d{2,3})\s*kg", low)
    req_kg = int(m_kg.group(1)) if m_kg else 150

    cmap = {it["sku"]: it for it in catalog_all}
    rows = []
    unknown_items = []
    alt_suggestions = []
    seen_alt = set()

    for sk, scat in sku_cats.items():
        if scat not in target_cats:
            continue
        c_item = cmap.get(sk)
        if not c_item:
            continue
        fmap = ev_by_sku.get(sk, {})
        rel_reqs = [(fk, flbl) for fk, flbl, sc in detected if sc == scat]
        score = 0
        ok_cnt = 0
        unk_cnt = 0
        cells = {}
        for fk, flbl in rel_reqs:
            ev = fmap.get(fk)
            if not ev:
                jdg = "？"
                val = "DB未登録"
            else:
                jdg = ev.get("judge", "？")
                val = ev.get("value", "")
                if ev.get("needs_recheck") and jdg == "◎":
                    jdg = "△"
                if fk == "load_kg" and jdg in ("◎", "△"):
                    m_vkg = re.search(r"(\d{2,3})\s*kg", unicodedata.normalize("NFKC", str(val)).lower())
                    if m_vkg and int(m_vkg.group(1)) < req_kg:
                        jdg = "✕"
                if jdg in ("✕", "△", "？") and str(ev.get("alt_sku", "")).strip():
                    akey = (sk, fk)
                    if akey not in seen_alt:
                        seen_alt.add(akey)
                        alt_suggestions.append(f"・{c_item['name']}〔{flbl}：{jdg}〕→ {ev['alt_sku'].strip()}")
            cells[flbl] = jdg
            if jdg == "◎":
                score += 3
                ok_cnt += 1
            elif jdg == "△":
                score += 1
            elif jdg == "？":
                unk_cnt += 1
                unknown_items.append({"sku": sk, "name": c_item["name"], "field": flbl, "note": val})
            else:
                score -= 2
        rows.append({
            "sku": sk,
            "spec_cat": SPEC_CAT_LABEL.get(scat, scat),
            "name": c_item["name"],
            "cost": int(c_item.get("cost", 0) or 0),
            "score": score,
            "ok_cnt": ok_cnt,
            "req_cnt": len(rel_reqs),
            "unk_cnt": unk_cnt,
            "cells": cells,
        })

    rows.sort(key=lambda r: (-r["score"], -r["ok_cnt"], r["cost"]))

    ask_msg = ""
    if unknown_items:
        m_co = re.search(r"([^\s、。・\n]{2,12}様)", norm_text)
        co_pref = f"{m_co.group(1)}の入札・仕様確認案件につきまして、" if m_co else "法人入札・仕様確認案件につきまして、"
        bullets = "\n".join(
            f"・{u['name']}（{u['sku']}）：【{u['field']}】の試験データ・成績書PDFの有無"
            + (f"（現状メモ：{u['note']}）" if u["note"] and u["note"] != "DB未登録" else "")
            for u in unknown_items
        )
        ask_msg = (
            f"お疲れ様です。\n"
            f"{co_pref}社内の仕様・試験DBで未確認となっている下記 {len(unknown_items)}点 の有無をご確認いただけますでしょうか？\n\n"
            f"{bullets}\n\n"
            f"お手数ですが、対応可否と試験成績書（PDF）があればご共有いただけますと幸いです。\n"
            f"確認できた内容はそのままダッシュボードの「仕様・試験DB」へ登録しておきます。よろしくお願いいたします。"
        )
    return {
        "detected": detected,
        "rows": rows,
        "unknown_items": unknown_items,
        "alt_suggestions": alt_suggestions,
        "ask_msg": ask_msg,
    }


def render_balance_pills_html(covered_cats, compact: bool = False) -> str:
    pills = []
    pad = "2px 7px" if compact else "3px 9px"
    fs = "11px" if compact else "12px"
    for k, lbl, bg, tx, bd in DISASTER_CATEGORIES:
        if k in covered_cats:
            pills.append(
                f'<span style="background:{bg}; color:{tx}; border:1px solid {bd}; '
                f'padding:{pad}; border-radius:999px; font-size:{fs}; font-weight:700; white-space:nowrap;">'
                f'{_html.escape(lbl)}</span>'
            )
        else:
            pills.append(
                f'<span style="background:#f8fafc; color:#94a3b8; border:1px dashed #cbd5e1; '
                f'padding:{pad}; border-radius:999px; font-size:{fs}; font-weight:500; white-space:nowrap;">'
                f'{_html.escape(lbl)}</span>'
            )
    return '<div style="display:flex; flex-wrap:wrap; gap:4px; margin-top:4px;">' + "".join(pills) + "</div>"
