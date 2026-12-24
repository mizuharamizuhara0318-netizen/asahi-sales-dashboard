# -*- coding: utf-8 -*-
"""
社内OEM・防災セット組みパズル 最小プロトタイプ v2（100%ダミーデータ専用）
- 本番ダッシュボード（app.py）とは完全独立。実データCSV/Parquet・認証情報は一切読み込みません。
- 初期表示は必ず「🕶️ お客様ご提案モード」（原価・粗利・掛率・個別単価を完全非表示）。
- 1タップで「🔒 社内・裏採算＆パズル組み替えモード」へ切替可能。
- 主な搭載機能:
  1. 見積先会社（得意先）ごとの商品別販売単価（掛率・個別特値）による利益計算
  2. 販売価格の2方式（会社単価自動積み上げ / 先方予算固定）＋諸掛（包材・工賃・送料）の「実費乗せ／利益乗せ」2択切替
  3. 希望セット数（例：100・300セット）に応じた「受注売上・総粗利・在庫不足数」の即時判定
  4. 数量の「－1 / ＋1 / 削除」（スマホ幅でも横1行維持CSS対応）
  5. 全商品プルダウン＋フリー検索BOX＋未登録「仮アイテム」1行手入力枠
  6. 送料込／送料別トグル、セットごとの値引調整保持、同価格2案対応の松竹梅差分比較
  7. 防災バランス5アイコン点灯、将来の防災サブスク向け賞味期限・軽減税率（一体資産）目安、1枚企画提案書Excel出力

起動方法:
  python -m streamlit run tests/oem_bousai_puzzle_proto.py --server.port 8503
"""
from datetime import datetime
import html as _html
import io

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st


st.set_page_config(
    page_title="🧩 防災セットOEMパズル（ダミー試作）",
    page_icon="🧩",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ==========================================================
# 1. ダミー商品マスタ（主力防災・防犯15品 ＋ 仮の食料品3品 ＝ 18品）
# ==========================================================
CATEGORIES = [
    ("light", "💡 明かり", "#fef3c7", "#92400e", "#fcd34d"),
    ("hygiene", "🚽 衛生", "#e0f2fe", "#075985", "#7dd3fc"),
    ("warmth", "🛏️ 防寒・就寝", "#f3e8ff", "#6b21a8", "#d8b4fe"),
    ("security", "🚨 防犯・連絡", "#fee2e2", "#991b1b", "#fca5a5"),
    ("food", "🍙 食料", "#dcfce7", "#166534", "#86efac"),
]
CAT_META = {k: (lbl, bg, tx, bd) for k, lbl, bg, tx, bd in CATEGORIES}

DUMMY_CATALOG = [
    # 💡 明かり
    {"sku": "DMY-LT01", "name": "スリムLEDペンライト（電池付）", "cat": "light", "cost": 260, "std_price": 480, "stock": 620, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "胸ポケット収納・防滴仕様"},
    {"sku": "DMY-LT02", "name": "高輝度アルミLED懐中電灯", "cat": "light", "cost": 520, "std_price": 950, "stock": 340, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "200ルーメン・ズーム機能付"},
    {"sku": "DMY-LT03", "name": "ソーラー＆手回し充電ランタン", "cat": "light", "cost": 980, "std_price": 1750, "stock": 140, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "スマホ充電対応・停電の主役"},
    {"sku": "DMY-LT04", "name": "両手が空くLEDヘッドライト", "cat": "light", "cost": 430, "std_price": 780, "stock": 210, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "夜間避難・作業に最適"},
    # 🚽 衛生
    {"sku": "DMY-HY01", "name": "非常用簡易トイレ（10回分）", "cat": "hygiene", "cost": 420, "std_price": 750, "stock": 850, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "note": "凝固剤10年保存・防臭袋付"},
    {"sku": "DMY-HY02", "name": "非常用簡易トイレ（30回分）", "cat": "hygiene", "cost": 1050, "std_price": 1850, "stock": 290, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "note": "家族3日分・凝固剤10年保存"},
    {"sku": "DMY-HY03", "name": "超大判ウェットボディシート（20枚）", "cat": "hygiene", "cost": 180, "std_price": 340, "stock": 540, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 10, "note": "断水時の入浴代わり・5年保存"},
    {"sku": "DMY-HY04", "name": "携帯マスク＆口腔ケアシートセット", "cat": "hygiene", "cost": 150, "std_price": 290, "stock": 700, "has_expiry": True, "shelf_life_months": 36, "tax_rate": 10, "note": "避難所の感染症・乾燥対策"},
    # 🛏️ 防寒・就寝
    {"sku": "DMY-WM01", "name": "静音アルミ防寒ブランケット", "cat": "warmth", "cost": 190, "std_price": 360, "stock": 920, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "カサカサ音軽減・体温保持"},
    {"sku": "DMY-WM02", "name": "コンパクト防災エアマット", "cat": "warmth", "cost": 680, "std_price": 1200, "stock": 180, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "避難所の硬い床・底冷え対策"},
    {"sku": "DMY-WM03", "name": "携帯エアー枕＆アイマスク耳栓", "cat": "warmth", "cost": 220, "std_price": 420, "stock": 410, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "避難所・車中泊の睡眠改善"},
    {"sku": "DMY-WM04", "name": "目隠し兼用フード付レインポンチョ", "cat": "warmth", "cost": 240, "std_price": 450, "stock": 480, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "着替え・トイレ時の目隠しにも"},
    # 🚨 防犯・連絡
    {"sku": "DMY-SC01", "name": "大音量90dB 防犯ブザー（LED付）", "cat": "security", "cost": 310, "std_price": 580, "stock": 430, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "女性・避難時の防犯＆救助要請"},
    {"sku": "DMY-SC02", "name": "高音防災ホイッスル（IDカード付）", "cat": "security", "cost": 110, "std_price": 220, "stock": 1200, "has_expiry": False, "shelf_life_months": None, "tax_rate": 10, "note": "軽い息で遠くまで届く救助笛"},
    {"sku": "DMY-SC03", "name": "長期保存アルカリ乾電池（単3×4本）", "cat": "security", "cost": 160, "std_price": 300, "stock": 960, "has_expiry": True, "shelf_life_months": 120, "tax_rate": 10, "note": "10年保存・ライト用予備電源"},
    # 🍙 食料（将来の防災サブスク向け・軽減税率8%）
    {"sku": "DMY-FD01", "name": "5年保存水 500ml（2本セット）", "cat": "food", "cost": 190, "std_price": 350, "stock": 500, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "note": "軟水・5年長期保存（食品8%）"},
    {"sku": "DMY-FD02", "name": "5年保存 アルファ米（五目ごはん）", "cat": "food", "cost": 240, "std_price": 440, "stock": 380, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "note": "水でも戻せるスプーン付（食品8%）"},
    {"sku": "DMY-FD03", "name": "5年保存 えいようかん（5本入）", "cat": "food", "cost": 310, "std_price": 560, "stock": 320, "has_expiry": True, "shelf_life_months": 60, "tax_rate": 8, "note": "水なしで食べられる補給食（食品8%）"},
]

# ダミー見積先会社マスタ（会社ごとの基本掛率＋商品別の登録特値）
DUMMY_COMPANIES = [
    {
        "id": "STD",
        "name": "（標準卸・会社未指定）",
        "client_label": "（指定なし）",
        "rank": "標準",
        "rate": 1.00,
        "memo": "標準卸単価（100%）で計算",
        "special_prices": {},
    },
    {
        "id": "COMP-A",
        "name": "ダミー物産株式会社",
        "client_label": "ダミー物産株式会社",
        "rank": "Aランク（主要卸）",
        "rate": 0.90,
        "memo": "標準90%掛 ＋ 定番ライト・簡易トイレ・エアマットに特値設定あり",
        "special_prices": {
            "DMY-LT02": 800,
            "DMY-HY01": 620,
            "DMY-WM02": 1020,
            "DMY-FD01": 300,
        },
    },
    {
        "id": "COMP-B",
        "name": "モック商事株式会社",
        "client_label": "モック商事株式会社",
        "rank": "Bランク（中堅卸）",
        "rate": 0.95,
        "memo": "標準95%掛 ＋ ブランケット・ペンライトに特値あり",
        "special_prices": {
            "DMY-LT01": 420,
            "DMY-WM01": 310,
            "DMY-SC02": 190,
        },
    },
    {
        "id": "COMP-C",
        "name": "サンプル防災サービス株式会社",
        "client_label": "サンプル防災サービス株式会社",
        "rank": "Sランク（大口OEM）",
        "rate": 0.82,
        "memo": "標準82%掛（薄利大口）＋ 防災主力品に特値あり（粗利注意）",
        "special_prices": {
            "DMY-LT02": 720,
            "DMY-HY01": 580,
            "DMY-WM01": 270,
            "DMY-WM02": 950,
            "DMY-FD01": 270,
            "DMY-FD02": 340,
        },
    },
    {
        "id": "COMP-D",
        "name": "テスト法人外商・ギフト株式会社",
        "client_label": "テスト法人外商・ギフト株式会社",
        "rank": "外商・直販",
        "rate": 1.08,
        "memo": "標準108%掛（高粗利・ノベルティ案件向け）",
        "special_prices": {
            "DMY-SC01": 680,
            "DMY-LT03": 1980,
        },
    },
]
COMPANY_MAP = {c["id"]: c for c in DUMMY_COMPANIES}

PACKAGING_PRESETS = [
    ("不織布防災巾着袋", 150),
    ("A4ファイル型 備蓄BOX", 280),
    ("撥水防災リュック（反射板付）", 580),
    ("車載用ハードケース", 450),
]

USAGE_TAGS_ALL = ["オフィス用", "在宅用", "車載用", "女性向け", "ノベルティ"]

DEFAULT_PRESET_SETS = [
    {
        "id": "SET-3000",
        "name": "防災 3,000円 在宅・基本セット",
        "tags": ["在宅用", "ノベルティ"],
        "price": 3000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "不織布防災巾着袋",
        "pack_cost": 150,
        "labor_cost": 120,
        "ship_cost": 350,
        "memo": "初めての備蓄・法人配布に最適なエントリー構成",
        "items": [
            {"sku": "DMY-LT01", "qty": 1},
            {"sku": "DMY-HY01", "qty": 1},
            {"sku": "DMY-WM01", "qty": 1},
            {"sku": "DMY-SC02", "qty": 1},
            {"sku": "DMY-FD01", "qty": 1},
        ],
    },
    {
        "id": "SET-4000",
        "name": "防災 4,000円 オフィス標準セット",
        "tags": ["オフィス用", "在宅用"],
        "price": 4000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "A4ファイル型 備蓄BOX",
        "pack_cost": 280,
        "labor_cost": 150,
        "ship_cost": 400,
        "memo": "デスク引き出し・書棚にそのまま収まる定番OEM企画",
        "items": [
            {"sku": "DMY-LT02", "qty": 1},
            {"sku": "DMY-HY01", "qty": 1},
            {"sku": "DMY-HY03", "qty": 1},
            {"sku": "DMY-WM01", "qty": 1},
            {"sku": "DMY-SC02", "qty": 1},
            {"sku": "DMY-FD01", "qty": 1},
            {"sku": "DMY-FD02", "qty": 1},
        ],
    },
    {
        "id": "SET-5000",
        "name": "防災 5,000円 充実リュック・車載セット",
        "tags": ["車載用", "女性向け", "在宅用"],
        "price": 5000,
        "price_mode": "company_stack",
        "price_adjust": 0,
        "overhead_markup": False,
        "shipping_included": True,
        "pack_name": "撥水防災リュック（反射板付）",
        "pack_cost": 580,
        "labor_cost": 200,
        "ship_cost": 500,
        "memo": "エアマット・防犯ブザー・食料までフル装備の上位モデル",
        "items": [
            {"sku": "DMY-LT02", "qty": 1},
            {"sku": "DMY-HY01", "qty": 1},
            {"sku": "DMY-WM01", "qty": 1},
            {"sku": "DMY-WM02", "qty": 1},
            {"sku": "DMY-WM04", "qty": 1},
            {"sku": "DMY-SC01", "qty": 1},
            {"sku": "DMY-FD01", "qty": 1},
            {"sku": "DMY-FD03", "qty": 1},
        ],
    },
]


# ==========================================================
# 2. 純粋計算ロジック（会社別単価・諸掛利益乗せ・希望数量・在庫不足・税率）
# ==========================================================
def get_all_catalog():
    return DUMMY_CATALOG + st.session_state.get("oem_custom_catalog", [])


def get_catalog_map():
    return {item["sku"]: item for item in get_all_catalog()}


def get_company_unit_price(item_info, company_obj):
    """選択した会社の商品別販売単価と根拠ラベル（仮 / 特値 / 掛率 / 標準）を返す"""
    if item_info.get("is_temp"):
        return int(item_info["std_price"]), "仮単価"
    sku = item_info["sku"]
    sp = company_obj.get("special_prices", {})
    if sku in sp:
        return int(sp[sku]), "特値"
    rate = float(company_obj.get("rate", 1.0))
    if abs(rate - 1.0) < 1e-6:
        return int(item_info["std_price"]), "標準"
    calc_p = int(round(item_info["std_price"] * rate / 10.0) * 10)
    return calc_p, f"{int(round(rate * 100))}%"


def calc_set_metrics(set_obj, company_obj, catalog_map, target_margin=30, order_qty=100):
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

    order_qty = max(1, int(order_qty or 1))

    for row in set_obj.get("items", []):
        sku = row["sku"]
        qty = max(1, int(row.get("qty", 1)))
        info = catalog_map.get(sku)
        if not info:
            continue
        sub_cost = info["cost"] * qty
        unit_sell, price_basis = get_company_unit_price(info, company_obj)
        sub_sell = unit_sell * qty
        unit_profit = unit_sell - info["cost"]
        sub_profit = sub_sell - sub_cost

        goods_cost += sub_cost
        goods_sell_total += sub_sell
        if info["tax_rate"] == 8:
            food_cost += sub_cost
        total_pcs += qty
        covered_cats.add(info["cat"])
        if info["has_expiry"] and info["shelf_life_months"]:
            expiry_months_list.append((info["shelf_life_months"], info["name"]))

        if info.get("stock") is None:
            temp_item_names.append(info["name"])
        else:
            possible = info["stock"] // qty
            if max_buildable is None or possible < max_buildable:
                max_buildable = possible
                bottleneck_item = f"{info['name']}（残{info['stock']:,}個）"
            need_total = qty * order_qty
            if need_total > info["stock"]:
                shortages.append({
                    "name": info["name"],
                    "need": need_total,
                    "stock": info["stock"],
                    "short": need_total - info["stock"],
                })

        items_detail.append({
            **info,
            "qty": qty,
            "sub_cost": sub_cost,
            "unit_sell": unit_sell,
            "price_basis": price_basis,
            "sub_sell": sub_sell,
            "unit_profit": unit_profit,
            "sub_profit": sub_profit,
            "cat_label": CAT_META[info["cat"]][0],
            "shelf_txt": (
                f"{info['shelf_life_months'] // 12}年" if (info["has_expiry"] and info["shelf_life_months"] and info["shelf_life_months"] % 12 == 0)
                else (f"{info['shelf_life_months']}ヶ月" if (info["has_expiry"] and info["shelf_life_months"]) else "期限なし")
            ),
        })

    pack_cost = int(set_obj.get("pack_cost", 0) or 0)
    labor_cost = int(set_obj.get("labor_cost", 0) or 0)
    raw_ship_cost = int(set_obj.get("ship_cost", 0) or 0)
    shipping_included = bool(set_obj.get("shipping_included", True))
    ship_cost = raw_ship_cost if shipping_included else 0
    overhead_cost = pack_cost + labor_cost + ship_cost
    total_cost = goods_cost + overhead_cost

    # 諸掛（包材・工賃・送料）の売価計算（実費そのまま vs 目標粗利率を乗せる）
    overhead_markup = bool(set_obj.get("overhead_markup", False))
    if overhead_markup and overhead_cost > 0:
        safe_mgn = min(max(float(target_margin), 0.0), 85.0) / 100.0
        overhead_sell = int(round((overhead_cost / (1.0 - safe_mgn)) / 10.0) * 10)
    else:
        overhead_sell = overhead_cost

    company_stacked_price = goods_sell_total + overhead_sell
    price_mode = set_obj.get("price_mode", "company_stack")
    price_adjust = int(set_obj.get("price_adjust", 0) or 0)

    if price_mode == "company_stack":
        price = max(0, company_stacked_price + price_adjust)
    else:
        price = int(set_obj.get("price", 0) or 0)

    diff_vs_company_stack = price - company_stacked_price
    profit = price - total_cost
    margin_pct = round(profit / price * 100.0, 1) if price > 0 else 0.0

    # 希望セット数での受注合計
    order_sales_total = price * order_qty
    order_profit_total = profit * order_qty

    # 最短保存目安（将来の防災サブスク交換サイクル基準）
    if expiry_months_list:
        expiry_months_list.sort(key=lambda x: x[0])
        min_m, min_nm = expiry_months_list[0]
        min_shelf_txt = f"最短 {min_m // 12}年（{min_nm}）" if min_m % 12 == 0 else f"最短 {min_m}ヶ月（{min_nm}）"
        min_shelf_short = f"最短 {min_m // 12}年保存" if min_m % 12 == 0 else f"最短 {min_m}ヶ月"
    else:
        min_shelf_txt = "期限管理対象なし（長期雑貨のみ）"
        min_shelf_short = "期限対象なし"

    # 軽減税率（一体資産）の簡易判定目安
    has_food = food_cost > 0
    food_ratio = (food_cost / goods_cost * 100.0) if goods_cost > 0 else 0.0
    if not has_food:
        tax_note = "標準税率 10%（雑貨のみ）"
    elif price <= 10000 and food_ratio >= 66.7:
        tax_note = f"軽減税率 8%対象目安（食品原価比率 {food_ratio:.0f}% ≧ 2/3）"
    else:
        tax_note = f"標準税率 10%目安（食品混在・食品原価比率 {food_ratio:.0f}% ＜ 2/3）"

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
        "profit": profit,
        "margin_pct": margin_pct,
        "order_qty": order_qty,
        "order_sales_total": order_sales_total,
        "order_profit_total": order_profit_total,
        "shortages": shortages,
        "temp_item_names": temp_item_names,
        "has_stock_managed_items": (max_buildable is not None),
        "covered_cats": covered_cats,
        "min_shelf_txt": min_shelf_txt,
        "min_shelf_short": min_shelf_short,
        "max_buildable": 0 if max_buildable is None else max_buildable,
        "bottleneck_item": bottleneck_item or ("仮アイテムのみ（別途手配）" if temp_item_names else "-"),
        "has_food": has_food,
        "tax_note": tax_note,
    }


def build_client_proposal_excel_bytes(set_obj, metrics, company_obj):
    """社外提出用 1枚企画提案書Excel（原価・粗利・個別単価を完全カット）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OEMセット企画提案書"

    f_title = Font(name="Yu Gothic", size=16, bold=True, color="FFFFFF")
    f_sec = Font(name="Yu Gothic", size=11, bold=True, color="0F172A")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=14, bold=True, color="15803D")

    fill_navy = PatternFill("solid", fgColor="1E3A8A")
    fill_sub = PatternFill("solid", fgColor="EFF6FF")
    fill_hdr = PatternFill("solid", fgColor="E2E8F0")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:F1")
    comp_prefix = f"{company_obj['name']} 様向け " if company_obj["id"] != "STD" else ""
    ws["A1"] = f"{comp_prefix}オリジナル防災セット ご企画提案書（{set_obj['name']}）"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_navy
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ship_lbl = "送料込" if set_obj.get("shipping_included", True) else "送料別"
    ws["A3"] = "ご提供下代（セット一式・税別）"
    ws["A3"].font = f_sec
    ws["A3"].fill = fill_sub
    ws.merge_cells("A3:B3")
    ws["C3"] = f"¥{metrics['price']:,} （{ship_lbl}）"
    ws["C3"].font = f_price
    ws.merge_cells("C3:D3")
    ws["E3"] = "作成日"
    ws["E3"].font = f_hdr
    ws["F3"] = datetime.now().strftime("%Y/%m/%d")
    ws["F3"].font = f_body

    ws["A4"] = "包材・パッケージ"
    ws["A4"].font = f_hdr
    ws["B4"] = set_obj.get("pack_name", "")
    ws["B4"].font = f_body
    ws["C4"] = "セット構成"
    ws["C4"].font = f_hdr
    ws["D4"] = f"全 {metrics['item_kinds']}種 / {metrics['total_pcs']}点（包材別）"
    ws["D4"].font = f_body
    ws["E4"] = "保存目安"
    ws["E4"].font = f_hdr
    ws["F4"] = metrics["min_shelf_short"]
    ws["F4"].font = f_body

    ws["A5"] = "ご想定数量・合計"
    ws["A5"].font = f_hdr
    ws["B5"] = f"{metrics['order_qty']:,} セット（合計 ¥{metrics['order_sales_total']:,}・税別）"
    ws["B5"].font = f_body
    ws.merge_cells("B5:D5")
    ws["E5"] = "おすすめ用途"
    ws["E5"].font = f_hdr
    ws["F5"] = " ／ ".join(set_obj.get("tags", [])) or "汎用防災セット"
    ws["F5"].font = f_body

    headers = ["No.", "カテゴリ", "商品名", "数量", "特徴・ポイント", "保存目安"]
    r_hdr = 7
    for c_i, h in enumerate(headers, 1):
        cell = ws.cell(row=r_hdr, column=c_i, value=h)
        cell.font = f_hdr
        cell.fill = fill_hdr
        cell.border = bd
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for idx, it in enumerate(metrics["items_detail"], 1):
        rr = r_hdr + idx
        vals = [idx, it["cat_label"], it["name"], it["qty"], it["note"], it["shelf_txt"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c_i, value=v)
            cell.font = f_body
            cell.border = bd
            cell.alignment = Alignment(
                horizontal="center" if c_i in (1, 2, 4, 6) else "left",
                vertical="center",
            )

    for col_l, w in [("A", 6), ("B", 16), ("C", 34), ("D", 8), ("E", 34), ("F", 14)]:
        ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def render_balance_icons_html(covered_cats):
    pills = []
    for k, lbl, bg, tx, bd in CATEGORIES:
        if k in covered_cats:
            pills.append(
                f'<span style="background:{bg}; color:{tx}; border:1px solid {bd}; '
                f'padding:3px 9px; border-radius:999px; font-size:12px; font-weight:800; white-space:nowrap;">'
                f'{_html.escape(lbl)} ✓</span>'
            )
        else:
            pills.append(
                f'<span style="background:#f1f5f9; color:#94a3b8; border:1px dashed #cbd5e1; '
                f'padding:3px 9px; border-radius:999px; font-size:12px; font-weight:600; white-space:nowrap;">'
                f'{_html.escape(lbl)} 未収録</span>'
            )
    return '<div style="display:flex; flex-wrap:wrap; gap:6px; margin:6px 0;">' + "".join(pills) + "</div>"


# ==========================================================
# 3. セッション初期化（★起動時は必ず「お客様画面」＝フェイルセーフ）
# ==========================================================
if "oem_sets" not in st.session_state:
    st.session_state["oem_sets"] = [
        {**s, "tags": list(s["tags"]), "items": [dict(x) for x in s["items"]]}
        for s in DEFAULT_PRESET_SETS
    ]
if "oem_custom_catalog" not in st.session_state:
    st.session_state["oem_custom_catalog"] = []
if "oem_active_id" not in st.session_state:
    st.session_state["oem_active_id"] = "SET-4000"
if "oem_internal_mode" not in st.session_state:
    st.session_state["oem_internal_mode"] = False  # 初期は必ずお客様画面！
if "oem_company_id" not in st.session_state:
    st.session_state["oem_company_id"] = "COMP-A"
if "oem_target_mgn" not in st.session_state:
    st.session_state["oem_target_mgn"] = 30
if "oem_order_qty" not in st.session_state:
    st.session_state["oem_order_qty"] = 100


def _get_active_set():
    for s in st.session_state["oem_sets"]:
        if s["id"] == st.session_state["oem_active_id"]:
            # 古いセッション互換のデフォルト補完
            s.setdefault("price_mode", "company_stack")
            s.setdefault("price_adjust", 0)
            s.setdefault("overhead_markup", False)
            s.setdefault("shipping_included", True)
            return s
    st.session_state["oem_active_id"] = st.session_state["oem_sets"][0]["id"]
    return st.session_state["oem_sets"][0]


def _add_sku_to_set(set_obj, sku, add_qty=1):
    add_qty = max(1, int(add_qty))
    for x in set_obj["items"]:
        if x["sku"] == sku:
            x["qty"] += add_qty
            return
    set_obj["items"].append({"sku": sku, "qty": add_qty})


def _apply_packaging_preset(set_id, pack_name, pack_cost):
    """包材プリセットボタン用コールバック（ウィジェット描画前に安全更新）"""
    for s in st.session_state["oem_sets"]:
        if s["id"] == set_id:
            s["pack_name"] = pack_name
            s["pack_cost"] = int(pack_cost)
            break
    st.session_state[f"ed_pack_{set_id}"] = int(pack_cost)


def _apply_company_stack_to_budget(set_id, stacked_price):
    """会社単価合計を予算欄へ反映するコールバック"""
    for s in st.session_state["oem_sets"]:
        if s["id"] == set_id:
            s["price"] = int(stacked_price)
            break
    st.session_state[f"ed_price_{set_id}"] = int(stacked_price)


# ==========================================================
# 4. 上部コントロール帯（会社選択・用途・モード切替・スマホ幅）
# ==========================================================
is_internal = bool(st.session_state["oem_internal_mode"])
catalog_all = get_all_catalog()
catalog_map = get_catalog_map()

st.markdown(
    """
    <style>
        .block-container { padding-top: 0.9rem !important; }
        input, select, textarea { font-size: 16px !important; }
        /* 最内側の「－1 / 個数 / ＋1 / 削除」ブロックのみ横1行固定（外側の2列には当てない） */
        [data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker):not(:has([data-testid="stHorizontalBlock"])) {
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            align-items: center !important;
            gap: 6px !important;
        }
        [data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker):not(:has([data-testid="stHorizontalBlock"])) > [data-testid="stColumn"] {
            min-width: 0 !important;
            flex: 1 1 0% !important;
        }
        .mob-keep-row-marker { display: none; }
    </style>
    """,
    unsafe_allow_html=True,
)

if is_internal:
    hdr_bg = "linear-gradient(90deg, #7c2d12, #c2410c)"
    hdr_txt = "🔒 社内・裏採算＆パズル組み替えモード（原価・会社別単価・粗利表示中）"
else:
    hdr_bg = "linear-gradient(90deg, #065f46, #0f766e)"
    hdr_txt = "🕶️ お客様ご提案モード（原価・粗利・個別単価は完全非表示）"

st.markdown(
    f'<div style="background:{hdr_bg}; color:#ffffff; padding:10px 14px; border-radius:10px; '
    f'font-size:15px; font-weight:800; margin-bottom:10px; display:flex; flex-wrap:wrap; '
    f'justify-content:space-between; align-items:center; gap:6px;">'
    f'<span>🧩 防災セットOEMパズル</span>'
    f'<span style="font-size:12px; background:rgba(255,255,255,0.18); padding:3px 10px; border-radius:999px;">{hdr_txt}</span>'
    f'</div>',
    unsafe_allow_html=True,
)

top_c1, top_c2, top_c3, top_c4 = st.columns([1.9, 1.2, 1.3, 0.9])
with top_c1:
    comp_ids = [c["id"] for c in DUMMY_COMPANIES]
    cur_c_idx = comp_ids.index(st.session_state["oem_company_id"]) if st.session_state["oem_company_id"] in comp_ids else 0
    comp_lbl = "🏢 見積する会社（得意先別単価を自動反映）" if is_internal else "🏢 ご提案先"
    sel_comp_id = st.selectbox(
        comp_lbl,
        comp_ids,
        index=cur_c_idx,
        format_func=lambda cid: (
            f"{COMPANY_MAP[cid]['name']}【{COMPANY_MAP[cid]['rank']}】"
            if is_internal else COMPANY_MAP[cid]["client_label"]
        ),
        key="oem_company_sel",
    )
    st.session_state["oem_company_id"] = sel_comp_id
with top_c2:
    sel_tag = st.selectbox(
        "🏷️ 用途タグ",
        ["（すべて表示）"] + USAGE_TAGS_ALL,
        key="oem_tag_filter",
    )
with top_c3:
    st.write("")
    new_internal = st.toggle(
        "🔒 裏採算＆パズル編集",
        value=is_internal,
        key="oem_internal_toggle",
        help="商談中にお客様へ画面を見せる時はOFF（緑帯）のままお使いください。",
    )
    if new_internal != is_internal:
        st.session_state["oem_internal_mode"] = new_internal
        st.rerun()
with top_c4:
    st.write("")
    mob_preview = st.toggle("📱 スマホ幅", value=False, key="oem_mob_preview")

active_company = COMPANY_MAP[st.session_state["oem_company_id"]]
target_margin_cur = int(st.session_state.get("oem_target_mgn", 30))
order_qty_cur = int(st.session_state.get("oem_order_qty", 100))

filtered_sets = [
    s for s in st.session_state["oem_sets"]
    if sel_tag == "（すべて表示）" or sel_tag in s.get("tags", [])
]
if not filtered_sets:
    filtered_sets = st.session_state["oem_sets"]

# セット切替ワンタップボタン（各セット固有の価格モード・調整額で表示）
btn_cols = st.columns(min(len(filtered_sets), 4))
for idx_s, s_obj in enumerate(filtered_sets):
    with btn_cols[idx_s % len(btn_cols)]:
        is_cur = (s_obj["id"] == st.session_state["oem_active_id"])
        pm_btn = calc_set_metrics(s_obj, active_company, catalog_map, target_margin=target_margin_cur, order_qty=order_qty_cur)
        if st.button(
            f"{'▶ ' if is_cur else '📦 '}¥{pm_btn['price']:,}｜{s_obj['name'].replace('防災 ', '')[:13]}",
            key=f"sel_set_btn_{s_obj['id']}",
            type="primary" if is_cur else "secondary",
            use_container_width=True,
        ):
            st.session_state["oem_active_id"] = s_obj["id"]
            st.rerun()

active_set = _get_active_set()
m = calc_set_metrics(active_set, active_company, catalog_map, target_margin=target_margin_cur, order_qty=order_qty_cur)

wrap = st.columns([1, 1.35, 1])[1] if mob_preview else st.container()

with wrap:
    # ==========================================================
    # 5A. お客様ご提案モード（初期表示・原価ゼロ・個別単価なし）
    # ==========================================================
    if not is_internal:
        t_single, t_comp = st.tabs(["🎁 ご提案セット詳細", "⚖️ 松竹梅 差分比較"])

        with t_single:
            ship_badge = "送料込" if active_set.get("shipping_included", True) else "送料別"
            comp_line = (
                f'<div style="font-size:12px; font-weight:800; color:#0f766e; margin-bottom:2px;">🏢 {_html.escape(active_company["name"])} 様 ご提案</div>'
                if active_company["id"] != "STD" else ""
            )
            tags_html = "".join(
                f'<span style="background:#eff6ff; color:#1d4ed8; border:1px solid #bfdbfe; '
                f'padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; margin-right:4px;">#{_html.escape(t)}</span>'
                for t in active_set.get("tags", [])
            )
            qty_subline = (
                f'<div style="font-size:11.5px; color:#065f46; font-weight:700; margin-top:2px;">'
                f'{m["order_qty"]:,}セット時 合計 ¥{m["order_sales_total"]:,}（税別）</div>'
                if m["order_qty"] > 1 else ""
            )
            hero = "".join([
                '<div style="background:#ffffff; border:2px solid #0f766e; border-radius:12px; padding:14px 16px; margin-bottom:10px; box-shadow:0 2px 6px rgba(15,23,42,0.07);">',
                '<div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">',
                '<div>',
                comp_line,
                f'<div style="font-size:18px; font-weight:900; color:#0f172a;">🎁 {_html.escape(active_set["name"])}</div>',
                f'<div style="margin-top:4px;">{tags_html}</div>',
                '</div>',
                '<div style="text-align:right; background:#ecfdf5; border:1px solid #6ee7b7; border-radius:10px; padding:7px 14px;">',
                f'<div style="font-size:11px; color:#065f46; font-weight:700;">ご提供下代（セット一式・税別・{ship_badge}）</div>',
                f'<div style="font-size:24px; font-weight:900; color:#047857;">¥{m["price"]:,}</div>',
                qty_subline,
                '</div>',
                '</div>',
                f'<div style="margin-top:8px; font-size:12.5px; color:#334155;">'
                f'📦 <b>包材：</b>{_html.escape(active_set.get("pack_name", ""))} ｜ '
                f'<b>構成：</b>全 <b>{m["item_kinds"]}種（{m["total_pcs"]}点）</b> ｜ '
                f'<b>⏳ 保存目安：</b>{_html.escape(m["min_shelf_short"])}'
                f'</div>',
                f'<div style="margin-top:4px; font-size:12px; color:#64748b;">{_html.escape(active_set.get("memo", ""))}</div>',
                '<div style="margin-top:8px; font-size:11.5px; font-weight:800; color:#334155;">防災バランス（5カテゴリ）</div>',
                render_balance_icons_html(m["covered_cats"]),
                '</div>',
            ])
            st.markdown(hero, unsafe_allow_html=True)

            # 構成品テーブル（個別単価・原価は一切出さない）
            disp_rows = [
                {
                    "No.": i,
                    "カテゴリ": it["cat_label"],
                    "商品名": it["name"],
                    "数量": it["qty"],
                    "特徴・ポイント": it["note"],
                    "保存目安": it["shelf_txt"],
                }
                for i, it in enumerate(m["items_detail"], 1)
            ]
            st.dataframe(pd.DataFrame(disp_rows), use_container_width=True, hide_index=True)

            # 1クリック社外提案書Excel（お客様画面は社内用語を一切出さない）
            st.download_button(
                "📥 企画提案書Excelを保存",
                data=build_client_proposal_excel_bytes(active_set, m, active_company),
                file_name=f"OEM提案書_{active_set['name']}_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )

        with t_comp:
            st.caption("保存済みセットを2〜3案並べて、価格と中身の差分を一目で比較できます（同じ価格帯のA案・B案比較にも対応）。")
            all_names = {
                s["id"]: f"¥{calc_set_metrics(s, active_company, catalog_map, target_margin=target_margin_cur, order_qty=order_qty_cur)['price']:,}｜{s['name']}"
                for s in st.session_state["oem_sets"]
            }
            def_ids = [s["id"] for s in st.session_state["oem_sets"][:3]]
            pick_ids = st.multiselect(
                "比較するセットを選択（2〜3案推奨）",
                list(all_names.keys()),
                default=def_ids,
                format_func=lambda sid: all_names[sid],
                key="oem_compare_ids",
            )
            picked = [s for s in st.session_state["oem_sets"] if s["id"] in pick_ids]
            if len(picked) >= 2:
                ccols = st.columns(len(picked))
                p_metrics = []
                col_labels = []
                used_col_labels = set()
                for idx_p, ps in enumerate(picked):
                    pm = calc_set_metrics(ps, active_company, catalog_map, target_margin=target_margin_cur, order_qty=order_qty_cur)
                    p_metrics.append((ps, pm))
                    base_col_lbl = f"{ps['name'].replace('防災 ', '')[:9]} (¥{pm['price']:,})"
                    col_lbl = base_col_lbl if base_col_lbl not in used_col_labels else f"{base_col_lbl} #{idx_p + 1}"
                    used_col_labels.add(col_lbl)
                    col_labels.append(col_lbl)
                    ps_ship = "送料込" if ps.get("shipping_included", True) else "送料別"
                    with ccols[idx_p]:
                        st.markdown(
                            f'<div style="background:#ffffff; border:2px solid {"#2563eb" if idx_p == 1 else "#cbd5e1"}; '
                            f'border-radius:10px; padding:10px 12px; margin-bottom:8px;">'
                            f'<div style="font-size:13px; font-weight:800; color:#0f172a;">{_html.escape(ps["name"])}</div>'
                            f'<div style="font-size:22px; font-weight:900; color:#047857; margin:4px 0;">¥{pm["price"]:,} <span style="font-size:11px; color:#065f46;">({ps_ship})</span></div>'
                            f'<div style="font-size:11.5px; color:#475569;">全{pm["item_kinds"]}種({pm["total_pcs"]}点) ／ {_html.escape(ps["pack_name"])}</div>'
                            f'<div style="font-size:11.5px; color:#475569;">⏳ {_html.escape(pm["min_shelf_short"])}</div>'
                            f'{render_balance_icons_html(pm["covered_cats"])}'
                            f'</div>',
                            unsafe_allow_html=True,
                        )
                all_used_skus = []
                for ps, _ in p_metrics:
                    for it in ps["items"]:
                        if it["sku"] not in all_used_skus:
                            all_used_skus.append(it["sku"])
                diff_rows = []
                for sk in all_used_skus:
                    cinfo = catalog_map.get(sk)
                    if not cinfo:
                        continue
                    row_d = {"カテゴリ": CAT_META[cinfo["cat"]][0], "商品名": cinfo["name"]}
                    for (ps, _pm), clbl in zip(p_metrics, col_labels):
                        hit_q = sum(x["qty"] for x in ps["items"] if x["sku"] == sk)
                        row_d[clbl] = f"◎ ({hit_q})" if hit_q > 0 else "—"
                    diff_rows.append(row_d)
                st.markdown("###### 🔍 構成品の差分比較（どの案で何が追加されるか）")
                st.dataframe(pd.DataFrame(diff_rows), use_container_width=True, hide_index=True)
            else:
                st.info("比較したいセットを2つ以上選んでください。")

    # ==========================================================
    # 5B. 社内・裏採算＆パズル組み替えモード
    # ==========================================================
    else:
        st.info(
            f"🏢 **選択中の見積先：{active_company['name']}**（{active_company['rank']}）｜ {active_company['memo']}"
        )

        # 販売価格の決め方 ＋ 諸掛（包材・工賃・送料）の利益乗せ2択 ＋ 希望セット数
        pm_c1, pm_c2, pm_c3 = st.columns([1.85, 1.25, 0.9])
        with pm_c1:
            pm_choice = st.radio(
                "💴 セット販売金額（ご提供下代）の決め方",
                ["company_stack", "fixed_budget"],
                index=0 if active_set.get("price_mode", "company_stack") == "company_stack" else 1,
                format_func=lambda v: (
                    "🏢 選択会社の単価から自動算出"
                    if v == "company_stack"
                    else "🎯 先方予算に固定（逆算）"
                ),
                horizontal=True,
                key=f"oem_pm_radio_{active_set['id']}",
            )
            if pm_choice != active_set.get("price_mode"):
                active_set["price_mode"] = pm_choice
                st.rerun()
        with pm_c2:
            if pm_choice == "company_stack":
                oh_mk = st.toggle(
                    "📈 諸掛（包材・工賃・送料）にも利益を乗せる",
                    value=bool(active_set.get("overhead_markup", False)),
                    key=f"oem_oh_mk_{active_set['id']}",
                    help="OFF＝諸掛は実費加算／ON＝諸掛にも目標粗利率を乗せて売価算出（粗利率の目減り防止）",
                )
                if oh_mk != bool(active_set.get("overhead_markup", False)):
                    active_set["overhead_markup"] = oh_mk
                    st.rerun()
            else:
                st.write("")
                st.button(
                    f"🔄 会社単価合計（¥{m['company_stacked_price']:,}）を予算へ反映",
                    key=f"apply_comp_stack_btn_{active_set['id']}",
                    on_click=_apply_company_stack_to_budget,
                    args=(active_set["id"], int(m["company_stacked_price"])),
                    use_container_width=True,
                )
        with pm_c3:
            new_oqty = st.number_input(
                "📦 希望セット数",
                min_value=1,
                max_value=100000,
                value=int(st.session_state.get("oem_order_qty", 100)),
                step=10,
                key="oem_order_qty_input",
                help="受注予定セット数を入れると、受注合計売上・粗利・現在庫での過不足が即算出されます。",
            )
            st.session_state["oem_order_qty"] = int(new_oqty)

        # 価格/調整額・目標粗利率・包材・工賃・送料・送料込切替の編集
        ed1, ed2, ed3, ed4, ed5, ed6 = st.columns([1.15, 0.85, 0.9, 0.9, 0.9, 0.95])
        with ed1:
            if pm_choice == "company_stack":
                adj_v = st.number_input(
                    "± 値引/調整額(円)",
                    min_value=-10000,
                    max_value=10000,
                    value=int(active_set.get("price_adjust", 0)),
                    step=50,
                    key=f"ed_price_adjust_{active_set['id']}",
                    help="セット割引や端数丸め（例：-200）。このセット固有の設定として保持されます。",
                )
                active_set["price_adjust"] = int(adj_v)
            else:
                new_price = st.number_input(
                    "💴 ご提供下代(円)",
                    min_value=500,
                    max_value=50000,
                    value=int(active_set["price"]),
                    step=100,
                    key=f"ed_price_{active_set['id']}",
                )
                active_set["price"] = int(new_price)
        with ed2:
            target_margin = st.number_input(
                "🎯 目標粗利(%)",
                min_value=5,
                max_value=70,
                value=int(st.session_state.get("oem_target_mgn", 30)),
                step=5,
                key="ed_target_mgn_input",
            )
            st.session_state["oem_target_mgn"] = int(target_margin)
        with ed3:
            new_pack = st.number_input("📦 包材代(円)", min_value=0, max_value=5000, value=int(active_set["pack_cost"]), step=10, key=f"ed_pack_{active_set['id']}")
            active_set["pack_cost"] = int(new_pack)
        with ed4:
            new_labor = st.number_input("🔧 組込工賃(円)", min_value=0, max_value=3000, value=int(active_set["labor_cost"]), step=10, key=f"ed_labor_{active_set['id']}")
            active_set["labor_cost"] = int(new_labor)
        with ed5:
            is_ship_inc_now = bool(st.session_state.get(f"ed_ship_inc_{active_set['id']}", active_set.get("shipping_included", True)))
            new_ship = st.number_input(
                "🚚 送料(円)" if is_ship_inc_now else "🚚 送料(除外中)",
                min_value=0,
                max_value=3000,
                value=int(active_set["ship_cost"]),
                step=50,
                disabled=not is_ship_inc_now,
                key=f"ed_ship_{active_set['id']}",
                help="「送料込で提案」をOFFにすると、送料は原価・販売金額の計算から除外されます。",
            )
            active_set["ship_cost"] = int(new_ship)
        with ed6:
            st.write("")
            ship_inc = st.checkbox(
                "送料込で提案",
                value=bool(active_set.get("shipping_included", True)),
                key=f"ed_ship_inc_{active_set['id']}",
                help="OFFにするとお客様画面・提案書Excelが「送料別」になり、送料を金額計算から除外します。",
            )
            active_set["shipping_included"] = bool(ship_inc)

        # 包材ワンクリック切替（on_clickコールバックで安全更新・例外防止）
        pk_cols = st.columns(len(PACKAGING_PRESETS))
        for p_idx, (pk_nm, pk_c) in enumerate(PACKAGING_PRESETS):
            with pk_cols[p_idx]:
                st.button(
                    f"📦 {pk_nm[:8]} (¥{pk_c})",
                    key=f"pk_btn_{active_set['id']}_{p_idx}",
                    on_click=_apply_packaging_preset,
                    args=(active_set["id"], pk_nm, pk_c),
                    use_container_width=True,
                )

        # 再計算して採算KPI 4カード ＋ 希望セット数・在庫過不足バーを表示
        m = calc_set_metrics(
            active_set,
            active_company,
            catalog_map,
            target_margin=int(st.session_state["oem_target_mgn"]),
            order_qty=int(st.session_state["oem_order_qty"]),
        )
        t_mgn = int(st.session_state["oem_target_mgn"])
        allowed_total_cost = int(round(m["price"] * (1.0 - t_mgn / 100.0)))
        remain_cost_budget = allowed_total_cost - m["total_cost"]
        mgn_ok = m["margin_pct"] >= t_mgn
        mgn_col = "#15803d" if mgn_ok else "#dc2626"
        mgn_bg = "#f0fdf4" if mgn_ok else "#fef2f2"
        mgn_bd = "#86efac" if mgn_ok else "#fca5a5"

        oh_mode_lbl = f"諸掛利益乗せ ¥{m['overhead_sell']:,}" if m["overhead_markup"] else f"諸掛実費 ¥{m['overhead_sell']:,}"
        if m["diff_vs_company_stack"] != 0:
            sign = "+" if m["diff_vs_company_stack"] > 0 else "▲"
            diff_txt = f"会社積上 ¥{m['company_stacked_price']:,} に対し {sign}¥{abs(m['diff_vs_company_stack']):,}（{oh_mode_lbl}）"
        else:
            diff_txt = f"商品売価 ¥{m['goods_sell_total']:,} ＋ {oh_mode_lbl}"

        kpi_html = "".join([
            '<div style="display:flex; flex-wrap:wrap; gap:8px; margin:10px 0 6px 0;">',
            '<div style="flex:1; min-width:170px; background:#f0f9ff; border:2px solid #7dd3fc; border-radius:8px; padding:9px 11px;">',
            f'<div style="font-size:11px; color:#0369a1; font-weight:800;">💴 {_html.escape(active_company["name"][:12])} 向け販売金額</div>',
            f'<div style="font-size:22px; font-weight:900; color:#0c4a6e;">¥{m["price"]:,} <span style="font-size:11px;">({"送料込" if active_set["shipping_included"] else "送料別"})</span></div>',
            f'<div style="font-size:11px; color:#0369a1;">{diff_txt}</div>',
            '</div>',
            f'<div style="flex:1; min-width:170px; background:{mgn_bg}; border:2px solid {mgn_bd}; border-radius:8px; padding:9px 11px;">',
            f'<div style="font-size:11px; color:{mgn_col}; font-weight:800;">📈 1セット粗利 ／ 粗利率（目標{t_mgn}%）</div>',
            f'<div style="font-size:22px; font-weight:900; color:{mgn_col};">¥{m["profit"]:,}（{m["margin_pct"]:.1f}%）</div>',
            f'<div style="font-size:11px; color:{mgn_col}; font-weight:700;">{"✅ あと ¥" + f"{remain_cost_budget:,}" + " 分の原価を追加可能" if remain_cost_budget >= 0 else "🚨 目標粗利まで原価 ¥" + f"{abs(remain_cost_budget):,}" + " オーバー"}</div>',
            '</div>',
            '<div style="flex:1; min-width:160px; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:9px 11px;">',
            '<div style="font-size:11px; color:#475569; font-weight:700;">💰 1セット総原価（内訳）</div>',
            f'<div style="font-size:20px; font-weight:900; color:#0f172a;">¥{m["total_cost"]:,}</div>',
            f'<div style="font-size:11px; color:#64748b;">商品¥{m["goods_cost"]:,}＋包材¥{m["pack_cost"]:,}＋工賃¥{m["labor_cost"]:,}＋{"送料¥" + format(m["ship_cost"], ",") if m["shipping_included"] else "送料¥0(送料別)"}</div>',
            '</div>',
            '<div style="flex:1; min-width:160px; background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:9px 11px;">',
            '<div style="font-size:11px; color:#92400e; font-weight:700;">⏳ 保存目安 ＆ 軽減税率目安</div>',
            f'<div style="font-size:14px; font-weight:800; color:#92400e; margin-top:2px;">{_html.escape(m["min_shelf_short"])}</div>',
            f'<div style="font-size:10.5px; color:#92400e; margin-top:2px;">{_html.escape(m["tax_note"])}</div>',
            '</div>',
            '</div>',
        ])
        st.markdown(kpi_html, unsafe_allow_html=True)

        # 希望セット数での「受注合計売上・総粗利・在庫過不足」1行サマリーバー
        if not m["items_detail"]:
            st_bg, st_bd, st_col = "#f8fafc", "#cbd5e1", "#475569"
            inv_msg = "ℹ️ セットに商品がまだ入っていません（下のカタログから追加してください）"
        elif not m["has_stock_managed_items"]:
            st_bg, st_bd, st_col = "#f5f3ff", "#c4b5fd", "#6d28d9"
            inv_msg = f"📝 仮アイテムのみで構成中（{len(m['temp_item_names'])}品すべて別途手配）"
        elif m["shortages"]:
            st_bg, st_bd, st_col = "#fef2f2", "#fca5a5", "#b91c1c"
            short_txt = " ／ ".join(f"{x['name'][:10]}(不足{x['short']:,}個)" for x in m["shortages"][:3])
            if len(m["shortages"]) > 3:
                short_txt += f" ほか{len(m['shortages']) - 3}品"
            inv_msg = f"🚨 {m['order_qty']:,}セットに対し在庫不足（最大即納 {m['max_buildable']:,}セット）→ 要手配：{short_txt}"
            if m["temp_item_names"]:
                inv_msg += f" ※仮アイテム{len(m['temp_item_names'])}品は別途手配"
        else:
            st_bg, st_bd, st_col = "#eff6ff", "#93c5fd", "#1e40af"
            inv_msg = f"✅ {m['order_qty']:,}セット即納OK！（現在庫で最大 {m['max_buildable']:,}セット対応可／ネック：{m['bottleneck_item']}）"
            if m["temp_item_names"]:
                inv_msg += f" ※仮アイテム{len(m['temp_item_names'])}品は別途手配"

        st.markdown(
            f'<div style="background:{st_bg}; border:1.5px solid {st_bd}; border-radius:8px; padding:8px 12px; margin-bottom:8px; '
            f'display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">'
            f'<div style="font-size:13px; font-weight:900; color:#0f172a;">'
            f'📦 {m["order_qty"]:,}セット受注時：売上合計 <span style="color:#1e3a8a;">¥{m["order_sales_total"]:,}</span> ／ '
            f'粗利合計 <span style="color:{mgn_col};">¥{m["order_profit_total"]:,}</span>'
            f'</div>'
            f'<div style="font-size:12px; font-weight:800; color:{st_col};">{_html.escape(inv_msg)}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )
        st.markdown(render_balance_icons_html(m["covered_cats"]), unsafe_allow_html=True)

        # 現在の構成品（スマホでも「－1 / 個数 / ＋1 / 削除」が横1行で崩れないレイアウト）
        st.markdown("##### 🧩 現在のセット中身（数量の －1 ／ ＋1 ・会社別単価＆粗利）")
        if not active_set["items"]:
            st.info("まだ商品が入っていません。下のプルダウンまたは一覧から追加してください。")
        else:
            for idx_i, row_it in enumerate(list(active_set["items"])):
                cinfo = catalog_map.get(row_it["sku"])
                if not cinfo:
                    continue
                qty_cur = int(row_it["qty"])
                u_sell, p_basis = get_company_unit_price(cinfo, active_company)
                sub_sell = u_sell * qty_cur
                sub_cost = cinfo["cost"] * qty_cur
                sub_prof = sub_sell - sub_cost
                if cinfo.get("is_temp"):
                    basis_badge = "<span style='background:#ede9fe; color:#6d28d9; padding:1px 5px; border-radius:4px; font-size:10.5px; font-weight:800;'>仮アイテム</span>"
                elif p_basis == "特値":
                    basis_badge = "<span style='background:#fef3c7; color:#92400e; padding:1px 5px; border-radius:4px; font-size:10.5px; font-weight:800;'>特値</span>"
                else:
                    basis_badge = f"<span style='background:#e2e8f0; color:#334155; padding:1px 5px; border-radius:4px; font-size:10.5px;'>{p_basis}</span>"

                stock_disp = "別途手配" if cinfo.get("stock") is None else f"在庫{cinfo['stock']:,}"
                prof_col = "#15803d" if sub_prof >= 0 else "#dc2626"

                outer_l, outer_r = st.columns([2.6, 1.5])
                with outer_l:
                    st.markdown(
                        f"**{CAT_META[cinfo['cat']][0]}** `{cinfo['sku']}` {cinfo['name']} {basis_badge}<br>"
                        f"<span style='color:#64748b; font-size:11.5px;'>"
                        f"原価¥{cinfo['cost']:,} → 売価<b>¥{u_sell:,}</b> ｜ "
                        f"小計 <b>¥{sub_sell:,}</b>（<span style='color:{prof_col}; font-weight:700;'>粗利¥{sub_prof:,}</span>）｜ {stock_disp}"
                        f"</span>",
                        unsafe_allow_html=True,
                    )
                with outer_r:
                    # スマホ幅（375px）でも絶対に縦積みにならない4ボタン横1行
                    b1, b2, b3, b4 = st.columns([1.0, 0.85, 1.0, 0.85])
                    with b1:
                        st.markdown('<span class="mob-keep-row-marker"></span>', unsafe_allow_html=True)
                        if st.button("－1", key=f"dec_{active_set['id']}_{idx_i}", use_container_width=True, help="個数を1減らす（1個で押すと外します）"):
                            if active_set["items"][idx_i]["qty"] > 1:
                                active_set["items"][idx_i]["qty"] -= 1
                            else:
                                active_set["items"].pop(idx_i)
                            st.rerun()
                    with b2:
                        st.markdown(f"<div style='text-align:center; padding-top:6px; font-weight:900; font-size:14px;'>{qty_cur}個</div>", unsafe_allow_html=True)
                    with b3:
                        if st.button("＋1", key=f"inc_{active_set['id']}_{idx_i}", use_container_width=True, help="個数を1増やす"):
                            active_set["items"][idx_i]["qty"] += 1
                            st.rerun()
                    with b4:
                        if st.button("🗑️", key=f"del_{active_set['id']}_{idx_i}", use_container_width=True, help="セットから削除"):
                            active_set["items"].pop(idx_i)
                            st.rerun()

        st.markdown("---")
        # ==========================================================
        # アイテム追加エリア：全商品プルダウン ＋ 仮アイテム手入力 ＋ フリー検索BOX
        # ==========================================================
        st.markdown("##### ➕ 商品を追加（全商品プルダウン ／ フリー検索BOX ／ 仮アイテム手入力）")

        dd1, dd2, dd3 = st.columns([2.6, 0.7, 0.9])
        with dd1:
            all_skus = [it["sku"] for it in catalog_all]
            sel_add_sku = st.selectbox(
                "📋 全商品プルダウン（全商品から選択・入力絞込OK）",
                all_skus,
                format_func=lambda sk: (
                    f"[{CAT_META[catalog_map[sk]['cat']][0]}] {sk}｜{catalog_map[sk]['name']} "
                    f"（売価¥{get_company_unit_price(catalog_map[sk], active_company)[0]:,} / 原価¥{catalog_map[sk]['cost']:,} / "
                    f"{'別途手配' if catalog_map[sk].get('stock') is None else '在庫' + format(catalog_map[sk]['stock'], ',')}）"
                ),
                key="oem_all_prod_dropdown",
            )
        with dd2:
            sel_add_qty = st.number_input("個数", min_value=1, max_value=50, value=1, step=1, key="oem_all_prod_qty")
        with dd3:
            st.write("")
            if st.button("➕ プルダウンから追加", type="primary", use_container_width=True, key="oem_all_prod_add_btn"):
                _add_sku_to_set(active_set, sel_add_sku, sel_add_qty)
                st.rerun()

        # 未登録「仮アイテム」1行手入力枠（新規食料品・新規仕入品の企画テスト用）
        with st.expander("✨ 仮アイテム（マスタ未登録品）を1行手入力してパズルへ混ぜる", expanded=False):
            tc1, tc2, tc3, tc4, tc5, tc6 = st.columns([1.8, 1.0, 0.8, 0.8, 0.8, 0.8])
            with tc1:
                t_name = st.text_input("仮商品名", placeholder="例：5年保存パン（缶入）", key="tmp_item_name")
            with tc2:
                t_cat = st.selectbox("カテゴリ", [k for k, *_ in CATEGORIES], format_func=lambda k: CAT_META[k][0], index=4, key="tmp_item_cat")
            with tc3:
                t_cost = st.number_input("仮原価(円)", min_value=10, max_value=20000, value=280, step=10, key="tmp_item_cost")
            with tc4:
                t_sell = st.number_input("仮売価(円)", min_value=10, max_value=30000, value=480, step=10, key="tmp_item_sell")
            with tc5:
                t_exp = st.selectbox("保存目安", [0, 36, 60, 120], index=2, format_func=lambda v: "期限なし" if v == 0 else f"{v // 12}年", key="tmp_item_exp")
            with tc6:
                t_tax = st.selectbox("税率", [8, 10], index=0, format_func=lambda v: f"{v}%", key="tmp_item_tax")
            if st.button("✨ この仮アイテムをセットへ追加", type="primary", key="tmp_item_add_btn"):
                if not t_name.strip():
                    st.warning("仮商品名を入力してください。")
                else:
                    new_sku = f"TMP-{len(st.session_state['oem_custom_catalog']) + 1:02d}"
                    st.session_state["oem_custom_catalog"].append({
                        "sku": new_sku,
                        "name": t_name.strip(),
                        "cat": t_cat,
                        "cost": int(t_cost),
                        "std_price": int(t_sell),
                        "stock": None,
                        "has_expiry": t_exp > 0,
                        "shelf_life_months": int(t_exp) if t_exp > 0 else None,
                        "tax_rate": int(t_tax),
                        "note": "企画試作・新規手配アイテム",
                        "is_temp": True,
                    })
                    _add_sku_to_set(active_set, new_sku, 1)
                    st.rerun()

        # フリー検索BOX ＆ カテゴリ絞り込み
        sf1, sf2 = st.columns([1.6, 2.2])
        with sf1:
            free_q = st.text_input(
                "🔍 フリー検索BOX（品番・商品名・特徴で絞り込み）",
                value="",
                placeholder="例：ライト、トイレ、5年、マット、DMY-FD...",
                key="oem_free_search_box",
            )
        with sf2:
            cat_filter = st.radio(
                "カテゴリ絞り込み",
                ["all"] + [k for k, *_ in CATEGORIES],
                format_func=lambda k: f"すべて({len(catalog_all)}品)" if k == "all" else CAT_META[k][0],
                horizontal=True,
                key="oem_add_cat_radio",
            )

        q_tokens = [tok.lower() for tok in free_q.replace("　", " ").split() if tok.strip()]
        in_qty_map = {x["sku"]: int(x["qty"]) for x in active_set["items"]}
        show_items = []
        for it in catalog_all:
            if cat_filter != "all" and it["cat"] != cat_filter:
                continue
            if q_tokens:
                hay = f"{it['sku']} {it['name']} {it['note']} {CAT_META[it['cat']][0]}".lower()
                if not all(tok in hay for tok in q_tokens):
                    continue
            show_items.append(it)

        st.caption(f"該当商品：{len(show_items)}件 ／ 全{len(catalog_all)}品（ボタンを押すと＋1追加されます）")
        if not show_items:
            st.warning("検索条件に一致する商品がありません。キーワードを短くするかカテゴリを「すべて」にしてください。")
        else:
            for row_s in range(0, len(show_items), 3):
                chunk = show_items[row_s:row_s + 3]
                cols = st.columns(3)
                for ci, it in enumerate(chunk):
                    with cols[ci]:
                        cur_q = in_qty_map.get(it["sku"], 0)
                        u_sell, p_basis = get_company_unit_price(it, active_company)
                        badge_q = f"✓({cur_q}) " if cur_q > 0 else "＋ "
                        lbl = f"{badge_q}{it['name'][:13]} 売¥{u_sell}/原¥{it['cost']}"
                        stock_help = "別途手配" if it.get("stock") is None else f"在庫 {it['stock']:,}"
                        if st.button(
                            lbl,
                            key=f"add_cat_{active_set['id']}_{it['sku']}",
                            type="primary" if cur_q > 0 else "secondary",
                            use_container_width=True,
                            help=f"{it['sku']} {it['name']}｜{active_company['name']}売価 ¥{u_sell:,}({p_basis}) / 原価 ¥{it['cost']:,} / 粗利 +¥{u_sell - it['cost']:,} / {stock_help}",
                        ):
                            _add_sku_to_set(active_set, it["sku"], 1)
                            st.rerun()

        # 既存見積画面へ渡す用（社内専用なので裏採算側へ配置）
        st.markdown("---")
        with st.expander("📋 既存見積画面へ渡す用（1行テキストコピー・社内用）", expanded=False):
            ship_badge_in = "送料込" if active_set.get("shipping_included", True) else "送料別"
            comp_txt = f"【{active_company['name']}】 " if active_company["id"] != "STD" else ""
            est_line = f"{comp_txt}{active_set['name']}（全{m['item_kinds']}種・{active_set.get('pack_name', '')}） {m['order_qty']}セット @¥{m['price']:,}（{ship_badge_in}）"
            st.code(est_line, language="text")

        # 新しい定番セットとして保存（価格モード・値引調整・諸掛設定・送料込設定もそのまま保存）
        with st.expander("💾 この構成を新しい定番セットとして保存（例：4,000円B案）", expanded=False):
            sc1, sc2, sc3 = st.columns([2.0, 1.5, 1.0])
            with sc1:
                save_nm = st.text_input("新しいセット名", value=f"防災 {m['price']:,}円 カスタム案", key=f"oem_new_save_name_{active_set['id']}_{m['price']}")
            with sc2:
                save_tags = st.multiselect("用途タグ", USAGE_TAGS_ALL, default=active_set.get("tags", ["在宅用"]), key="oem_new_save_tags")
            with sc3:
                st.write("")
                if st.button("💾 定番へ追加保存", type="primary", use_container_width=True, key="oem_save_new_btn"):
                    new_id = f"SET-CUSTOM-{len(st.session_state['oem_sets']) + 1}"
                    st.session_state["oem_sets"].append({
                        "id": new_id,
                        "name": save_nm.strip() or f"防災 {m['price']:,}円セット",
                        "tags": save_tags or ["在宅用"],
                        "price": int(m["price"]),
                        "price_mode": active_set.get("price_mode", "company_stack"),
                        "price_adjust": int(active_set.get("price_adjust", 0)),
                        "overhead_markup": bool(active_set.get("overhead_markup", False)),
                        "shipping_included": bool(active_set.get("shipping_included", True)),
                        "pack_name": active_set.get("pack_name", "A4ファイル型 備蓄BOX"),
                        "pack_cost": int(active_set["pack_cost"]),
                        "labor_cost": int(active_set["labor_cost"]),
                        "ship_cost": int(active_set["ship_cost"]),
                        "memo": f"{active_company['name']} ベースで保存した社内定番セット",
                        "items": [dict(x) for x in active_set["items"]],
                    })
                    st.session_state["oem_active_id"] = new_id
                    st.success(f"✅ 「{save_nm}」を定番セットへ追加しました！値引調整や諸掛設定も保持されます。")
                    st.rerun()
