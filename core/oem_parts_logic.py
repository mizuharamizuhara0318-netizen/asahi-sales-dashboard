# -*- coding: utf-8 -*-
"""
社内OEM 部材組み合わせ（BOM試算）純粋ロジック ＆ ダミー部材マスター
- 防災トイレ（凝固剤A/B × 処理袋A/B × 防臭袋 × 化粧箱 × 取説 × 工賃）などの
  部材レベル原価積み上げ・A/B差し替え差額試算・複数案横並び比較を提供する。
- 部材マスタの実データが無い段階でも即テストできるよう、リアルなダミー部材20種と
  初期3案（高品質50回分 / コスパ50回分 / 法人100回分）を標準搭載。
- Streamlit UI依存なしの純粋関数設計。
"""
from __future__ import annotations

from datetime import datetime
import io
import math

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


PART_CATEGORIES = [
    ("coagulant", "🧪 凝固剤", "#e0f2fe", "#075985", "#7dd3fc"),
    ("bag", "🛍️ 処理袋", "#f3e8ff", "#6b21a8", "#d8b4fe"),
    ("odor_bag", "🛡️ 防臭袋・付属", "#dcfce7", "#166534", "#86efac"),
    ("box", "📦 化粧箱・パッケージ", "#fef3c7", "#92400e", "#fcd34d"),
    ("print", "📄 取説・ラベル", "#fce7f3", "#9d174d", "#f9a8d4"),
    ("labor", "🔧 加工・封入工賃", "#ffedd5", "#9a3412", "#fdba74"),
    ("logistics", "🚚 物流・外装費", "#f1f5f9", "#334155", "#cbd5e1"),
]
PART_CAT_META = {k: (lbl, bg, tx, bd) for k, lbl, bg, tx, bd in PART_CATEGORIES}

SCALE_MODE_LABELS = {
    "per_use": "回数連動（×回数）",
    "per_10_uses": "10回ごと（回数÷10）",
    "fixed": "1商品固定（×1）",
}


# ==========================================================
# 1. ダミー部材マスター（防災トイレ中心・20部材）
# ==========================================================
DEFAULT_DUMMY_PARTS = [
    # 🧪 凝固剤
    {"id": "PT-COAG-A", "cat": "coagulant", "name": "凝固剤A（国産・抗菌消臭10年保存 7g）", "unit_cost": 18.0, "unit": "包", "scale_mode": "per_use", "spec": "抗菌消臭・10年保存・アルミ個包装", "supplier": "ダミー化成A"},
    {"id": "PT-COAG-B", "cat": "coagulant", "name": "凝固剤B（標準高吸収タイプ 7g）", "unit_cost": 12.0, "unit": "包", "scale_mode": "per_use", "spec": "標準吸水・コスパ重視", "supplier": "ダミー資材B"},
    {"id": "PT-COAG-C", "cat": "coagulant", "name": "凝固剤C（大容量10g・W抗菌プレミアム）", "unit_cost": 24.0, "unit": "包", "scale_mode": "per_use", "spec": "10g増量・15年保存・W抗菌消臭", "supplier": "ダミー化成A"},
    # 🛍️ 処理袋
    {"id": "PT-BAG-A", "cat": "bag", "name": "処理袋A（厚手黒0.03mm・透けない）", "unit_cost": 14.0, "unit": "枚", "scale_mode": "per_use", "spec": "650×500mm・厚手黒0.03mm", "supplier": "ダミーポリA"},
    {"id": "PT-BAG-B", "cat": "bag", "name": "処理袋B（標準黒0.02mm・コスパ）", "unit_cost": 8.0, "unit": "枚", "scale_mode": "per_use", "spec": "650×500mm・標準黒0.02mm", "supplier": "ダミーポリB"},
    {"id": "PT-BAG-C", "cat": "bag", "name": "処理袋C（消臭剤練り込み厚手黒）", "unit_cost": 20.0, "unit": "枚", "scale_mode": "per_use", "spec": "消臭マスターバッチ配合・0.035mm", "supplier": "ダミーポリA"},
    # 🛡️ 防臭袋・付属
    {"id": "PT-ODOR-A", "cat": "odor_bag", "name": "防臭外袋A（高防臭バリア・10回まとめ用）", "unit_cost": 28.0, "unit": "枚", "scale_mode": "per_10_uses", "spec": "多層高防臭フィルム・ニオイ遮断", "supplier": "ダミーフィルムA"},
    {"id": "PT-ODOR-B", "cat": "odor_bag", "name": "防臭外袋B（標準PEまとめ袋・10回用）", "unit_cost": 12.0, "unit": "枚", "scale_mode": "per_10_uses", "spec": "標準厚手PE・まとめ廃棄用", "supplier": "ダミーポリB"},
    {"id": "PT-GLOVE", "cat": "odor_bag", "name": "使い捨て衛生ポリ手袋（左右1組）", "unit_cost": 6.0, "unit": "組", "scale_mode": "per_10_uses", "spec": "衛生作業用・エンボス加工", "supplier": "ダミー衛生C"},
    # 📦 化粧箱・パッケージ
    {"id": "PT-BOX-50W", "cat": "box", "name": "化粧箱（50回用・白無地E段）", "unit_cost": 95.0, "unit": "箱", "scale_mode": "fixed", "spec": "本棚収納サイズ・白無地", "supplier": "ダミー紙器A"},
    {"id": "PT-BOX-50C", "cat": "box", "name": "化粧箱（50回用・OEMフルカラー印刷）", "unit_cost": 155.0, "unit": "箱", "scale_mode": "fixed", "spec": "オリジナルデザイン4C印刷・表面ニス", "supplier": "ダミー紙器A"},
    {"id": "PT-BOX-100", "cat": "box", "name": "化粧箱（100回用・強化化粧ケース）", "unit_cost": 145.0, "unit": "箱", "scale_mode": "fixed", "spec": "法人備蓄用・持ち手付強化段ボール", "supplier": "ダミー紙器B"},
    {"id": "PT-POUCH-10", "cat": "box", "name": "アルミチャック袋（10回用コンパクト）", "unit_cost": 42.0, "unit": "袋", "scale_mode": "fixed", "spec": "リュック収納・防湿アルミスタンド袋", "supplier": "ダミーフィルムA"},
    # 📄 取説・ラベル
    {"id": "PT-MAN-A", "cat": "print", "name": "取扱説明書（両面カラー・A5イラスト付）", "unit_cost": 14.0, "unit": "枚", "scale_mode": "fixed", "spec": "災害時でも見やすい図解カラー", "supplier": "ダミー印刷A"},
    {"id": "PT-MAN-B", "cat": "print", "name": "取扱説明書（モノクロ簡易ペラ）", "unit_cost": 6.0, "unit": "枚", "scale_mode": "fixed", "spec": "片面モノクロ印刷", "supplier": "ダミー印刷B"},
    {"id": "PT-LABEL", "cat": "print", "name": "OEMオリジナルJAN・名入れシール", "unit_cost": 10.0, "unit": "枚", "scale_mode": "fixed", "spec": "バーコード・社名ロゴ貼付用", "supplier": "ダミー印刷A"},
    # 🔧 加工・封入工賃
    {"id": "PT-LAB-10", "cat": "labor", "name": "セット封入・検品工賃（10回分）", "unit_cost": 35.0, "unit": "式", "scale_mode": "fixed", "spec": "国内内職・計数検品・シーラー封緘", "supplier": "ダミー加工センター"},
    {"id": "PT-LAB-50", "cat": "labor", "name": "セット封入・検品工賃（50回分）", "unit_cost": 85.0, "unit": "式", "scale_mode": "fixed", "spec": "国内アッセンブリ・箱詰め・検品", "supplier": "ダミー加工センター"},
    {"id": "PT-LAB-100", "cat": "labor", "name": "セット封入・検品工賃（100回分）", "unit_cost": 130.0, "unit": "式", "scale_mode": "fixed", "spec": "国内アッセンブリ・大容量箱詰め", "supplier": "ダミー加工センター"},
    # 🚚 物流・外装費
    {"id": "PT-SHIP-CTN", "cat": "logistics", "name": "外装カートン按分・倉庫入庫費", "unit_cost": 45.0, "unit": "式", "scale_mode": "fixed", "spec": "段ボール按分＋国内物流入庫コスト", "supplier": "社内物流基準"},
]


# ==========================================================
# 2. 初期BOMプラン3案（A高品質50回 / Bコスパ50回 / C大容量100回）
# ==========================================================
DEFAULT_BOM_PLANS = [
    {
        "id": "BOM-A",
        "name": "A案：高品質・抗菌プレミアム 防災トイレ50回分",
        "product_type": "防災トイレ",
        "use_count": 50,
        "price_mode": "margin_auto",
        "sell_price": 3200,
        "target_margin": 35,
        "lot_qty": 500,
        "memo": "国産抗菌凝固剤A＋厚手黒袋A＋高防臭外袋A＋OEMフルカラー箱の上位提案モデル",
        "lines": [
            {"part_id": "PT-COAG-A", "qty_override": None},
            {"part_id": "PT-BAG-A", "qty_override": None},
            {"part_id": "PT-ODOR-A", "qty_override": None},
            {"part_id": "PT-BOX-50C", "qty_override": None},
            {"part_id": "PT-MAN-A", "qty_override": None},
            {"part_id": "PT-LAB-50", "qty_override": None},
            {"part_id": "PT-SHIP-CTN", "qty_override": None},
        ],
    },
    {
        "id": "BOM-B",
        "name": "B案：コスパ重視・定番 防災トイレ50回分",
        "product_type": "防災トイレ",
        "use_count": 50,
        "price_mode": "margin_auto",
        "sell_price": 2100,
        "target_margin": 35,
        "lot_qty": 500,
        "memo": "凝固剤B＋標準黒袋B＋白無地箱で徹底コストダウンした価格競争モデル",
        "lines": [
            {"part_id": "PT-COAG-B", "qty_override": None},
            {"part_id": "PT-BAG-B", "qty_override": None},
            {"part_id": "PT-ODOR-B", "qty_override": None},
            {"part_id": "PT-BOX-50W", "qty_override": None},
            {"part_id": "PT-MAN-B", "qty_override": None},
            {"part_id": "PT-LAB-50", "qty_override": None},
            {"part_id": "PT-SHIP-CTN", "qty_override": None},
        ],
    },
    {
        "id": "BOM-C",
        "name": "C案：法人備蓄 大容量 防災トイレ100回分",
        "product_type": "防災トイレ",
        "use_count": 100,
        "price_mode": "margin_auto",
        "sell_price": 4980,
        "target_margin": 35,
        "lot_qty": 300,
        "memo": "凝固剤B×厚手黒袋Aのバランス構成。100回分で1回単価を抑えた法人備蓄向け",
        "lines": [
            {"part_id": "PT-COAG-B", "qty_override": None},
            {"part_id": "PT-BAG-A", "qty_override": None},
            {"part_id": "PT-ODOR-A", "qty_override": None},
            {"part_id": "PT-BOX-100", "qty_override": None},
            {"part_id": "PT-MAN-A", "qty_override": None},
            {"part_id": "PT-LAB-100", "qty_override": None},
            {"part_id": "PT-SHIP-CTN", "qty_override": None},
        ],
    },
]


# ==========================================================
# 3. 純粋計算ロジック
# ==========================================================
def compute_auto_qty(scale_mode: str, use_count: int, qty_override=None) -> int:
    if qty_override is not None:
        try:
            ov = int(qty_override)
            if ov >= 0:
                return ov
        except Exception:
            pass
    u = max(1, int(use_count or 1))
    if scale_mode == "per_use":
        return u
    if scale_mode == "per_10_uses":
        return max(1, math.ceil(u / 10.0))
    return 1


def calc_bom_metrics(
    plan_obj: dict,
    parts_map: dict,
    target_margin: int | None = None,
    lot_qty: int | None = None,
) -> dict:
    use_count = max(1, int(plan_obj.get("use_count", 50) or 50))
    t_mgn = int(target_margin if target_margin is not None else plan_obj.get("target_margin", 35))
    t_mgn = min(max(t_mgn, 1), 85)
    l_qty = max(1, int(lot_qty if lot_qty is not None else plan_obj.get("lot_qty", 500)))

    parts_detail = []
    cat_cost_breakdown = {}
    unit_cost_total = 0.0

    for idx, ln in enumerate(plan_obj.get("lines", [])):
        pid = ln.get("part_id")
        pinfo = parts_map.get(pid)
        if not pinfo:
            continue
        sc_mode = pinfo.get("scale_mode", "fixed")
        qty_ov = ln.get("qty_override")
        qty = compute_auto_qty(sc_mode, use_count, qty_ov)
        u_cost = float(pinfo.get("unit_cost", 0.0) or 0.0)
        sub_cost = round(u_cost * qty, 2)
        unit_cost_total += sub_cost

        ck = pinfo.get("cat", "logistics")
        if ck not in PART_CAT_META:
            ck = "logistics"
        cat_cost_breakdown[ck] = round(cat_cost_breakdown.get(ck, 0.0) + sub_cost, 2)

        parts_detail.append({
            "line_idx": idx,
            "part_id": pid,
            "cat": ck,
            "cat_label": PART_CAT_META[ck][0],
            "name": pinfo.get("name", pid),
            "unit_cost": u_cost,
            "unit": pinfo.get("unit", "個"),
            "scale_mode": sc_mode,
            "qty": qty,
            "is_override": (qty_ov is not None),
            "sub_cost": sub_cost,
            "spec": pinfo.get("spec", ""),
            "supplier": pinfo.get("supplier", ""),
        })

    unit_cost_total = round(unit_cost_total, 2)
    unit_cost_int = int(round(unit_cost_total))
    cost_per_use = round(unit_cost_total / use_count, 1) if use_count > 0 else 0.0

    # 目標粗利率から推奨下代を逆算（10円単位丸め）
    if unit_cost_total > 0:
        recommended_sell_price = int(round((unit_cost_total / (1.0 - t_mgn / 100.0)) / 10.0) * 10)
    else:
        recommended_sell_price = 0

    price_mode = plan_obj.get("price_mode", "margin_auto")
    if price_mode == "margin_auto":
        sell_price = recommended_sell_price
    else:
        sell_price = max(0, int(plan_obj.get("sell_price", 0) or 0))

    profit = round(sell_price - unit_cost_total, 1)
    profit_int = int(round(profit))
    margin_pct = round((sell_price - unit_cost_total) / sell_price * 100.0, 1) if sell_price > 0 else 0.0
    sell_per_use = round(sell_price / use_count, 1) if use_count > 0 else 0.0

    lot_sales_total = int(sell_price * l_qty)
    lot_cost_total = int(round(unit_cost_total * l_qty))
    lot_profit_total = lot_sales_total - lot_cost_total

    return {
        "use_count": use_count,
        "parts_detail": parts_detail,
        "cat_cost_breakdown": cat_cost_breakdown,
        "unit_cost_total": unit_cost_total,
        "unit_cost_int": unit_cost_int,
        "cost_per_use": cost_per_use,
        "recommended_sell_price": recommended_sell_price,
        "sell_price": sell_price,
        "sell_per_use": sell_per_use,
        "profit": profit,
        "profit_int": profit_int,
        "margin_pct": margin_pct,
        "target_margin": t_mgn,
        "lot_qty": l_qty,
        "lot_sales_total": lot_sales_total,
        "lot_cost_total": lot_cost_total,
        "lot_profit_total": lot_profit_total,
    }


def simulate_part_swap_delta(
    plan_obj: dict,
    parts_map: dict,
    line_idx: int,
    candidate_part_id: str,
    lot_qty: int | None = None,
) -> dict:
    """指定行の部材を別部材へ差し替えた場合の1個原価差額・ロット総額差額を事前計算"""
    lines = plan_obj.get("lines", [])
    if not (0 <= line_idx < len(lines)):
        return {"old_sub": 0.0, "new_sub": 0.0, "delta_unit_cost": 0.0, "delta_lot_cost": 0}
    use_count = max(1, int(plan_obj.get("use_count", 50) or 50))
    l_qty = max(1, int(lot_qty if lot_qty is not None else plan_obj.get("lot_qty", 500)))

    cur_ln = lines[line_idx]
    old_p = parts_map.get(cur_ln.get("part_id"))
    new_p = parts_map.get(candidate_part_id)
    if not old_p or not new_p:
        return {"old_sub": 0.0, "new_sub": 0.0, "delta_unit_cost": 0.0, "delta_lot_cost": 0}

    old_qty = compute_auto_qty(old_p.get("scale_mode", "fixed"), use_count, cur_ln.get("qty_override"))
    new_qty = compute_auto_qty(new_p.get("scale_mode", "fixed"), use_count, cur_ln.get("qty_override"))
    old_sub = round(float(old_p.get("unit_cost", 0.0)) * old_qty, 2)
    new_sub = round(float(new_p.get("unit_cost", 0.0)) * new_qty, 2)
    delta_u = round(new_sub - old_sub, 2)
    return {
        "old_sub": old_sub,
        "new_sub": new_sub,
        "delta_unit_cost": delta_u,
        "delta_lot_cost": int(round(delta_u * l_qty)),
    }


def bom_plan_to_catalog_item(plan_obj: dict, metrics: dict, sku_id: str | None = None) -> dict:
    """部材組み合わせで作成したOEM商品を、防災セット組みパズル側へ投入できる商品辞書へ変換"""
    clean_id = sku_id or f"BOM-{plan_obj.get('id', 'CUSTOM')}"
    summary_parts = [p["name"].split("（")[0] for p in metrics.get("parts_detail", [])[:3]]
    spec_note = f"部材自作({metrics['use_count']}回): " + "＋".join(summary_parts)
    return {
        "sku": clean_id,
        "name": f"【部材自作】{plan_obj.get('name', 'オリジナル防災トイレ')}",
        "cat": "hygiene",
        "cost": int(metrics["unit_cost_int"]),
        "std_price": int(metrics["sell_price"]),
        "stock": None,
        "has_expiry": True,
        "shelf_life_months": 120,
        "tax_rate": 10,
        "note": spec_note[:60],
        "is_temp": True,
        "is_bom_built": True,
        "is_core_oem": True,
    }


# ==========================================================
# 4. 社外提出用 部材仕様・ご提案書Excel（部材仕入単価・原価・粗利ゼロ）
# ==========================================================
def build_bom_client_excel_bytes(plan_obj: dict, metrics: dict, company_name: str = "") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OEM部材仕様ご提案書"

    f_title = Font(name="Yu Gothic", size=15, bold=True, color="FFFFFF")
    f_sec = Font(name="Yu Gothic", size=11, bold=True, color="0F172A")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=14, bold=True, color="15803D")

    fill_navy = PatternFill("solid", fgColor="0F766E")
    fill_sub = PatternFill("solid", fgColor="ECFDF5")
    fill_hdr = PatternFill("solid", fgColor="E2E8F0")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:E1")
    prefix = f"{company_name} 様向け " if company_name else ""
    ws["A1"] = f"{prefix}OEMオリジナル仕様 ご提案書（{plan_obj.get('name', '')}）"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_navy
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws["A3"] = "ご提供下代（1個あたり・税別）"
    ws["A3"].font = f_sec
    ws["A3"].fill = fill_sub
    ws.merge_cells("A3:B3")
    ws["C3"] = f"¥{metrics['sell_price']:,} （1回あたり 約¥{metrics['sell_per_use']:,.1f}）"
    ws["C3"].font = f_price
    ws.merge_cells("C3:D3")
    ws["E3"] = f"作成日：{datetime.now().strftime('%Y/%m/%d')}"
    ws["E3"].font = f_body

    ws["A4"] = "想定ロット・合計金額"
    ws["A4"].font = f_hdr
    ws["B4"] = f"{metrics['lot_qty']:,} 個（合計 ¥{metrics['lot_sales_total']:,}・税別）"
    ws["B4"].font = f_body
    ws.merge_cells("B4:C4")
    ws["D4"] = "仕様回数"
    ws["D4"].font = f_hdr
    ws["E4"] = f"{metrics['use_count']} 回分"
    ws["E4"].font = f_body

    headers = ["No.", "区分", "採用部材・仕様", "入数", "仕様ポイント"]
    r_hdr = 6
    for c_i, h in enumerate(headers, 1):
        cell = ws.cell(row=r_hdr, column=c_i, value=h)
        cell.font = f_hdr
        cell.fill = fill_hdr
        cell.border = bd
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # 加工工賃・物流費など社内原価項目は仕様表から自動除外して社外向けに整理
    public_rows = [p for p in metrics["parts_detail"] if p["cat"] not in ("labor", "logistics")]
    for idx, pt in enumerate(public_rows, 1):
        rr = r_hdr + idx
        vals = [idx, pt["cat_label"], pt["name"], f"{pt['qty']:,} {pt['unit']}", pt["spec"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws.cell(row=rr, column=c_i, value=v)
            cell.font = f_body
            cell.border = bd
            cell.alignment = Alignment(
                horizontal="center" if c_i in (1, 2, 4) else "left",
                vertical="center",
            )

    for col_l, w in [("A", 6), ("B", 18), ("C", 36), ("D", 12), ("E", 34)]:
        ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
