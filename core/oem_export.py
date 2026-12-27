# -*- coding: utf-8 -*-
"""
OEM防災セット＆部材パズル 社外提出物エクスポーター（純粋関数設計）
- 原価・粗利・個別仕入単価・社内確認専用試験書を物理的に完全カットするホワイトリスト出力。
- 提供出力：
  1. 単体＆複数案まとめ 1ブックExcel（A4横1ページ幅自動フィット・商流別単価表記）
  2. A4横2枚 印刷最適化HTML企画提案書（@media print → PDF保存）
  3. 2トーン フォローメール文面（件名・本文1クリックコピー用）
  4. 先方総務向け「社内稟議起案書ドラフト」
  5. 遅延2ステップ「提出一式ZIP」（A4提案書HTML＋Excel＋社外提出OKの試験書のみ）
  6. 部材BOM 単体＆複数案Excel ＋ フォローメール
"""
from __future__ import annotations

from datetime import datetime
import html as _html
import io
import os
import re
import zipfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from core.oem_calc import (
    clean_public_item_note,
    collect_plan_evidences,
    get_price_label,
    render_balance_pills_html,
    sanitize_fname_token,
)
from core.oem_data_loader import CAT_META


def _apply_excel_a4_landscape(ws):
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def build_client_proposal_excel_bytes(
    set_obj: dict,
    metrics: dict,
    company_obj: dict,
    *,
    channel: str = "direct",
    evidence_list: list[dict] | None = None,
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OEM企画提案書"
    _apply_excel_a4_landscape(ws)
    plbl = get_price_label(channel)
    f_title = Font(name="Yu Gothic", size=15, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=14, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:F1")
    pref = f"{company_obj['name']} 様向け " if company_obj.get("id") != "STD" else ""
    ws["A1"] = f"{pref}オリジナル防災セット ご企画提案書（{set_obj['name']}）"
    ws["A1"].font = f_title
    ws["A1"].fill = fill_top
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ship_lbl = "送料込" if set_obj.get("shipping_included", True) else "送料別"
    ws["A3"] = f"{plbl}（1セット・税別）"
    ws["A3"].font = f_hdr
    ws.merge_cells("A3:B3")
    ws["C3"] = f"¥{metrics['price']:,} （{ship_lbl}）"
    ws["C3"].font = f_price
    ws.merge_cells("C3:D3")
    ws["E3"] = "作成日"
    ws["E3"].font = f_hdr
    ws["F3"] = datetime.now().strftime("%Y/%m/%d")
    ws["F3"].font = f_body

    ws["A4"] = "包材"
    ws["A4"].font = f_hdr
    ws["B4"] = set_obj.get("pack_name", "")
    ws["B4"].font = f_body
    ws["C4"] = "構成"
    ws["C4"].font = f_hdr
    ws["D4"] = f"全{metrics['item_kinds']}種 / {metrics['total_pcs']}点"
    ws["D4"].font = f_body
    ws["E4"] = "想定数量"
    ws["E4"].font = f_hdr
    ws["F4"] = f"{metrics['order_qty']:,}セット（計¥{metrics['order_sales_total']:,}）"
    ws["F4"].font = f_body

    for ci, h in enumerate(["No.", "カテゴリ", "商品名", "数量", "特徴・ポイント", "保存目安"], 1):
        c = ws.cell(row=6, column=ci, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, it in enumerate(metrics["items_detail"], 1):
        rr = 6 + idx
        vals = [idx, it["cat_label"], it["name"], it["qty"], clean_public_item_note(it.get("note", "")), it["shelf_txt"]]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=rr, column=ci, value=v)
            c.font = f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4, 6) else "left", vertical="center")

    ev_ok = collect_plan_evidences(metrics["items_detail"], evidence_list or [], only_shareable=True)
    if ev_ok:
        r_ev = 8 + len(metrics["items_detail"])
        ws.merge_cells(start_row=r_ev, start_column=1, end_row=r_ev, end_column=6)
        ev_summary = " ／ ".join(f"{e['product_name']}：{e['field_label']}({e['value'][:24]})" for e in ev_ok[:6])
        c_ev = ws.cell(row=r_ev, column=1, value=f"※各種試験成績書のご提出が可能です：{ev_summary}")
        c_ev.font = Font(name="Yu Gothic", size=9, bold=True, color="0F766E")
        c_ev.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r_ev].height = 28

    for col_l, w in [("A", 6), ("B", 16), ("C", 34), ("D", 8), ("E", 34), ("F", 16)]:
        ws.column_dimensions[col_l].width = w
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_multi_plan_excel_bytes(
    metrics_list: list[tuple[dict, dict]],
    company_obj: dict,
    catalog_map: dict,
    *,
    channel: str = "direct",
    evidence_list: list[dict] | None = None,
) -> bytes:
    """A/B/C複数案まとめ1ブックExcel（表紙：横並び比較一覧シート ＋ 各案詳細シート／原価完全カット）"""
    plbl = get_price_label(channel)
    wb = openpyxl.Workbook()
    f_title = Font(name="Yu Gothic", size=14, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=12, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws0 = wb.active
    ws0.title = "プラン比較一覧"
    _apply_excel_a4_landscape(ws0)
    last_col = max(4, 2 + len(metrics_list))
    ws0.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    pref = f"{company_obj['name']} 様向け " if company_obj.get("id") != "STD" else ""
    ws0.cell(row=1, column=1, value=f"{pref}オリジナル防災セット ご比較提案書（全{len(metrics_list)}案）")
    ws0.cell(row=1, column=1).font = f_title
    ws0.cell(row=1, column=1).fill = fill_top
    ws0.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws0.row_dimensions[1].height = 30

    ws0.cell(row=2, column=1, value=f"作成日：{datetime.now().strftime('%Y/%m/%d')}（価格は税別・1セットあたり）").font = f_body

    ws0.cell(row=4, column=1, value="項目").font = f_hdr
    ws0.cell(row=4, column=1).fill = fill_hdr
    ws0.cell(row=4, column=1).border = bd
    ws0.cell(row=4, column=2, value="基準・詳細").font = f_hdr
    ws0.cell(row=4, column=2).fill = fill_hdr
    ws0.cell(row=4, column=2).border = bd
    for idx_m, (ps, _pm) in enumerate(metrics_list):
        c = ws0.cell(row=4, column=3 + idx_m, value=ps["name"])
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    order_q0 = metrics_list[0][1]["order_qty"] if metrics_list else 100
    overview_defs = [
        ("おすすめ", "イチオシ", lambda ps, pm: "★ おすすめプラン" if ps.get("is_recommended") else "—"),
        (plbl, "1セット・税別", lambda ps, pm: f"¥{pm['price']:,}（{'送料込' if ps.get('shipping_included', True) else '送料別'}）"),
        ("税込単価", "適用税率", lambda ps, pm: f"¥{pm['price_inc_tax']:,}（{pm['tax_rate_applied']}%）"),
        ("想定数量合計", f"{order_q0:,}セット時(税込)", lambda ps, pm: f"¥{pm['order_sales_inc_tax']:,}"),
        ("包材", "パッケージ", lambda ps, pm: ps.get("pack_name", "")),
        ("構成点数", "種別 / 点数", lambda ps, pm: f"全{pm['item_kinds']}種 / {pm['total_pcs']}点"),
        ("保存目安", "最短期限品", lambda ps, pm: pm["min_shelf_short"]),
        ("提案ポイント", "ひとこと特徴", lambda ps, pm: ps.get("memo", "") or "—"),
    ]
    for r_off, (k_lbl, sub_lbl, fn) in enumerate(overview_defs):
        rr = 5 + r_off
        ws0.cell(row=rr, column=1, value=k_lbl).font = f_hdr
        ws0.cell(row=rr, column=1).border = bd
        ws0.cell(row=rr, column=2, value=sub_lbl).font = f_body
        ws0.cell(row=rr, column=2).border = bd
        for idx_m, (ps, pm) in enumerate(metrics_list):
            c = ws0.cell(row=rr, column=3 + idx_m, value=fn(ps, pm))
            c.font = f_price if r_off in (0, 1) else f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if r_off < 7 else "left", vertical="center", wrap_text=(r_off == 7))

    r_mat = 15
    for ci, h in enumerate(["カテゴリ", "商品名"] + [ps["name"] for ps, _ in metrics_list], 1):
        c = ws0.cell(row=r_mat, column=ci, value=h)
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    used_skus = []
    for ps, _ in metrics_list:
        for it in ps["items"]:
            if it["sku"] not in used_skus:
                used_skus.append(it["sku"])
    for idx_s, sk in enumerate(used_skus, 1):
        info = catalog_map.get(sk)
        if not info:
            continue
        rr = r_mat + idx_s
        ck = info.get("cat", "other")
        ws0.cell(row=rr, column=1, value=CAT_META.get(ck, CAT_META["other"])[0]).font = f_body
        ws0.cell(row=rr, column=1).border = bd
        ws0.cell(row=rr, column=1).alignment = Alignment(horizontal="center", vertical="center")
        ws0.cell(row=rr, column=2, value=info["name"]).font = f_body
        ws0.cell(row=rr, column=2).border = bd
        for idx_m, (ps, _pm) in enumerate(metrics_list):
            hq = sum(int(x["qty"]) for x in ps["items"] if x["sku"] == sk)
            c = ws0.cell(row=rr, column=3 + idx_m, value=f"◎ ({hq})" if hq > 0 else "—")
            c.font = f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws0.column_dimensions["A"].width = 16
    ws0.column_dimensions["B"].width = 34
    for idx_m in range(len(metrics_list)):
        ws0.column_dimensions[openpyxl.utils.get_column_letter(3 + idx_m)].width = 24

    for idx_m, (ps, pm) in enumerate(metrics_list, 1):
        safe_title = re.sub(r"[\\/*?:\[\]]", "", ps["name"])[:24] or f"案{idx_m}"
        ws = wb.create_sheet(title=f"{idx_m}_{safe_title}"[:31])
        _apply_excel_a4_landscape(ws)
        ws.merge_cells("A1:F1")
        ws["A1"] = f"{pref}{ps['name']} ご提案詳細"
        ws["A1"].font = f_title
        ws["A1"].fill = fill_top
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 28
        ship_lbl = "送料込" if ps.get("shipping_included", True) else "送料別"
        ws["A3"] = f"{plbl}（1セット・税別）"
        ws["A3"].font = f_hdr
        ws.merge_cells("A3:B3")
        ws["C3"] = f"¥{pm['price']:,}（{ship_lbl}）"
        ws["C3"].font = f_price
        ws.merge_cells("C3:D3")
        ws["E3"] = "包材"
        ws["E3"].font = f_hdr
        ws["F3"] = ps.get("pack_name", "")
        ws["F3"].font = f_body

        for ci, h in enumerate(["No.", "カテゴリ", "商品名", "数量", "特徴・ポイント", "保存目安"], 1):
            c = ws.cell(row=5, column=ci, value=h)
            c.font = f_hdr
            c.fill = fill_hdr
            c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center")
        for idx_i, it in enumerate(pm["items_detail"], 1):
            rr = 5 + idx_i
            vals = [idx_i, it["cat_label"], it["name"], it["qty"], clean_public_item_note(it.get("note", "")), it["shelf_txt"]]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(row=rr, column=ci, value=v)
                c.font = f_body
                c.border = bd
                c.alignment = Alignment(horizontal="center" if ci in (1, 2, 4, 6) else "left", vertical="center")
        ev_ok_m = collect_plan_evidences(pm["items_detail"], evidence_list or [], only_shareable=True)
        if ev_ok_m:
            r_ev = 7 + len(pm["items_detail"])
            ws.merge_cells(start_row=r_ev, start_column=1, end_row=r_ev, end_column=6)
            ev_s = " ／ ".join(f"{e['product_name']}：{e['field_label']}({e['value'][:22]})" for e in ev_ok_m[:6])
            c_ev = ws.cell(row=r_ev, column=1, value=f"※各種試験成績書のご提出が可能です：{ev_s}")
            c_ev.font = Font(name="Yu Gothic", size=9, bold=True, color="0F766E")
            c_ev.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[r_ev].height = 28
        for col_l, w in [("A", 6), ("B", 16), ("C", 34), ("D", 8), ("E", 34), ("F", 16)]:
            ws.column_dimensions[col_l].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_followup_email_texts(
    metrics_list: list[tuple[dict, dict]],
    company_obj: dict,
    *,
    tone: str = "formal",
    channel: str = "direct",
) -> tuple[str, str]:
    plbl = get_price_label(channel)
    comp_nm = company_obj["name"] if company_obj.get("id") != "STD" else "〇〇株式会社"
    n_plans = len(metrics_list)
    is_multi = (n_plans >= 2)

    if is_multi:
        if tone == "followup":
            subject = f"【お礼・ご提案】オリジナル防災セット {n_plans}案ご比較資料の送付（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                "本日はお忙しい中、お打ち合わせのお時間をいただき誠にありがとうございました。\n\n"
                f"お話しいたしましたオリジナル防災セットにつきまして、ご予算・用途に合わせて比較いただける {n_plans}案 を取りまとめました。\n"
                "詳細は添付の比較提案書Excel（一覧＋各案明細）もあわせてご確認ください。"
            )
        else:
            subject = f"【ご提案】オリジナル防災セット {n_plans}案比較ご提案書のご案内（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                f"オリジナル防災セットのご企画につきまして、ご予算帯別に比較いただける {n_plans}案 をご提案申し上げます。\n"
                "各案の構成品一覧・差分は添付のExcelファイルへまとめております。"
            )
    else:
        ps0, _pm0 = metrics_list[0]
        if tone == "followup":
            subject = f"【お礼・ご提案】{ps0['name']} ご提案資料の送付（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                "本日はお忙しい中、お打ち合わせのお時間をいただき誠にありがとうございました。\n\n"
                f"話題に上がりました防災セットの構成・{plbl}を下記の通りまとめましたので、添付の企画提案書Excelとあわせてご確認ください。"
            )
        else:
            subject = f"【ご提案】{ps0['name']} ご企画提案書のご案内（{comp_nm} 様）"
            lead = (
                f"{comp_nm}\nご担当者様\n\n"
                "いつも大変お世話になっております。\n"
                "オリジナル防災セットのご提案書を作成いたしましたのでお送り申し上げます。\n"
                "詳細は添付の企画提案書Excelもあわせてご確認ください。"
            )

    plan_blocks = []
    for ps, pm in metrics_list:
        ship_lbl = "送料込" if ps.get("shipping_included", True) else "送料別"
        top_names = "、".join(it["name"] for it in pm["items_detail"][:4])
        if len(pm["items_detail"]) > 4:
            top_names += f" ほか計{pm['item_kinds']}種"
        rec_tag = " 【★おすすめプラン】" if ps.get("is_recommended") else ""
        memo_line = f"\n　・ポイント　：{ps.get('memo', '').strip()}" if str(ps.get("memo", "")).strip() else ""
        plan_blocks.append(
            f"■ {ps['name']}{rec_tag}\n"
            f"　・{plbl}：¥{pm['price']:,}（1セット・税別・{ship_lbl}／税込 ¥{pm['price_inc_tax']:,}）\n"
            f"　・ご想定数量：{pm['order_qty']:,}セット時 合計 ¥{pm['order_sales_total']:,}（税別）／ 税込 ¥{pm['order_sales_inc_tax']:,}\n"
            f"　・包材／点数：{ps.get('pack_name', '')} ／ 全{pm['item_kinds']}種（{pm['total_pcs']}点）\n"
            f"　・保存目安　：{pm['min_shelf_short']}\n"
            f"　・主な内容　：{top_names or '（構成品未設定）'}{memo_line}"
        )

    closing = (
        "\n\nご予算に合わせた中身の入れ替えや包材変更、数量違いでの再試算もすぐに対応可能です。\n"
        "ご確認のうえ、気になる点やご希望がございましたらお気軽にお申し付けください。\n\n"
        "引き続きよろしくお願い申し上げます。"
    )
    return subject, lead + "\n\n" + "\n\n".join(plan_blocks) + closing


def build_ringi_draft_text(pmeta: dict, metrics_list: list[tuple[dict, dict]], company_obj: dict) -> str:
    rec_pair = next(((ps, pm) for ps, pm in metrics_list if ps.get("is_recommended")), metrics_list[0])
    rec_s, rec_m = rec_pair
    ch = pmeta.get("channel", "direct")
    plbl = get_price_label(ch)
    ship_s = "送料込" if rec_s.get("shipping_included", True) else "送料別"

    comp_lines = []
    for ps, pm in metrics_list:
        mk = "【★推奨案】" if ps.get("is_recommended") else ""
        comp_lines.append(
            f"・{ps['name']}{mk}：{plbl} ¥{pm['price']:,}（税別）／ 税込総額 ¥{pm['order_sales_inc_tax']:,}（{pm['order_qty']:,}セット・税率{pm['tax_rate_applied']}%）"
        )

    renew_txt = (
        f"5年後に交換が必要なのは期限対象品（約¥{rec_m['expiry_sell_total']:,}分）のみのため、次回更新コストを約{rec_m['renewal_save_pct']}%圧縮可能です。"
        if rec_m.get("expiry_sell_total", 0) > 0
        else "長期保管可能な雑貨中心の構成のため、維持コストを抑えて長期運用できます。"
    )
    guide_ok = "・".join(k for k, ok in rec_m["guideline_checks"] if ok) or "基本防災アイテム"

    return (
        f"【件名】{pmeta.get('purpose', '防災備蓄品')} 導入の件（稟議起案書ドラフト）\n\n"
        f"1. 導入目的・背景\n"
        f"　{pmeta.get('purpose', '従業員の帰宅困難対策（オフィス備蓄）')}として、{rec_m['order_qty']:,}セットの導入を申請いたします。\n"
        f"　{pmeta.get('hearing_memo', '')}\n\n"
        f"2. 比較検討プラン（全{len(metrics_list)}案）\n"
        + "\n".join(comp_lines)
        + f"\n\n3. 推奨案および選定理由\n"
        f"　■ 推奨案：{rec_s['name']}\n"
        f"　■ 費用　：1セット ¥{rec_m['price']:,}（税別・{ship_s}）／ 税込総額 ¥{rec_m['order_sales_inc_tax']:,}（適用税率 {rec_m['tax_rate_applied']}%）\n"
        f"　■ コスパ：5年備蓄換算で 1名あたり月額 約¥{rec_m['monthly_per_person']:,}（税込）。{renew_txt}\n"
        f"　■ 構成根拠：基本要素（{guide_ok}）をカバー。{rec_s.get('memo', '')}\n\n"
        f"4. 保管スペース・納品条件\n"
        f"　■ 保管目安：{rec_m['order_qty']:,}セット ＝ 外箱 約{rec_m['storage_cases']}ケース（コピー用紙箱 約{rec_m['storage_copy_boxes']}箱分 ／ 標準オフィス書庫 約{rec_m['storage_cabinets']}台分）\n"
        f"　■ 納品時期：{pmeta.get('delivery_due', 'ご発注後 約2〜3週間')}（{pmeta.get('delivery_note', '原則1箇所一括納品')}）\n"
        f"　■ 御見積有効期限：発行より{pmeta.get('valid_days', 30)}日間（在庫は流動的なためご発注確定時引き当て）\n"
    )


def build_a4_proposal_html(
    pmeta: dict,
    metrics_list: list[tuple[dict, dict]],
    company_obj: dict,
    *,
    evidence_list: list[dict] | None = None,
) -> str:
    comp_nm = company_obj["name"] if company_obj.get("id") != "STD" else "貴社"
    contact = pmeta.get("contact_name", "ご担当者様")
    purpose = pmeta.get("purpose", "従業員の帰宅困難対策（オフィス備蓄）")
    ch = pmeta.get("channel", "direct")
    plbl = get_price_label(ch)
    today_s = datetime.now().strftime("%Y年%m月%d日")

    rec_pair = next(((ps, pm) for ps, pm in metrics_list if ps.get("is_recommended")), metrics_list[0])
    rec_s, rec_m = rec_pair

    cards_html = []
    for ps, pm in metrics_list[:3]:
        is_rec = bool(ps.get("is_recommended"))
        ship_s = "送料込" if ps.get("shipping_included", True) else "送料別"
        msrp_line = (
            f'<div style="font-size:10px; color:#64748b;">参考上代目安：¥{pm["msrp_est"]:,}（税別）</div>'
            if ch == "wholesale" else ""
        )
        rib = '<div style="background:#0f766e; color:#fff; font-size:10px; font-weight:800; padding:3px 10px; border-radius:6px 6px 0 0; margin:-12px -14px 8px -14px;">★ おすすめプラン（推奨）</div>' if is_rec else ""
        memo_s = f'<div style="font-size:10.5px; color:#0f766e; background:#f0fdfa; padding:4px 7px; border-radius:5px; margin-top:6px;">{_html.escape(ps.get("memo", ""))}</div>' if str(ps.get("memo", "")).strip() else ""
        cards_html.append(
            f'<div style="flex:1; background:#fff; border:{"2px solid #0f766e" if is_rec else "1px solid #cbd5e1"}; border-radius:8px; padding:12px 14px;">'
            f'{rib}'
            f'<div style="font-size:13px; font-weight:900; color:#0f172a;">{_html.escape(ps["name"])}</div>'
            f'<div style="font-size:10px; color:#64748b; margin-top:2px;">{plbl}（1セット・税別・{ship_s}）</div>'
            f'<div style="font-size:22px; font-weight:900; color:#0f766e; font-variant-numeric:tabular-nums;">¥{pm["price"]:,} '
            f'<span style="font-size:11px; color:#475569; font-weight:600;">(税込 ¥{pm["price_inc_tax"]:,} / {pm["tax_rate_applied"]}%)</span></div>'
            f'{msrp_line}'
            f'<div style="font-size:11px; font-weight:700; color:#0f172a; margin-top:4px; background:#f8fafc; padding:4px 7px; border-radius:5px;">'
            f'{pm["order_qty"]:,}セット税込総額：¥{pm["order_sales_inc_tax"]:,} ｜ 月額約¥{pm["monthly_per_person"]}/人</div>'
            f'<div style="font-size:10.5px; color:#475569; margin-top:5px;">包材：{_html.escape(ps.get("pack_name", ""))} ／ 全{pm["item_kinds"]}種({pm["total_pcs"]}点) ／ {pm["min_shelf_short"]}</div>'
            f'{memo_s}'
            f'{render_balance_pills_html(pm["covered_cats"], compact=True)}'
            f'</div>'
        )

    vol_html = ""
    if pmeta.get("show_volume_tiers"):
        v_rows = "".join(
            f'<tr><td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:center; font-weight:700;">{vt["qty"]:,}セット</td>'
            f'<td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:right; font-weight:800; color:#0f766e;">¥{vt["unit"]:,}（税別）</td>'
            f'<td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:center;">{"標準" if vt["disc"] == 0 else ("▲" + str(vt["disc"]) + "%")}</td>'
            f'<td style="padding:4px 8px; border:1px solid #cbd5e1; text-align:right;">¥{vt["total_inc"]:,}（税込）</td></tr>'
            for vt in rec_m["volume_tiers"]
        )
        vol_html = (
            '<div style="margin-top:8px;">'
            f'<div style="font-size:11px; font-weight:800; color:#0f172a; margin-bottom:3px;">■ 推奨案（{_html.escape(rec_s["name"])}）ロット別参考価格</div>'
            '<table style="width:100%; border-collapse:collapse; font-size:10.5px;">'
            '<tr style="background:#f1f5f9;"><th style="padding:4px; border:1px solid #cbd5e1;">数量目安</th><th style="padding:4px; border:1px solid #cbd5e1;">1セット単価</th><th style="padding:4px; border:1px solid #cbd5e1;">ボリューム割</th><th style="padding:4px; border:1px solid #cbd5e1;">税込合計目安</th></tr>'
            f'{v_rows}</table></div>'
        )

    has_any_food = any(pm.get("has_food") for _, pm in metrics_list)
    expiry_clause = "<li><b>賞味期限保証</b>：食品・飲料水を含むセットは、納品時点で残存賞味期限4年以上を保証いたします。</li>" if has_any_food else ""
    brand_clause = "<li><b>名入れ・オリジナル帯・サンプル</b>：名入れ／オリジナル帯対応可（別途御見積）。事前サンプル貸出もご相談ください。</li>" if (pmeta.get("allow_branding") or pmeta.get("allow_sample")) else ""

    detail_rows = "".join(
        f'<tr><td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{i}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{_html.escape(it["cat_label"])}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; font-weight:700;">{_html.escape(it["name"])}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{it["qty"]}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1;">{_html.escape(clean_public_item_note(it.get("note", "")))}</td>'
        f'<td style="padding:5px 7px; border:1px solid #cbd5e1; text-align:center;">{_html.escape(it["shelf_txt"])}</td></tr>'
        for i, it in enumerate(rec_m["items_detail"], 1)
    )
    guide_pills = "".join(
        f'<span style="background:{"#ecfdf5" if ok else "#f1f5f9"}; color:{"#065f46" if ok else "#94a3b8"}; '
        f'border:1px solid {"#6ee7b7" if ok else "#cbd5e1"}; padding:3px 9px; border-radius:999px; font-size:10.5px; font-weight:700; margin-right:6px;">'
        f'{"✓ " if ok else "− "}{lbl}</span>'
        for lbl, ok in rec_m["guideline_checks"]
    )

    renew_msg = (
        f"5年後に交換が必要なのは期限品（約¥{rec_m['expiry_sell_total']:,}分）のみ。ライト・ブランケット等は再利用できるため、<b>次回更新コストを約{rec_m['renewal_save_pct']}%圧縮</b>できます。"
        if rec_m["expiry_sell_total"] > 0
        else "長期保管可能な雑貨中心のため、定期的な入れ替え負担を大幅に軽減できます。"
    )

    ev_ok_a4 = collect_plan_evidences(rec_m["items_detail"], evidence_list or [], only_shareable=True)
    if ev_ok_a4:
        ev_li = "".join(
            f"<li><b>{_html.escape(e['product_name'])}</b>〔{_html.escape(e['field_label'])}〕：{_html.escape(e['value'])}"
            f"{'（試験成績書PDF提出可）' if (e.get('pdf_url') or e.get('file_name')) else ''}</li>"
            for e in ev_ok_a4[:8]
        )
        ev_block_html = (
            '<div style="margin-top:10px; padding:8px 12px; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; font-size:10.5px; color:#1e293b;">'
            '<b>■ 各種試験成績書・仕様エビデンス（ご提出可能項目）</b>'
            f'<ul style="margin:4px 0 0 0; padding-left:16px; line-height:1.5;">{ev_li}</ul></div>'
        )
    else:
        ev_block_html = ""

    return f"""<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="utf-8">
<title>{_html.escape(comp_nm)}様 オリジナル防災セット企画提案書</title>
<style>
  @page {{ size: A4 landscape; margin: 10mm; }}
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic", "Meiryo", sans-serif; color: #0f172a; background: #e2e8f0; margin: 0; padding: 16px; }}
  .print-bar {{ max-width: 277mm; margin: 0 auto 12px auto; display: flex; justify-content: space-between; align-items: center; background: #0f172a; color: #fff; padding: 10px 16px; border-radius: 8px; font-size: 13px; }}
  .print-btn {{ background: #10b981; color: #fff; border: none; padding: 7px 18px; border-radius: 6px; font-weight: 800; cursor: pointer; font-size: 13px; }}
  .page {{ width: 277mm; min-height: 188mm; background: #fff; margin: 0 auto 16px auto; padding: 12mm 14mm; border-radius: 6px; box-shadow: 0 4px 16px rgba(15,23,42,0.12); page-break-after: always; }}
  .page:last-child {{ page-break-after: auto; }}
  @media print {{
    body {{ background: #fff; padding: 0; }}
    .print-bar {{ display: none !important; }}
    .page {{ width: 100%; min-height: auto; margin: 0; padding: 0; box-shadow: none; border-radius: 0; }}
  }}
</style>
</head>
<body>
<div class="print-bar">
  <span><b>A4企画提案書プレビュー</b>（このまま「PDFとして保存 / 印刷」でデザイナー品質のPDFになります）</span>
  <button class="print-btn" onclick="window.print()">🖨️ PDF保存 / 印刷する</button>
</div>

<div class="page">
  <div style="border-top:5px solid #0f766e; padding-top:10px; display:flex; justify-content:space-between; align-items:flex-end; border-bottom:1px solid #e2e8f0; padding-bottom:8px; margin-bottom:12px;">
    <div>
      <div style="font-size:11px; color:#0f766e; font-weight:800; letter-spacing:0.05em;">ORIGINAL DISASTER KIT PROPOSAL</div>
      <div style="font-size:20px; font-weight:900; color:#0f172a; margin-top:2px;">{_html.escape(comp_nm)} {_html.escape(contact)} ご企画提案書</div>
      <div style="font-size:11.5px; color:#475569; margin-top:3px;">案件名：<b>{_html.escape(pmeta.get("proposal_name", ""))}</b> ｜ 導入目的：<b>{_html.escape(purpose)}</b></div>
    </div>
    <div style="text-align:right; font-size:11px; color:#475569;">
      <div>発行日：{today_s}</div>
      <div>御見積有効期限：発行より{pmeta.get("valid_days", 30)}日間</div>
      <div>ご想定数量：<b>{rec_m["order_qty"]:,}セット</b></div>
    </div>
  </div>

  <div style="display:flex; gap:10px; margin-bottom:12px;">
    {"".join(cards_html)}
  </div>

  <div style="display:flex; gap:10px; margin-bottom:10px;">
    <div style="flex:1; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:9px 12px;">
      <div style="font-size:11px; font-weight:800; color:#0f172a;">📦 オフィス保管スペース目安（推奨案・{rec_m["order_qty"]:,}セット時）</div>
      <div style="font-size:13px; font-weight:900; color:#1e3a8a; margin-top:3px;">
        外箱 約{rec_m["storage_cases"]}ケース（コピー用紙箱 約{rec_m["storage_copy_boxes"]}箱分 ／ 標準オフィス書庫 約{rec_m["storage_cabinets"]}台分）
      </div>
      <div style="font-size:10px; color:#64748b; margin-top:2px;">包材サイズ目安：{_html.escape(rec_m["storage_dims"])}（1ケース {rec_m["storage_case_qty"]}セット入換算）</div>
    </div>
    <div style="flex:1; background:#f0fdfa; border:1px solid #99f6e4; border-radius:8px; padding:9px 12px;">
      <div style="font-size:11px; font-weight:800; color:#0f766e;">⏳ 1名あたり月額換算 ＆ 5年後更新コスト圧縮メリット</div>
      <div style="font-size:13px; font-weight:900; color:#0f766e; margin-top:3px;">
        5年備蓄で 従業員1名あたり 月額わずか 約¥{rec_m["monthly_per_person"]:,}（税込）
      </div>
      <div style="font-size:10.5px; color:#115e59; margin-top:2px;">{renew_msg}</div>
    </div>
  </div>

  {vol_html}

  <div style="margin-top:8px; background:#fff; border:1px solid #e2e8f0; border-radius:8px; padding:8px 12px; font-size:10px; color:#475569;">
    <div style="font-size:11px; font-weight:800; color:#0f172a; margin-bottom:3px;">■ お取引条件・ご注意事項</div>
    <ul style="margin:0; padding-left:16px; line-height:1.55;">
      <li><b>納期・在庫引き当て</b>：{_html.escape(pmeta.get("delivery_due", ""))}（在庫は流動的なため、ご発注確定時点での引き当てとなります）。</li>
      <li><b>納品条件</b>：{_html.escape(pmeta.get("delivery_note", ""))}。</li>
      <li><b>お支払条件</b>：{_html.escape(pmeta.get("payment_terms", ""))}。</li>
      {expiry_clause}
      {brand_clause}
    </ul>
  </div>
</div>

<div class="page">
  <div style="border-top:5px solid #0f766e; padding-top:10px; display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #e2e8f0; padding-bottom:8px; margin-bottom:12px;">
    <div>
      <div style="font-size:11px; color:#0f766e; font-weight:800;">RECOMMENDED PLAN DETAILS</div>
      <div style="font-size:18px; font-weight:900; color:#0f172a;">推奨プラン詳細：{_html.escape(rec_s["name"])}</div>
    </div>
    <div style="text-align:right; font-variant-numeric:tabular-nums;">
      <div style="font-size:18px; font-weight:900; color:#0f766e;">{plbl} ¥{rec_m["price"]:,}（税込 ¥{rec_m["price_inc_tax"]:,}）</div>
      <div style="font-size:11px; color:#475569;">{rec_m["order_qty"]:,}セット税込総額：<b>¥{rec_m["order_sales_inc_tax"]:,}</b></div>
    </div>
  </div>

  <div style="margin-bottom:10px; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; background:#f8fafc; padding:8px 12px; border-radius:8px; border:1px solid #e2e8f0;">
    <div><span style="font-size:11px; font-weight:800; color:#334155; margin-right:8px;">🏢 備蓄ガイドライン基本4要素充足：</span>{guide_pills}</div>
    <div style="font-size:11px; color:#475569;">包材：<b>{_html.escape(rec_s.get("pack_name", ""))}</b> ／ 全{rec_m["item_kinds"]}種（{rec_m["total_pcs"]}点）</div>
  </div>

  <table style="width:100%; border-collapse:collapse; font-size:11px;">
    <thead>
      <tr style="background:#f1f5f9;">
        <th style="padding:6px; border:1px solid #cbd5e1; width:5%;">No.</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:14%;">カテゴリ</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:31%;">商品名</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:7%;">数量</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:31%;">特徴・ポイント</th>
        <th style="padding:6px; border:1px solid #cbd5e1; width:12%;">保存目安</th>
      </tr>
    </thead>
    <tbody>
      {detail_rows}
    </tbody>
  </table>

  <div style="margin-top:12px; padding:9px 12px; background:#f0fdfa; border:1px solid #99f6e4; border-radius:8px; font-size:11px; color:#115e59;">
    <b>■ ご提案ポイント・ヒアリング整理</b><br>
    {_html.escape(rec_s.get("memo", "") or "ご予算・用途に合わせて最適化いたしました。")} ／ {_html.escape(pmeta.get("hearing_memo", ""))}
  </div>
  {ev_block_html}
</div>
</body>
</html>"""


def build_submission_zip_bytes(
    proposal_name: str,
    a4_html_bytes: bytes,
    excel_bytes: bytes,
    excel_fname: str,
    share_ok_evidences: list[dict],
    *,
    evidence_dir: str = "",
) -> bytes:
    """遅延生成：A4提案書HTML＋Excel＋社外提出OKの試験データのみを提出用リネームしてZIP化"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        safe_p = sanitize_fname_token(proposal_name)
        zf.writestr(f"00_A4企画提案書_{safe_p}.html", a4_html_bytes)
        zf.writestr(f"00_{excel_fname}", excel_bytes)
        for idx, ev in enumerate(share_ok_evidences or [], 1):
            if not ev.get("external_share_ok", True) or ev.get("needs_recheck", False):
                continue
            p_tok = sanitize_fname_token(ev.get("product_name", ev.get("sku", "")))
            f_tok = sanitize_fname_token(ev.get("field_label", "試験書"))
            fn = str(ev.get("file_name", "") or "")
            local_p = os.path.join(evidence_dir, os.path.basename(fn)) if (evidence_dir and fn) else ""
            if local_p and os.path.exists(local_p):
                ext = os.path.splitext(local_p)[1] or ".pdf"
                with open(local_p, "rb") as fp:
                    zf.writestr(f"{idx:02d}_{p_tok}_{f_tok}{ext}", fp.read())
            else:
                sample_body = (
                    f"【試験成績書・仕様エビデンス参照メモ】\n"
                    f"対象品番：{', '.join(ev.get('target_skus') or [ev.get('sku', '')])}\n"
                    f"商品名　：{ev.get('product_name', '')}\n"
                    f"項目　　：{ev.get('field_label', '')}\n"
                    f"試験年月：{ev.get('test_date', '—')}\n"
                    f"結果　　：{ev.get('value', '')}\n"
                    f"原本URL ：{ev.get('pdf_url', '未登録')}\n"
                ).encode("utf-8-sig")
                zf.writestr(f"{idx:02d}_{p_tok}_{f_tok}_参照メモ.txt", sample_body)
    return buf.getvalue()


def build_multi_bom_excel_bytes(bom_metrics_list: list[tuple[dict, dict]], company_obj: dict) -> bytes:
    """部材見積 A/B/C複数案まとめExcel（仕入単価・原価・工賃・物流費は完全カット）"""
    wb = openpyxl.Workbook()
    f_title = Font(name="Yu Gothic", size=14, bold=True, color="FFFFFF")
    f_hdr = Font(name="Yu Gothic", size=10, bold=True, color="0F172A")
    f_body = Font(name="Yu Gothic", size=10, color="1E293B")
    f_price = Font(name="Yu Gothic", size=12, bold=True, color="0F766E")
    fill_top = PatternFill("solid", fgColor="0F766E")
    fill_hdr = PatternFill("solid", fgColor="F1F5F9")
    thin = Side(style="thin", color="CBD5E1")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws0 = wb.active
    ws0.title = "部材仕様比較一覧"
    _apply_excel_a4_landscape(ws0)
    last_col = max(4, 1 + len(bom_metrics_list))
    ws0.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    pref = f"{company_obj['name']} 様向け " if company_obj.get("id") != "STD" else ""
    ws0.cell(row=1, column=1, value=f"{pref}OEMオリジナル仕様 ご比較提案書（全{len(bom_metrics_list)}案）")
    ws0.cell(row=1, column=1).font = f_title
    ws0.cell(row=1, column=1).fill = fill_top
    ws0.cell(row=1, column=1).alignment = Alignment(horizontal="center", vertical="center")
    ws0.row_dimensions[1].height = 28

    ws0.cell(row=3, column=1, value="項目").font = f_hdr
    ws0.cell(row=3, column=1).fill = fill_hdr
    ws0.cell(row=3, column=1).border = bd
    for idx_m, (po, _pm) in enumerate(bom_metrics_list):
        c = ws0.cell(row=3, column=2 + idx_m, value=po["name"])
        c.font = f_hdr
        c.fill = fill_hdr
        c.border = bd
        c.alignment = Alignment(horizontal="center", vertical="center")

    def _pub_cat(pm, cat_k):
        hits = [x for x in pm["parts_detail"] if x["cat"] == cat_k]
        return " ＋ ".join(f"{x['name']} ×{x['qty']}{x['unit']}" for x in hits) if hits else "—"

    spec_defs = [
        ("おすすめ", lambda po, pm: "★ おすすめ" if po.get("is_recommended") else "—"),
        ("ご提供単価（1個・税別）", lambda po, pm: f"¥{pm['sell_price']:,}"),
        ("1回あたり目安", lambda po, pm: f"約¥{pm['sell_per_use']:,.1f}"),
        ("仕様回数", lambda po, pm: f"{pm['use_count']}回分"),
        ("想定ロット合計", lambda po, pm: f"{pm['lot_qty']:,}個 ／ ¥{pm['lot_sales_total']:,}"),
        ("凝固剤", lambda po, pm: _pub_cat(pm, "coagulant")),
        ("処理袋", lambda po, pm: _pub_cat(pm, "bag")),
        ("防臭袋・付属", lambda po, pm: _pub_cat(pm, "odor_bag")),
        ("化粧箱・外装", lambda po, pm: _pub_cat(pm, "box")),
        ("取説・ラベル", lambda po, pm: _pub_cat(pm, "print")),
        ("提案ポイント", lambda po, pm: po.get("memo", "") or "—"),
    ]
    for r_i, (lbl, fn) in enumerate(spec_defs):
        rr = 4 + r_i
        ws0.cell(row=rr, column=1, value=lbl).font = f_hdr
        ws0.cell(row=rr, column=1).border = bd
        for idx_m, (po, pm) in enumerate(bom_metrics_list):
            c = ws0.cell(row=rr, column=2 + idx_m, value=fn(po, pm))
            c.font = f_price if r_i in (0, 1) else f_body
            c.border = bd
            c.alignment = Alignment(horizontal="center" if r_i < 5 else "left", vertical="center", wrap_text=True)

    ws0.column_dimensions["A"].width = 22
    for idx_m in range(len(bom_metrics_list)):
        ws0.column_dimensions[openpyxl.utils.get_column_letter(2 + idx_m)].width = 30
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_bom_followup_email(bom_metrics_list: list[tuple[dict, dict]], company_obj: dict, *, tone: str = "formal") -> tuple[str, str]:
    comp_nm = company_obj["name"] if company_obj.get("id") != "STD" else "〇〇株式会社"
    n = len(bom_metrics_list)
    if tone == "followup":
        subject = f"【お礼・ご提案】オリジナル防災トイレOEM仕様 {n}案ご比較資料の送付（{comp_nm} 様）"
        lead = f"{comp_nm}\nご担当者様\n\n本日はお打ち合わせのお時間をいただき誠にありがとうございました。\nご希望条件に合わせて部材構成を比較いただける {n}案 をお送りいたします。"
    else:
        subject = f"【ご提案】オリジナル防災トイレOEM仕様 {n}案比較ご提案書のご案内（{comp_nm} 様）"
        lead = f"{comp_nm}\nご担当者様\n\nいつも大変お世話になっております。\nオリジナル防災トイレのOEM仕様につきまして、グレード別に比較いただける {n}案 をご提案申し上げます。"
    blocks = []
    for po, pm in bom_metrics_list:
        pub = "／".join(f"{x['name'].split('（')[0]}×{x['qty']}" for x in pm["parts_detail"] if x["cat"] not in ("labor", "logistics"))
        rec = " 【★おすすめ】" if po.get("is_recommended") else ""
        blocks.append(
            f"■ {po['name']}{rec}\n"
            f"　・ご提供単価：¥{pm['sell_price']:,}（税別・1回あたり 約¥{pm['sell_per_use']:,.1f}）\n"
            f"　・想定ロット：{pm['lot_qty']:,}個（合計 ¥{pm['lot_sales_total']:,}・税別）\n"
            f"　・採用仕様　：{pub}"
        )
    closing = "\n\n凝固剤や処理袋のグレード変更・オリジナル化粧箱印刷等も柔軟に調整可能です。\nご確認のほどよろしくお願い申し上げます。"
    return subject, lead + "\n\n" + "\n\n".join(blocks) + closing
