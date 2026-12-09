"""Excel 出力および営業会議 比較シート（データ構築・HTML・Excel）の純粋関数群。

Streamlit に依存せず単体テスト可能な形で提供する。
"""

import io
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from core.normalizers import clean_num
from core.sales_calc import _extract_top5_and_other


def generate_excel_bytes(data_df, title_str):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        data_df.to_excel(writer, index=False, sheet_name=str(title_str)[:30])
    return output.getvalue()


def build_meeting_comparison_card_data(cust, cid, cur_m, ly_m, next_m, prev_fy, tgt_y, tgt_m, next_y, next_m_val, f_year, saved_dict=None):
    c_cur = cur_m[cur_m["得意先名"] == cust] if not cur_m.empty else pd.DataFrame()
    c_ly = ly_m[ly_m["得意先名"] == cust] if not ly_m.empty else pd.DataFrame()
    c_next = next_m[next_m["得意先名"] == cust] if not next_m.empty else pd.DataFrame()
    c_prev_fy = prev_fy[prev_fy["得意先名"] == cust] if not prev_fy.empty else pd.DataFrame()

    ly_rows, ly_other, ly_total = _extract_top5_and_other(c_ly)
    cur_rows, cur_other, cur_total = _extract_top5_and_other(c_cur)

    saved_cust_data = (saved_dict or {}).get(cust, {})
    if "custom_next_rows" in saved_cust_data:
        raw_saved = saved_cust_data["custom_next_rows"] or []
        next_rows = []
        for r in raw_saved[:5]:
            sk = str(r.get("sku", "") or "").strip()
            if sk in ["None", "nan"]:
                sk = ""
            p = int(clean_num(r.get("price", 0)))
            q = int(clean_num(r.get("qty", 0)))
            a = int(clean_num(r.get("amt", 0)))
            next_rows.append({"sku": sk, "price": p, "qty": q, "amt": a})
        while len(next_rows) < 5:
            next_rows.append({"sku": "", "price": 0, "qty": 0, "amt": 0})
        next_other = int(clean_num(saved_cust_data.get("custom_next_other", 0)))
        next_row_sum = sum(int(r["amt"]) for r in next_rows if r.get("sku") != "" or int(r.get("amt", 0)) > 0)
        next_total = next_row_sum + next_other
    else:
        next_rows, next_other, next_total = _extract_top5_and_other(c_next)

    prev_fy_total = int(c_prev_fy["金額"].sum()) if not c_prev_fy.empty else 0
    yoy_rate = f"{int(round(cur_total / ly_total * 100))}%" if ly_total > 0 else "-"
    next_yoy_rate = f"{int(round(next_total / prev_fy_total * 100))}%" if prev_fy_total > 0 else "0%"

    if not c_next.empty and "日付_dt" in c_next.columns and c_next["日付_dt"].notna().any():
        as_of_str = f"{next_y}年{next_m_val}月{c_next['日付_dt'].max().day}日現在"
    else:
        as_of_str = f"{next_y}年{next_m_val}月現在"

    return {
        "cust_name": cust, "cust_id": cid,
        "ly_label": f"{tgt_y - 1}年{tgt_m}月実績", "cur_label": f"{tgt_y}年{tgt_m}月実績",
        "next_label": f"{next_y}年{next_m_val}月売上進捗", "prev_fy_label": f"{next_y - 1}年{next_m_val}月度実績",
        "as_of_label": as_of_str, "ly_rows": ly_rows, "ly_other": ly_other, "ly_total": ly_total,
        "cur_rows": cur_rows, "cur_other": cur_other, "cur_total": cur_total, "yoy_rate": yoy_rate,
        "next_rows": next_rows, "next_other": next_other, "next_total": next_total,
        "prev_fy_total": prev_fy_total, "next_yoy_rate": next_yoy_rate,
        "activity_text": saved_cust_data.get("activity", ""), "plan_text": saved_cust_data.get("plan", "")
    }


def render_meeting_card_html(card):
    def fmt_row_v(r_obj, key):
        sk = str(r_obj.get("sku", "")).strip()
        v = r_obj.get(key)
        if key == "sku":
            return sk if sk else "&nbsp;"
        if not sk and (v is None or v == 0 or v == ""):
            return "&nbsp;"
        if v is None or v == "" or (isinstance(v, float) and pd.isna(v)):
            return "&nbsp;"
        return f"{int(v):,}" if isinstance(v, (int, float)) else str(v)

    top_rows_list = []
    for i in range(5):
        lr, cr = card["ly_rows"][i], card["cur_rows"][i]
        top_rows_list.append(
            f"<tr><td style='border:1px solid #333; padding:2px 4px; text-align:center; font-size:11px;'>{fmt_row_v(lr, 'sku')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(lr, 'price')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(lr, 'qty')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(lr, 'amt')}</td>"
            f"<td style='border:1px solid #333; border-left:2px solid #111; padding:2px 4px; text-align:center; font-size:11px;'>{fmt_row_v(cr, 'sku')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(cr, 'price')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(cr, 'qty')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(cr, 'amt')}</td></tr>"
        )
    act_html = str(card.get("activity_text", "")).replace("\n", "<br>") if card.get("activity_text") else "&nbsp;"
    plan_html = str(card.get("plan_text", "")).replace("\n", "<br>") if card.get("plan_text") else "&nbsp;"

    next_rows_list = []
    for i in range(5):
        nr = card["next_rows"][i]
        extra_td = f"<td colspan='4' rowspan='7' style='border:1px solid #333; border-left:2px solid #111; padding:4px 6px; vertical-align:top; font-size:11px; text-align:left;'>{act_html}</td>" if i == 0 else ""
        next_rows_list.append(
            f"<tr><td style='border:1px solid #333; padding:2px 4px; text-align:center; font-size:11px;'>{fmt_row_v(nr, 'sku')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(nr, 'price')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(nr, 'qty')}</td>"
            f"<td style='border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;'>{fmt_row_v(nr, 'amt')}</td>{extra_td}</tr>"
        )

    raw_html = f"""
<div style="border:1px solid #94a3b8; padding:10px; background:#ffffff; margin-bottom:14px; font-family:'Yu Gothic','Meiryo',sans-serif; color:#111;">
<div style="display:flex; justify-content:space-between; align-items:baseline; margin-bottom:6px;">
<span style="font-size:15px; font-weight:bold; text-decoration:underline;">{card['cust_name']}</span>
<span style="font-size:12px; color:#333; margin-right:35%;">{card['cust_id']}</span>
</div>
<table style="width:100%; border-collapse:collapse; table-layout:fixed; margin-bottom:2px;">
<thead>
<tr style="background:#f8fafc;">
<th colspan="4" style="border:1px solid #333; padding:2px 5px; text-align:left; font-size:11px;">{card['ly_label']}</th>
<th colspan="4" style="border:1px solid #333; border-left:2px solid #111; padding:2px 5px; text-align:left; font-size:11px;">{card['cur_label']}</th>
</tr>
<tr style="background:#f1f5f9;">
<th style="border:1px solid #333; padding:2px; font-size:11px; width:14%;">品番</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:10%;">単価</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:10%;">数量</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:16%;">金額</th>
<th style="border:1px solid #333; border-left:2px solid #111; padding:2px; font-size:11px; width:14%;">品番</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:10%;">単価</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:10%;">数量</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:16%;">金額</th>
</tr>
</thead>
<tbody>
{''.join(top_rows_list)}
<tr>
<td colspan="3" style="border:1px solid #333; padding:2px 5px; text-align:left; font-size:11px;">その他</td><td style="border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;">{card['ly_other']:,}</td>
<td colspan="3" style="border:1px solid #333; border-left:2px solid #111; padding:2px 5px; text-align:left; font-size:11px;">その他</td><td style="border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;">{card['cur_other']:,}</td>
</tr>
<tr style="font-weight:bold; background:#f8fafc;">
<td colspan="3" style="border:1px solid #333; padding:2px 5px; text-align:left; font-size:11px;">合計</td><td style="border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;">{card['ly_total']:,}</td>
<td colspan="3" style="border:1px solid #333; border-left:2px solid #111; padding:2px 5px; text-align:left; font-size:11px;">合計</td><td style="border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;">{card['cur_total']:,}</td>
</tr>
</tbody>
</table>
<div style="text-align:right; font-size:11px; font-weight:bold; margin-bottom:8px; padding-right:4px;">昨対比 &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; {card['yoy_rate']}</div>
<table style="width:100%; border-collapse:collapse; table-layout:fixed;">
<thead>
<tr style="background:#f8fafc;">
<th colspan="4" style="border:1px solid #333; padding:2px 5px; text-align:left; font-size:11px;">{card['next_label']}</th>
<th colspan="4" style="border:1px solid #333; border-left:2px solid #111; padding:2px 5px; text-align:left; font-size:11px;">この1ヶ月の主な営業活動</th>
</tr>
<tr style="background:#f1f5f9;">
<th style="border:1px solid #333; padding:2px; font-size:11px; width:14%;">品番</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:10%;">単価</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:10%;">数量</th><th style="border:1px solid #333; padding:2px; font-size:11px; width:16%;">金額</th>
<th colspan="4" style="border:1px solid #333; border-left:2px solid #111; padding:0; height:2px;"></th>
</tr>
</thead>
<tbody>
{''.join(next_rows_list)}
<tr><td colspan="3" style="border:1px solid #333; padding:2px 5px; text-align:left; font-size:11px;">その他</td><td style="border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;">{card['next_other']:,}</td></tr>
<tr style="font-weight:bold; background:#f8fafc;"><td colspan="3" style="border:1px solid #333; padding:2px 5px; text-align:left; font-size:11px;">合計</td><td style="border:1px solid #333; padding:2px 4px; text-align:right; font-size:11px;">{card['next_total']:,}</td></tr>
<tr>
<td colspan="4" style="border:1px solid #333; padding:4px 6px; vertical-align:top; height:68px; font-size:11px;"><div style="color:#64748b; font-size:10px;">【今後の予定】</div><div>{plan_html}</div></td>
<td colspan="4" style="border:1px solid #333; border-left:2px solid #111; padding:4px 6px; vertical-align:top; font-size:11px;">
<div style="display:flex; justify-content:space-between;"><span>{card['prev_fy_label']}</span><span>{card['prev_fy_total']:,}</span></div>
<div style="display:flex; justify-content:space-between;"><span>{card['as_of_label']}</span><span>{card['next_total']:,}</span></div>
<div style="display:flex; justify-content:space-between; font-weight:bold;"><span>昨対進捗</span><span>{card['next_yoy_rate']}</span></div>
</td>
</tr>
</tbody>
</table>
</div>
"""
    return "\n".join(line.strip() for line in raw_html.splitlines() if line.strip())


def generate_meeting_comparison_excel(cards_data, tgt_ym):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "上位社売上比較シート"
    font_b = Font(name="Yu Gothic", size=10, bold=True)
    font_m = Font(name="Yu Gothic", size=9)
    thin = Side(style='thin', color='333333')
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    fill_h = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    for col_idx, width_val in {1: 15, 2: 9, 3: 9, 4: 14, 5: 15, 6: 9, 7: 9, 8: 14, 9: 4, 10: 15, 11: 9, 12: 9, 13: 14, 14: 15, 15: 9, 16: 9, 17: 14}.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width_val

    for idx, c in enumerate(cards_data):
        grid_r, grid_c = idx // 2, idx % 2
        base_r, base_c = 2 + grid_r * 26, 1 + grid_c * 9
        ws.cell(row=base_r, column=base_c, value=c["cust_name"]).font = Font(name="Yu Gothic", size=11, bold=True, underline="single")
        ws.cell(row=base_r, column=base_c + 2, value=c["cust_id"]).font = font_m

        r_top = base_r + 1
        ws.cell(row=r_top, column=base_c, value=c["ly_label"]).font = font_b
        ws.cell(row=r_top, column=base_c + 4, value=c["cur_label"]).font = font_b
        for h_i, h_t in enumerate(["品番", "単価", "数量", "金額", "品番", "単価", "数量", "金額"]):
            cell = ws.cell(row=r_top + 1, column=base_c + h_i, value=h_t)
            cell.font = font_b
            cell.border = bd
            cell.fill = fill_h
            cell.alignment = Alignment(horizontal="center")

        for i in range(5):
            curr_row = r_top + 2 + i
            lr, cr = c["ly_rows"][i], c["cur_rows"][i]
            l_empty = not str(lr.get("sku", "")).strip() and int(lr.get("amt") or 0) == 0
            c_empty = not str(cr.get("sku", "")).strip() and int(cr.get("amt") or 0) == 0
            vals = [
                None if l_empty else lr["sku"], None if l_empty else lr["price"], None if l_empty else lr["qty"], None if l_empty else lr["amt"],
                None if c_empty else cr["sku"], None if c_empty else cr["price"], None if c_empty else cr["qty"], None if c_empty else cr["amt"]
            ]
            for v_i, v_val in enumerate(vals):
                cell = ws.cell(row=curr_row, column=base_c + v_i, value=v_val)
                cell.font = font_m
                cell.border = bd
                if v_i in [1, 2, 3, 5, 6, 7] and isinstance(v_val, (int, float)):
                    cell.number_format = '#,##0'

        r_oth, r_tot = r_top + 7, r_top + 8
        ws.cell(row=r_oth, column=base_c, value="その他").font = font_m
        ws.cell(row=r_oth, column=base_c + 3, value=c["ly_other"]).number_format = '#,##0'
        ws.cell(row=r_oth, column=base_c + 4, value="その他").font = font_m
        ws.cell(row=r_oth, column=base_c + 7, value=c["cur_other"]).number_format = '#,##0'
        ws.cell(row=r_tot, column=base_c, value="合計").font = font_b
        ws.cell(row=r_tot, column=base_c + 3, value=c["ly_total"]).number_format = '#,##0'
        ws.cell(row=r_tot, column=base_c + 4, value="合計").font = font_b
        ws.cell(row=r_tot, column=base_c + 7, value=c["cur_total"]).number_format = '#,##0'
        for h_i in range(8):
            ws.cell(row=r_oth, column=base_c + h_i).border = bd
            ws.cell(row=r_tot, column=base_c + h_i).border = bd

        ws.cell(row=r_tot + 1, column=base_c + 5, value="昨対比").font = font_b
        c_yoy = ws.cell(row=r_tot + 1, column=base_c + 7, value=c["yoy_rate"])
        c_yoy.font = font_b
        c_yoy.alignment = Alignment(horizontal="right")

        r_nx = r_tot + 2
        ws.cell(row=r_nx, column=base_c, value=c["next_label"]).font = font_b
        ws.cell(row=r_nx, column=base_c + 4, value="この1ヶ月の主な営業活動").font = font_b
        for h_i, h_t in enumerate(["品番", "単価", "数量", "金額"]):
            cell = ws.cell(row=r_nx + 1, column=base_c + h_i, value=h_t)
            cell.font = font_b
            cell.border = bd
            cell.fill = fill_h
            cell.alignment = Alignment(horizontal="center")

        for i in range(5):
            curr_row = r_nx + 2 + i
            nr = c["next_rows"][i]
            n_empty = not str(nr.get("sku", "")).strip() and int(nr.get("amt") or 0) == 0
            n_vals = [None, None, None, None] if n_empty else [nr["sku"], nr["price"], nr["qty"], nr["amt"]]
            for v_i, v_val in enumerate(n_vals):
                cell = ws.cell(row=curr_row, column=base_c + v_i, value=v_val)
                cell.font = font_m
                cell.border = bd
                if v_i in [1, 2, 3] and isinstance(v_val, (int, float)):
                    cell.number_format = '#,##0'

        ws.merge_cells(start_row=r_nx + 1, start_column=base_c + 4, end_row=r_nx + 8, end_column=base_c + 7)
        act_c = ws.cell(row=r_nx + 1, column=base_c + 4, value=c.get("activity_text", ""))
        act_c.font = font_m
        act_c.alignment = Alignment(vertical="top", wrap_text=True)
        for rr in range(r_nx + 1, r_nx + 9):
            for cc in range(base_c + 4, base_c + 8):
                ws.cell(row=rr, column=cc).border = bd

        r_nx_oth, r_nx_tot, r_bot = r_nx + 7, r_nx + 8, r_nx + 9
        ws.cell(row=r_nx_oth, column=base_c, value="その他").font = font_m
        ws.cell(row=r_nx_oth, column=base_c + 3, value=c["next_other"]).number_format = '#,##0'
        ws.cell(row=r_nx_tot, column=base_c, value="合計").font = font_b
        ws.cell(row=r_nx_tot, column=base_c + 3, value=c["next_total"]).number_format = '#,##0'
        for h_i in range(4):
            ws.cell(row=r_nx_oth, column=base_c + h_i).border = bd
            ws.cell(row=r_nx_tot, column=base_c + h_i).border = bd

        ws.merge_cells(start_row=r_bot, start_column=base_c, end_row=r_bot + 2, end_column=base_c + 3)
        pln_c = ws.cell(row=r_bot, column=base_c, value=f"【今後の予定】\n{c.get('plan_text', '')}")
        pln_c.font = font_m
        pln_c.alignment = Alignment(vertical="top", wrap_text=True)
        for rr in range(r_bot, r_bot + 3):
            for cc in range(base_c, base_c + 4):
                ws.cell(row=rr, column=cc).border = bd

        ws.cell(row=r_bot, column=base_c + 4, value=c["prev_fy_label"]).font = font_m
        ws.cell(row=r_bot, column=base_c + 7, value=c["prev_fy_total"]).number_format = '#,##0'
        ws.cell(row=r_bot + 1, column=base_c + 4, value=c["as_of_label"]).font = font_m
        ws.cell(row=r_bot + 1, column=base_c + 7, value=c["next_total"]).number_format = '#,##0'
        ws.cell(row=r_bot + 2, column=base_c + 4, value="昨対進捗").font = font_b
        c_nyoy = ws.cell(row=r_bot + 2, column=base_c + 7, value=c["next_yoy_rate"])
        c_nyoy.font = font_b
        c_nyoy.alignment = Alignment(horizontal="right")
        for rr in range(r_bot, r_bot + 3):
            for cc in range(base_c + 4, base_c + 8):
                ws.cell(row=rr, column=cc).border = bd

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def generate_meeting_top_cust_excel(res_df, title_str):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        res_df.to_excel(writer, index=False, sheet_name="上位客先実績")
    return out.getvalue()
