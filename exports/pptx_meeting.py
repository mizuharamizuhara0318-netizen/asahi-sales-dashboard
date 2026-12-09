"""営業会議ダッシュボードの PowerPoint (.pptx) 一括出力モジュール。

Streamlit に依存せず単体テスト可能な形で提供する。
"""

import io
import pandas as pd

from core.normalizers import _now_jst_safe


def generate_sales_meeting_pptx(
    period_label,
    tgt_ym_label,
    staff_label,
    kpi_dict,
    staff_df,
    top_cust_df,
    up_cust_df,
    down_cust_df,
    new_prod_df,
    inv_alert_df,
    shortage_cnt,
    reorder_cnt,
    cards_data,
):
    """営業会議ダッシュボードの主要5テーマを16:9 PowerPoint (.pptx) で一括出力する"""
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import MSO_SHAPE

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    NAVY = RGBColor(0x0F, 0x17, 0x2A)
    BLUE = RGBColor(0x1E, 0x3A, 0x8A)
    ACCENT = RGBColor(0x25, 0x63, 0xEB)
    SLATE = RGBColor(0x47, 0x55, 0x69)
    DARK = RGBColor(0x11, 0x18, 0x27)
    LIGHT_BG = RGBColor(0xF8, 0xFA, 0xFC)
    ZEBRA_BG = RGBColor(0xF1, 0xF5, 0xF9)
    BORDER_C = RGBColor(0xCB, 0xD5, 0xE1)
    RED = RGBColor(0xDC, 0x26, 0x26)
    GREEN = RGBColor(0x15, 0x80, 0x3D)
    ORANGE = RGBColor(0xC2, 0x41, 0x0C)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    SOFT_RED = RGBColor(0xFE, 0xF2, 0xF2)
    SOFT_GREEN = RGBColor(0xF0, 0xFD, 0xF4)
    SOFT_BLUE = RGBColor(0xEF, 0xF6, 0xFF)
    FONT_JP = "Meiryo"

    now_str = _now_jst_safe().strftime("%Y/%m/%d %H:%M")

    def _add_slide_header(slide, title_txt, subtitle_txt="", page_no=1):
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.72))
        bar.fill.solid()
        bar.fill.fore_color.rgb = BLUE
        bar.line.fill.background()
        tf = bar.text_frame
        tf.margin_left = Inches(0.4)
        tf.margin_top = Inches(0.1)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        r1 = p.add_run()
        r1.text = title_txt
        r1.font.name = FONT_JP
        r1.font.size = Pt(18)
        r1.font.bold = True
        r1.font.color.rgb = WHITE
        if subtitle_txt:
            r2 = p.add_run()
            r2.text = f"   |   {subtitle_txt}"
            r2.font.name = FONT_JP
            r2.font.size = Pt(11.5)
            r2.font.color.rgb = RGBColor(0xDB, 0xEA, 0xFE)

        # Footer
        ft = slide.shapes.add_textbox(Inches(0.4), Inches(7.15), Inches(12.533), Inches(0.28))
        fp = ft.text_frame.paragraphs[0]
        fp.alignment = PP_ALIGN.RIGHT
        fr = fp.add_run()
        fr.text = f"旭電機化成 営業会議資料  |  期間: {period_label}  |  対象: {staff_label}  |  出力: {now_str}  |  P.{page_no}"
        fr.font.name = FONT_JP
        fr.font.size = Pt(8.5)
        fr.font.color.rgb = SLATE

    def _style_table_cell(cell, text_val, font_size=9.5, bold=False, color=DARK, bg_color=None, align=PP_ALIGN.RIGHT):
        cell.text = ""
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.06)
        cell.margin_right = Inches(0.06)
        cell.margin_top = Inches(0.03)
        cell.margin_bottom = Inches(0.03)
        if bg_color is not None:
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_color
        p = cell.text_frame.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = str(text_val)
        run.font.name = FONT_JP
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = color

    def _add_styled_table(slide, df_tbl, left_in, top_in, width_in, height_in, col_widths_in, col_aligns, header_bg=BLUE, font_size=9.0, max_rows=15):
        show = df_tbl.head(max_rows).reset_index(drop=True)
        n_rows = len(show) + 1
        n_cols = len(show.columns)
        tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in))
        tbl = tbl_shape.table
        for ci, w_in in enumerate(col_widths_in):
            tbl.columns[ci].width = Inches(w_in)
        for ci, cname in enumerate(show.columns):
            _style_table_cell(tbl.cell(0, ci), cname, font_size=font_size, bold=True, color=WHITE, bg_color=header_bg, align=PP_ALIGN.CENTER)

        signed_set = {"増減", "増減額", "目標差額", "見込目標差額", "発注検討差"}
        for ri, row in show.iterrows():
            is_tot_row = any(str(row.get(c, "")) == "合計" for c in ("担当者", "客先名", "得意先名"))
            row_bg = SOFT_BLUE if is_tot_row else (WHITE if ri % 2 == 0 else ZEBRA_BG)
            for ci, cname in enumerate(show.columns):
                v = row[cname]
                if isinstance(v, (int, float)) and not pd.isna(v) and cname not in ("順位", "番号"):
                    v_str = f"{int(v):+,}" if cname in signed_set else f"{int(v):,}"
                else:
                    v_str = "" if pd.isna(v) else str(v)
                v_str = v_str.replace("🚨 ", "").replace("⚠️ ", "").replace("✅ ", "")
                is_neg = (isinstance(v, (int, float)) and not pd.isna(v) and v < 0) or v_str.startswith("-")
                is_good = (cname in ("目標達成率", "見込達成率(残含)") and isinstance(row[cname], str) and ("✅" in row[cname])) or (cname in ("増減", "増減額") and isinstance(v, (int, float)) and v > 0)
                txt_col = RED if is_neg else (GREEN if is_good else DARK)
                _style_table_cell(
                    tbl.cell(ri + 1, ci),
                    v_str,
                    font_size=font_size,
                    bold=(is_tot_row or is_neg or is_good),
                    color=txt_col,
                    bg_color=row_bg,
                    align=col_aligns[ci],
                )
        return tbl

    def _add_kpi_box(slide, left_in, top_in, w_in, h_in, title_s, main_val, sub_val, accent_rgb):
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in))
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = BORDER_C
        box.line.width = Pt(1)
        strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left_in), Inches(top_in), Inches(w_in), Inches(0.08))
        strip.fill.solid()
        strip.fill.fore_color.rgb = accent_rgb
        strip.line.fill.background()

        tb = slide.shapes.add_textbox(Inches(left_in + 0.14), Inches(top_in + 0.14), Inches(w_in - 0.28), Inches(h_in - 0.22))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        r1 = p1.add_run()
        r1.text = title_s
        r1.font.name = FONT_JP
        r1.font.size = Pt(10.5)
        r1.font.bold = True
        r1.font.color.rgb = SLATE

        p2 = tf.add_paragraph()
        p2.space_before = Pt(4)
        r2 = p2.add_run()
        r2.text = main_val
        r2.font.name = FONT_JP
        r2.font.size = Pt(20)
        r2.font.bold = True
        r2.font.color.rgb = accent_rgb

        p3 = tf.add_paragraph()
        p3.space_before = Pt(4)
        r3 = p3.add_run()
        r3.text = sub_val
        r3.font.name = FONT_JP
        r3.font.size = Pt(9.5)
        r3.font.color.rgb = DARK

    page_num = 1

    # ==================== SLIDE 1: 表紙 ＆ エグゼクティブKPIサマリー ====================
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(2.05))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = NAVY
    bg1.line.fill.background()

    tb_t = s1.shapes.add_textbox(Inches(0.55), Inches(0.32), Inches(12.2), Inches(1.55))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    pt1 = tf_t.paragraphs[0]
    rt1 = pt1.add_run()
    rt1.text = "営業会議 売上・進捗レポート"
    rt1.font.name = FONT_JP
    rt1.font.size = Pt(30)
    rt1.font.bold = True
    rt1.font.color.rgb = WHITE

    pt2 = tf_t.add_paragraph()
    pt2.space_before = Pt(8)
    rt2 = pt2.add_run()
    rt2.text = f"対象期間：{period_label}   ｜   対象：{staff_label}   ｜   作成日時：{now_str}"
    rt2.font.name = FONT_JP
    rt2.font.size = Pt(13.5)
    rt2.font.color.rgb = RGBColor(0xBF, 0xDB, 0xFE)

    k_sales = int(kpi_dict.get("sales", 0))
    k_tgt = int(kpi_dict.get("target", 0))
    k_ach = kpi_dict.get("ach_str", "-")
    k_bl = int(kpi_dict.get("backlog", 0))
    k_fc = int(kpi_dict.get("forecast", k_sales + k_bl))
    k_fc_ach = kpi_dict.get("fc_ach_str", "-")
    k_yoy = kpi_dict.get("yoy_str", "-")
    k_yoy_diff = int(kpi_dict.get("yoy_diff", 0))
    k_prof = int(kpi_dict.get("profit", 0))
    k_margin = kpi_dict.get("margin_str", "-")
    k_custs = int(kpi_dict.get("cust_cnt", 0))

    kpi_cards_spec = [
        ("確定売上合計", f"¥{k_sales:,}", f"目標: ¥{k_tgt:,} (差: {k_sales - k_tgt:+,})", BLUE),
        ("目標達成率", k_ach, f"通期進捗: {kpi_dict.get('ytd_ach_str', '-')}", GREEN if (k_tgt > 0 and k_sales >= k_tgt) else ACCENT),
        ("着地見込 (未出荷残含)", f"¥{k_fc:,}", f"未出荷残: +¥{k_bl:,} / 見込率 {k_fc_ach}", ORANGE if k_bl > 0 else SLATE),
        ("前年同期比", k_yoy, f"前年差: {k_yoy_diff:+,} 円", GREEN if k_yoy_diff >= 0 else RED),
        ("粗利額 / 粗利率", f"¥{k_prof:,}", f"粗利率: {k_margin}  |  取引: {k_custs:,}社", GREEN),
    ]
    for ki, (kt, kv, ks, kc) in enumerate(kpi_cards_spec):
        _add_kpi_box(s1, 0.45 + ki * 2.52, 2.35, 2.38, 1.65, kt, kv, ks, kc)

    # Executive highlights box
    hl_box = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), Inches(4.3), Inches(12.43), Inches(2.55))
    hl_box.fill.solid()
    hl_box.fill.fore_color.rgb = LIGHT_BG
    hl_box.line.color.rgb = BORDER_C
    hl_tb = s1.shapes.add_textbox(Inches(0.68), Inches(4.44), Inches(11.95), Inches(2.28))
    hl_tf = hl_tb.text_frame
    hl_tf.word_wrap = True
    hp0 = hl_tf.paragraphs[0]
    hr0 = hp0.add_run()
    hr0.text = "■ 本日の注目トピック（自動抽出サマリー）"
    hr0.font.name = FONT_JP
    hr0.font.size = Pt(13)
    hr0.font.bold = True
    hr0.font.color.rgb = BLUE

    bullet_lines = []
    if up_cust_df is not None and not up_cust_df.empty:
        r0 = up_cust_df.iloc[0]
        bullet_lines.append(f"【大幅伸長】 {r0['得意先名']}：前年比 {r0['前年比']}（{int(r0['増減額']):+,}円 ／ 当年 ¥{int(r0['当年売上']):,}）")
    if down_cust_df is not None and not down_cust_df.empty:
        r0 = down_cust_df.iloc[0]
        bullet_lines.append(f"【要注意ダウン】 {r0['得意先名']}：前年比 {r0['前年比']}（{int(r0['増減額']):+,}円 ／ 当年 ¥{int(r0['当年売上']):,}）")
    if new_prod_df is not None and not new_prod_df.empty:
        r0 = new_prod_df.iloc[0]
        bullet_lines.append(f"【新商品トップ】 {r0['商品コード']} {str(r0['商品名'])[:24]}：売上 ¥{int(r0['販売金額']):,}（{int(r0['数量']):,}個 ／ {int(r0['導入社数'])}社導入）")
    bullet_lines.append(f"【在庫アラート】 確保割れ（在庫不足）：{shortage_cnt:,} 品番 ／ 発注点割れ（要発注検討）：{reorder_cnt:,} 品番")
    if kpi_dict.get("backlog_note"):
        bullet_lines.append(f"【見込計上基準】 {kpi_dict['backlog_note']}")

    for bl_txt in bullet_lines[:5]:
        bp = hl_tf.add_paragraph()
        bp.space_before = Pt(6)
        br = bp.add_run()
        br.text = f"・{bl_txt}"
        br.font.name = FONT_JP
        br.font.size = Pt(11)
        br.font.color.rgb = DARK

    # ==================== SLIDE 2: 担当者別 売上＆目標達成一覧 ====================
    if staff_df is not None and not staff_df.empty:
        page_num += 1
        s2 = prs.slides.add_slide(blank_layout)
        _add_slide_header(s2, "① 担当者別 売上＆目標達成分析", f"{period_label} / {staff_label}", page_num)
        s2_cols = [c for c in ["順位", "担当者", "販売金額", "未出荷注文残", "着地見込額(残含)", "期間目標額", "目標達成率", "見込達成率(残含)", "前年比", "粗利額", "粗利率"] if c in staff_df.columns]
        s2_df = staff_df[s2_cols].copy()
        # Append company total row if multiple staff
        if len(s2_df) > 1:
            tot_r = {c: "" for c in s2_cols}
            tot_r["担当者"] = "合計"
            for nc in ["販売金額", "未出荷注文残", "着地見込額(残含)", "期間目標額", "粗利額"]:
                if nc in s2_df.columns:
                    tot_r[nc] = int(s2_df[nc].sum())
            if "目標達成率" in s2_df.columns:
                tot_r["目標達成率"] = k_ach
            if "見込達成率(残含)" in s2_df.columns:
                tot_r["見込達成率(残含)"] = k_fc_ach
            if "前年比" in s2_df.columns:
                tot_r["前年比"] = k_yoy
            if "粗利率" in s2_df.columns:
                tot_r["粗利率"] = k_margin
            s2_df = pd.concat([s2_df, pd.DataFrame([tot_r])], ignore_index=True)

        w_map2 = {"順位": 0.55, "担当者": 0.95, "販売金額": 1.32, "未出荷注文残": 1.25, "着地見込額(残含)": 1.45, "期間目標額": 1.32, "目標達成率": 0.98, "見込達成率(残含)": 1.15, "前年比": 0.92, "粗利額": 1.22, "粗利率": 0.85}
        a_map2 = {"順位": PP_ALIGN.CENTER, "担当者": PP_ALIGN.LEFT, "目標達成率": PP_ALIGN.CENTER, "見込達成率(残含)": PP_ALIGN.CENTER, "前年比": PP_ALIGN.CENTER, "粗利率": PP_ALIGN.CENTER}
        ws2 = [w_map2.get(c, 1.0) for c in s2_cols]
        scale2 = 12.53 / sum(ws2)
        ws2 = [w * scale2 for w in ws2]
        al2 = [a_map2.get(c, PP_ALIGN.RIGHT) for c in s2_cols]
        _add_styled_table(s2, s2_df, 0.4, 0.95, 12.53, min(5.9, 0.45 + len(s2_df) * 0.38), ws2, al2, font_size=9.5, max_rows=16)

    # ==================== SLIDE 3: 上位客先別 売上実績 ====================
    if top_cust_df is not None and not top_cust_df.empty:
        page_num += 1
        s3 = prs.slides.add_slide(blank_layout)
        _add_slide_header(s3, f"② 上位客先別 売上実績（{tgt_ym_label}）", f"対象: {staff_label}", page_num)
        # Keep top 15 + total row
        non_tot = top_cust_df[top_cust_df["客先名"] != "合計"].head(15)
        tot_part = top_cust_df[top_cust_df["客先名"] == "合計"]
        s3_df = pd.concat([non_tot, tot_part], ignore_index=True)
        s3_cols = [c for c in ["順位", "客先名", "売上実績", "前年実績", "前年比", "増減", "今期累計実績", "前期累計実績", "累計前年比"] if c in s3_df.columns]
        s3_df = s3_df[s3_cols].copy()
        w_map3 = {"順位": 0.55, "客先名": 2.95, "売上実績": 1.35, "前年実績": 1.35, "前年比": 0.90, "増減": 1.35, "今期累計実績": 1.48, "前期累計実績": 1.48, "累計前年比": 0.98}
        a_map3 = {"順位": PP_ALIGN.CENTER, "客先名": PP_ALIGN.LEFT, "前年比": PP_ALIGN.CENTER, "累計前年比": PP_ALIGN.CENTER}
        ws3 = [w_map3.get(c, 1.1) for c in s3_cols]
        scale3 = 12.53 / sum(ws3)
        ws3 = [w * scale3 for w in ws3]
        al3 = [a_map3.get(c, PP_ALIGN.RIGHT) for c in s3_cols]
        _add_styled_table(s3, s3_df, 0.4, 0.95, 12.53, min(5.95, 0.42 + len(s3_df) * 0.34), ws3, al3, font_size=9.0, max_rows=17)

    # ==================== SLIDE 4: 変動トピック（アップTOP5 vs ダウンTOP5） ====================
    if (up_cust_df is not None and not up_cust_df.empty) or (down_cust_df is not None and not down_cust_df.empty):
        page_num += 1
        s4 = prs.slides.add_slide(blank_layout)
        _add_slide_header(s4, "③ 得意先別 前年比 変動トピック（大幅伸長 vs 要注意ダウン）", f"{period_label} / {staff_label}", page_num)

        # Left: Up TOP5
        t_up = s4.shapes.add_textbox(Inches(0.4), Inches(0.88), Inches(6.05), Inches(0.35))
        pu = t_up.text_frame.paragraphs[0]
        ru = pu.add_run()
        ru.text = "▲ 前年比 大幅アップ 得意先 TOP8"
        ru.font.name = FONT_JP
        ru.font.size = Pt(12.5)
        ru.font.bold = True
        ru.font.color.rgb = GREEN
        if up_cust_df is not None and not up_cust_df.empty:
            uc_cols = [c for c in ["得意先名", "当年売上", "前年売上", "増減額", "前年比"] if c in up_cust_df.columns]
            u_show = up_cust_df[uc_cols].head(8).copy()
            u_show["得意先名"] = u_show["得意先名"].astype(str).str.slice(0, 16)
            _add_styled_table(s4, u_show, 0.4, 1.28, 6.1, 5.4, [2.15, 1.05, 1.05, 1.1, 0.75], [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.CENTER], header_bg=GREEN, font_size=9.0, max_rows=8)

        # Right: Down TOP5
        t_dn = s4.shapes.add_textbox(Inches(6.82), Inches(0.88), Inches(6.05), Inches(0.35))
        pdn = t_dn.text_frame.paragraphs[0]
        rdn = pdn.add_run()
        rdn.text = "▼ 前年比 大幅ダウン 得意先 TOP8"
        rdn.font.name = FONT_JP
        rdn.font.size = Pt(12.5)
        rdn.font.bold = True
        rdn.font.color.rgb = RED
        if down_cust_df is not None and not down_cust_df.empty:
            dc_cols = [c for c in ["得意先名", "当年売上", "前年売上", "増減額", "前年比"] if c in down_cust_df.columns]
            d_show = down_cust_df[dc_cols].head(8).copy()
            d_show["得意先名"] = d_show["得意先名"].astype(str).str.slice(0, 16)
            _add_styled_table(s4, d_show, 6.82, 1.28, 6.1, 5.4, [2.15, 1.05, 1.05, 1.1, 0.75], [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.CENTER], header_bg=RED, font_size=9.0, max_rows=8)

    # ==================== SLIDE 5: 新商品売上TOP10 ＆ 在庫アラート状況 ====================
    page_num += 1
    s5 = prs.slides.add_slide(blank_layout)
    _add_slide_header(s5, "④ 新商品売上TOP10 ＆ 在庫・要発注アラート状況", f"{period_label} / {staff_label}", page_num)

    t_np = s5.shapes.add_textbox(Inches(0.4), Inches(0.88), Inches(6.2), Inches(0.35))
    rnp = t_np.text_frame.paragraphs[0].add_run()
    rnp.text = "■ 直近1年 新商品 売上TOP10"
    rnp.font.name = FONT_JP
    rnp.font.size = Pt(12)
    rnp.font.bold = True
    rnp.font.color.rgb = BLUE
    if new_prod_df is not None and not new_prod_df.empty:
        np_cols = [c for c in ["順位", "商品コード", "商品名", "数量", "販売金額", "粗利率"] if c in new_prod_df.columns]
        np_show = new_prod_df[np_cols].head(10).copy()
        np_show["商品名"] = np_show["商品名"].astype(str).str.slice(0, 15)
        _add_styled_table(s5, np_show, 0.4, 1.28, 6.3, 5.55, [0.48, 1.15, 2.05, 0.72, 1.15, 0.75], [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.CENTER], header_bg=BLUE, font_size=8.8, max_rows=10)
    else:
        tb_e = s5.shapes.add_textbox(Inches(0.4), Inches(1.4), Inches(6.2), Inches(1.0))
        tb_e.text_frame.paragraphs[0].text = "該当期間の新商品売上データはありません。"

    t_inv = s5.shapes.add_textbox(Inches(6.95), Inches(0.88), Inches(6.0), Inches(0.35))
    rinv = t_inv.text_frame.paragraphs[0].add_run()
    rinv.text = f"■ 在庫不足・要発注アラート（確保割れ {shortage_cnt}件 ／ 要発注 {reorder_cnt}件）"
    rinv.font.name = FONT_JP
    rinv.font.size = Pt(11.5)
    rinv.font.bold = True
    rinv.font.color.rgb = ORANGE
    if inv_alert_df is not None and not inv_alert_df.empty:
        ia_cols = [c for c in ["判定", "商品コード", "商品名", "良品在庫", "弥生確保数", "有効フリー在庫", "発注検討差"] if c in inv_alert_df.columns]
        ia_show = inv_alert_df[ia_cols].head(10).copy()
        ia_show["商品名"] = ia_show["商品名"].astype(str).str.slice(0, 12)
        _add_styled_table(s5, ia_show, 6.95, 1.28, 5.98, 5.55, [0.95, 1.02, 1.38, 0.65, 0.65, 0.68, 0.65], [PP_ALIGN.CENTER, PP_ALIGN.LEFT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT], header_bg=ORANGE, font_size=8.2, max_rows=10)
    else:
        tb_ie = s5.shapes.add_textbox(Inches(6.95), Inches(1.4), Inches(5.9), Inches(1.0))
        tb_ie.text_frame.paragraphs[0].text = "現在、確保割れ・発注点割れの警告商品はありません。"

    # ==================== SLIDE 6+: 上位社 売上比較シート（2社／スライド） ====================
    if cards_data:
        for pair_idx in range(0, min(len(cards_data), 8), 2):
            page_num += 1
            sc = prs.slides.add_slide(blank_layout)
            _add_slide_header(sc, f"⑤ 上位社 売上比較シート（{tgt_ym_label}）", f"対象: {staff_label} ({pair_idx+1}〜{min(pair_idx+2, len(cards_data))}社目)", page_num)
            for sub_i in range(2):
                c_idx = pair_idx + sub_i
                if c_idx >= len(cards_data):
                    break
                card = cards_data[c_idx]
                lx = 0.4 + sub_i * 6.45
                # Card header banner
                ch = sc.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(lx), Inches(0.92), Inches(6.08), Inches(0.42))
                ch.fill.solid()
                ch.fill.fore_color.rgb = SOFT_BLUE
                ch.line.color.rgb = ACCENT
                ctf = ch.text_frame
                ctf.margin_left = Inches(0.1)
                cp = ctf.paragraphs[0]
                cr = cp.add_run()
                cr.text = f"{c_idx+1}. {card['cust_name']}   ｜   当月 ¥{card['cur_total']:,}（昨対 {card['yoy_rate']}）"
                cr.font.name = FONT_JP
                cr.font.size = Pt(11)
                cr.font.bold = True
                cr.font.color.rgb = BLUE

                # Build compact comparison table (前年TOP5 vs 当月TOP5)
                cmp_rows = []
                for ri in range(5):
                    lr = card["ly_rows"][ri]
                    cr_i = card["cur_rows"][ri]
                    cmp_rows.append({
                        "前年品番": lr["sku"] or "-",
                        "前年金額": int(lr["amt"]) if lr["sku"] else "",
                        "当月品番": cr_i["sku"] or "-",
                        "当月数量": int(cr_i["qty"]) if cr_i["sku"] else "",
                        "当月金額": int(cr_i["amt"]) if cr_i["sku"] else "",
                    })
                cmp_rows.append({"前年品番": "その他", "前年金額": int(card["ly_other"]), "当月品番": "その他", "当月数量": "", "当月金額": int(card["cur_other"])})
                cmp_rows.append({"前年品番": "合計", "前年金額": int(card["ly_total"]), "当月品番": "合計", "当月数量": card["yoy_rate"], "当月金額": int(card["cur_total"])})
                cmp_df = pd.DataFrame(cmp_rows)
                _add_styled_table(
                    sc, cmp_df, lx, 1.42, 6.08, 3.05,
                    [1.35, 1.15, 1.40, 0.90, 1.28],
                    [PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.LEFT, PP_ALIGN.RIGHT, PP_ALIGN.RIGHT],
                    header_bg=NAVY, font_size=8.8, max_rows=8
                )

                # Progress + Activity / Plan notes box
                nb = sc.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(lx), Inches(4.58), Inches(6.08), Inches(2.4))
                nb.fill.solid()
                nb.fill.fore_color.rgb = LIGHT_BG
                nb.line.color.rgb = BORDER_C
                ntb = sc.shapes.add_textbox(Inches(lx + 0.12), Inches(4.65), Inches(5.84), Inches(2.25))
                ntf = ntb.text_frame
                ntf.word_wrap = True
                np1 = ntf.paragraphs[0]
                nr1 = np1.add_run()
                nr1.text = f"■ {card['next_label']}：{card['as_of_label']} ¥{card['next_total']:,}（前年同月 ¥{card['prev_fy_total']:,} ／ 進捗 {card['next_yoy_rate']}）"
                nr1.font.name = FONT_JP
                nr1.font.size = Pt(9.5)
                nr1.font.bold = True
                nr1.font.color.rgb = BLUE

                act_t = str(card.get("activity_text", "") or "").strip() or "（未入力）"
                pln_t = str(card.get("plan_text", "") or "").strip() or "（未入力）"
                np2 = ntf.add_paragraph()
                np2.space_before = Pt(5)
                nr2 = np2.add_run()
                nr2.text = f"【主な営業活動】 {act_t[:120]}"
                nr2.font.name = FONT_JP
                nr2.font.size = Pt(9.0)
                nr2.font.color.rgb = DARK

                np3 = ntf.add_paragraph()
                np3.space_before = Pt(4)
                nr3 = np3.add_run()
                nr3.text = f"【今後の予定】 {pln_t[:120]}"
                nr3.font.name = FONT_JP
                nr3.font.size = Pt(9.0)
                nr3.font.color.rgb = DARK

    out_ppt = io.BytesIO()
    prs.save(out_ppt)
    return out_ppt.getvalue()
