# -*- coding: utf-8 -*-
"""
営業会議・商談用 PowerPoint (.pptx) 自動生成モジュール
python-pptx のネイティブ編集可能チャート・KPIカード・所見ボックス・ランキング表を用いて
完全無料・オフライン・1円単位で正確な 16:9 ワイドスライドを生成する。
"""
import io
import numbers
import re

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt


FONT_JP = "Meiryo UI"
COL_NAVY = RGBColor(0x0F, 0x17, 0x2A)
COL_BLUE = RGBColor(0x1E, 0x3A, 0x8A)
COL_ACCENT = RGBColor(0x25, 0x63, 0xEB)
COL_TEAL = RGBColor(0x0D, 0x94, 0x88)
COL_AMBER = RGBColor(0xD9, 0x77, 0x06)
COL_RED = RGBColor(0xDC, 0x26, 0x26)
COL_BG = RGBColor(0xF8, 0xFA, 0xFC)
COL_CARD = RGBColor(0xFF, 0xFF, 0xFF)
COL_BORDER = RGBColor(0xCB, 0xD5, 0xE1)
COL_LIGHT_BLUE = RGBColor(0xEF, 0xF6, 0xFF)
COL_LIGHT_AMBER = RGBColor(0xFF, 0xFB, 0xEB)
COL_TEXT = RGBColor(0x1E, 0x29, 0x3B)
COL_MUTED = RGBColor(0x64, 0x74, 0x8B)
COL_WHITE = RGBColor(0xFF, 0xFF, 0xFF)


def _fmt_cell_val(col_name, val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return "-"
    if isinstance(val, numbers.Real) and not isinstance(val, bool):
        v = val.item() if hasattr(val, "item") else val
        if any(k in str(col_name) for k in ("金額", "売上", "粗利額", "単価", "原価", "増減額", "増収")):
            return f"¥{int(round(v)):,}"
        return f"{int(round(v)):,}"
    return str(val)


def _short_label(text, max_len=16):
    s = str(text or "").strip()
    s = s.replace("株式会社", "㈱").replace("有限会社", "㈲")
    return (s[: max_len - 1] + "…") if len(s) > max_len else s


def _add_slide_header(slide, title_text, subtitle_text, page_no):
    # 背景
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = COL_BG
    bg.line.fill.background()

    # 上部ヘッダー帯
    hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.92))
    hdr.fill.solid()
    hdr.fill.fore_color.rgb = COL_NAVY
    hdr.line.fill.background()

    # アクセントライン
    acc = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.92), Inches(13.333), Inches(0.06))
    acc.fill.solid()
    acc.fill.fore_color.rgb = COL_ACCENT
    acc.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.45), Inches(0.10), Inches(11.6), Inches(0.5))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.name = FONT_JP
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = COL_WHITE

    sb = slide.shapes.add_textbox(Inches(0.45), Inches(0.57), Inches(11.6), Inches(0.3))
    stf = sb.text_frame
    stf.margin_left = stf.margin_top = stf.margin_right = stf.margin_bottom = 0
    sp = stf.paragraphs[0]
    sp.text = subtitle_text
    sp.font.name = FONT_JP
    sp.font.size = Pt(11)
    sp.font.color.rgb = RGBColor(0xBF, 0xDB, 0xFE)

    # フッター
    ft = slide.shapes.add_textbox(Inches(0.45), Inches(7.16), Inches(10.5), Inches(0.25))
    fp = ft.text_frame.paragraphs[0]
    fp.text = "スマイルキッズ株式会社 ｜ 営業分析ダッシュボード AI営業アシスタント確定データ出力"
    fp.font.name = FONT_JP
    fp.font.size = Pt(8.5)
    fp.font.color.rgb = COL_MUTED

    pg = slide.shapes.add_textbox(Inches(12.1), Inches(7.16), Inches(0.8), Inches(0.25))
    pgp = pg.text_frame.paragraphs[0]
    pgp.text = f"{page_no}"
    pgp.alignment = PP_ALIGN.RIGHT
    pgp.font.name = FONT_JP
    pgp.font.size = Pt(9.5)
    pgp.font.bold = True
    pgp.font.color.rgb = COL_MUTED


def _add_kpi_card(slide, left, top, width, height, label, value_text, sub_text, accent_rgb):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = COL_CARD
    card.line.color.rgb = COL_BORDER
    card.line.width = Pt(1)

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, Inches(0.10), height)
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent_rgb
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(left + Inches(0.22), top + Inches(0.12), width - Inches(0.32), height - Inches(0.20))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    p1 = tf.paragraphs[0]
    p1.text = str(label)
    p1.font.name = FONT_JP
    p1.font.size = Pt(11)
    p1.font.bold = True
    p1.font.color.rgb = COL_MUTED

    p2 = tf.add_paragraph()
    p2.text = str(value_text)
    p2.font.name = FONT_JP
    p2.font.size = Pt(22)
    p2.font.bold = True
    p2.font.color.rgb = COL_NAVY
    p2.space_before = Pt(4)

    if sub_text:
        p3 = tf.add_paragraph()
        p3.text = str(sub_text)
        p3.font.name = FONT_JP
        p3.font.size = Pt(10)
        p3.font.color.rgb = accent_rgb
        p3.space_before = Pt(3)


def _add_styled_table(slide, df_in, cols_spec, left, top, width, height, max_rows=10):
    """cols_spec: list of (col_name, header_label, col_width_ratio, align)"""
    if df_in is None or df_in.empty:
        return
    valid_spec = [c for c in cols_spec if c[0] in df_in.columns]
    if not valid_spec:
        return
    sub = df_in.head(max_rows).reset_index(drop=True)
    n_rows = len(sub) + 1
    n_cols = len(valid_spec)
    tbl_shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    tbl = tbl_shape.table

    total_w = sum(c[2] for c in valid_spec)
    for ci, (_, _, ratio, _) in enumerate(valid_spec):
        tbl.columns[ci].width = int(width * (ratio / total_w))

    # ヘッダー
    for ci, (_, hdr_lbl, _, _) in enumerate(valid_spec):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = COL_BLUE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = hdr_lbl
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_JP
        p.font.size = Pt(9.5)
        p.font.bold = True
        p.font.color.rgb = COL_WHITE

    # データ行
    for ri, (_, r) in enumerate(sub.iterrows(), start=1):
        row_bg = COL_WHITE if ri % 2 == 1 else COL_LIGHT_BLUE
        for ci, (col_nm, _, _, align) in enumerate(valid_spec):
            cell = tbl.cell(ri, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = row_bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            txt = _fmt_cell_val(col_nm, r[col_nm])
            if col_nm in ("商品名", "得意先名"):
                txt = _short_label(txt, max_len=20)
            p = cell.text_frame.paragraphs[0]
            p.text = txt
            p.alignment = align
            p.font.name = FONT_JP
            p.font.size = Pt(9)
            p.font.color.rgb = COL_TEXT
            if ci == 0:
                p.font.bold = True


def _add_bar_chart(slide, df_in, label_col, value_col, series_title, left, top, width, height, max_bars=8, bar_rgb=COL_ACCENT):
    if df_in is None or df_in.empty or label_col not in df_in.columns or value_col not in df_in.columns:
        return
    sub = df_in.head(max_bars).copy()
    sub = sub.iloc[::-1].reset_index(drop=True)  # 横棒グラフで1位を上にするため逆順

    chart_data = CategoryChartData()
    cats = []
    for _, r in sub.iterrows():
        lbl = _short_label(r[label_col], max_len=15)
        if "商品コード" in sub.columns and label_col == "商品名":
            lbl = f"{r['商品コード']} {_short_label(r[label_col], max_len=10)}"
        cats.append(lbl)
    chart_data.categories = cats
    vals = [float(r[value_col]) if pd.notna(r[value_col]) else 0.0 for _, r in sub.iterrows()]
    chart_data.add_series(series_title, vals)

    chart_shape = slide.shapes.add_chart(
        XL_CHART_TYPE.BAR_CLUSTERED, left, top, width, height, chart_data
    )
    chart = chart_shape.chart
    chart.has_legend = False
    chart.has_title = True
    chart.chart_title.text_frame.text = series_title
    chart.chart_title.text_frame.paragraphs[0].font.name = FONT_JP
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = COL_NAVY

    plot = chart.plots[0]
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.font.name = FONT_JP
    dl.font.size = Pt(9)
    dl.font.color.rgb = COL_TEXT
    dl.number_format = "#,##0"

    series = plot.series[0]
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = bar_rgb

    cat_ax = chart.category_axis
    cat_ax.tick_labels.font.name = FONT_JP
    cat_ax.tick_labels.font.size = Pt(9)
    val_ax = chart.value_axis
    val_ax.tick_labels.font.name = FONT_JP
    val_ax.tick_labels.font.size = Pt(8.5)
    val_ax.tick_labels.number_format = "#,##0"


def _add_column_chart(slide, df_in, label_col, value_col, series_title, left, top, width, height, bar_rgb=COL_TEAL):
    if df_in is None or df_in.empty or label_col not in df_in.columns or value_col not in df_in.columns:
        return
    sub = df_in.tail(12).reset_index(drop=True)
    chart_data = CategoryChartData()
    chart_data.categories = [str(x).replace("年", "/").replace("月", "") for x in sub[label_col].tolist()]
    vals = [float(r[value_col]) if pd.notna(r[value_col]) else 0.0 for _, r in sub.iterrows()]
    chart_data.add_series(series_title, vals)

    chart_shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, left, top, width, height, chart_data
    )
    chart = chart_shape.chart
    chart.has_legend = False
    chart.has_title = True
    chart.chart_title.text_frame.text = series_title
    chart.chart_title.text_frame.paragraphs[0].font.name = FONT_JP
    chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12)
    chart.chart_title.text_frame.paragraphs[0].font.bold = True
    chart.chart_title.text_frame.paragraphs[0].font.color.rgb = COL_NAVY

    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.font.name = FONT_JP
    plot.data_labels.font.size = Pt(8.5)
    plot.data_labels.number_format = "#,##0"
    plot.series[0].format.fill.solid()
    plot.series[0].format.fill.fore_color.rgb = bar_rgb


def _add_insight_box(slide, title_text, bullets, left, top, width, height, fill_rgb=COL_LIGHT_AMBER, border_rgb=COL_AMBER):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    box.fill.solid()
    box.fill.fore_color.rgb = fill_rgb
    box.line.color.rgb = border_rgb
    box.line.width = Pt(1.2)

    tb = slide.shapes.add_textbox(left + Inches(0.22), top + Inches(0.14), width - Inches(0.40), height - Inches(0.24))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    p0 = tf.paragraphs[0]
    p0.text = title_text
    p0.font.name = FONT_JP
    p0.font.size = Pt(13)
    p0.font.bold = True
    p0.font.color.rgb = COL_NAVY

    for b in (bullets or []):
        clean_b = re.sub(r'\*\*(.+?)\*\*', r'\1', str(b))
        clean_b = clean_b.replace("`", "")
        pb = tf.add_paragraph()
        pb.text = f"• {clean_b}"
        pb.font.name = FONT_JP
        pb.font.size = Pt(11)
        pb.font.color.rgb = COL_TEXT
        pb.space_before = Pt(6)


def generate_sales_assistant_pptx_bytes(result_dict, query_text="", created_date=""):
    """
    AI営業アシスタントの抽出結果（result_dict）から、
    そのまま営業会議・商談に貼れる 16:9 PowerPoint (.pptx) バイト列を生成する純粋関数。
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    title = str(result_dict.get("pptx_title") or result_dict.get("title") or "営業分析レポート")
    period_label = str(result_dict.get("period_label") or "")
    kpis = result_dict.get("kpis") or []
    insights = result_dict.get("insights") or []
    sort_by = result_dict.get("sort_by", "sales")
    tabs = result_dict.get("tabs") or []
    subtitle_hdr = f"対象期間：{period_label}　｜　作成日：{created_date}　｜　指示：「{query_text[:36]}」" if query_text else f"対象期間：{period_label}　｜　作成日：{created_date}"

    page_no = 1

    # ==========================================================
    # Slide 1: エグゼクティブサマリー（KPIカード＋営業アシスタント所見）
    # ==========================================================
    s1 = prs.slides.add_slide(blank_layout)
    _add_slide_header(s1, f"📊 {title}", subtitle_hdr, page_no)

    accents = [COL_ACCENT, COL_TEAL, COL_AMBER, COL_BLUE]
    kpi_list = kpis[:4]
    if kpi_list:
        card_w = Inches(2.96)
        gap = Inches(0.20)
        start_x = Inches(0.45)
        for idx, kp in enumerate(kpi_list):
            _add_kpi_card(
                s1,
                start_x + idx * (card_w + gap),
                Inches(1.22),
                card_w,
                Inches(1.48),
                kp.get("label", ""),
                kp.get("value", "-"),
                kp.get("sub", ""),
                accents[idx % len(accents)],
            )

    summary_bullets = insights[:6] if insights else [
        "本スライドは売上分析ダッシュボードの確定実績（1円・1個単位）から自動生成されています。",
        "次ページ以降に、商品別・会社別の売れ筋グラフと詳細ランキング表を掲載しています。",
    ]
    _add_insight_box(
        s1,
        "💡 営業アシスタントの分析所見・会議共有ポイント",
        summary_bullets,
        Inches(0.45),
        Inches(2.95),
        Inches(12.43),
        Inches(3.95),
        fill_rgb=COL_CARD,
        border_rgb=COL_ACCENT,
    )

    # ==========================================================
    # Slide 2〜: 各タブ（商品別・会社別・クロス・月別推移・価格一覧等）を自動スライド化
    # ==========================================================
    for tab_lbl, tab_df in tabs:
        if tab_df is None or tab_df.empty:
            continue
        clean_lbl = re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', str(tab_lbl)).strip()

        # 1) 商品別スライド（グラフ＋TOP10表）
        if "商品別" in clean_lbl and "クロス" not in clean_lbl:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            val_col = "数量" if (sort_by == "qty" and "数量" in tab_df.columns) else (
                "販売金額" if "販売金額" in tab_df.columns else ("当年売上" if "当年売上" in tab_df.columns else tab_df.columns[-1])
            )
            _add_slide_header(sl, f"📦 {clean_lbl}（上位ランキング＆構成）", subtitle_hdr, page_no)
            _add_bar_chart(
                sl, tab_df, "商品名" if "商品名" in tab_df.columns else "商品コード", val_col,
                f"TOP8 商品別 {val_col}", Inches(0.40), Inches(1.18), Inches(5.35), Inches(5.75),
                max_bars=8, bar_rgb=COL_ACCENT,
            )
            cols_spec = [
                ("順位", "順", 0.55, PP_ALIGN.CENTER),
                ("商品コード", "品番", 1.35, PP_ALIGN.LEFT),
                ("商品名", "商品名", 2.55, PP_ALIGN.LEFT),
                ("数量", "数量", 0.90, PP_ALIGN.RIGHT),
                ("当年数量", "数量", 0.90, PP_ALIGN.RIGHT),
                ("販売金額", "販売金額", 1.25, PP_ALIGN.RIGHT),
                ("当年売上", "当年売上", 1.25, PP_ALIGN.RIGHT),
                ("粗利率", "粗利率", 0.85, PP_ALIGN.RIGHT),
                ("構成比", "構成比", 0.85, PP_ALIGN.RIGHT),
                ("前年比", "前年比", 0.85, PP_ALIGN.RIGHT),
            ]
            _add_styled_table(sl, tab_df, cols_spec, Inches(5.90), Inches(1.22), Inches(7.00), Inches(5.65), max_rows=10)

        # 2) 会社別スライド（グラフ＋TOP10表）
        elif "会社別" in clean_lbl and "クロス" not in clean_lbl:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            val_col = "数量" if (sort_by == "qty" and "数量" in tab_df.columns) else (
                "販売金額" if "販売金額" in tab_df.columns else ("当年売上" if "当年売上" in tab_df.columns else tab_df.columns[-1])
            )
            _add_slide_header(sl, f"🏢 {clean_lbl}（主力得意先＆シェア分析）", subtitle_hdr, page_no)
            _add_bar_chart(
                sl, tab_df, "得意先名", val_col,
                f"TOP8 会社別 {val_col}", Inches(0.40), Inches(1.18), Inches(5.35), Inches(5.75),
                max_bars=8, bar_rgb=COL_TEAL,
            )
            cols_spec = [
                ("順位", "順", 0.55, PP_ALIGN.CENTER),
                ("得意先名", "得意先名", 2.60, PP_ALIGN.LEFT),
                ("担当者", "担当", 0.85, PP_ALIGN.CENTER),
                ("数量", "数量", 0.90, PP_ALIGN.RIGHT),
                ("販売金額", "販売金額", 1.25, PP_ALIGN.RIGHT),
                ("当年売上", "当年売上", 1.25, PP_ALIGN.RIGHT),
                ("粗利率", "粗利率", 0.85, PP_ALIGN.RIGHT),
                ("構成比", "構成比", 0.85, PP_ALIGN.RIGHT),
                ("前年比", "前年比", 0.85, PP_ALIGN.RIGHT),
            ]
            _add_styled_table(sl, tab_df, cols_spec, Inches(5.90), Inches(1.22), Inches(7.00), Inches(5.65), max_rows=10)

        # 3) クロスセル／未導入チャンス／会社×商品クロス
        elif "未導入" in clean_lbl or "クロス" in clean_lbl:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            _add_slide_header(sl, f"🎯 {clean_lbl}", subtitle_hdr, page_no)
            cols_spec = [
                ("番号", "No", 0.50, PP_ALIGN.CENTER),
                ("順位", "順", 0.50, PP_ALIGN.CENTER),
                ("得意先名", "得意先名", 2.60, PP_ALIGN.LEFT),
                ("担当者", "担当", 0.90, PP_ALIGN.CENTER),
                ("商品コード", "品番", 1.25, PP_ALIGN.LEFT),
                ("商品名", "商品名", 2.60, PP_ALIGN.LEFT),
                ("購入済品目数", "導入品目", 0.95, PP_ALIGN.RIGHT),
                ("数量", "数量", 0.85, PP_ALIGN.RIGHT),
                ("平均単価", "平均単価", 1.00, PP_ALIGN.RIGHT),
                ("販売金額", "販売金額", 1.20, PP_ALIGN.RIGHT),
                ("粗利率", "粗利率", 0.85, PP_ALIGN.RIGHT),
                ("提案候補（未導入の主力品番）", "提案候補（未導入の主力品番）", 4.20, PP_ALIGN.LEFT),
            ]
            _add_styled_table(sl, tab_df, cols_spec, Inches(0.45), Inches(1.22), Inches(12.43), Inches(5.65), max_rows=12)

        # 4) 月別推移（2ヶ月以上あるときだけ棒グラフ＋推移表スライド）
        elif "月別推移" in clean_lbl and len(tab_df) >= 2:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            val_col = "数量" if (sort_by == "qty" and "数量" in tab_df.columns) else "販売金額"
            _add_slide_header(sl, f"📅 {clean_lbl}（トレンド分析）", subtitle_hdr, page_no)
            _add_column_chart(
                sl, tab_df, "年月", val_col, f"月別 {val_col} 推移",
                Inches(0.45), Inches(1.20), Inches(7.20), Inches(5.65), bar_rgb=COL_BLUE,
            )
            cols_spec = [
                ("年月", "年月", 1.30, PP_ALIGN.CENTER),
                ("数量", "数量", 1.00, PP_ALIGN.RIGHT),
                ("販売金額", "販売金額", 1.35, PP_ALIGN.RIGHT),
                ("粗利額", "粗利額", 1.25, PP_ALIGN.RIGHT),
                ("粗利率", "粗利率", 0.90, PP_ALIGN.RIGHT),
            ]
            _add_styled_table(sl, tab_df, cols_spec, Inches(7.85), Inches(1.22), Inches(5.05), Inches(5.65), max_rows=12)

        # 5) 現状登録価格（値上げ資料）
        elif "価格" in clean_lbl:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            _add_slide_header(sl, f"🏷️ {clean_lbl}（上位品目・改定試算）", subtitle_hdr, page_no)
            cols_spec = [
                ("番号", "No", 0.48, PP_ALIGN.CENTER),
                ("商品コード", "品番", 1.25, PP_ALIGN.LEFT),
                ("商品名", "商品名", 2.65, PP_ALIGN.LEFT),
                ("単価区分", "区分", 1.55, PP_ALIGN.LEFT),
                ("現状登録単価", "現行単価", 1.05, PP_ALIGN.RIGHT),
                ("現行粗利率", "現行粗利", 0.90, PP_ALIGN.RIGHT),
                ("期間販売数", "販売数", 0.90, PP_ALIGN.RIGHT),
                ("期間販売金額", "販売金額", 1.20, PP_ALIGN.RIGHT),
            ]
            for c_nm in tab_df.columns:
                if str(c_nm).startswith("試算単価") or c_nm in ("改定後粗利率", "年間増収試算"):
                    cols_spec.append((c_nm, str(c_nm), 1.05, PP_ALIGN.RIGHT))
            _add_styled_table(sl, tab_df, cols_spec, Inches(0.45), Inches(1.22), Inches(12.43), Inches(5.65), max_rows=12)

        # 6) 在庫・確保状況
        elif "在庫" in clean_lbl:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            _add_slide_header(sl, f"🏭 {clean_lbl}", subtitle_hdr, page_no)
            cols_spec = [
                ("番号", "No", 0.50, PP_ALIGN.CENTER),
                ("判定", "判定", 1.20, PP_ALIGN.CENTER),
                ("商品コード", "品番", 1.30, PP_ALIGN.LEFT),
                ("商品名", "商品名", 2.75, PP_ALIGN.LEFT),
                ("良品在庫", "良品在庫", 1.00, PP_ALIGN.RIGHT),
                ("入荷予定", "入荷予定", 1.00, PP_ALIGN.RIGHT),
                ("弥生確保数", "確保数", 1.00, PP_ALIGN.RIGHT),
                ("有効フリー在庫", "フリー在庫", 1.10, PP_ALIGN.RIGHT),
                ("発注点", "発注点", 0.95, PP_ALIGN.RIGHT),
                ("入荷予定日", "入荷予定日", 1.20, PP_ALIGN.CENTER),
            ]
            _add_styled_table(sl, tab_df, cols_spec, Inches(0.45), Inches(1.22), Inches(12.43), Inches(5.65), max_rows=12)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
