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


COL_EMERALD_DARK = RGBColor(0x06, 0x4E, 0x3B)
COL_EMERALD = RGBColor(0x05, 0x96, 0x69)
COL_EMERALD_SOFT = RGBColor(0xEC, 0xFD, 0xF5)
COL_GOLD = RGBColor(0xB4, 0x53, 0x09)
COL_CREAM = RGBColor(0xFA, 0xFA, 0xF9)


def _add_proposal_header(slide, title_text, subtitle_text, page_no):
    """商談・提案書専用の清潔感あるエメラルド×ホワイトヘッダー"""
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = COL_CREAM
    bg.line.fill.background()

    # 左端アクセント帯＋上部白ヘッダー
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.95))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = COL_WHITE
    top_bar.line.fill.background()

    left_tag = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.18), Inches(0.95))
    left_tag.fill.solid()
    left_tag.fill.fore_color.rgb = COL_EMERALD
    left_tag.line.fill.background()

    divider = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.95), Inches(13.333), Inches(0.04))
    divider.fill.solid()
    divider.fill.fore_color.rgb = COL_EMERALD
    divider.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.42), Inches(0.12), Inches(11.8), Inches(0.48))
    p = tb.text_frame.paragraphs[0]
    p.text = title_text
    p.font.name = FONT_JP
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = COL_EMERALD_DARK

    sb = slide.shapes.add_textbox(Inches(0.42), Inches(0.58), Inches(11.8), Inches(0.28))
    sp = sb.text_frame.paragraphs[0]
    sp.text = subtitle_text
    sp.font.name = FONT_JP
    sp.font.size = Pt(10.5)
    sp.font.color.rgb = COL_MUTED

    ft = slide.shapes.add_textbox(Inches(0.42), Inches(7.16), Inches(10.5), Inches(0.25))
    fp = ft.text_frame.paragraphs[0]
    fp.text = "スマイルキッズ株式会社 営業部 ｜ ご提案資料（お取引先様向け）"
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
    pgp.font.color.rgb = COL_EMERALD_DARK


def _generate_client_proposal_pptx_bytes(result_dict, created_date=""):
    """
    お客様へそのまま提示できる 5枚構成の商談・提案書 PowerPoint (.pptx) を生成する。
    社内会議用（ダークネイビー）と一目で区別できるエメラルド×ホワイトデザイン＆粗利・原価・他社名は完全非表示。
    """
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    raw_title = str(result_dict.get("pptx_title") or result_dict.get("title") or "売れ筋商品ラインナップのご提案")
    period_label = str(result_dict.get("period_label") or "")
    top_custs = result_dict.get("top_customers") or []
    # 単一得意先向けのときは社名を宛名に自動挿入
    target_client = top_custs[0] if (len(top_custs) == 1) else "お取引先様"
    tabs = result_dict.get("tabs") or []

    # 提案対象の商品テーブルを特定（商品別・おすすめ提案・価格一覧を優先）
    prod_df = pd.DataFrame()
    for tl, td in tabs:
        if td is None or td.empty:
            continue
        if any(k in str(tl) for k in ("おすすめ提案", "商品別", "価格", "低粗利")) and "クロス" not in str(tl):
            prod_df = td.copy()
            break
    if prod_df.empty and tabs:
        for _, td in tabs:
            if td is not None and not td.empty and "商品コード" in td.columns:
                prod_df = td.copy()
                break

    # ==========================================================
    # Slide 1: 正式な表紙（カバーページ）
    # ==========================================================
    s1 = prs.slides.add_slide(blank)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COL_WHITE
    bg1.line.fill.background()

    # 左側エメラルド縦帯
    band = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(3.75), Inches(7.5))
    band.fill.solid()
    band.fill.fore_color.rgb = COL_EMERALD_DARK
    band.line.fill.background()

    band_acc = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.75), Inches(0), Inches(0.14), Inches(7.5))
    band_acc.fill.solid()
    band_acc.fill.fore_color.rgb = COL_EMERALD
    band_acc.line.fill.background()

    # 左帯内ブランド表記
    bt = s1.shapes.add_textbox(Inches(0.42), Inches(1.10), Inches(3.0), Inches(2.2))
    btf = bt.text_frame
    btf.word_wrap = True
    bp0 = btf.paragraphs[0]
    bp0.text = "SALES PROPOSAL"
    bp0.font.name = FONT_JP
    bp0.font.size = Pt(12)
    bp0.font.bold = True
    bp0.font.color.rgb = RGBColor(0xA7, 0xF3, 0xD0)
    bp1 = btf.add_paragraph()
    bp1.text = "スマイルキッズ\n株式会社"
    bp1.font.name = FONT_JP
    bp1.font.size = Pt(24)
    bp1.font.bold = True
    bp1.font.color.rgb = COL_WHITE
    bp1.space_before = Pt(14)

    bt_foot = s1.shapes.add_textbox(Inches(0.42), Inches(6.05), Inches(3.0), Inches(1.0))
    bfp = bt_foot.text_frame.paragraphs[0]
    bfp.text = f"作成日：{created_date}\n対象データ：{period_label}"
    bfp.font.name = FONT_JP
    bfp.font.size = Pt(10.5)
    bfp.font.color.rgb = RGBColor(0xD1, 0xFA, 0xE5)

    # 右側メインタイトル
    rc = s1.shapes.add_textbox(Inches(4.45), Inches(1.65), Inches(8.2), Inches(4.5))
    rtf = rc.text_frame
    rtf.word_wrap = True
    rp_to = rtf.paragraphs[0]
    rp_to.text = f"{target_client} 御中"
    rp_to.font.name = FONT_JP
    rp_to.font.size = Pt(18)
    rp_to.font.bold = True
    rp_to.font.color.rgb = COL_EMERALD

    rp_title = rtf.add_paragraph()
    rp_title.text = raw_title
    rp_title.font.name = FONT_JP
    rp_title.font.size = Pt(30)
    rp_title.font.bold = True
    rp_title.font.color.rgb = COL_NAVY
    rp_title.space_before = Pt(18)

    rp_sub = rtf.add_paragraph()
    rp_sub.text = "最新市場データに基づく売れ筋ラインナップ＆導入のご提案"
    rp_sub.font.name = FONT_JP
    rp_sub.font.size = Pt(14)
    rp_sub.font.color.rgb = COL_MUTED
    rp_sub.space_before = Pt(14)

    # ==========================================================
    # Slide 2: ご提案の背景 ＆ 3つの導入メリット（3カラムカード）
    # ==========================================================
    s2 = prs.slides.add_slide(blank)
    _add_proposal_header(s2, "1. ご提案のハイライト ＆ 3つの導入メリット", f"{target_client} 様向けご提案 ｜ {period_label}", 2)

    prop_pts = result_dict.get("proposal_points") or []
    n_items = len(prod_df) if not prod_df.empty else 0
    qty_col_p = next((c for c in ("数量", "全社販売数", "期間販売数", "当年数量") if not prod_df.empty and c in prod_df.columns), None)
    tot_q_p = int(prod_df[qty_col_p].sum()) if qty_col_p else 0

    pillars = [
        (
            "01 ｜ 確かな市場実績",
            f"直近実績 {tot_q_p:,}個出荷" if tot_q_p > 0 else "全国定番の売れ筋厳選",
            prop_pts[0] if len(prop_pts) > 0 else f"全国のお取引先様で回転率の高い定番・伸長品（計{n_items:,}品目）から、売り場効果の高い主力品番を厳選してご提案します。",
            COL_EMERALD,
        ),
        (
            "02 ｜ 安定供給・即納体制",
            "在庫確認済み・短納期対応",
            prop_pts[1] if len(prop_pts) > 1 else "現行在庫・入荷予定を確認済みの品番を中心にピックアップしているため、初回導入から定番リピートまで欠品リスクを抑えた供給が可能です。",
            COL_ACCENT,
        ),
        (
            "03 ｜ 柔軟な導入サポート",
            "小ロット・サンプル即対応",
            prop_pts[2] if len(prop_pts) > 2 else "貴社の売り場スペース・客層に合わせた品揃え選定、サンプルご提供、ロット別の個別お見積りまで専任担当がスピーディに伴走します。",
            COL_GOLD,
        ),
    ]
    cw = Inches(3.92)
    gap = Inches(0.32)
    for idx, (hd, kpi_s, body_s, col_c) in enumerate(pillars):
        lx = Inches(0.45) + idx * (cw + gap)
        card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, lx, Inches(1.40), cw, Inches(5.30))
        card.fill.solid()
        card.fill.fore_color.rgb = COL_WHITE
        card.line.color.rgb = COL_BORDER
        card.line.width = Pt(1)

        top_st = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, lx, Inches(1.40), cw, Inches(0.16))
        top_st.fill.solid()
        top_st.fill.fore_color.rgb = col_c
        top_st.line.fill.background()

        tb = s2.shapes.add_textbox(lx + Inches(0.24), Inches(1.78), cw - Inches(0.48), Inches(4.65))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.text = hd
        p1.font.name = FONT_JP
        p1.font.size = Pt(13)
        p1.font.bold = True
        p1.font.color.rgb = col_c

        p2 = tf.add_paragraph()
        p2.text = kpi_s
        p2.font.name = FONT_JP
        p2.font.size = Pt(19)
        p2.font.bold = True
        p2.font.color.rgb = COL_NAVY
        p2.space_before = Pt(12)

        p3 = tf.add_paragraph()
        p3.text = body_s
        p3.font.name = FONT_JP
        p3.font.size = Pt(12)
        p3.font.color.rgb = COL_TEXT
        p3.space_before = Pt(16)

    # ==========================================================
    # Slide 3: おすすめ主力TOP3 ピックアップカード（視覚重視）
    # ==========================================================
    if not prod_df.empty:
        s3 = prs.slides.add_slide(blank)
        _add_proposal_header(s3, "2. 特におすすめの主力ピックアップ商品（TOP3）", "市場で特に反響・回転率が高いおすすめ品番のご紹介", 3)

        top3 = prod_df.head(3).reset_index(drop=True)
        card_h = Inches(1.65)
        for ri, (_, r) in enumerate(top3.iterrows()):
            ty = Inches(1.30) + ri * Inches(1.88)
            box = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), ty, Inches(12.43), card_h)
            box.fill.solid()
            box.fill.fore_color.rgb = COL_WHITE
            box.line.color.rgb = COL_EMERALD if ri == 0 else COL_BORDER
            box.line.width = Pt(1.8 if ri == 0 else 1.0)

            badge = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), ty + Inches(0.28), Inches(1.35), Inches(1.08))
            badge.fill.solid()
            badge.fill.fore_color.rgb = COL_EMERALD_DARK if ri == 0 else COL_EMERALD
            badge.line.fill.background()
            bp = badge.text_frame.paragraphs[0]
            bp.text = f"おすすめ\nNo.{ri + 1}"
            bp.alignment = PP_ALIGN.CENTER
            bp.font.name = FONT_JP
            bp.font.size = Pt(14)
            bp.font.bold = True
            bp.font.color.rgb = COL_WHITE

            sk = str(r.get("商品コード", ""))
            nm = str(r.get("商品名", ""))
            q_val = r.get("数量", r.get("全社販売数", r.get("期間販売数", r.get("当年数量", 0))))
            u_val = r.get("参考基準下代", r.get("現状登録単価", r.get("平均単価", 0)))
            c_cnt = r.get("導入社数", "")
            reason_s = r.get("提案ポイント", "定番売れ筋・高回転アイテム")

            tb = s3.shapes.add_textbox(Inches(2.22), ty + Inches(0.18), Inches(10.4), Inches(1.32))
            tf = tb.text_frame
            tf.word_wrap = True
            p_nm = tf.paragraphs[0]
            p_nm.text = f"【{sk}】 {nm}"
            p_nm.font.name = FONT_JP
            p_nm.font.size = Pt(16)
            p_nm.font.bold = True
            p_nm.font.color.rgb = COL_NAVY

            meta_parts = []
            if pd.notna(q_val) and int(q_val or 0) > 0:
                meta_parts.append(f"市場出荷実績：{int(q_val):,} 個")
            if c_cnt != "" and pd.notna(c_cnt):
                meta_parts.append(f"導入実績：{int(c_cnt):,} 社")
            if pd.notna(u_val) and int(u_val or 0) > 0:
                meta_parts.append(f"参考単価：¥{int(u_val):,}")
            p_m = tf.add_paragraph()
            p_m.text = "　｜　".join(meta_parts) if meta_parts else "詳細は次ページの一覧表をご参照ください。"
            p_m.font.name = FONT_JP
            p_m.font.size = Pt(12.5)
            p_m.font.bold = True
            p_m.font.color.rgb = COL_EMERALD_DARK
            p_m.space_before = Pt(8)

            p_r = tf.add_paragraph()
            p_r.text = f"★ 推しポイント：{reason_s}"
            p_r.font.name = FONT_JP
            p_r.font.size = Pt(11)
            p_r.font.color.rgb = COL_MUTED
            p_r.space_before = Pt(4)

        # ==========================================================
        # Slide 4: ご提案ラインナップ一覧表（お客様公開可能列のみ）
        # ==========================================================
        s4 = prs.slides.add_slide(blank)
        _add_proposal_header(s4, "3. ご提案商品ラインナップ一覧", "※参考単価・ロット条件につきましては貴社専用お見積りにて別途ご案内いたします", 4)
        prop_cols = [
            ("順位", "No", 0.55, PP_ALIGN.CENTER),
            ("番号", "No", 0.55, PP_ALIGN.CENTER),
            ("商品コード", "品番", 1.40, PP_ALIGN.LEFT),
            ("商品名", "商品名", 3.40, PP_ALIGN.LEFT),
            ("数量", "市場出荷数", 1.05, PP_ALIGN.RIGHT),
            ("全社販売数", "市場出荷数", 1.05, PP_ALIGN.RIGHT),
            ("期間販売数", "実績数", 1.05, PP_ALIGN.RIGHT),
            ("導入社数", "導入社数", 0.95, PP_ALIGN.RIGHT),
            ("参考基準下代", "参考単価", 1.15, PP_ALIGN.RIGHT),
            ("現状登録単価", "現行単価", 1.15, PP_ALIGN.RIGHT),
            ("平均単価", "参考単価", 1.15, PP_ALIGN.RIGHT),
            ("有効フリー在庫", "在庫状況", 1.05, PP_ALIGN.RIGHT),
            ("提案ポイント", "特徴", 1.80, PP_ALIGN.LEFT),
        ]
        for c_nm in prod_df.columns:
            if str(c_nm).startswith("試算単価"):
                prop_cols.append((c_nm, str(c_nm), 1.15, PP_ALIGN.RIGHT))
        _add_styled_table(s4, prod_df, prop_cols, Inches(0.45), Inches(1.25), Inches(12.43), Inches(5.60), max_rows=12)

    # ==========================================================
    # Slide 5: 導入までの3ステップ（ネクストステップ）
    # ==========================================================
    p_last = len(prs.slides) + 1
    s5 = prs.slides.add_slide(blank)
    _add_proposal_header(s5, f"{p_last - 1}. 今後の進め方・導入スケジュール", "ご検討から最短納期でのご納品までワンストップで対応いたします", p_last)

    steps = [
        ("STEP 1", "商品選定・サンプル確認", "気になる品番をお選びいただければ、\n商品サンプル・詳細スペック資料を\n最短翌営業日に手配いたします。"),
        ("STEP 2", "個別お見積り・条件調整", "貴社のご発注ロット・納品形態に\n合わせた専用単価と在庫確保枠を\nご提示いたします。"),
        ("STEP 3", "初回ご発注・最短出荷", "青山・名古屋拠点の在庫から\n迅速に出荷手配いたします。\n導入後の売れ行きフォローもお任せください。"),
    ]
    sw = Inches(3.65)
    for si, (st_no, st_t, st_b) in enumerate(steps):
        sx = Inches(0.55) + si * Inches(4.20)
        card = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, sx, Inches(1.65), sw, Inches(3.55))
        card.fill.solid()
        card.fill.fore_color.rgb = COL_WHITE
        card.line.color.rgb = COL_EMERALD
        card.line.width = Pt(1.5)

        pill = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, sx + Inches(0.25), Inches(1.90), Inches(1.30), Inches(0.42))
        pill.fill.solid()
        pill.fill.fore_color.rgb = COL_EMERALD
        pill.line.fill.background()
        pp = pill.text_frame.paragraphs[0]
        pp.text = st_no
        pp.alignment = PP_ALIGN.CENTER
        pp.font.name = FONT_JP
        pp.font.size = Pt(12)
        pp.font.bold = True
        pp.font.color.rgb = COL_WHITE

        tb = s5.shapes.add_textbox(sx + Inches(0.25), Inches(2.50), sw - Inches(0.50), Inches(2.45))
        tf = tb.text_frame
        tf.word_wrap = True
        pt = tf.paragraphs[0]
        pt.text = st_t
        pt.font.name = FONT_JP
        pt.font.size = Pt(16)
        pt.font.bold = True
        pt.font.color.rgb = COL_NAVY
        pb = tf.add_paragraph()
        pb.text = st_b
        pb.font.name = FONT_JP
        pb.font.size = Pt(11.5)
        pb.font.color.rgb = COL_TEXT
        pb.space_before = Pt(12)

        if si < 2:
            arr = s5.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, sx + sw + Inches(0.10), Inches(3.15), Inches(0.35), Inches(0.45))
            arr.fill.solid()
            arr.fill.fore_color.rgb = COL_EMERALD
            arr.line.fill.background()

    foot_box = s5.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.55), Inches(5.55), Inches(12.23), Inches(1.25))
    foot_box.fill.solid()
    foot_box.fill.fore_color.rgb = COL_EMERALD_SOFT
    foot_box.line.color.rgb = COL_EMERALD
    foot_box.line.width = Pt(1.2)
    ftb = s5.shapes.add_textbox(Inches(0.85), Inches(5.78), Inches(11.6), Inches(0.85))
    fp0 = ftb.text_frame.paragraphs[0]
    fp0.text = "お問い合わせ・お見積りご依頼先：スマイルキッズ株式会社 営業部"
    fp0.font.name = FONT_JP
    fp0.font.size = Pt(14)
    fp0.font.bold = True
    fp0.font.color.rgb = COL_EMERALD_DARK
    fp1 = ftb.text_frame.add_paragraph()
    fp1.text = "本資料の掲載品番以外につきましても、ご予算・用途に応じたご提案が可能です。お気軽に担当営業までお申し付けください。"
    fp1.font.name = FONT_JP
    fp1.font.size = Pt(11)
    fp1.font.color.rgb = COL_TEXT
    fp1.space_before = Pt(4)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()


def generate_sales_assistant_pptx_bytes(result_dict, query_text="", created_date="", mode="meeting"):
    """
    AI営業アシスタントの抽出結果（result_dict）から、
    そのまま営業会議（mode='meeting'）または 得意先商談・提案書（mode='proposal'）に使える
    16:9 PowerPoint (.pptx) バイト列を生成する純粋関数。
    """
    if mode == "proposal":
        return _generate_client_proposal_pptx_bytes(result_dict, created_date=created_date)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]
    is_prop = (mode == "proposal")

    base_title = str(result_dict.get("pptx_title") or result_dict.get("title") or "営業分析レポート")
    title = f"ご提案資料：{base_title}" if is_prop else base_title
    period_label = str(result_dict.get("period_label") or "")
    kpis = result_dict.get("kpis") or []
    insights = result_dict.get("proposal_points") if (is_prop and result_dict.get("proposal_points")) else (result_dict.get("insights") or [])
    sort_by = result_dict.get("sort_by", "sales")
    tabs = result_dict.get("tabs") or []
    if is_prop:
        subtitle_hdr = f"スマイルキッズ株式会社　｜　対象期間：{period_label}　｜　作成日：{created_date}"
    else:
        subtitle_hdr = f"対象期間：{period_label}　｜　作成日：{created_date}　｜　指示：「{query_text[:36]}」" if query_text else f"対象期間：{period_label}　｜　作成日：{created_date}"

    page_no = 1

    # ==========================================================
    # Slide 1: エグゼクティブサマリー（KPIカード＋所見／提案ポイント）
    # ==========================================================
    s1 = prs.slides.add_slide(blank_layout)
    _add_slide_header(s1, f"🤝 {title}" if is_prop else f"📊 {title}", subtitle_hdr, page_no)

    accents = [COL_TEAL, COL_ACCENT, COL_BLUE, COL_AMBER] if is_prop else [COL_ACCENT, COL_TEAL, COL_AMBER, COL_BLUE]
    # 商談提案書モードでは「粗利」カードをお客様向けに出さない安全ガード
    kpi_list = [k for k in kpis if not (is_prop and ("粗利" in str(k.get("label", "")) or "原価" in str(k.get("label", ""))))][:4]
    if kpi_list:
        card_w = Inches(2.96) if len(kpi_list) >= 4 else Inches(3.96)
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

    if is_prop:
        prop_bullets = [b for b in insights if not any(sec in str(b) for sec in ("粗利", "原価", "上位3社シェア"))][:5]
        if not prop_bullets:
            prop_bullets = [
                "直近の市場売れ筋実績（確定データ）に基づき、導入効果の高い主力ラインナップをご提案いたします。",
                "在庫確保済みの即納可能品番を中心に、売れ筋サイズ・定番品目を優先ピックアップしております。",
                "貴社のお取引条件・ロットに応じた個別お見積り・サンプル手配も即日対応可能です。",
            ]
        _add_insight_box(
            s1,
            "🤝 ご提案のハイライト・おすすめポイント",
            prop_bullets,
            Inches(0.45),
            Inches(2.95),
            Inches(12.43),
            Inches(3.95),
            fill_rgb=COL_LIGHT_BLUE,
            border_rgb=COL_TEAL,
        )
    else:
        summary_bullets = insights[:6] if insights else [
            "本スライドは売上分析ダッシュボードの確定実績（1円・1個単位）から自動生成されています。",
            "次ページ以降に、商品別・会社別の売れ筋グラフと詳細ランキング表を掲載しています。",
        ]
        _add_insight_box(
            s1,
            "💡 営業参謀の分析所見・会議共有ポイント",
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

        # 1) 商品別・おすすめ提案品番スライド（グラフ＋TOP10表）
        if ("商品別" in clean_lbl or "おすすめ提案" in clean_lbl) and "クロス" not in clean_lbl:
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            val_col = "数量" if (sort_by == "qty" and "数量" in tab_df.columns) else (
                "全社販売数" if "全社販売数" in tab_df.columns else (
                    "販売金額" if "販売金額" in tab_df.columns else ("当年売上" if "当年売上" in tab_df.columns else tab_df.columns[-1])
                )
            )
            _add_slide_header(sl, f"📦 {clean_lbl}（売れ筋ラインナップ）" if is_prop else f"📦 {clean_lbl}（上位ランキング＆構成）", subtitle_hdr, page_no)
            _add_bar_chart(
                sl, tab_df, "商品名" if "商品名" in tab_df.columns else "商品コード", val_col,
                f"TOP8 {val_col}", Inches(0.40), Inches(1.18), Inches(5.35), Inches(5.75),
                max_bars=8, bar_rgb=COL_TEAL if is_prop else COL_ACCENT,
            )
            cols_spec = [
                ("順位", "順", 0.55, PP_ALIGN.CENTER),
                ("商品コード", "品番", 1.35, PP_ALIGN.LEFT),
                ("商品名", "商品名", 2.65, PP_ALIGN.LEFT),
                ("数量", "数量", 0.90, PP_ALIGN.RIGHT),
                ("全社販売数", "市場数量", 0.95, PP_ALIGN.RIGHT),
                ("当年数量", "数量", 0.90, PP_ALIGN.RIGHT),
                ("導入社数", "導入社数", 0.85, PP_ALIGN.RIGHT),
                ("有効フリー在庫", "在庫数", 0.90, PP_ALIGN.RIGHT),
            ]
            if not is_prop:
                cols_spec.extend([
                    ("販売金額", "販売金額", 1.25, PP_ALIGN.RIGHT),
                    ("当年売上", "当年売上", 1.25, PP_ALIGN.RIGHT),
                    ("粗利率", "粗利率", 0.85, PP_ALIGN.RIGHT),
                    ("構成比", "構成比", 0.85, PP_ALIGN.RIGHT),
                    ("前年比", "前年比", 0.85, PP_ALIGN.RIGHT),
                ])
            else:
                cols_spec.extend([
                    ("参考基準下代", "参考単価", 1.05, PP_ALIGN.RIGHT),
                    ("平均単価", "参考単価", 1.05, PP_ALIGN.RIGHT),
                    ("前年比", "市場伸長", 0.90, PP_ALIGN.RIGHT),
                ])
            _add_styled_table(sl, tab_df, cols_spec, Inches(5.90), Inches(1.22), Inches(7.00), Inches(5.65), max_rows=10)

        # 2) 会社別スライド（商談提案書モードでは他社情報を絶対に載せない安全ガード！）
        elif "会社別" in clean_lbl and "クロス" not in clean_lbl:
            if is_prop:
                continue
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
            if is_prop and "得意先名" in tab_df.columns:
                continue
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
            ]
            if not is_prop:
                cols_spec.append(("現行粗利率", "現行粗利", 0.90, PP_ALIGN.RIGHT))
            cols_spec.extend([
                ("期間販売数", "販売数", 0.90, PP_ALIGN.RIGHT),
                ("期間販売金額", "販売金額", 1.20, PP_ALIGN.RIGHT),
            ])
            for c_nm in tab_df.columns:
                if str(c_nm).startswith("試算単価"):
                    cols_spec.append((c_nm, str(c_nm), 1.05, PP_ALIGN.RIGHT))
                elif (not is_prop) and c_nm in ("改定後粗利率", "年間増収試算"):
                    cols_spec.append((c_nm, str(c_nm), 1.05, PP_ALIGN.RIGHT))
            _add_styled_table(sl, tab_df, cols_spec, Inches(0.45), Inches(1.22), Inches(12.43), Inches(5.65), max_rows=12)

        # 6) 在庫・確保状況／代替品候補
        elif "在庫" in clean_lbl or "代替" in clean_lbl:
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

        # 7) 離脱リスク・挽回ターゲット・低粗利アラート等の汎用問題解決スライド
        else:
            if is_prop and "得意先名" in tab_df.columns:
                continue
            page_no += 1
            sl = prs.slides.add_slide(blank_layout)
            _add_slide_header(sl, f"🚨 {clean_lbl}", subtitle_hdr, page_no)
            gen_cols = []
            for cn in list(tab_df.columns)[:9]:
                if is_prop and any(sec in str(cn) for sec in ("粗利", "原価")):
                    continue
                align = PP_ALIGN.CENTER if cn in ("順位", "番号", "担当者", "判定") else (
                    PP_ALIGN.RIGHT if pd.api.types.is_numeric_dtype(tab_df[cn]) or "率" in str(cn) or "比" in str(cn) else PP_ALIGN.LEFT
                )
                ratio = 0.55 if cn in ("順位", "番号") else (2.4 if cn in ("得意先名", "商品名", "アクション提案") else 1.1)
                gen_cols.append((cn, str(cn), ratio, align))
            _add_styled_table(sl, tab_df, gen_cols, Inches(0.45), Inches(1.22), Inches(12.43), Inches(5.65), max_rows=12)

    buf = io.BytesIO()
    prs.save(buf)
    return buf.getvalue()
