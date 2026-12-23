# -*- coding: utf-8 -*-
"""
営業会議ダッシュボード（統合版）ビュー
(app.py から Step 3-7 として分離)
"""
import re
import time

import pandas as pd
import streamlit as st

from core.normalizers import (
    _exclude_smilekids_cust,
    _now_jst_safe,
    clean_cust_name,
    clean_num,
    normalize_target_staff_name,
)
from core.sales_calc import (
    _build_meeting_inventory_alert_summary,
    build_customer_all_products_df,
)
from exports.excel_export import (
    build_meeting_comparison_card_data,
    generate_excel_bytes,
    generate_meeting_comparison_excel,
    generate_meeting_top_cust_excel,
    render_meeting_card_html,
)
from exports.pptx_meeting import generate_sales_meeting_pptx


_MTG_DEPT_MAP = {
    "__DEPT_1__": ("小泉", "水原", "西山", "松平", "河端"),
    "__DEPT_2__": ("壯太", "壮太", "社長", "鈴木", "穴山", "川村", "田中"),
}


def _is_in_mtg_dept(staff_val, dept_key):
    s = str(staff_val or "").strip()
    if not s:
        return False
    keys = _MTG_DEPT_MAP.get(dept_key)
    if not keys:
        return s == dept_key
    if dept_key == "__DEPT_2__" and (s == "原" or s.startswith("原")):
        return True
    return any(k in s for k in keys)


def _filter_df_by_mtg_staff(df_in, cur_m_staff, col="担当者"):
    if df_in is None or df_in.empty or cur_m_staff == "（すべて）" or col not in df_in.columns:
        return df_in
    if cur_m_staff in _MTG_DEPT_MAP:
        return df_in[df_in[col].map(lambda x: _is_in_mtg_dept(x, cur_m_staff))]
    return df_in[df_in[col] == cur_m_staff]


def _default_df_to_md_table(df_in, max_rows=30):
    """単体テスト・フォールバック用の軽量Markdownテーブル変換"""
    if df_in is None or df_in.empty:
        return "（該当データなし）"
    sub = df_in.head(max_rows)
    cols = [str(c) for c in sub.columns]
    lines = [
        "| " + " | ".join(cols) + " |",
        "| " + " | ".join(["---"] * len(cols)) + " |",
    ]
    for _, r in sub.iterrows():
        vals = [str(v).replace("|", "\\|").replace("\n", " ") for v in r.tolist()]
        lines.append("| " + " | ".join(vals) + " |")
    return "\n".join(lines)


def build_meeting_notebook_markdown(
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
    max_yayoi_str="",
    df_to_md_table_fn=None,
):
    """営業会議ダッシュボード（統合版）の全確定データ＋各社の営業活動・今後の予定メモを Gemini Notebook 用 Markdown へ出力"""
    _md_tbl = df_to_md_table_fn or _default_df_to_md_table
    now_s = _now_jst_safe().strftime("%Y/%m/%d %H:%M")
    k_sales = int(kpi_dict.get("sales", 0))
    k_tgt = int(kpi_dict.get("target", 0))
    k_bl = int(kpi_dict.get("backlog", 0))
    k_fc = int(kpi_dict.get("forecast", k_sales + k_bl))
    k_yoy_diff = int(kpi_dict.get("yoy_diff", 0))
    k_prof = int(kpi_dict.get("profit", 0))
    k_custs = int(kpi_dict.get("cust_cnt", 0))

    md_parts = [
        f"# 営業会議アーカイブ（{tgt_ym_label} ／ 対象：{staff_label}）",
        "",
        "## 1. 会議データ前提",
        f"- **集計期間**: {period_label}",
        f"- **比較シート基準月**: {tgt_ym_label}",
        f"- **対象担当**: {staff_label}",
        f"- **弥生データ最新日**: {max_yayoi_str or '-'} ／ **出力日時**: {now_s} JST",
        f"- **見込計上基準**: {kpi_dict.get('backlog_note', '-')}",
        "",
        "## 2. エグゼクティブKPIサマリー（確定値）",
        "| 指標 | 実績・数値 | 補足 |",
        "| --- | --- | --- |",
        f"| 確定売上合計 | ¥{k_sales:,} | 目標 ¥{k_tgt:,}（差額 {k_sales - k_tgt:+,}円） |",
        f"| 目標達成率 | {kpi_dict.get('ach_str', '-')} | 通期進捗率: {kpi_dict.get('ytd_ach_str', '-')} |",
        f"| 着地見込（未出荷残含） | ¥{k_fc:,} | 未出荷残 +¥{k_bl:,} ／ 見込達成率 {kpi_dict.get('fc_ach_str', '-')} |",
        f"| 前年同期比 | {kpi_dict.get('yoy_str', '-')} | 前年差 {k_yoy_diff:+,}円 |",
        f"| 粗利額（粗利率） | ¥{k_prof:,}（{kpi_dict.get('margin_str', '-')}） | 稼働得意先数 {k_custs:,}社 |",
        f"| 在庫アラート | 確保割れ {int(shortage_cnt):,}品番 ／ 要発注 {int(reorder_cnt):,}品番 | 処分品除く |",
        "",
    ]

    if staff_df is not None and not staff_df.empty:
        s_cols = [c for c in ["順位", "担当者", "販売金額", "未出荷注文残", "着地見込額(残含)", "期間目標額", "目標達成率", "見込達成率(残含)", "通期進捗率", "前年比", "増減額", "粗利額", "粗利率"] if c in staff_df.columns]
        md_parts += [
            "## 3. 担当者別 売上・目標達成実績",
            _md_tbl(staff_df[s_cols], max_rows=30),
            "",
        ]

    if top_cust_df is not None and not top_cust_df.empty:
        tc_cols = [c for c in ["順位", "客先名", "売上実績", "前年実績", "前年比", "増減", "今期累計実績", "前期累計実績", "累計前年比"] if c in top_cust_df.columns]
        md_parts += [
            f"## 4. 上位客先別 売上実績（{tgt_ym_label}）",
            _md_tbl(top_cust_df[tc_cols], max_rows=35),
            "",
        ]

    if (up_cust_df is not None and not up_cust_df.empty) or (down_cust_df is not None and not down_cust_df.empty):
        md_parts.append("## 5. 得意先別 前年比 変動トピック")
        if up_cust_df is not None and not up_cust_df.empty:
            uc_cols = [c for c in ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"] if c in up_cust_df.columns]
            md_parts += ["### 大幅アップ 得意先 TOP10", _md_tbl(up_cust_df[uc_cols], max_rows=10), ""]
        if down_cust_df is not None and not down_cust_df.empty:
            dc_cols = [c for c in ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"] if c in down_cust_df.columns]
            md_parts += ["### 要注意ダウン 得意先 TOP10", _md_tbl(down_cust_df[dc_cols], max_rows=10), ""]

    if new_prod_df is not None and not new_prod_df.empty:
        np_cols = [c for c in ["順位", "商品コード", "商品名", "初回売上日", "導入社数", "数量", "販売金額", "粗利額", "粗利率"] if c in new_prod_df.columns]
        md_parts += [
            "## 6. 直近1年 新商品売上 TOP15",
            _md_tbl(new_prod_df[np_cols], max_rows=15),
            "",
        ]

    if inv_alert_df is not None and not inv_alert_df.empty:
        ia_cols = [c for c in ["判定", "倉庫", "商品コード", "商品名", "良品在庫", "入荷予定", "弥生確保数", "有効フリー在庫", "発注点", "発注検討差", "入荷予定日"] if c in inv_alert_df.columns]
        md_parts += [
            f"## 7. 在庫不足・要発注アラート（確保割れ {int(shortage_cnt)}件 ／ 要発注 {int(reorder_cnt)}件）",
            _md_tbl(inv_alert_df[ia_cols], max_rows=25),
            "",
        ]

    if cards_data:
        md_parts.append(f"## 8. 上位社 売上比較シート ＆ 営業活動・今後の予定メモ（{tgt_ym_label}）")
        for ci, card in enumerate(cards_data, 1):
            cur_top_s = " / ".join(
                f"{r['sku']}({int(r['qty']):,}個・¥{int(r['amt']):,})"
                for r in (card.get("cur_rows") or []) if str(r.get("sku", "")).strip()
            ) or "なし"
            ly_top_s = " / ".join(
                f"{r['sku']}({int(r['qty']):,}個・¥{int(r['amt']):,})"
                for r in (card.get("ly_rows") or []) if str(r.get("sku", "")).strip()
            ) or "なし"
            act_t = str(card.get("activity_text", "") or "").strip() or "（未記入）"
            pln_t = str(card.get("plan_text", "") or "").strip() or "（未記入）"
            md_parts += [
                f"### {ci}. {card.get('cust_name', '')}（ID: {card.get('cust_id', '-') or '-'}）",
                f"- **{card.get('cur_label', '当月')}**: ¥{int(card.get('cur_total', 0)):,}（前年 ¥{int(card.get('ly_total', 0)):,} ／ 昨対比 **{card.get('yoy_rate', '-')}**）",
                f"- **{card.get('next_label', '次月進捗')}**: {card.get('as_of_label', '')} ¥{int(card.get('next_total', 0)):,}（前年同月 ¥{int(card.get('prev_fy_total', 0)):,} ／ 昨対進捗 **{card.get('next_yoy_rate', '-')}**）",
                f"- **当月主力TOP5**: {cur_top_s}",
                f"- **前年主力TOP5**: {ly_top_s}",
                f"- **この1ヶ月の主な営業活動**: {act_t}",
                f"- **今後の予定**: {pln_t}",
                "",
            ]

    md_parts += [
        "## 9. Gemini Notebook 活用プロンプト例",
        "- 「先月の『今後の予定』に書かれていた施策のうち、今月の『主な営業活動』に結果が出ていない案件を一覧にして」",
        "- 「過去3ヶ月分のアーカイブを横断して、売上が継続して落ちている取引先と共通要因をまとめて」",
        "- 「今回の会議サマリーから、経営陣向けの3分報告スライド構成（5枚）を作って」",
    ]
    return "\n".join(md_parts)


@st.cache_resource(show_spinner=False, max_entries=1)
def _get_meeting_clean_df_cached(df_len, data_sig, _df):
    """営業会議用：スマイルキッズ（自社拠点）除外済みDataFrameを初回1回だけ作成・共有"""
    return _exclude_smilekids_cust(_df)


def compute_meeting_core_pure(m_df_clean, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, fiscal_year, latest_ym):
    """営業会議KPI・担当者別基本集計の純粋計算関数"""
    if m_df_clean is None or m_df_clean.empty:
        return pd.DataFrame(), 0, 0, 0, 0, 0
    m_cur_all = m_df_clean[(m_df_clean["年月"] >= m_s_ym) & (m_df_clean["年月"] <= m_e_ym)]
    m_ly_all = m_df_clean[(m_df_clean["年月"] >= m_ly_s_ym) & (m_df_clean["年月"] <= m_ly_e_ym)]
    m_cur_df = m_cur_all if cur_m_staff == "（すべて）" else _filter_df_by_mtg_staff(m_cur_all, cur_m_staff)
    m_ly_df = m_ly_all if cur_m_staff == "（すべて）" else _filter_df_by_mtg_staff(m_ly_all, cur_m_staff)

    if not m_cur_df.empty:
        m_st_base = m_cur_df.groupby("担当者").agg(
            販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"),
            粗利額=("粗利額", "sum"), 担当得意先数=("得意先名", "nunique"), 取扱品目数=("商品コード", "nunique"),
        ).reset_index()
        m_st_base = m_st_base[m_st_base["担当者"].astype(str).str.strip() != ""]
        if not m_ly_df.empty:
            _ly_st_m = m_ly_df.groupby("担当者").agg(前年売上額=("金額", "sum")).reset_index()
            m_st_base = pd.merge(m_st_base, _ly_st_m, on="担当者", how="left").fillna(0)
        else:
            m_st_base["前年売上額"] = 0
        m_st_base["前年売上額"] = m_st_base["前年売上額"].astype(int)
    else:
        m_st_base = pd.DataFrame()

    kpi_sales = int(m_cur_df["金額"].sum()) if not m_cur_df.empty else 0
    kpi_prof = int(m_cur_df["粗利額"].sum()) if not m_cur_df.empty else 0
    kpi_cust_cnt = int(m_cur_df["得意先名"].nunique()) if not m_cur_df.empty else 0
    if cur_m_staff == "（すべて）":
        kpi_ly = int(m_ly_all["金額"].sum()) if not m_ly_all.empty else 0
    else:
        _cur_st_custs = set(m_cur_df["得意先名"].dropna().unique()) if not m_cur_df.empty else set()
        if _cur_st_custs and not m_ly_all.empty:
            kpi_ly = int(m_ly_all[m_ly_all["得意先名"].isin(_cur_st_custs)]["金額"].sum())
        else:
            kpi_ly = int(m_ly_df["金額"].sum()) if not m_ly_df.empty else 0

    _ytd_start_ym = f"{fiscal_year}年07月"
    _ytd_scope = m_df_clean[(m_df_clean["年月"] >= _ytd_start_ym) & (m_df_clean["年月"] <= latest_ym)]
    if cur_m_staff != "（すべて）":
        _ytd_scope = _filter_df_by_mtg_staff(_ytd_scope, cur_m_staff)
    _ytd_sales = int(_ytd_scope["金額"].sum()) if not _ytd_scope.empty else 0

    return m_st_base, kpi_sales, kpi_prof, kpi_cust_cnt, kpi_ly, _ytd_sales


@st.cache_data(show_spinner=False, max_entries=16, ttl=900)
def _compute_meeting_core_cached(df_len, data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, fiscal_year, latest_ym, _df):
    """営業会議KPI・担当者別基本集計をキャッシュし、タブ切替やPOP開閉のたびに27万行を再計算しない"""
    m_df_clean = _get_meeting_clean_df_cached(df_len, data_sig, _df)
    return compute_meeting_core_pure(m_df_clean, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, fiscal_year, latest_ym)


def compute_meeting_topics_pure(
    m_df_clean,
    m_s_ym,
    m_e_ym,
    m_ly_s_ym,
    m_ly_e_ym,
    cur_m_staff,
    one_year_ago_iso,
    cust_to_staff_map=None,
    first_seen_map=None,
):
    """Tab⑤ 変動・注目トピック（大幅ダウン/大幅アップ得意先・新商品TOP10）の純粋計算関数"""
    if m_df_clean is None or m_df_clean.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()
    c2s_map = cust_to_staff_map or {}
    m_first_seen = first_seen_map or {}

    m_cur_all = m_df_clean[(m_df_clean["年月"] >= m_s_ym) & (m_df_clean["年月"] <= m_e_ym)]
    m_ly_all = m_df_clean[(m_df_clean["年月"] >= m_ly_s_ym) & (m_df_clean["年月"] <= m_ly_e_ym)]
    m_cur_df = m_cur_all if cur_m_staff == "（すべて）" else _filter_df_by_mtg_staff(m_cur_all, cur_m_staff)
    m_ly_df = m_ly_all if cur_m_staff == "（すべて）" else _filter_df_by_mtg_staff(m_ly_all, cur_m_staff)

    _c_cur_t = m_cur_df.groupby("得意先名").agg(担当者=("担当者", "last"), 当年売上=("金額", "sum")).reset_index() if not m_cur_df.empty else pd.DataFrame(columns=["得意先名", "担当者", "当年売上"])
    if cur_m_staff == "（すべて）":
        _c_ly_t = m_ly_all.groupby("得意先名").agg(前年売上=("金額", "sum")).reset_index() if not m_ly_all.empty else pd.DataFrame(columns=["得意先名", "前年売上"])
    else:
        _topic_cust_pool = set(_c_cur_t["得意先名"].dropna().unique()) | (set(m_ly_df["得意先名"].dropna().unique()) if not m_ly_df.empty else set())
        _ly_pool_df = m_ly_all[m_ly_all["得意先名"].isin(_topic_cust_pool)] if (_topic_cust_pool and not m_ly_all.empty) else pd.DataFrame()
        _c_ly_t = _ly_pool_df.groupby("得意先名").agg(前年売上=("金額", "sum")).reset_index() if not _ly_pool_df.empty else pd.DataFrame(columns=["得意先名", "前年売上"])

    _c_diff_t = pd.merge(_c_cur_t, _c_ly_t, on="得意先名", how="outer").fillna(0)
    if not _c_diff_t.empty:
        _c_diff_t["担当者"] = _c_diff_t.apply(lambda r: str(r["担当者"]).strip() if str(r["担当者"]).strip() not in ("", "0", "0.0") else c2s_map.get(str(r["得意先名"]), ""), axis=1)
        _c_diff_t["当年売上"] = _c_diff_t["当年売上"].astype(int)
        _c_diff_t["前年売上"] = _c_diff_t["前年売上"].astype(int)
        _c_diff_t["増減額"] = _c_diff_t["当年売上"] - _c_diff_t["前年売上"]
        _c_diff_t["前年比"] = _c_diff_t.apply(lambda r: f"{(r['当年売上']/r['前年売上']*100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"), axis=1)
        m_up_cust_df = _c_diff_t[_c_diff_t["増減額"] > 0].sort_values("増減額", ascending=False).head(10).reset_index(drop=True)
        m_down_cust_df = _c_diff_t[_c_diff_t["増減額"] < 0].sort_values("増減額", ascending=True).head(10).reset_index(drop=True)
    else:
        m_up_cust_df, m_down_cust_df = pd.DataFrame(), pd.DataFrame()

    one_yr_ts = pd.Timestamp(one_year_ago_iso)
    _true_new_skus_m = {sk for sk, fdt in m_first_seen.items() if pd.notna(fdt) and fdt >= one_yr_ts}
    _np_sub_m = m_cur_df[m_cur_df["商品コード"].isin(_true_new_skus_m)] if not m_cur_df.empty else pd.DataFrame()
    if not _np_sub_m.empty:
        m_new_prod_df = _np_sub_m.groupby(["商品コード", "商品名"]).agg(
            販売金額=("金額", "sum"), 数量=("数量", "sum"), 粗利額=("粗利額", "sum"), 導入社数=("得意先名", "nunique")
        ).reset_index().sort_values("販売金額", ascending=False).head(10).reset_index(drop=True)
        m_new_prod_df["初回売上日"] = m_new_prod_df["商品コード"].map(lambda c: m_first_seen.get(c).strftime("%Y/%m/%d") if pd.notna(m_first_seen.get(c)) else "-")
        m_new_prod_df["粗利率"] = m_new_prod_df.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        m_new_prod_df.insert(0, "順位", range(1, len(m_new_prod_df) + 1))
        m_new_prod_df = m_new_prod_df[["順位", "商品コード", "商品名", "初回売上日", "導入社数", "数量", "販売金額", "粗利額", "粗利率"]]
    else:
        m_new_prod_df = pd.DataFrame()

    return m_up_cust_df, m_down_cust_df, m_new_prod_df


@st.cache_data(show_spinner=False, max_entries=16, ttl=900)
def _compute_meeting_topics_cached(
    df_len, data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, one_year_ago_iso, max_date_str, jan_len,
    _df, _cust_to_staff_map, _build_sales_lookup_cache,
):
    """Tab⑤ 変動・注目トピック（大幅ダウン/大幅アップ得意先・新商品TOP10）をキャッシュ計算"""
    m_df_clean = _get_meeting_clean_df_cached(df_len, data_sig, _df)
    m_first_seen, *_ = _build_sales_lookup_cache(df_len, max_date_str, jan_len)
    return compute_meeting_topics_pure(
        m_df_clean, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, one_year_ago_iso,
        cust_to_staff_map=_cust_to_staff_map, first_seen_map=m_first_seen,
    )


@st.cache_data(show_spinner=False, max_entries=2, ttl=900)
def _build_meeting_inventory_alert_cached(
    inv_sig, name_len, df_len, max_date_str, jan_len,
    _logi_inv_map, _yayoi_kakuho_map, _hacchu_master_map, _build_sales_lookup_cache,
):
    """在庫不足・要発注アラート集計表をキャッシュ（毎回3,000SKUループしない）"""
    _, m_code_to_name_c, *_ = _build_sales_lookup_cache(df_len, max_date_str, jan_len)
    return _build_meeting_inventory_alert_summary(
        _logi_inv_map, _yayoi_kakuho_map, _hacchu_master_map, m_code_to_name_c
    )


def build_mtg_top_cust_pure(m_df_clean, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=20):
    """Tab② 上位客先別売上実績（合計行付き）の純粋計算関数"""
    if m_df_clean is None or m_df_clean.empty:
        return pd.DataFrame()
    m_single_cur = m_df_clean[m_df_clean["年月"] == m_tgt_ym]
    if cur_m_staff != "（すべて）":
        m_single_cur = _filter_df_by_mtg_staff(m_single_cur, cur_m_staff)
    m_single_ly_all = m_df_clean[m_df_clean["年月"] == mt_ly_ym]
    m_ytd_cur_all = m_df_clean[(m_df_clean["年月"] >= mt_term_s) & (m_df_clean["年月"] <= m_tgt_ym)]
    m_ytd_ly_all = m_df_clean[(m_df_clean["年月"] >= mt_ly_term_s) & (m_df_clean["年月"] <= mt_ly_term_e)]

    c_s = m_single_cur.groupby("得意先名")["金額"].sum() if not m_single_cur.empty else pd.Series(dtype=float)
    l_s = m_single_ly_all.groupby("得意先名")["金額"].sum() if not m_single_ly_all.empty else pd.Series(dtype=float)
    yc_s = m_ytd_cur_all.groupby("得意先名")["金額"].sum() if not m_ytd_cur_all.empty else pd.Series(dtype=float)
    yl_s = m_ytd_ly_all.groupby("得意先名")["金額"].sum() if not m_ytd_ly_all.empty else pd.Series(dtype=float)
    t_list = c_s.nlargest(top_n).index.tolist() if not c_s.empty else []
    rows_tc = []
    t1 = t2 = t3 = t4 = 0
    for rk_i, cn in enumerate(t_list, 1):
        v1, v2, v3, v4 = int(c_s.get(cn, 0)), int(l_s.get(cn, 0)), int(yc_s.get(cn, 0)), int(yl_s.get(cn, 0))
        t1 += v1; t2 += v2; t3 += v3; t4 += v4
        rows_tc.append({
            "順位": str(rk_i), "客先名": cn, "売上実績": v1, "前年実績": v2,
            "前年比": f"{(v1/v2*100):.0f}%" if v2 != 0 else "-", "増減": v1 - v2,
            "今期累計実績": v3, "前期累計実績": v4,
            "累計前年比": f"{(v3/v4*100):.0f}%" if v4 != 0 else "-",
        })
    if not rows_tc:
        return pd.DataFrame()
    tot_tc = pd.DataFrame([{
        "順位": "", "客先名": "合計", "売上実績": t1, "前年実績": t2,
        "前年比": f"{(t1/t2*100):.0f}%" if t2 != 0 else "-", "増減": t1 - t2,
        "今期累計実績": t3, "前期累計実績": t4,
        "累計前年比": f"{(t3/t4*100):.0f}%" if t4 != 0 else "-",
    }])
    return pd.concat([pd.DataFrame(rows_tc), tot_tc], ignore_index=True)


@st.cache_data(show_spinner=False, max_entries=16, ttl=900)
def _build_mtg_top_cust_cached(df_len, data_sig, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=20, _df=None):
    """Tab② 上位客先別売上実績をキャッシュ"""
    m_df_clean = _get_meeting_clean_df_cached(df_len, data_sig, _df)
    return build_mtg_top_cust_pure(m_df_clean, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=top_n)


def render_meeting_dashboard_view(ctx):
    """🏛️ 営業会議ダッシュボード（統合版）画面を描画"""
    LOCAL_MEETING_MODE = ctx["LOCAL_MEETING_MODE"]
    df = ctx["df"]
    _data_sig = ctx["_data_sig"]
    valid_ym = ctx["valid_ym"]
    desc_valid_ym = ctx["desc_valid_ym"]
    max_date = ctx["max_date"]
    cached_staff_list = ctx["cached_staff_list"]
    cached_cust_to_staff_map = ctx["cached_cust_to_staff_map"]
    _max_dt_str = ctx["_max_dt_str"]
    latest_ym = ctx["latest_ym"]
    idx = ctx["idx"]
    fiscal_year = ctx["fiscal_year"]
    one_year_ago_date = ctx["one_year_ago_date"]
    ao_info = ctx["ao_info"]
    ng_info = ctx["ng_info"]
    kk_info = ctx["kk_info"]
    hc_info = ctx["hc_info"]
    staff_target_master = ctx["staff_target_master"]
    customer_master_df = ctx["customer_master_df"]
    jan_title_dict = ctx["jan_title_dict"]
    member_default_min_map = ctx["member_default_min_map"]
    yayoi_kakuho_df = ctx["yayoi_kakuho_df"]
    logi_inv_map = ctx["logi_inv_map"]
    yayoi_kakuho_map = ctx["yayoi_kakuho_map"]
    hacchu_master_map = ctx["hacchu_master_map"]

    clear_all_app_caches = ctx["clear_all_app_caches"]
    _norm_ymd10_global = ctx["_norm_ymd10_global"]
    _get_b2b_unship_for_period = ctx["_get_b2b_unship_for_period"]
    _build_sales_lookup_cache = ctx["_build_sales_lookup_cache"]
    ensure_customer_master = ctx["ensure_customer_master"]
    ensure_inventory_masters = ctx["ensure_inventory_masters"]
    ensure_jan_master = ctx["ensure_jan_master"]
    ensure_member_price_master = ctx["ensure_member_price_master"]
    load_saved_meeting_sheet_data = ctx["load_saved_meeting_sheet_data"]
    merge_and_save_meeting_sheet = ctx["merge_and_save_meeting_sheet"]
    render_universal_table = ctx["render_universal_table"]
    render_month_calendar_picker = ctx["render_month_calendar_picker"]
    render_clickable_customer_table = ctx["render_clickable_customer_table"]
    show_customer_yoy_product_diff_dialog = ctx["show_customer_yoy_product_diff_dialog"]
    render_clickable_product_table = ctx["render_clickable_product_table"]
    show_product_inventory_dialog = ctx["show_product_inventory_dialog"]
    render_clickable_staff_backlog_table = ctx["render_clickable_staff_backlog_table"]
    show_staff_backlog_dialog = ctx["show_staff_backlog_dialog"]
    _df_to_md_table = ctx["_df_to_md_table"]

    if "mtg_sel_staff" not in st.session_state:
        st.session_state["mtg_sel_staff"] = "（すべて）"
    if "mtg_sub_tab" not in st.session_state:
        st.session_state["mtg_sub_tab"] = "staff"
    if "mtg_clean_proj_mode" not in st.session_state:
        st.session_state["mtg_clean_proj_mode"] = False
    if "mtg_freeze_sync" not in st.session_state:
        st.session_state["mtg_freeze_sync"] = True
    if "m_hub_ed_ver" not in st.session_state:
        st.session_state["m_hub_ed_ver"] = 0

    # --- 最上部：タイトル ＋ 会議中ロック ＋ 投影スッキリ表示 ＋ PowerPoint一括出力 ---
    hdr_c1, hdr_c2, hdr_c3, hdr_c4 = st.columns([2.35, 1.15, 1.15, 1.35])
    with hdr_c1:
        st.markdown(
            "<div class='mtg-proj-hdr'>"
            "<span style='font-size:17px; font-weight:800;'>🏛️ 営業会議ダッシュボード（統合版）</span>"
            "<span style='font-size:11.5px; color:#bfdbfe;'>全4帳票＋変動トピック＋PowerPoint出力</span>"
            "</div>",
            unsafe_allow_html=True,
        )
    with hdr_c2:
        if LOCAL_MEETING_MODE:
            if st.button("🔄 ローカル最新再読込", use_container_width=True, key="mtg_local_reload_btn", help="PC内（Gドライブ）の最新CSV・在庫ファイルを手動で再読込します"):
                clear_all_app_caches()
                st.rerun()
        else:
            st.toggle(
                "🔒 会議中ロック",
                value=bool(st.session_state.get("mtg_freeze_sync", True)),
                key="mtg_freeze_sync",
                help="ONの間はGoogleドライブ自動同期を一時停止し、長時間の会議でも途中で重くなったりキャッシュが消えるのを防ぎます。",
            )
    with hdr_c3:
        _prev_proj = bool(st.session_state.get("mtg_clean_proj_mode", False))
        _new_proj = st.toggle("🖥️ 投影スッキリ", value=_prev_proj, key="mtg_clean_proj_toggle_ui")
        if _new_proj != _prev_proj:
            st.session_state["mtg_clean_proj_mode"] = _new_proj
            st.rerun()
    with hdr_c4:
        pptx_btn_slot = st.empty()

    # --- 共通期間コントロールバー ---
    p_c1, p_c2, p_c3 = st.columns([2.1, 1.85, 1.05])
    with p_c1:
        mtg_period_mode = st.radio(
            "📅 対象期間（全ボタン共通）",
            ["当月", "前月", "当期累計", "前期累計", "月度指定"],
            horizontal=True,
            key="mtg_period_mode_radio",
        )
    prev_ym_val = valid_ym[max(0, idx - 1)] if valid_ym else latest_ym
    with p_c2:
        if mtg_period_mode == "月度指定":
            _mtg_m_cur = st.session_state.get("mtg_manual_ym_sel", desc_valid_ym[0])
            if _mtg_m_cur not in desc_valid_ym:
                _mtg_m_cur = desc_valid_ym[0]
            sel_manual_ym = render_month_calendar_picker(
                "📅 基準月度を選択", desc_valid_ym, _mtg_m_cur, mode="single", key="mtg_manual_ym_sel"
            )
            st.session_state["mtg_manual_ym_sel"] = sel_manual_ym
        else:
            sel_manual_ym = latest_ym if mtg_period_mode in ("当月", "当期累計") else (prev_ym_val if mtg_period_mode == "前月" else f"{fiscal_year}年06月")
            if sel_manual_ym not in desc_valid_ym and desc_valid_ym:
                sel_manual_ym = desc_valid_ym[0]
            st.caption(f"📌 比較シート基準月：**{sel_manual_ym}**")
    with p_c3:
        mtg_inc_kakuho = st.checkbox("🔒 弥生在庫確保残も着地見込に含める", value=False, key="mtg_inc_kakuho_chk")

    if mtg_period_mode == "当月":
        m_s_ym, m_e_ym = latest_ym, latest_ym
        m_period_text = f"{latest_ym}（単月）"
    elif mtg_period_mode == "前月":
        m_s_ym, m_e_ym = prev_ym_val, prev_ym_val
        m_period_text = f"{prev_ym_val}（単月）"
    elif mtg_period_mode == "当期累計":
        m_s_ym, m_e_ym = f"{fiscal_year}年07月", latest_ym
        m_period_text = f"{m_s_ym} 〜 {m_e_ym}（当期累計）"
    elif mtg_period_mode == "前期累計":
        m_s_ym, m_e_ym = f"{fiscal_year - 1}年07月", f"{fiscal_year}年06月"
        m_period_text = f"{m_s_ym} 〜 {m_e_ym}（前期累計）"
    else:
        m_s_ym, m_e_ym = sel_manual_ym, sel_manual_ym
        m_period_text = f"{sel_manual_ym}（単月）"

    m_s_y, m_s_m = int(m_s_ym[:4]), int(m_s_ym[5:7])
    m_e_y, m_e_m = int(m_e_ym[:4]), int(m_e_ym[5:7])
    m_ly_s_ym = f"{m_s_y - 1}年{m_s_m:02d}月"
    m_ly_e_ym = f"{m_e_y - 1}年{m_e_m:02d}月"
    m_ly_period_text = f"{m_ly_s_ym}" if m_ly_s_ym == m_ly_e_ym else f"{m_ly_s_ym} 〜 {m_ly_e_ym}"
    m_active_months = [int(ym[5:7]) for ym in valid_ym if m_s_ym <= ym <= m_e_ym]
    if not m_active_months:
        m_active_months = [m_e_m]

    m_bl_start_str = f"{m_s_y:04d}-{m_s_m:02d}-01"
    m_bl_end_str = (pd.Timestamp(year=m_e_y, month=m_e_m, day=1) + pd.offsets.MonthEnd(1)).strftime("%Y-%m-%d")

    # --- A. 組織（全社/1課/2課）＆ 担当者ワンクリック切替バー ---
    _base_staff_order = ["小泉", "水原", "西山", "松平", "鈴木", "穴山", "川村", "田中", "原"]
    _extra_st = [s for s in cached_staff_list if s not in _base_staff_order and s not in ("", "安部", "萩原", "河端")]
    _all_staff_order = _base_staff_order + _extra_st
    cur_m_staff = st.session_state.get("mtg_sel_staff", "（すべて）")
    if "mtg_sel_dept" not in st.session_state:
        st.session_state["mtg_sel_dept"] = cur_m_staff if cur_m_staff in _MTG_DEPT_MAP else "ALL"
    cur_m_dept = st.session_state.get("mtg_sel_dept", "ALL")
    if cur_m_dept == "__DEPT_1__":
        _vis_staff = [s for s in _all_staff_order if _is_in_mtg_dept(s, "__DEPT_1__")]
    elif cur_m_dept == "__DEPT_2__":
        _vis_staff = [s for s in _all_staff_order if _is_in_mtg_dept(s, "__DEPT_2__")]
    else:
        _vis_staff = _all_staff_order
    _org_items = [
        ("（すべて）", "ALL", "🏢 全社"),
        ("__DEPT_1__", "__DEPT_1__", "👥 1課" + (" ◀" if (cur_m_dept == "__DEPT_1__" and cur_m_staff != "__DEPT_1__") else "")),
        ("__DEPT_2__", "__DEPT_2__", "👥 2課" + (" ◀" if (cur_m_dept == "__DEPT_2__" and cur_m_staff != "__DEPT_2__") else "")),
    ]
    _col_w = [1.15, 1.05, 1.05, 0.18] + [1.0] * len(_vis_staff)
    st_cols = st.columns(_col_w)
    for o_i, (o_val, o_dept, o_lbl) in enumerate(_org_items):
        with st_cols[o_i]:
            if st.button(
                o_lbl,
                key=f"mtg_org_pill_{o_i}_{o_dept}",
                type="primary" if cur_m_staff == o_val else "secondary",
                use_container_width=True,
            ):
                st.session_state["mtg_sel_dept"] = o_dept
                st.session_state["mtg_sel_staff"] = o_val
                st.rerun()
    with st_cols[3]:
        st.markdown("<div style='border-left:2px solid #cbd5e1; height:32px; margin:2px auto; width:2px;'></div>", unsafe_allow_html=True)
    for s_i, s_val in enumerate(_vis_staff):
        with st_cols[4 + s_i]:
            if st.button(
                s_val,
                key=f"mtg_staff_pill_{cur_m_dept}_{s_val}",
                type="primary" if cur_m_staff == s_val else "secondary",
                use_container_width=True,
            ):
                if cur_m_staff != s_val:
                    st.session_state["mtg_sel_staff"] = s_val
                    st.rerun()

    cur_m_staff = st.session_state.get("mtg_sel_staff", "（すべて）")
    cur_staff_disp = (
        "全社" if cur_m_staff == "（すべて）"
        else ("1課" if cur_m_staff == "__DEPT_1__"
              else ("2課" if cur_m_staff == "__DEPT_2__" else f"{cur_m_staff} 担当"))
    )

    # ★高速キャッシュ：KPI＆担当者別ベース集計を即座に取得（27万行フルスキャンなし）
    m_st_base, kpi_sales, kpi_prof, kpi_cust_cnt, kpi_ly, _ytd_sales = _compute_meeting_core_cached(
        len(df), _data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym, cur_m_staff, fiscal_year, latest_ym, _df=df
    )

    # B2B未出荷残（対象期間内のみ厳密抽出）＋ 任意で弥生在庫確保残
    m_b2b_by_staff, m_b2b_ord_df, m_b2b_det_df, m_b2b_ex_df, m_is_past_closed, m_bl_note = _get_b2b_unship_for_period(
        m_bl_start_str, m_bl_end_str, len(df), cached_cust_to_staff_map
    )

    m_yayoi_kk_by_staff = {}
    m_yayoi_kk_rows = []
    if mtg_inc_kakuho and not m_is_past_closed:
        logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map = ensure_inventory_masters()
        _, member_default_min_map = ensure_member_price_master()
        if not yayoi_kakuho_df.empty:
            _sku_avg_p = df[df["数量"] > 0].groupby("商品コード")["単価"].last().to_dict() if not df.empty else {}
            for _, kr in yayoi_kakuho_df.iterrows():
                _due = _norm_ymd10_global(kr.get("納入期日", ""))
                _rec = _norm_ymd10_global(kr.get("受注日", ""))
                _kk_b = _due or _rec
                if _kk_b and not (m_bl_start_str <= _kk_b <= m_bl_end_str):
                    continue
                _stk = normalize_target_staff_name(str(kr.get("担当者", "")).strip())
                _skk = str(kr.get("商品コード", "")).strip()
                _qk = int(clean_num(kr.get("確保残数", 0)))
                _up = int(_sku_avg_p.get(_skk, member_default_min_map.get(_skk, 0)))
                if _stk and _qk > 0 and _up > 0:
                    _eamt = _qk * _up
                    m_yayoi_kk_by_staff[_stk] = m_yayoi_kk_by_staff.get(_stk, 0) + _eamt
                    m_yayoi_kk_rows.append({
                        "担当者": _stk,
                        "受注日": str(kr.get("受注日", "") or ""),
                        "受注番号": str(kr.get("受注番号", "") or ""),
                        "得意先名": str(kr.get("得意先名", "") or ""),
                        "倉庫": str(kr.get("倉庫", "") or ""),
                        "商品コード": _skk,
                        "商品名": str(kr.get("商品名", "") or ""),
                        "確保残数": _qk,
                        "単価": _up,
                        "見込金額": _eamt,
                        "納入期日": str(kr.get("納入期日", "") or ""),
                        "備考": str(kr.get("備考", "") or ""),
                    })
    m_yayoi_kk_df = pd.DataFrame(m_yayoi_kk_rows)

    def _m_calc_period_tgt(st_nm):
        t_i = staff_target_master.get(normalize_target_staff_name(st_nm), {})
        if not t_i:
            return 0
        m_map = t_i.get("monthly", {})
        return int(sum(m_map.get(mm, 0) for mm in m_active_months))

    def _m_calc_ann_tgt(st_nm):
        return int(staff_target_master.get(normalize_target_staff_name(st_nm), {}).get("annual", 0))

    def _m_staff_bl(st_nm):
        ns = normalize_target_staff_name(st_nm)
        v = int(m_b2b_by_staff.get(ns, 0))
        if mtg_inc_kakuho:
            v += int(m_yayoi_kk_by_staff.get(ns, 0))
        return v

    # --- ① 担当者別 集計表（軽量10行のみの演算） ---
    if not m_st_base.empty:
        m_st_agg = _filter_df_by_mtg_staff(m_st_base, cur_m_staff).copy() if cur_m_staff in _MTG_DEPT_MAP else m_st_base.copy()
        m_st_agg["未出荷注文残"] = m_st_agg["担当者"].map(_m_staff_bl)
        m_st_agg["着地見込額(残含)"] = m_st_agg["販売金額"] + m_st_agg["未出荷注文残"]
        m_st_agg["期間目標額"] = m_st_agg["担当者"].map(_m_calc_period_tgt)
        m_st_agg["目標差額"] = m_st_agg["販売金額"] - m_st_agg["期間目標額"]
        m_st_agg["目標達成率"] = m_st_agg.apply(lambda r: f"{(r['販売金額']/r['期間目標額']*100):.1f}%" if r["期間目標額"] > 0 else "-", axis=1)
        m_st_agg["見込達成率(残含)"] = m_st_agg.apply(lambda r: f"✅ {(r['着地見込額(残含)']/r['期間目標額']*100):.1f}%" if r["期間目標額"] > 0 and r["着地見込額(残含)"] >= r["期間目標額"] else (f"{(r['着地見込額(残含)']/r['期間目標額']*100):.1f}%" if r["期間目標額"] > 0 else "-"), axis=1)
        m_st_agg["見込目標差額"] = m_st_agg["着地見込額(残含)"] - m_st_agg["期間目標額"]
        m_st_agg["通期目標額"] = m_st_agg["担当者"].map(_m_calc_ann_tgt)
        m_st_agg["通期進捗率"] = m_st_agg.apply(lambda r: f"{(r['販売金額']/r['通期目標額']*100):.1f}%" if r["通期目標額"] > 0 else "-", axis=1)
        m_st_agg["増減額"] = m_st_agg["販売金額"] - m_st_agg["前年売上額"]
        m_st_agg["前年比"] = m_st_agg.apply(lambda r: f"{(r['販売金額']/r['前年売上額']*100):.1f}%" if r["前年売上額"] > 0 else "-", axis=1)
        m_st_agg["粗利率"] = m_st_agg.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
        _m_tot_s_ref = int(m_st_agg["販売金額"].sum())
        m_st_agg["構成比"] = (m_st_agg["販売金額"] / _m_tot_s_ref * 100).round(1).map(lambda x: f"{x:.1f}%") if _m_tot_s_ref > 0 else "0.0%"
        m_st_agg = m_st_agg.sort_values("販売金額", ascending=False).reset_index(drop=True)
        m_st_agg.insert(0, "順位", range(1, len(m_st_agg) + 1))
    else:
        m_st_agg = pd.DataFrame()

    # --- B. 上部サマリーKPI帯（常時固定表示） ---
    if cur_m_staff == "（すべて）":
        kpi_tgt = int(sum(_m_calc_period_tgt(s) for s in staff_target_master.keys()))
        kpi_ann_tgt = int(sum(_m_calc_ann_tgt(s) for s in staff_target_master.keys()))
        kpi_bl = int(m_st_agg["未出荷注文残"].sum()) if not m_st_agg.empty else int(sum(m_b2b_by_staff.values()))
    elif cur_m_staff in _MTG_DEPT_MAP:
        _dept_tgt_keys = [s for s in staff_target_master.keys() if _is_in_mtg_dept(s, cur_m_staff)]
        kpi_tgt = int(sum(_m_calc_period_tgt(s) for s in _dept_tgt_keys))
        kpi_ann_tgt = int(sum(_m_calc_ann_tgt(s) for s in _dept_tgt_keys))
        _dept_bl_keys = set(m_b2b_by_staff.keys()) | (set(m_yayoi_kk_by_staff.keys()) if mtg_inc_kakuho else set())
        kpi_bl = int(sum(_m_staff_bl(s) for s in _dept_bl_keys if _is_in_mtg_dept(s, cur_m_staff)))
    else:
        kpi_tgt = _m_calc_period_tgt(cur_m_staff)
        kpi_ann_tgt = _m_calc_ann_tgt(cur_m_staff)
        kpi_bl = _m_staff_bl(cur_m_staff)

    kpi_fc = kpi_sales + kpi_bl
    kpi_ach_s = f"{(kpi_sales / kpi_tgt * 100):.1f}%" if kpi_tgt > 0 else "-"
    kpi_fc_ach_s = f"{(kpi_fc / kpi_tgt * 100):.1f}%" if kpi_tgt > 0 else "-"
    kpi_ytd_ach_s = f"{(_ytd_sales / kpi_ann_tgt * 100):.1f}%" if kpi_ann_tgt > 0 else "-"
    kpi_yoy_s = f"{(kpi_sales / kpi_ly * 100):.1f}%" if kpi_ly > 0 else "-"
    kpi_yoy_diff = kpi_sales - kpi_ly
    kpi_margin_s = f"{(kpi_prof / kpi_sales * 100):.1f}%" if kpi_sales > 0 else "-"

    _c_ach = "#15803d" if (kpi_tgt > 0 and kpi_sales >= kpi_tgt) else "#2563eb"
    _c_yoy = "#15803d" if kpi_yoy_diff >= 0 else "#dc2626"
    st.markdown(f"""
    <div class="mtg-kpi-grid">
        <div class="mtg-kpi-card" style="border-top-color:#1e3a8a;">
            <div class="mtg-kpi-lbl">💰 確定売上（{cur_staff_disp}）</div>
            <div class="mtg-kpi-val" style="color:#1e3a8a;">¥{kpi_sales:,}</div>
            <div class="mtg-kpi-sub">目標 ¥{kpi_tgt:,}（差 {kpi_sales - kpi_tgt:+,}）</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:{_c_ach};">
            <div class="mtg-kpi-lbl">🎯 期間目標達成率</div>
            <div class="mtg-kpi-val" style="color:{_c_ach};">{kpi_ach_s}</div>
            <div class="mtg-kpi-sub">今期通期進捗：{kpi_ytd_ach_s}（¥{_ytd_sales:,}）</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#ea580c;">
            <div class="mtg-kpi-lbl">🚀 着地見込（未出荷残含）</div>
            <div class="mtg-kpi-val" style="color:#c2410c;">¥{kpi_fc:,}</div>
            <div class="mtg-kpi-sub">未出荷残 +¥{kpi_bl:,} ／ 見込達成率 <b>{kpi_fc_ach_s}</b></div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:{_c_yoy};">
            <div class="mtg-kpi-lbl">📈 前年同期比</div>
            <div class="mtg-kpi-val" style="color:{_c_yoy};">{kpi_yoy_s}</div>
            <div class="mtg-kpi-sub">前年差 <b>{kpi_yoy_diff:+,}円</b>（前年 ¥{kpi_ly:,}）</div>
        </div>
        <div class="mtg-kpi-card" style="border-top-color:#16a34a;">
            <div class="mtg-kpi-lbl">📊 粗利額 ＆ 粗利率</div>
            <div class="mtg-kpi-val" style="color:#15803d;">¥{kpi_prof:,}</div>
            <div class="mtg-kpi-sub">粗利率 <b>{kpi_margin_s}</b> ｜ 取引社数 <b>{kpi_cust_cnt:,}社</b></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    # --- 5つのデータ切替ボタン（会議進行順） ---
    _mtg_tabs_def = [
        ("staff", "👤 ① 担当者別 売上＆目標"),
        ("topcust", "📑 ② 上位客先別 売上実績"),
        ("compare", "📊 ③ 上位社 売上比較シート"),
        ("custrank", "🏢 ④ 得意先別ランキング"),
        ("topics", "🚨 ⑤ 変動・注目トピック"),
    ]
    nav_cols = st.columns(5)
    active_mtg_tab = st.session_state.get("mtg_sub_tab", "staff")
    for ti, (t_id, t_lbl) in enumerate(_mtg_tabs_def):
        with nav_cols[ti]:
            if st.button(
                t_lbl,
                key=f"mtg_sub_tab_btn_{t_id}",
                type="primary" if active_mtg_tab == t_id else "secondary",
                use_container_width=True,
            ):
                if active_mtg_tab != t_id:
                    st.session_state["mtg_sub_tab"] = t_id
                    st.rerun()
    active_mtg_tab = st.session_state.get("mtg_sub_tab", "staff")

    # 基準月パラメータ（軽量文字列計算のみ）
    m_tgt_ym = sel_manual_ym
    mt_y, mt_m = int(m_tgt_ym[:4]), int(m_tgt_ym[5:7])
    mt_ly_ym = f"{mt_y - 1}年{mt_m:02d}月"
    mt_next_y = mt_y + 1 if mt_m == 12 else mt_y
    mt_next_m = 1 if mt_m == 12 else mt_m + 1
    mt_next_ym = f"{mt_next_y}年{mt_next_m:02d}月"
    mt_fy = mt_y if mt_m >= 7 else mt_y - 1
    mt_term_s = f"{mt_fy}年07月"
    mt_ly_term_s = f"{mt_fy - 1}年07月"
    mt_ly_term_e = f"{mt_y - 1}年{mt_m:02d}月"
    mt_prev_fy_next_ym = f"{mt_next_y - 1}年{mt_next_m:02d}月"

    def _build_mtg_cards(n_cards=4):
        nonlocal customer_master_df
        customer_master_df = ensure_customer_master()
        m_df_clean_l = _get_meeting_clean_df_cached(len(df), _data_sig, _df=df)
        m_s_cur = m_df_clean_l[m_df_clean_l["年月"] == m_tgt_ym]
        if cur_m_staff != "（すべて）":
            m_s_cur = _filter_df_by_mtg_staff(m_s_cur, cur_m_staff)
        m_s_ly = m_df_clean_l[m_df_clean_l["年月"] == mt_ly_ym]
        m_s_nx = m_df_clean_l[m_df_clean_l["年月"] == mt_next_ym]
        m_s_pfx = m_df_clean_l[m_df_clean_l["年月"] == mt_prev_fy_next_ym]

        cid_map = {}
        if not customer_master_df.empty:
            cn_c = "加盟店名" if "加盟店名" in customer_master_df.columns else customer_master_df.columns[0]
            ci_c = "加盟店ID" if "加盟店ID" in customer_master_df.columns else ("顧客ID" if "顧客ID" in customer_master_df.columns else None)
            if ci_c:
                for _, r_c in customer_master_df.iterrows():
                    cn_v = clean_cust_name(str(r_c[cn_c]))
                    ci_v = str(r_c[ci_c]).replace(".0", "").strip()
                    if cn_v and ci_v != "nan":
                        cid_map[cn_v] = ci_v
        c_s_cur = m_s_cur.groupby("得意先名")["金額"].sum() if not m_s_cur.empty else pd.Series()
        top_c_l = c_s_cur.nlargest(n_cards).index.tolist() if not c_s_cur.empty else []
        saved_all_m = load_saved_meeting_sheet_data()
        saved_m_d = saved_all_m.get(m_tgt_ym, {})
        return [
            build_meeting_comparison_card_data(
                cust, cid_map.get(cust, ""), m_s_cur, m_s_ly, m_s_nx, m_s_pfx,
                mt_y, mt_m, mt_next_y, mt_next_m, mt_fy, saved_m_d
            )
            for cust in top_c_l
        ]

    _cur_pptx_sig = f"{m_period_text}|{m_tgt_ym}|{cur_m_staff}|{mtg_inc_kakuho}"
    if st.session_state.get("_mtg_pptx_sig") != _cur_pptx_sig:
        st.session_state.pop("_mtg_pptx_bytes", None)
        st.session_state.pop("_mtg_nb_md_text", None)
        st.session_state["_mtg_pptx_sig"] = _cur_pptx_sig

    def _collect_mtg_export_bundle(n_cards_exp=4, top_n_cust=15):
        nonlocal jan_title_dict, logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map
        _, jan_title_dict, _ = ensure_jan_master()
        logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map = ensure_inventory_masters()
        _p_up, _p_dn, _p_np = _compute_meeting_topics_cached(
            len(df), _data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym,
            cur_m_staff, one_year_ago_date.strftime("%Y-%m-%d"), str(max_date), len(jan_title_dict or {}),
            _df=df, _cust_to_staff_map=cached_cust_to_staff_map, _build_sales_lookup_cache=_build_sales_lookup_cache,
        )
        _b2b_upd_p = str((ctx.get("b2b_cache_dict") or {}).get("updated_at", "") or "")
        _inv_sig_p = f"{ao_info[1]}|{ng_info[1]}|{kk_info[1]}|{hc_info[1]}|{_b2b_upd_p}"
        _p_inv_df, _p_sh_cnt, _p_re_cnt = _build_meeting_inventory_alert_cached(
            _inv_sig_p, len(jan_title_dict or {}), len(df), str(max_date), len(jan_title_dict or {}),
            _logi_inv_map=logi_inv_map, _yayoi_kakuho_map=yayoi_kakuho_map,
            _hacchu_master_map=hacchu_master_map, _build_sales_lookup_cache=_build_sales_lookup_cache,
        )
        _p_tc_df = _build_mtg_top_cust_cached(
            len(df), _data_sig, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=top_n_cust, _df=df
        )
        _ppt_kpi = {
            "sales": kpi_sales, "target": kpi_tgt, "ach_str": kpi_ach_s,
            "backlog": kpi_bl, "forecast": kpi_fc, "fc_ach_str": kpi_fc_ach_s,
            "ytd_ach_str": kpi_ytd_ach_s, "yoy_str": kpi_yoy_s, "yoy_diff": kpi_yoy_diff,
            "profit": kpi_prof, "margin_str": kpi_margin_s, "cust_cnt": kpi_cust_cnt,
            "backlog_note": m_bl_note,
        }
        return _ppt_kpi, _p_tc_df, _p_up, _p_dn, _p_np, _p_inv_df, _p_sh_cnt, _p_re_cnt, _build_mtg_cards(n_cards=n_cards_exp)

    # --- D. 右上の PowerPoint (.pptx) ＆ Gemini Notebook用 (.md) 出力ボタン ---
    with pptx_btn_slot:
        _pptx_ready = False
        try:
            import pptx as _pptx_chk  # noqa: F401
            _pptx_ready = True
        except ImportError:
            _pptx_ready = False

        _exp_b1, _exp_b2 = st.columns(2)
        with _exp_b1:
            if _pptx_ready:
                if st.button("📊 PPTX", type="primary", use_container_width=True, key="mtg_build_pptx_btn", help="営業会議用PowerPoint資料 (.pptx) を生成"):
                    with st.spinner("営業会議PowerPoint資料を作成しています..."):
                        _ppt_kpi, _p_tc_df, _p_up, _p_dn, _p_np, _p_inv_df, _p_sh_cnt, _p_re_cnt, _p_cards = _collect_mtg_export_bundle(n_cards_exp=4, top_n_cust=15)
                        _ppt_bytes = generate_sales_meeting_pptx(
                            period_label=m_period_text,
                            tgt_ym_label=m_tgt_ym,
                            staff_label=cur_staff_disp,
                            kpi_dict=_ppt_kpi,
                            staff_df=m_st_agg,
                            top_cust_df=_p_tc_df,
                            up_cust_df=_p_up,
                            down_cust_df=_p_dn,
                            new_prod_df=_p_np,
                            inv_alert_df=_p_inv_df,
                            shortage_cnt=_p_sh_cnt,
                            reorder_cnt=_p_re_cnt,
                            cards_data=_p_cards,
                        )
                        st.session_state["_mtg_pptx_bytes"] = _ppt_bytes
                        st.session_state["_mtg_pptx_fname"] = f"営業会議資料_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}_{_now_jst_safe().strftime('%Y%m%d')}.pptx"
            else:
                st.warning("⚠️ `python-pptx` 未導入")
        with _exp_b2:
            if st.button("📘 AI用.md", use_container_width=True, key="mtg_build_nb_md_btn", help="Gemini Notebookアーカイブ用の確定数値＋営業活動・予定メモ(.md)を生成"):
                with st.spinner("Gemini Notebook用アーカイブ(.md)を作成しています..."):
                    _ppt_kpi, _p_tc_df, _p_up, _p_dn, _p_np, _p_inv_df, _p_sh_cnt, _p_re_cnt, _p_cards = _collect_mtg_export_bundle(n_cards_exp=12, top_n_cust=30)
                    _md_txt = build_meeting_notebook_markdown(
                        period_label=m_period_text,
                        tgt_ym_label=m_tgt_ym,
                        staff_label=cur_staff_disp,
                        kpi_dict=_ppt_kpi,
                        staff_df=m_st_agg,
                        top_cust_df=_p_tc_df,
                        up_cust_df=_p_up,
                        down_cust_df=_p_dn,
                        new_prod_df=_p_np,
                        inv_alert_df=_p_inv_df,
                        shortage_cnt=_p_sh_cnt,
                        reorder_cnt=_p_re_cnt,
                        cards_data=_p_cards,
                        max_yayoi_str=_max_dt_str,
                        df_to_md_table_fn=_df_to_md_table,
                    )
                    st.session_state["_mtg_nb_md_text"] = _md_txt
                    st.session_state["_mtg_nb_md_fname"] = f"{m_tgt_ym}_営業会議アーカイブ_{cur_staff_disp.replace(' ', '')}_{_now_jst_safe().strftime('%Y%m%d')}.md"

    if st.session_state.get("_mtg_pptx_bytes"):
        dl_p1, dl_p2 = st.columns([3.5, 1.5])
        with dl_p1:
            st.success(f"✅ PowerPoint資料の準備ができました（`{st.session_state.get('_mtg_pptx_fname', '')}`）")
        with dl_p2:
            st.download_button(
                "📥 PowerPointをダウンロード (.pptx)",
                data=st.session_state["_mtg_pptx_bytes"],
                file_name=st.session_state.get("_mtg_pptx_fname", "営業会議資料.pptx"),
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                use_container_width=True,
                key="mtg_dl_pptx_ready_btn",
            )

    if st.session_state.get("_mtg_nb_md_text"):
        dl_m1, dl_m2 = st.columns([3.5, 1.5])
        with dl_m1:
            st.success(f"📘 Gemini Notebook用アーカイブの準備ができました（`{st.session_state.get('_mtg_nb_md_fname', '')}`）")
        with dl_m2:
            st.download_button(
                "💾 Notebook用(.md)をダウンロード",
                data=st.session_state["_mtg_nb_md_text"].encode("utf-8"),
                file_name=st.session_state.get("_mtg_nb_md_fname", "営業会議アーカイブ.md"),
                mime="text/markdown",
                type="primary",
                use_container_width=True,
                key="mtg_dl_nb_md_ready_btn",
            )
        with st.expander("📋 営業会議アーカイブ(.md) プレビュー（コピー可）", expanded=False):
            st.code(st.session_state["_mtg_nb_md_text"][:18000], language="markdown")

    st.markdown("<hr style='margin:6px 0 10px 0; border:0; border-top:1px solid #cbd5e1;'>", unsafe_allow_html=True)

    # ==================== TAB ①: 担当者別 売上＆目標 ====================
    if active_mtg_tab == "staff":
        st.caption(f"🗓️ {m_bl_note}")
        if not m_st_agg.empty:
            if cur_m_staff == "（すべて）":
                _d_defs = [
                    ("1課", "__DEPT_1__"),
                    ("2課", "__DEPT_2__"),
                    ("その他", "__OTHER__"),
                ]
                _all_s_tot = int(m_st_agg["販売金額"].sum())
                _d_rows_html = []
                _gt = {"s": 0, "bl": 0, "tgt": 0, "ann": 0, "ly": 0, "pf": 0}
                for _dlbl, _dkey in _d_defs:
                    if _dkey == "__OTHER__":
                        _dsub = m_st_agg[m_st_agg["担当者"].map(lambda x: (not _is_in_mtg_dept(x, "__DEPT_1__")) and (not _is_in_mtg_dept(x, "__DEPT_2__")))]
                        _dt_keys = [k for k in staff_target_master.keys() if (not _is_in_mtg_dept(k, "__DEPT_1__")) and (not _is_in_mtg_dept(k, "__DEPT_2__"))]
                    else:
                        _dsub = m_st_agg[m_st_agg["担当者"].map(lambda x: _is_in_mtg_dept(x, _dkey))]
                        _dt_keys = [k for k in staff_target_master.keys() if _is_in_mtg_dept(k, _dkey)]
                    _ds = int(_dsub["販売金額"].sum()) if not _dsub.empty else 0
                    _dbl = int(_dsub["未出荷注文残"].sum()) if not _dsub.empty else 0
                    _dfc = _ds + _dbl
                    _dtgt = int(sum(_m_calc_period_tgt(k) for k in _dt_keys))
                    _dann = int(sum(_m_calc_ann_tgt(k) for k in _dt_keys))
                    _dly = int(_dsub["前年売上額"].sum()) if (not _dsub.empty and "前年売上額" in _dsub.columns) else 0
                    _dpf = int(_dsub["粗利額"].sum()) if (not _dsub.empty and "粗利額" in _dsub.columns) else 0
                    if _dkey == "__OTHER__" and _ds == 0 and _dbl == 0 and _dtgt == 0 and _dly == 0:
                        continue
                    _gt["s"] += _ds; _gt["bl"] += _dbl; _gt["tgt"] += _dtgt; _gt["ann"] += _dann; _gt["ly"] += _dly; _gt["pf"] += _dpf
                    _ach = f"{(_ds / _dtgt * 100):.1f}%" if _dtgt > 0 else "-"
                    _fach = (f"✅ {(_dfc / _dtgt * 100):.1f}%" if _dfc >= _dtgt else f"{(_dfc / _dtgt * 100):.1f}%") if _dtgt > 0 else "-"
                    _diff = _ds - _dtgt
                    _yoy = f"{(_ds / _dly * 100):.1f}%" if _dly > 0 else "-"
                    _mgn = f"{(_dpf / _ds * 100):.1f}%" if _ds > 0 else "-"
                    _shr = f"{(_ds / _all_s_tot * 100):.1f}%" if _all_s_tot > 0 else "0.0%"
                    _dc = "#15803d" if _diff >= 0 else "#dc2626"
                    _d_rows_html.append(
                        f"<tr><td style='font-weight:800; color:#1e3a8a; text-align:left;'>{_dlbl}</td>"
                        f"<td>¥{_ds:,}</td><td>¥{_dbl:,}</td><td style='font-weight:700;'>¥{_dfc:,}</td>"
                        f"<td>¥{_dtgt:,}</td><td style='font-weight:700;'>{_ach}</td><td style='font-weight:700;'>{_fach}</td>"
                        f"<td style='color:{_dc}; font-weight:700;'>{_diff:+,}</td>"
                        f"<td>¥{_dly:,}</td><td>{_yoy}</td><td>¥{_dpf:,}</td><td>{_mgn}</td><td>{_shr}</td></tr>"
                    )
                if _d_rows_html:
                    _gfc = _gt["s"] + _gt["bl"]
                    _gach = f"{(_gt['s'] / _gt['tgt'] * 100):.1f}%" if _gt["tgt"] > 0 else "-"
                    _gfach = (f"✅ {(_gfc / _gt['tgt'] * 100):.1f}%" if _gfc >= _gt["tgt"] else f"{(_gfc / _gt['tgt'] * 100):.1f}%") if _gt["tgt"] > 0 else "-"
                    _gdiff = _gt["s"] - _gt["tgt"]
                    _gyoy = f"{(_gt['s'] / _gt['ly'] * 100):.1f}%" if _gt["ly"] > 0 else "-"
                    _gmgn = f"{(_gt['pf'] / _gt['s'] * 100):.1f}%" if _gt["s"] > 0 else "-"
                    _gdc = "#15803d" if _gdiff >= 0 else "#dc2626"
                    _d_rows_html.append(
                        f"<tr style='background:#eff6ff; font-weight:800; border-top:2px solid #93c5fd;'>"
                        f"<td style='text-align:left; color:#0f172a;'>全社計</td>"
                        f"<td>¥{_gt['s']:,}</td><td>¥{_gt['bl']:,}</td><td>¥{_gfc:,}</td>"
                        f"<td>¥{_gt['tgt']:,}</td><td>{_gach}</td><td>{_gfach}</td>"
                        f"<td style='color:{_gdc};'>{_gdiff:+,}</td>"
                        f"<td>¥{_gt['ly']:,}</td><td>{_gyoy}</td><td>¥{_gt['pf']:,}</td><td>{_gmgn}</td><td>100.0%</td></tr>"
                    )
                    st.markdown(
                        "<div style='margin:4px 0 10px 0; overflow-x:auto;'>"
                        "<div style='font-size:12.5px; font-weight:800; color:#1e3a8a; margin-bottom:4px;'>🏢 課別サマリー（1課 ／ 2課 ／ その他 ／ 全社計）</div>"
                        "<table style='width:100%; border-collapse:collapse; font-size:12.5px; background:#ffffff; border:1px solid #cbd5e1; font-variant-numeric:tabular-nums;'>"
                        "<thead><tr style='background:#f1f5f9; color:#334155;'>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:left;'>部署</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>販売金額</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>未出荷注文残</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>着地見込(残含)</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>期間目標額</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>目標達成率</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>見込達成率</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>目標差額</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>前年売上額</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>前年比</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>粗利額</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>粗利率</th>"
                        "<th style='padding:6px 8px; border:1px solid #cbd5e1; text-align:right;'>構成比</th>"
                        "</tr></thead><tbody>"
                        + "".join(r.replace("<td>", "<td style='padding:5px 8px; border:1px solid #e2e8f0; text-align:right;'>").replace("<td style='", "<td style='padding:5px 8px; border:1px solid #e2e8f0; text-align:right; ") for r in _d_rows_html)
                        + "</tbody></table></div>",
                        unsafe_allow_html=True,
                    )
            cols_st_m = [
                "順位", "担当者", "販売金額", "未出荷注文残", "着地見込額(残含)",
                "期間目標額", "目標達成率", "見込達成率(残含)", "目標差額", "見込目標差額",
                "通期目標額", "通期進捗率", "前年売上額", "前年比", "増減額",
                "粗利額", "粗利率", "数量", "担当得意先数", "取扱品目数", "構成比",
            ]
            show_st_m = m_st_agg[[c for c in cols_st_m if c in m_st_agg.columns]].copy()
            st.caption("💡 表内の **「🔍 未出荷注文残」** をクリックすると、その担当者の対象期間内・未出荷注文一覧POPが開きます。")
            clk_st = render_clickable_staff_backlog_table(show_st_m, comp_key="mtg_hub_staff_bl_tbl", max_h=450)
            if clk_st and isinstance(clk_st, dict) and clk_st.get("staff"):
                if clk_st.get("ts", 0) != st.session_state.get("_mtg_last_st_bl_ts", 0):
                    st.session_state["_mtg_last_st_bl_ts"] = clk_st.get("ts", 0)
                    show_staff_backlog_dialog(
                        clk_st["staff"], m_b2b_ord_df, m_b2b_det_df,
                        kakuho_items_df=m_yayoi_kk_df, inc_kakuho=mtg_inc_kakuho, period_note=m_bl_note,
                    )

            _sub_bl_o = m_b2b_ord_df if cur_m_staff == "（すべて）" else (_filter_df_by_mtg_staff(m_b2b_ord_df, cur_m_staff) if cur_m_staff in _MTG_DEPT_MAP else (m_b2b_ord_df[m_b2b_ord_df["担当者"] == normalize_target_staff_name(cur_m_staff)] if not m_b2b_ord_df.empty else pd.DataFrame()))
            if not _sub_bl_o.empty:
                with st.expander(f"⏳ 対象期間の未出荷注文内訳（{cur_staff_disp}：{len(_sub_bl_o)}件 / ¥{int(_sub_bl_o['未出荷金額'].sum()):,}）", expanded=(cur_m_staff != "（すべて）")):
                    _o_s = _sub_bl_o.sort_values(["未出荷金額", "受注日時"], ascending=[False, False]).reset_index(drop=True)
                    _o_s.insert(0, "番号", range(1, len(_o_s) + 1))
                    render_universal_table(_o_s[[c for c in ["番号", "担当者", "受注ID", "EC注文番号", "受注日時", "出荷予定日", "ステータス", "得意先名", "数量計", "未出荷金額", "商品概要"] if c in _o_s.columns]], max_h=340)
        else:
            st.info(f"{m_period_text}（{cur_staff_disp}）の売上データはありません。")

    # ==================== TAB ②: 上位客先別 売上実績 ====================
    elif active_mtg_tab == "topcust":
        tc_c1, tc_c2, tc_c3 = st.columns([2.5, 1.0, 1.3])
        with tc_c1:
            st.markdown(f"#### 📑 {mt_m}月度 上位客先別売上実績（{m_tgt_ym} ／ {cur_staff_disp}）")
        with tc_c2:
            mtg_tc_n = st.selectbox("表示上位数", [10, 20, 30, 50, 100], index=1, key="mtg_hub_tc_n", label_visibility="collapsed")
        m_tc_df = _build_mtg_top_cust_cached(
            len(df), _data_sig, m_tgt_ym, mt_ly_ym, mt_term_s, mt_ly_term_s, mt_ly_term_e, cur_m_staff, top_n=mtg_tc_n, _df=df
        )
        with tc_c3:
            if not m_tc_df.empty:
                st.download_button(
                    "📥 Excel保存",
                    data=generate_meeting_top_cust_excel(m_tc_df, f"{mt_m}月度上位{mtg_tc_n}社"),
                    file_name=f"営業会議_上位客先別売上実績_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="mtg_hub_tc_dl",
                )
        render_universal_table(m_tc_df, max_h=560)

    # ==================== TAB ③: 上位社 売上比較シート ====================
    elif active_mtg_tab == "compare":
        cp_c1, cp_c2, cp_c3 = st.columns([2.5, 1.0, 1.3])
        with cp_c1:
            st.markdown(f"#### 📊 {mt_y}年{mt_m}月度 上位社 売上比較シート（{cur_staff_disp}）")
        with cp_c2:
            mtg_cmp_n = st.selectbox("比較社数", [4, 6, 8, 10, 20], index=0, key="mtg_hub_cmp_n", label_visibility="collapsed")
        m_cards = _build_mtg_cards(n_cards=mtg_cmp_n)
        with cp_c3:
            if m_cards:
                st.download_button(
                    "📥 比較シートExcel",
                    data=generate_meeting_comparison_excel(m_cards, m_tgt_ym),
                    file_name=f"営業会議_上位社比較シート_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="mtg_hub_cmp_dl",
                )

        if m_cards:
            mh_ver = st.session_state["m_hub_ed_ver"]
            with st.expander("📝 各社の「主な営業活動」「今後の予定」をここで編集・保存（PowerPoint＆Excelに即反映）", expanded=False):
                for c_item in m_cards:
                    cn = c_item["cust_name"]
                    st.markdown(f"**🏢 {cn}**")
                    ea1, ea2 = st.columns(2)
                    with ea1:
                        st.text_area("この1ヶ月の主な営業活動", value=c_item.get("activity_text", ""), key=f"mhub_act_{m_tgt_ym}_{cn}_{mh_ver}", height=68)
                    with ea2:
                        st.text_area("【今後の予定】", value=c_item.get("plan_text", ""), key=f"mhub_pln_{m_tgt_ym}_{cn}_{mh_ver}", height=68)
                if st.button("💾 営業活動・予定を保存する", type="primary", use_container_width=True, key="mhub_save_notes_btn"):
                    saved_all_now = load_saved_meeting_sheet_data(prefer_drive=True)
                    cur_month_saved = dict(saved_all_now.get(m_tgt_ym, {}) or {})
                    updates_d = {}
                    for c_item in m_cards:
                        cn = c_item["cust_name"]
                        prev_c = dict(cur_month_saved.get(cn, {}) or {})
                        prev_c["activity"] = st.session_state.get(f"mhub_act_{m_tgt_ym}_{cn}_{mh_ver}", "")
                        prev_c["plan"] = st.session_state.get(f"mhub_pln_{m_tgt_ym}_{cn}_{mh_ver}", "")
                        updates_d[cn] = prev_c
                    merge_and_save_meeting_sheet(m_tgt_ym, cust_updates=updates_d)
                    st.session_state["m_hub_ed_ver"] += 1
                    st.success("✅ 保存しました！カード表示・Excel・PowerPointに反映されます。")
                    time.sleep(0.3)
                    st.rerun()

            for idx_c in range(0, len(m_cards), 2):
                cols_card = st.columns(2)
                for sub_i in range(2):
                    if idx_c + sub_i < len(m_cards):
                        with cols_card[sub_i]:
                            st.markdown(render_meeting_card_html(m_cards[idx_c + sub_i]), unsafe_allow_html=True)
        else:
            st.info(f"{m_tgt_ym}（{cur_staff_disp}）の売上データがありません。")

    # ==================== TAB ④: 得意先別ランキング（右パネル商品内訳付） ====================
    elif active_mtg_tab == "custrank":
        m_df_clean_cr = _get_meeting_clean_df_cached(len(df), _data_sig, _df=df)
        m_cur_df_cr = m_df_clean_cr[(m_df_clean_cr["年月"] >= m_s_ym) & (m_df_clean_cr["年月"] <= m_e_ym)]
        if cur_m_staff != "（すべて）":
            m_cur_df_cr = _filter_df_by_mtg_staff(m_cur_df_cr, cur_m_staff)
        if not m_cur_df_cr.empty:
            cr_f1, cr_f2, cr_f3 = st.columns([2.2, 1.0, 1.2])
            with cr_f1:
                cr_kw = st.text_input("🔍 得意先名で絞り込み", placeholder="会社名の一部を入力...", key="mtg_cr_kw", label_visibility="collapsed")
            with cr_f2:
                cr_lim = st.selectbox("表示件数", [50, 100, 200, "全件"], index=0, key="mtg_cr_lim", label_visibility="collapsed")

            m_cr_scope = m_cur_df_cr
            if cr_kw.strip():
                _kwc = re.sub(r'[\s\u3000\xa0]+', '', cr_kw.strip())
                m_cr_scope = m_cr_scope[m_cr_scope["得意先名"].map(lambda x: _kwc in re.sub(r'[\s\u3000\xa0]+', '', str(x)))]

            m_cr_tot = int(m_cr_scope["金額"].sum()) if not m_cr_scope.empty else 0
            cr_agg = m_cr_scope.groupby(["得意先名", "担当者"]).agg(
                販売金額=("金額", "sum"), 数量=("数量", "sum"), 原価合計=("原価合計", "sum"),
                粗利額=("粗利額", "sum"), 取扱品目数=("商品コード", "nunique"),
            ).reset_index() if not m_cr_scope.empty else pd.DataFrame()

            if not cr_agg.empty:
                cr_agg["粗利率"] = cr_agg.apply(lambda r: f"{(r['粗利額']/r['販売金額']*100):.1f}%" if r["販売金額"] > 0 else "-", axis=1)
                cr_agg["構成比"] = (cr_agg["販売金額"] / m_cr_tot * 100).round(2).map(lambda x: f"{x:.2f}%") if m_cr_tot > 0 else "0.00%"
                cr_agg = cr_agg.sort_values("販売金額", ascending=False).reset_index(drop=True)
                cr_agg.insert(0, "順位", range(1, len(cr_agg) + 1))
                if cr_lim != "全件":
                    cr_agg = cr_agg.head(int(cr_lim))
                cr_show = cr_agg[["順位", "得意先名", "担当者", "販売金額", "粗利額", "粗利率", "原価合計", "数量", "取扱品目数", "構成比"]].copy()

                with cr_f3:
                    st.download_button(
                        "📥 ランキングExcel",
                        data=generate_excel_bytes(cr_show, "得意先別ランキング"),
                        file_name=f"営業会議_得意先別ランキング_{m_tgt_ym}_{cur_staff_disp.replace(' ', '')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="mtg_cr_dl",
                    )

                def_c_m = cr_show.iloc[0]["得意先名"]
                if "mtg_selected_side_cust" not in st.session_state or st.session_state["mtg_selected_side_cust"] not in cr_show["得意先名"].values:
                    st.session_state["mtg_selected_side_cust"] = def_c_m

                col_ml, col_mr = st.columns([1.15, 1.0], gap="medium")
                with col_ml:
                    st.caption("💡 **「🔍 得意先名」** をクリックすると右側に購入商品内訳を表示します。")
                    clk_c = render_clickable_customer_table(cr_show, selected_cust=st.session_state["mtg_selected_side_cust"], comp_key="mtg_hub_cust_rank_tbl")
                    if clk_c and isinstance(clk_c, dict) and clk_c.get("cust"):
                        if clk_c.get("ts", 0) != st.session_state.get("_mtg_last_cust_clk_ts", 0):
                            st.session_state["_mtg_last_cust_clk_ts"] = clk_c.get("ts", 0)
                            st.session_state["mtg_selected_side_cust"] = clk_c["cust"]
                            st.rerun()
                with col_mr:
                    t_cust_m = st.session_state["mtg_selected_side_cust"]
                    sp_df = build_customer_all_products_df(m_cr_scope[m_cr_scope["得意先名"] == t_cust_m])
                    st.markdown(f"<div class='side-panel-header'>🎯 {t_cust_m} の購入商品内訳（全件）</div>", unsafe_allow_html=True)
                    if not sp_df.empty:
                        clk_sp = render_clickable_product_table(sp_df, comp_key=f"mtg_hub_sp_tbl_{t_cust_m}", max_h=520)
                        if clk_sp and isinstance(clk_sp, dict) and clk_sp.get("sku"):
                            if clk_sp.get("ts", 0) != st.session_state.get("_mtg_last_sp_clk_ts", 0):
                                st.session_state["_mtg_last_sp_clk_ts"] = clk_sp.get("ts", 0)
                                _, _c2n_cr, *_ = _build_sales_lookup_cache(len(df), str(max_date), len(jan_title_dict or {}))
                                show_product_inventory_dialog(clk_sp["sku"], _c2n_cr.get(clk_sp["sku"], clk_sp["sku"]))
                    else:
                        st.info("該当データがありません。")
            else:
                st.info("検索条件に一致する得意先はありません。")
        else:
            st.info(f"{m_period_text}（{cur_staff_disp}）の売上データはありません。")

    # ==================== TAB ⑤: 変動・注目トピック（オンデマンドキャッシュ＋クリック内訳POP） ====================
    else:
        _, jan_title_dict, _ = ensure_jan_master()
        logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map = ensure_inventory_masters()
        _, m_code_to_name, *_ = _build_sales_lookup_cache(len(df), str(max_date), len(jan_title_dict or {}))
        m_up_cust_df, m_down_cust_df, m_new_prod_df = _compute_meeting_topics_cached(
            len(df), _data_sig, m_s_ym, m_e_ym, m_ly_s_ym, m_ly_e_ym,
            cur_m_staff, one_year_ago_date.strftime("%Y-%m-%d"), str(max_date), len(jan_title_dict or {}),
            _df=df, _cust_to_staff_map=cached_cust_to_staff_map, _build_sales_lookup_cache=_build_sales_lookup_cache,
        )
        _inv_sig_t = f"{ao_info[1]}|{ng_info[1]}|{kk_info[1]}|{hc_info[1]}"
        m_inv_alert_df, m_shortage_cnt, m_reorder_cnt = _build_meeting_inventory_alert_cached(
            _inv_sig_t, len(jan_title_dict or {}), len(df), str(max_date), len(jan_title_dict or {}),
            _logi_inv_map=logi_inv_map, _yayoi_kakuho_map=yayoi_kakuho_map,
            _hacchu_master_map=hacchu_master_map, _build_sales_lookup_cache=_build_sales_lookup_cache,
        )

        st.caption("💡 **「🔍 得意先名」** をクリックすると、その得意先の **商品別 前年比増減内訳（どの商品が減少／消滅／伸長したか）** がポップアップ表示されます。")
        _open_yoy_cust, _open_yoy_mode = None, "down"

        tp_r1_l, tp_r1_r = st.columns(2, gap="medium")
        with tp_r1_l:
            st.markdown("<div class='mtg-topic-hdr-bad'>📉 前年比 大幅ダウン得意先 TOP10（要注意）</div>", unsafe_allow_html=True)
            if not m_down_cust_df.empty:
                d_cols = ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"]
                d_tbl = m_down_cust_df[[c for c in d_cols if c in m_down_cust_df.columns]].copy()
                d_tbl.insert(0, "順位", range(1, len(d_tbl) + 1))
                clk_dn = render_clickable_customer_table(d_tbl, selected_cust="", comp_key="mtg_hub_topics_down_tbl", max_h=360)
                if clk_dn and isinstance(clk_dn, dict) and clk_dn.get("cust"):
                    if clk_dn.get("ts", 0) != st.session_state.get("_mtg_last_dn_clk_ts", 0):
                        st.session_state["_mtg_last_dn_clk_ts"] = clk_dn.get("ts", 0)
                        _open_yoy_cust, _open_yoy_mode = clk_dn["cust"], "down"
            else:
                st.success("前年より大幅ダウンしている得意先はありません。")

        with tp_r1_r:
            st.markdown("<div class='mtg-topic-hdr-good'>📈 前年比 大幅アップ得意先 TOP10（好調）</div>", unsafe_allow_html=True)
            if not m_up_cust_df.empty:
                u_cols = ["得意先名", "担当者", "当年売上", "前年売上", "増減額", "前年比"]
                u_tbl = m_up_cust_df[[c for c in u_cols if c in m_up_cust_df.columns]].copy()
                u_tbl.insert(0, "順位", range(1, len(u_tbl) + 1))
                clk_up = render_clickable_customer_table(u_tbl, selected_cust="", comp_key="mtg_hub_topics_up_tbl", max_h=360)
                if clk_up and isinstance(clk_up, dict) and clk_up.get("cust"):
                    if clk_up.get("ts", 0) != st.session_state.get("_mtg_last_up_clk_ts", 0):
                        st.session_state["_mtg_last_up_clk_ts"] = clk_up.get("ts", 0)
                        _open_yoy_cust, _open_yoy_mode = clk_up["cust"], "up"
            else:
                st.info("該当データがありません。")

        if _open_yoy_cust:
            m_df_clean_pop = _get_meeting_clean_df_cached(len(df), _data_sig, _df=df)
            _cur_pop_all = m_df_clean_pop[(m_df_clean_pop["年月"] >= m_s_ym) & (m_df_clean_pop["年月"] <= m_e_ym)]
            if cur_m_staff != "（すべて）":
                _cur_pop_all = _filter_df_by_mtg_staff(_cur_pop_all, cur_m_staff)
            _ly_pop_all = m_df_clean_pop[(m_df_clean_pop["年月"] >= m_ly_s_ym) & (m_df_clean_pop["年月"] <= m_ly_e_ym)]
            show_customer_yoy_product_diff_dialog(
                _open_yoy_cust,
                _cur_pop_all[_cur_pop_all["得意先名"] == _open_yoy_cust],
                _ly_pop_all[_ly_pop_all["得意先名"] == _open_yoy_cust],
                m_period_text,
                m_ly_period_text,
                mode=_open_yoy_mode,
            )

        st.write("")
        tp_r2_l, tp_r2_r = st.columns(2, gap="medium")
        with tp_r2_l:
            st.markdown("<div class='mtg-topic-hdr-info'>✨ 新商品（直近1年以内初登場）売上 TOP10</div>", unsafe_allow_html=True)
            if not m_new_prod_df.empty:
                clk_np = render_clickable_product_table(m_new_prod_df, comp_key="mtg_hub_topics_np_tbl", max_h=380)
                if clk_np and isinstance(clk_np, dict) and clk_np.get("sku"):
                    if clk_np.get("ts", 0) != st.session_state.get("_mtg_last_np_clk_ts", 0):
                        st.session_state["_mtg_last_np_clk_ts"] = clk_np.get("ts", 0)
                        show_product_inventory_dialog(clk_np["sku"], m_code_to_name.get(clk_np["sku"], clk_np["sku"]))
            else:
                st.info("該当期間の新商品売上データはありません。")

        with tp_r2_r:
            st.markdown(
                f"<div class='mtg-topic-hdr-warn'>🏭 在庫不足・要発注アラート（確保割れ <b>{m_shortage_cnt}</b>件 ／ 要発注 <b>{m_reorder_cnt}</b>件）</div>",
                unsafe_allow_html=True,
            )
            if not m_inv_alert_df.empty:
                ia_disp = m_inv_alert_df.head(15).copy()
                ia_disp.insert(0, "番号", range(1, len(ia_disp) + 1))
                clk_ia = render_clickable_product_table(
                    ia_disp[["番号", "判定", "商品コード", "商品名", "良品在庫", "弥生確保数", "有効フリー在庫", "発注検討差", "入荷予定日"]],
                    comp_key="mtg_hub_topics_inv_tbl",
                    max_h=380,
                )
                if clk_ia and isinstance(clk_ia, dict) and clk_ia.get("sku"):
                    if clk_ia.get("ts", 0) != st.session_state.get("_mtg_last_ia_clk_ts", 0):
                        st.session_state["_mtg_last_ia_clk_ts"] = clk_ia.get("ts", 0)
                        show_product_inventory_dialog(clk_ia["sku"], m_code_to_name.get(clk_ia["sku"], clk_ia["sku"]))
            else:
                st.success("現在、確保割れ・発注点割れの商品はありません。")

    st.stop()
