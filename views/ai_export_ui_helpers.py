# -*- coding: utf-8 -*-
"""
🤖 AI営業アシスタント：結果カード・グラフ・提案資料ビューア・Excel／文書キット出力ヘルパー
"""
import io
import numbers
import re
import unicodedata

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
try:
    import plotly.graph_objects as go
except Exception:
    go = None
import streamlit as st

from core.normalizers import _now_jst_safe
from views.ai_query_parser import _norm_search_text
from views.proposals_view import (
    PROPOSAL_POINT_MAP,
    PROPOSAL_STATUS_LIST,
    _get_proposal_stale_days,
    _get_proposal_ym,
    merge_and_save_proposals,
    render_proposal_detail_panel,
    render_proposal_tree_table,
)


def generate_multisheet_excel_bytes(sheets_dict, summary_rows=None, insights=None, sort_by="sales"):
    """
    実務配布レベルの見やすい多シートExcel（サマリー＋所見＋各集計シート・合計行・ネイティブ棒グラフ・罫線・列幅自動調整）を生成する純粋関数。
    """
    wb = openpyxl.Workbook()
    ws0 = wb.active

    font_title = Font(name="Yu Gothic", size=13, bold=True, color="1E3A8A")
    font_hdr = Font(name="Yu Gothic", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Yu Gothic", size=10)
    font_bold = Font(name="Yu Gothic", size=10, bold=True)
    fill_hdr = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    fill_sub = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
    fill_tot = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    thin = Side(style="thin", color="CBD5E1")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    first_used = False
    if summary_rows or insights:
        ws0.title = "サマリー"
        first_used = True
        ws0["A1"] = "AI営業アシスタント 確定抽出レポート"
        ws0["A1"].font = font_title
        cur_r = 3
        for k_lbl, v_val in (summary_rows or []):
            c1 = ws0.cell(row=cur_r, column=1, value=str(k_lbl))
            c2 = ws0.cell(row=cur_r, column=2, value=v_val)
            c1.font = font_bold; c1.fill = fill_sub; c1.border = border_all
            c2.font = font_body; c2.border = border_all
            if isinstance(v_val, numbers.Real) and not isinstance(v_val, bool):
                c2.value = v_val.item() if hasattr(v_val, "item") else v_val
                c2.number_format = "#,##0"
            cur_r += 1
        if insights:
            cur_r += 1
            ih = ws0.cell(row=cur_r, column=1, value="💡 営業アシスタント分析所見")
            ih.font = font_bold; ih.fill = fill_tot; ih.border = border_all
            ws0.cell(row=cur_r, column=2, value="").fill = fill_tot
            ws0.cell(row=cur_r, column=2).border = border_all
            cur_r += 1
            for ins in insights:
                clean_ins = re.sub(r'\*\*(.+?)\*\*', r'\1', str(ins)).replace("`", "")
                ic = ws0.cell(row=cur_r, column=1, value="ポイント")
                iv = ws0.cell(row=cur_r, column=2, value=clean_ins)
                ic.font = font_bold; ic.fill = fill_sub; ic.border = border_all
                iv.font = font_body; iv.border = border_all
                cur_r += 1
        ws0.column_dimensions["A"].width = 24
        ws0.column_dimensions["B"].width = 72

    items = sheets_dict.items() if isinstance(sheets_dict, dict) else sheets_dict
    num_sum_keywords = ("数量", "販売数", "販売金額", "金額", "売上", "粗利額", "粗利", "原価合計", "増減額", "数量増減", "年間増収試算")

    for s_name, df_s in items:
        if df_s is None or df_s.empty:
            continue
        safe_name = re.sub(r'[\\/*?:\[\]]', '_', str(s_name))[:31] or "一覧"
        ws = wb.create_sheet(title=safe_name) if first_used else ws0
        if not first_used:
            ws.title = safe_name
            first_used = True

        cols = list(df_s.columns)
        for ci, cn in enumerate(cols, 1):
            hc = ws.cell(row=1, column=ci, value=str(cn))
            hc.font = font_hdr
            hc.fill = fill_hdr
            hc.alignment = Alignment(horizontal="center", vertical="center")
            hc.border = border_all

        for ri, (_, row_v) in enumerate(df_s.iterrows(), start=2):
            for ci, cn in enumerate(cols, 1):
                val = row_v[cn]
                py_val = val.item() if hasattr(val, "item") else val
                cell = ws.cell(row=ri, column=ci, value=py_val)
                cell.font = font_body
                cell.border = border_all
                if isinstance(py_val, numbers.Real) and not isinstance(py_val, bool) and str(cn) not in ("順位", "番号"):
                    cell.number_format = "#,##0"

        # 合計行を自動追加
        has_rank_col = bool(cols and str(cols[0]) in ("順位", "番号"))
        label_ci = 2 if (has_rank_col and len(cols) > 1) else 1
        last_lbl_val = str(df_s.iloc[-1, label_ci - 1])
        if last_lbl_val != "合計":
            tot_r = len(df_s) + 2
            for ci, cn in enumerate(cols, 1):
                c_s = str(cn)
                tc = ws.cell(row=tot_r, column=ci)
                tc.font = font_bold
                tc.fill = fill_tot
                tc.border = border_all
                if ci == label_ci:
                    tc.value = "合計"
                elif has_rank_col and ci == 1:
                    tc.value = ""
                elif any(k in c_s for k in num_sum_keywords) and pd.api.types.is_numeric_dtype(df_s[cn]):
                    tc.value = int(df_s[cn].sum())
                    tc.number_format = "#,##0"

        for ci, cn in enumerate(cols, 1):
            col_l = openpyxl.utils.get_column_letter(ci)
            max_len = max([len(str(cn))] + [len(str(x)) for x in df_s[cn].head(50).tolist()])
            ws.column_dimensions[col_l].width = min(44, max(10, int(max_len * 1.45) + 3))
        ws.freeze_panes = "A2"

        # 商品別・会社別シートには右側にTOP10ネイティブ棒グラフを自動配置
        if ("商品別" in safe_name or "会社別" in safe_name) and "クロス" not in safe_name and len(df_s) >= 2:
            cat_col_nm = "商品名" if "商品名" in cols else ("得意先名" if "得意先名" in cols else None)
            val_col_nm = "数量" if (sort_by == "qty" and "数量" in cols) else (
                "販売金額" if "販売金額" in cols else ("当年売上" if "当年売上" in cols else None)
            )
            if cat_col_nm and val_col_nm:
                cat_ci = cols.index(cat_col_nm) + 1
                val_ci = cols.index(val_col_nm) + 1
                top_n = min(10, len(df_s))
                chart = BarChart()
                chart.type = "bar"
                chart.style = 10
                chart.title = f"{safe_name} TOP{top_n}（{val_col_nm}）"
                chart.legend = None
                chart.width = 16
                chart.height = 11
                data_ref = Reference(ws, min_col=val_ci, min_row=1, max_row=1 + top_n)
                cats_ref = Reference(ws, min_col=cat_ci, min_row=2, max_row=1 + top_n)
                chart.add_data(data_ref, titles_from_data=True)
                chart.set_categories(cats_ref)
                anchor_col = openpyxl.utils.get_column_letter(len(cols) + 2)
                ws.add_chart(chart, f"{anchor_col}2")

    if not first_used:
        ws0.title = "結果"
        ws0["A1"] = "該当データなし"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _render_proposal_docs_attachment_viewer(
    matched_props,
    prop_ctx,
    act_idx,
    current_user="水原",
    all_proposals_list=None,
    filter_init=None,
):
    """
    💡 AI営業内で「商品提案・進捗管理ダッシュボード」とまったく同じ形
      ・📅 提案年月 / 👤 提案者 / 🚦 進捗ステータス / 🔍 キーワード検索バー
      ・ツリーテーブル（親Excelコード配下に各提案品シート展開）
      ・クリックで詳細資料パネル（原本Excel1ページPDF・商品写真・原本DL・いいね・コメント）
    をそのまま描画する！
    """
    if not prop_ctx:
        return
    base_props = list(all_proposals_list) if all_proposals_list else list(matched_props or [])
    if not base_props:
        st.info("商品提案データが見つかりませんでした。")
        return

    stale_threshold_days = 14
    f_init = filter_init or {}

    # 1) 商品提案・進捗管理ダッシュボードと同一の「📅 提案年月」ほか絞り込みバー
    all_prop_yms = sorted(
        {_get_proposal_ym(p) for p in base_props if _get_proposal_ym(p) and _get_proposal_ym(p) != "年月不明"},
        reverse=True,
    )
    recent_2_yms = set(all_prop_yms[:2])
    ym_options = (["⚡ 直近2ヶ月（高速表示）"] if len(all_prop_yms) >= 2 else []) + all_prop_yms + ["（すべて表示・全件）"]
    staff_opts = ["（すべて）"] + sorted({str(p.get("staff") or "未設定") for p in base_props if str(p.get("staff") or "").strip()})
    stat_opts = ["（すべて）"] + list(PROPOSAL_STATUS_LIST)

    k_ym = f"ai_prop_ym_{act_idx}"
    k_stf = f"ai_prop_stf_{act_idx}"
    k_stt = f"ai_prop_stt_{act_idx}"
    k_kw = f"ai_prop_kw_{act_idx}"
    k_stl = f"ai_prop_stl_{act_idx}"

    if k_ym not in st.session_state:
        init_ym = str(f_init.get("ym") or "")
        if init_ym in ym_options:
            st.session_state[k_ym] = init_ym
        elif f_init.get("kw") or f_init.get("staff", "（すべて）") != "（すべて）" or f_init.get("status", "（すべて）") != "（すべて）":
            st.session_state[k_ym] = "（すべて表示・全件）"
        else:
            st.session_state[k_ym] = ym_options[0]
    if k_stf not in st.session_state:
        init_stf = str(f_init.get("staff") or "（すべて）")
        st.session_state[k_stf] = init_stf if init_stf in staff_opts else "（すべて）"
    if k_stt not in st.session_state:
        init_stt = str(f_init.get("status") or "（すべて）")
        st.session_state[k_stt] = init_stt if init_stt in stat_opts else "（すべて）"
    if k_kw not in st.session_state:
        st.session_state[k_kw] = str(f_init.get("kw") or "")
    if k_stl not in st.session_state:
        st.session_state[k_stl] = bool(f_init.get("only_stale", False))

    with st.container(border=True):
        st.markdown("**💡 商品提案・進捗管理（提案年月切替・ツリー一覧 ＆ 原本資料プレビュー）**")
        pf0, pf1, pf2, pf3, pf4 = st.columns([1.3, 1.0, 1.1, 1.5, 0.95])
        with pf0:
            f_pym = st.selectbox("📅 提案年月", ym_options, key=k_ym)
        with pf1:
            f_pstaff = st.selectbox("👤 提案者", staff_opts, key=k_stf)
        with pf2:
            f_pstat = st.selectbox("🚦 進捗ステータス", stat_opts, key=k_stt)
        with pf3:
            f_pkw = st.text_input("🔍 商品名・ID・メモ検索", placeholder="キーワード...", key=k_kw)
        with pf4:
            st.write("")
            only_stale_chk = st.checkbox(f"⚠️ 滞留({stale_threshold_days}日+)", key=k_stl)

        children_by_parent = {}
        parent_items = []
        for p in base_props:
            par_id = str(p.get("parent_id", "") or "").strip()
            if par_id:
                children_by_parent.setdefault(par_id, []).append(p)
            else:
                parent_items.append(p)
        parent_items.sort(
            key=lambda x: (str(_get_proposal_ym(x) or ""), str(x.get("updated_at") or ""), str(x.get("prop_id") or "")),
            reverse=True,
        )
        for par_k in children_by_parent:
            children_by_parent[par_k].sort(key=lambda x: str(x.get("prop_id", "")))

        collapsed_key = f"_ai_prop_collapsed_{act_idx}"
        sel_pid_key = f"_ai_prop_sel_pid_{act_idx}"
        collapsed_parents = st.session_state.setdefault(collapsed_key, set())
        expanded_parents = {pid for pid in children_by_parent.keys() if pid not in collapsed_parents}

        def _match_filter(obj):
            if f_pym == "⚡ 直近2ヶ月（高速表示）":
                if not f_pkw.strip() and _get_proposal_ym(obj) not in recent_2_yms:
                    return False
            elif f_pym not in ("（すべて表示・全件）", "（すべて）"):
                if _get_proposal_ym(obj) != f_pym:
                    return False
            if f_pstaff != "（すべて）" and str(obj.get("staff") or "未設定") != f_pstaff:
                return False
            if f_pstat != "（すべて）" and obj.get("status") != f_pstat:
                return False
            if f_pkw.strip():
                kw_low = f_pkw.strip().lower()
                cm_txt = " ".join(str(c.get("text", "")) + " " + str(c.get("author", "")) for c in (obj.get("comments") or []))
                hay = f"{obj.get('prop_id','')} {obj.get('prod_name','')} {obj.get('staff','')} {obj.get('status','')} {obj.get('memo','')} {obj.get('target_date','')} {cm_txt}".lower()
                if kw_low not in hay:
                    return False
            if only_stale_chk:
                sd = _get_proposal_stale_days(obj)
                if not (sd is not None and sd >= stale_threshold_days):
                    return False
            return True

        def _build_tree_row(p_obj, is_child=False, is_excel_parent=False):
            s_days = _get_proposal_stale_days(p_obj)
            is_stale = (s_days is not None and s_days >= stale_threshold_days)
            d_ext = str(p_obj.get("drive_ext", "")).upper()
            has_pdf = "📄" if (p_obj.get("pdf_file") or d_ext == "PDF") else "-"
            has_img = "🖼️" if (p_obj.get("img_file") or d_ext in ("PNG", "JPG", "JPEG")) else "-"
            has_xls = "📊" if (p_obj.get("excel_file") or d_ext in ("XLSX", "XLS")) else "-"
            st_label = p_obj.get("status", "起案中")
            if is_stale:
                st_label = f"⚠️ {st_label} ({s_days}日滞留)"
            likes_cnt = len(p_obj.get("likes", []) or [])
            cm_list = p_obj.get("comments", []) or []
            latest_memo = cm_list[-1]["text"] if cm_list else p_obj.get("memo", "")
            if cm_list:
                latest_memo = f"💬({len(cm_list)}) {cm_list[-1].get('author','')}: {latest_memo}"
            return {
                "_is_child": is_child,
                "_is_excel_parent": is_excel_parent,
                "_raw_status": p_obj.get("status", "起案中"),
                "商品コード": str(p_obj.get("prop_id", "")),
                "提案商品名": p_obj.get("prod_name", ""),
                "提案者": p_obj.get("staff", ""),
                "進捗ステータス": st_label,
                "👍": f"👍{likes_cnt}" if likes_cnt > 0 else "-",
                "P": PROPOSAL_POINT_MAP.get(p_obj.get("status", "起案中"), 1),
                "資料": f"{has_pdf} / {has_img} / {has_xls}",
                "目標時期": p_obj.get("target_date", ""),
                "進捗メモ": latest_memo,
                "更新日時": p_obj.get("updated_at", ""),
            }

        has_active_filter = (
            f_pym not in ("（すべて表示・全件）", "（すべて）")
            or f_pstaff != "（すべて）"
            or f_pstat != "（すべて）"
            or bool(f_pkw.strip())
            or only_stale_chk
        )
        tree_rows = []
        filtered_ids = []
        for p in parent_items:
            pid_str = str(p.get("prop_id", ""))
            my_children = children_by_parent.get(pid_str, [])
            matched_children = [ch for ch in my_children if _match_filter(ch)]
            if not _match_filter(p) and not matched_children:
                continue
            d_ext = str(p.get("drive_ext", "")).upper()
            is_excel_par = bool(p.get("excel_file")) or d_ext in ("XLSX", "XLS") or bool(my_children)
            if is_excel_par and p.get("from_drive_scan") and not my_children:
                continue
            tree_rows.append(_build_tree_row(p, is_child=False, is_excel_parent=is_excel_par))
            if not is_excel_par:
                filtered_ids.append(pid_str)
            if pid_str in expanded_parents:
                show_chs = matched_children if has_active_filter else my_children
                for ch in show_chs:
                    tree_rows.append(_build_tree_row(ch, is_child=True, is_excel_parent=False))
                    filtered_ids.append(str(ch.get("prop_id", "")))

        if not tree_rows:
            st.info("選択中の提案年月・条件に一致する商品提案がありません。上の「📅 提案年月」を切り替えてご確認ください。")
            return

        # 初期表示から1件目の提案品（子シート優先）を自動選択してすぐ下に資料プレビューを出す！
        if filtered_ids and (sel_pid_key not in st.session_state or st.session_state.get(sel_pid_key) not in filtered_ids):
            st.session_state[sel_pid_key] = filtered_ids[0]

        st.caption(f"💡 該当 **{len(filtered_ids):,} 件**（提案商品名をクリックすると下に原本Excelそのままの1ページ資料が表示されます）")

        if prop_ctx.get("_clickable_prod_table_func"):
            clicked_prop = render_proposal_tree_table(
                prop_ctx,
                tree_rows,
                expanded_ids=expanded_parents,
                selected_pid=st.session_state.get(sel_pid_key, ""),
                comp_key=f"ai_proposal_tree_tbl_{act_idx}",
                max_h=340,
            )
            if clicked_prop and isinstance(clicked_prop, dict):
                last_ts_key = f"_ai_last_prop_click_ts_{act_idx}"
                cur_pr_ts = clicked_prop.get("ts", 0)
                if cur_pr_ts != st.session_state.get(last_ts_key, 0):
                    st.session_state[last_ts_key] = cur_pr_ts
                    if clicked_prop.get("action") == "status":
                        t_pid = str(clicked_prop.get("pid", ""))
                        new_st = str(clicked_prop.get("status", ""))
                        if t_pid and new_st in PROPOSAL_STATUS_LIST and prop_ctx.get("_atomic_write_json"):
                            merge_and_save_proposals(prop_ctx, status_update=(t_pid, new_st, _now_jst_safe().strftime("%Y/%m/%d %H:%M")))
                            st.rerun()
                    elif clicked_prop.get("sku"):
                        clicked_sku = str(clicked_prop["sku"])
                        if clicked_sku.startswith("TOGGLE::"):
                            t_pid = clicked_sku.replace("TOGGLE::", "", 1)
                            if t_pid in collapsed_parents:
                                collapsed_parents.remove(t_pid)
                            else:
                                collapsed_parents.add(t_pid)
                        else:
                            st.session_state[sel_pid_key] = clicked_sku
                            st.session_state["selected_prop_id"] = clicked_sku
                        st.rerun()
        else:
            sel_fallback = st.selectbox("📄 提案品を選択", filtered_ids, key=sel_pid_key) if filtered_ids else ""
            if sel_fallback:
                st.session_state["selected_prop_id"] = sel_fallback

        sel_pid = st.session_state.get(sel_pid_key) or (filtered_ids[0] if filtered_ids else "")
        if sel_pid:
            if st.session_state.get("selected_prop_id") in filtered_ids and st.session_state.get("selected_prop_id") != sel_pid:
                sel_pid = st.session_state["selected_prop_id"]
                st.session_state[sel_pid_key] = sel_pid
            else:
                st.session_state["selected_prop_id"] = sel_pid
            st.divider()
            render_proposal_detail_panel(
                prop_ctx,
                sel_pid,
                filtered_ids=filtered_ids,
                current_user=current_user or "水原",
                stale_threshold=stale_threshold_days,
                proposals_override=base_props,
            )


def build_sales_document_kit(res, query_text=""):
    """📝 資料作成フォロー：会議報告用30秒サマリー・商談トーク台本・営業メールを一括生成する純粋関数"""
    title = str(res.get("pptx_title") or res.get("title") or "営業レポート")
    period = str(res.get("period_label") or "")
    kpis = res.get("kpis") or []
    insights = [re.sub(r'\*\*(.+?)\*\*', r'\1', str(x)).replace("`", "") for x in (res.get("insights") or [])]

    kpi_lines = "\n".join([f"・{k.get('label', '')}：{k.get('value', '')}（{k.get('sub', '')}）" for k in kpis[:4]])
    ins_lines = "\n".join([f"・{x}" for x in insights[:4]])
    meeting_brief = (
        f"【営業会議・日報 共有サマリー】{title}（{period}）\n"
        f"{kpi_lines}\n\n"
        f"■ 主なポイント・ネクストアクション\n"
        f"{ins_lines or '・確定実績ベースで集計完了。詳細表およびPowerPoint参照。'}"
    )

    top_c = (res.get("top_customers") or ["お取引先"])[0]
    top_s = (res.get("top_skus") or ["主力品番"])[0]
    talk_script = (
        f"【商談トーク台本（3ステップ）】\n"
        f"① 導入（ファクト提示）：\n"
        f"  「{period}の最新実績データを確認したところ、{insights[0] if insights else title + 'について顕著な動きが出ております。'}」\n\n"
        f"② 提案の切り口：\n"
        f"  「特に {top_s} を中心に動きが活発なため、{top_c} 様の売り場・定番構成に合わせた追加導入／在庫確保をご提案したくお持ちしました。」\n\n"
        f"③ クロージング：\n"
        f"  「添付の提案スライド・お見積りをご確認いただき、まずは初回ロット・サンプル手配から進めさせていただけますでしょうか？」"
    )
    mail_text = res.get("draft_text") or (
        f"件名：{title}のご案内（スマイルキッズ株式会社）\n\n"
        f"ご担当者様\n\n"
        f"いつも大変お世話になっております。スマイルキッズ株式会社でございます。\n"
        f"最新の売れ筋・ご提案資料を取りまとめましたのでお送りいたします。\n\n"
        f"{ins_lines}\n\n"
        f"詳細は添付の資料をご確認いただき、ご不明点やお見積りのご要望がございましたらお気軽にご連絡ください。"
    )
    return {
        "meeting_brief": meeting_brief,
        "talk_script": talk_script,
        "mail_text": mail_text,
    }


def _suggest_similar_product_terms(unresolved_terms, df):
    """見つからなかった語に対して、実データから頻出の近い商品名キーワード候補を最大5件提案"""
    if df is None or df.empty or "商品名" not in df.columns:
        return []
    top_names = df["商品名"].dropna().astype(str).value_counts().head(200).index.tolist()
    tokens = []
    seen = set()
    for nm in top_names:
        for seg in re.findall(r'[一-龠々ァ-ヶー]{3,8}', unicodedata.normalize("NFKC", nm)):
            if seg not in seen and seg not in ("スマイル", "キッズ", "セット", "タイプ", "カラー"):
                seen.add(seg)
                tokens.append(seg)
    scored = []
    for tok in tokens:
        sc = 0
        for u in (unresolved_terms or []):
            common_chars = len(set(tok) & set(str(u)))
            sc = max(sc, common_chars)
        if sc > 0:
            scored.append((sc, tok))
    scored.sort(key=lambda x: (-x[0], len(x[1])))
    return [t for _, t in scored[:5]]


@st.cache_data(show_spinner=False, max_entries=1)
def _build_ai_search_index_cached(df_len, jan_len, logi_len, _df, _jan_title_dict, _logi_inv_map):
    """商品名・品番の正規化検索インデックスを1回だけキャッシュ構築（売上＋JAN＋ロジザード在庫を横断）"""
    sku_norm_pairs = []
    pname_norm_pairs = []
    if _df is not None and not _df.empty:
        p_map = _df.dropna(subset=["商品コード"]).groupby("商品コード")["商品名"].apply(
            lambda s: " ".join(s.dropna().astype(str).unique())
        ).to_dict()
        for sk, p_blob in p_map.items():
            jt_nm = str((_jan_title_dict or {}).get(sk, "") or "")
            sku_norm_pairs.append((sk, _norm_search_text(f"{sk} {p_blob} {jt_nm}")))
        for pn in _df["商品名"].dropna().astype(str).unique():
            pname_norm_pairs.append((pn, _norm_search_text(pn)))
    for sk, jt_nm in (_jan_title_dict or {}).items():
        if jt_nm:
            sku_norm_pairs.append((sk, _norm_search_text(f"{sk} {jt_nm}")))
    for sk, l_inf in (_logi_inv_map or {}).items():
        l_nm = str((l_inf or {}).get("name", "") or "").strip()
        if l_nm:
            sku_norm_pairs.append((sk, _norm_search_text(f"{sk} {l_nm}")))
    all_norms = list({b for _, b in sku_norm_pairs} | {b for _, b in pname_norm_pairs})
    return sku_norm_pairs, pname_norm_pairs, all_norms


def _render_cockpit_charts(res):
    """現在の分析結果からPlotlyのインタラクティブ棒グラフ／推移グラフを最大2枚横並び描画する"""
    if go is None:
        return
    tabs_data = [(t_lbl, t_df) for t_lbl, t_df in (res.get("tabs") or []) if isinstance(t_df, pd.DataFrame) and not t_df.empty]
    if not tabs_data:
        return
    sort_by = res.get("sort_by", "sales")
    charts = []

    for tl, td in tabs_data:
        clean_l = re.sub(r'^[^\w一-龠ァ-ヶぁ-ん]+', '', str(tl)).strip()
        # 月別推移（2ヶ月以上）
        if "月別推移" in clean_l and len(td) >= 2 and "年月" in td.columns:
            v_col = "数量" if (sort_by == "qty" and "数量" in td.columns) else "販売金額"
            if v_col in td.columns:
                sub = td.tail(12)
                fig = go.Figure(go.Bar(
                    x=sub["年月"].astype(str), y=sub[v_col],
                    marker_color="#2563eb",
                    text=sub[v_col].map(lambda v: f"{int(v):,}"),
                    textposition="outside",
                ))
                fig.update_layout(
                    title=dict(text=f"📅 月別 {v_col} 推移", font=dict(size=14)),
                    height=300, margin=dict(l=16, r=16, t=40, b=24),
                    plot_bgcolor="#ffffff", paper_bgcolor="#ffffff",
                    yaxis=dict(gridcolor="#e2e8f0"),
                )
                charts.append(fig)
        # 横棒グラフ（商品別・会社別・離脱リスク・おすすめ提案・低粗利・リピート切れ・急伸トレンド）
        elif any(k in clean_l for k in ("商品別", "会社別", "離脱リスク", "おすすめ提案", "低粗利", "リピート切れ", "急伸トレンド", "連絡すべき")) and "クロス" not in clean_l:
            lbl_col = "商品名" if "商品名" in td.columns else ("得意先名" if "得意先名" in td.columns else None)
            if "ダウン" in clean_l or "アップ" in clean_l or "急伸" in clean_l:
                cand_vals = ["数量増減", "売上増減", "数量", "販売金額"]
            elif "リピート切れ" in clean_l:
                cand_vals = ["月平均売上", "直近12ヶ月売上"]
            else:
                cand_vals = (["数量", "全社販売数", "当年数量", "販売金額", "当年売上", "前年売上"] if sort_by == "qty"
                             else ["販売金額", "当年売上", "前年売上", "全社売上", "数量"])
            v_col = next((c for c in cand_vals if c in td.columns), None)
            if lbl_col and v_col and len(td) >= 2:
                sub = td.head(8).iloc[::-1]
                labels = [
                    (f"{r['商品コード']} {str(r[lbl_col])[:12]}" if ("商品コード" in sub.columns and lbl_col == "商品名") else str(r[lbl_col]).replace("株式会社", "㈱")[:16])
                    for _, r in sub.iterrows()
                ]
                color_bar = "#dc2626" if any(k in clean_l for k in ("ダウン", "離脱", "低粗利", "リピート切れ", "連絡すべき")) else (
                    "#059669" if any(k in clean_l for k in ("アップ", "急伸", "おすすめ")) else ("#0d9488" if "会社別" in clean_l else "#2563eb")
                )
                fig = go.Figure(go.Bar(
                    x=sub[v_col], y=labels, orientation="h",
                    marker_color=color_bar,
                    text=sub[v_col].map(lambda v: (f"{int(v):+,}" if "増減" in v_col else (f"¥{int(v):,}" if any(k in v_col for k in ("金額", "売上")) else f"{int(v):,}"))),
                    textposition="outside",
                ))
                fig.update_layout(
                    title=dict(text=f"📊 {clean_l.split('（')[0]} TOP{len(sub)}（{v_col}）", font=dict(size=14)),
                    height=300, margin=dict(l=10, r=50, t=40, b=20),
                    plot_bgcolor="#ffffff", paper_bgcolor="#ffffff",
                    xaxis=dict(gridcolor="#e2e8f0"),
                )
                charts.append(fig)
        if len(charts) >= 2:
            break

    if len(charts) == 1:
        st.plotly_chart(charts[0], use_container_width=True, config={"displayModeBar": False})
    elif len(charts) >= 2:
        g1, g2 = st.columns(2)
        with g1:
            st.plotly_chart(charts[0], use_container_width=True, config={"displayModeBar": False})
        with g2:
            st.plotly_chart(charts[1], use_container_width=True, config={"displayModeBar": False})


def _render_kpi_cards_html(kpis):
    """4つのKPIカードを描画（Markdownコードブロック誤認識を防ぐため先頭インデントなしの1行HTMLで構築）"""
    if not kpis:
        return
    colors = ["#2563eb", "#0d9488", "#d97706", "#1e3a8a"]
    cards_html = []
    for idx, kp in enumerate(kpis[:4]):
        ac = colors[idx % len(colors)]
        lbl = str(kp.get("label", ""))
        val = str(kp.get("value", "-"))
        sub = str(kp.get("sub", ""))
        cards_html.append(
            f'<div style="flex:1; min-width:170px; background:#ffffff; border:1px solid #cbd5e1; border-left:5px solid {ac}; border-radius:10px; padding:12px 14px; box-shadow:0 1px 3px rgba(15,23,42,0.06);">'
            f'<div style="font-size:11.5px; font-weight:700; color:#64748b;">{lbl}</div>'
            f'<div style="font-size:21px; font-weight:800; color:#0f172a; margin-top:3px;">{val}</div>'
            f'<div style="font-size:11.5px; font-weight:600; color:{ac}; margin-top:2px;">{sub}</div>'
            f'</div>'
        )
    st.markdown(
        '<div style="display:flex; flex-wrap:wrap; gap:10px; margin:6px 0 12px 0;">' + "".join(cards_html) + "</div>",
        unsafe_allow_html=True,
    )
