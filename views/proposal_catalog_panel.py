# -*- coding: utf-8 -*-
"""
企画書AIカタログ検索パネル（テスト版）
- scripts/test_proposal_ai_extract.py (--mode dryrun / gemini) が生成した
  proposal_ai_catalog.json（原価マスク済テキスト＋Base64サムネイル候補）を読み取り専用で表示する。
- 既存の views/proposals_view.py（進捗管理）とは完全分離し、既存ロジック・session_stateに影響を与えない。
"""
from __future__ import annotations

import base64
import html as _html
import json
import os
import unicodedata

import streamlit as st


def find_proposal_catalog_json(base_dir: str = "", base_share: str = "", gdrive_sync_dir: str = "") -> str:
    """読み込み可能な proposal_ai_catalog.json を優先順で探索する（新しいものを優先）。"""
    candidates = []
    if base_dir:
        # 1) テスト出力先（_backups/proposal_dryrun_*/proposal_ai_catalog.json）の最新
        bkp_root = os.path.join(base_dir, "_backups")
        if os.path.isdir(bkp_root):
            try:
                for nm in sorted(os.listdir(bkp_root), reverse=True):
                    if nm.startswith("proposal_dryrun"):
                        p = os.path.join(bkp_root, nm, "proposal_ai_catalog.json")
                        if os.path.exists(p):
                            candidates.append(p)
            except OSError:
                pass
        candidates.append(os.path.join(base_dir, "proposal_ai_catalog.json"))
    if gdrive_sync_dir:
        candidates.append(os.path.join(gdrive_sync_dir, "proposal_ai_catalog.json"))
    if base_share:
        candidates.append(os.path.join(base_share, "proposal_ai_catalog.json"))

    for p in candidates:
        if p and os.path.isfile(p):
            return p
    return ""


def load_proposal_catalog_records(json_path: str) -> list[dict]:
    """proposal_ai_catalog.json を読み込み、正規化済みレコード一覧を返す（純粋関数）。"""
    if not json_path or not os.path.isfile(json_path):
        return []
    try:
        with open(json_path, "r", encoding="utf-8") as f:
            raw = json.load(f)
    except Exception:
        return []

    if isinstance(raw, dict):
        if "items" in raw and isinstance(raw["items"], list):
            items = [x for x in raw["items"] if isinstance(x, dict)]
        else:
            items = [v for v in raw.values() if isinstance(v, dict)]
    elif isinstance(raw, list):
        items = [x for x in raw if isinstance(x, dict)]
    else:
        return []

    normalized = []
    for rec in items:
        pid = str(rec.get("proposal_id") or "").strip()
        src = str(rec.get("source_file") or "").strip()
        bn = os.path.basename(src.replace("\\", "/")) if src else pid
        folder_hint = os.path.dirname(src.replace("\\", "/")) if src else ""
        ai_f = rec.get("ai_fields") if isinstance(rec.get("ai_fields"), dict) else {}
        title = str(ai_f.get("title") or "").strip() or os.path.splitext(bn)[0] or pid
        category = str(ai_f.get("category") or "").strip()
        msrp = str(ai_f.get("msrp") or "").strip()
        catch_def = str(ai_f.get("catch_default") or "").strip()
        features = ai_f.get("features") if isinstance(ai_f.get("features"), list) else []
        channels = ai_f.get("channels") if isinstance(ai_f.get("channels"), list) else []
        imgs = [c for c in (rec.get("img_candidates") or []) if isinstance(c, dict) and c.get("thumb_b64")]
        adopted_img = next((c for c in imgs if c.get("adopted")), None) or (imgs[0] if imgs else None)
        clean_text = str(rec.get("ai_prompt_clean_text") or "")
        reasons = [str(r) for r in (rec.get("manual_check_reasons") or []) if r]
        status = str(rec.get("status") or "自動OK").strip()
        proposer = str(rec.get("proposer") or "").strip()

        search_blob = unicodedata.normalize(
            "NFKC",
            " ".join([
                pid,
                title,
                bn,
                folder_hint,
                proposer,
                category,
                msrp,
                catch_def,
                " ".join(str(x) for x in features),
                " ".join(str(x) for x in channels),
                " ".join(reasons),
                clean_text,
            ]),
        ).lower()

        normalized.append({
            "proposal_id": pid,
            "title": title,
            "file_name": bn,
            "folder_hint": folder_hint,
            "source_file": src,
            "proposer": proposer,
            "status": status,
            "category": category,
            "msrp": msrp,
            "catch_default": catch_def,
            "features": features,
            "channels": channels,
            "img_candidates": imgs,
            "primary_img": adopted_img,
            "masked_logs": rec.get("masked_logs") or [],
            "protected_logs": rec.get("protected_logs") or [],
            "needs_review_logs": rec.get("needs_review_logs") or [],
            "manual_check_reasons": reasons,
            "clean_text": clean_text,
            "processed_at": str(rec.get("processed_at") or ""),
            "elapsed_ms": int(rec.get("elapsed_ms") or 0),
            "search_blob": search_blob,
        })
    return normalized


def filter_proposal_catalog_records(
    records: list[dict],
    query: str = "",
    status_filter: str = "すべて",
    only_with_image: bool = False,
    sort_mode: str = "要手動確認を先頭",
) -> list[dict]:
    """キーワードAND検索・ステータス・画像有無で絞り込み＆並び替え（純粋関数）。"""
    q_norm = unicodedata.normalize("NFKC", str(query or "")).strip().lower()
    terms = [t for t in q_norm.split() if t]

    out = []
    for r in records:
        if status_filter != "すべて" and r.get("status") != status_filter:
            continue
        if only_with_image and not r.get("img_candidates"):
            continue
        if terms and not all(t in r.get("search_blob", "") for t in terms):
            continue
        out.append(r)

    if sort_mode == "要手動確認を先頭":
        out.sort(key=lambda x: (0 if x.get("status") == "要手動確認" else 1, x.get("file_name", "")))
    elif sort_mode == "画像枚数が多い順":
        out.sort(key=lambda x: (-len(x.get("img_candidates") or []), x.get("file_name", "")))
    else:
        out.sort(key=lambda x: x.get("file_name", ""))
    return out


def _decode_b64_image(b64_str: str) -> bytes | None:
    if not b64_str:
        return None
    try:
        s = str(b64_str)
        if "," in s and s.startswith("data:"):
            s = s.split(",", 1)[1]
        return base64.b64decode(s)
    except Exception:
        return None


@st.dialog("📄 企画書抽出カタログ 詳細プレビュー", width="large")
def _show_catalog_detail_dialog(rec: dict):
    status = rec.get("status", "")
    badge_bg = "#dcfce7" if status == "自動OK" else "#fef3c7"
    badge_fg = "#166534" if status == "自動OK" else "#92400e"
    st.markdown(
        f'<div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap; margin-bottom:6px;">'
        f'<span style="background:{badge_bg}; color:{badge_fg}; font-size:12px; font-weight:800; padding:2px 8px; border-radius:999px;">{_html.escape(status)}</span>'
        f'<span style="font-size:12px; color:#64748b;">ID: {_html.escape(rec.get("proposal_id", ""))}</span>'
        f'<span style="font-size:12px; color:#64748b;">処理日時: {_html.escape(rec.get("processed_at", ""))}</span>'
        f'</div>'
        f'<h3 style="margin:0 0 6px 0;">{_html.escape(rec.get("title", ""))}</h3>',
        unsafe_allow_html=True,
    )
    st.caption(f"📂 元ファイル：`{rec.get('source_file', '')}`")

    if rec.get("manual_check_reasons"):
        st.warning("⚠️ 要手動確認の理由：" + " ／ ".join(rec["manual_check_reasons"]))

    # 画像候補（最大3枚横並び）
    imgs = rec.get("img_candidates") or []
    st.markdown(f"##### 🖼️ 抽出された商品画像候補（{len(imgs)}枚）")
    if imgs:
        cols = st.columns(min(3, len(imgs)))
        for idx, img_item in enumerate(imgs[:3]):
            with cols[idx]:
                raw_b = _decode_b64_image(img_item.get("thumb_b64", ""))
                if raw_b:
                    st.image(raw_b, use_container_width=True)
                mark = "⭐ 採用候補" if img_item.get("adopted") else f"候補 {idx + 1}"
                st.caption(f"{mark}（{img_item.get('orig_w', 0)}×{img_item.get('orig_h', 0)}px）")
    else:
        st.info("この企画書からは有効な画像候補が抽出されませんでした（PDFやWMFのみ・画像なし等）。")

    # マスク・保護・要確認件数サマリー
    m_logs = rec.get("masked_logs") or []
    r_logs = rec.get("needs_review_logs") or []
    p_logs = rec.get("protected_logs") or []
    sc1, sc2, sc3 = st.columns(3)
    sc1.metric("🔴 原価系マスク件数", f"{len(m_logs)} 件")
    sc2.metric("🟡 要確認数値", f"{len(r_logs)} 件")
    sc3.metric("🟢 保護された一般数値", f"{len(p_logs)} 件")

    t_txt, t_logs, t_ai = st.tabs(["📝 マスク済テキスト全文", "🛡️ マスク・確認ログ", "🤖 AI整理項目（dryrun枠）"])
    with t_txt:
        st.caption("※ 原価・仕入先・粗利・掛率などの機密セルは自動マスク済みの安全テキストです。")
        st.text_area(
            "マスク済抽出テキスト",
            value=rec.get("clean_text", "") or "（テキストなし）",
            height=280,
            label_visibility="collapsed",
            key=f"prop_cat_dlg_txt_{rec.get('proposal_id', '')}",
        )
    with t_logs:
        if m_logs:
            st.markdown("**🔴 自動マスクされた項目（外部送信から完全除外）**")
            st.json(m_logs[:30])
        else:
            st.caption("🔴 自動マスク項目：0件")
        if r_logs:
            st.markdown("**🟡 要確認数値（文脈確認推奨）**")
            st.json(r_logs[:30])
        else:
            st.caption("🟡 要確認数値：0件")
    with t_ai:
        has_ai = bool(rec.get("category") or rec.get("catch_default") or rec.get("features"))
        if not has_ai:
            st.info("現在は `--mode dryrun`（外部AI送信ゼロ）の抽出結果です。マスク精度OKの判断後に `--mode gemini` を実行すると、ここにカテゴリ・上代・販路別キャッチコピー・特徴タグが自動で埋まります。")
        else:
            st.write(f"**カテゴリ**：{rec.get('category', '—')} ／ **上代目安**：{rec.get('msrp', '—')}")
            if rec.get("catch_default"):
                st.write(f"**キャッチコピー**：{rec['catch_default']}")
            if rec.get("features"):
                st.write("**特徴**：" + " / ".join(str(x) for x in rec["features"]))


def render_proposal_catalog_panel(ctx: dict):
    """ダッシュボード内「🔍 企画書AIカタログ（テスト）」画面を描画する。"""
    base_dir = ctx.get("BASE_DIR") or ""
    base_share = ctx.get("BASE_SHARE") or ""
    gdrive_sync_dir = ctx.get("GDRIVE_SYNC_DIR") or ""

    json_path = find_proposal_catalog_json(
        base_dir=base_dir,
        base_share=base_share,
        gdrive_sync_dir=gdrive_sync_dir,
    )
    if not json_path:
        st.warning(
            "テスト用の `proposal_ai_catalog.json` が見つかりませんでした。\n"
            "`_backups/proposal_dryrun_20261228/proposal_ai_catalog.json` を配置して再読込してください。"
        )
        return

    records = load_proposal_catalog_records(json_path)
    st.info(
        f"🧪 **テスト運用中（外部AI送信ゼロ・dryrun抽出）** ｜ "
        f"読込元：`{os.path.relpath(json_path, base_dir) if base_dir else json_path}`（全 **{len(records)}件**）"
    )

    ok_cnt = sum(1 for r in records if r.get("status") == "自動OK")
    warn_cnt = sum(1 for r in records if r.get("status") == "要手動確認")
    img_rec_cnt = sum(1 for r in records if r.get("img_candidates"))
    mask_total = sum(len(r.get("masked_logs") or []) for r in records)

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("📚 登録企画書数", f"{len(records)} 件")
    k2.metric("✅ 自動OK", f"{ok_cnt} 件")
    k3.metric("⚠️ 要手動確認", f"{warn_cnt} 件")
    k4.metric("🖼️ 画像抽出あり", f"{img_rec_cnt} 件", delta=f"原価マスク {mask_total}箇所", delta_color="off")

    f1, f2, f3, f4 = st.columns([2.2, 1.0, 1.1, 0.9], vertical_alignment="bottom")
    with f1:
        q_text = st.text_input(
            "🔍 キーワード横断検索（商品名・ファイル名・仕様テキストをスペースAND検索）",
            placeholder="例：防災 トイレ ／ ライト LED ／ USB",
            key="prop_cat_test_query",
        )
    with f2:
        st_filt = st.selectbox(
            "ステータス",
            ["すべて", "自動OK", "要手動確認"],
            key="prop_cat_test_status",
        )
    with f3:
        sort_m = st.selectbox(
            "並び順",
            ["要手動確認を先頭", "ファイル名順", "画像枚数が多い順"],
            key="prop_cat_test_sort",
        )
    with f4:
        only_img = st.toggle("🖼️ 画像ありのみ", value=False, key="prop_cat_test_only_img")

    filtered = filter_proposal_catalog_records(
        records,
        query=q_text,
        status_filter=st_filt,
        only_with_image=only_img,
        sort_mode=sort_m,
    )
    st.caption(f"表示中：**{len(filtered)} / {len(records)} 件**（カード内の「📄 詳細・画像を見る」から画像3候補とマスク済テキスト全文を確認できます）")

    if not filtered:
        st.warning("条件に一致する企画書がありません。検索ワードや絞り込み条件を変えてお試しください。")
        return

    # 2列ビジュアルカード一覧
    for row_start in range(0, len(filtered), 2):
        row_items = filtered[row_start : row_start + 2]
        cols = st.columns(2, gap="medium")
        for col, rec in zip(cols, row_items):
            with col:
                with st.container(border=True):
                    ic, bc = st.columns([1.0, 1.7], vertical_alignment="top")
                    with ic:
                        p_img = rec.get("primary_img")
                        raw_b = _decode_b64_image(p_img.get("thumb_b64", "")) if p_img else None
                        if raw_b:
                            st.image(raw_b, use_container_width=True)
                        else:
                            st.markdown(
                                '<div style="height:125px; background:#f1f5f9; border:1px dashed #cbd5e1; '
                                'border-radius:8px; display:flex; align-items:center; justify-content:center; '
                                'color:#64748b; font-size:12px; font-weight:700;">画像なし</div>',
                                unsafe_allow_html=True,
                            )
                    with bc:
                        status = rec.get("status", "")
                        b_bg = "#dcfce7" if status == "自動OK" else "#fef3c7"
                        b_fg = "#166534" if status == "自動OK" else "#92400e"
                        img_n = len(rec.get("img_candidates") or [])
                        mask_n = len(rec.get("masked_logs") or [])
                        rev_n = len(rec.get("needs_review_logs") or [])
                        rev_badge = (
                            f'<span style="background:#fef9c3; color:#854d0e; font-size:11px; font-weight:700; '
                            f'padding:1px 7px; border-radius:999px;">🟡 確認{rev_n}</span>'
                            if rev_n else ""
                        )
                        st.markdown(
                            f'<div style="display:flex; gap:6px; flex-wrap:wrap; margin-bottom:4px;">'
                            f'<span style="background:{b_bg}; color:{b_fg}; font-size:11px; font-weight:800; padding:1px 7px; border-radius:999px;">{_html.escape(status)}</span>'
                            f'<span style="background:#eff6ff; color:#1d4ed8; font-size:11px; font-weight:700; padding:1px 7px; border-radius:999px;">🖼️ {img_n}枚</span>'
                            f'<span style="background:#fee2e2; color:#991b1b; font-size:11px; font-weight:700; padding:1px 7px; border-radius:999px;">🔴 マスク{mask_n}</span>'
                            f'{rev_badge}'
                            f'</div>'
                            f'<div style="font-size:15px; font-weight:800; color:#0f172a; line-height:1.35; margin-bottom:4px;">{_html.escape(rec.get("title", ""))}</div>'
                            f'<div style="font-size:11px; color:#64748b; margin-bottom:6px;">📂 {_html.escape(rec.get("folder_hint") or "直下")}</div>',
                            unsafe_allow_html=True,
                        )
                        if rec.get("manual_check_reasons"):
                            st.caption("⚠️ " + " / ".join(rec["manual_check_reasons"][:2]))
                        snippet = " ".join((rec.get("clean_text") or "").split())[:110]
                        if snippet:
                            st.caption(f"📝 {snippet}…")

                    if st.button(
                        "📄 詳細・画像候補・マスク済テキストを見る",
                        key=f"prop_cat_open_{rec.get('proposal_id', row_start)}",
                        use_container_width=True,
                    ):
                        _show_catalog_detail_dialog(rec)
