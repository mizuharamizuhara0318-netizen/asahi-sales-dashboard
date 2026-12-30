# -*- coding: utf-8 -*-
"""
完全無料コンシェルジュ（🧭 3秒ナビ＆AI相談）共通Streamlit UI部品
====================================================================
設計鉄則（Round 4〜5 確定版）：
  1. 3行接続インターフェース：
       bundle = consume_concierge_apply(screen_key)
       report = apply_concierge_bundle_safe(bundle, handlers)
       render_concierge_apply_feedback(report, screen_key)
       render_concierge_bar(screen_key, context_packet, chips, tool_registry)
  2. 1回消費型トリガー（_cng_open_req を pop）＋ dlg_seq 採番でゾンビ再オープン・
     画面跨ぎキー衝突を物理防止。
  3. @st.dialog(width="large") 内部を @st.fragment 化し、2〜3往復遷移は必ず
     st.rerun(scope="fragment")、Apply確定時のみ st.rerun(scope="app") を実行。
  4. iPhone 375px 5鉄則（input 16px、st.dataframe 禁止、最大2列、コピーiframe height=46
     ＋ 標準 st.link_button 横並びで iOS Safari ブロック回避）。
  5. 社外④（partner_portal_app.py）からは絶対に import しないこと。
"""
from __future__ import annotations

import html
import json
import uuid
from datetime import datetime
from typing import Any, Callable

import streamlit as st
import streamlit.components.v1 as components

from core.ai_concierge import (
    ApplyReport,
    ConciergeApplyBundle,
    ConciergeApplyItem,
    ConciergeResponse,
    DraftAction,
    apply_candidate_sku_to_drafts,
    build_gemini_bridge_seed,
    execute_apply_bundle,
    parse_gemini_response,
    route_concierge_turn,
)

# =========================================================================
# Session State キー定数（全アプリ共通）
# =========================================================================
_KEY_OPEN_REQ = "_cng_open_req"
_KEY_DLG_SEQ = "_cng_dlg_seq"
_KEY_SESSIONS = "_cng_sessions"
_KEY_DISMISSED = "_cng_dismissed_warnings"
_KEY_PENDING_APPLY = "_concierge_pending_apply"
_KEY_APPLIED_BUNDLES = "_cng_applied_bundles"
_KEY_APPLIED_DRAFTS = "_cng_applied_drafts"

_TONE_STYLE = {
    "danger": ("#fef2f2", "#fecaca", "#b91c1c"),
    "warn": ("#fffbeb", "#fde68a", "#b45309"),
    "ok": ("#f0fdf4", "#bbf7d0", "#15803d"),
    "info": ("#eff6ff", "#bfdbfe", "#1d4ed8"),
    "neutral": ("#f8fafc", "#e2e8f0", "#334155"),
}


def _esc(val: Any) -> str:
    return html.escape(str(val if val is not None else ""))


def _ensure_state() -> None:
    if _KEY_SESSIONS not in st.session_state:
        st.session_state[_KEY_SESSIONS] = {}
    if _KEY_DISMISSED not in st.session_state:
        st.session_state[_KEY_DISMISSED] = set()
    if _KEY_DLG_SEQ not in st.session_state:
        st.session_state[_KEY_DLG_SEQ] = 0
    if _KEY_APPLIED_BUNDLES not in st.session_state:
        st.session_state[_KEY_APPLIED_BUNDLES] = []
    if _KEY_APPLIED_DRAFTS not in st.session_state:
        st.session_state[_KEY_APPLIED_DRAFTS] = set()


def _inject_concierge_css() -> None:
    if st.session_state.get("_cng_css_injected"):
        return
    st.session_state["_cng_css_injected"] = True
    st.markdown(
        """
        <style>
        /* 🧭 3秒ナビ＆AI相談：スリムバー＆iPhone 375pxズーム防止 */
        .cng-bar-wrap {
            background: linear-gradient(90deg, #f8fafc 0%, #eff6ff 100%);
            border: 1px solid #cbd5e1;
            border-radius: 10px;
            padding: 8px 12px 6px 12px;
            margin: 6px 0 10px 0;
        }
        .cng-bar-title {
            font-size: 12px;
            font-weight: 700;
            color: #1e3a8a;
            margin-bottom: 4px;
            display: flex;
            align-items: center;
            gap: 6px;
        }
        .cng-fact-card {
            border-radius: 10px;
            padding: 10px 12px;
            margin: 6px 0;
            border: 1px solid #e2e8f0;
        }
        .cng-fact-title {
            font-size: 13px;
            font-weight: 700;
            margin-bottom: 6px;
        }
        .cng-metric-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(120px, 1fr));
            gap: 6px;
        }
        .cng-metric-cell {
            background: rgba(255,255,255,0.85);
            border: 1px solid rgba(148,163,184,0.3);
            border-radius: 7px;
            padding: 5px 8px;
        }
        .cng-metric-k { font-size: 11px; color: #64748b; }
        .cng-metric-v { font-size: 14px; font-weight: 700; color: #0f172a; }
        .cng-foot { font-size: 11.5px; color: #475569; margin-top: 6px; }
        .cng-warn-strip {
            border-radius: 8px;
            padding: 7px 10px;
            font-size: 12.5px;
            font-weight: 600;
            margin-bottom: 4px;
        }
        .cng-cand-box {
            display: flex;
            align-items: center;
            gap: 10px;
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
            padding: 6px 8px;
            margin-bottom: 4px;
        }
        .cng-cand-thumb {
            width: 56px;
            height: 56px;
            object-fit: contain;
            background: #ffffff;
            border: 1px solid #e2e8f0;
            border-radius: 6px;
            flex-shrink: 0;
        }
        .cng-cand-icon {
            width: 56px;
            height: 56px;
            display: flex;
            align-items: center;
            justify-content: center;
            background: #f0fdfa;
            border: 1px dashed #0f766e;
            border-radius: 6px;
            font-size: 22px;
            flex-shrink: 0;
        }
        @media (max-width: 640px) {
            [data-testid="stDialog"] input,
            [data-testid="stDialog"] select,
            [data-testid="stDialog"] textarea {
                font-size: 16px !important;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


# =========================================================================
# 1. 親画面側：Apply 受け取り・実行・フィードバック（3行接続用）
# =========================================================================
def consume_concierge_apply(screen_key: str) -> ConciergeApplyBundle | None:
    """自画面宛ての _concierge_pending_apply だけを取り出して消費する。"""
    _ensure_state()
    pending = st.session_state.get(_KEY_PENDING_APPLY)
    if isinstance(pending, ConciergeApplyBundle) and pending.screen_key == screen_key:
        st.session_state.pop(_KEY_PENDING_APPLY, None)
        return pending
    return None


def apply_concierge_bundle_safe(
    bundle: ConciergeApplyBundle | None,
    handlers: dict[str, Callable[[ConciergeApplyItem], None]],
) -> ApplyReport | None:
    """冪等ガード＋部分失敗分離付きで Apply を一括実行する。"""
    if bundle is None:
        return None
    _ensure_state()
    return execute_apply_bundle(
        bundle=bundle,
        handlers=handlers,
        applied_bundle_ids=st.session_state[_KEY_APPLIED_BUNDLES],
        applied_draft_ids=st.session_state[_KEY_APPLIED_DRAFTS],
    )


def render_concierge_apply_feedback(
    report: ApplyReport | None,
    screen_key: str,
    context_packet: dict[str, Any] | None = None,
) -> None:
    """Apply結果をトースト（全成功）または部分失敗リカバリ警告で通知する。"""
    if report is None or report.skipped_duplicate:
        return
    if not report.failed_items:
        if report.applied_items:
            st.toast(f"✅ 3秒ナビから {len(report.applied_items)}件を反映しました", icon="✅")
        return

    ok_cnt = len(report.applied_items)
    fail_cnt = len(report.failed_items)
    reasons = " / ".join(f"{f.item.action_type}: {f.error_reason}" for f in report.failed_items)
    st.warning(f"⚠️ {ok_cnt}件反映済・**{fail_cnt}件が未反映**です（理由：{reasons}）")
    if st.button(
        f"🔄 失敗した{fail_cnt}件だけ修正してやり直す",
        key=f"cng_retry_failed_{screen_key}_{report.bundle_id}",
        type="primary",
    ):
        retry_drafts = [
            DraftAction(
                draft_id=f.item.draft_id,
                action_type=f.item.action_type,
                target_app=f.item.target_app,
                title=f"🔄 再修正：{f.item.action_type}",
                fields=dict(f.item.fields),
                missing_fields=[],
                checked_default=True,
                note=f"前回エラー：{f.error_reason}",
            )
            for f in report.failed_items
        ]
        st.session_state[_KEY_OPEN_REQ] = {
            "screen_key": screen_key,
            "retry_drafts": retry_drafts,
            "retry_bundle_id": report.bundle_id,
            "context": context_packet or {},
        }
        st.rerun()


# =========================================================================
# 2. ダイアログ内描画パーツ（FactCard / コピーボタン / Draft編集 / Bridge）
# =========================================================================
def _render_fact_cards(cards: list[Any]) -> None:
    for fc in cards:
        bg, bd, fg = _TONE_STYLE.get(getattr(fc, "tone", "neutral"), _TONE_STYLE["neutral"])
        cells = "".join(
            f"<div class='cng-metric-cell'><div class='cng-metric-k'>{_esc(k)}</div>"
            f"<div class='cng-metric-v'>{_esc(v)}</div></div>"
            for k, v in getattr(fc, "metrics", [])
        )
        foot = f"<div class='cng-foot'>{_esc(fc.footnote)}</div>" if getattr(fc, "footnote", "") else ""
        st.markdown(
            f"<div class='cng-fact-card' style='background:{bg};border-color:{bd};'>"
            f"<div class='cng-fact-title' style='color:{fg};'>{_esc(fc.title)}</div>"
            f"<div class='cng-metric-grid'>{cells}</div>{foot}</div>",
            unsafe_allow_html=True,
        )


def _render_copy_button(text_to_copy: str, label: str = "📋 ① 安全プロンプトをコピー", btn_id: str = "cng_cp") -> None:
    payload_js = json.dumps(text_to_copy, ensure_ascii=False)
    safe_label = _esc(label)
    safe_id = _esc(btn_id)
    components.html(
        f"""
        <div style="margin:0;padding:0;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;">
          <button id="{safe_id}" style="
            width:100%;height:38px;border:none;border-radius:8px;cursor:pointer;
            background:#0f766e;color:#ffffff;font-weight:700;font-size:13.5px;
            box-shadow:0 1px 2px rgba(15,23,42,0.12);transition:background 0.15s;
          ">{safe_label}</button>
        </div>
        <script>
        (function() {{
          const btn = document.getElementById("{safe_id}");
          const txt = {payload_js};
          btn.addEventListener("click", async function() {{
            try {{
              await navigator.clipboard.writeText(txt);
            }} catch (e) {{
              const ta = document.createElement("textarea");
              ta.value = txt;
              document.body.appendChild(ta);
              ta.select();
              document.execCommand("copy");
              document.body.removeChild(ta);
            }}
            btn.textContent = "✅ コピー完了！右のGeminiへ貼付";
            btn.style.background = "#15803d";
            setTimeout(function() {{
              btn.textContent = "{safe_label}";
              btn.style.background = "#0f766e";
            }}, 2600);
          }});
        }})();
        </script>
        """,
        height=46,
    )


def _render_warnings_strip(resp: ConciergeResponse, key_prefix: str) -> None:
    if not resp.warnings:
        return
    for w in resp.warnings:
        bg, bd, fg = _TONE_STYLE.get(w.tone, _TONE_STYLE["warn"])
        c_msg, c_btn = st.columns([6.5, 1.3], vertical_alignment="center")
        c_msg.markdown(
            f"<div class='cng-warn-strip' style='background:{bg};border:1px solid {bd};color:{fg};'>"
            f"{_esc(w.message)}</div>",
            unsafe_allow_html=True,
        )
        if c_btn.button("✕ 隠す", key=f"{key_prefix}_snz_{w.warning_id}", use_container_width=True):
            st.session_state[_KEY_DISMISSED].add((w.warning_type, w.target_id))
            resp.warnings = [x for x in resp.warnings if x.warning_id != w.warning_id]
            st.rerun(scope="fragment")
    if resp.overflow_warnings:
        with st.expander(f"その他の注意点（あと {len(resp.overflow_warnings)}件）", expanded=False):
            for ow in resp.overflow_warnings:
                st.caption(ow.message)


def _render_draft_actions_panel(
    resp: ConciergeResponse,
    screen_key: str,
    key_prefix: str,
    retry_bundle_id: str | None = None,
) -> None:
    if not resp.draft_actions:
        return

    st.markdown("##### 📝 反映プレビュー（確認・修正して元画面へ反映）")
    selected_items: list[ConciergeApplyItem] = []
    unresolved_reasons: list[str] = []

    for idx, drf in enumerate(resp.draft_actions):
        dkey = f"{key_prefix}_drf_{idx}_{drf.draft_id}"
        with st.container(border=True):
            hdr_l, hdr_r = st.columns([3.5, 1.5], vertical_alignment="center")
            is_checked = hdr_l.checkbox(
                f"**{drf.title}**",
                value=bool(drf.checked_default),
                key=f"{dkey}_chk",
            )
            if drf.note:
                hdr_r.caption(f"💡 {drf.note}")

            edited = dict(drf.fields)
            # 最大2列で主要フィールドを編集可能にする
            if drf.action_type == "reserve_stock":
                c1, c2 = st.columns(2)
                cust_lbl = "得意先 🔴必須" if "customer" in drf.missing_fields else "得意先"
                sku_lbl = "品番(SKU) 🔴必須" if "sku" in drf.missing_fields else "品番(SKU)"
                edited["customer"] = c1.text_input(cust_lbl, value=str(edited.get("customer") or ""), key=f"{dkey}_cust")
                edited["sku"] = c2.text_input(sku_lbl, value=str(edited.get("sku") or ""), key=f"{dkey}_sku")
                c3, c4 = st.columns(2)
                qty_lbl = "数量(個) 🔴必須" if "qty" in drf.missing_fields else "数量(個)"
                cur_q = int(edited.get("qty") or 0)
                edited["qty"] = int(c3.number_input(qty_lbl, min_value=0, step=1, value=cur_q, key=f"{dkey}_qty"))
                dt_lbl = "発送・確保日 🔴必須" if "ship_date" in drf.missing_fields else "発送・確保日(YYYY-MM-DD)"
                edited["ship_date"] = c4.text_input(dt_lbl, value=str(edited.get("ship_date") or ""), key=f"{dkey}_dt")
                if edited.get("qty_conv_note"):
                    st.caption(f"🔢 自動換算：{edited['qty_conv_note']}")
                if edited.get("date_note"):
                    st.caption(str(edited["date_note"]))
                if is_checked:
                    if not str(edited["customer"]).strip():
                        unresolved_reasons.append(f"{drf.title}: 得意先")
                    if not str(edited["sku"]).strip():
                        unresolved_reasons.append(f"{drf.title}: 品番")
                    if int(edited["qty"]) <= 0:
                        unresolved_reasons.append(f"{drf.title}: 数量")
                    if not str(edited["ship_date"]).strip():
                        unresolved_reasons.append(f"{drf.title}: 発送日")

            elif drf.action_type == "add_deadline":
                c1, c2 = st.columns(2)
                edited["due_date"] = c1.text_input(
                    "提出締切(YYYY-MM-DD) 🔴必須" if "due_date" in drf.missing_fields else "提出締切(YYYY-MM-DD)",
                    value=str(edited.get("due_date") or ""),
                    key=f"{dkey}_due",
                )
                edited["qty"] = int(
                    c2.number_input(
                        "想定数量(個) 🔴必須" if "qty" in drf.missing_fields else "想定数量(個)",
                        min_value=0,
                        step=100,
                        value=int(edited.get("qty") or 0),
                        key=f"{dkey}_dqty",
                    )
                )
                # 価格候補の1タップ入替チップ
                alt_prices = drf.alt_choices.get("target_price") or []
                if len(alt_prices) >= 2:
                    cur_tp = edited.get("target_price")
                    alt_other = next((p for p in alt_prices if p != cur_tp), alt_prices[0])
                    if st.button(f"💴 目標価格 ¥{cur_tp:,} 採用中 ｜ ¥{alt_other:,} へ切替", key=f"{dkey}_swap_tp"):
                        drf.fields["target_price"] = alt_other
                        st.rerun(scope="fragment")
                edited["note"] = st.text_input("締切メモ", value=str(edited.get("note") or ""), key=f"{dkey}_dnote")
                if edited.get("date_note"):
                    st.caption(str(edited["date_note"]))
                if is_checked and not str(edited["due_date"]).strip():
                    unresolved_reasons.append(f"{drf.title}: 提出締切日")

            elif drf.action_type == "add_tip":
                edited["tip_text"] = st.text_area("3秒ワザ内容", value=str(edited.get("tip_text") or ""), height=70, key=f"{dkey}_tip")
                if is_checked and not str(edited["tip_text"]).strip():
                    unresolved_reasons.append(f"{drf.title}: ワザ本文")

            elif drf.action_type == "update_bom":
                st.caption(f"⚡ 適用内容：{edited.get('summary', 'BOM構成の最適化を適用します')}")

            elif drf.action_type == "log_lost":
                edited["memo"] = st.text_input("見送りメモ", value=str(edited.get("memo") or ""), key=f"{dkey}_lmemo")

            else:
                # check_evidence / save_my_idea / set_recommend_reason 等
                edited["memo"] = st.text_input(
                    "メモ・対象内容",
                    value=str(edited.get("query_clause") or edited.get("memo") or edited.get("text") or ""),
                    key=f"{dkey}_gen",
                )

            if is_checked:
                selected_items.append(
                    ConciergeApplyItem(
                        draft_id=drf.draft_id,
                        action_type=drf.action_type,
                        target_app=drf.target_app,
                        fields=edited,
                    )
                )

    if unresolved_reasons:
        st.error("🔴 必須項目の未入力があります：" + " ／ ".join(unresolved_reasons))

    can_apply = (len(selected_items) > 0) and (len(unresolved_reasons) == 0)
    if st.button(
        f"✅ 選択した {len(selected_items)}件 を元画面へ反映",
        key=f"{key_prefix}_apply_btn",
        type="primary",
        use_container_width=True,
        disabled=not can_apply,
    ):
        st.session_state[_KEY_PENDING_APPLY] = ConciergeApplyBundle(
            bundle_id=retry_bundle_id or f"bnd_{uuid.uuid4().hex[:10]}",
            screen_key=screen_key,
            created_at=datetime.now().isoformat(timespec="seconds"),
            items=selected_items,
        )
        # Apply確定時のみ親画面ごとリランしてダイアログを閉じる
        st.rerun(scope="app")


def _render_gemini_bridge_panel(
    resp: ConciergeResponse,
    context_packet: dict[str, Any],
    screen_key: str,
    key_prefix: str,
) -> None:
    if resp.nda_blocked:
        st.error("🔒 NDA／社内秘厳格案件のため、無料Gemini Web連携は物理ロックされています。")
        return
    seed = resp.bridge_seed
    if seed is None:
        return

    st.markdown(f"##### {seed.title or '✨ 無料Gemini Web 安全往復ブリッジ（月額0円）'}")
    extra_key = f"{key_prefix}_br_extra"
    extra_note = st.text_input(
        "追加したい条件・背景（社名や原価は自動チェックします）",
        value="",
        placeholder="例：少し柔らかいトーンで／防災月間の提案向けに",
        key=extra_key,
    )
    if extra_note.strip():
        _, refreshed = build_gemini_bridge_seed(seed.mode, context_packet, user_extra_note=extra_note)
        if refreshed is not None:
            seed = refreshed

    if seed.blocked_reasons:
        st.error(
            "🚫 **社外秘・個人情報ワードを検知したためコピーをブロックしました**："
            + "・".join(seed.blocked_reasons)
            + "（上の追加欄から削除すると解除されます）"
        )
    else:
        with st.expander("🔍 送信される安全プロンプトを確認（社外秘ゼロ・仮名化済）", expanded=False):
            st.code(seed.masked_prompt, language="text")

        b1, b2 = st.columns(2, vertical_alignment="center")
        with b1:
            _render_copy_button(seed.masked_prompt, label="📋 ① 安全プロンプトをコピー", btn_id=f"{key_prefix}_cpbtn")
        with b2:
            st.link_button("✨ ② Geminiを開く", "https://gemini.google.com/app", use_container_width=True)

    # 返答貼り戻し＆自動復元（任意）
    st.caption("👇 Geminiの返答を丸ごと貼り付けると `{{CLIENT_A}}` 等を自動で社名・担当名へ復元します（任意）")
    pasted = st.text_area(
        "Geminiの返答を貼り戻し",
        value="",
        height=110,
        placeholder="Geminiの返答をそのままペーストしてください（形式が崩れても自動で拾います）",
        key=f"{key_prefix}_br_paste",
        label_visibility="collapsed",
    )
    if st.button("📥 ③ 返答を復元してプレビュー", key=f"{key_prefix}_br_restore", use_container_width=True):
        parsed = parse_gemini_response(pasted, seed.mode, seed.mask_map)
        st.session_state[f"{key_prefix}_br_parsed"] = parsed
        st.rerun(scope="fragment")

    parsed_res = st.session_state.get(f"{key_prefix}_br_parsed")
    if parsed_res and parsed_res.get("items"):
        st.success(f"✅ 自動復元完了（解析段階：Stage {parsed_res['parse_stage']}）")
        for i_idx, item in enumerate(parsed_res["items"]):
            with st.container(border=True):
                if seed.mode == "client_email":
                    st.markdown(f"**件名：{item.get('subject', '')}**")
                    full_mail = f"件名: {item.get('subject', '')}\n\n{item.get('body', '')}"
                    st.code(full_mail, language="text")
                elif seed.mode == "copywriting":
                    st.markdown(f"**案{i_idx + 1}：** {item.get('copy', '')}")
                else:
                    st.markdown(f"**{item.get('title', f'案{i_idx + 1}')}** `[{item.get('channel', '')}]`")
                    if item.get("catch"):
                        st.caption(f"キャッチ：{item['catch']}")
                    st.text(item.get("body", ""))


# =========================================================================
# 3. @st.dialog ＋ @st.fragment メイン対話画面（2〜3往復高速リラン）
# =========================================================================
@st.fragment
def _render_concierge_dialog_body(
    screen_key: str,
    dlg_seq: int,
    context_packet: dict[str, Any],
    tool_registry: dict[str, Callable[..., Any]],
    retry_bundle_id: str | None = None,
) -> None:
    _ensure_state()
    sessions: dict[str, list[dict[str, Any]]] = st.session_state[_KEY_SESSIONS]
    history: list[dict[str, Any]] = sessions.setdefault(screen_key, [])

    # 上部ツールバー（リセット）
    top_l, top_r = st.columns([4.2, 1.3], vertical_alignment="center")
    top_l.caption(f"🟢 月額0円・社内データ確定照会 ＋ 安全Gemini往復（画面：`{screen_key}`）")
    if top_r.button("🧹 リセット", key=f"cng_{screen_key}_{dlg_seq}_reset", use_container_width=True):
        sessions[screen_key] = []
        st.rerun(scope="fragment")

    if not history:
        st.info("下の入力欄に『品番』『雑メモ（LINE文）』『相談したいこと』を入力して送信してください。")

    # 会話ターン表示（過去ターンは折りたたみ、最新ターンのみ展開）
    for t_idx, turn in enumerate(history):
        is_latest = (t_idx == len(history) - 1)
        resp: ConciergeResponse = turn["response"]
        u_label = turn.get("user_label", "照会")
        kp = f"cng_{screen_key}_{dlg_seq}_{t_idx}"

        if not is_latest:
            with st.expander(f"💬 {t_idx + 1}ターン目：{u_label}", expanded=False):
                st.markdown(resp.answer_md)
                _render_fact_cards(resp.fact_cards)
            continue

        # 最新ターン（展開）
        st.markdown(f"**▶ {u_label}**")
        _render_warnings_strip(resp, kp)
        st.markdown(resp.answer_md)
        _render_fact_cards(resp.fact_cards)

        # 曖昧候補カード（最大2列・56pxサムネ）
        if resp.disambiguation:
            st.markdown("##### 🔍 該当する商品を選んでください（1タップで数量も自動換算）")
            cols = st.columns(2)
            for c_idx, cand in enumerate(resp.disambiguation[:4]):
                with cols[c_idx % 2]:
                    thumb_html = (
                        f"<img class='cng-cand-thumb' src='data:image/jpeg;base64,{cand.thumb_b64}'/>"
                        if cand.thumb_b64
                        else "<div class='cng-cand-icon'>📦</div>"
                    )
                    st.markdown(
                        f"<div class='cng-cand-box'>{thumb_html}"
                        f"<div style='min-width:0;'><div style='font-size:12.5px;font-weight:700;color:#0f172a;'>{_esc(cand.label)}</div>"
                        f"<div style='font-size:11px;color:#64748b;'>{_esc(cand.item_id)} ／ {_esc(cand.sub_label)}</div></div></div>",
                        unsafe_allow_html=True,
                    )
                    if st.button(f"これを選ぶ（{cand.item_id}）", key=f"{kp}_cand_{c_idx}", use_container_width=True):
                        cq = int(cand.meta.get("case_qty", 0) or 0)
                        if resp.draft_actions:
                            resp.draft_actions = apply_candidate_sku_to_drafts(
                                resp.draft_actions, sku=cand.item_id, item_name=cand.label, case_qty=cq
                            )
                            resp.disambiguation = []
                            resp.answer_md = f"✅ **{cand.label}（{cand.item_id}）** を選択しました。下の反映カードを確認してください。"
                        elif "lookup_stock" in tool_registry:
                            next_resp = route_concierge_turn(
                                screen_key=screen_key,
                                user_text="",
                                context_packet=context_packet,
                                tool_registry=tool_registry,
                                chip_action_id="lookup_stock_sku",
                                chip_params={"sku": cand.item_id},
                                dismissed_warnings=st.session_state[_KEY_DISMISSED],
                            )
                            history.append({"user_label": f"候補選択：{cand.item_id}", "response": next_resp})
                        st.rerun(scope="fragment")

        # 仮登録カード（DraftActions）
        _render_draft_actions_panel(resp, screen_key, kp, retry_bundle_id=retry_bundle_id)

        # 次の一手チップ（最大3個・構造化確定遷移）
        if resp.next_chips:
            st.markdown("##### 👉 次の一手（1タップで続行）")
            nc_cols = st.columns(min(3, len(resp.next_chips)))
            for n_idx, ch in enumerate(resp.next_chips[:3]):
                if nc_cols[n_idx].button(ch.label, key=f"{kp}_nc_{n_idx}", use_container_width=True):
                    next_resp = route_concierge_turn(
                        screen_key=screen_key,
                        user_text="",
                        context_packet=context_packet,
                        tool_registry=tool_registry,
                        chip_action_id=ch.action_id,
                        chip_params=ch.params,
                        dismissed_warnings=st.session_state[_KEY_DISMISSED],
                    )
                    history.append({"user_label": ch.label, "response": next_resp})
                    st.rerun(scope="fragment")

        # 無料Gemini Web往復ブリッジ
        _render_gemini_bridge_panel(resp, context_packet, screen_key, kp)

    st.divider()
    # 自由入力フォーム（ダイアログ内で確実に動くフォーム）
    with st.form(key=f"cng_{screen_key}_{dlg_seq}_{len(history)}_form", clear_on_submit=True):
        f_in, f_btn = st.columns([4.6, 1.2], vertical_alignment="bottom")
        q_txt = f_in.text_input(
            "雑メモ・LINE文・品番・相談を入力",
            placeholder="例：来週金曜に〇〇生協へABO-3410を50個確保しといて",
            key=f"cng_{screen_key}_{dlg_seq}_{len(history)}_q",
        )
        submitted = f_btn.form_submit_button("送信", type="primary", use_container_width=True)
        if submitted and q_txt.strip():
            next_resp = route_concierge_turn(
                screen_key=screen_key,
                user_text=q_txt.strip(),
                context_packet=context_packet,
                tool_registry=tool_registry,
                dismissed_warnings=st.session_state[_KEY_DISMISSED],
            )
            history.append({"user_label": q_txt.strip()[:36], "response": next_resp})
            st.rerun(scope="fragment")


@st.dialog("🧭 3秒ナビ＆AI相談", width="large")
def _open_concierge_dialog(
    screen_key: str,
    dlg_seq: int,
    context_packet: dict[str, Any],
    tool_registry: dict[str, Callable[..., Any]],
    retry_bundle_id: str | None = None,
) -> None:
    _render_concierge_dialog_body(
        screen_key=screen_key,
        dlg_seq=dlg_seq,
        context_packet=context_packet,
        tool_registry=tool_registry,
        retry_bundle_id=retry_bundle_id,
    )


# =========================================================================
# 4. 親画面へ差し込むコンシェルジュバー（3行接続の3行目）
# =========================================================================
def render_concierge_bar(
    screen_key: str,
    context_packet: dict[str, Any],
    chips: list[dict[str, Any]],
    tool_registry: dict[str, Callable[..., Any]] | None = None,
    header_label: str = "🧭 3秒ナビ＆AI相談（月額0円・今開いている画面と連動）",
) -> None:
    """
    業務画面へ横並びチップ（最大3個）＋ 🧭 3秒ナビ ボタンを配置する。
    チップまたはボタンを押すと1回消費トリガーで @st.dialog を開く。
    """
    _ensure_state()
    _inject_concierge_css()
    tools = tool_registry or {}
    show_chips = chips[:3]

    with st.container(border=True):
        st.markdown(f"<div class='cng-bar-title'>{_esc(header_label)}</div>", unsafe_allow_html=True)
        weights = [1.45] * len(show_chips) + [1.05]
        cols = st.columns(weights, gap="small")
        for i, ch in enumerate(show_chips):
            if cols[i].button(
                str(ch["label"]),
                key=f"cng_bar_{screen_key}_{i}_{ch.get('action_id', i)}",
                use_container_width=True,
            ):
                st.session_state[_KEY_OPEN_REQ] = {
                    "screen_key": screen_key,
                    "seed_chip": ch,
                    "context": context_packet,
                }
                st.rerun()

        if cols[-1].button("🧭 3秒ナビを開く", key=f"cng_bar_open_{screen_key}", type="primary", use_container_width=True):
            st.session_state[_KEY_OPEN_REQ] = {
                "screen_key": screen_key,
                "seed_chip": None,
                "context": context_packet,
            }
            st.rerun()

    # 1回消費型トリガー（他画面のトリガーは触らない）
    req = st.session_state.get(_KEY_OPEN_REQ)
    if isinstance(req, dict) and req.get("screen_key") == screen_key:
        st.session_state.pop(_KEY_OPEN_REQ, None)
        st.session_state[_KEY_DLG_SEQ] = int(st.session_state.get(_KEY_DLG_SEQ, 0)) + 1
        dlg_seq = int(st.session_state[_KEY_DLG_SEQ])
        sessions: dict[str, list[dict[str, Any]]] = st.session_state[_KEY_SESSIONS]
        history = sessions.setdefault(screen_key, [])

        retry_bundle_id = None
        if req.get("retry_drafts"):
            retry_bundle_id = req.get("retry_bundle_id")
            history.append({
                "user_label": "🔄 未反映分の再修正",
                "response": ConciergeResponse(
                    intent_id="retry_failed",
                    handled_by="apply_recovery",
                    confidence="high",
                    answer_md="⚠️ 未反映だった項目だけを取り出しました。内容を修正して再度反映してください（成功済の項目は2重登録されません）。",
                    draft_actions=list(req["retry_drafts"]),
                ),
            })
        elif req.get("seed_chip"):
            sc = req["seed_chip"]
            resp = route_concierge_turn(
                screen_key=screen_key,
                user_text=str(sc.get("user_text", "")),
                context_packet=context_packet,
                tool_registry=tools,
                chip_action_id=str(sc.get("action_id", "")),
                chip_params=dict(sc.get("params", {})),
                dismissed_warnings=st.session_state[_KEY_DISMISSED],
            )
            history.append({"user_label": str(sc["label"]), "response": resp})
        elif req.get("seed_text"):
            txt = str(req["seed_text"])
            resp = route_concierge_turn(
                screen_key=screen_key,
                user_text=txt,
                context_packet=context_packet,
                tool_registry=tools,
                dismissed_warnings=st.session_state[_KEY_DISMISSED],
            )
            history.append({"user_label": txt[:36], "response": resp})

        _open_concierge_dialog(
            screen_key=screen_key,
            dlg_seq=dlg_seq,
            context_packet=context_packet,
            tool_registry=tools,
            retry_bundle_id=retry_bundle_id,
        )


def render_concierge_home(
    screen_key: str,
    context_packet: dict[str, Any],
    tool_registry: dict[str, Callable[..., Any]] | None = None,
    chips: list[dict[str, Any]] | None = None,
    header_label: str = "🧭 3秒ナビ＆AI相談（月額0円・今開いている画面と連動）",
) -> None:
    """総合玄関用の4大目的メニュー入口（誰でも迷わず押せるホームUI）。"""
    _ensure_state()
    _inject_concierge_css()
    c1, c2, c3, c4 = st.columns(4, gap="small")
    cards = [
        (c1, "📝 雑メモ8割先入れ", "LINE文・商談メモから確保/締切/ワザを自動仕分け", {"label": "📝 雑メモから一発登録", "action_id": "memo_intake_prompt"}),
        (c2, "🔍 3秒即答・検索", "品番・曖昧語から在庫・確保・代替品を即確認", {"label": "🔍 品番・得意先を3秒確認", "action_id": "memo_intake_prompt"}),
        (c3, "🛡️ OEM・提案の壁打ち", "原価・納期改善やバイヤー想定ツッコミを即確認", {"label": "🛡️ バイヤー予想ツッコミ3選", "action_id": "buyer_pushback_3"}),
        (c4, "✨ 無料Gemini安全往復", "社外秘マスク済で企画3案・柔らかメール作成", {"label": "✉️ 柔らかメールを作る(AI)", "action_id": "open_bridge_email"}),
    ]
    for col, title, desc, chip in cards:
        with col:
            with st.container(border=True):
                st.markdown(f"**{title}**")
                st.caption(desc)
                if st.button("開く", key=f"cng_home_{screen_key}_{title}", use_container_width=True):
                    st.session_state[_KEY_OPEN_REQ] = {"screen_key": screen_key, "seed_chip": chip, "context": context_packet}
                    st.rerun()
    render_concierge_bar(
        screen_key,
        context_packet,
        chips or [],
        tool_registry=tool_registry,
        header_label=header_label,
    )
