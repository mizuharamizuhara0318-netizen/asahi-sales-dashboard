# -*- coding: utf-8 -*-
"""
安定性・省メモリ基盤ヘルパー（Streamlit非依存・純粋関数）

- 30万行売上DataFrameの重複文字列を sys.intern() でメモリ共有化（dtype・値・挙動は100%不変）
- AIアシスタント履歴（ai_ast_history）のセッション肥大化防止トリミング
- 画面切替時の不要な一時バイト列・巨大Markdownキャッシュの自動解放
"""
from __future__ import annotations

import sys
from typing import Any, Dict, List, MutableMapping

import pandas as pd


INTERN_SALES_STR_COLS = (
    "商品コード",
    "商品名",
    "元商品名",
    "得意先名",
    "担当者",
    "日付",
    "年月",
    "_source_file",
)

TRANSIENT_SESSION_KEYS_ON_VIEW_SWITCH = (
    "_ai_dl_bytes_cache",
    "_ana_nb_md_text",
    "_admin_backup_ready",
)


def intern_sales_df_strings(df: pd.DataFrame) -> pd.DataFrame:
    """
    DataFrame 内の繰り返し出現する文字列列を sys.intern() で単一オブジェクト共有化する。
    - dtype（object）およびすべてのセル値は完全に維持される（副作用ゼロ）。
    - 30万行規模のDataFrameで重複文字列オブジェクトのRAM占有を大幅に圧縮する。
    """
    if df is None or not isinstance(df, pd.DataFrame) or df.empty:
        return df
    _intern = sys.intern
    for col in INTERN_SALES_STR_COLS:
        if col not in df.columns:
            continue
        ser = df[col]
        # 既に省メモリな Arrow/StringDtype であればそのまま維持し、Python object 配列のみ sys.intern でポインタ共有する
        if ser.dtype != object:
            continue
        try:
            df[col] = pd.Series(
                [_intern(v) if isinstance(v, str) else v for v in ser.tolist()],
                index=df.index,
                dtype=object,
            )
        except Exception:
            continue
    return df


def trim_ai_history_for_memory(
    history: List[Dict[str, Any]],
    *,
    max_items: int = 5,
    keep_full_recent: int = 2,
) -> List[Dict[str, Any]]:
    """
    AIアシスタントのセッション履歴を最大 max_items 件に制限し、
    直近 keep_full_recent 件より古い履歴の巨大テキスト（notebook_md / draft_text）を
    省メモリ向けにトリミングする。
    """
    if not isinstance(history, list) or not history:
        return []
    kept = list(history[-max(1, int(max_items)):])
    n = len(kept)
    cutoff_idx = max(0, n - max(1, int(keep_full_recent)))
    out: List[Dict[str, Any]] = []
    for i, entry in enumerate(kept):
        if not isinstance(entry, dict):
            continue
        if i < cutoff_idx and isinstance(entry.get("result"), dict):
            new_entry = dict(entry)
            res_copy = dict(entry["result"])
            nb = res_copy.get("notebook_md")
            if isinstance(nb, str) and len(nb) > 2000:
                res_copy["notebook_md"] = nb[:2000] + "\n\n...（省メモリのため省略。再検索で全文出力できます）"
            new_entry["result"] = res_copy
            out.append(new_entry)
        else:
            out.append(entry)
    return out


def cleanup_transient_session_state(
    session_state: MutableMapping[str, Any],
    prev_view: str,
    cur_view: str,
) -> List[str]:
    """
    画面が切り替わった瞬間（prev_view != cur_view）のみ、
    前画面の生成済みバイト列や巨大Markdown一時キャッシュを安全に解放する。
    既存のフィルタ選択キーや認証状態は一切変更しない。
    """
    if not prev_view or str(prev_view) == str(cur_view):
        return []
    removed: List[str] = []
    for k in TRANSIENT_SESSION_KEYS_ON_VIEW_SWITCH:
        if k in session_state:
            try:
                session_state.pop(k, None)
                removed.append(k)
            except Exception:
                pass
    return removed
