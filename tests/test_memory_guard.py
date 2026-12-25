# -*- coding: utf-8 -*-
"""
安定性・省メモリ基盤ヘルパー（core/memory_guard.py）
100%ダミーデータ専用 自動テスト（実データ・認証情報不使用）
"""
import unittest
import pandas as pd

from core.memory_guard import (
    cleanup_transient_session_state,
    intern_sales_df_strings,
    trim_ai_history_for_memory,
)


class TestMemoryGuard(unittest.TestCase):
    def test_intern_sales_df_strings_shares_identity_without_mutating_values(self):
        # 同じ文字列を別オブジェクトとして生成
        s1 = "".join(["ダミー", "商事"])
        s2 = "".join(["ダミー", "商事"])
        self.assertIsNot(s1, s2)
        df = pd.DataFrame({
            "得意先名": pd.Series([s1, s2], dtype=object),
            "商品コード": pd.Series(["".join(["DMY", "-01"]), "".join(["DMY", "-01"])], dtype=object),
            "金額": [1000, 2000],
        })
        out = intern_sales_df_strings(df)
        self.assertEqual(list(out["得意先名"]), ["ダミー商事", "ダミー商事"])
        self.assertIs(out["得意先名"].iloc[0], out["得意先名"].iloc[1])
        self.assertIs(out["商品コード"].iloc[0], out["商品コード"].iloc[1])
        self.assertEqual(list(out["金額"]), [1000, 2000])

    def test_trim_ai_history_for_memory(self):
        big_md = "A" * 5000
        hist = [
            {"query": f"q{i}", "parsed": {}, "result": {"title": f"t{i}", "notebook_md": big_md}, "ts": f"10:0{i}"}
            for i in range(7)
        ]
        trimmed = trim_ai_history_for_memory(hist, max_items=5, keep_full_recent=2)
        self.assertEqual(len(trimmed), 5)
        self.assertEqual([h["query"] for h in trimmed], ["q2", "q3", "q4", "q5", "q6"])
        # 古い3件はトリミング、直近2件は全文保持
        self.assertLess(len(trimmed[0]["result"]["notebook_md"]), 2200)
        self.assertEqual(len(trimmed[-1]["result"]["notebook_md"]), 5000)
        self.assertEqual(len(trimmed[-2]["result"]["notebook_md"]), 5000)

    def test_cleanup_transient_session_state(self):
        st_map = {
            "_ai_dl_bytes_cache": {"xlsx": b"123"},
            "_ana_nb_md_text": "# huge",
            "_admin_backup_ready": True,
            "auth_role": "staff",
            "ana_sel_cust_box": "ダミー商事",
        }
        # 同一画面では解放しない
        self.assertEqual(cleanup_transient_session_state(st_map, "A", "A"), [])
        self.assertIn("_ai_dl_bytes_cache", st_map)

        # 画面切替時のみ一時キャッシュを解放し、認証・フィルタ状態は保持
        removed = cleanup_transient_session_state(st_map, "A", "B")
        self.assertEqual(set(removed), {"_ai_dl_bytes_cache", "_ana_nb_md_text", "_admin_backup_ready"})
        self.assertNotIn("_ai_dl_bytes_cache", st_map)
        self.assertEqual(st_map["auth_role"], "staff")
        self.assertEqual(st_map["ana_sel_cust_box"], "ダミー商事")


if __name__ == "__main__":
    unittest.main()
