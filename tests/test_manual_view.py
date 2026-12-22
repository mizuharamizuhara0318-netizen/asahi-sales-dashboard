# -*- coding: utf-8 -*-
"""views/manual_view.py の自動テスト（ダミーデータ＋マニュアルファイル存在検証）"""

import os
import tempfile
import unittest

from views.manual_view import (
    ALL_SCREEN_GUIDE,
    CHANGELOG_ENTRIES,
    MANUAL_HTML_FILENAME,
    MANUAL_MD_FILENAME,
    MANUAL_UPDATED_AT,
    MANUAL_VERSION,
    MANUAL_VIEW_NAME,
    build_manual_version_badge_text,
    filter_changelog_entries,
    filter_screen_guide_rows,
    inject_version_into_manual_html,
    load_manual_text_file,
)


class TestManualView(unittest.TestCase):
    def test_version_badge_text(self):
        self.assertEqual(build_manual_version_badge_text("v3.1", "2026-12-16"), "v3.1（更新: 2026-12-16）")
        self.assertEqual(build_manual_version_badge_text("v3.2", ""), "v3.2")
        self.assertTrue(MANUAL_VIEW_NAME.startswith("📖"))

    def test_inject_version_into_html(self):
        sample_html = (
            '<div class="hero-badges">\n'
            '      <span class="badge">📅 最終更新：2026年12月01日</span>\n'
            '</div>\n'
            '<footer>操作マニュアル｜最終更新 2026-12-01</footer>'
        )
        out = inject_version_into_manual_html(sample_html, "v3.2", "2027-01-15")
        self.assertIn("🏷️ バージョン：v3.2", out)
        self.assertIn("最終更新：2027年1月15日", out)
        self.assertIn("最終更新 2027-01-15（v3.2）", out)
        # 2回適用してもバージョンバッジが重複しないこと
        out2 = inject_version_into_manual_html(out, "v3.2", "2027-01-15")
        self.assertEqual(out2.count("data-manual-version-badge"), 1)

    def test_load_manual_text_file_fallback(self):
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "dummy_manual.md")
            with open(p, "w", encoding="utf-8") as f:
                f.write("# テストマニュアル\n")
            txt, found = load_manual_text_file(td, "dummy_manual.md")
            self.assertEqual(txt, "# テストマニュアル\n")
            self.assertTrue(os.path.samefile(found, p))

            none_txt, empty_path = load_manual_text_file(td, "not_exists_9999.md")
            self.assertIsNone(none_txt)
            self.assertEqual(empty_path, "")

    def test_project_manual_files_exist_and_readable(self):
        root_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        html_txt, _ = load_manual_text_file(root_dir, MANUAL_HTML_FILENAME)
        md_txt, _ = load_manual_text_file(root_dir, MANUAL_MD_FILENAME)
        self.assertIsNotNone(html_txt)
        self.assertIsNotNone(md_txt)
        self.assertIn("manualSearch", html_txt)
        self.assertIn("AI営業アシスタント", md_txt)
        synced = inject_version_into_manual_html(html_txt, MANUAL_VERSION, MANUAL_UPDATED_AT)
        self.assertIn(MANUAL_VERSION, synced)

    def test_filter_changelog_and_screen_guide(self):
        self.assertEqual(len(filter_changelog_entries(CHANGELOG_ENTRIES, "")), len(CHANGELOG_ENTRIES))
        hits_v31 = filter_changelog_entries(CHANGELOG_ENTRIES, "v3.1 在庫")
        self.assertTrue(len(hits_v31) >= 1)
        self.assertEqual(hits_v31[0]["version"], "v3.1")
        self.assertEqual(filter_changelog_entries(CHANGELOG_ENTRIES, "存在しないワードXYZ"), [])

        all_screens = filter_screen_guide_rows(ALL_SCREEN_GUIDE, "", "（すべて）")
        self.assertEqual(len(all_screens), len(ALL_SCREEN_GUIDE))
        quote_screens = filter_screen_guide_rows(ALL_SCREEN_GUIDE, "簡易見積", "🧮 見積・価格改定")
        self.assertEqual(len(quote_screens), 1)
        self.assertIn("簡易見積", quote_screens[0]["画面名"])

    def test_v32_manual_and_removed_price_revision_consistency(self):
        self.assertEqual(MANUAL_VERSION, "v3.2")
        self.assertEqual(CHANGELOG_ENTRIES[0]["version"], "v3.2")

        screen_names = [row["画面名"] for row in ALL_SCREEN_GUIDE]
        self.assertTrue(any("発注検討表" in name for name in screen_names))
        self.assertFalse(any("次回値上げ・価格改定シミュレーター" in name for name in screen_names))

        root_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root_dir, "app.py"), "r", encoding="utf-8") as f:
            app_src = f.read()
        self.assertNotIn("次回値上げ・価格改定シミュレーター", app_src)
        self.assertNotIn("views.price_revision_view", app_src)

        html_txt, _ = load_manual_text_file(root_dir, MANUAL_HTML_FILENAME)
        md_txt, _ = load_manual_text_file(root_dir, MANUAL_MD_FILENAME)
        for keyword in ("チャットモード", "Excel", "発注検討表", "4962644664603"):
            self.assertIn(keyword, md_txt)
            self.assertIn(keyword, html_txt)


if __name__ == "__main__":
    unittest.main()
