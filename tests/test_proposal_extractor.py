# -*- coding: utf-8 -*-
"""
core/proposal_extractor.py および scripts/test_proposal_ai_extract.py のダミー専用自動テスト。
実データ・認証情報・外部APIは一切使用しない。
"""
import io
import os
import tempfile
import unicodedata
import unittest
import zipfile

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image

from core import proposal_extractor as pe
from scripts.test_proposal_ai_extract import run_test_extract_batch


def _make_dummy_xlsx_bytes(
    include_secret_active_sheet: bool = True,
    include_textbox_xml: bool = True,
) -> bytes:
    """テスト用のリアルな企画書Excel（結合セル・縦テーブル・裏原価シート・画像3種・テキストボックス付）を生成。"""
    wb = openpyxl.Workbook()

    # 1枚目に「企画提案書」シートを作成
    ws = wb.active
    ws.title = "企画提案書"
    ws["A1"] = "商品名"
    ws["B1"] = "停電自動点灯 LED防災マグネットライト"
    ws["A2"] = "参考上代"
    ws["B2"] = "1,980円"
    ws["A3"] = "サイズ"
    ws["B3"] = "幅65×高110mm"

    # 結合セル（A5:B5）に「仕入原価」→ 右隣は C5（B5はNone！）
    ws.merge_cells("A5:B5")
    ws["A5"] = "仕入原価"
    ws["C5"] = "¥380"
    # 真下 A6 は安全見出し「JAN」→ 絶対保護されるべき
    ws["A6"] = "JAN"
    ws["B6"] = "4962644999999"

    # 縦並びテーブル型：D2「下代」、右隣 E2 は安全見出し「材質」→ 真下 D3 の「¥720」をマスクし E2 は保護
    ws["D2"] = "下代"
    ws["E2"] = "材質"
    ws["D3"] = "¥720"
    ws["E3"] = "ABS樹脂"

    # パターンA（セル内同居）：自分のみマスク
    ws["A8"] = "中国工場見積：USD 2.45"
    ws["A9"] = "特長：停電した瞬間にパッと自動点灯して足元を照らします"

    # 画像3種を埋め込み：
    # ① 極小ロゴ (40x40 → 除外)
    # ② 細長バナー (500x40 → アスペクト比12.5で除外)
    # ③ 本物の商品写真（透過PNG 240x200 → 白合成で採用！）
    for dim, color, mode, cell in [
        ((40, 40), (100, 100, 100), "RGB", "G1"),
        ((500, 40), (200, 200, 200), "RGB", "G4"),
        ((240, 200), (20, 140, 100, 200), "RGBA", "G7"),
    ]:
        pic = Image.new(mode, dim, color)
        buf = io.BytesIO()
        pic.save(buf, format="PNG")
        buf.seek(0)
        ws.add_image(XLImage(buf), cell)

    # 裏の原価シートを追加してあえて active にして保存（落とし穴②の再現）
    if include_secret_active_sheet:
        ws_sec = wb.create_sheet("原価試算")
        ws_sec["A1"] = "極秘原価テーブル"
        ws_sec["B1"] = "¥290"
        wb.active = wb.sheetnames.index("原価試算")

    out = io.BytesIO()
    wb.save(out)
    raw_xlsx = out.getvalue()

    # 落とし穴①：図形テキストボックス XML（<a:t>）を .xlsx ZIP へ注入
    if include_textbox_xml:
        drawing_xml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<xdr:twoCellAnchor><xdr:sp><xdr:txBody>'
            '<a:p><a:r><a:t>冷蔵庫にピタッと貼れる新発想ライト！</a:t></a:r></a:p>'
            '<a:p><a:r><a:t>FOB $2.40 中国工場A</a:t></a:r></a:p>'
            '</xdr:txBody></xdr:sp></xdr:twoCellAnchor>'
            '</xdr:wsDr>'
        ).encode("utf-8")
        patched = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw_xlsx), "r") as zin, zipfile.ZipFile(patched, "w") as zout:
            for item in zin.infolist():
                zout.writestr(item, zin.read(item.filename))
            zout.writestr("xl/drawings/drawing99.xml", drawing_xml)
        raw_xlsx = patched.getvalue()

    return raw_xlsx


class TestProposalExtractor(unittest.TestCase):
    def test_make_proposal_id_nfc_and_path_normalization(self) -> None:
        nfc = unicodedata.normalize("NFC", "2026年/商品提案_防災グッズ.xlsx")
        nfd = unicodedata.normalize("NFD", "2026年\\商品提案_防災グッズ.xlsx")
        id1 = pe.make_proposal_id("./" + nfc)
        id2 = pe.make_proposal_id(nfd.upper())
        self.assertTrue(id1.startswith("PROP-"))
        self.assertEqual(len(id1), 15)
        self.assertEqual(id1, id2)
        self.assertEqual(pe.make_proposal_id(nfc, existing_id="EXIST-001"), "EXIST-001")

    def test_excel_5_pitfalls_and_4step_redaction(self) -> None:
        xlsx_bytes = _make_dummy_xlsx_bytes()
        rec = pe.extract_excel_proposal_for_batch(
            rel_path="202612/202612_商品提案_ライト.xlsx",
            file_bytes=xlsx_bytes,
            proposer="水原",
        )
        # ① 裏の「原価試算」シートをスキップし「企画提案書」を採用
        self.assertTrue(any("採用: 企画提案書" in s for s in rec["sheet_logs"]))
        self.assertTrue(any("スキップ: 原価試算" in s for s in rec["sheet_logs"]))

        clean_text = rec["ai_prompt_clean_text"]
        # ② 結合セル A5:B5 の右隣 C5（¥380）、縦テーブル D3（¥720）、中国工場見積、テキストボックス内 FOB $2.40 がすべて消えていること
        self.assertNotIn("¥380", clean_text)
        self.assertNotIn("¥720", clean_text)
        self.assertNotIn("USD 2.45", clean_text)
        self.assertNotIn("FOB $2.40", clean_text)
        self.assertNotIn("極秘原価テーブル", clean_text)

        # ③ 安全見出しホワイトリスト（参考上代・サイズ・JAN・材質）は絶対に保護されていること
        self.assertIn("1,980円", clean_text)
        self.assertIn("4962644999999", clean_text)
        self.assertIn("ABS樹脂", clean_text)
        self.assertGreaterEqual(len(rec["protected_logs"]), 1)

        # ④ テキストボックスのクリーンキャッチが抽出されていること
        self.assertIn("冷蔵庫にピタッと貼れる新発想ライト！", clean_text)

        # ⑤ 画像は極小ロゴ・細長バナーを除外し、商品写真（240x200）のみ1枚採用
        self.assertEqual(len(rec["img_candidates"]), 1)
        self.assertEqual(rec["img_candidates"][0]["orig_w"], 240)
        self.assertTrue(rec["img_candidates"][0]["adopted"])
        self.assertEqual(rec["status"], "自動OK")

    def test_post_redact_sandwich_and_manual_override_merge(self) -> None:
        bad_ai = {"title": "防災ライト", "catch_default": "仕切値がお得で粗利抜群！USD 3.5"}
        hits = pe.post_redact_scan_ai_output(bad_ai)
        self.assertGreaterEqual(len(hits), 2)

        merged = pe.merge_ai_and_manual_fields(
            {
                "ai_fields": {"title": "AIタイトル", "catch": "AIキャッチ", "channels": ["生協"]},
                "manual_overrides": {"catch": "営業が手直ししたキャッチ"},
            }
        )
        self.assertEqual(merged["title"], "AIタイトル")
        self.assertEqual(merged["catch"], "営業が手直ししたキャッチ")
        self.assertEqual(merged["channels"], ["生協"])

    def test_cli_batch_dryrun_outputs_report_and_detects_moved_file(self) -> None:
        xlsx_bytes = _make_dummy_xlsx_bytes()
        with tempfile.TemporaryDirectory() as tmpdir:
            in_dir = os.path.join(tmpdir, "in")
            out_dir = os.path.join(tmpdir, "out")
            os.makedirs(in_dir, exist_ok=True)
            f1 = os.path.join(in_dir, "202612_商品提案_ライト.xlsx")
            with open(f1, "wb") as f:
                f.write(xlsx_bytes)

            # 1回目 dryrun 実行
            res1 = run_test_extract_batch(input_dir=in_dir, output_dir=out_dir, mode="dryrun", limit=10)
            self.assertEqual(res1["total"], 1)
            self.assertEqual(res1["ok"], 1)
            self.assertTrue(os.path.exists(res1["catalog_json"]))
            self.assertTrue(os.path.exists(res1["manual_csv"]))
            self.assertTrue(os.path.exists(res1["report_html"]))

            with open(res1["report_html"], encoding="utf-8") as fh:
                html_txt = fh.read()
            self.assertIn("mark class='num-warn'", html_txt)
            self.assertIn("採用: 企画提案書", html_txt)
            # 赤検閲ログには記録され、AI送信前クリーンテキスト領域（clean-pre）からは100%除外されていること
            self.assertIn("テキストボックス [社外秘:", html_txt)
            clean_pre_part = html_txt.split('<pre class="clean-pre">', 1)[1].split("</pre>", 1)[0]
            self.assertNotIn("FOB $2.40", clean_pre_part)
            self.assertNotIn("¥380", clean_pre_part)
            self.assertNotIn("¥720", clean_pre_part)

            # 手動修正を書き込んだあと、ファイルを別フォルダへ移動して再実行 → source_hash一致で移動検知＆手動修正継承
            import json

            with open(res1["catalog_json"], "r", encoding="utf-8") as f:
                cat = json.load(f)
            old_id = next(iter(cat.keys()))
            cat[old_id]["manual_overrides"] = {"catch": "水原が手直ししたキャッチ"}
            with open(res1["catalog_json"], "w", encoding="utf-8") as f:
                json.dump(cat, f, ensure_ascii=False)

            sub_dir = os.path.join(in_dir, "2026年12月")
            os.makedirs(sub_dir, exist_ok=True)
            os.replace(f1, os.path.join(sub_dir, "202612_商品提案_ライト_改.xlsx"))

            res2 = run_test_extract_batch(input_dir=in_dir, output_dir=out_dir, mode="dryrun", limit=10)
            self.assertEqual(res2["moved_detected"], 1)
            with open(res2["catalog_json"], "r", encoding="utf-8") as f:
                cat2 = json.load(f)
            new_ids = [k for k in cat2.keys() if k != old_id]
            self.assertEqual(len(new_ids), 1)
            self.assertEqual(cat2[new_ids[0]]["manual_overrides"]["catch"], "水原が手直ししたキャッチ")


if __name__ == "__main__":
    unittest.main()
