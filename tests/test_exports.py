"""exports パッケージの単体テスト（実データ不使用・最小ダミーデータのみ）。"""

import importlib.util
import io
import unittest

import openpyxl
import pandas as pd

from exports.excel_export import (
    build_meeting_comparison_card_data,
    generate_excel_bytes,
    generate_meeting_comparison_excel,
    generate_meeting_top_cust_excel,
    render_meeting_card_html,
)
from exports.pptx_meeting import generate_sales_meeting_pptx


class TestExcelExport(unittest.TestCase):
    def test_generate_excel_bytes_valid_workbook_and_sheet_truncation(self):
        df = pd.DataFrame([
            {"商品コード": "A-001", "商品名": "ダミー商品A", "販売金額": 12000},
            {"商品コード": "A-002", "商品名": "ダミー商品B", "販売金額": 8000},
        ])
        long_title = "非常に長いシート名テスト_1234567890_ABCDEFGHIJKLMN"
        raw_bytes = generate_excel_bytes(df, long_title)
        self.assertIsInstance(raw_bytes, bytes)
        self.assertGreater(len(raw_bytes), 0)

        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
        self.assertEqual(wb.sheetnames, [long_title[:30]])
        ws = wb.active
        self.assertEqual(ws["A1"].value, "商品コード")
        self.assertEqual(ws["A2"].value, "A-001")
        self.assertEqual(ws["C2"].value, 12000)

    def _make_dummy_card(self, cust_name="株式会社ダミー商事", cust_id="C001", saved_dict=None):
        ly_m = pd.DataFrame([
            {"得意先名": cust_name, "商品コード": f"P-0{i}", "数量": 10, "金額": (7 - i) * 10000}
            for i in range(1, 7)
        ])
        cur_m = pd.DataFrame([
            {"得意先名": cust_name, "商品コード": f"P-0{i}", "数量": 12, "金額": (7 - i) * 12000}
            for i in range(1, 7)
        ])
        next_m = pd.DataFrame([
            {"得意先名": cust_name, "商品コード": "P-01", "数量": 5, "金額": 30000, "日付_dt": pd.Timestamp("2026-12-08")},
        ])
        prev_fy = pd.DataFrame([
            {"得意先名": cust_name, "商品コード": "P-01", "数量": 10, "金額": 60000},
        ])
        return build_meeting_comparison_card_data(
            cust=cust_name,
            cid=cust_id,
            cur_m=cur_m,
            ly_m=ly_m,
            next_m=next_m,
            prev_fy=prev_fy,
            tgt_y=2026,
            tgt_m=11,
            next_y=2026,
            next_m_val=12,
            f_year=2026,
            saved_dict=saved_dict,
        )

    def test_build_meeting_comparison_card_data_and_html(self):
        card = self._make_dummy_card()
        # 前年合計: (6+5+4+3+2+1)*10000 = 210,000（うち上位5件 200,000 + その他 10,000）
        self.assertEqual(card["ly_total"], 210000)
        self.assertEqual(card["ly_other"], 10000)
        # 当年合計: 210,000 * 1.2 = 252,000 → 昨対比 120%
        self.assertEqual(card["cur_total"], 252000)
        self.assertEqual(card["cur_other"], 12000)
        self.assertEqual(card["yoy_rate"], "120%")
        # 翌月進捗: 30,000 / 60,000 = 50%、日付最大値から 2026年12月8日現在
        self.assertEqual(card["next_total"], 30000)
        self.assertEqual(card["next_yoy_rate"], "50%")
        self.assertEqual(card["as_of_label"], "2026年12月8日現在")

        html = render_meeting_card_html(card)
        self.assertIn("株式会社ダミー商事", html)
        self.assertIn("252,000", html)
        self.assertIn("120%", html)
        self.assertIn("2026年12月8日現在", html)

    def test_build_meeting_comparison_card_data_custom_saved_rows(self):
        saved = {
            "株式会社ダミー商事": {
                "custom_next_rows": [
                    {"sku": "P-99", "price": "1,500", "qty": "20", "amt": "30,000"},
                ],
                "custom_next_other": "15,000",
                "activity": "新商品の提案訪問を実施",
                "plan": "来週見積提出予定",
            }
        }
        card = self._make_dummy_card(saved_dict=saved)
        self.assertEqual(len(card["next_rows"]), 5)
        self.assertEqual(card["next_rows"][0]["sku"], "P-99")
        self.assertEqual(card["next_other"], 15000)
        self.assertEqual(card["next_total"], 45000)
        self.assertEqual(card["next_yoy_rate"], "75%")
        self.assertEqual(card["activity_text"], "新商品の提案訪問を実施")
        self.assertEqual(card["plan_text"], "来週見積提出予定")

    def test_generate_meeting_comparison_excel_and_top_cust_excel(self):
        c1 = self._make_dummy_card(cust_name="株式会社テストA", cust_id="C001")
        c2 = self._make_dummy_card(cust_name="株式会社テストB", cust_id="C002")
        xls_bytes = generate_meeting_comparison_excel([c1, c2], "2026-11")
        wb = openpyxl.load_workbook(io.BytesIO(xls_bytes))
        self.assertEqual(wb.sheetnames, ["上位社売上比較シート"])
        ws = wb.active
        # 左カード (col=1) と右カード (col=10) に得意先名が配置される
        self.assertEqual(ws.cell(row=2, column=1).value, "株式会社テストA")
        self.assertEqual(ws.cell(row=2, column=10).value, "株式会社テストB")

        top_df = pd.DataFrame([
            {"順位": 1, "客先名": "株式会社テストA", "売上実績": 252000},
            {"順位": "", "客先名": "合計", "売上実績": 252000},
        ])
        top_bytes = generate_meeting_top_cust_excel(top_df, "2026-11")
        wb2 = openpyxl.load_workbook(io.BytesIO(top_bytes))
        self.assertEqual(wb2.sheetnames, ["上位客先実績"])
        self.assertEqual(wb2.active["B2"].value, "株式会社テストA")


class TestPptxMeetingExport(unittest.TestCase):
    def test_generate_sales_meeting_pptx_valid_slides(self):
        if importlib.util.find_spec("pptx") is None:
            self.skipTest("python-pptx が未インストールのためスキップ")

        from pptx import Presentation

        kpi = {
            "sales": 5000000,
            "target": 4800000,
            "ach_str": "104.2%",
            "ytd_ach_str": "51.0%",
            "backlog": 300000,
            "forecast": 5300000,
            "fc_ach_str": "110.4%",
            "yoy_str": "112.0%",
            "yoy_diff": 535000,
            "profit": 2100000,
            "margin_str": "42.0%",
            "cust_cnt": 25,
            "backlog_note": "ダミー見込基準",
        }
        staff_df = pd.DataFrame([
            {"順位": 1, "担当者": "テスト担当A", "販売金額": 3000000, "未出荷注文残": 200000, "着地見込額(残含)": 3200000, "期間目標額": 2800000, "目標達成率": "✅ 107.1%", "見込達成率(残含)": "✅ 114.3%", "前年比": "115.0%", "粗利額": 1300000, "粗利率": "43.3%"},
            {"順位": 2, "担当者": "テスト担当B", "販売金額": 2000000, "未出荷注文残": 100000, "着地見込額(残含)": 2100000, "期間目標額": 2000000, "目標達成率": "✅ 100.0%", "見込達成率(残含)": "✅ 105.0%", "前年比": "108.0%", "粗利額": 800000, "粗利率": "40.0%"},
        ])
        top_cust_df = pd.DataFrame([
            {"順位": 1, "客先名": "株式会社テストA", "売上実績": 1200000, "前年実績": 1000000, "前年比": "120.0%", "増減": 200000, "今期累計実績": 6000000, "前期累計実績": 5500000, "累計前年比": "109.1%"},
            {"順位": "", "客先名": "合計", "売上実績": 1200000, "前年実績": 1000000, "前年比": "120.0%", "増減": 200000, "今期累計実績": 6000000, "前期累計実績": 5500000, "累計前年比": "109.1%"},
        ])
        up_cust_df = pd.DataFrame([
            {"得意先名": "株式会社アップ商事", "当年売上": 900000, "前年売上": 500000, "増減額": 400000, "前年比": "180.0%"},
        ])
        down_cust_df = pd.DataFrame([
            {"得意先名": "株式会社ダウン物産", "当年売上": 200000, "前年売上": 500000, "増減額": -300000, "前年比": "40.0%"},
        ])
        new_prod_df = pd.DataFrame([
            {"順位": 1, "商品コード": "NEW-01", "商品名": "ダミー新商品", "数量": 100, "販売金額": 350000, "粗利率": "45.0%", "導入社数": 5},
        ])
        inv_alert_df = pd.DataFrame([
            {"判定": "🚨 確保割れ", "商品コード": "A-001", "商品名": "ダミー商品A", "良品在庫": 5, "弥生確保数": 10, "有効フリー在庫": -5, "発注検討差": -25},
        ])
        card = TestExcelExport()._make_dummy_card(cust_name="株式会社テストA", cust_id="C001")

        pptx_bytes = generate_sales_meeting_pptx(
            period_label="2026年11月（単月）",
            tgt_ym_label="2026年11月",
            staff_label="全社",
            kpi_dict=kpi,
            staff_df=staff_df,
            top_cust_df=top_cust_df,
            up_cust_df=up_cust_df,
            down_cust_df=down_cust_df,
            new_prod_df=new_prod_df,
            inv_alert_df=inv_alert_df,
            shortage_cnt=1,
            reorder_cnt=0,
            cards_data=[card],
        )
        self.assertIsInstance(pptx_bytes, bytes)
        self.assertGreater(len(pptx_bytes), 0)

        prs = Presentation(io.BytesIO(pptx_bytes))
        # 表紙 + 担当者別 + 上位客先 + 変動トピック + 新商品/在庫 + 比較シート(1枚) = 6枚
        self.assertEqual(len(prs.slides), 6)
        all_text = "\n".join(
            shape.text for slide in prs.slides for shape in slide.shapes if shape.has_text_frame
        )
        self.assertIn("営業会議 売上・進捗レポート", all_text)
        self.assertIn("株式会社テストA", all_text)


if __name__ == "__main__":
    unittest.main()
