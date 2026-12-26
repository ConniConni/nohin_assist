"""ドキュメント本体の捺印欄を探す（nohin/doc_forms.py）。"""

import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

from nohin.config import DocStampConfig
from nohin.doc_forms import read_cover, read_history
from tests.doc_dummy import write_design_doc, write_test_cover

CFG = DocStampConfig()
V1 = ("2026/12/1", "1.0", "佐藤")
V2 = ("2026/12/9", "1.1", "佐藤")


class HistoryTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = Path(self.tmp.name) / "機能設計書_A.xlsx"

    def tearDown(self):
        self.tmp.cleanup()

    def read(self, versions, **kw):
        made = write_design_doc(self.path, versions, **kw)
        return read_history(self.path, CFG), made

    def test_last_version_pattern1(self):
        res, made = self.read([V1, V2])
        self.assertEqual((res.manual, res.waiting), ("", ""))
        self.assertEqual(len(res.versions), 2)
        self.assertEqual(res.target_no, 2)
        self.assertEqual(res.target.date, date(2026, 12, 9))
        self.assertEqual(res.target.stamp.box, made["frames"][1])
        self.assertEqual(made["frames"], [(2, 3, 3, 3), (6, 3, 7, 3)])           # C2:C3・C6:C7（2行分）

    def test_merged_box(self):
        res, made = self.read([V1, V2], pattern=2, merged=True)
        self.assertEqual(res.target.stamp.box, made["frames"][1])

    def test_text_on_second_row_of_box(self):
        self.read([V1])
        wb = load_workbook(self.path)
        wb["更新履歴"]["C3"] = "佐藤"
        wb.save(self.path)
        self.assertEqual(read_history(self.path, CFG).target.stamp.text, "佐藤")

    def test_label_missing_in_last_version_is_manual(self):
        """最後の版に担当がないとき、前の版の担当を使わない。"""
        self.read([V1, V2])
        wb = load_workbook(self.path)
        wb["更新履歴"]["C5"] = None
        wb.save(self.path)
        self.assertIn("ラベルがない", read_history(self.path, CFG).manual)

    def test_pattern2_picks_only_handler(self):
        res, made = self.read([V1, V2], pattern=2)
        self.assertEqual(res.target.stamp.box, made["frames"][1])
        self.assertNotIn(res.target.stamp.box, made["partner"])

    def test_shifted_position(self):
        res, made = self.read([V1, V2, ("2026/12/15", "1.2", "佐藤")], top=12, left=5, pattern=2)
        self.assertEqual(res.target_no, 3)
        self.assertEqual(res.target.stamp.box, made["frames"][2])

    def test_label_with_space_and_fullwidth(self):
        res, made = self.read([V1], stamp_label="担 当")
        self.assertEqual(res.target.stamp.box, made["frames"][0])

    def test_blank_versions_after_last_are_ignored(self):
        res, made = self.read([V1, V2], blank_after=2)
        self.assertEqual(len(res.versions), 4)
        self.assertEqual((res.target_no, res.waiting), (2, ""))
        self.assertEqual(res.target.stamp.box, made["frames"][1])

    def test_excel_date_type(self):
        res, _ = self.read([V1, (date(2026, 12, 10), "1.1", "佐藤")])
        self.assertEqual(res.target.date, date(2026, 12, 10))

    def test_unreadable_date_after_last_waits(self):
        res, _ = self.read([V1, ("12月9日ごろ", "1.1", "佐藤")])
        self.assertIn("2 番目の版の更新日付が読めない", res.waiting)

    def test_no_date_waits(self):
        res, _ = self.read([(None, "1.0", "佐藤")])
        self.assertEqual((res.target, res.waiting), (None, "更新日付が入っていない"))

    def test_missing_stamp_label_is_manual(self):
        res, _ = self.read([V1], stamp_label="担当者印")
        self.assertIn("ラベルがない", res.manual)

    def test_missing_sheet_is_manual(self):
        res, _ = self.read([V1], sheet="変更履歴")
        self.assertIn("更新履歴のシートが見つからない", res.manual)

    def test_two_stamp_labels_on_same_row_is_manual(self):
        write_design_doc(self.path, [V1])
        wb = load_workbook(self.path)
        ws = wb["更新履歴"]
        ws.cell(1, 12, "担当")
        wb.save(self.path)
        self.assertIn("2つ以上", read_history(self.path, CFG).manual)

    def test_not_excel(self):
        p = Path(self.tmp.name) / "機能設計書_A.xls"
        p.write_bytes(b"x")
        res = read_history(p, CFG)
        self.assertFalse(res.readable)


class CoverTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = Path(self.tmp.name) / "単体試験仕様書_A.xlsx"

    def tearDown(self):
        self.tmp.cleanup()

    def read(self, **kw):
        boxes = write_test_cover(self.path, **kw)
        return read_cover(self.path, CFG), boxes

    def test_spec_cover(self):
        res, boxes = self.read()
        self.assertEqual((res.manual, res.waiting, res.sheet), ("", "", "表紙"))
        self.assertEqual(res.date, date(2026, 12, 9))
        self.assertEqual(boxes[("仕様書側", "作成")], (47, 43, 50, 48))   # AQ47:AV50
        spec, report = res.sides["仕様書側"], res.sides["成績書側"]
        for role in ("作成", "審査", "承認"):
            self.assertEqual(spec.frames[role].box, boxes[("仕様書側", role)])
            self.assertTrue(report.frames[role].diagonal, role)       # 仕様書では成績書側すべてに斜線
        self.assertEqual([r for r, f in spec.frames.items() if f.diagonal], ["審査"])

    def test_report_with_leftover_slashes(self):
        res, boxes = self.read(report=True, leftover=True, level="SD")
        report = res.sides["成績書側"]
        self.assertTrue(all(f.diagonal for f in report.frames.values()))
        res, _ = self.read(report=True, level="SD")
        self.assertEqual([r for r, f in res.sides["成績書側"].frames.items() if f.diagonal], ["審査"])

    def test_shifted_position(self):
        res, boxes = self.read(down=3, right=2)
        self.assertEqual(res.sides["成績書側"].frames["承認"].box, boxes[("成績書側", "承認")])

    def test_created_date_missing_or_twice(self):
        res, _ = self.read(created=None)
        self.assertEqual(res.waiting, "変更履歴の日付が入っていない")
        res, _ = self.read(two_date_headers=True)
        self.assertIn("2つ以上", res.manual)

    def test_document_name_is_not_a_heading(self):
        """表紙の文書名（UD仕様書 など）が1つのセルに入っていても、捺印欄の見出しと取り違えない。"""
        for level in ("UD", "SD"):
            for report in (False, True):
                res, boxes = self.read(level=level, report=report, title_cells=True)
                self.assertEqual(res.manual, "")
                for (side, role), box in boxes.items():
                    self.assertEqual(res.sides[side].frames[role].box, box)

    def test_same_text_elsewhere_is_ignored(self):
        self.read()
        wb = load_workbook(self.path)
        wb["表紙"]["A1"] = "テスト仕様書"
        wb["試験項目"]["A1"] = "テスト仕様書"
        wb.save(self.path)
        res = read_cover(self.path, CFG)
        self.assertEqual((res.manual, res.sheet, len(res.sides)), ("", "表紙", 2))

    def test_unmerged_box_is_manual(self):
        res, _ = self.read(merged=False)
        self.assertIn("枠の範囲が決まらない", res.manual)

    def test_missing_history_sheet_is_manual(self):
        self.read()
        wb = load_workbook(self.path)
        wb["変更履歴"].title = "履歴"
        wb.save(self.path)
        self.assertIn("「変更履歴」のシートが見つからない", read_cover(self.path, CFG).manual)

    def test_one_side_heading_only_is_manual(self):
        res, _ = self.read(report_heading=False)
        self.assertIn("成績書側の見出しが見つからない", res.manual)


if __name__ == "__main__":
    unittest.main()
