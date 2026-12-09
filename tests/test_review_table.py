import contextlib
import io
import tempfile
import unittest
from dataclasses import replace
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

from nohin.cli import main
from nohin.config import ReviewTableConfig
from nohin.review_table import ROW_FINDING, ROW_NO_FINDING_MARK, ROW_STRAY, list_drawings, range_label, read_review_table
from tests.dummy import COMPLETE, IN_ACTION, Finding, write_review_record

CFG = ReviewTableConfig()

try:
    import PIL  # noqa: F401
    from openpyxl.drawing.image import Image as XLImage
    HAS_PIL = True
except ImportError:  # Pillow がない環境では画像入りのテストを飛ばす
    HAS_PIL = False


class ReviewTableTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def make(self, *args, **kw) -> Path:
        return write_review_record(self.dir / "rv.xlsx", *args, **kw)

    def test_complete(self):
        res = read_review_table(self.make(), CFG)
        self.assertTrue(res.readable and res.has_table)
        self.assertEqual(res.sheet, "レビュー記録")
        self.assertEqual((res.header_row, res.data_start), (18, 20))  # 2段の見出し
        self.assertEqual([r.kind for r in res.rows], [ROW_FINDING, ROW_FINDING])  # No. だけの行と備考は数えない
        self.assertTrue(res.action_done)
        self.assertEqual(res.approval_date, date(2026, 11, 20))
        self.assertEqual([range_label(b) for _, b in res.approvals], ["BY4:CB6"])
        first = res.rows[0]
        self.assertTrue(first.change.ready and first.confirm.ready)
        self.assertEqual((first.change.date, first.confirm.date), (date(2026, 11, 10), date(2026, 11, 18)))
        self.assertEqual((range_label(first.change.range), range_label(first.confirm.range)), ("BB20:BE20", "BY20:CB20"))

    def test_header_follows_row_shift(self):
        many = COMPLETE + [Finding("C"), Finding("D")]  # 様式の3行より多い
        res = read_review_table(self.make(many, extra_upper_rows=4), CFG)
        self.assertEqual((res.header_row, res.data_start), (22, 24))
        self.assertEqual(len(res.findings), 4)

    def test_slots_follow_columns_to_the_left(self):
        res = read_review_table(self.make([IN_ACTION, Finding("X", target="", result="", person="", done="")]), CFG)
        a, b = res.findings
        self.assertTrue(a.change.ready)                      # 変更対象まで記入済み
        self.assertEqual(a.confirm.missing, ["変更結果", "担当", "完了日"])
        self.assertEqual(b.change.missing, ["変更対象"])
        self.assertFalse(res.action_done)
        self.assertIsNone(res.approval_date)                 # 完了していないので承認欄は押せない
        self.assertEqual(res.latest_date, None)

    def test_hyphen_marks_and_fills(self):
        rows = [Finding("質問", target="-", change_mark="－"),
                Finding("確認", change="-", target="-", change_mark="-", result="-", confirm_mark="-")]
        res = read_review_table(self.make(rows), CFG)
        a, b = res.findings
        self.assertFalse(a.change.required)
        self.assertTrue(a.confirm.ready)
        self.assertTrue(not b.change.required and not b.confirm.required)
        self.assertTrue(res.action_done)

    def test_optional_labels(self):
        res = read_review_table(self.make([Finding("A", due="")]), CFG)
        self.assertEqual(res.findings[0].change.missing, ["期限"])
        cfg = replace(CFG, optional_labels=("期限",))
        self.assertTrue(read_review_table(self.make([Finding("A", due="")]), cfg).findings[0].change.ready)

    def test_row_kinds_and_bad_dates(self):
        rows = [Finding("指摘事項なし", finding_date="", change="", target="", result="", person="", done=""),
                Finding("A", done="11/20"), replace(COMPLETE[0], finding="")]
        res = read_review_table(self.make(rows), CFG)
        self.assertEqual([r.kind for r in res.rows], [ROW_NO_FINDING_MARK, ROW_FINDING, ROW_STRAY])
        self.assertEqual([(r.no, s.date_label) for r, s in res.bad_dates()], [("2", "完了日")])
        self.assertEqual(len(res.strays), 1)
        self.assertFalse(res.action_done)

    def test_no_findings_uses_review_date(self):
        # 指摘なしの書き方3通り: 指摘事項・完了日などが「ー」「-」／「指摘事項なし」／表が空。どれも実施日で押す
        dash = Finding("ー", finding_date="", item="ー", by="ー", category="ー", handling="ー", due="ー", change="ー",
                       target="ー", change_mark="ー", result="-", person="-", done="-", confirm_mark="-")
        mark = Finding("指摘事項なし", finding_date="", item="", by="", category="", handling="", due="", change="",
                       target="", result="", person="", done="")
        for rows in ([dash], [mark], []):
            with self.subTest(rows=rows):
                res = read_review_table(self.make(rows), CFG)
                self.assertTrue(res.has_table)
                self.assertEqual(res.findings, [])
                self.assertEqual((res.review_date, res.approval_date, res.approval_date_source),
                                 (date(2026, 11, 10), date(2026, 11, 10), "実施日"))
        res = read_review_table(self.make([dash], extra_upper_rows=3), CFG)  # 行がずれても読める
        self.assertEqual(res.approval_date, date(2026, 11, 10))

    def test_review_date_values(self):
        cases = [(datetime(2026, 11, 5, 9, 0), date(2026, 11, 5)), ("2026/11/5 9:00~10:00", date(2026, 11, 5)),
                 ("２０２６年１１月５日（木）１４：００～", date(2026, 11, 5)), ("令和8年11月5日", date(2026, 11, 5)),
                 ("11/5 9:00", None), ("", None)]
        for held, want in cases:
            with self.subTest(held=held):
                res = read_review_table(self.make([], held=held), CFG)
                self.assertEqual(res.approval_date, want)
        self.assertEqual(read_review_table(self.make([], held=""), CFG).review_date_problem, "実施日が空")
        self.assertIn("「11/5 9:00」を日付として読めない",
                      read_review_table(self.make([], held="11/5 9:00"), CFG).review_date_problem)
        custom = replace(CFG, review_date_labels=("開催日",))
        self.assertEqual(read_review_table(self.make([]), custom).review_date_problem, "実施日のラベルが見つからない")

    def test_review_date_below_label(self):
        p = self.make([], held="")
        wb = load_workbook(p)
        wb["レビュー記録"]["B10"] = "2026/11/6"
        wb.save(p)
        self.assertEqual(read_review_table(p, CFG).approval_date, date(2026, 11, 6))

    def test_no_findings_with_stray_rows_is_not_approved(self):
        res = read_review_table(self.make([replace(COMPLETE[1], finding="")]), CFG)
        self.assertEqual((res.findings, len(res.strays)), ([], 1))
        self.assertIsNone(res.approval_date)  # 指摘の書き漏れかもしれないので押さない

    def test_findings_do_not_use_review_date(self):
        res = read_review_table(self.make([IN_ACTION]), CFG)
        self.assertEqual((res.approval_date, res.approval_date_source), (None, "最も遅い完了日"))

    def test_question_row_without_done_date_is_done(self):
        """完了日が「ー」の行（質問など）は、左の列が埋まっていれば完了。確認者の印は不要。"""
        question = Finding("〇〇の扱いを教えてください", category="質問", handling="回答",
                           change="ドキュメントの修正なし", target="ー", result="回答を確認", done="ー")
        res = read_review_table(self.make([Finding("誤字", done=date(2026, 11, 18)), question]), CFG)
        q = res.findings[1]
        self.assertTrue(q.done and q.closed_without_date)
        self.assertFalse(q.confirm.required)
        self.assertTrue(q.change.ready)  # 変更承認は指摘日で押す
        self.assertTrue(res.action_done)
        self.assertEqual(res.approval_date, date(2026, 11, 18))  # 「ー」の行は日付の候補にしない
        self.assertEqual(res.approval_date_source, "最も遅い完了日")
        self.assertEqual(res.bad_dates(), [])

    def test_only_questions_use_review_date(self):
        question = Finding("質問", change="-", target="-", result="回答を確認", done="-")
        res = read_review_table(self.make([question]), CFG)
        self.assertTrue(res.action_done)
        self.assertEqual(res.approval_date, date(2026, 11, 10))
        self.assertEqual(res.approval_date_source, "実施日")
        res = read_review_table(self.make([question], held=""), CFG)
        self.assertIsNone(res.approval_date)
        self.assertEqual(res.review_date_problem, "実施日が空")

    def test_question_row_with_empty_columns_is_not_done(self):
        res = read_review_table(self.make([Finding("質問", result="", person="", done="ー")]), CFG)
        self.assertFalse(res.findings[0].done)
        self.assertEqual(res.findings[0].confirm.missing, ["変更結果", "担当"])
        self.assertFalse(res.action_done)
        self.assertIsNone(res.approval_date)

    def test_fmt_sheet_is_not_read(self):
        # 「レビュー記録」に表がなければ、同じ見出しの FMT シートがあっても「表なし」
        self.assertFalse(read_review_table(self.make(with_table=False), CFG).has_table)
        # 名前の合うシートがなければ先頭から探す
        res = read_review_table(self.make(sheet_title="Sheet1"), CFG)
        self.assertEqual((res.sheet, len(res.findings)), ("Sheet1", 2))

    def test_no_approval(self):
        self.assertEqual(read_review_table(self.make(with_approval=False), CFG).approvals, [])

    def test_unreadable(self):
        bad = self.dir / "bad.xlsx"
        bad.write_bytes(b"not a zip")
        self.assertFalse(read_review_table(bad, CFG).readable)
        self.assertFalse(read_review_table(self.dir / "old.xls", CFG).readable)

    def test_single_row_header_and_custom_labels(self):
        wb = Workbook()
        ws = wb.active
        ws["A2"] = "承認"
        for c, t in enumerate(["指摘", "日付", "対応", "印1", "完了", "印2"], start=1):
            ws.cell(5, c, t)
        for c, v in enumerate(["x", "2026/11/01", "y", None, "2026/11/03"], start=1):
            ws.cell(6, c, v)
        p = self.dir / "c.xlsx"
        wb.save(p)
        cfg = replace(CFG, finding_labels=("指摘",), finding_date_labels=("日付",), change_stamp_labels=("印1",),
                      done_date_labels=("完了",), confirm_stamp_labels=("印2",), approval_labels=("承認",))
        res = read_review_table(p, cfg)
        self.assertEqual((res.header_row, res.data_start), (5, 6))
        self.assertEqual(res.approval_date, date(2026, 11, 3))
        self.assertEqual(len(res.approvals), 1)

    def test_two_row_header_without_vertical_merge(self):
        # 上の段だけに書いて下の段まで結合していない見出し（No・指摘日・指摘事項）も、データの列として扱う
        wb = Workbook()
        ws = wb.active
        ws.title = "レビュー記録"
        for c, t in [(1, "No"), (2, "指摘日"), (3, "指摘事項"), (4, "処置")]:
            ws.cell(5, c, t)
        ws.merge_cells("D5:F5")
        for c, t in [(4, "変更内容"), (5, "変更承認"), (6, "完了日"), (7, "確認者")]:
            ws.cell(6, c, t)
        for c, v in enumerate([1, "2026/11/01", "x", "直した", None, "2026/11/05"], start=1):
            ws.cell(7, c, v)
        p = self.dir / "u.xlsx"
        wb.save(p)
        res = read_review_table(p, CFG)
        self.assertEqual((res.header_row, res.data_start), (5, 7))
        row = res.findings[0]
        self.assertEqual((row.no, row.change.ready, row.confirm.ready), ("1", True, True))
        self.assertEqual((row.change.date, res.approval_date), (date(2026, 11, 1), date(2026, 11, 5)))

    def test_stops_on_huge_sheet(self):
        # 表の下の遠い行に値があっても、空行が続いたら打ち切る（最終行まで読まない）
        p = self.make()
        from openpyxl import load_workbook
        wb = load_workbook(p)
        wb["レビュー記録"].cell(100000, 14, "遠い行")
        wb.save(p)
        res = read_review_table(p, CFG)
        self.assertEqual(len(res.findings), 2)

    @unittest.skipUnless(HAS_PIL, "Pillow がないため画像のテストを省略")
    def test_list_drawings(self):
        from PIL import Image
        png = self.dir / "s.png"
        Image.new("RGB", (20, 20), "red").save(png)
        p = self.make()
        from openpyxl import load_workbook
        wb = load_workbook(p)
        wb["レビュー記録"].add_image(XLImage(str(png)), "H14")
        wb.save(p)
        objs = list_drawings(p)
        self.assertEqual(len(objs), 1)
        self.assertEqual((objs[0].kind, objs[0].from_cell), ("画像", (14, 8)))

    def test_inspect_command(self):
        p = self.make([COMPLETE[0], Finding("B", target="-", change_mark="－")])
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = main(["inspect", str(p)])
        self.assertEqual(code, 0)
        text = out.getvalue()
        for s in ["18 行目が見出し", "承認欄: ラベル BY2:CB3", "変更承認（枠 BB21:BE21）: 不要",
                  "承認欄の日付（最も遅い完了日）: 2026-11-20", "画像・図形: 0 件"]:
            self.assertIn(s, text)


if __name__ == "__main__":
    unittest.main()
