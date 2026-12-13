"""管理表の「捺印依頼」シート（顧客に捺印を依頼するファイルの一覧）のテスト。"""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path, PureWindowsPath
from types import SimpleNamespace

from openpyxl import load_workbook

from nohin.cli import main
from nohin.config import load_config, load_delivery
from nohin.model import Record
from nohin.stamp_request import request_path
from tests.dummy import make_demo

FUNC_A = "機能設計書_A.xlsx"
RV_A = "レビュー記録表(社外)(1回目)_設計_A.xlsx"


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


class StampRequestSheetTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        d = self.demo / "delivery.toml"
        d.write_text(d.read_text(encoding="utf-8").replace(
            'teams_root = "teams"', 'quarter = "2026_4Q"\nteams_root = "teams/{quarter}"'), encoding="utf-8")
        self.dfile = str(d)
        self.mpath = load_delivery(self.dfile, load_config(self.demo / "config.toml")).manifest_path
        code, out = run("collect", "-d", self.dfile)
        self.assertEqual(code, 0, out)

    def tearDown(self):
        self.tmp.cleanup()

    def set_status(self, filename, **values):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == filename)
        for header, v in values.items():
            ws.cell(row, hm[header], v)
        wb.save(self.mpath)

    def sheet(self):
        ws = load_workbook(self.mpath)["捺印依頼"]
        rows = [tuple(v for v in row) for row in ws.iter_rows(min_row=2, values_only=True)]
        split = next(i for i, r in enumerate(rows) if r[0] == "■ 貼り付け用（捺印が未のもの）")
        table = [r for r in rows[:split] if r[0] and r[1]]
        text = [r[0] for r in rows[split + 1:] if r[0]]
        heads = [r[0] for r in rows[:split] if r[0] and r[0].startswith("■ ")]
        return table, text, heads

    def test_lists_partner_stamp_files_from_quarter(self):
        table, text, heads = self.sheet()
        self.assertEqual(heads, ["■ 案件A", "■ 案件B", "■ 案件C"])
        paths = [r[3] for r in table]
        self.assertIn(f"2026_4Q\\案件A\\040.設計\\{FUNC_A}", paths)
        self.assertIn(f"2026_4Q\\案件A\\040.設計\\成果物\\{RV_A}", paths)
        self.assertTrue(all(p.startswith("2026_4Q\\") for p in paths))
        # 取引先捺印が不要のもの（社内の記録表・チェックリスト・調査検討書など）は載せない
        self.assertFalse(any("(社内)" in p or "チェックリスト" in p or "調査検討書" in p for p in paths))
        # 案件 → 工程の順
        keys = [(r[0], r[1]) for r in table]
        self.assertEqual(keys, sorted(keys))
        # 工程は工程フォルダ名（番号＋.＋工程名）
        self.assertTrue(all(r[1] and r[1][:3].isdigit() and r[1][3] == "." for r in table))
        self.assertIn("040.設計", [r[1] for r in table])
        self.assertEqual(text[:3], ["【案件A】", "＜030.調査＞",
                                    "2026_4Q\\案件A\\030.調査\\成果物\\レビュー記録表(社外)(1回目)_調査_A.xlsx"])

    def test_done_and_ng_marks(self):
        self.set_status(FUNC_A, 取引先捺印="済")
        self.set_status(RV_A, 取引先捺印="NG")
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        table, text, _ = self.sheet()
        mark = {r[3].rsplit("\\", 1)[1]: r[6] for r in table}
        self.assertEqual((mark[FUNC_A], mark[RV_A]), ("済", "未"))  # NG も「未」
        self.assertFalse(any(FUNC_A in t for t in text))  # 貼り付け用には未だけ
        self.assertTrue(any(RV_A in t for t in text))

    def test_header_and_share_column(self):
        ws = load_workbook(self.mpath)["捺印依頼"]
        self.assertEqual([c.value for c in ws[1]][:7], ["案件", "工程", "種別", "パス（四半期から）", None, "展開", "捺印"])
        table, _, _ = self.sheet()
        share = {r[3].rsplit("\\", 1)[1]: r[5] for r in table}
        self.assertEqual(share[FUNC_A], "不要")  # ドキュメントは指摘展開が不要
        self.assertEqual(share[RV_A], "未")
        self.assertTrue(all(r[4] is None for r in table))  # E は空き

    def test_row_fills(self):
        self.set_status(RV_A, 指摘展開="済")
        self.set_status(FUNC_A, 取引先捺印="済")
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        ws = load_workbook(self.mpath)["捺印依頼"]

        def fills(name):
            row = next(r for r in range(2, ws.max_row + 1) if str(ws.cell(r, 4).value or "").endswith(name))
            return [ws.cell(row, c).fill.fgColor.rgb[-6:] if ws.cell(row, c).fill.fill_type else None
                    for c in range(1, 9)]

        self.assertEqual(fills(RV_A), ["FCE4EC"] * 6 + [None, None])   # 展開が済: A〜F をピンク
        self.assertEqual(fills(FUNC_A), ["D9D9D9"] * 7 + [None])       # 捺印が済: A〜G をグレー

    def test_excluded_rows_are_not_listed(self):
        self.set_status(FUNC_A, 対象="除外")
        run("report", "-d", self.dfile)
        table, text, _ = self.sheet()
        self.assertFalse(any(FUNC_A in r[3] for r in table))


class RequestPathTest(unittest.TestCase):
    def rec(self, teams_rel):
        return Record(teams_rel=teams_rel)

    def test_quarter_at_end_of_root(self):
        d = SimpleNamespace(quarter="2026_4Q", teams_root=PureWindowsPath(r"C:\Users\u\会社\チーム - ドキュメント\2026_4Q"))
        self.assertEqual(request_path(self.rec("案件D/アイテム1/040.設計/a.xlsx"), d),
                         "2026_4Q\\案件D\\アイテム1\\040.設計\\a.xlsx")

    def test_quarter_in_teams_dir(self):
        d = SimpleNamespace(quarter="2026_4Q", teams_root=Path("/teams"))
        self.assertEqual(request_path(self.rec("案件D/2026_4Q/040.設計/a.xlsx"), d), "2026_4Q\\040.設計\\a.xlsx")

    def test_no_quarter(self):
        d = SimpleNamespace(quarter="", teams_root=Path("/teams"))
        self.assertEqual(request_path(self.rec("案件D/040.設計/a.xlsx"), d), "案件D\\040.設計\\a.xlsx")


if __name__ == "__main__":
    unittest.main()
