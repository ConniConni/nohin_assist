"""管理表の「やり直し」列（nohin/redo.py）のテスト。"""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from nohin.cli import main
from nohin.manifest import read_manifest
from nohin.model import ST_DONE, ST_NA, ST_TODO, Record
from nohin.redo import reset_row
from tests.scenario_data import DOC_DESIGN, DOC_UT, make_scenario

MANIFEST = "work/納品管理表_シナリオ納品.xlsx"


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


def done_row(**kw) -> Record:
    r = Record(filename="x.xlsx", st_share=ST_NA, st_self=ST_DONE, st_send=ST_DONE, st_partner=ST_DONE,
               st_copy=ST_DONE, self_at="t", send_at="t", send_size="10", send_mtime="t", pull_at="t",
               copy_at="t", copy_hash="h")
    for k, v in kw.items():
        setattr(r, k, v)
    return r


class ResetRowTest(unittest.TestCase):
    def test_each_choice_resets_from_that_step(self):
        cases = {
            "自社捺印から": (ST_TODO, ST_TODO, ST_TODO, ST_TODO),
            "送付から": (ST_DONE, ST_TODO, ST_TODO, ST_TODO),
            "取り込みから": (ST_DONE, ST_DONE, ST_TODO, ST_TODO),
            "納品コピーから": (ST_DONE, ST_DONE, ST_DONE, ST_TODO),
        }
        for choice, want in cases.items():
            with self.subTest(choice=choice):
                r = done_row(redo=choice)
                reset_row(r, choice)
                self.assertEqual((r.st_self, r.st_send, r.st_partner, r.st_copy), want)
                self.assertEqual(r.redo, "")
                self.assertEqual(r.st_share, ST_NA)

    def test_clears_records_of_reset_steps(self):
        r = done_row()
        reset_row(r, "送付から")
        self.assertEqual((r.send_at, r.send_size, r.send_mtime, r.pull_at, r.copy_at), ("",) * 5)
        self.assertEqual(r.copy_hash, "h")  # VBA で整えた納品先を見分けるために残す
        self.assertEqual(r.self_at, "t")   # 自社捺印は戻していない
        r = done_row()
        reset_row(r, "取り込みから")
        self.assertEqual((r.send_size, r.pull_at), ("10", "t"))   # 送付の記録と取り込み日時は残す

    def test_not_needed_stays(self):
        r = done_row(st_send=ST_NA, st_partner=ST_NA)
        changed = reset_row(r, "自社捺印から")
        self.assertEqual((r.st_self, r.st_send, r.st_partner, r.st_copy), (ST_TODO, ST_NA, ST_NA, ST_TODO))
        self.assertEqual(changed, ["自社捺印", "納品コピー"])


class RedoColumnTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = make_scenario(Path(self.tmp.name) / "s")
        self.dfile = str(self.root / "delivery.toml")
        self.path = self.root / MANIFEST
        code, out = run("collect", "-d", self.dfile)
        self.assertEqual(code, 0, out)

    def tearDown(self):
        self.tmp.cleanup()

    def edit(self, filename, **values):
        wb = load_workbook(self.path)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        for row in range(2, ws.max_row + 1):
            if ws.cell(row, hm["ファイル名"]).value == filename:
                for h, v in values.items():
                    ws.cell(row, hm[h], v)
        wb.save(self.path)

    def recs(self):
        return {r.filename: r for r in read_manifest(self.path)[0]}

    def test_report_resets_only_picked_rows(self):
        self.edit(DOC_DESIGN, 自社捺印="済", 取引先送付="済", 取引先捺印="済", 納品コピー="済")
        self.edit(DOC_UT, 自社捺印="済", 納品コピー="済")
        self.edit(DOC_DESIGN, やり直し="送付から")
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        self.assertIn("やり直し: 1 行のステータスを戻しました", out)
        self.assertIn("取引先送付・取引先捺印・納品コピーを未に", out)
        r = self.recs()
        self.assertEqual((r[DOC_DESIGN].st_self, r[DOC_DESIGN].st_send, r[DOC_DESIGN].st_partner,
                          r[DOC_DESIGN].st_copy, r[DOC_DESIGN].redo), (ST_DONE, ST_TODO, ST_TODO, ST_TODO, ""))
        self.assertEqual((r[DOC_UT].st_self, r[DOC_UT].st_copy), (ST_DONE, ST_DONE))   # ほかの行は変わらない
        backups = list((self.root / "work" / "_backup").glob("*_やり直し/*.xlsx"))
        self.assertEqual(len(backups), 1)
        before = {x.filename: x for x in read_manifest(backups[0])[0]}
        self.assertEqual(before[DOC_DESIGN].redo, "送付から")   # 戻す前の管理表が残る

    def test_list_mode_does_not_write(self):
        self.edit(DOC_UT, 自社捺印="済", 納品コピー="済", やり直し="納品コピーから")
        code, out = run("deliver", "-d", self.dfile, "--mode", "list")
        self.assertEqual(code, 0, out)
        self.assertIn("list なので管理表には書いていません", out)
        r = self.recs()[DOC_UT]
        self.assertEqual((r.st_copy, r.redo), (ST_DONE, "納品コピーから"))

    def test_unknown_value_is_kept(self):
        self.edit(DOC_UT, やり直し="最初から")
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        self.assertIn("「最初から」は選べる値ではない", out)
        self.assertEqual(self.recs()[DOC_UT].redo, "最初から")

    def test_old_manifest_without_column(self):
        wb = load_workbook(self.path)
        ws = wb["管理表"]
        col = [c.value for c in ws[1]].index("やり直し") + 1
        ws.delete_cols(col)
        wb.save(self.path)
        self.assertEqual(self.recs()[DOC_UT].redo, "")
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        ws = load_workbook(self.path)["管理表"]
        heads = [c.value for c in ws[1]]
        self.assertEqual(heads[-1], "やり直し")   # 末尾に足す
        letter = ws.cell(1, len(heads)).column_letter
        self.assertTrue(any(f"{letter}2" in str(dv.sqref) for dv in ws.data_validations.dataValidation))
        # 足した列で選べば戻る
        self.edit(DOC_UT, 自社捺印="済", やり直し="自社捺印から")
        run("report", "-d", self.dfile)
        self.assertEqual(self.recs()[DOC_UT].st_self, ST_TODO)


if __name__ == "__main__":
    unittest.main()
