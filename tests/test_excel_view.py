"""納品先の Excel の表示（倍率 100%・A1）を VBA で整える（deliver.excel_view_script）のテスト。

VBA（cscript）は Mac では動かないので、run_script を「openpyxl で表示を整えて保存し直す」偽物に差し替える。
"""

import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import Workbook, load_workbook

from nohin import deliver as deliver_mod
from nohin import fileops
from nohin.config import load_config
from nohin.deliver import CAT_COPY, DIFF, NEW, SAME, Item, _wants_view_fix
from nohin.excel_view import RunResult, ViewScriptError, _chunks, needs_fix, view_problems
from nohin.model import Record
from tests import test_deliver as td
from tests.test_deliver import CL_DIFF, CL_NEW, DOC_SAME, run

# test_deliver の demo の準備と補助だけを借りる（test_deliver のテストはここでは流さない）
DemoBase = type("DemoBase", (unittest.TestCase,),
                {k: v for k, v in td.DeliverTest.__dict__.items() if not k.startswith("test_")})


def write_xlsx(p: Path, zoom: int | None = None, top_left: str | None = None, active: str | None = None,
               hidden_zoom: int | None = None) -> Path:
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "表紙"
    ws["A1"] = "x"
    if zoom is not None:
        ws.sheet_view.zoomScale = zoom
    if top_left is not None:
        ws.sheet_view.topLeftCell = top_left
    if active is not None:
        ws.sheet_view.selection[0].activeCell = active
        ws.sheet_view.selection[0].sqref = active
    if hidden_zoom is not None:
        h = wb.create_sheet("隠し")
        h.sheet_state = "hidden"
        h.sheet_view.zoomScale = hidden_zoom
    wb.save(p)
    return p


def normalize(p: Path, mark: str = "整えた") -> None:
    """VBA の代わり: 全シートを倍率 100%・A1 にして保存し直す（中身のバイト列は変わる）。"""
    wb = Workbook()
    wb.active["A1"] = mark
    wb.save(p)


class ViewProblemsTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_default_is_ok(self):
        p = write_xlsx(self.dir / "a.xlsx")
        self.assertEqual(view_problems(p), [])
        self.assertFalse(needs_fix(p))

    def test_zoom_scroll_and_selection(self):
        p = write_xlsx(self.dir / "a.xlsx", zoom=85, top_left="C10", active="D12")
        self.assertEqual(view_problems(p), ["表紙: 倍率 85%", "表紙: 左上 C10", "表紙: 選択 D12"])
        self.assertTrue(needs_fix(p))

    def test_hidden_sheet_is_ignored(self):
        p = write_xlsx(self.dir / "a.xlsx", hidden_zoom=70)
        self.assertEqual(view_problems(p), [])

    def test_xls_cannot_be_read_and_is_always_passed(self):
        p = self.dir / "a.xls"
        p.write_bytes(b"old format")
        self.assertIsNone(view_problems(p))
        self.assertTrue(needs_fix(p))

    def test_not_excel(self):
        p = self.dir / "a.pdf"
        p.write_bytes(b"pdf")
        self.assertFalse(needs_fix(p))

    def test_broken_xlsx(self):
        p = self.dir / "a.xlsx"
        p.write_bytes(b"dummy")
        self.assertEqual(view_problems(p), ["中を読めません（BadZipFile）"])

    def test_xls_is_passed_only_when_copied(self):
        p = self.dir / "a.xls"
        p.write_bytes(b"old format")
        for state, want in ((NEW, True), (DIFF, True), (SAME, False)):
            self.assertEqual(_wants_view_fix(Item(Record(), CAT_COPY, state=state), p), want, state)

    def test_same_xlsx_is_passed_until_vba_has_run(self):
        p = write_xlsx(self.dir / "a.xlsx", zoom=85)
        self.assertTrue(_wants_view_fix(Item(Record(), CAT_COPY, state=SAME), p))
        self.assertFalse(_wants_view_fix(Item(Record(dest_hash="h"), CAT_COPY, state=SAME), p))

    def test_chunks_split_long_command_lines(self):
        files = [Path("C:/" + "あ" * 200 + f"{i}.xlsx") for i in range(400)]
        chunks = _chunks(Path("C:/fix.vbs"), files)
        self.assertGreater(len(chunks), 1)
        self.assertEqual(sum(len(c) for c in chunks), 400)
        self.assertTrue(all(sum(len(a) + 3 for a in c) < 30000 for c in chunks))


class DeliverViewTest(DemoBase):
    """test_deliver の demo に、VBA の設定と、倍率が 85% の Excel を足して deliver する。"""

    def setUp(self):
        super().setUp()
        self.script = self.demo / "fix.vbs"
        self.script.write_text("' dummy", encoding="utf-8")
        cfg_path = self.demo / "config.toml"
        text = cfg_path.read_text(encoding="utf-8")
        cfg_path.write_text(text.replace("[deliver]\n", "[deliver]\nexcel_view_script = 'fix.vbs'\n", 1),
                            encoding="utf-8")
        self.assertEqual(load_config(cfg_path).excel_view_script, self.script.resolve())
        self.src_new = Path(self.rec(CL_NEW).src)
        write_xlsx(self.src_new, zoom=85)
        (self.dest / CL_DIFF).unlink()  # check で止まらないように
        self.calls: list[list[Path]] = []
        self.broken: set[str] = set()  # VBA が整えられないファイル名

        def fake_run(script, files):
            self.calls.append(list(files))
            for f in files:
                if f.name not in self.broken:
                    normalize(f)
            return RunResult(1, [0])

        patches = [mock.patch.object(deliver_mod, "run_script", side_effect=fake_run),
                   mock.patch.object(deliver_mod, "check_runnable")]
        for p in patches:
            p.start()
            self.addCleanup(p.stop)

    def test_list_shows_estimate_and_changes_nothing(self):
        code, out = self.deliver("list")
        self.assertEqual(code, 0, out)
        self.assertIn("VBA で整える見込み:", out)
        self.assertEqual(self.calls, [])

    def test_check_fixes_once_and_records_dest_hash(self):
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        self.assertEqual(len(self.calls), 1)  # まとめて1回
        dest = self.dest / CL_NEW
        self.assertIn(dest.resolve(), [f.resolve() for f in self.calls[0]])
        self.assertEqual(view_problems(dest), [])
        r = self.rec(CL_NEW)
        self.assertEqual(r.st_copy, "済")
        self.assertEqual(r.copy_hash, fileops.sha256_of(self.src_new))   # 原本のハッシュ
        self.assertEqual(r.dest_hash, fileops.sha256_of(dest))           # 整えたあとの納品先
        self.assertNotEqual(r.copy_hash, r.dest_hash)
        self.assertEqual(view_problems(self.src_new), ["表紙: 倍率 85%"])  # 原本は変えない

    def test_second_run_treats_fixed_dest_as_same(self):
        self.assertEqual(self.deliver("check")[0], 0)
        self.calls.clear()
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        self.assertNotIn("1件もコピーせずに止めました", out)
        self.assertIn("内容が違う 0 件", out)
        self.assertEqual(self.calls, [])  # 整っているので VBA は呼ばない
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        new_rows = [i for i in self.issues() if CL_NEW.split("/")[-1] in i[4] or CL_NEW in i[4]]
        self.assertFalse([i for i in new_rows if "内容違い" in i[2]], new_rows)

    def test_changed_original_is_detected_again(self):
        self.assertEqual(self.deliver("check")[0], 0)
        write_xlsx(self.src_new, zoom=75)
        code, out = self.deliver("check")
        self.assertEqual(code, 1, out)  # 原本が変わったので「内容が違う」になる
        self.assertIn("1件もコピーせずに止めました", out)

    def test_still_unfixed_after_vba_warns_and_is_not_retried(self):
        name = CL_NEW.split("/")[-1]
        self.broken.add(name)
        real = deliver_mod.run_script.side_effect

        def resave_only(script, files):  # 保存し直す（バイト列は変わる）が、倍率は 85% のまま
            for f in files:
                if f.name == name:
                    write_xlsx(f, zoom=85)
                    wb = load_workbook(f)
                    wb.active["B1"] = "保存し直した"
                    wb.save(f)
            return real(script, files)

        deliver_mod.run_script.side_effect = resave_only
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        self.assertIn("VBA のあとも表示が整っていないように見えます（表紙: 倍率 85%）", out)
        r = self.rec(CL_NEW)
        self.assertEqual(r.st_copy, "済")
        self.assertEqual(r.dest_hash, fileops.sha256_of(self.dest / CL_NEW))
        # 次の check は止まらず、VBA にも渡さない
        self.calls.clear()
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.calls, [])

    def test_script_error_marks_ng(self):
        deliver_mod.run_script.side_effect = ViewScriptError("cscript がありません")
        code, out = self.deliver("check")
        self.assertEqual(code, 1, out)
        self.assertIn("表示を整えられません: cscript がありません", out)
        self.assertEqual(self.rec(CL_NEW).st_copy, "NG")

    def test_redo_copy_clears_dest_hash(self):
        self.assertEqual(self.deliver("check")[0], 0)
        self.edit(CL_NEW.split("/")[-1], **{"やり直し": "納品コピーから"})
        run("report", "-d", self.dfile)
        r = self.rec(CL_NEW)
        self.assertEqual((r.st_copy, r.copy_hash, r.dest_hash), ("未", "", ""))


class NotWindowsTest(DemoBase):
    def test_stops_before_copying_when_not_windows(self):
        (self.demo / "fix.vbs").write_text("' dummy", encoding="utf-8")
        cfg_path = self.demo / "config.toml"
        text = cfg_path.read_text(encoding="utf-8")
        cfg_path.write_text(text.replace("[deliver]\n", "[deliver]\nexcel_view_script = 'fix.vbs'\n", 1),
                            encoding="utf-8")
        (self.dest / CL_DIFF).unlink()
        with mock.patch("nohin.excel_view.os.name", "posix"):
            code, out = self.deliver("check")
        self.assertEqual(code, 2, out)
        self.assertIn("Windows でだけ使えます", out)
        self.assertFalse((self.dest / CL_NEW).exists())


if __name__ == "__main__":
    unittest.main()
