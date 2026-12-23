"""納品先の Excel の表示を VBA で整える（deliver.excel_view_script）のテスト。

VBA（cscript）は Mac では動かないので、run_script を「中身を変えて保存し直す」偽物に差し替える。
"""

import os
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from nohin import deliver as deliver_mod
from nohin import excel_view, fileops
from nohin.config import load_config
from nohin.excel_view import ViewScriptError
from nohin.manifest import read_manifest
from tests import test_deliver as td
from tests.test_deliver import CL_DIFF, CL_NEW, DOC_SAME, run

# test_deliver の demo の準備と補助だけを借りる（test_deliver のテストはここでは流さない）
DemoBase = type("DemoBase", (unittest.TestCase,),
                {k: v for k, v in td.DeliverTest.__dict__.items() if not k.startswith("test_")})
NEW_NAME = CL_NEW.split("/")[-1]


class RunScriptTest(unittest.TestCase):
    def test_calls_once_with_all_files(self):
        with mock.patch.object(excel_view.subprocess, "run", return_value=mock.Mock(returncode=0)) as m:
            self.assertEqual(excel_view.run_script(Path("fix.vbs"), [Path("a b.xlsx"), Path("c.xls")]), [0])
        m.assert_called_once_with(["cscript", "//nologo", "fix.vbs", "a b.xlsx", "c.xls"], check=False)

    def test_splits_only_long_command_lines(self):
        files = [Path("C:/" + "あ" * 200 + f"{i}.xlsx") for i in range(400)]
        chunks = excel_view._chunks(Path("C:/fix.vbs"), files)
        self.assertGreater(len(chunks), 1)
        self.assertEqual([x for c in chunks for x in c], [str(f) for f in files])
        self.assertTrue(all(sum(len(a) + 3 for a in c) < 30000 for c in chunks))


class DeliverViewTest(DemoBase):
    def setUp(self):
        super().setUp()
        script = self.demo / "fix.vbs"
        script.write_text("' dummy", encoding="utf-8")
        cfg_path = self.demo / "config.toml"
        text = cfg_path.read_text(encoding="utf-8")
        cfg_path.write_text(text.replace("[deliver]\n", "[deliver]\nexcel_view_script = 'fix.vbs'\n", 1),
                            encoding="utf-8")
        self.assertEqual(load_config(cfg_path).excel_view_script, script.resolve())
        self.src_new = Path(self.rec(CL_NEW).src)
        (self.dest / CL_DIFF).unlink()  # check で止まらないように
        self.calls: list[list[str]] = []
        self.run_script = mock.patch.object(deliver_mod, "run_script", side_effect=self.fake_vba).start()
        self.runnable = mock.patch.object(deliver_mod, "check_runnable").start()
        self.addCleanup(mock.patch.stopall)

    def fake_vba(self, script, files):
        self.calls.append([f.name for f in files])
        for f in files:
            f.write_bytes(f.read_bytes() + b"+vba")
        return [0]

    def check_ok(self):
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        return out

    def test_list_does_not_call(self):
        code, out = self.deliver("list")
        self.assertEqual(code, 0, out)
        self.assertIn("整える納品先の Excel: 25 件", out)
        self.assertEqual(self.calls, [])

    def test_passes_copied_files_once_and_keeps_original(self):
        before = self.src_new.read_bytes()
        self.check_ok()
        self.assertEqual(len(self.calls), 1)
        self.assertIn(NEW_NAME, self.calls[0])
        self.assertEqual(self.src_new.read_bytes(), before)
        r = self.rec(CL_NEW)
        self.assertEqual((r.st_copy, r.copy_hash, r.dest_hash),
                         ("済", fileops.sha256_of(self.src_new), fileops.sha256_of(self.dest / CL_NEW)))
        self.assertNotEqual(r.copy_hash, r.dest_hash)

    def test_second_run_is_same_and_report_has_no_warning(self):
        self.check_ok()
        self.calls.clear()
        self.assertIn("内容が違う 0 件", self.check_ok())
        self.assertEqual(self.calls, [])
        run("report", "-d", self.dfile)
        self.assertNotIn("納品先の内容違い", self.cats())

    def test_redo_without_change_does_not_stop(self):
        self.check_ok()
        self.calls.clear()
        self.edit(NEW_NAME, **{"やり直し": "納品コピーから"})
        self.check_ok()
        self.assertEqual(self.rec(CL_NEW).st_copy, "済")
        self.assertEqual(self.calls, [])

    def test_changed_original_or_dest_is_diff(self):
        for path, data in ((self.src_new, b"changed"), (self.dest / CL_NEW, b"by hand")):
            with self.subTest(path=path):
                self.deliver("overwrite")
                path.write_bytes(data)
                self.assertEqual(self.deliver("check")[0], 1)

    def test_overwrite_after_change_passes_only_that_file(self):
        self.check_ok()
        self.src_new.write_bytes(b"changed")
        self.calls.clear()
        code, out = self.deliver("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.calls, [[NEW_NAME]])
        self.assertEqual((self.dest / CL_NEW).read_bytes(), b"changed+vba")

    def test_failure_is_ng_and_passed_again(self):
        def half(script, files):  # 1つ目だけ保存して落ちる
            self.fake_vba(script, files[:1])
            return [1]

        for effect in (ViewScriptError("cscript がありません"), half):
            with self.subTest(effect=effect):
                self.run_script.side_effect = effect
                code, out = self.deliver("check")
                self.assertEqual(code, 1, out)
                self.assertIn("表示を整えられません", out)
                self.assertEqual(self.rec(CL_NEW).st_copy, "NG")
        self.assertEqual(self.rec(DOC_SAME).st_copy, "済")  # 保存できた行
        self.run_script.side_effect = self.fake_vba
        self.calls.clear()
        self.check_ok()
        self.assertEqual(len(self.calls[0]), 24)
        self.assertEqual(self.rec(CL_NEW).st_copy, "済")

    def test_not_saved_is_warned(self):
        self.run_script.side_effect = lambda script, files: [0]
        self.assertIn("VBA のあとも中身が変わっていません", self.check_ok())

    def test_read_only_original(self):
        self.src_new.chmod(0o444)
        self.check_ok()
        self.assertTrue(os.access(self.dest / CL_NEW, os.W_OK))
        self.assertFalse(os.access(self.src_new, os.W_OK))

    def test_own_teams_gets_original(self):
        p = Path(self.dfile)
        p.write_text(p.read_text(encoding="utf-8").replace("[delivery]\n", '[delivery]\nown_teams_root = "own"\n', 1),
                     encoding="utf-8")
        blocked = self.demo / "own" / CL_NEW  # 1件だけ自社の Teams に置けない
        for r in read_manifest(self.mpath)[0]:
            if r.dest_rel:
                (self.demo / "own" / r.dest_rel).parent.mkdir(parents=True, exist_ok=True)
        real = deliver_mod._place_own

        def place(it, *args):
            if it.rec.dest_rel == CL_NEW and not blocked.exists() and not self.calls:
                raise fileops.CopyError("置けない")
            return real(it, *args)

        with mock.patch.object(deliver_mod, "_place_own", side_effect=place):
            self.assertEqual(self.deliver("check")[0], 1)
            self.assertEqual(self.rec(CL_NEW).st_copy, "NG")
            self.assertIn(NEW_NAME, self.calls[0])  # 納品先は整えておく
            self.check_ok()
        self.assertEqual(len(self.calls), 1)
        self.assertEqual(blocked.read_bytes(), self.src_new.read_bytes())
        self.assertNotEqual(blocked.read_bytes(), (self.dest / CL_NEW).read_bytes())
        self.assertIn("自社 Teams: 新規 0 件 / 同じ内容 25 件", self.check_ok())

    def test_not_windows_stops_before_copying(self):
        self.runnable.side_effect = excel_view.check_runnable
        # os.name を直接変えると pathlib にも効き、Windows では Path を作れなくなる。excel_view から見える os だけを変える
        with mock.patch.object(excel_view, "os", SimpleNamespace(name="posix")):
            code, out = self.deliver("check")
        self.assertEqual(code, 2, out)
        self.assertIn("Windows でだけ使えます", out)
        self.assertFalse((self.dest / CL_NEW).exists())


if __name__ == "__main__":
    unittest.main()
