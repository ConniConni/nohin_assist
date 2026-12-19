"""バックアップの削除（cleanup）のテスト。規則どおりの1案件を「完了」まで進めてから動かす。"""

import os
import shutil
import stat
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

from nohin import cleanup
from nohin.config import load_delivery
from nohin.manifest import read_manifest
from tests.dummy import make_clean_project, make_demo
from tests.test_deliver import run

STATUSES = ("指摘展開", "自社捺印", "取引先送付", "取引先捺印")


class CleanupTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        """完了した納品を1つ作り、テストごとに同じ場所へ写して使う（管理表に絶対パスが入るため）。"""
        cls.tmp = tempfile.TemporaryDirectory()
        base = Path(cls.tmp.name).resolve()
        cls.root, cls.saved = base / "run", base / "saved"
        config = (make_demo(base / "demo") / "config.toml").read_text(encoding="utf-8")
        src = make_clean_project(cls.root / "src" / "案件X", codes=("040",))
        (cls.root / "config.toml").write_text(config, encoding="utf-8")
        cls.dpath = cls.root / "delivery.toml"
        cls.dpath.write_text(
            f'[delivery]\nname = "X"\nwork_dir = "work"\ndest_root = "{(cls.root / "dest").as_posix()}"\n'
            f'[[projects]]\nname = "案件X"\nroot = "{src.as_posix()}"\n', encoding="utf-8")
        cls.mpath = load_delivery(cls.dpath).manifest_path
        cls.backup = cls.mpath.parent / "_backup"
        cls.dest = cls.root / "dest"

        run("collect", "-d", str(cls.dpath))
        cls.edit_all({h: "済" for h in STATUSES}, only="未")
        old = cls.dest / read_manifest(cls.mpath)[0][0].dest_rel
        old.parent.mkdir(parents=True)
        old.write_bytes(b"old version")                        # 上書きの退避（バックアップ先）を作る
        code, out = run("deliver", "-d", str(cls.dpath), "--mode", "overwrite")
        assert code == 0 and "判定: 完了" in out, out
        shutil.copytree(cls.root, cls.saved)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def setUp(self):
        shutil.rmtree(self.root)
        shutil.copytree(self.saved, self.root)

    # ---- 補助
    @classmethod
    def edit_all(cls, values, only=None, first=False):
        wb = load_workbook(cls.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        for row in range(2, 3 if first else ws.max_row + 1):
            for h, v in values.items():
                if only is None or ws.cell(row, hm[h]).value == only:
                    ws.cell(row, hm[h], v)
        wb.save(cls.mpath)

    def cleanup(self, mode="list"):
        return run("cleanup", "-d", str(self.dpath), "--mode", mode)

    def snapshot(self):
        return {str(p): (p.read_bytes(), p.stat().st_mtime_ns) for p in self.root.rglob("*") if p.is_file()}

    def assert_refused(self, text, code=1, modes=("list", "delete")):
        before = self.snapshot()
        for mode in modes:
            got, out = self.cleanup(mode)
            self.assertEqual(got, code, out)
            self.assertIn(text, out)
            self.assertEqual(self.snapshot(), before)

    # ---- list
    def test_list_changes_nothing(self):
        before = self.snapshot()
        code, out = self.cleanup()
        self.assertEqual(code, 0, out)
        self.assertIn("消すバックアップ: 1 フォルダ（ファイル 2 件", out)
        self.assertIn("_納品コピー", out)
        self.assertIn("元に戻せません", out)
        self.assertEqual(self.snapshot(), before)

    # ---- 止める
    def test_incomplete_refuses(self):
        self.edit_all({"納品コピー": "未"}, first=True)
        self.assert_refused("判定が「未完了」")

    def test_pending_redo_refuses(self):
        self.edit_all({"やり直し": "納品コピーから"}, first=True)
        self.assert_refused("「やり直し」が残っている行が 1 件")

    def test_open_manifest_refuses(self):
        (self.mpath.parent / f"~${self.mpath.name}").touch()
        self.assert_refused("開かれています", code=2, modes=("delete",))

    def test_rechecks_destination_by_content(self):
        """保存済みのサマリーが「完了」でも、納品先の中身が変わっていれば止まる（サイズが同じで、設定が false でも）。"""
        conf = self.root / "config.toml"
        text = conf.read_text(encoding="utf-8")
        self.assertIn("[deliver]", text)
        lines = [ln for ln in text.splitlines() if not ln.startswith("verify_hash_on_report")]
        conf.write_text("\n".join(lines).replace("[deliver]", "[deliver]\nverify_hash_on_report = false"), encoding="utf-8")
        self.assertEqual(load_workbook(self.mpath)["サマリー"]["B4"].value, "完了")
        dest = self.dest / read_manifest(self.mpath)[0][0].dest_rel
        dest.write_bytes(b"x" * dest.stat().st_size)
        self.assert_refused("判定が「未完了」")

    # ---- delete
    def test_delete(self):
        self.assertTrue(any(r.backup for r in read_manifest(self.mpath)[0]))
        before = self.snapshot()
        logs = set((self.mpath.parent / "_log").iterdir())
        code, out = self.cleanup("delete")
        self.assertEqual(code, 0, out)
        self.assertIn("消しました: 1 フォルダ（ファイル 2 件", out)
        self.assertFalse(self.backup.exists())
        after = self.snapshot()
        for p, v in before.items():                            # 管理表とバックアップのほかは変わらない
            if Path(p) != self.mpath and self.backup not in Path(p).parents:
                self.assertEqual(after.get(p), v, p)
        new_logs = set((self.mpath.parent / "_log").iterdir()) - logs
        self.assertEqual([p.name.split("_")[0] for p in new_logs], ["cleanup-delete"])

        records, _ = read_manifest(self.mpath)
        self.assertEqual({r.backup for r in records}, {""})
        self.assertEqual({r.st_copy for r in records}, {"済"})
        rows = {r[0]: r[1] for r in load_workbook(self.mpath)["サマリー"].iter_rows(values_only=True)}
        self.assertEqual((rows["判定"], rows["バックアップ（_backup）"]), ("完了", "0 件"))

        code, out = run("restore", "-d", str(self.dpath), "1")  # 消したあとの restore は断る
        self.assertEqual(code, 1)
        self.assertIn("バックアップがありません", out)
        code, out = self.cleanup("delete")
        self.assertEqual(code, 0, out)
        self.assertIn("消すバックアップはありません", out)

    def test_keeps_what_is_not_ours(self):
        other = self.backup / "20261201-100000_納品コピー" / "納品管理表_別の納品.xlsx"
        hand = self.backup / "手で残した控え" / self.mpath.name
        for p in (other, hand):
            p.parent.mkdir()
            p.write_bytes(b"keep")
        outside = self.root / "outside"
        outside.mkdir()
        (outside / self.mpath.name).write_bytes(b"keep")
        link = self.backup / "20261201-110000_collect"
        try:
            link.symlink_to(outside, target_is_directory=True)
        except OSError:                                        # Windows は権限がないとリンクを作れない
            link = None
        code, out = self.cleanup("delete")
        self.assertEqual(code, 0, out)
        self.assertIn("別の納品のバックアップかもしれない", out)
        self.assertIn("ツールが作ったバックアップの名前ではない", out)
        for p in (other, hand, outside / self.mpath.name):
            self.assertEqual(p.read_bytes(), b"keep")
        self.assertEqual(len(list(self.backup.iterdir())), 3 if link else 2)

    def test_linked_backup_root_refuses(self):
        real = self.root / "real_backup"
        self.backup.rename(real)
        try:
            self.backup.symlink_to(real, target_is_directory=True)
        except OSError:
            self.skipTest("リンクを作れない")
        self.assert_refused("_backup がリンク")

    def test_read_only_files(self):
        for p in self.backup.rglob("*"):
            if p.is_file():
                p.chmod(stat.S_IREAD)
        real = os.unlink

        def windows_unlink(path, *args, **kw):                 # Windows と同じく、読み取り専用のファイルは消せない
            if not os.stat(path, dir_fd=kw.get("dir_fd")).st_mode & stat.S_IWRITE:
                raise PermissionError(path)
            return real(path, *args, **kw)

        with mock.patch("os.unlink", windows_unlink):
            code, out = self.cleanup("delete")
        self.assertEqual(code, 0, out)
        self.assertFalse(self.backup.exists())

    def test_failure_continues_and_can_be_rerun(self):
        first = next(self.backup.iterdir())
        second = self.backup / "20991231-235959_collect"
        second.mkdir()
        shutil.copy2(self.mpath, second)
        real = shutil.rmtree

        def locked(path, *args, **kw):
            if first in Path(path).parents:
                raise PermissionError("使用中")
            return real(path, *args, **kw)

        with mock.patch.object(cleanup.shutil, "rmtree", locked):
            code, out = self.cleanup("delete")
        self.assertEqual(code, 1, out)
        self.assertIn("消せなかったフォルダ: 1 件", out)
        self.assertFalse(second.exists())
        self.assertTrue((first / self.mpath.name).is_file())   # 管理表の控えが残り、次の実行で見分けられる
        self.assertTrue(any(r.backup for r in read_manifest(self.mpath)[0]))  # 残ったバックアップの記録は消さない
        code, out = self.cleanup("delete")
        self.assertEqual(code, 0, out)
        self.assertFalse(self.backup.exists())


if __name__ == "__main__":
    unittest.main()
