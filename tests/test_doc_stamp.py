"""stamp でドキュメント本体に押す（設計書の更新履歴・試験の仕様書・成績書の表紙）。"""

import contextlib
import io
import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from nohin.cli import main
from nohin.config import load_config, load_delivery
from nohin.doc_forms import read_cover, read_history
from nohin.manifest import read_manifest
from nohin.xlsx_pictures import placed_pictures, read_pictures
from tests.doc_dummy import put_stamps, tiny_png, write_design_doc, write_test_cover
from tests.scenario_data import (DOC_DESIGN, DOC_UR, DOC_UT, HANDLER, HISTORY, PROJECT, SRC, make_scenario)

try:
    import PIL  # noqa: F401
    HAS_PIL = True
except ImportError:  # 印影を作るのに Pillow が要る
    HAS_PIL = False
needs_pil = unittest.skipUnless(HAS_PIL, "Pillow がないため画像のテストを省略")


def run(*args) -> tuple[int, str]:
    out = io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(out):
        code = main(list(args))
    return code, out.getvalue()


class DocStampBase(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = make_scenario(Path(self.tmp.name) / "scenario", doc_stamp=True)
        self.dfile = str(self.root / "delivery.toml")
        self.src_root = self.root / "src" / PROJECT
        self.cfg = load_config(self.root / "config.toml")

    def tearDown(self):
        self.tmp.cleanup()

    def cmd(self, *args, code=0) -> str:
        got, out = run(*args[:1], "-d", self.dfile, *args[1:])
        self.assertEqual(got, code, out)
        return out

    def collect(self):
        self.cmd("collect")

    def stamp(self, mode="overwrite") -> str:
        return self.cmd("stamp", "--mode", mode)

    def src(self, name) -> Path:
        return self.src_root / SRC[name]

    def rec(self, name):
        delivery = load_delivery(self.dfile, self.cfg)
        return next(r for r in read_manifest(delivery.manifest_path)[0] if r.filename == name)

    def pictures_in(self, name, sheet, box):
        return read_pictures(self.src(name), sheet, box)


@needs_pil
class HistoryStampTest(DocStampBase):
    def test_stamps_last_version_only(self):
        self.collect()
        out = self.stamp()
        self.assertIn("更新履歴 2 番目の版 担当", out)
        res = read_history(self.src(DOC_DESIGN), self.cfg.doc_stamp)
        pics = placed_pictures(self.src(DOC_DESIGN), "更新履歴")
        self.assertEqual(len(pics), 1)
        r1, c1, r2, c2 = res.target.stamp.box
        self.assertTrue(r1 <= pics[0].center[0] <= r2 and c1 <= pics[0].center[1] <= c2)
        r = self.rec(DOC_DESIGN)
        self.assertEqual((r.st_self, r.handler, r.stamp_date), ("済", HANDLER, "2026-12-09"))
        self.assertEqual(r.stamp_sheet, "更新履歴")
        self.stamp()                                                            # 成績書の仕様書側を写す
        self.assertIn("押すファイル・済にできるファイルがない", self.stamp())   # 二重に押さない
        self.assertEqual(len(placed_pictures(self.src(DOC_DESIGN), "更新履歴")), 1)

    def test_clip_stamp_counts_as_stamped(self):
        frames = write_design_doc(self.src(DOC_DESIGN), HISTORY, pattern=2)["frames"]
        put_stamps(self.src(DOC_DESIGN), "更新履歴", [frames[1]])
        self.collect()
        out = self.stamp("list")
        self.assertIn("済にできる", out)
        self.stamp()
        self.assertEqual(self.rec(DOC_DESIGN).st_self, "済")
        self.assertEqual(len(placed_pictures(self.src(DOC_DESIGN), "更新履歴")), 1)

    def test_mark_on_second_row_counts_as_stamped(self):
        """結合されていない捺印欄の、2行目に中心がある印影も押してあるとみなす。"""
        r1, c1, r2, c2 = write_design_doc(self.src(DOC_DESIGN), HISTORY)["frames"][1]
        put_stamps(self.src(DOC_DESIGN), "更新履歴", [(r2, c1, r2, c2)], size_pt=8)
        self.collect()
        self.assertIn("済にできる", self.stamp("list"))

    def test_new_version_after_redo(self):
        """納品後に版を足して日付を入れる →「やり直し」自社捺印から → 新しい版に押す。"""
        self.collect()
        self.stamp()
        write_design_doc(self.src(DOC_DESIGN), HISTORY + [("2026/12/20", "1.2", HANDLER)], pattern=2)
        put_stamps(self.src(DOC_DESIGN), "更新履歴",
                   [read_history(self.src(DOC_DESIGN), self.cfg.doc_stamp).versions[1].stamp.box])
        self.collect()
        self.assertEqual(self.rec(DOC_DESIGN).st_self, "済")
        wb = load_workbook(load_delivery(self.dfile, self.cfg).manifest_path)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == DOC_DESIGN)
        ws.cell(row, hm["やり直し"], "自社捺印から")
        wb.save(load_delivery(self.dfile, self.cfg).manifest_path)
        out = self.stamp()
        self.assertIn("更新履歴 3 番目の版 担当", out)
        self.assertEqual((self.rec(DOC_DESIGN).st_self, self.rec(DOC_DESIGN).stamp_date), ("済", "2026-12-20"))
        self.assertEqual(len(placed_pictures(self.src(DOC_DESIGN), "更新履歴")), 2)

    def test_project_without_stamp_documents(self):
        d = self.root / "delivery.toml"
        d.write_text(d.read_text(encoding="utf-8").replace("stamp_documents = true\n", ""), encoding="utf-8")
        self.collect()
        out = self.stamp("list")
        self.assertNotIn("押すドキュメント", out)
        self.assertIn("ドキュメント（手で押す。", out)
        self.stamp()
        self.assertEqual(placed_pictures(self.src(DOC_DESIGN), "更新履歴"), [])
        self.assertEqual(self.rec(DOC_DESIGN).st_self, "未")

    def test_missing_label_is_manual(self):
        write_design_doc(self.src(DOC_DESIGN), HISTORY, stamp_label="担当者印")
        self.collect()
        out = self.stamp("list")
        self.assertIn("手で押す: 更新履歴（更新日付の右上に「担当」のラベルがない）", out)


@needs_pil
class CoverStampTest(DocStampBase):
    def cover(self, name):
        return read_cover(self.src(name), self.cfg.doc_stamp)

    def test_spec_then_report(self):
        """仕様書を押す → 成績書の成績書側を押し、仕様書側に仕様書の印影を同じ大きさで写す。"""
        self.collect()
        out = self.stamp()
        spec = self.cover(DOC_UT).sides["仕様書側"]
        self.assertEqual(self.rec(DOC_UT).st_self, "済")
        for role in ("作成", "承認"):
            self.assertEqual(len(self.pictures_in(DOC_UT, "表紙", spec.frames[role].box)), 1, role)
        self.assertEqual(self.pictures_in(DOC_UT, "表紙", spec.frames["審査"].box), [])
        # 1回目: 成績書は成績書側だけ押し、仕様書側は「まだ押せない」で未のまま
        self.assertIn("押したが、残りの欄があるため自社捺印を未のままにした行: 1 件", out)
        self.assertEqual(self.rec(DOC_UR).st_self, "未")
        # 2回目: 仕様書側に写して済
        out = self.stamp()
        self.assertEqual(self.rec(DOC_UR).st_self, "済")
        rep = self.cover(DOC_UR)
        for role in ("作成", "承認"):
            copied = self.pictures_in(DOC_UR, "表紙", rep.sides["仕様書側"].frames[role].box)
            original = self.pictures_in(DOC_UT, "表紙", spec.frames[role].box)
            self.assertEqual(len(copied), 1, role)
            self.assertEqual((copied[0].png, copied[0].width_emu, copied[0].height_emu),
                             (original[0].png, original[0].width_emu, original[0].height_emu))
        self.assertEqual(len(placed_pictures(self.src(DOC_UR), "表紙")), 4)

    def test_clip_stamped_spec_is_copied_with_its_size(self):
        boxes = write_test_cover(self.src(DOC_UT), created="2026/11/25")
        put_stamps(self.src(DOC_UT), "表紙", [boxes[("仕様書側", "作成")], boxes[("仕様書側", "承認")]],
                   png=tiny_png((10, 20, 30)), size_pt=32)
        self.collect()
        self.stamp()
        self.assertEqual(self.rec(DOC_UR).st_self, "済")
        copied = self.pictures_in(DOC_UR, "表紙", boxes[("仕様書側", "作成")])
        self.assertEqual((copied[0].png, copied[0].width_emu), (tiny_png((10, 20, 30)), 32 * 12700))

    def test_leftover_slashes_are_cleared(self):
        boxes = write_test_cover(self.src(DOC_UR), report=True, leftover=True, created="2026/12/5")
        self.collect()
        self.assertIn("斜線を消す: 枠", self.stamp("list"))
        self.stamp()
        frames = self.cover(DOC_UR).sides["成績書側"].frames
        self.assertEqual({r: f.diagonal for r, f in frames.items()}, {"作成": False, "審査": True, "承認": False})
        self.assertEqual(len(self.pictures_in(DOC_UR, "表紙", boxes[("成績書側", "作成")])), 1)
        ws = load_workbook(self.src(DOC_UR))["表紙"]
        self.assertEqual(ws.cell(*boxes[("成績書側", "作成")][:2]).border.left.style, "thin")   # ほかの罫線は残る

    def test_integration_report_keeps_approve_empty(self):
        """結合の成績書: 作成だけ押し、承認は斜線を消して空けておく。"""
        ur_sd = "結合試験成績書_S.xlsx"
        ut_sd = "結合試験仕様書_S.xlsx"
        conf = self.root / "config.toml"      # このデータには 080・090 がないので、060・070 に置けるようにする
        text = conf.read_text(encoding="utf-8")
        for code, name in (("060", "結合試験仕様書"), ("070", "結合試験成績書")):
            old = f'name = "{name}"'
            i = text.index(old)
            j = text.rindex('process = "', 0, i)
            text = text[:j] + f'process = "{code}"\n' + text[i:]
        conf.write_text(text, encoding="utf-8")
        base = self.src(DOC_UR).parent
        shutil.move(self.src(DOC_UR), base / ur_sd)
        spec_dir = self.src(DOC_UT).parent
        self.src(DOC_UT).unlink()
        write_test_cover(spec_dir / ut_sd, level="SD", created="2026/11/25")
        boxes = write_test_cover(base / ur_sd, level="SD", report=True, leftover=True, created="2026/12/5")
        self.collect()
        self.stamp()
        self.stamp()
        res = read_cover(base / ur_sd, self.cfg.doc_stamp)
        frames = res.sides["成績書側"].frames
        self.assertFalse(frames["承認"].diagonal)
        self.assertEqual(read_pictures(base / ur_sd, "表紙", boxes[("成績書側", "承認")]), [])
        self.assertEqual(len(read_pictures(base / ur_sd, "表紙", boxes[("成績書側", "作成")])), 1)
        self.assertEqual(len(read_pictures(base / ur_sd, "表紙", boxes[("仕様書側", "作成")])), 1)
        self.assertEqual(read_pictures(base / ur_sd, "表紙", boxes[("仕様書側", "承認")]), [])
        self.assertEqual(self.rec(ur_sd).st_self, "済")

    def test_spec_not_found_is_manual(self):
        self.src(DOC_UT).unlink()
        self.collect()
        out = self.stamp("list")
        self.assertIn("手で押す: 仕様書側 作成・承認（仕様書が見つからない（単体試験仕様書_S））", out)

    def test_no_created_date_waits(self):
        write_test_cover(self.src(DOC_UT), created=None)
        self.collect()
        out = self.stamp("list")
        self.assertIn("まだ押せない: 仕様書側 作成（変更履歴の日付が入っていない）", out)


if __name__ == "__main__":
    unittest.main()
