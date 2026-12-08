"""まだファイルがない行（未着）のテスト。

- collect が、あるはずのドキュメント・レビュー記録表・チェックリストの未着の行を作る
- 管理表に手で足した行（ID が空）も未着の行として読む
- ファイルが置かれたら、collect が未着の行に結び付ける（同じ行が普通の行になる）
"""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import PatternFill

from nohin.cli import main
from nohin.config import ConfigError, load_config, load_delivery
from nohin.manifest import read_manifest
from tests.dummy import cl_name, make_demo, rv_name, touch

REPORT_C = "試験結果報告書_C.xlsx"  # デモで欠けているドキュメント（案件C の 090）
PLANNED_REPORT = "予定:案件C/090/試験結果報告書"


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


class _Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        self.dfile = str(self.demo / "delivery.toml")
        self.delivery = load_delivery(self.dfile, load_config(self.demo / "config.toml"))
        self.mpath = self.delivery.manifest_path
        self.src_c = self.demo / "src" / "案件C"

    def tearDown(self):
        self.tmp.cleanup()

    def collect(self, *extra) -> str:
        code, out = run("collect", "-d", self.dfile, *extra)
        self.assertEqual(code, 0, out)
        return out

    def records(self):
        return read_manifest(self.mpath)[0]

    def rec(self, rid):
        return next(r for r in self.records() if r.id == rid)

    def sheet(self):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        return wb, ws, {c.value: c.column for c in ws[1]}

    def row_of(self, rid) -> int:
        _, ws, hm = self.sheet()
        return next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ID"]).value == rid)

    def set_cells(self, row, **values):
        wb, ws, hm = self.sheet()
        for header, v in values.items():
            ws.cell(row, hm[header], v)
        wb.save(self.mpath)

    def issues(self, category="未着"):
        ws = load_workbook(self.mpath)["警告"]
        return [row[3] for row in ws.iter_rows(min_row=2, values_only=True) if row[2] == category]

    def cell(self, rid, header):
        _, ws, hm = self.sheet()
        return ws.cell(self.row_of(rid), hm[header]).value

    def hand_ids(self):
        return [r.id for r in self.records() if r.id.startswith("予定:手入力/")]


class PlannedRowsTest(_Base):
    def test_missing_document_becomes_planned_row_and_binds(self):
        out = self.collect()
        self.assertIn("未着）を 3 件足しました", out)
        r = self.rec(PLANNED_REPORT)
        self.assertTrue(r.planned)
        self.assertEqual((r.process, r.kind, r.doc_name, r.filename, r.target), ("090", "ドキュメント", "試験結果報告書",
                                                                                "", "自動"))
        self.assertEqual((r.st_self, r.st_copy), ("未", "未"))
        self.assertIn("まだファイルがありません: 工程 090 試験結果報告書", self.issues())
        self.assertEqual(self.issues("ドキュメントなし"), [])  # 未着の行があるので「ドキュメントなし」とは重ねない

        row = self.row_of(PLANNED_REPORT)
        self.set_cells(row, **{"備考": "12/10 に届く予定"})
        touch(self.src_c / "090.SD消化" / REPORT_C)
        out = self.collect()
        self.assertIn("うち未着の行に結び付けた 1 件", out)
        rid = f"案件C/090.SD消化/{REPORT_C}"  # 未着の行が普通の行になる
        self.assertEqual(self.cell(rid, "備考"), "12/10 に届く予定")  # 人が書いた備考は残す
        rows = [r for r in self.records() if r.filename == REPORT_C or r.id == PLANNED_REPORT]
        self.assertEqual(len(rows), 1)
        self.assertFalse(rows[0].planned)
        self.assertNotIn("まだファイルがありません: 工程 090 試験結果報告書", self.issues())

    def test_review_sides_and_missing_pair(self):
        # 案件C の 070 の社内の記録表・チェックリストをまだ置いていない
        base = self.src_c / "070.UD消化" / "成果物" / "内部Rv"
        (base / rv_name("070", "社内", 1, "C")).unlink()
        (base / cl_name("070", "社内", 1, "C")).unlink()
        self.collect()
        rv = self.rec("予定:案件C/070/レビュー記録表(社内)(1回目)")
        cl = self.rec("予定:案件C/070/チェックリスト(社内)(1回目)")
        self.assertEqual((rv.side, rv.round, rv.st_self, rv.st_send), ("社内", 1, "未", "不要"))
        self.assertEqual((cl.kind, cl.st_self, cl.st_copy), ("チェックリスト", "不要", "未"))
        self.assertEqual(self.issues("レビュー記録表なし"), [])
        # 記録表だけ置くと、記録表の行に結び付き、チェックリストは未着のまま
        touch(base / rv_name("070", "社内", 1, "C"))
        self.collect()
        self.assertFalse(self.rec(f"案件C/070.UD消化/成果物/内部Rv/{rv_name('070', '社内', 1, 'C')}").planned)
        self.assertTrue(self.rec("予定:案件C/070/チェックリスト(社内)(1回目)").planned)
        # 記録表とチェックリストの片方だけある回は、もう片方を未着にする（デモの 案件A 040 社内 2回目）
        self.assertTrue(self.rec("予定:案件A/040/チェックリスト(社内)(2回目)").planned)
        self.assertEqual(self.issues("ペア不足"), [])

    def test_hand_added_row(self):
        self.collect()
        _, ws, hm = self.sheet()
        row = ws.max_row + 1
        name = "機能設計書_A_画面3.xlsx"
        self.set_cells(row, **{"案件": "案件A", "ファイル名": name, "備考": "あとで来る"})
        self.collect()
        [rid] = self.hand_ids()  # 手で足した行に ID を書き込む
        self.assertEqual((self.cell(rid, "ファイル名"), self.cell(rid, "対象")), (name, "自動"))
        self.assertIn(f"まだファイルがありません: 工程 040 機能設計書 {name}", self.issues())  # 工程・文書名は名前から読む
        touch(self.demo / "src" / "案件A" / "040.設計" / name)
        out = self.collect()
        self.assertIn(f"未着 → 結び付けた: 案件A {name}", out)
        rid = f"案件A/040.設計/{name}"
        self.assertEqual((self.cell(rid, "文書名"), self.cell(rid, "備考")), ("機能設計書", "あとで来る"))
        self.assertEqual(self.hand_ids(), [])
        self.assertEqual(len([r for r in self.records() if r.filename == name]), 1)

    def test_hand_row_by_process_and_doc_name(self):
        # ファイル名が決まっていなければ、工程・文書名などで結び付ける。人が「手動」にした行は手動のまま
        self.collect()
        _, ws, _ = self.sheet()
        row = ws.max_row + 1
        self.set_cells(row, **{"案件": "案件A", "工程": "040", "文書名": "機能設計書", "対象": "手動"})
        touch(self.demo / "src" / "案件A" / "040.設計" / "機能設計書_A_画面3.xlsx")
        self.collect()
        self.assertEqual(self.hand_ids(), [])  # 手で足した行がファイルの行になった（行は増えない）
        r = next(r for r in self.records() if r.filename == "機能設計書_A_画面3.xlsx")
        self.assertEqual((r.target, r.kind), ("手動", "ドキュメント"))

    def test_hand_row_loose_input(self):
        # 工程は 40（Excel が数値にした 040）や 040.設計 でもよい。文書名だけ書けば種別・工程を補う
        self.collect()
        _, ws, _ = self.sheet()
        last = ws.max_row
        self.set_cells(last + 1, **{"案件": "案件A", "工程": 40, "文書名": "機能設計書", "備考": "数値の工程"})
        self.set_cells(last + 2, **{"案件": "案件C", "文書名": "結合試験成績書", "備考": "文書名だけ"})
        self.set_cells(last + 3, **{"案件": "案件A", "工程": "040.設計", "種別": "レビュー記録表", "社内外": "社外",
                                    "回数": 2, "備考": "フォルダ名の工程"})
        self.collect()
        got = {r.note: (r.process, r.kind, r.doc_name) for r in self.records() if r.id.startswith("予定:手入力/")}
        self.assertEqual(got, {"数値の工程": ("040", "ドキュメント", "機能設計書"),
                               "文書名だけ": ("090", "ドキュメント", "結合試験成績書"),
                               "フォルダ名の工程": ("040", "レビュー記録表", "")})
        touch(self.demo / "src" / "案件A" / "040.設計" / "機能設計書_A_画面3.xlsx")
        self.collect()
        self.assertEqual(self.rec("案件A/040.設計/機能設計書_A_画面3.xlsx").note, "数値の工程")

    def test_new_rebuild_keeps_planned_rows_from_config(self):
        (self.demo / "src" / "案件B" / "040.設計" / "機能設計書_B.xlsx").unlink()
        self.collect("--new")
        self.assertTrue(self.rec("予定:案件B/040/機能設計書").planned)

    def test_hand_row_for_existing_file(self):
        # すでに行があるファイルを手で足した（前の版で足した行など）→「まだない」ではなく、消すよう案内する
        self.collect()
        _, ws, _ = self.sheet()
        row = ws.max_row + 1
        self.set_cells(row, **{"案件": "案件A", "ファイル名": "機能設計書_A.xlsx"})
        self.collect()
        msgs = self.issues()
        self.assertTrue(any("機能設計書_A.xlsx は、すでにファイルの行" in m for m in msgs), msgs)
        self.assertFalse(any("まだファイルがありません" in m and "機能設計書_A.xlsx" in m for m in msgs))
        r = next(r for r in self.records() if r.planned and r.filename == "機能設計書_A.xlsx")
        self.assertEqual((r.process, r.kind, r.doc_name, r.st_self), ("040", "ドキュメント", "機能設計書", "未"))

    def test_hand_row_id_does_not_collide(self):
        # 前回 ID を書いた手入力の行（予定:手入力/N）があるところで、N 行目に新しく行を足しても ID が重ならない
        self.collect()
        _, ws, _ = self.sheet()
        self.set_cells(ws.max_row + 1, **{"案件": "案件A", "工程": "040", "文書名": "機能設計書"})
        self.collect()
        [old] = self.hand_ids()
        n = int(old.rsplit("/", 1)[1])
        wb, ws, hm = self.sheet()
        ws.insert_rows(n)
        ws.cell(n, hm["案件"], "案件A")
        ws.cell(n, hm["ファイル名"], "機能設計書_A_画面9.xlsx")
        wb.save(self.mpath)
        self.collect()
        ids = self.hand_ids()
        self.assertEqual(len(ids), 2)
        self.assertEqual(len(set(ids)), 2)

    def test_hand_row_without_keys_warns(self):
        self.collect()
        _, ws, _ = self.sheet()
        self.set_cells(ws.max_row + 1, **{"案件": "案件A", "備考": "何か"})
        self.collect()
        self.assertTrue(any("手で足した行に、案件と" in m for m in self.issues()))

    def test_excluded_planned_row(self):
        self.collect()
        self.set_cells(self.row_of(PLANNED_REPORT), **{"対象": "除外"})
        out = self.collect()
        self.assertNotIn("未着）を", out)  # 除外にした行があるので作り直さない
        self.assertNotIn("まだファイルがありません: 工程 090 試験結果報告書", self.issues())
        self.assertEqual(len([r for r in self.records() if r.id == PLANNED_REPORT]), 1)
        self.assertEqual(self.issues("ドキュメントなし"), [])  # 除外にしても「ドキュメントなし」に戻らない

    def test_commands_skip_planned_rows(self):
        self.collect()
        for cmd in (("report",), ("deliver",), ("send",), ("pull",), ("stamp",)):
            code, out = run(*cmd, "-d", self.dfile)
            self.assertEqual(code, 0, out)
            self.assertNotIn("予定:", out, cmd)
            self.assertNotIn("試験結果報告書（", out, cmd)
        code, out = run("deliver", "-d", self.dfile)
        self.assertNotIn("納品先が空", out)


class ReorderTest(_Base):
    """collect のたびに、案件・工程ごとに行を並べ直す。"""

    def order(self):
        _, ws, hm = self.sheet()
        rows = []
        for r in range(2, ws.max_row + 1):
            rid = ws.cell(r, hm["ID"]).value
            if rid:
                rows.append((ws.cell(r, hm["案件"]).value, str(ws.cell(r, hm["工程"]).value or ""), rid))
        return rows

    def assert_grouped(self):
        rows = self.order()
        projects = ["案件A", "案件B", "案件C"]
        keys = [(projects.index(p), code) for p, code, _ in rows]
        self.assertEqual(keys, sorted(keys))

    def test_new_and_hand_rows_go_into_place(self):
        self.collect()
        _, ws, _ = self.sheet()
        self.set_cells(ws.max_row + 1, **{"案件": "案件B", "ファイル名": "機能設計書_B_画面2.xlsx"})  # 一番下に足した
        touch(self.demo / "src" / "案件A" / "030.調査" / "調査検討書_A_追加.xlsx")
        self.collect()
        self.assert_grouped()
        ids = [rid for _, _, rid in self.order()]
        self.assertLess(ids.index("案件A/030.調査/調査検討書_A_追加.xlsx"), ids.index("案件A/040.設計/機能設計書_A.xlsx"))
        hand = next(rid for rid in ids if rid.startswith("予定:手入力/"))
        self.assertLess(ids.index(hand), ids.index(next(rid for rid in ids if rid.startswith("案件C/"))))
        nos = [r.no for r in self.records()]
        self.assertEqual(nos, list(range(1, len(nos) + 1)))

    def test_extra_columns_and_formats_move_with_row(self):
        self.collect()
        wb, ws, hm = self.sheet()
        extra = ws.max_column + 1
        ws.cell(1, extra, "メモ（自分用）")
        row = self.row_of(PLANNED_REPORT)
        ws.cell(row, extra, "来週届く")
        ws.cell(row, hm["備考"]).fill = PatternFill("solid", fgColor="FFFF00")
        wb.save(self.mpath)
        touch(self.demo / "src" / "案件A" / "030.調査" / "調査検討書_A_追加.xlsx")  # 上に行が1つ増える
        self.collect()
        new_row = self.row_of(PLANNED_REPORT)
        self.assertEqual(new_row, row + 1)
        _, ws, hm = self.sheet()
        self.assertEqual(ws.cell(new_row, extra).value, "来週届く")
        self.assertEqual(ws.cell(new_row, hm["備考"]).fill.fgColor.rgb, "00FFFF00")
        self.assertIsNone(ws.cell(row, extra).value)

    def test_report_keeps_order(self):
        self.collect()
        before = self.order()
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        self.assertEqual(self.order(), before)


class ReviewSidesConfigTest(unittest.TestCase):
    def test_bad_value(self):
        with tempfile.TemporaryDirectory() as tmp:
            demo = make_demo(Path(tmp) / "demo")
            cfg = demo / "config.toml"
            text = cfg.read_text(encoding="utf-8").replace('review_sides = ["社内"]', 'review_sides = ["内部"]', 1)
            cfg.write_text(text, encoding="utf-8")
            with self.assertRaisesRegex(ConfigError, "review_sides に使えない値"):
                load_config(cfg)


if __name__ == "__main__":
    unittest.main()
