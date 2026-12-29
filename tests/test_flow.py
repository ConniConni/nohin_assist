"""collect → 手で更新 → report の一連の流れと、管理表の扱いを確認する。"""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import PatternFill

from nohin import progress
from nohin.cli import main
from nohin.config import ConfigError, load_config, load_delivery
from nohin.manifest import ManifestError, ensure_not_open, read_manifest
from nohin.model import (ATTR_TO_HEADER, HEADER_HELP, ISSUES_HELP, REQUEST_HELP, TARGET_CHECK, TARGET_EXCLUDE,
                         VERDICT_HELP)
from nohin.scan import scan_project
from tests.dummy import make_clean_project, make_demo, touch, write_review_record


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


class FlowTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        self.dfile = str(self.demo / "delivery.toml")
        self.cfg = load_config(self.demo / "config.toml")
        self.delivery = load_delivery(self.dfile, self.cfg)
        self.mpath = self.delivery.manifest_path

    def tearDown(self):
        self.tmp.cleanup()

    def collect(self, *extra):
        code, out = run("collect", "-d", self.dfile, *extra)
        self.assertEqual(code, 0, out)
        return out

    def issues(self):
        wb = load_workbook(self.mpath)
        return [r for r in wb["警告"].iter_rows(min_row=2, values_only=True)]

    def test_scan_excludes_back_and_temp(self):
        files, _ = scan_project(self.delivery.projects[0], self.cfg)
        rels = [f.rel for f in files]
        self.assertFalse(any("/back/" in r for r in rels))
        self.assertFalse(any("~$" in r for r in rels))
        files_b, _ = scan_project(self.delivery.projects[1], self.cfg)
        self.assertTrue(any("/20261101/" in f.rel for f in files_b))  # パターン2も拾う

    def test_collect_only_deliverable_locations(self):
        # 工程フォルダ直下と 成果物/内部Rv・外部Rv（日付フォルダ）だけを載せる。レビューフォルダのドキュメントは載せない
        self.collect()
        records, _ = read_manifest(self.mpath)
        rels = {r.rel for r in records if r.project == "案件A"}
        self.assertNotIn("040.設計/作業用/機能設計書_A_作業中.xlsx", rels)
        self.assertNotIn("040.設計/成果物/外部Rv/機能設計書_A.xlsx", rels)
        self.assertFalse(any("/過去分/" in r for r in rels))
        self.assertIn("040.設計/機能設計書_A.xlsx", rels)
        self.assertIn("040.設計/成果物/外部Rv/レビュー記録表(社外)(1回目)_設計_A.xlsx", rels)
        code, out = run("collect", "-d", self.dfile, "--check-names")
        self.assertNotIn("作業用", out)
        self.assertNotIn("成果物/外部Rv/機能設計書_A.xlsx", out)

    def test_allow_multiple_per_project(self):
        # 案件A は allow_multiple で機能設計書が複数あってよい。指定を外すと重複として出る
        self.collect()
        dup = [r for r in self.issues() if r[2] == "ドキュメント重複"]
        self.assertEqual([(r[1], "結合試験仕様書" in r[3]) for r in dup], [("案件C", True)])

        Path(self.dfile).write_text(Path(self.dfile).read_text(encoding="utf-8")
                                    .replace('allow_multiple = ["機能設計書"]\n', ""), encoding="utf-8")
        self.collect("--new")
        dup = {(r[1], r[3].split("に")[1].split("が")[0]) for r in self.issues() if r[2] == "ドキュメント重複"}
        self.assertEqual(dup, {("案件A", "機能設計書"), ("案件C", "結合試験仕様書")})

    def test_collect_detects_expected_issues(self):
        self.collect()
        cats = {(r[1], r[2]) for r in self.issues()}
        for expected in [("案件A", "社内外不一致"), ("案件A", "未着"), ("案件A", "規則外"),
                         ("案件A", "全角括弧"), ("案件B", "回数の抜け"), ("案件C", "ドキュメント重複"),
                         ("案件C", "未着")]:  # ペア不足・ドキュメントなしは、未着の行ができるので「未着」になる
            self.assertIn(expected, cats)
        # 対象工程を絞った案件で、対象外工程の行が出ないこと
        records, _ = read_manifest(self.mpath)
        self.assertEqual({r.process for r in records if r.project == "案件B"}, {"030", "040"})

    def test_check_names_does_not_write(self):
        code, out = run("collect", "-d", self.dfile, "--check-names")
        self.assertEqual(code, 0)
        self.assertIn("判定結果", out)
        self.assertFalse(self.mpath.exists())

    def test_merge_keeps_human_edits_and_confirmations(self):
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        ws.cell(2, hm["自社捺印"], "済")
        ws.cell(2, hm["備考"], "手で記入")
        wi = wb["警告"]
        wi.cell(2, 6, "確認済")
        confirmed_msg = wi.cell(2, 4).value
        wb.save(self.mpath)

        touch(self.demo / "src" / "案件A" / "050.製造" / "成果物" / "内部Rv" / "レビュー記録表(社内)(2回目)_CD_A.xlsx")
        out = self.collect()
        self.assertIn("新規 1 件", out)
        records, confirmed = read_manifest(self.mpath)
        first = records[0]
        self.assertEqual((first.st_self, first.note), ("済", "手で記入"))
        self.assertTrue(any("(2回目)_CD_A" in r.filename for r in records))
        self.assertIn("確認済", confirmed.values())
        self.assertTrue(any(r[3] == confirmed_msg and r[5] == "確認済" for r in self.issues()))
        self.assertTrue(list((self.delivery.work_dir / "_backup").iterdir()))

    def test_missing_source_reported(self):
        self.collect()
        (self.demo / "src" / "案件A" / "030.調査" / "調査検討書_A.xlsx").unlink()
        run("report", "-d", self.dfile)
        self.assertIn("元ファイルなし", {r[2] for r in self.issues()})

    def test_report_completion(self):
        # 規則どおりの1案件だけにする
        root = make_clean_project(Path(self.tmp.name) / "clean" / "案件X", codes=("040", "060"))
        dfile = Path(self.tmp.name) / "clean" / "delivery.toml"
        dfile.write_text(f'[delivery]\nname = "X"\nwork_dir = "work"\n[[projects]]\nname = "案件X"\nroot = "{root.as_posix()}"\n',
                         encoding="utf-8")
        (dfile.parent / "config.toml").write_text((self.demo / "config.toml").read_text(encoding="utf-8"), encoding="utf-8")
        code, out = run("collect", "-d", str(dfile))
        self.assertIn("判定: 未完了", out)
        mpath = load_delivery(dfile).manifest_path

        wb = load_workbook(mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        for row in range(2, ws.max_row + 1):
            for h in ("指摘展開", "自社捺印", "取引先送付", "取引先捺印", "納品コピー"):
                if ws.cell(row, hm[h]).value == "未":
                    ws.cell(row, hm[h], "済")
        wb.save(mpath)
        code, out = run("report", "-d", str(dfile))
        self.assertIn("判定: 完了", out, out)
        self.assertEqual(load_workbook(mpath)["サマリー"]["B4"].value, "完了")

    def test_order_warning_and_invalid_value(self):
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        # 機能設計書（自社・取引先とも必要）の行で、自社捺印前に納品コピーを済にする
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == "機能設計書_A.xlsx")
        ws.cell(row, hm["納品コピー"], "済")
        ws.cell(row + 1, hm["自社捺印"], "OK")
        wb.save(self.mpath)
        run("report", "-d", self.dfile)
        cats = {r[2] for r in self.issues()}
        self.assertIn("工程順序", cats)
        self.assertIn("入力値", cats)

    def test_report_rereads_review_records(self):
        # 記録表の処置を埋めて report を実行すると、状況・進捗が更新され、手で書いた備考は残る
        self.collect()
        name = "レビュー記録表(社外)(1回目)_設計_A.xlsx"
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == name)
        self.assertEqual(ws.cell(row, hm["記録表の状況"]).value, "処置中")
        ws.cell(row, hm["備考"], "取引先に確認中")
        wb.save(self.mpath)

        write_review_record(self.demo / "src" / "案件A" / "040.設計" / "成果物" / "外部Rv" / name)  # 処置完了の内容に
        run("report", "-d", self.dfile)
        rec = next(r for r in read_manifest(self.mpath)[0] if r.filename == name)
        self.assertEqual((rec.rv_state, rec.rv_progress, rec.note), ("処置完了", "指摘2・変更承認可2・確認者可2・完了2", "取引先に確認中"))

    def test_one_broken_record_does_not_stop(self):
        # 記録表の読み取りで想定外のエラーが起きても、その行を「読取不可」にして処理を続ける
        target = "レビュー記録表(社内)(1回目)_CD_A.xlsx"
        original = progress.read_review_table

        def flaky(path, cfg):
            if Path(path).name == target:
                raise RuntimeError("想定外")
            return original(path, cfg)

        with mock.patch.object(progress, "read_review_table", flaky):
            self.collect()
        rec = next(r for r in read_manifest(self.mpath)[0] if r.filename == target)
        self.assertEqual(rec.rv_state, "読取不可")
        self.assertTrue(any(r[2] == "記録表読取不可" and "RuntimeError" in r[3] for r in self.issues()))

    def test_share_order_exception(self):
        # 社外レビュー記録表: 指摘展開が未でも自社捺印の済は警告しない。取引先送付の済は警告する
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        name = "レビュー記録表(社外)(1回目)_設計_B.xlsx"
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == name)
        no = ws.cell(row, hm["No"]).value
        ws.cell(row, hm["自社捺印"], "済")
        wb.save(self.mpath)
        run("report", "-d", self.dfile)
        order = [r for r in self.issues() if r[2] == "工程順序" and str(no) in (r[4] or "")]
        self.assertEqual(order, [])

        wb = load_workbook(self.mpath)
        wb["管理表"].cell(row, hm["取引先送付"], "済")
        wb.save(self.mpath)
        run("report", "-d", self.dfile)
        order = [r for r in self.issues() if r[2] == "工程順序" and str(no) in (r[4] or "")]
        self.assertEqual(len(order), 1)
        self.assertIn("指摘展開", order[0][3])

    def _misnamed(self):
        d = self.demo / "src" / "案件A" / "060.UD作成" / "成果物" / "内部Rv"
        bad, good = d / "レビュー記録表(社内)(1回目)_UD仕様書_xxx.xlsx", d / "レビュー記録表(社内)(1回目)_UD作成_xxx.xlsx"
        write_review_record(bad)
        self.collect()
        return bad, good

    def _edit_rows(self, filename, fn):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == filename)
        fn(ws, hm, row)
        wb.save(self.mpath)

    def names(self):
        ws = load_workbook(self.mpath)["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        return [ws.cell(r, hm["ファイル名"]).value for r in range(2, ws.max_row + 1)]

    def test_filename_edited_in_manifest_is_restored_with_warning(self):
        # 管理表のファイル名を直しても元のファイルとの結び付きは変わらない。元に戻して警告し、名前の誤りは隠さない
        bad, good = self._misnamed()
        self._edit_rows(bad.name, lambda ws, hm, r: ws.cell(r, hm["ファイル名"], good.name))
        self.collect()
        self.assertIn(bad.name, self.names())
        self.assertNotIn(good.name, self.names())
        cats = [(i[2], i[3]) for i in self.issues() if bad.name in str(i[3])]
        self.assertIn("ファイル名の手修正", [c for c, _ in cats])
        self.assertIn("名前の不整合", [c for c, _ in cats])
        self.collect()  # 戻したあとは警告が消える
        self.assertNotIn("ファイル名の手修正", [i[2] for i in self.issues()])

    def test_rename_in_folder_and_delete_old_row(self):
        # 正しい直し方: 作業元のファイル名を直し、管理表の古い行を消して collect
        bad, good = self._misnamed()
        bad.rename(good)
        self._edit_rows(bad.name, lambda ws, hm, r: ws.delete_rows(r))
        self.collect()
        self.assertIn(good.name, self.names())
        self.assertNotIn(bad.name, self.names())
        self.assertFalse([i for i in self.issues() if "xxx" in str(i[3])])

    def test_hand_added_row_is_not_overwritten(self):
        # ID のない行を手で足したあとに新しいファイルが見つかっても、その行を上書きせず下に追記する
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        last = max(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ID"]).value)
        ws.cell(last + 1, hm["ファイル名"], "手で足した行.xlsx")
        wb.save(self.mpath)
        touch(self.delivery.projects[0].root / "040.設計" / "機能設計書_A_画面3.xlsx")
        self.assertIn("新規 1 件", self.collect())
        ws = load_workbook(self.mpath)["管理表"]
        names = [ws.cell(r, hm["ファイル名"]).value for r in range(2, ws.max_row + 1)]
        self.assertEqual(names.count("手で足した行.xlsx"), 1)  # collect が並べ直すので位置は変わるが、消えない
        self.assertEqual(names.count("機能設計書_A_画面3.xlsx"), 1)

    def cf_fills(self):
        """管理表シートの条件付き書式の塗り: [(条件, fgColor, bgColor)]。"""
        ws = load_workbook(self.mpath)["管理表"]
        return [(r.formula[0], r.dxf.fill.fgColor.rgb, r.dxf.fill.bgColor.rgb)
                for cf in ws.conditional_formatting for r in cf.rules if r.dxf and r.dxf.fill]

    def test_conditional_fills_have_bg_color(self):
        # Excel は条件付き書式の塗りを bgColor から読む。fgColor だけだと「条件はあるが色なし」になる
        self.collect()
        self.assertEqual(self.cf_fills(), [('"済"', "00C6EFCE", "00C6EFCE"), ('"NG"', "00FFC7CE", "00FFC7CE"),
                                           ('"要確認"', "00FFEB9C", "00FFEB9C"), ('"手動"', "00BDD7EE", "00BDD7EE")])
        self.collect()  # 保存し直しても条件は増えない
        self.assertEqual(len(self.cf_fills()), 4)

    def test_manual_fill_is_added_to_old_manifest(self):
        # 前の版で作った管理表（「手動」の色の条件がない）にも、保存のときに足す。対象の列の場所に合わせる
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        old = [(cf.sqref, r) for cf in ws.conditional_formatting for r in cf.rules if r.formula != ['"手動"']]
        ws.conditional_formatting = ConditionalFormattingList()
        for sqref, r in old:
            ws.conditional_formatting.add(str(sqref), r)
        wb.save(self.mpath)
        self.assertNotIn('"手動"', [f for f, _, _ in self.cf_fills()])
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        ws = load_workbook(self.mpath)["管理表"]
        col = next(c.column_letter for c in ws[1] if c.value == "対象")
        hit = [str(cf.sqref) for cf in ws.conditional_formatting for r in cf.rules if r.formula == ['"手動"']]
        self.assertEqual(len(hit), 1)
        self.assertTrue(hit[0].startswith(f"{col}2:"))

    def header_comments(self):
        ws = load_workbook(self.mpath)["管理表"]
        return {c.value: c.comment.text for c in ws[1] if c.comment}

    def test_header_help(self):
        self.collect()
        want = {ATTR_TO_HEADER[a]: text for a, text in HEADER_HELP.items()}
        self.assertEqual(self.header_comments(), want)
        self.assertIn("取引先に展開したか", want["指摘展開"])
        self.collect()  # 保存し直しても同じ
        self.assertEqual(self.header_comments(), want)

    def test_help_on_other_sheets(self):
        self.collect()
        self.collect()  # 作り直すシートなので、保存し直しても1つずつ
        wb = load_workbook(self.mpath)
        got = {n: {c.value: c.comment.text for row in wb[n] for c in row if c.comment}
               for n in ("サマリー", "警告", "捺印依頼")}
        self.assertEqual(got, {"サマリー": {"判定": VERDICT_HELP}, "警告": ISSUES_HELP, "捺印依頼": REQUEST_HELP})

    def test_header_help_is_added_to_old_manifest_and_keeps_human_comment(self):
        # 前の版で作った管理表（説明がない）にも足す。人が見出し・行に付けたコメントは残す
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        for c in ws[1]:
            c.comment = None
            if c.value == "備考":
                c.comment = Comment("自分のメモ", "人")
        ws["H2"].comment = Comment("行のメモ", "人")
        wb.save(self.mpath)
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 0, out)
        got = self.header_comments()
        self.assertEqual(got["備考"], "自分のメモ")
        self.assertEqual(got["指摘展開"], HEADER_HELP["st_share"])
        self.assertEqual(len(got), len(HEADER_HELP))
        self.assertEqual(load_workbook(self.mpath)["管理表"]["H2"].comment.text, "行のメモ")

    def test_old_conditional_fills_are_repaired(self):
        # 前の版で作った管理表（塗りが fgColor だけ）は、保存し直すと bgColor が補われる。条件は増えない
        self.collect()
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        for cf in ws.conditional_formatting:
            for r in cf.rules:
                if r.dxf and r.dxf.fill:
                    r.dxf.fill = PatternFill("solid", fgColor=r.dxf.fill.fgColor)
        wb.save(self.mpath)
        self.assertTrue(all(bg == "00000000" for _, _, bg in self.cf_fills()))
        self.collect()
        self.assertTrue(all(fg == bg for _, fg, bg in self.cf_fills()))
        self.assertEqual(len(self.cf_fills()), 4)
        ws = load_workbook(self.mpath)["管理表"]
        self.assertEqual(sum(len(cf.rules) for cf in ws.conditional_formatting), 6)

    def test_locked_manifest(self):
        self.collect()
        lock = self.mpath.parent / f"~${self.mpath.name}"
        lock.write_text("")
        with self.assertRaises(ManifestError):
            ensure_not_open(self.mpath)
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 2)
        self.assertIn("開かれています", out)

    def test_broken_header(self):
        self.collect()
        wb = load_workbook(self.mpath)
        hm = {c.value: c.column for c in wb["管理表"][1]}
        wb["管理表"].cell(1, hm["ID"], "IDX")
        wb.save(self.mpath)
        code, out = run("report", "-d", self.dfile)
        self.assertEqual(code, 2)
        self.assertIn("見出しが足りません", out)

    def test_needs_check_rows(self):
        self.collect()
        records, _ = read_manifest(self.mpath)
        checks = {r.filename for r in records if r.target == TARGET_CHECK}
        excluded = {r.filename for r in records if r.target == TARGET_EXCLUDE}
        self.assertIn("メモ.txt", excluded)
        self.assertIn("レビュー記録表_設計_A.xlsx", checks)
        self.assertIn("レビュー記録表(社内)(1回目)_UD作成_A2.xlsx", checks)


class ConfigErrorTest(unittest.TestCase):
    def test_bad_regex_and_missing(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "delivery.toml"
            p.write_text('[delivery]\nname="x"\n', encoding="utf-8")
            code, out = run("collect", "-d", str(p), "-c", str(Path(d) / "none.toml"))
            self.assertEqual(code, 2)
            self.assertIn("見つかりません", out)

    def test_allow_multiple_unknown_name(self):
        cfg = load_config(Path(__file__).resolve().parent.parent / "config.example.toml")
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "delivery.toml"
            p.write_text('[delivery]\nname="x"\nwork_dir="w"\n[[projects]]\nname="A"\nroot="a"\n'
                         'allow_multiple = ["基本設計書"]\n', encoding="utf-8")
            with self.assertRaisesRegex(ConfigError, "allow_multiple"):
                load_delivery(p, cfg)
            p.write_text('[delivery]\nname="x"\nwork_dir="w"\n[[projects]]\nname="A"\nroot="a"\n'
                         'allow_multiple = "機能設計書"\n', encoding="utf-8")
            with self.assertRaisesRegex(ConfigError, "配列"):
                load_delivery(p, cfg)


if __name__ == "__main__":
    unittest.main()
