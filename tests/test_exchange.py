"""③ Teams 経由の受け渡し（send・pull）のテスト。demo のダミーを使う。"""

import contextlib
import io
import os
import tempfile
import time
import unittest
from pathlib import Path

from openpyxl import load_workbook

from nohin.cli import main
from nohin.config import ConfigError, load_config, load_delivery
from nohin.manifest import read_manifest
from nohin.review_table import read_review_table
from nohin.xlsx_pictures import Picture, add_pictures
from tests.dummy import COMPLETE, rv_name, touch, write_review_record

DOC = "結合試験仕様書_A.xlsx"
DOC_SRC = "src/案件A/080.SD作成/結合試験仕様書_A.xlsx"
DOC_TEAMS = "teams/案件A/080.SD作成/結合試験仕様書_A.xlsx"
OPEN_DOC = "機能設計書_A.xlsx"  # demo で Excel の一時ファイル（~$）を置いてある
RV = rv_name("040", "社外", 1, "A")
RV_SRC = f"src/案件A/040.設計/成果物/外部Rv/{RV}"
RV_TEAMS = f"teams/案件A/040.設計/成果物/{RV}"
OLD = 600  # 同期待ち（既定 2 分）を過ぎたとみなす秒数
FAKE_PNG = b"\x89PNG\r\n\x1a\n"  # 判定は画像の位置だけを見るので、中身は PNG の頭だけでよい


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


def age(path: Path, seconds: int = OLD) -> None:
    t = time.time() - seconds
    os.utime(path, (t, t))


def stamp_partner(path: Path, mark: str = "印", approval: bool = True) -> None:
    """レビュー記録表（FM 様式）の指摘の行すべての「変更承認」「確認者」と、承認欄の R責任者（approval）に、取引先印の文字を入れる。"""
    wb = load_workbook(path)
    ws = wb["レビュー記録"]
    header = next(r for r in range(1, ws.max_row + 1) if ws[f"N{r}"].value == "指摘事項")
    for r in range(header + 2, ws.max_row + 1):
        if ws[f"N{r}"].value:
            ws[f"BB{r}"], ws[f"BY{r}"] = mark, mark
    if approval:
        ws["BY4"] = mark
    wb.save(path)


def stamp_partner_pictures(path: Path, skip_approval: bool = False, off_frame: bool = False) -> None:
    """取引先の印影を画像で貼る（クリップスタンプと同じく、セルの値は空のまま）。

    off_frame: 1つ目の枠の印影だけ、枠の外（右に 10 列ずらした場所）に貼る。
    """
    res = read_review_table(path, load_config(Path(__file__).resolve().parent.parent / "config.example.toml").review_table)
    ranges = [s.range for r in res.findings for s in (r.change, r.confirm) if s is not None and s.required]
    if off_frame:
        r1, c1, r2, c2 = ranges[0]
        ranges[0] = (r1, c1 + 10, r2, c2 + 10)
    if not skip_approval:
        ranges.append(res.approvals[0][1])
    add_pictures(path, res.sheet, [Picture(range=rng, png=FAKE_PNG, name=f"取引先印{i}") for i, rng in enumerate(ranges)])


class ExchangeTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        from tests.dummy import make_demo
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        self.dfile = str(self.demo / "delivery.toml")
        self.delivery = load_delivery(self.dfile, load_config(self.demo / "config.toml"))
        self.mpath = self.delivery.manifest_path
        self.work = self.delivery.work_dir
        code, out = run("collect", "-d", self.dfile)
        self.assertEqual(code, 0, out)

    def tearDown(self):
        self.tmp.cleanup()

    # ---- 補助
    def p(self, rel: str) -> Path:
        return self.demo / rel

    def send(self, mode="list"):
        return run("send", "-d", self.dfile, "--mode", mode)

    def pull(self, mode="list", *extra):
        return run("pull", "-d", self.dfile, "--mode", mode, *extra)

    def rec(self, filename):
        return next(r for r in read_manifest(self.mpath)[0] if r.filename == filename)

    def edit(self, filename, **values):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == filename)
        for header, v in values.items():
            ws.cell(row, hm[header], v)
        wb.save(self.mpath)

    def snapshot(self):
        files = [p for base in (self.demo / "src", self.work) for p in base.rglob("*") if p.is_file()]
        return {str(p): p.stat().st_mtime_ns for p in files}

    def send_doc(self):
        self.p(DOC_TEAMS).parent.mkdir(parents=True, exist_ok=True)  # Teams のフォルダは既にある前提
        self.edit(DOC, 自社捺印="済")
        code, out = self.send("check")
        self.assertEqual(code, 0, out)

    def write_config(self, extra: str):
        cfg = self.demo / "config.toml"
        cfg.write_text(cfg.read_text(encoding="utf-8").replace('return_mode = "same_name"', extra), encoding="utf-8")

    # ---- send
    def test_send_list_changes_nothing(self):
        before = self.snapshot()
        code, out = self.send("list")
        self.assertEqual(code, 0, out)
        self.assertIn("送付対象（自動）: 0 件", out)
        self.assertIn(f"{DOC}  （未: 自社捺印）", out)
        self.assertIn("取引先捺印が不要", out)
        self.assertEqual(self.snapshot(), before)
        self.assertFalse(self.p("teams").exists())

    def test_send_copies_and_records(self):
        src_before = self.p(DOC_SRC).stat().st_mtime_ns
        self.send_doc()
        self.assertEqual(self.p(DOC_TEAMS).read_bytes(), self.p(DOC_SRC).read_bytes())
        r = self.rec(DOC)
        self.assertEqual(r.st_send, "済")
        self.assertTrue(r.send_at)
        self.assertEqual(r.send_size, str(self.p(DOC_SRC).stat().st_size))
        self.assertTrue(r.send_mtime)
        self.assertEqual(r.teams_rel, "案件A/080.SD作成/結合試験仕様書_A.xlsx")
        self.assertEqual(self.p(DOC_SRC).stat().st_mtime_ns, src_before)  # 原本は読むだけ
        # 送付済の行はもう一度は送らない
        code, out = self.send("list")
        self.assertIn("送付済 1 件", out)

    def test_send_does_not_create_missing_folder(self):
        self.p("teams/案件A").mkdir(parents=True)
        self.edit(DOC, 自社捺印="済")
        code, out = self.send("list")
        self.assertIn("警告: Teams にフォルダなし", out)
        self.assertIn(f"{DOC}  フォルダ 案件A/080.SD作成 がありません（案件A まではあります）", out)
        self.assertIn("送付対象（自動）: 0 件", out)
        code, out = self.send("overwrite")
        self.assertEqual(code, 0, out)
        self.assertIn("送り先のフォルダがないため送らなかった行が 1 件", out)
        self.assertFalse(self.p("teams/案件A/080.SD作成").exists())  # フォルダを作らない
        self.assertEqual(self.rec(DOC).st_send, "未")
        # フォルダができれば送る
        self.p(DOC_TEAMS).parent.mkdir()
        code, out = self.send("check")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.p(DOC_TEAMS).read_bytes(), self.p(DOC_SRC).read_bytes())

    def test_send_check_stops_on_different_file(self):
        touch(self.p(DOC_TEAMS), b"other")
        self.edit(DOC, 自社捺印="済")
        code, out = self.send("check")
        self.assertEqual(code, 1, out)
        self.assertIn("1件も送らずに止めました", out)
        self.assertEqual(self.rec(DOC).st_send, "未")
        code, out = self.send("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.p(DOC_TEAMS).read_bytes(), self.p(DOC_SRC).read_bytes())
        saved = list((self.work / "_backup").glob(f"*_取引先送付/Teams/案件A/080.SD作成/{DOC}"))
        self.assertEqual(len(saved), 1)
        self.assertEqual(saved[0].read_bytes(), b"other")

    def test_send_skips_when_src_open_in_excel(self):
        self.edit(OPEN_DOC, 自社捺印="済")
        code, out = self.send("check")
        self.assertIn(f"{OPEN_DOC}  元ファイルが Excel で開かれている", out)
        self.assertFalse(self.p(f"teams/案件A/040.設計/{OPEN_DOC}").exists())
        self.assertEqual(self.rec(OPEN_DOC).st_send, "未")

    def test_send_without_teams_root_is_error(self):
        d = Path(self.dfile)
        d.write_text(d.read_text(encoding="utf-8").replace('teams_root = "teams"\n', ""), encoding="utf-8")
        code, out = self.send("list")
        self.assertEqual(code, 2)
        self.assertIn("teams_root", out)

    # ---- 取り込み後に Teams が更新（T-3）
    def pulled_doc(self):
        """ドキュメントを送り、取引先が押して返したものを取り込む。"""
        self.send_doc()
        self.p(DOC_TEAMS).write_bytes(self.p(DOC_TEAMS).read_bytes() + b"stamped")
        age(self.p(DOC_TEAMS))
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.rec(DOC).st_partner, "済")

    def warnings(self, category):
        ws = load_workbook(self.mpath)["警告"]
        return [str(row[3]) for row in ws.iter_rows(min_row=2, values_only=True) if row[2] == category]

    def test_teams_unchanged_after_pull_no_warning(self):
        self.pulled_doc()
        run("report", "-d", self.dfile)
        self.assertEqual(self.warnings("取り込み後に Teams が更新"), [])

    def test_teams_changed_after_pull_warns_then_redo_pull_takes_it_in(self):
        self.pulled_doc()
        # 修正依頼を受けて客先 Teams のファイルを直し、押し直してもらった
        self.p(DOC_TEAMS).write_bytes(self.p(DOC_TEAMS).read_bytes() + b" fixed and stamped again")
        age(self.p(DOC_TEAMS))
        code, out = self.pull("list")
        self.assertIn("取引先捺印が済", out)   # 済の行は pull が見ないので、警告で知らせる
        run("report", "-d", self.dfile)
        warn = self.warnings("取り込み後に Teams が更新")
        self.assertEqual(len(warn), 1, warn)
        self.assertIn("「取り込みから」を選んで pull-overwrite", warn[0])
        self.edit(DOC, やり直し="取り込みから")
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.p(DOC_SRC).read_bytes(), self.p(DOC_TEAMS).read_bytes())
        r = self.rec(DOC)
        self.assertEqual((r.st_send, r.st_partner), ("済", "済"))
        run("report", "-d", self.dfile)
        self.assertEqual(self.warnings("取り込み後に Teams が更新"), [])

    # ---- pull
    def test_pull_waits_until_returned(self):
        self.send_doc()
        code, out = self.pull("list")
        self.assertEqual(code, 0, out)
        self.assertIn("未返却: 1 件", out)
        self.assertIn("送ったときのまま", out)

    def test_pull_takes_in_returned_file(self):
        self.send_doc()
        original = self.p(DOC_SRC).read_bytes()
        touch(self.p(DOC_TEAMS), b"stamped by partner")
        age(self.p(DOC_TEAMS))
        before = self.snapshot()
        code, out = self.pull("list")
        self.assertIn("取り込み対象（取引先から返ってきたファイル）: 1 件", out)
        self.assertEqual(self.snapshot(), before)

        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.p(DOC_SRC).read_bytes(), b"stamped by partner")
        r = self.rec(DOC)
        self.assertEqual((r.st_partner, bool(r.pull_at)), ("済", True))
        saved = list((self.work / "_backup").glob(f"*_引き戻し/作業元/案件A/080.SD作成/{DOC}"))
        self.assertEqual(len(saved), 1)
        self.assertEqual(saved[0].read_bytes(), original)
        # 取引先捺印が済になったので、納品コピーの対象になる
        code, out = run("deliver", "-d", self.dfile, "--mode", "list")
        self.assertIn("案件A/080.SD作成/結合試験仕様書_A.xlsx  → 新規", out)

    def test_pull_waits_for_sync(self):
        self.send_doc()
        touch(self.p(DOC_TEAMS), b"stamped by partner")  # 今更新されたばかり
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertIn("同期待ち: 1 件", out)
        self.assertNotEqual(self.p(DOC_SRC).read_bytes(), b"stamped by partner")
        self.assertEqual(self.rec(DOC).st_partner, "未")

    def test_pull_blocks_when_src_changed_after_send(self):
        self.send_doc()
        touch(self.p(DOC_SRC), b"edited locally after sending")
        touch(self.p(DOC_TEAMS), b"stamped by partner")
        age(self.p(DOC_TEAMS))
        code, out = self.pull("overwrite")
        self.assertIn("送付後に元ファイルが変わっている", out)
        self.assertEqual(self.p(DOC_SRC).read_bytes(), b"edited locally after sending")
        self.assertEqual(self.rec(DOC).st_partner, "未")

    def test_pull_allow_changed_src_takes_in_and_keeps_backup(self):
        self.send_doc()
        touch(self.p(DOC_SRC), b"edited locally after sending")
        touch(self.p(DOC_TEAMS), b"stamped by partner")
        age(self.p(DOC_TEAMS))
        before = self.snapshot()
        code, out = self.pull("list", "--allow-changed-src")
        self.assertEqual(code, 0, out)
        self.assertIn("取り込み対象（取引先から返ってきたファイル）: 1 件", out)
        self.assertIn("送付後に元ファイルが変わっている。原本で直した分は上書きされる", out)
        self.assertEqual(self.snapshot(), before)

        code, out = self.pull("overwrite", "--allow-changed-src")
        self.assertEqual(code, 0, out)
        self.assertIn("送付後に原本が変わっていたが取り込んだ行: 1 件", out)
        self.assertEqual(self.p(DOC_SRC).read_bytes(), b"stamped by partner")
        self.assertEqual(self.rec(DOC).st_partner, "済")
        saved = list((self.work / "_backup").glob(f"*_引き戻し/作業元/案件A/080.SD作成/{DOC}"))
        self.assertEqual([s.read_bytes() for s in saved], [b"edited locally after sending"])

    def test_pull_from_return_dir(self):
        self.write_config('return_mode = "return_dir"')
        self.send_doc()
        returned = self.p(f"teams/案件A/080.SD作成/返却/{DOC}")
        touch(returned, b"returned in folder")
        age(returned)
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.p(DOC_SRC).read_bytes(), b"returned in folder")
        self.assertEqual(self.rec(DOC).st_partner, "済")

    def test_pull_review_record_checks_partner_stamps(self):
        self.edit(RV, 指摘展開="済")  # 社外の記録表の自社捺印は「不要」（お客様がすべて押す）
        self.p(RV_TEAMS).parent.mkdir(parents=True)
        code, out = self.send("check")
        self.assertEqual(code, 0, out)
        teams = self.p(RV_TEAMS)
        self.assertTrue(teams.is_file())
        sent = self.p(RV_SRC).read_bytes()

        # 取引先印が空のまま返ってきた → 取り込まない（原本は送ったときのまま）
        write_review_record(teams, COMPLETE)
        age(teams)
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertIn("印影が足りない（取り込まない）: 1 件", out)
        self.assertIn("変更承認・確認者で印影のない枠 4 件", out)
        self.assertIn("R責任者の枠に印影がない", out)
        self.assertIn("取引先に押し直しを頼む", out)
        self.assertEqual(self.p(RV_SRC).read_bytes(), sent)
        r = self.rec(RV)
        self.assertEqual((r.st_partner, r.pull_at), ("未", ""))

        # 行ごとの印だけ入って、R責任者が空のまま返ってきた → まだ取り込まない
        stamp_partner(teams, approval=False)
        age(teams)
        code, out = self.pull("overwrite")
        self.assertNotIn("印影のない枠", out)
        self.assertIn("R責任者の枠に印影がない", out)
        self.assertEqual(self.p(RV_SRC).read_bytes(), sent)
        self.assertEqual(self.rec(RV).st_partner, "未")

        # R責任者も入ったものが返ってきた → 原本は送ったときのままなので、そのまま取り込める
        stamp_partner(teams)
        age(teams)
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertNotIn("送付後に元ファイルが変わっている", out)
        self.assertEqual(self.p(RV_SRC).read_bytes(), teams.read_bytes())
        self.assertEqual(self.rec(RV).st_partner, "済")

    def send_rv(self) -> Path:
        self.edit(RV, 指摘展開="済")  # 社外の記録表の自社捺印は「不要」（お客様がすべて押す）
        self.p(RV_TEAMS).parent.mkdir(parents=True)
        code, out = self.send("check")
        self.assertEqual(code, 0, out)
        teams = self.p(RV_TEAMS)
        write_review_record(teams, COMPLETE)
        return teams

    def test_pull_counts_picture_stamps(self):
        teams = self.send_rv()
        stamp_partner_pictures(teams)  # セルの値は空のまま、すべての枠に画像の印影
        age(teams)
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertNotIn("印影のない枠", out)
        self.assertEqual(self.rec(RV).st_partner, "済")

    def test_pull_picture_stamps_missing_approval_or_off_frame(self):
        teams = self.send_rv()
        stamp_partner_pictures(teams, skip_approval=True, off_frame=True)
        age(teams)
        sent = self.p(RV_SRC).read_bytes()
        code, out = self.pull("overwrite")
        self.assertEqual(code, 0, out)
        self.assertIn("変更承認・確認者で印影のない枠 1 件", out)
        self.assertIn("R責任者の枠に印影がない", out)
        self.assertEqual(self.p(RV_SRC).read_bytes(), sent)          # 取り込まない
        self.assertEqual(self.rec(RV).st_partner, "未")

    def test_pull_allow_unstamped_takes_in_but_stays_pending(self):
        """枠からずれて押してあるのを人が確かめた → 印影が足りなくても取り込む（取引先捺印は未のまま、人が済にする）。"""
        teams = self.send_rv()
        stamp_partner_pictures(teams, off_frame=True)
        age(teams)
        code, out = self.pull("list", "--allow-unstamped")
        self.assertIn("取り込み対象（取引先から返ってきたファイル）: 1 件", out)
        self.assertIn("変更承認・確認者で印影のない枠 1 件。取り込むが取引先捺印は未のまま", out)
        code, out = self.pull("overwrite", "--allow-unstamped")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.p(RV_SRC).read_bytes(), teams.read_bytes())
        r = self.rec(RV)
        self.assertEqual((r.st_partner, bool(r.pull_at)), ("未", True))
        self.assertIn("取り込んだが、取引先捺印を未のままにした行: 1 件", out)
        self.assertNotIn("送付後に原本が変わっていたが取り込んだ行", out)


class ExchangeConfigTest(unittest.TestCase):
    def test_bad_return_mode(self):
        with tempfile.TemporaryDirectory() as d:
            src = Path(__file__).resolve().parent.parent / "config.example.toml"
            cfg = Path(d) / "config.toml"
            cfg.write_text(src.read_text(encoding="utf-8").replace('return_mode = "same_name"',
                                                                    'return_mode = "mail"'), encoding="utf-8")
            with self.assertRaises(ConfigError):
                load_config(cfg)

    def test_defaults_when_section_missing(self):
        with tempfile.TemporaryDirectory() as d:
            src = Path(__file__).resolve().parent.parent / "config.example.toml"
            text = src.read_text(encoding="utf-8")
            start = text.index("[exchange]")
            end = text.index("settle_minutes = 2") + len("settle_minutes = 2")
            cfg = Path(d) / "config.toml"
            cfg.write_text(text[:start] + text[end:], encoding="utf-8")
            ex = load_config(cfg).exchange
            self.assertEqual((ex.return_mode, ex.return_dir, ex.settle_minutes), ("same_name", "返却", 2))


if __name__ == "__main__":
    unittest.main()
