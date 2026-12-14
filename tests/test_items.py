"""納品先・Teams のフォルダを案件ごとに指定する（dest_dir・teams_dir）テスト。

想定する実態:
- Teams は <略称>\\<アイテム名>\\<工程>\\成果物\\… （アイテムがなければ <略称>\\<工程>\\…）
- 納品先は <発注条件署名>\\<工程>\\… 。複数アイテムの案件は、アイテムのフォルダを作らず同じ工程フォルダに入れる
"""

import contextlib
import io
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from nohin.cli import main
from nohin.config import ConfigError, load_config, load_delivery
from nohin.manifest import read_manifest
from tests.dummy import make_demo

DOC_A = "結合試験仕様書_A.xlsx"
SIGN = "署名X"  # 発注条件署名（伏せ字）


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


class ItemFoldersTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        d = self.demo / "delivery.toml"
        text = d.read_text(encoding="utf-8")
        # 案件A・案件B を、同じ案件の2つのアイテムとみなす
        text = text.replace('root = "src/案件A"\n', f'root = "src/案件A"\ndest_dir = "{SIGN}"\nteams_dir = \'略称\\アイテム1\'\n')
        text = text.replace('root = "src/案件B"\n', f'root = "src/案件B"\ndest_dir = "{SIGN}"\nteams_dir = "略称/アイテム2"\n')
        d.write_text(text, encoding="utf-8")
        self.dfile = str(d)
        self.delivery = load_delivery(self.dfile, load_config(self.demo / "config.toml"))
        self.mpath = self.delivery.manifest_path
        code, out = run("collect", "-d", self.dfile)
        self.assertEqual(code, 0, out)

    def tearDown(self):
        self.tmp.cleanup()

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

    def issues(self):
        ws = load_workbook(self.mpath)["警告"]
        return [tuple("" if v is None else str(v) for v in row[:5]) for row in ws.iter_rows(min_row=2, values_only=True)]

    def test_collect_writes_each_folder(self):
        r = self.rec(DOC_A)
        self.assertEqual(r.dest_rel, f"{SIGN}/080.SD作成/{DOC_A}")
        self.assertEqual(r.teams_rel, f"略称/アイテム1/080.SD作成/{DOC_A}")
        rv = self.rec("レビュー記録表(社外)(1回目)_設計_B.xlsx")
        self.assertEqual(rv.dest_rel, f"{SIGN}/040.設計/成果物/レビュー記録表(社外)(1回目)_設計_B.xlsx")
        self.assertEqual(rv.teams_rel, "略称/アイテム2/040.設計/成果物/レビュー記録表(社外)(1回目)_設計_B.xlsx")
        # dest_dir・teams_dir を書かない案件はこれまでどおり案件名
        c = next(r for r in read_manifest(self.mpath)[0] if r.project == "案件C" and r.teams_rel)
        self.assertTrue(c.dest_rel.startswith("案件C/") and c.teams_rel.startswith("案件C/"))

    def test_send_to_item_folder(self):
        teams = self.demo / "teams" / "略称" / "アイテム1" / "080.SD作成"
        teams.mkdir(parents=True)
        self.edit(DOC_A, 自社捺印="済")
        code, out = run("send", "-d", self.dfile, "--mode", "check")
        self.assertEqual(code, 0, out)
        self.assertTrue((teams / DOC_A).is_file())
        self.assertFalse((self.demo / "teams" / SIGN).exists())

    def test_blank_teams_rel_uses_teams_dir(self):
        # Teams格納先(相対)が空なら、納品先(相対)の dest_dir を teams_dir に置き換える
        self.edit(DOC_A, 自社捺印="済", **{"Teams格納先(相対)": None})
        (self.demo / "teams" / "略称" / "アイテム1" / "080.SD作成").mkdir(parents=True)
        code, out = run("send", "-d", self.dfile, "--mode", "check")
        self.assertEqual(code, 0, out)
        self.assertIn(f"略称/アイテム1/080.SD作成/{DOC_A}  → 新規", out)
        self.assertEqual(self.rec(DOC_A).teams_rel, f"略称/アイテム1/080.SD作成/{DOC_A}")

    def test_old_rows_are_reported_with_hint(self):
        # dest_dir・teams_dir を足す前に作った行（先頭が案件名）
        self.edit(DOC_A, 自社捺印="済", **{"Teams格納先(相対)": f"案件A/080.SD作成/{DOC_A}"})
        code, out = run("send", "-d", self.dfile, "--mode", "list")
        self.assertIn("先頭が Teams のフォルダ「略称/アイテム1」と違う", out)

    def test_items_share_delivery_folder(self):
        code, out = run("deliver", "-d", self.dfile, "--mode", "check")
        dest = self.demo / "dest" / SIGN / "030.調査"
        self.assertTrue((dest / "調査検討書_A.xlsx").is_file(), out)
        self.assertTrue((dest / "調査検討書_B.xlsx").is_file(), out)
        self.assertFalse((self.demo / "dest" / SIGN / "アイテム1").exists())
        run("report", "-d", self.dfile)
        strays = [i for i in self.issues() if i[2] == "管理表にないファイル" and i[1] == SIGN]
        self.assertEqual(strays, [])

    def test_same_name_in_shared_folder_collides(self):
        self.edit("機能設計書_B.xlsx", **{"納品先(相対)": f"{SIGN}/040.設計/機能設計書_A.xlsx"})
        run("report", "-d", self.dfile)
        self.assertIn("納品先衝突", [i[2] for i in self.issues()])

    def test_names_differing_only_in_case_or_separator_collide(self):
        # Windows では大文字・小文字だけの違いは同じファイルになる。区切りの \ と / の違いもそろえて比べる
        other = f"{SIGN}\\040.設計\\機能設計書_a.XLSX"
        self.edit("機能設計書_B.xlsx", **{"納品先(相対)": other})
        run("report", "-d", self.dfile)
        hits = [i for i in self.issues() if i[2] == "納品先衝突"]
        self.assertEqual(len(hits), 1, self.issues())
        self.assertIn(f"{SIGN}/040.設計/機能設計書_A.xlsx", hits[0][3])
        self.assertIn(other, hits[0][3])


class OwnTeamsTest(unittest.TestCase):
    """自社の Teams（own_teams_root）にも deliver で置く。顧客は {quarter}/案件名/アイテム、自社は 案件名/{quarter}/アイテム。"""

    DOC = "調査検討書_A.xlsx"
    OWN_DOC_DIR = "own/案件名A/2026_4Q/アイテム1/030.調査"

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        d = self.demo / "delivery.toml"
        text = d.read_text(encoding="utf-8")
        text = text.replace('teams_root = "teams"\n',
                            'teams_root = "teams/{quarter}"\nown_teams_root = "own"\nquarter = "2026_4Q"\n')
        text = text.replace('root = "src/案件A"\n', f'root = "src/案件A"\ndest_dir = "{SIGN}"\n'
                            'teams_dir = \'案件名A\\アイテム1\'\nown_teams_dir = \'案件名A\\{quarter}\\アイテム1\'\n')
        d.write_text(text, encoding="utf-8")
        self.dfile = str(d)
        self.delivery = load_delivery(self.dfile, load_config(self.demo / "config.toml"))
        self.mpath = self.delivery.manifest_path
        code, out = run("collect", "-d", self.dfile)
        self.assertEqual(code, 0, out)

    def tearDown(self):
        self.tmp.cleanup()

    def rec(self, filename):
        return next(r for r in read_manifest(self.mpath)[0] if r.filename == filename)

    def deliver(self, mode):
        return run("deliver", "-d", self.dfile, "--mode", mode)

    def test_paths_with_quarter(self):
        self.assertEqual(self.delivery.teams_root.resolve(), (self.demo / "teams" / "2026_4Q").resolve())
        r = self.rec(self.DOC)
        self.assertEqual(r.teams_rel, "")  # 取引先捺印が要らないドキュメント
        self.assertEqual(r.own_teams_rel, f"案件名A/2026_4Q/アイテム1/030.調査/{self.DOC}")
        rv = self.rec("レビュー記録表(社外)(1回目)_調査_A.xlsx")
        self.assertEqual(rv.teams_rel, "案件名A/アイテム1/030.調査/成果物/レビュー記録表(社外)(1回目)_調査_A.xlsx")
        # own_teams_dir を書かない案件は案件名
        b = self.rec("調査検討書_B.xlsx")
        self.assertEqual(b.own_teams_rel, "案件B/030.調査/調査検討書_B.xlsx")

    def test_no_own_folder_skips_row(self):
        (self.demo / "own").mkdir()
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        self.assertIn("警告: 自社 Teams にフォルダなし", out)
        self.assertIn(f"{self.DOC}  フォルダ 案件名A/2026_4Q/アイテム1/030.調査 がありません（ルートの直下に 案件名A がありません）", out)
        self.assertFalse((self.demo / "dest" / SIGN / "030.調査" / self.DOC).exists())  # 納品先にも置かない
        self.assertFalse((self.demo / "own" / "案件名A").exists())  # フォルダは作らない
        self.assertEqual(self.rec(self.DOC).st_copy, "未")

    def test_copies_to_dest_and_own(self):
        (self.demo / self.OWN_DOC_DIR).mkdir(parents=True)
        code, out = self.deliver("list")
        self.assertIn(f"{SIGN}/030.調査/{self.DOC}  → 納品先 新規・自社 Teams 新規", out)
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        src = Path(self.rec(self.DOC).src).read_bytes()
        self.assertEqual((self.demo / self.OWN_DOC_DIR / self.DOC).read_bytes(), src)
        self.assertEqual((self.demo / "dest" / SIGN / "030.調査" / self.DOC).read_bytes(), src)
        self.assertEqual(self.rec(self.DOC).st_copy, "済")
        # 成果物のフォルダがない行は、まだ警告のまま
        self.assertIn("030_レビューチェックリスト_調査(社内)(1回目)_A.xlsx  フォルダ 案件名A/2026_4Q/アイテム1/030.調査/成果物 がありません", out)

    def test_different_file_in_own_teams(self):
        own = self.demo / self.OWN_DOC_DIR
        own.mkdir(parents=True)
        (own / self.DOC).write_bytes(b"old")
        code, out = self.deliver("check")
        self.assertEqual(code, 1, out)
        self.assertIn("自社 Teamsに違う内容の同名ファイルがあります", out)
        self.assertEqual((own / self.DOC).read_bytes(), b"old")
        code, out = self.deliver("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual((own / self.DOC).read_bytes(), Path(self.rec(self.DOC).src).read_bytes())
        saved = list((self.delivery.work_dir / "_backup").glob(
            f"*_納品コピー/自社Teams/案件名A/2026_4Q/アイテム1/030.調査/{self.DOC}"))
        self.assertEqual([p.read_bytes() for p in saved], [b"old"])

    def test_blank_own_teams_rel_uses_own_teams_dir(self):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == self.DOC)
        ws.cell(row, hm["自社Teams(相対)"]).value = None
        wb.save(self.mpath)
        (self.demo / self.OWN_DOC_DIR).mkdir(parents=True)
        code, out = self.deliver("check")
        self.assertEqual(code, 0, out)
        self.assertTrue((self.demo / self.OWN_DOC_DIR / self.DOC).is_file())
        self.assertEqual(self.rec(self.DOC).own_teams_rel, f"案件名A/2026_4Q/アイテム1/030.調査/{self.DOC}")


class ProjectDirConfigTest(unittest.TestCase):
    def load(self, extra: str, name: str = "案件A", head: str = ""):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "delivery.toml"
            p.write_text(f'[delivery]\nname = "x"\n{head}\n[[projects]]\nname = "{name}"\nroot = "src"\n{extra}\n',
                         encoding="utf-8")
            return load_delivery(p)

    def test_quarter(self):
        dv = self.load("own_teams_dir = '案件A\\{quarter}'", head='quarter = "2026_4Q"\n')
        self.assertEqual(dv.projects[0].own_teams_prefix, ["案件A", "2026_4Q"])
        with self.assertRaises(ConfigError):  # quarter がない
            self.load("teams_dir = '{quarter}\\案件A'")
        with self.assertRaises(ConfigError):  # 使えない置き換え
            self.load("teams_dir = '{year}\\案件A'", head='quarter = "2026_4Q"\n')
        with self.assertRaises(ConfigError):
            self.load("", head='quarter = "2026/4Q"\n')

    def test_prefixes(self):
        proj = self.load('teams_dir = \'略称\\アイテム1\\\'').projects[0]
        self.assertEqual(proj.teams_prefix, ["略称", "アイテム1"])
        self.assertEqual(proj.dest_prefix, ["案件A"])

    def test_rejects_bad_dirs(self):
        for extra in ('dest_dir = "C:/x"', 'teams_dir = "/x"', 'teams_dir = "a/../b"', "dest_dir = 1"):
            with self.assertRaises(ConfigError, msg=extra):
                self.load(extra)
        with self.assertRaises(ConfigError):
            self.load("", name="案件A/アイテム1")


if __name__ == "__main__":
    unittest.main()
