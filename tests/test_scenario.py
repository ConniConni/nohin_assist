"""シナリオテスト: 納品1回分を、準備から report の「判定: 完了」まで、実際の作業の順に通す。

コマンドごとの細かい場合分けは test_flow・test_stamp・test_exchange・test_deliver・test_redo にある。
ここでは、コマンドをつないだときに前の工程の結果が次の工程に正しく渡るか、
途中でつまずいたり間違えたりしたときに、README の手順で立て直して完了まで行けるかを確かめる。
シナリオとデータパターンの一覧は docs/シナリオテスト.md（A-1 などの番号はそこに対応する）。

  A 正常 / B ファイルの不足・遅れ・置き場所 / C 取引先とのやりとり・送付後の修正依頼 / D 納品後の修正
  E ツールを使わずに手で作業した / F 設定の誤り / G 操作の誤り / H 環境・相手の都合
"""

import contextlib
import io
import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from nohin.cli import main
from nohin.config import load_config, load_delivery
from nohin.manifest import read_manifest
from nohin.review_table import read_review_table
from nohin.xlsx_pictures import Picture, add_pictures, placed_pictures
from tests.dummy import COMPLETE, IN_ACTION, Finding, cl_name, rv_name, touch, write_review_record
from tests.scenario_data import (APPROVER, CL_IN_040, DOC_DESIGN, DOC_UR, DOC_UT, MISSING, PARTNER, PROJECT, QUARTER,
                                 RV_EX_040, RV_IN_040, RV_IN_060, SRC, item_root, make_scenario, make_standard,
                                 partner_return, standard_files, teams_rel, write_book)
from tests.test_exchange import FAKE_PNG, age, stamp_partner_pictures

try:
    import PIL  # noqa: F401
    HAS_PIL = True
except ImportError:  # stamp で印影を作るのに Pillow が要る。ない環境では飛ばす
    HAS_PIL = False

LOCK_NAME = "~$納品管理表_シナリオ納品.xlsx"   # Excel で管理表を開いているときにできるファイル
SHEET = "レビュー記録"
needs_pil = unittest.skipUnless(HAS_PIL, "Pillow がないため画像のテストを省略")


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


class ScenarioBase(unittest.TestCase):
    """データを作り、コマンドと人の作業を順に進める補助。置き場所は管理表の「納品先(相対)」などの列から引く。"""
    data: dict = {}      # make_scenario に渡すパターン
    standard = None      # None でなければ make_standard（missing の値を渡す）

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        out = Path(self.tmp.name) / "scenario"
        if self.standard is None:
            self.root = make_scenario(out, **self.data)
        else:
            self.root = make_standard(out, missing=self.standard)
        self.dfile = str(self.root / "delivery.toml")
        self.reload()

    def tearDown(self):
        self.tmp.cleanup()

    def reload(self) -> None:
        self.delivery = load_delivery(self.dfile, load_config(self.root / "config.toml"))

    # ---- コマンド
    def cmd(self, name: str, *args, code: int = 0) -> str:
        got, out = run(name, "-d", self.dfile, *args)
        self.assertEqual(got, code, out)
        return out

    # ---- 管理表
    @property
    def manifest(self) -> Path:
        return self.delivery.manifest_path

    def records(self) -> dict:
        return {r.filename: r for r in read_manifest(self.manifest)[0]}

    def planned(self) -> list:
        """未着の行（ファイル名が空のことがあるので、records() とは別に一覧で返す）。"""
        return [r for r in read_manifest(self.manifest)[0] if r.planned]

    def statuses(self) -> dict[str, tuple]:
        return {f: (r.st_share, r.st_self, r.st_send, r.st_partner, r.st_copy) for f, r in self.records().items()}

    def edit(self, filename: str, **values) -> None:
        """管理表を人が直したことにする（見出し → 値）。"""
        wb = load_workbook(self.manifest)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == filename)
        for header, v in values.items():
            ws.cell(row, hm[header], v)
        wb.save(self.manifest)

    def redo(self, filename: str, choice: str) -> None:
        """管理表の「やり直し」で、戻す段階を選ぶ。"""
        self.edit(filename, やり直し=choice)

    def issues(self, category: str) -> list[str]:
        ws = load_workbook(self.manifest)["警告"]
        return [str(row[3]) for row in ws.iter_rows(min_row=2, values_only=True) if row[2] == category]

    def request_status(self, name: str) -> str:
        """捺印依頼シートで、パスが name で終わる行の「捺印」列（なければ空）。"""
        ws = load_workbook(self.manifest)["捺印依頼"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if len(row) > 6 and str(row[3] or "").endswith(name):
                return row[6]
        return ""

    def confirm_issue(self, category: str) -> None:
        """警告シートで、種類が category の行を人が「確認済」にする。"""
        wb = load_workbook(self.manifest)
        ws = wb["警告"]
        hm = {c.value: c.column for c in ws[1]}
        rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["種類"]).value == category]
        self.assertTrue(rows, category)
        for r in rows:
            ws.cell(r, hm["確認済"], "確認済")
        wb.save(self.manifest)

    def snapshot(self) -> dict[str, int]:
        return {str(p): p.stat().st_mtime_ns for p in self.root.rglob("*") if p.is_file() and p.name != LOCK_NAME}

    def backups(self, label: str, name: str) -> list[Path]:
        return sorted((self.root / "work" / "_backup").glob(f"*_{label}/**/{name}"))

    # ---- 置き場所
    def src(self, name: str) -> Path:
        return Path(self.records()[name].src)

    def teams(self, name: str) -> Path:
        return self.delivery.teams_root / self.records()[name].teams_rel

    def dest(self, name: str) -> Path:
        return self.delivery.dest_root / self.records()[name].dest_rel

    def own(self, name: str) -> Path:
        return self.delivery.own_teams_root / self.records()[name].own_teams_rel

    # ---- 人の作業
    def human_self_stamps(self) -> None:
        """指摘展開・ドキュメントの自社捺印（どちらも手作業）を済にする。"""
        for name, r in self.records().items():
            if r.st_share == "未":
                self.edit(name, 指摘展開="済")
            if r.kind == "ドキュメント" and r.st_self == "未":
                self.edit(name, 自社捺印="済")

    def partner_returns(self, *, returned: str = "", skip_approval: tuple[str, ...] = ()) -> None:
        """取引先が Teams のファイルに捺印して返す（同期待ちの時間は過ぎたことにする）。

        送ったままのものだけを返す。ドキュメントは中身が変わったファイル、レビュー記録表はすべての枠に画像の印影。
        returned: 返却フォルダに返すときの、そのフォルダ名（return_dir の運用。config.toml も合わせてある）。
        skip_approval: R責任者を押し忘れるレビュー記録表。
        """
        names = partner_return(self.root, skip_approval=skip_approval)
        self.assertTrue(names)
        if returned:
            for name in names:
                self.assertTrue((self.teams(name).parent / returned / name).is_file(), name)

    def partner_restamps(self, name: str, text: str = "押し直した") -> None:
        """取引先が、Teams のファイルに前の印影の上から押し直して保存する。"""
        path = self.teams(name)
        if self.records()[name].kind == "レビュー記録表":
            stamp_partner_pictures(path)
        else:
            write_book(path, f"{name}（{text}）")
        age(path)

    # ---- 一連の工程
    def collect(self) -> str:
        run("collect", "-d", self.dfile, "--check-names")
        self.assertFalse(self.manifest.exists())                            # 判定を見るだけで管理表は作らない
        out = self.cmd("collect")
        self.assertIn("判定: 未完了", out)
        return out

    def self_stamps(self) -> None:
        self.human_self_stamps()
        before = self.snapshot()
        self.cmd("stamp")
        self.assertEqual(self.snapshot(), before)                          # list は何も変えない
        self.cmd("stamp", "--mode", "overwrite")

    def exchange(self, **returns) -> None:
        self.cmd("send", "--mode", "check")
        self.cmd("report")
        self.partner_returns(**returns)
        self.cmd("pull", "--mode", "overwrite")

    def deliver(self) -> None:
        before = self.snapshot()
        self.cmd("deliver")
        self.assertEqual(self.snapshot(), before)                          # list は何も変えない
        self.cmd("deliver", "--mode", "check")

    def to_complete(self) -> None:
        """collect から納品コピーまでを通して、完了にする。"""
        self.collect()
        self.self_stamps()
        self.exchange()
        self.deliver()
        self.assert_complete()

    def assert_complete(self) -> None:
        """report が完了で、すべての行が済か不要。納品先と自社の Teams に、作業元と同じ中身がある。"""
        self.assertIn("判定: 完了", self.cmd("report"))
        for name, r in self.records().items():
            if r.target == "除外":
                continue
            self.assertTrue({r.st_share, r.st_self, r.st_send, r.st_partner, r.st_copy} <= {"済", "不要"}, name)
            self.assertEqual(self.dest(name).read_bytes(), self.src(name).read_bytes(), name)
            self.assertEqual(self.own(name).read_bytes(), self.src(name).read_bytes(), name)


# ================================================================ A 正常

@needs_pil
class StandardDeliveryTest(ScenarioBase):
    """A-1: 実際に近い納品（3案件・アイテム混在・工程は案件ごと・レビュー複数回）を、準備から完了まで通す。"""
    standard = False

    def test_full_delivery(self):
        out = self.collect()
        self.assertIn("全 82 行（対象 82 / 要確認 0 / 除外 0）", out)
        self.assertIn("エラー 0 件 / 警告 0 件", out)

        self.self_stamps()
        internal = [r for r in self.records().values() if r.kind == "レビュー記録表" and r.side == "社内"]
        self.assertTrue(internal)
        for r in internal:                                                 # 2回目のレビューの記録表も押せる
            self.assertEqual(r.st_self, "済", r.filename)
            self.assertTrue(placed_pictures(r.src, SHEET), r.filename)

        self.exchange()
        self.assertTrue(all(r.st_partner in ("済", "不要") for r in self.records().values()))
        self.deliver()
        self.assert_complete()

        # アイテムが2つある案件Bは、同じ発注フォルダにまとめて納品し、Teams はアイテムごと
        for item, tag in (("アイテム1", "B1"), ("アイテム2", "B2")):
            design = f"機能設計書_{tag}.xlsx"
            self.assertTrue((self.root / "dest" / "発注B" / "040.設計" / design).is_file())
            self.assertTrue((self.root / "teams" / QUARTER / "案件B" / item / "040.設計" / design).is_file())
            self.assertTrue((self.root / "own_teams" / "案件B" / QUARTER / item / "040.設計" / design).is_file())
        # 工程が案件ごとに違う: 案件C は試験だけ、案件B は設計まで
        self.assertFalse((self.root / "dest" / "発注C" / "040.設計").exists())
        self.assertFalse((self.root / "dest" / "発注B" / "060.UD作成").exists())

        # もう一度流しても何も増えない（二重に押さない・送らない・コピーしない）
        before = self.snapshot()
        self.assertIn("押すファイル・済にできるファイルがない", self.cmd("stamp", "--mode", "overwrite"))
        self.cmd("send", "--mode", "check")
        self.cmd("deliver", "--mode", "check")
        self.assertIn("判定: 完了", self.cmd("collect"))
        work = str(self.root / "work")
        changed = [p for p, t in self.snapshot().items() if before.get(p) != t]
        self.assertTrue(all(p.startswith(work) for p in changed), changed)  # 変わったのは管理表とログだけ


@needs_pil
class DocumentStampTest(ScenarioBase):
    """A-2: ドキュメントの自社捺印も stamp で押す（stamp_documents = true の案件）。手で済にするのは指摘展開だけ。"""
    data = {"doc_stamp": True}

    def test_documents_stamped_by_tool(self):
        self.collect()
        for name, r in self.records().items():
            if r.st_share == "未":
                self.edit(name, 指摘展開="済")
        out = self.cmd("stamp")
        self.assertIn("押すドキュメント: 3 件", out)
        self.assertIn(f"まだ押せない: 仕様書側 作成（仕様書が未捺印: {DOC_UT}）", out)

        self.cmd("stamp", "--mode", "overwrite")       # 設計書・仕様書・成績書の成績書側を押す
        recs = self.records()
        self.assertEqual([recs[n].st_self for n in (DOC_DESIGN, DOC_UT, DOC_UR)], ["済", "済", "未"])
        self.cmd("stamp", "--mode", "overwrite")       # 仕様書の印影を成績書の仕様書側に写す
        self.assertEqual(self.records()[DOC_UR].st_self, "済")
        self.assertIn("押すファイル・済にできるファイルがない", self.cmd("stamp", "--mode", "overwrite"))

        self.exchange()
        self.deliver()
        self.assert_complete()


# ================================================================ B ファイルの不足・遅れ・置き場所

@needs_pil
class MissingFilesTest(ScenarioBase):
    """B-1: 内部Rv の記録表・チェックリストが足りない → 未着の行 → 2件は届き、1件は納品しない → 完了。"""
    standard = True

    def test_missing_review_files(self):
        out = self.collect()
        self.assertIn("まだファイルがない行（未着）が 3 件", out)
        self.assertEqual(len(self.planned()), 3)

        self.self_stamps()
        self.exchange()
        self.deliver()
        self.assertIn("判定: 未完了", self.cmd("report"))

        # 届いた: 案件A の設計の社内1回目の記録表と、案件B_1 の設計の社内2回目のチェックリスト
        rv, _, cl_b1 = MISSING
        write_review_record(item_root(self.root, "案件A") / standard_files("案件A")[rv], COMPLETE)
        write_book(item_root(self.root, "案件B_1") / standard_files("案件B_1")[cl_b1], "遅れて届いたチェックリスト")
        self.assertIn("結び付けた", self.cmd("collect"))
        recs = self.records()
        self.assertEqual((recs[rv].st_self, recs[cl_b1].st_copy), ("未", "未"))

        # 案件C のチェックリストは納品しない → 未着の行を「除外」
        left = self.planned()
        self.assertEqual(len(left), 1)
        wb = load_workbook(self.manifest)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        for row in range(2, ws.max_row + 1):
            if ws.cell(row, hm["ID"]).value == left[0].id:
                ws.cell(row, hm["対象"], "除外")
        wb.save(self.manifest)

        self.cmd("stamp", "--mode", "overwrite")
        self.cmd("deliver", "--mode", "check")
        self.assert_complete()


@needs_pil
class LateAndAddedFilesTest(ScenarioBase):
    """B-2: ファイルが途中で増える → 追記しても入力済みのステータスは残り、増えた分だけ進める。"""

    def test_files_added_midway(self):
        self.collect()
        self.self_stamps()
        stamped = self.statuses()

        rv2, cl2 = rv_name("040", "社内", 2, "S"), cl_name("040", "社内", 2, "S")
        base = self.src(RV_IN_040).parent
        write_review_record(base / rv2, COMPLETE)
        write_book(base / cl2, "2回目のチェックリスト")
        self.assertIn("判定: 未完了", self.cmd("collect"))
        now = self.statuses()
        self.assertEqual({k: now[k] for k in stamped}, stamped)            # 入力済みのステータスは残る
        self.assertEqual(now[rv2], ("不要", "未", "不要", "不要", "未"))
        self.assertEqual(now[cl2], ("不要", "不要", "不要", "不要", "未"))

        self.cmd("stamp", "--mode", "overwrite")                           # 増えた記録表だけを押す
        self.assertEqual(self.statuses()[rv2][1], "済")
        self.assertEqual(len(placed_pictures(self.src(RV_IN_040), SHEET)), 5)   # 前の記録表に二重に押さない
        self.exchange()
        self.deliver()
        self.assert_complete()


@needs_pil
class LateReviewRecordTest(ScenarioBase):
    """B-2: 単体の社内レビュー記録表が遅れて届く（未着の行 → 届いたら埋まる）。"""
    data = {"planned": True}

    def test_late_review_record(self):
        self.collect()
        self.assertEqual([r.filename for r in self.planned()], [""])              # ファイル名のない未着の行

        self.self_stamps()
        self.exchange()
        self.deliver()
        out = self.cmd("report")
        self.assertIn("判定: 未完了", out)
        self.assertIn("未着", out)

        write_review_record(self.root / "src" / PROJECT / SRC[RV_IN_060], [])
        self.cmd("collect")
        self.assertEqual(self.planned(), [])
        recs = self.records()
        self.assertEqual(recs[RV_IN_060].st_self, "未")
        self.cmd("stamp", "--mode", "overwrite")
        self.cmd("deliver", "--mode", "check")
        self.assert_complete()
        self.assertEqual(len(self.records()), 8)


@needs_pil
class TidyUpTest(ScenarioBase):
    """B-3: 管理表を作ったら、置き場所の誤り・名前の誤り・未着が見つかる → 片づけて作り直し → 完了。"""

    def test_fix_findings_before_work(self):
        inside = self.root / "src" / PROJECT / "040.設計" / "成果物" / "内部Rv"
        outside = inside.parent / "外部Rv"
        rv2, misnamed = rv_name("040", "社内", 2, "S"), "レビュー記録表_設計_S.xlsx"
        write_review_record(outside / rv2, COMPLETE)                       # 社内の記録表を外部Rv に置いた
        write_book(inside / misnamed, "名前の誤り")                          # 命名規則に合わない
        out = self.cmd("collect")
        self.assertIn("対象が「要確認」の行が 2 件", out)
        for word in ("社内外不一致", "規則外", "未着"):                       # 未着: 2回目の社内チェックリストがまだない
            self.assertIn(word, out)

        # ステータスを入れる前なので、ファイルを直して管理表を作り直す（README ④）
        shutil.move(outside / rv2, inside / rv2)
        write_book(inside / cl_name("040", "社内", 2, "S"), "2回目のチェックリスト")
        out = self.cmd("collect", "--new")
        self.assertIn("対象が「要確認」の行が 1 件", out)                     # 名前の誤りだけが残る
        self.assertNotIn("社内外不一致", out)
        self.edit(misnamed, 対象="除外")                                     # 納品しない

        self.self_stamps()
        self.exchange()
        self.deliver()
        self.assert_complete()
        self.assertFalse((self.root / "dest" / PROJECT / "040.設計" / "成果物" / misnamed).exists())
        self.assertEqual(self.records()[rv2].st_copy, "済")


@needs_pil
class DeletedSourceTest(ScenarioBase):
    """B-4: 作業元のファイルをうっかり消した → 「元ファイルなし」で完了にならず、コピーしない → 戻して完了。"""

    def test_source_deleted_by_mistake(self):
        self.to_complete()

        # 納品後に、作業元の単体試験仕様書を消してしまった → 納品先に最新の版があるので、作業元に戻す
        lost = self.src(DOC_UT)
        lost.unlink()
        out = self.cmd("report")
        self.assertIn("判定: 未完了", out)
        self.assertIn("元ファイルなし", out)
        shutil.copy2(self.dest(DOC_UT), lost)
        self.assert_complete()

        # 押したあと・納品の前に消した社内レビュー記録表は、deliver がコピーしない → ごみ箱から戻す
        rv2 = rv_name("040", "社内", 2, "S")
        write_review_record(self.src(RV_IN_040).parent / rv2, COMPLETE)
        write_book(self.src(RV_IN_040).parent / cl_name("040", "社内", 2, "S"), "2回目のチェックリスト")
        self.cmd("collect")
        self.cmd("stamp", "--mode", "overwrite")
        place = self.src(rv2)
        stamped = place.read_bytes()
        keep = self.root / "ごみ箱" / rv2
        keep.parent.mkdir()
        shutil.move(place, keep)
        self.assertIn("元ファイルなし", self.cmd("deliver"))
        self.cmd("deliver", "--mode", "check")
        self.assertEqual(self.records()[rv2].st_copy, "未")
        shutil.move(keep, place)
        self.assertEqual(place.read_bytes(), stamped)
        self.cmd("deliver", "--mode", "check")
        self.assert_complete()


@needs_pil
class UnfinishedInternalReviewTest(ScenarioBase):
    """B-6: 社内レビュー記録表の処置が終わっていない → stamp は押せる欄だけ押して「未」のまま → 埋める → 押せる。"""

    def test_stamp_waits_for_actions(self):
        write_review_record(self.root / "src" / PROJECT / SRC[RV_IN_040], [COMPLETE[0], IN_ACTION])
        self.collect()
        self.human_self_stamps()
        out = self.cmd("stamp", "--mode", "overwrite")
        self.assertIn("まだ押せない: 承認欄 R責任者（完了日のない指摘がある）", out)
        self.assertIn("残りの欄があるため自社捺印を未のままにした行: 1 件", out)
        recs = self.records()
        self.assertEqual((recs[RV_IN_040].st_self, recs[RV_IN_060].st_self), ("未", "済"))
        self.assertEqual(len(placed_pictures(self.src(RV_IN_040), SHEET)), 3)   # 押せる欄だけ押した

        write_review_record(self.src(RV_IN_040), COMPLETE)                 # 処置が終わった
        self.cmd("stamp", "--mode", "overwrite")
        self.assertEqual(self.records()[RV_IN_040].st_self, "済")
        self.assertEqual(len(placed_pictures(self.src(RV_IN_040), SHEET)), 5)
        self.exchange()
        self.deliver()
        self.assert_complete()


# ================================================================ C 取引先とのやりとり・送付後の修正依頼

@needs_pil
class PartnerForgotStampTest(ScenarioBase):
    """C-1: 取引先の R責任者の印が欠けて返ってくる → 取り込まない → 押し直してもらう → 取り込んで完了。"""

    def test_missing_partner_stamp(self):
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        sent = self.src(RV_EX_040).read_bytes()
        self.partner_returns(skip_approval=(RV_EX_040,))
        out = self.cmd("pull", "--mode", "overwrite")
        self.assertIn("印影が足りない（取り込まない）: 1 件", out)
        self.assertIn("R責任者の枠に印影がない", out)
        self.assertEqual(self.src(RV_EX_040).read_bytes(), sent)          # 原本は送ったときのまま
        recs = self.records()
        self.assertEqual((recs[RV_EX_040].st_partner, recs[DOC_DESIGN].st_partner), ("未", "済"))
        self.cmd("report")
        self.assertEqual(self.request_status(RV_EX_040), "未")
        self.cmd("deliver", "--mode", "check")                             # 取引先捺印が未の記録表はコピーしない
        self.assertFalse(self.dest(RV_EX_040).exists())

        teams = self.teams(RV_EX_040)
        res = read_review_table(teams, load_config(self.root / "config.toml").review_table)
        add_pictures(teams, res.sheet, [Picture(range=res.approvals[0][1], png=FAKE_PNG, name="取引先印 R責任者")])
        age(teams)
        out = self.cmd("pull", "--mode", "overwrite")
        self.assertNotIn("送付後に元ファイルが変わっている", out)
        self.assertEqual(self.records()[RV_EX_040].st_partner, "済")
        self.assertEqual(self.src(RV_EX_040).read_bytes(), teams.read_bytes())

        self.deliver()
        self.assert_complete()


@needs_pil
class FixRequestBeforeStampTest(ScenarioBase):
    """C-2: 押してもらう前に修正依頼（連絡だけ）→ 作業元を直す →「やり直し」送付から → 送り直す → 完了。"""

    def test_fix_source_and_resend(self):
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        self.assertIn("未返却: 2 件", self.cmd("pull"))

        write_book(self.src(DOC_DESIGN), "修正依頼を受けて直した機能設計書")
        fixed = self.src(DOC_DESIGN).read_bytes()
        self.redo(DOC_DESIGN, "送付から")
        out = self.cmd("send", "--mode", "check", code=1)                  # Teams に送った版があるので止まる
        self.assertIn("やり直し: 1 行のステータスを戻しました", out)
        self.assertIn("1件も送らずに止めました", out)
        recs = self.records()
        self.assertEqual((recs[DOC_DESIGN].st_send, recs[DOC_DESIGN].redo), ("未", ""))   # 止まっても戻したまま
        self.assertEqual(recs[RV_EX_040].st_send, "済")                    # ほかの行は送ったまま
        self.cmd("send", "--mode", "overwrite")
        self.assertEqual(self.teams(DOC_DESIGN).read_bytes(), fixed)
        self.assertTrue(self.backups("取引先送付", DOC_DESIGN))

        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite")
        self.deliver()
        self.assert_complete()


@needs_pil
class FixOnTeamsBeforeStampTest(ScenarioBase):
    """C-3: 押してもらう前に修正依頼 → 客先 Teams のファイルを直す → 押してもらう → 取り込む。

    記録表は、直しただけ（押す前）だと印影が足りないので取り込まない。ドキュメントは、返ってきたとみなして
    直しただけの版を取り込み「済」になる（済は仮）。押されたあとは「取り込み後に Teams が更新」の警告で気づき、
    「やり直し」で取り込みからやり直す。
    """

    def test_fix_on_teams(self):
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")

        # こちらが客先 Teams のファイルを直す（まだ押されていない）
        write_book(self.teams(DOC_DESIGN), "Teams で直した機能設計書")
        write_review_record(self.teams(RV_EX_040), COMPLETE + [Finding("Teams で追記した指摘")])
        for name in PARTNER:
            age(self.teams(name))
        out = self.cmd("pull", "--mode", "overwrite")
        self.assertIn("印影が足りない（取り込まない）: 1 件", out)
        recs = self.records()
        self.assertEqual((recs[DOC_DESIGN].st_partner, recs[RV_EX_040].st_partner), ("済", "未"))
        self.assertEqual(self.src(DOC_DESIGN).read_bytes(), self.teams(DOC_DESIGN).read_bytes())

        # 取引先が押した → ドキュメントは「取り込み後に Teams が更新」→ 取り込みから。記録表はそのまま取り込める
        for name in PARTNER:
            self.partner_restamps(name)
        self.cmd("report")
        warn = self.issues("取り込み後に Teams が更新")
        self.assertEqual(len(warn), 1, warn)
        self.assertIn(DOC_DESIGN, warn[0])
        self.redo(DOC_DESIGN, "取り込みから")
        self.cmd("pull", "--mode", "overwrite")
        for name in PARTNER:
            self.assertEqual(self.src(name).read_bytes(), self.teams(name).read_bytes(), name)
            self.assertEqual(self.records()[name].st_partner, "済")
        self.deliver()
        self.assert_complete()
        self.assertEqual(self.issues("取り込み後に Teams が更新"), [])


@needs_pil
class FixRequestAfterPullTest(ScenarioBase):
    """C-4: 押して取り込んだあとに修正依頼 → 作業元を直す →「やり直し」送付から → 押し直してもらう → 取り込む。"""

    def test_fix_source_after_pull(self):
        self.collect()
        self.self_stamps()
        self.exchange()
        self.assertEqual([self.records()[n].st_partner for n in PARTNER], ["済", "済"])

        write_book(self.src(DOC_DESIGN), "取り込んだあとで直した機能設計書（前の印影は残したまま）")
        self.redo(DOC_DESIGN, "送付から")
        self.assertIn("1件も送らずに止めました", self.cmd("send", "--mode", "check", code=1))
        self.cmd("send", "--mode", "overwrite")
        self.assertEqual(self.teams(DOC_DESIGN).read_bytes(), self.src(DOC_DESIGN).read_bytes())
        self.assertIn("送ったときのまま", self.cmd("pull"))                  # 押し直してもらうまで取り込まない
        self.assertEqual(self.records()[DOC_DESIGN].st_partner, "未")

        self.partner_restamps(DOC_DESIGN)
        self.cmd("pull", "--mode", "overwrite")
        self.assertEqual(self.records()[DOC_DESIGN].st_partner, "済")
        self.deliver()
        self.assert_complete()


@needs_pil
class FixOnTeamsAfterPullTest(ScenarioBase):
    """C-5: 押して取り込んだあとに修正依頼 → 客先 Teams のファイルを直して押し直してもらう → 取り込みから。"""

    def test_fix_on_teams_after_pull(self):
        self.collect()
        self.self_stamps()
        self.exchange()

        # 管理表は済のまま、客先 Teams を直す。pull は済の行を見ないので、直しただけの版は取り込まれない
        write_book(self.teams(DOC_DESIGN), "Teams で直した機能設計書")
        age(self.teams(DOC_DESIGN))
        self.cmd("pull", "--mode", "overwrite")
        self.assertNotEqual(self.src(DOC_DESIGN).read_bytes(), self.teams(DOC_DESIGN).read_bytes())
        self.cmd("report")
        self.assertTrue(self.issues("取り込み後に Teams が更新"))           # 直した時点で気づける

        # 押し直してもらってから、取り込みからやり直す
        self.partner_restamps(DOC_DESIGN)
        self.redo(DOC_DESIGN, "取り込みから")
        out = self.cmd("pull", "--mode", "overwrite")
        self.assertNotIn("送付後に元ファイルが変わっている", out)
        self.assertEqual(self.src(DOC_DESIGN).read_bytes(), self.teams(DOC_DESIGN).read_bytes())
        self.assertEqual(self.records()[DOC_DESIGN].st_send, "済")          # 送り直さない
        self.deliver()
        self.assert_complete()


@needs_pil
class PartialResendTest(ScenarioBase):
    """C-6: 送り直す行と、初めて送る行が同時にある → check は全体を止める → overwrite で両方送る。"""

    def test_resend_with_first_send(self):
        self.collect()
        self.human_self_stamps()
        self.edit(RV_EX_040, 指摘展開="未")                                  # 記録表はまだ展開していない
        self.cmd("stamp", "--mode", "overwrite")
        self.cmd("send", "--mode", "check")
        self.assertEqual(self.records()[RV_EX_040].st_send, "未")

        write_book(self.src(DOC_DESIGN), "修正依頼を受けて直した機能設計書")
        self.redo(DOC_DESIGN, "送付から")
        self.edit(RV_EX_040, 指摘展開="済")
        self.cmd("send", "--mode", "check", code=1)
        self.assertFalse(self.teams(RV_EX_040).exists())                   # 初めて送る行も送らない
        self.cmd("send", "--mode", "overwrite")
        self.assertEqual([self.records()[n].st_send for n in PARTNER], ["済", "済"])
        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite")
        self.deliver()
        self.assert_complete()


@needs_pil
class ChangedAfterSendTest(ScenarioBase):
    """C-8: 送ったあとで作業元を直した → 取引先は直す前の版に押して返す → 取り込みが止まる → 送り直す。"""

    def test_fix_after_sending(self):
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        write_book(self.src(DOC_DESIGN), "送ったあとで直した機能設計書")
        fixed = self.src(DOC_DESIGN).read_bytes()

        self.partner_returns()
        self.assertIn("送付後に元ファイルが変わっている", self.cmd("pull", "--mode", "overwrite"))
        self.assertEqual(self.src(DOC_DESIGN).read_bytes(), fixed)          # 直した原本を守る
        self.assertEqual(self.records()[RV_EX_040].st_partner, "済")      # ほかの行は取り込まれる

        self.redo(DOC_DESIGN, "送付から")
        self.assertIn("1件も送らずに止めました", self.cmd("send", "--mode", "check", code=1))
        self.cmd("send", "--mode", "overwrite")
        self.assertEqual(self.teams(DOC_DESIGN).read_bytes(), fixed)
        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite")
        self.assertEqual(self.records()[DOC_DESIGN].st_partner, "済")
        self.deliver()
        self.assert_complete()


# ================================================================ D 納品後の修正

@needs_pil
class FixAfterDeliveryTest(ScenarioBase):
    """D-1〜D-3: 納品したあとで誤りが見つかって作業元を直す。捺印の要否で手順が変わる。"""

    def setUp(self):
        super().setUp()
        self.to_complete()

    def test_checklist_is_just_recopied(self):
        """D-1: チェックリストを直す → 警告 → deliver-overwrite で置き直す。"""
        write_book(self.src(CL_IN_040), "納品後に直したチェックリスト")
        self.cmd("report")
        self.assertIn("overwrite で置き直して", self.issues("納品後に原本が更新")[0])
        self.assertIn("1件もコピーせずに止めました", self.cmd("deliver", "--mode", "check", code=1))
        self.cmd("deliver", "--mode", "overwrite")
        self.assertTrue(self.backups("納品コピー", CL_IN_040))
        self.assert_complete()

    def test_partner_stamped_doc_needs_restamp(self):
        """D-2: 取引先捺印が要るドキュメントを直す → deliver は置き直さない → 送付から → 押し直し → 置き直す。"""
        old = self.dest(DOC_DESIGN).read_bytes()
        write_book(self.src(DOC_DESIGN), "納品後に直した機能設計書")
        self.cmd("report")
        self.assertIn("「送付から」を選ぶ", self.issues("納品後に原本が更新")[0])
        self.assertIn("納品後に原本が変わった", self.cmd("deliver", "--mode", "overwrite"))
        self.assertEqual(self.dest(DOC_DESIGN).read_bytes(), old)          # 押していない版を納品しない

        self.redo(DOC_DESIGN, "送付から")
        self.cmd("send", "--mode", "check", code=1)
        self.cmd("send", "--mode", "overwrite")
        self.partner_restamps(DOC_DESIGN)
        self.cmd("pull", "--mode", "overwrite")
        self.assertIn("1件もコピーせずに止めました", self.cmd("deliver", "--mode", "check", code=1))
        self.cmd("deliver", "--mode", "overwrite")
        self.assert_complete()

    def test_internal_review_needs_restamp(self):
        """D-3: 社内レビュー記録表に指摘を足す →「やり直し」自社捺印から → stamp → 置き直す。"""
        write_review_record(self.src(RV_IN_040), COMPLETE + [Finding("納品後に見つかった指摘")])
        self.cmd("report")
        self.assertIn("「自社捺印から」を選ぶ", self.issues("納品後に原本が更新")[0])
        self.redo(RV_IN_040, "自社捺印から")
        self.cmd("stamp", "--mode", "overwrite")
        self.assertEqual(len(placed_pictures(self.src(RV_IN_040), SHEET)), 7)   # 変更承認3・確認者3・R責任者
        self.cmd("deliver", "--mode", "overwrite")
        self.assert_complete()


# ================================================================ E ツールを使わずに手で作業した

@needs_pil
class ManualWorkTest(ScenarioBase):
    """E-1〜E-4: 手で作業したとき、管理表をどう扱えば完了まで行けるか。"""

    def place_on_teams_by_hand(self, name: str) -> None:
        self.teams(name).parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(self.src(name), self.teams(name))

    def test_placed_on_teams_then_send_check(self):
        """E-1: 客先 Teams に手で置き、「未」のまま send-check → 同じ内容で済 → そのまま完了まで。"""
        self.collect()
        self.self_stamps()
        for name in PARTNER:
            self.place_on_teams_by_hand(name)
        self.assertIn("同じ内容で済にしたもの 2 件", self.cmd("send", "--mode", "check"))
        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite")
        self.deliver()
        self.assert_complete()

    def test_placed_on_teams_and_marked_done_by_hand(self):
        """E-2: 客先 Teams に手で置き、自分で「済」にした → 返ってきても pull が止まる → 確かめて force で取り込む。

        送付時のサイズ・更新日時が記録されないので、作業元が変わったかを確かめられない（今の動き）。
        手で置いたときは、自分で「済」にせず send-check を流す（E-1）。
        """
        self.collect()
        self.self_stamps()
        for name in PARTNER:
            self.place_on_teams_by_hand(name)
            self.edit(name, 取引先送付="済")
        self.partner_returns()
        self.assertIn("送付後に元ファイルが変わっている", self.cmd("pull", "--mode", "overwrite"))
        self.assertEqual([self.records()[n].st_partner for n in PARTNER], ["未", "未"])
        # 作業元は送ったときのままと確かめられたので、返ってきたファイルを残す
        self.cmd("pull", "--mode", "overwrite", "--allow-changed-src")
        self.assertEqual([self.records()[n].st_partner for n in PARTNER], ["済", "済"])
        self.deliver()
        self.assert_complete()

    def test_stamped_by_hand(self):
        """E-3: 社内レビュー記録表を手で押した（「済」にし忘れた）→ stamp が「済にできる」で済にする。"""
        self.collect()
        self.self_stamps()
        self.edit(RV_IN_040, 自社捺印="未")
        self.assertIn("済にできる", self.cmd("stamp", "--mode", "overwrite"))
        self.assertEqual(self.records()[RV_IN_040].st_self, "済")
        self.assertEqual(len(placed_pictures(self.src(RV_IN_040), SHEET)), 5)   # 二重に押さない
        self.exchange()
        self.deliver()
        self.assert_complete()

    def test_manual_row(self):
        """E-4: 「手動」の行は、ツールは送らない・コピーしない → 人が置いて「済」にする → 完了。"""
        self.collect()
        self.edit(DOC_DESIGN, 対象="手動")
        self.self_stamps()
        self.assertIn("手で受け渡し", self.cmd("send", "--mode", "check"))
        self.assertFalse(self.teams(DOC_DESIGN).exists())
        self.partner_returns()                                             # 記録表だけ返る
        self.cmd("pull", "--mode", "overwrite")
        # 機能設計書は人が受け渡して、押したものを作業元に置き、ステータスを「済」にする
        write_book(self.src(DOC_DESIGN), "人が受け渡して押してもらった機能設計書")
        self.edit(DOC_DESIGN, 取引先送付="済", 取引先捺印="済")
        self.cmd("deliver", "--mode", "check")
        self.assertFalse(self.dest(DOC_DESIGN).exists())                    # 手動の行はコピーしない
        for place in (self.dest(DOC_DESIGN), self.own(DOC_DESIGN)):
            place.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(self.src(DOC_DESIGN), place)
        self.edit(DOC_DESIGN, 納品コピー="済")
        self.assert_complete()


# ================================================================ F 設定の誤り

@needs_pil
class SettingMistakeTest(ScenarioBase):
    """F-1〜F-5: delivery.toml・config.toml の誤りに、作業の途中で気づいた。"""

    def rewrite(self, name: str, old: str, new: str) -> None:
        p = self.root / name
        text = p.read_text(encoding="utf-8")
        self.assertIn(old, text)
        p.write_text(text.replace(old, new), encoding="utf-8")
        self.reload()

    def test_delivery_name_changed(self):
        """F-1: 管理表を作ったあとで納品名（name）を直した → 前の管理表の名前を新しい名前に変える。"""
        self.collect()
        self.self_stamps()
        old = self.manifest
        self.rewrite("delivery.toml", 'name = "シナリオ納品"', 'name = "シナリオ納品12月"')
        self.assertIn("管理表がありません", self.cmd("report", code=2))
        shutil.move(old, self.manifest)
        self.cmd("report")
        self.assertEqual(self.records()[RV_IN_040].st_self, "済")           # ステータスは前の管理表のまま
        self.exchange()
        self.deliver()
        self.assert_complete()

    def test_dest_root_wrong_after_delivery(self):
        """F-2: 納品先（dest_root）を間違えて納品した → 直す → 「納品先なし」→ deliver-check で置き直す。"""
        self.rewrite("delivery.toml", 'dest_root = "dest"', 'dest_root = "dest_誤り"')
        self.collect()
        self.self_stamps()
        self.exchange()
        self.deliver()
        self.assertIn("判定: 完了", self.cmd("report"))
        self.rewrite("delivery.toml", 'dest_root = "dest_誤り"', 'dest_root = "dest"')
        out = self.cmd("report")
        self.assertIn("判定: 未完了", out)
        self.assertIn("納品先なし", out)
        self.cmd("deliver", "--mode", "check")
        self.assert_complete()
        self.assertTrue((self.root / "dest_誤り").is_dir())                 # 間違った場所は手で消す

    def test_teams_root_wrong_after_send(self):
        """F-3: 客先 Teams（teams_root）を間違えて送った → 直す →「やり直し」送付から → 送り直す。"""
        for p in (self.root / "teams").rglob("成果物"):
            (self.root / "teams_誤り" / p.relative_to(self.root / "teams")).mkdir(parents=True, exist_ok=True)
        self.rewrite("delivery.toml", 'teams_root = "teams"', 'teams_root = "teams_誤り"')
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        self.rewrite("delivery.toml", 'teams_root = "teams_誤り"', 'teams_root = "teams"')
        self.assertIn("未返却: 2 件", self.cmd("pull"))                     # 正しい場所にはまだない
        for name in PARTNER:
            self.redo(name, "送付から")
        self.exchange()
        self.deliver()
        self.assert_complete()

    def test_dest_dir_changed_before_work(self):
        """F-4: 管理表のあとで dest_dir を足した → 「納品先が不正」→ ステータスを入れる前なら collect --new。"""
        self.collect()
        self.rewrite("delivery.toml", 'processes = ["040", "060"]\n', 'processes = ["040", "060"]\ndest_dir = "発注S"\n')
        self.assertIn("納品先が不正", self.cmd("report"))
        self.cmd("collect", "--new")
        self.assertNotIn("納品先が不正", self.cmd("report"))
        self.assertTrue(self.records()[DOC_UT].dest_rel.startswith("発注S/"))
        self.self_stamps()
        self.exchange()
        self.deliver()
        self.assert_complete()

    def test_stamp_name_wrong_after_stamp(self):
        """F-5: 捺印する人の名前（[stamp] approver）を間違えて押した → 原本を戻す → 直して押し直す。"""
        self.rewrite("config.toml", f'approver = "{APPROVER}"', 'approver = "山本"')
        self.collect()
        self.self_stamps()
        self.assertEqual(self.records()[RV_IN_040].approver, "山本")
        self.rewrite("config.toml", 'approver = "山本"', f'approver = "{APPROVER}"')
        for name in (RV_IN_040, RV_IN_060):
            saved = self.backups("自社捺印", name)
            self.assertTrue(saved, name)
            shutil.copy2(saved[0], self.src(name))                         # 押す前の原本に戻す
            self.edit(name, 承認者=APPROVER, やり直し="自社捺印から")
        self.cmd("stamp", "--mode", "overwrite")
        recs = self.records()
        self.assertEqual((recs[RV_IN_040].st_self, recs[RV_IN_040].approver), ("済", APPROVER))
        self.assertEqual(len(placed_pictures(self.src(RV_IN_040), SHEET)), 5)   # 二重に押していない
        self.exchange()
        self.deliver()
        self.assert_complete()


# ================================================================ G 操作の誤り

@needs_pil
class OperationMistakeTest(ScenarioBase):
    """G-1〜G-3: 管理表や bat の操作を間違えた。"""

    def test_marked_done_by_mistake_then_sent(self):
        """G-1: 押す前の機能設計書を誤って自社捺印「済」にして送った →「やり直し」自社捺印から → 押して送り直す。"""
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        self.redo(DOC_DESIGN, "自社捺印から")
        self.cmd("report")
        self.assertEqual(self.statuses()[DOC_DESIGN], ("不要", "未", "未", "未", "未"))
        write_book(self.src(DOC_DESIGN), "自社の印を押した機能設計書")
        self.edit(DOC_DESIGN, 自社捺印="済")
        self.cmd("send", "--mode", "check", code=1)
        self.cmd("send", "--mode", "overwrite")
        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite")
        self.deliver()
        self.assert_complete()

    def test_order_skipped(self):
        """G-2: 工程の順番を飛ばして納品コピーを「済」にした →「工程順序」→ 納品コピーから → 完了。"""
        self.collect()
        self.edit(DOC_DESIGN, 納品コピー="済")
        self.assertIn("工程順序", self.cmd("report"))
        self.redo(DOC_DESIGN, "納品コピーから")
        self.assertNotIn("工程順序", self.cmd("report"))
        self.self_stamps()
        self.exchange()
        self.deliver()
        self.assert_complete()

    def test_pull_force_by_mistake(self):
        """G-3: 直した作業元を、pull-overwrite-force で直す前の版に上書きしてしまった → 退避から戻して送り直す。"""
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        write_book(self.src(DOC_DESIGN), "送ったあとで直した機能設計書")
        fixed = self.src(DOC_DESIGN).read_bytes()
        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite", "--allow-changed-src", "--allow-unstamped")
        self.assertNotEqual(self.src(DOC_DESIGN).read_bytes(), fixed)
        saved = self.backups("引き戻し", DOC_DESIGN)
        self.assertEqual(saved[-1].read_bytes(), fixed)
        shutil.copy2(saved[-1], self.src(DOC_DESIGN))                      # 退避から戻す
        self.redo(DOC_DESIGN, "送付から")
        self.cmd("send", "--mode", "check", code=1)
        self.cmd("send", "--mode", "overwrite")
        self.assertEqual(self.teams(DOC_DESIGN).read_bytes(), fixed)
        self.partner_returns()
        self.cmd("pull", "--mode", "overwrite")
        self.deliver()
        self.assert_complete()


# ================================================================ H 環境・相手の都合

@needs_pil
class LeftoverInDestinationTest(ScenarioBase):
    """H-1: 納品先に前回の納品の残りがある → check で止まる → 上書き → 間違えたので戻す → もう一度上書き。"""
    data = {"leftover": True}

    def test_destination_has_old_version(self):
        old = (self.root / "dest" / PROJECT / teams_rel(RV_IN_040)).read_bytes()
        self.collect()
        self.self_stamps()
        self.exchange()

        self.assertIn("1件もコピーせずに止めました", self.cmd("deliver", "--mode", "check", code=1))
        self.assertEqual(self.dest(RV_IN_040).read_bytes(), old)
        self.assertTrue(all(s[4] == "未" for s in self.statuses().values()))

        self.cmd("deliver", "--mode", "overwrite")
        self.assertEqual(self.dest(RV_IN_040).read_bytes(), self.src(RV_IN_040).read_bytes())
        self.cmd("restore", str(self.records()[RV_IN_040].no))
        self.assertEqual(self.dest(RV_IN_040).read_bytes(), old)            # 前回の版に戻る
        self.assertEqual(self.records()[RV_IN_040].st_copy, "未")

        self.cmd("deliver", "--mode", "overwrite")
        self.assertTrue((self.root / "dest" / PROJECT / "040.設計" / "前回の資料.xlsx").is_file())
        out = self.cmd("report")
        self.assertIn("判定: 未完了", out)
        self.assertIn("管理表にないファイル", out)
        self.confirm_issue("管理表にないファイル")
        self.assert_complete()


@needs_pil
class LockedManifestTest(ScenarioBase):
    """H-2: 管理表を Excel で開いたまま、書き込むコマンドを実行する → 何も変えずに止まる → 閉じて続ける。"""

    def test_manifest_open_in_excel(self):
        self.collect()
        self.human_self_stamps()
        self.redo(DOC_UT, "納品コピーから")                                 # 「やり直し」を選んであっても戻さない
        lock = touch(self.root / "work" / LOCK_NAME)
        for args in (("stamp", "--mode", "overwrite"), ("send", "--mode", "check"), ("deliver", "--mode", "check"),
                     ("collect",), ("report",)):
            before = self.snapshot()
            self.assertIn("管理表が Excel で開かれています", self.cmd(*args, code=2))
            self.assertEqual(self.snapshot(), before, args)
        self.cmd("stamp")                                                   # 一覧だけなら開いていても使える

        lock.unlink()                                                      # Excel を閉じた
        self.cmd("stamp", "--mode", "overwrite")
        self.assertEqual(self.records()[DOC_UT].redo, "")
        lock = touch(self.root / "work" / LOCK_NAME)
        self.cmd("send", "--mode", "check", code=2)
        lock.unlink()
        self.exchange()
        self.deliver()
        self.assert_complete()


@needs_pil
class SyncWaitTest(ScenarioBase):
    """H-3: 取引先が返した直後（Teams の同期が終わる前）に取り込もうとする → 同期待ち → 時間が経てば取り込める。"""

    def test_pull_before_sync(self):
        self.collect()
        self.self_stamps()
        self.cmd("send", "--mode", "check")
        self.partner_returns()
        for name in PARTNER:
            touch(self.teams(name), self.teams(name).read_bytes())          # 今更新されたばかり
        before = {n: self.src(n).read_bytes() for n in PARTNER}
        self.assertIn("同期待ち: 2 件", self.cmd("pull", "--mode", "overwrite"))
        self.assertEqual({n: self.src(n).read_bytes() for n in PARTNER}, before)

        for name in PARTNER:
            age(self.teams(name))                                           # 2分以上経った
        self.cmd("pull", "--mode", "overwrite")
        self.assertEqual([self.records()[n].st_partner for n in PARTNER], ["済", "済"])
        self.deliver()
        self.assert_complete()


@needs_pil
class ReturnDirTest(ScenarioBase):
    """H-4: 取引先が、送ったフォルダの下の「返却」フォルダに返す運用で通す。"""
    data = {"return_dir": True}

    def test_return_dir(self):
        self.collect()
        self.self_stamps()
        self.exchange(returned="返却")
        for name in PARTNER:
            self.assertEqual(self.records()[name].st_partner, "済")
            self.assertEqual(self.src(name).read_bytes(), (self.teams(name).parent / "返却" / name).read_bytes())
        self.deliver()
        self.assert_complete()


@needs_pil
class MissingFolderTest(ScenarioBase):
    """H-5: 客先 Teams・自社 Teams に送り先のフォルダがない → その行だけ止まる → フォルダを作って再実行。"""

    def test_folders_missing(self):
        shutil.rmtree(self.root / "teams" / PROJECT / "040.設計")
        shutil.rmtree(self.root / "own_teams" / PROJECT / "060.UD作成")
        self.collect()
        self.self_stamps()
        out = self.cmd("send", "--mode", "check")
        self.assertIn("送り先のフォルダがないため送らなかった行が 2 件", out)
        self.assertFalse((self.root / "teams" / PROJECT / "040.設計").exists())   # フォルダを作らない
        (self.root / "teams" / PROJECT / "040.設計" / "成果物").mkdir(parents=True)
        self.exchange()

        self.assertIn("自社 Teams にフォルダなし", self.cmd("deliver", "--mode", "check"))
        self.assertEqual(self.records()[DOC_UT].st_copy, "未")
        (self.root / "own_teams" / PROJECT / "060.UD作成" / "成果物").mkdir(parents=True)
        self.cmd("deliver", "--mode", "check")
        self.assert_complete()


if __name__ == "__main__":
    unittest.main()
