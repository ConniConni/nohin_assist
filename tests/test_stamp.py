"""② 自社捺印（stamp）と、xlsx への画像の貼り付けのテスト。

Excel で開いて確かめられないため、次で代わりに確かめる:
- 書き換えない部分（ほかのシート・スタイルなど）は1バイトも変わらない。シートの XML の先頭（名前空間の宣言）も変わらない
- 既存の画像・図形（「指摘なし」のテキストボックス）が残る。<drawing> が仕様の順番どおりの位置に入る
- openpyxl と記録表の読み取りで、貼ったあとのファイルを読める
"""

import contextlib
import io
import re
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage

from nohin.cli import main
from nohin.config import ConfigError, load_config, load_delivery
from nohin.manifest import read_manifest
from nohin.review_table import read_review_table
from nohin.xlsx_pictures import Picture, add_pictures, in_range, placed_pictures
from tests.dummy import COMPLETE, Finding, rv_name, write_review_record

SHEET = "レビュー記録"
RV_A = rv_name("040", "社内", 2, "A")      # 指摘2件、すべて完了
RV_NONE = rv_name("070", "社内", 1, "A")   # 指摘事項なし
RV_WAIT = rv_name("030", "社内", 1, "A")   # まだ押せない（変更対象が空）


try:
    import PIL  # noqa: F401

    HAS_PIL = True
except ImportError:  # Pillow がない環境では、画像を作る・貼るテストを飛ばす
    HAS_PIL = False


def _tiny_png() -> bytes:
    if not HAS_PIL:
        return b""
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGBA", (4, 4), (212, 32, 32, 255)).save(buf, format="PNG")
    return buf.getvalue()


TINY_PNG = _tiny_png()
TEXTBOX = ('<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
           'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:from><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>19</xdr:row>'
           '<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>25</xdr:col><xdr:colOff>0</xdr:colOff>'
           '<xdr:row>22</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink="">'
           '<xdr:nvSpPr><xdr:cNvPr id="7" name="テキスト ボックス 6"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>'
           '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
           '<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>指摘なし</a:t></a:r></a:p></xdr:txBody>'
           '</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>')
EXCEL_ROOT = ('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
              'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
              'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac xr" '
              'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '
              'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
              'xr:uid="{00000000-0001-0000-0000-000000000000}">')


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


def entries(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as zf:
        return {n: zf.read(n) for n in zf.namelist()}


def sheet1(path: Path) -> str:
    return entries(path)["xl/worksheets/sheet1.xml"].decode("utf-8")


def rewrite(path: Path, name: str, fn) -> None:
    """zip の中の1ファイルを書き換える（テストの下準備用）。"""
    files = entries(path)
    files[name] = fn(files[name].decode("utf-8")).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for n, data in files.items():
            zf.writestr(n, data)


def excel_like(path: Path) -> None:
    """シートの XML を Excel が書くときの形に寄せる（mc:Ignorable の接頭辞・シート直下の extLst）。"""
    def fn(xml: str) -> str:
        xml = re.sub(r"<worksheet\b[^>]*>", EXCEL_ROOT, xml, count=1)
        return xml.replace("</worksheet>", '<extLst><ext uri="{test}" xmlns:x14="http://schemas.microsoft.com/'
                                           'office/spreadsheetml/2009/9/main"/></extLst></worksheet>')
    rewrite(path, "xl/worksheets/sheet1.xml", fn)


@unittest.skipUnless(HAS_PIL, "Pillow がないため画像のテストを省略")
class AddPicturesTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.path = write_review_record(Path(self.tmp.name) / "rv.xlsx", COMPLETE)
        self.box = (4, 77, 6, 80)  # BY4:CB6（R責任者の枠）

    def tearDown(self):
        self.tmp.cleanup()

    def pic(self, rng=None, name="印影"):
        return Picture(range=rng or self.box, png=TINY_PNG, name=name, descr="test")

    def test_keeps_untouched_parts_and_root_tag(self):
        excel_like(self.path)
        before = entries(self.path)
        root = re.search(r"<worksheet\b[^>]*>", sheet1(self.path)).group(0)
        add_pictures(self.path, SHEET, [self.pic()])
        after = entries(self.path)
        changed = {"xl/worksheets/sheet1.xml", "[Content_Types].xml"}
        for name, data in before.items():
            if name not in changed:
                self.assertEqual(after[name], data, name)
        self.assertEqual(list(after)[:len(before)], list(before))  # 順番も同じ（[Content_Types].xml が先頭）
        xml = sheet1(self.path)
        self.assertEqual(re.search(r"<worksheet\b[^>]*>", xml).group(0), root)
        self.assertLess(xml.index("<drawing "), xml.index("<extLst>"))  # シート直下の extLst より前
        self.assertIn('Extension="png"', after["[Content_Types].xml"].decode())
        self.assertIn("/xl/drawings/drawing1.xml", after["[Content_Types].xml"].decode())
        load_workbook(self.path)  # 開ける
        self.assertTrue(read_review_table(self.path, load_config(Path("config.example.toml")).review_table).has_table)

    def test_drawing_goes_before_legacy_drawing(self):
        wb = load_workbook(self.path)
        wb[SHEET]["B2"].comment = Comment("メモ", "test")  # コメントがあると legacyDrawing ができる
        wb.save(self.path)
        add_pictures(self.path, SHEET, [self.pic()])
        xml = sheet1(self.path)
        self.assertEqual(xml.count("<drawing "), 1)
        self.assertLess(xml.index("<drawing "), xml.index("<legacyDrawing"))
        load_workbook(self.path)

    def test_keeps_existing_picture_and_textbox(self):
        wb = load_workbook(self.path)
        img_path = Path(self.tmp.name) / "logo.png"
        img_path.write_bytes(TINY_PNG)
        wb[SHEET].add_image(XLImage(str(img_path)), "C2")
        wb.save(self.path)
        # openpyxl は接頭辞なし（<wsDr xmlns=…>）で書く。Excel は xdr: を付けて書く。どちらでも足せること
        rewrite(self.path, "xl/drawings/drawing1.xml", lambda x: x.replace("</wsDr>", TEXTBOX + "</wsDr>"))
        add_pictures(self.path, SHEET, [self.pic(), self.pic((20, 77, 20, 80), "印影2")])
        files = entries(self.path)
        drawing = files["xl/drawings/drawing1.xml"].decode()
        self.assertIn("<a:t>指摘なし</a:t>", drawing)
        self.assertNotIn("xl/drawings/drawing2.xml", files)  # 1シートに描画は1つ
        pics = placed_pictures(self.path, SHEET)
        self.assertEqual([p.name for p in pics][1:], ["印影", "印影2"])  # 既存の画像（先頭）も残る
        ids = re.findall(r'<(?:xdr:)?cNvPr id="(\d+)"', drawing)
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(len([n for n in files if n.startswith("xl/media/")]), 2)  # 同じ画像は1つにまとめる
        load_workbook(self.path)

    def test_picture_is_centered_in_box(self):
        add_pictures(self.path, SHEET, [self.pic(), self.pic((20, 54, 20, 57), "行")])
        centers = [p.center for p in placed_pictures(self.path, SHEET)]
        self.assertTrue(in_range(centers[0], self.box), centers)
        self.assertTrue(in_range(centers[1], (20, 54, 20, 57)), centers)


@unittest.skipUnless(HAS_PIL, "Pillow がないため画像のテストを省略")
class StampCommandTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        from tests.dummy import make_demo
        self.demo = make_demo(Path(self.tmp.name) / "demo")
        self.config("")
        self.dfile = str(self.demo / "delivery.toml")
        self.delivery = load_delivery(self.dfile, load_config(self.demo / "config.toml"))
        self.mpath = self.delivery.manifest_path
        code, out = run("collect", "-d", self.dfile)
        self.assertEqual(code, 0, out)

    def tearDown(self):
        self.tmp.cleanup()

    def config(self, extra: str):
        cfg = self.demo / "config.toml"
        text = cfg.read_text(encoding="utf-8")
        text = re.sub(r'(?m)^handler = ""', 'handler = "佐藤"', text)
        text = re.sub(r'(?m)^approver = ""', 'approver = "山田"', text)
        text = re.sub(r'(?m)^department = ""', 'department = "開発部"', text)
        if extra:
            text = re.sub(r"(?m)^slots = .*$", extra, text)
        cfg.write_text(text, encoding="utf-8")

    def stamp(self, mode="list"):
        return run("stamp", "-d", self.dfile, "--mode", mode)

    def rec(self, filename):
        return next(r for r in read_manifest(self.mpath)[0] if r.filename == filename)

    def src(self, filename) -> Path:
        return Path(self.rec(filename).src)

    def names(self, filename):
        return [p.name for p in placed_pictures(self.src(filename), SHEET)]

    def test_list_changes_nothing(self):
        before = self.src(RV_A).read_bytes()
        code, out = self.stamp()
        self.assertEqual(code, 0, out)
        self.assertIn(f"{RV_A}  変更承認 2・確認者 2・R責任者 1（押したあと自社捺印を済にする）", out)
        self.assertIn(f"{RV_NONE}  R責任者 1（押したあと自社捺印を済にする）", out)  # 指摘なしは実施日で押す
        self.assertIn("No.1 変更承認（空の列: 変更対象）", out)
        self.assertEqual(self.src(RV_A).read_bytes(), before)
        self.assertFalse((self.delivery.work_dir / "_backup").exists())

    def test_overwrite_stamps_and_marks_done(self):
        original = self.src(RV_A).read_bytes()
        code, out = self.stamp("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.names(RV_A), ["nohin印影 変更承認 No.1", "nohin印影 確認者 No.1",
                                            "nohin印影 変更承認 No.2", "nohin印影 確認者 No.2",
                                            "nohin印影 R責任者 承認欄"])
        r = self.rec(RV_A)
        self.assertEqual((r.st_self, r.stamp_sheet, r.stamp_cell, r.stamp_date), ("済", SHEET, "BY4:CB6", "2026-11-20"))
        self.assertTrue(r.self_at)
        saved = list((self.delivery.work_dir / "_backup").glob(f"*_自社捺印/作業元/案件A/**/{RV_A}"))
        self.assertEqual([p.read_bytes() for p in saved], [original])
        r = self.rec(RV_NONE)  # 指摘なしは R責任者だけを、記録表の「日時」（実施日）で押す
        self.assertEqual((r.st_self, r.stamp_cell, r.stamp_date), ("済", "BY4:CB6", "2026-11-10"))
        self.assertEqual(self.names(RV_NONE), ["nohin印影 R責任者 承認欄"])
        self.assertEqual(self.names(RV_WAIT), [])
        # もう一度実行しても二重に押さない
        code, out = self.stamp("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(len(self.names(RV_A)), 5)
        self.assertIn("押すファイル・済にできるファイルがない", out)

    def test_manual_stamp_counts_as_stamped(self):
        # 指摘なしの記録表に、人が R責任者の印（画像）を押した
        add_pictures(self.src(RV_NONE), SHEET, [Picture((4, 77, 6, 80), TINY_PNG, "Picture 1")])
        code, out = self.stamp()
        self.assertIn("済にできる（押す欄がすべて押してある）: 1 件", out)
        code, out = self.stamp("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.rec(RV_NONE).st_self, "済")
        self.assertEqual(self.names(RV_NONE), ["Picture 1"])

    def test_slots_setting(self):
        self.config('slots = ["確認者"]')
        code, out = self.stamp("overwrite")
        self.assertEqual(code, 0, out)
        self.assertEqual(self.names(RV_A), ["nohin印影 確認者 No.1", "nohin印影 確認者 No.2"])
        self.assertEqual(self.rec(RV_A).st_self, "未")  # 設定で外した欄が残るので済にしない
        self.assertIn("押したが、残りの欄があるため自社捺印を未のままにした行", out)
        code, out = self.stamp()
        self.assertIn("手で押す: No.1 変更承認（設定で押さない欄）", out)

    def test_bad_slots_setting(self):
        self.config('slots = ["承認"]')
        with self.assertRaisesRegex(ConfigError, "stamp.slots に使えない名前"):
            load_config(self.demo / "config.toml")

    def test_skips_rows_already_copied(self):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == RV_A)
        ws.cell(row, hm["納品コピー"], "済")
        wb.save(self.mpath)
        code, out = self.stamp("overwrite")
        self.assertIn("納品コピーが済 1 件", out)
        self.assertEqual(self.names(RV_A), [])

    def test_restores_original_when_check_fails(self):
        original = self.src(RV_A).read_bytes()
        with mock.patch("nohin.stamp._verify", side_effect=lambda src, p, before, cfg:
                        "テスト" if p.rec.filename == RV_A else ""):
            code, out = self.stamp("overwrite")
        self.assertEqual(code, 1, out)
        self.assertIn("テスト（原本を元に戻しました）", out)
        self.assertEqual(self.src(RV_A).read_bytes(), original)
        self.assertEqual(self.rec(RV_A).st_self, "NG")

    def clear_names(self, filename):
        wb = load_workbook(self.mpath)
        ws = wb["管理表"]
        hm = {c.value: c.column for c in ws[1]}
        row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, hm["ファイル名"]).value == filename)
        ws.cell(row, hm["対応者"]).value = None
        ws.cell(row, hm["承認者"]).value = None
        wb.save(self.mpath)

    def test_name_falls_back_to_config(self):
        # collect のときは config.toml に名前がなく、管理表の名前が空のまま、あとから config.toml に書いた場合
        self.clear_names(RV_A)
        code, out = self.stamp()
        self.assertIn(f"{RV_A}  変更承認 2・確認者 2・R責任者 1", out)
        self.assertIn("No.1 確認者: 枠 BY20:CB20  2026-11-18  佐藤", out)
        self.assertEqual(self.rec(RV_A).handler, "")  # list では管理表を変えない
        code, out = self.stamp("overwrite")
        self.assertEqual(code, 0, out)
        r = self.rec(RV_A)
        self.assertEqual((r.st_self, r.handler, r.approver), ("済", "佐藤", "山田"))  # 押した名前を管理表に残す

    def test_name_missing(self):
        self.clear_names(RV_A)
        cfg = self.demo / "config.toml"
        text = cfg.read_text(encoding="utf-8").replace('handler = "佐藤"', 'handler = ""')
        cfg.write_text(text, encoding="utf-8")
        code, out = self.stamp()
        self.assertIn("No.1 確認者（管理表の「対応者」と config.toml の [stamp] handler が空）", out)


class StampDateTest(unittest.TestCase):
    def test_unreadable_date_is_not_stamped(self):
        with tempfile.TemporaryDirectory() as d:
            p = write_review_record(Path(d) / "rv.xlsx", [Finding("誤記", done="11/20")])
            from nohin.stamp import _slots
            from nohin.model import Record
            cfg = load_config(Path("config.example.toml"))
            res = read_review_table(p, cfg.review_table)
            plan = _slots(Record(handler="佐藤", approver="山田"), res, [], cfg)
            self.assertEqual([s.role for s in plan.stamps], ["変更承認"])
            self.assertIn("No.1 確認者（完了日が「11/20」を日付として読めない）", plan.waiting)
            self.assertEqual(plan.stamps[0].date, date(2026, 11, 10))

    def test_question_row_skips_confirm_and_approves(self):
        """完了日が「ー」の行は確認者を押さず、承認欄は完了日のある行の最も遅い日付で押す。"""
        with tempfile.TemporaryDirectory() as d:
            question = Finding("質問", change="ドキュメントの修正なし", target="ー", result="回答を確認", done="ー")
            p = write_review_record(Path(d) / "rv.xlsx", [Finding("誤記", done=date(2026, 11, 18)), question])
            from nohin.stamp import _slots
            from nohin.model import Record
            cfg = load_config(Path("config.example.toml"))
            plan = _slots(Record(handler="佐藤", approver="山田"), read_review_table(p, cfg.review_table), [], cfg)
            self.assertEqual(plan.waiting, [])
            got = sorted((s.where, s.role, s.date) for s in plan.stamps)
            self.assertEqual(got, sorted([("No.1", "変更承認", date(2026, 11, 10)), ("No.1", "確認者", date(2026, 11, 18)),
                                          ("No.2", "変更承認", date(2026, 11, 10)),
                                          ("承認欄", "R責任者", date(2026, 11, 18))]))

    def test_only_questions_wait_for_review_date(self):
        with tempfile.TemporaryDirectory() as d:
            p = write_review_record(Path(d) / "rv.xlsx", [Finding("質問", target="-", done="-")], held="")
            from nohin.stamp import _slots
            from nohin.model import Record
            cfg = load_config(Path("config.example.toml"))
            plan = _slots(Record(handler="佐藤", approver="山田"), read_review_table(p, cfg.review_table), [], cfg)
            self.assertIn("承認欄 R責任者（実施日が空）", plan.waiting)


if __name__ == "__main__":
    unittest.main()
