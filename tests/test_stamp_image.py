"""② 自社捺印の印影の画像（stamp-image）のテスト。"""

import contextlib
import io
import math
import tempfile
import unittest
from pathlib import Path

from nohin.cli import main
from nohin.config import ConfigError, StampImageConfig, load_config
from nohin.stamp_image import chord, fits, layout

try:
    import PIL  # noqa: F401

    HAS_PIL = True
except ImportError:  # Pillow がない環境では画像を作るテストを飛ばす
    HAS_PIL = False

ROOT = Path(__file__).resolve().parent.parent
CFG = StampImageConfig()


def mono(text: str, size: float) -> float:
    """等幅とみなした文字の幅（1文字＝文字の大きさ）。"""
    return len(text) * size


def run(*args) -> tuple[int, str]:
    out, err = io.StringIO(), io.StringIO()
    with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
        code = main(list(args))
    return code, out.getvalue() + err.getvalue()


class LayoutTest(unittest.TestCase):
    def test_keeps_sizes_when_text_fits(self):
        lay = layout("開発部", "26/11/30", "山", CFG, lambda t, s: len(t) * s * 0.5)
        self.assertEqual([(ln.role, ln.size) for ln in lay.lines], [("所属", 4.0), ("日付", 6.0), ("名前", 11.0)])
        self.assertFalse(any(ln.shrunk for ln in lay.lines))

    def test_shrinks_only_the_line_that_overflows(self):
        half = lambda t, s: len(t) * s * 0.5  # noqa: E731
        lay = layout("開発部", "26/11/30", "長谷川太郎", CFG, half)
        dept, date_, name = lay.lines
        self.assertEqual((dept.size, date_.size), (4.0, 6.0))
        self.assertTrue(name.shrunk)
        self.assertTrue(name.fits)
        self.assertTrue(fits(half(name.text, name.size), name.size, name.y, lay.inner, CFG.margin))
        # 1段大きいと、はみ出す
        bigger = name.size + CFG.shrink_step
        self.assertFalse(fits(half(name.text, bigger), bigger, name.y, lay.inner, CFG.margin))

    def test_reports_when_even_the_smallest_size_overflows(self):
        lay = layout("部" * 200, "26/11/30", "山田", CFG, mono)
        self.assertFalse(lay.lines[0].fits)
        self.assertEqual(lay.lines[0].size, CFG.shrink_step)

    def test_geometry(self):
        lay = layout("", "", "", CFG, mono)
        self.assertEqual(lay.radius, 20.0)
        self.assertEqual(lay.inner, 19.75)
        self.assertEqual(lay.separators, (-3.8, 3.8))
        self.assertAlmostEqual(chord(lay.inner, 0), 39.5)
        self.assertEqual(chord(lay.inner, 30), 0.0)
        # 所属・名前は段の真ん中（-11.9・11.9）から既定の寄せ幅だけ区切り線側
        self.assertAlmostEqual(lay.lines[0].y, -11.0)
        self.assertAlmostEqual(lay.lines[2].y, 10.9)

    def test_offsets_move_dept_and_name_toward_separators(self):
        cfg = StampImageConfig(dept_offset=2.0, name_offset=0.0)
        dept, date_, name = layout("開発部", "26/11/30", "山", cfg, mono).lines
        self.assertAlmostEqual(dept.y, -9.9)
        self.assertAlmostEqual(date_.y, 0.0)
        self.assertAlmostEqual(name.y, 11.9)


@unittest.skipUnless(HAS_PIL, "Pillow がないため画像のテストを省略")
class RenderTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def make(self, *args):
        out = self.dir / "印影.png"
        code, text = run("stamp-image", "-c", str(ROOT / "config.example.toml"), "-o", str(out), *args)
        return code, text, out

    def assert_inside_circle(self, path: Path):
        from PIL import Image

        img = Image.open(path)
        n = img.width
        c = n / 2
        alpha = img.getchannel("A")
        outside = [(x, y) for y in range(n) for x in range(n)
                   if alpha.getpixel((x, y)) and math.hypot(x + 0.5 - c, y + 0.5 - c) > c + 1]
        self.assertEqual(outside, [])

    def test_png_size_color_and_transparency(self):
        from PIL import Image

        code, text, out = self.make("--dept", "開発部", "--date", "2026-11-30", "--name", "山田")
        self.assertEqual(code, 0, text)
        self.assertIn("「26/11/30」 6pt", text)
        img = Image.open(out)
        self.assertEqual(img.mode, "RGBA")
        self.assertEqual(img.size, (667, 667))          # 40pt を 1200dpi で
        self.assertEqual(img.getpixel((0, 0))[3], 0)     # 背景は透明
        self.assertEqual(img.getpixel((333, 1))[:3], (0xD4, 0x20, 0x20))  # 円の線の色
        self.assert_inside_circle(out)

    def test_long_text_is_shrunk_and_stays_inside(self):
        code, text, out = self.make("--dept", "システム開発本部第二開発部", "--date", "2026-11-30",
                                    "--name", "長谷川太郎")
        self.assertEqual(code, 0, text)
        self.assertIn("指定 11pt から小さくした", text)
        self.assertIn("指定 4pt から小さくした", text)
        self.assert_inside_circle(out)

    def test_text_that_cannot_fit_is_an_error(self):
        code, text, _ = self.make("--dept", "部" * 400, "--name", "山田")
        self.assertEqual(code, 1, text)
        self.assertIn("いちばん小さくしても円からはみ出します", text)

    def test_name_is_required(self):
        code, text, out = self.make("--date", "2026-11-30")
        self.assertEqual(code, 2)
        self.assertIn("名前がありません", text)
        self.assertFalse(out.exists())

    def test_bad_date(self):
        code, text, _ = self.make("--name", "山田", "--date", "11/30")
        self.assertEqual(code, 2)
        self.assertIn("日付として読めません", text)


class StampImageConfigTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmp.cleanup()

    def test_example_matches_defaults(self):
        self.assertEqual(load_config(ROOT / "config.example.toml").stamp_image, StampImageConfig())

    def test_bad_values(self):
        base = (ROOT / "config.example.toml").read_text(encoding="utf-8")
        for old, new in (('color = "#D42020"', 'color = "red"'), ("diameter = 40", "diameter = 0"),
                         ("dpi = 1200", "dpi = 10"), ("dept_offset = 0.9", "dept_offset = -1"),
                         ("name_offset = 1.0", 'name_offset = "1"')):
            p = Path(self.tmp.name) / "config.toml"
            self.assertIn(old, base)
            p.write_text(base.replace(old, new), encoding="utf-8")
            with self.assertRaises(ConfigError, msg=new):
                load_config(p)


if __name__ == "__main__":
    unittest.main()
