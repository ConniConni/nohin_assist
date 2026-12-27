"""② 自社捺印で使う印影の画像（PNG）を作る。

クリップスタンプの日付印に合わせた形:
- 直径 40pt の円（線 0.25pt）の中を、2本の区切り線で上・中・下の3段に分ける。
- 上の段に所属（4pt）、中の段に日付（6pt、yy/mm/dd）、下の段に名前（11pt）。MS Pゴシック・中央揃え。
- 文字は円からはみ出さない。はみ出す段は、収まるまで文字を小さくする（横に縮めることはしない）。
- 背景は透明。0.25pt の線がつぶれないよう高い解像度（既定 1200dpi）で描き、Excel には 40pt の大きさで貼る。

大きさの計算は pt で行い、描くときに dpi に合わせて画素に直す。
"""

from __future__ import annotations

import math
import sys
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from .config import StampImageConfig
from .dates import parse_date

PT_PER_INCH = 72
MS_PGOTHIC_NAMES = ("MS PGothic", "ＭＳ Ｐゴシック")
# フォントを探す順番（font_path が空のとき）。MS Pゴシックは msgothic.ttc の中にある
FONT_CANDIDATES = (
    Path(r"C:\Windows\Fonts\msgothic.ttc"),
    Path("/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc"),
    Path("/System/Library/Fonts/Hiragino Sans GB.ttc"),
    Path("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"),
)


class StampImageError(Exception):
    """印影の画像を作れない（Pillow がない・フォントが読めない など）。"""


@dataclass
class Line:
    role: str       # 所属 / 日付 / 名前
    text: str
    size: float     # 実際に使った文字の大きさ（pt）
    base: float     # 指定の大きさ（pt）
    y: float        # 段の中心（円の中心からの距離。下が正、pt）
    fits: bool = True

    @property
    def shrunk(self) -> bool:
        return self.size < self.base


@dataclass
class Layout:
    radius: float
    inner: float                     # 線の内側の半径
    separators: tuple[float, float]  # 区切り線の y（pt）
    lines: list[Line] = field(default_factory=list)


@dataclass
class StampResult:
    path: Path
    layout: Layout
    font: str
    pixels: int
    exact_font: bool  # MS Pゴシックで描けたか


# ---------------------------------------------------------------- 配置（pt）

def chord(inner: float, y: float) -> float:
    """円の中心から y 離れた高さでの、円の内側の幅。"""
    return 2 * math.sqrt(max(inner * inner - y * y, 0.0))


def fits(width: float, size: float, y: float, inner: float, margin: float) -> bool:
    """文字（幅 width・高さ size・中心 y）が、左右に margin を空けて円の内側に収まるか。"""
    edge = max(abs(y - size / 2), abs(y + size / 2))
    return width <= chord(inner, edge) - 2 * margin


def layout(dept: str, date_text: str, name: str, cfg: StampImageConfig, measure) -> Layout:
    """3段の配置と、はみ出さない文字の大きさを決める。measure(text, size_pt) は文字の幅（pt）を返す。"""
    r = cfg.diameter / 2
    inner = r - cfg.line
    y1 = -cfg.date_size / 2 - cfg.gap
    y2 = cfg.date_size / 2 + cfg.gap
    out = Layout(radius=r, inner=inner, separators=(y1, y2))
    # 段の中心: 所属・名前は段の真ん中より dept_offset・name_offset だけ区切り線側（円の幅が広い側）に寄せる
    for role, text, base, y in (("所属", dept, cfg.dept_size, (y1 - r) / 2 + cfg.dept_offset),
                                ("日付", date_text, cfg.date_size, 0.0),
                                ("名前", name, cfg.name_size, (y2 + r) / 2 - cfg.name_offset)):
        size = base
        while size > cfg.shrink_step and not fits(measure(text, size), size, y, inner, cfg.margin):
            size = round(size - cfg.shrink_step, 6)
        ok = fits(measure(text, size), size, y, inner, cfg.margin)
        out.lines.append(Line(role, text, size, base, y, ok))
    return out


# ---------------------------------------------------------------- フォント

def _pil():
    try:
        from PIL import Image, ImageDraw, ImageFont
    except ImportError as e:
        raise StampImageError("印影の画像を作るには Pillow が必要です（py -m pip install -r requirements.txt）") from e
    return Image, ImageDraw, ImageFont


def _face_name(ImageFont, path: Path, index: int) -> str:
    try:
        return " ".join(ImageFont.truetype(str(path), 12, index=index).getname())
    except OSError:
        return ""


def resolve_font(cfg: StampImageConfig) -> tuple[Path | None, int, str]:
    """(フォントのパス, 書体の番号, 表示名)。どれも読めなければパスは None（Pillow の既定フォントを使う）。"""
    _, _, ImageFont = _pil()
    if cfg.font_path:
        path = Path(cfg.font_path)
        if not path.is_file():
            raise StampImageError(f"stamp_image.font_path のフォントが見つかりません: {path}")
        candidates = [path]
    else:
        candidates = [p for p in FONT_CANDIDATES if p.is_file()]
    for path in candidates:
        if cfg.font_index >= 0:
            name = _face_name(ImageFont, path, cfg.font_index)
            if name:
                return path, cfg.font_index, name
            continue
        names = [(i, _face_name(ImageFont, path, i)) for i in range(8)]
        names = [(i, n) for i, n in names if n]
        for i, n in names:
            if any(n.startswith(m) for m in MS_PGOTHIC_NAMES):
                return path, i, n
        if names:
            return path, names[0][0], names[0][1]
    if cfg.font_path:
        raise StampImageError(f"フォントを読めません: {cfg.font_path}")
    return None, 0, "Pillow の既定フォント（日本語は正しく出ない）"


class _Fonts:
    def __init__(self, cfg: StampImageConfig):
        _, _, self.ImageFont = _pil()
        self.path, self.index, self.name = resolve_font(cfg)
        self.scale = cfg.dpi / PT_PER_INCH
        self._cache: dict[int, object] = {}

    def get(self, size_pt: float):
        px = max(1, round(size_pt * self.scale))
        if px not in self._cache:
            if self.path is None:
                self._cache[px] = self.ImageFont.load_default(px)
            else:
                self._cache[px] = self.ImageFont.truetype(str(self.path), px, index=self.index)
        return self._cache[px]

    def measure(self, text: str, size_pt: float) -> float:
        return self.get(size_pt).getlength(text) / self.scale if text else 0.0


# ---------------------------------------------------------------- 描画

def render(dept: str, date_text: str, name: str, cfg: StampImageConfig, out: Path) -> StampResult:
    img, lay, fonts = _draw(dept, date_text, name, cfg)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, dpi=(cfg.dpi, cfg.dpi))
    exact = fonts.path is not None and any(fonts.name.startswith(m) for m in MS_PGOTHIC_NAMES)
    return StampResult(out, lay, fonts.name, img.size[0], exact)


def render_png(dept: str, date_text: str, name: str, cfg: StampImageConfig) -> tuple[bytes, Layout]:
    """印影の PNG のバイト列（Excel に貼る用）。"""
    import io

    img, lay, _ = _draw(dept, date_text, name, cfg)
    buf = io.BytesIO()
    img.save(buf, format="PNG", dpi=(cfg.dpi, cfg.dpi))
    return buf.getvalue(), lay


def _draw(dept: str, date_text: str, name: str, cfg: StampImageConfig):
    Image, ImageDraw, _ = _pil()
    fonts = _Fonts(cfg)
    lay = layout(dept, date_text, name, cfg, fonts.measure)
    s = fonts.scale
    n = math.ceil(cfg.diameter * s)
    c = n / 2
    lw = max(1, round(cfg.line * s))
    img = Image.new("RGBA", (n, n), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    color = cfg.color
    draw.ellipse((0, 0, n - 1, n - 1), outline=color, width=lw)
    for y in lay.separators:
        h = chord(lay.inner, y) / 2 * s
        yy = c + y * s
        draw.line((c - h, yy, c + h, yy), fill=color, width=lw)
    for ln in lay.lines:
        if ln.text:
            draw.text((c, c + ln.y * s), ln.text, font=fonts.get(ln.size), fill=color, anchor="mm")
    return img, lay, fonts


# ---------------------------------------------------------------- stamp-image

def run_stamp_image(cfg, dept: str | None = None, date_arg: str | None = None, name: str | None = None,
                    output: str | None = None) -> int:
    """印影の画像（PNG）を作る。中身を確かめるためのもので、Excel には貼らない。"""
    si = cfg.stamp_image
    dept = cfg.department if dept is None else dept
    name = cfg.handler if name is None else name
    if not name.strip():
        print("エラー: 名前がありません。--name で指定するか、config.toml の [stamp] に handler を書いてください",
              file=sys.stderr)
        return 2
    if date_arg:
        d = parse_date(date_arg)
        if d is None:
            print(f"エラー: --date を日付として読めません: {date_arg}（例: 2026-11-30）", file=sys.stderr)
            return 2
    else:
        d = datetime.now().date()
    date_text = d.strftime(si.date_format)
    out = Path(output or f"印影_{name.strip()}_{d.strftime('%Y%m%d')}.png").resolve()
    try:
        res = render(dept, date_text, name.strip(), si, out)
    except StampImageError as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2
    print(f"印影を作りました: {res.path}")
    print(f"  大きさ: 直径 {si.diameter:g}pt（{res.pixels}×{res.pixels} 画素・{si.dpi}dpi）、線 {si.line:g}pt、色 {si.color}")
    print(f"  フォント: {res.font}")
    if not res.exact_font:
        print("  ※ MS Pゴシックが見つからないため、ほかのフォントで描きました（会社 PC の見た目とは違います）")
    code = 0
    for ln in res.layout.lines:
        size = f"{ln.size:g}pt" + (f"（指定 {ln.base:g}pt から小さくした）" if ln.shrunk else "")
        print(f"  {ln.role}: 「{ln.text}」 {size}")
        if not ln.fits:
            print(f"    ※ いちばん小さくしても円からはみ出します。{ln.role}を短くしてください")
            code = 1
    return code
