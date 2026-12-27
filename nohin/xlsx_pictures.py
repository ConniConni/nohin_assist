"""xlsx に画像（印影）を貼る・貼ってある画像の位置を調べる。

openpyxl で保存すると、既存の図形（「指摘なし」のテキストボックスなど）やクリップスタンプの画像が消えることがあるため、
xlsx（zip）の中の XML を文字列のまま書き足す。書き換えるのは次の部分だけで、ほかのファイルはそのまま写す。

- シートの XML: 描画がまだないときだけ、<drawing r:id="…"/> を正しい位置に1つ足す
- 描画の XML（xl/drawings/drawingN.xml）: 画像のアンカーを末尾に足す（なければ新しく作る）
- 関係の XML（_rels）・[Content_Types].xml: 必要な行を足す
- xl/media/: 画像を足す

XML を ElementTree で読み直して書くと名前空間の接頭辞が変わり、Excel が「修復」を求めることがあるため、
書き込みは文字列の挿入だけで行う（ElementTree は読むためだけに使う）。

画像は Excel の「セルに合わせて移動するがサイズ変更はしない」（twoCellAnchor editAs="oneCell"）で、
枠（結合セル）の中央に置く。列幅は文字数の単位なので、既定のフォントから1文字の幅を見積もって画素に直す。
"""

from __future__ import annotations

import os
import posixpath
import re
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import quoteattr

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
REL_DRAWING = NS_REL + "/drawing"
REL_IMAGE = NS_REL + "/image"
CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"

EMU_PER_PT = 12700
EMU_PER_PX = 9525
# シートの子要素のうち <drawing> より後ろに来るもの（この並びは仕様で決まっている）
AFTER_DRAWING = ("legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
                 "webPublishItems", "tableParts", "extLst")

CellRange = tuple[int, int, int, int]  # (min_row, min_col, max_row, max_col) 1 始まり


class PictureError(Exception):
    """画像を貼れない（xlsx の構成が想定と違う など）。"""


@dataclass
class Picture:
    range: CellRange      # 中央に置く枠
    png: bytes
    name: str             # Excel の「選択」ウィンドウに出る名前
    descr: str = ""       # 代替テキスト
    size_pt: float = 40.0
    width_emu: int = 0    # 0 でなければ size_pt の代わりにこの幅・高さで貼る（コピーした印影を同じ大きさで貼る）
    height_emu: int = 0


@dataclass
class PictureData:
    """シートに貼ってある画像1つの中身（ほかのファイルへ写すため）。"""
    name: str
    png: bytes
    width_emu: int
    height_emu: int


@dataclass
class PlacedPicture:
    """シートに貼ってある画像1つ。center は画像の中心があるセル。"""
    name: str
    descr: str
    anchor: str
    center: tuple[int, int] | None  # (row, col) 1 始まり


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def rels_path(part: str) -> str:
    d, n = posixpath.split(part)
    return posixpath.join(d, "_rels", n + ".rels")


def resolve_part(base_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(base_part), target))


def _read_rels(files: dict[str, bytes], part: str) -> list[tuple[str, str, str]]:
    """(Id, Type, 解決したパス) の一覧。"""
    raw = files.get(rels_path(part))
    if raw is None:
        return []
    root = ET.fromstring(raw)
    out = []
    for rel in root:
        if rel.get("TargetMode") == "External":
            continue
        out.append((rel.get("Id", ""), rel.get("Type", ""), resolve_part(part, rel.get("Target", ""))))
    return out


def _rel_ids(files: dict[str, bytes], part: str) -> set[str]:
    raw = files.get(rels_path(part))
    if raw is None:
        return set()
    return {rel.get("Id", "") for rel in ET.fromstring(raw)}


def _new_id(used: set[str]) -> str:
    n = 1
    while f"rId{n}" in used:
        n += 1
    used.add(f"rId{n}")
    return f"rId{n}"


def sheet_part(files: dict[str, bytes], sheet_name: str) -> str:
    wb = ET.fromstring(files["xl/workbook.xml"])
    rels = {i: p for i, _, p in _read_rels(files, "xl/workbook.xml")}
    for sh in wb.iter(f"{{{NS_MAIN}}}sheet"):
        if sh.get("name") == sheet_name:
            part = rels.get(sh.get(f"{{{NS_REL}}}id", ""))
            if part and part in files:
                return part
    raise PictureError(f"シート「{sheet_name}」が見つかりません")


def _drawing_part(files: dict[str, bytes], sheet: str) -> str | None:
    for _, typ, part in _read_rels(files, sheet):
        if typ == REL_DRAWING and part in files:
            return part
    return None


# ---------------------------------------------------------------- 列幅・行の高さ

class Geometry:
    """シートの列幅・行の高さ（EMU）。"""

    def __init__(self, sheet_xml: bytes, styles_xml: bytes | None):
        self.mdw = _max_digit_width(styles_xml)
        root = ET.fromstring(sheet_xml)
        fmt = root.find(f"{{{NS_MAIN}}}sheetFormatPr")
        base = float(fmt.get("baseColWidth", 8)) if fmt is not None else 8.0
        dcw = fmt.get("defaultColWidth") if fmt is not None else None
        if dcw is not None:
            self.default_col = round(float(dcw) * self.mdw) * EMU_PER_PX
        else:  # 既定の列幅: 8文字 + 余白 5 画素を、8 画素の倍数に切り上げる（Excel の決まり）
            px = base * self.mdw + 5
            self.default_col = int(-(-px // 8) * 8) * EMU_PER_PX
        self.default_row = round(float(fmt.get("defaultRowHeight", 15)) * EMU_PER_PT) if fmt is not None \
            else 15 * EMU_PER_PT
        self.cols: dict[int, int] = {}
        for col in root.iter(f"{{{NS_MAIN}}}col"):
            lo, hi = int(col.get("min", 1)), int(col.get("max", 1))
            hidden = col.get("hidden") in ("1", "true")
            w = col.get("width")
            emu = 0 if hidden else (round(float(w) * self.mdw) * EMU_PER_PX if w is not None else self.default_col)
            for c in range(lo, min(hi, 16384) + 1):
                self.cols[c] = emu
        self.rows: dict[int, int] = {}
        for row in root.iter(f"{{{NS_MAIN}}}row"):
            r = row.get("r")
            if r is None:
                continue
            if row.get("hidden") in ("1", "true"):
                self.rows[int(r)] = 0
            elif row.get("ht") is not None:
                self.rows[int(r)] = round(float(row.get("ht")) * EMU_PER_PT)

    def col(self, c: int) -> int:
        return self.cols.get(c, self.default_col)

    def row(self, r: int) -> int:
        return self.rows.get(r, self.default_row)

    def locate(self, start: int, offset: int, size) -> tuple[int, int]:
        """start の列（行）の左端（上端）から offset EMU 進んだ位置を、(列, 列の中での位置) で返す。"""
        i, off = start, offset
        while off < 0:
            if i <= 1:
                return 1, 0
            i -= 1
            off += size(i)
        while True:
            w = size(i)
            if off < w or i >= 1_048_576:
                return i, off
            off -= w
            i += 1


def _max_digit_width(styles_xml: bytes | None) -> int:
    """既定のフォント（スタイルの1つ目のフォント）の数字1文字の幅（画素）の見積もり。"""
    name, size = "", 11.0
    if styles_xml:
        root = ET.fromstring(styles_xml)
        font = root.find(f"{{{NS_MAIN}}}fonts/{{{NS_MAIN}}}font")
        if font is not None:
            n = font.find(f"{{{NS_MAIN}}}name")
            s = font.find(f"{{{NS_MAIN}}}sz")
            name = n.get("val", "") if n is not None else ""
            size = float(s.get("val", 11)) if s is not None else 11.0
    per11 = 7 if name.lower().startswith(("calibri", "arial")) else 8  # 游ゴシック・MS Pゴシックは 11pt で約 8 画素
    return max(1, round(per11 * size / 11))


# ---------------------------------------------------------------- 貼ってある画像の位置

def placed_pictures(path: str | Path, sheet_name: str) -> list[PlacedPicture]:
    """シートに貼ってある画像（図形は除く）と、その中心のセル。"""
    with zipfile.ZipFile(path) as zf:
        files = {n: zf.read(n) for n in zf.namelist() if n.endswith((".xml", ".rels"))}
    sheet = sheet_part(files, sheet_name)
    drawing = _drawing_part(files, sheet)
    if drawing is None:
        return []
    geo = Geometry(files[sheet], files.get("xl/styles.xml"))
    out = []
    for anchor in ET.fromstring(files[drawing]):
        kind = local_name(anchor.tag)
        if kind not in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"):
            continue
        pics = [e for e in anchor if local_name(e.tag) == "pic"]
        if not pics:
            continue
        cnv = next((e for e in pics[0].iter() if local_name(e.tag) == "cNvPr"), None)
        out.append(PlacedPicture(name=cnv.get("name", "") if cnv is not None else "",
                                 descr=cnv.get("descr", "") if cnv is not None else "",
                                 anchor=kind, center=_center(anchor, kind, geo)))
    return out


def _marker(el) -> tuple[int, int, int, int] | None:
    """<from>/<to> → (col, colOff, row, rowOff)。col・row は 1 始まり。"""
    if el is None:
        return None
    v = {local_name(c.tag): (c.text or "0").strip() for c in el}
    try:
        return int(v["col"]) + 1, int(v.get("colOff", 0)), int(v["row"]) + 1, int(v.get("rowOff", 0))
    except (KeyError, ValueError):
        return None


def _child(el, name):
    return next((c for c in el if local_name(c.tag) == name), None)


def _center(anchor, kind: str, geo: Geometry) -> tuple[int, int] | None:
    ext = _child(anchor, "ext")
    if kind == "twoCellAnchor":
        a, b = _marker(_child(anchor, "from")), _marker(_child(anchor, "to"))
        if a is None or b is None:
            return None
        width = sum(geo.col(c) for c in range(a[0], b[0])) + b[1] - a[1]
        height = sum(geo.row(r) for r in range(a[2], b[2])) + b[3] - a[3]
        start = a
    elif kind == "oneCellAnchor":
        start = _marker(_child(anchor, "from"))
        if start is None or ext is None:
            return None
        width, height = int(ext.get("cx", 0)), int(ext.get("cy", 0))
    else:
        pos = _child(anchor, "pos")
        if pos is None or ext is None:
            return None
        start = (1, int(pos.get("x", 0)), 1, int(pos.get("y", 0)))
        width, height = int(ext.get("cx", 0)), int(ext.get("cy", 0))
    col, _ = geo.locate(start[0], start[1] + width // 2, geo.col)
    row, _ = geo.locate(start[2], start[3] + height // 2, geo.row)
    return row, col


def in_range(cell: tuple[int, int] | None, rng: CellRange | None) -> bool:
    if cell is None or rng is None:
        return False
    r, c = cell
    return rng[0] <= r <= rng[2] and rng[1] <= c <= rng[3]


# ---------------------------------------------------------------- 書き込み

def add_pictures(path: str | Path, sheet_name: str, pictures: list[Picture],
                 clear_diagonal: list[CellRange] = ()) -> None:
    """画像をシートに貼る。clear_diagonal の範囲のセルは、罫線の斜線を消す（ほかの罫線は残す）。

    一時ファイルに書いてから置き換えるので、途中で失敗しても元のファイルは変わらない。
    """
    path = Path(path)
    if not pictures and not clear_diagonal:
        return
    with zipfile.ZipFile(path) as zf:
        infos = zf.infolist()
        files = {i.filename: zf.read(i.filename) for i in infos}
    changed = _apply(files, sheet_name, pictures) if pictures else {}
    if clear_diagonal:
        merged = dict(files)
        merged.update(changed)
        changed.update(_clear_diagonals(merged, sheet_name, clear_diagonal))
    tmp = path.with_name(path.name + ".nohin-tmp")
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
            names = set()
            for info in infos:  # 元の順番・圧縮方法のまま写す
                out.writestr(info, changed.pop(info.filename, files[info.filename]))
                names.add(info.filename)
            for name, data in changed.items():  # 新しい部分
                if name in names:
                    continue
                out.writestr(zipfile.ZipInfo(name, date_time=infos[0].date_time), data,
                             compress_type=zipfile.ZIP_STORED if name.endswith(".png") else zipfile.ZIP_DEFLATED)
        os.replace(tmp, path)
    except BaseException:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise


def _apply(files: dict[str, bytes], sheet_name: str, pictures: list[Picture]) -> dict[str, bytes]:
    out: dict[str, bytes] = {}

    def get(name: str) -> bytes | None:
        return out.get(name, files.get(name))

    sheet = sheet_part(files, sheet_name)
    geo = Geometry(files[sheet], files.get("xl/styles.xml"))
    lower = {n.lower() for n in files}

    drawing = _drawing_part(files, sheet)
    if drawing is None:
        if re.search(rb"<(?:\w+:)?drawing[\s/>]", files[sheet]):
            raise PictureError("シートに描画の指定がありますが、描画のファイルが見つかりません")
        n = 1
        while f"xl/drawings/drawing{n}.xml" in lower:
            n += 1
        drawing = f"xl/drawings/drawing{n}.xml"
        out[drawing] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                        b'<xdr:wsDr xmlns:xdr="' + NS_XDR.encode() + b'" xmlns:a="' + NS_A.encode() + b'"></xdr:wsDr>')
        rid = _new_id(_rel_ids(files, sheet))
        out[rels_path(sheet)] = _add_rel(get(rels_path(sheet)), rid, REL_DRAWING,
                                          posixpath.relpath(drawing, posixpath.dirname(sheet)))
        out[sheet] = _insert_drawing_ref(files[sheet], rid)
        out["[Content_Types].xml"] = _add_override(get("[Content_Types].xml"), "/" + drawing, CT_DRAWING)

    ct = get("[Content_Types].xml")
    if not re.search(rb'<(?:\w+:)?Default\b[^>]*Extension="png"', ct, re.IGNORECASE):
        ct = _insert_before_close(ct, b"Types",
                                  b'<Default Extension="png" ContentType="image/png"/>')
    out["[Content_Types].xml"] = ct

    drels_path = rels_path(drawing)
    drels = get(drels_path)
    used = {rel.get("Id", "") for rel in ET.fromstring(drels)} if drels else set()
    dxml = get(drawing)
    next_id = max([int(x) for x in re.findall(rb'<(?:\w+:)?cNvPr\b[^>]*?\bid="(\d+)"', dxml)] or [1]) + 1
    media_rid: dict[bytes, str] = {}
    anchors = []
    k = 1
    for pic in pictures:
        rid = media_rid.get(pic.png)
        if rid is None:
            while f"xl/media/image{k}.png" in lower or f"xl/media/image{k}.png" in out:
                k += 1
            media = f"xl/media/image{k}.png"
            out[media] = pic.png
            rid = _new_id(used)
            drels = _add_rel(drels, rid, REL_IMAGE, posixpath.relpath(media, posixpath.dirname(drawing)))
            media_rid[pic.png] = rid
        anchors.append(_anchor_xml(pic, geo, next_id, rid))
        next_id += 1
    out[drels_path] = drels
    out[drawing] = _insert_before_close(dxml, b"wsDr", b"".join(anchors))
    return out


def _insert_before_close(xml: bytes, local: bytes, text: bytes) -> bytes:
    m = None
    for m in re.finditer(rb"</(?:[\w.-]+:)?" + local + rb"\s*>", xml):
        pass
    if m is None:
        # 空の要素（<x/>）なら開きと閉じに分ける
        e = re.search(rb"<((?:[\w.-]+:)?" + local + rb")\b([^>]*?)/>", xml)
        if e is None:
            raise PictureError(f"XML に {local.decode()} がありません")
        return xml[:e.start()] + b"<" + e.group(1) + e.group(2) + b">" + text + b"</" + e.group(1) + b">" + xml[e.end():]
    return xml[:m.start()] + text + xml[m.start():]


def _add_rel(rels: bytes | None, rid: str, typ: str, target: str) -> bytes:
    if rels is None:
        rels = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                b'<Relationships xmlns="' + NS_PKG_REL.encode() + b'"></Relationships>')
    line = f'<Relationship Id={quoteattr(rid)} Type={quoteattr(typ)} Target={quoteattr(target)}/>'
    return _insert_before_close(rels, b"Relationships", line.encode())


def _add_override(ct: bytes, part: str, content_type: str) -> bytes:
    line = f'<Override PartName={quoteattr(part)} ContentType={quoteattr(content_type)}/>'
    return _insert_before_close(ct, b"Types", line.encode())


_TAG = re.compile(rb"<(/?)([\w.-]+:)?([\w.-]+)([^>]*?)(/?)>", re.S)


def _insert_drawing_ref(sheet_xml: bytes, rid: str) -> bytes:
    """シートの直下（深さ1）で、<drawing> より後ろに来る最初の要素の前に <drawing r:id> を入れる。"""
    depth = 0
    prefix = b""
    insert_at = None
    root_close = None
    for m in _TAG.finditer(sheet_xml):
        if sheet_xml[m.start():m.start() + 2] in (b"<?", b"<!"):
            continue
        closing, pfx, name, _, empty = m.groups()
        if closing:
            depth -= 1
            if depth == 0:
                root_close = m.start()
            continue
        if depth == 0:
            prefix = pfx or b""  # ルート（worksheet）の接頭辞にそろえる
        elif depth == 1 and name.decode() in AFTER_DRAWING and insert_at is None:
            insert_at = m.start()
        if not empty:
            depth += 1
    if insert_at is None:
        insert_at = root_close
    if insert_at is None:
        raise PictureError("シートの XML の終わりが見つかりません")
    el = b"<" + prefix + b'drawing xmlns:r="' + NS_REL.encode() + b'" r:id="' + rid.encode() + b'"/>'
    return sheet_xml[:insert_at] + el + sheet_xml[insert_at:]


def _anchor_xml(pic: Picture, geo: Geometry, pid: int, rid: str) -> bytes:
    r1, c1, r2, c2 = pic.range
    size = round(pic.size_pt * EMU_PER_PT)
    pw, ph = (pic.width_emu, pic.height_emu) if pic.width_emu and pic.height_emu else (size, size)
    width = sum(geo.col(c) for c in range(c1, c2 + 1))
    height = sum(geo.row(r) for r in range(r1, r2 + 1))
    dx, dy = (width - pw) // 2, (height - ph) // 2
    fc, fco = geo.locate(c1, dx, geo.col)
    fr, fro = geo.locate(r1, dy, geo.row)
    tc, tco = geo.locate(fc, fco + pw, geo.col)
    tr, tro = geo.locate(fr, fro + ph, geo.row)

    def marker(tag, c, co, r, ro):
        return (f"<xdr:{tag}><xdr:col>{c - 1}</xdr:col><xdr:colOff>{co}</xdr:colOff>"
                f"<xdr:row>{r - 1}</xdr:row><xdr:rowOff>{ro}</xdr:rowOff></xdr:{tag}>")

    xml = (f'<xdr:twoCellAnchor editAs="oneCell" xmlns:xdr="{NS_XDR}" xmlns:a="{NS_A}" xmlns:r="{NS_REL}">'
           + marker("from", fc, fco, fr, fro) + marker("to", tc, tco, tr, tro)
           + f"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"{pid}\" name={quoteattr(pic.name)} descr={quoteattr(pic.descr)}/>"
           + '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
           + f'<xdr:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
           + f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{pw}" cy="{ph}"/></a:xfrm>'
           + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
           + "<xdr:clientData/></xdr:twoCellAnchor>")
    return xml.encode("utf-8")


# ---------------------------------------------------------------- 画像を読む（ほかのファイルへ写す）

def read_pictures(path: str | Path, sheet_name: str, rng: CellRange) -> list[PictureData]:
    """中心が rng の中にある画像の中身と大きさ。PNG でない画像は返さない（写せないため）。"""
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        files = {n: zf.read(n) for n in names if n.endswith((".xml", ".rels"))}
        sheet = sheet_part(files, sheet_name)
        drawing = _drawing_part(files, sheet)
        if drawing is None:
            return []
        geo = Geometry(files[sheet], files.get("xl/styles.xml"))
        rels = {i: p for i, _, p in _read_rels(files, drawing)}
        out = []
        for anchor in ET.fromstring(files[drawing]):
            kind = local_name(anchor.tag)
            if kind not in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"):
                continue
            pic = next((e for e in anchor if local_name(e.tag) == "pic"), None)
            if pic is None or not in_range(_center(anchor, kind, geo), rng):
                continue
            blip = next((e for e in pic.iter() if local_name(e.tag) == "blip"), None)
            media = rels.get(blip.get(f"{{{NS_REL}}}embed", "")) if blip is not None else None
            if not media or media not in names:
                continue
            data = zf.read(media)
            if not data.startswith(b"\x89PNG"):
                continue
            ext = next((e for e in pic.iter() if local_name(e.tag) == "ext" and e.get("cx")), None)
            if ext is not None:
                w, h = int(ext.get("cx", 0)), int(ext.get("cy", 0))
            else:
                w = h = round(40 * EMU_PER_PT)
            cnv = next((e for e in pic.iter() if local_name(e.tag) == "cNvPr"), None)
            out.append(PictureData(name=cnv.get("name", "") if cnv is not None else "", png=data,
                                   width_emu=w, height_emu=h))
        return out


# ---------------------------------------------------------------- 罫線の斜線を消す

_XF = re.compile(rb"<(?:[\w.-]+:)?xf\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?xf\s*>)", re.S)
_BORDER = re.compile(rb"<(?:[\w.-]+:)?border\b[^>]*?(?:/>|>.*?</(?:[\w.-]+:)?border\s*>)", re.S)


def _block(xml: bytes, local: bytes) -> re.Match:
    m = re.search(rb"<((?:[\w.-]+:)?" + local + rb")\b[^>]*>(.*?)</\1\s*>", xml, re.S)
    if m is None:
        raise PictureError(f"styles.xml に {local.decode()} がありません")
    return m


def _attr(tag: bytes, name: bytes) -> bytes | None:
    m = re.search(rb"\s" + name + rb'="([^"]*)"', tag)
    return m.group(1) if m else None


def _set_attr(tag: bytes, name: bytes, value: bytes) -> bytes:
    """開きタグ（の先頭部分）の属性を書き換える（なければ足す）。"""
    if _attr(tag, name) is not None:
        return re.sub(rb"(\s" + name + rb'=")[^"]*(")', lambda m: m.group(1) + value + m.group(2), tag, count=1)
    m = re.match(rb"<[\w.:-]+", tag)
    return tag[:m.end()] + b" " + name + b'="' + value + b'"' + tag[m.end():]


def _without_diagonal(border: bytes) -> bytes | None:
    """斜線をなくした border。斜線がなければ None。"""
    head = re.match(rb"<[^>]*>", border).group(0)
    has = any(_attr(head, a) in (b"1", b"true") for a in (b"diagonalUp", b"diagonalDown"))
    diag = re.search(rb"<((?:[\w.-]+:)?diagonal)\b([^>]*?)(?:/>|>.*?</\1\s*>)", border, re.S)
    styled = diag is not None and _attr(diag.group(0), b"style") not in (None, b"none")
    if not has and not styled:
        return None
    new_head = re.sub(rb'\s(diagonalUp|diagonalDown)="[^"]*"', b"", head)
    out = new_head + border[len(head):]
    if diag is not None:
        out = out.replace(diag.group(0), b"<" + diag.group(1) + b"/>", 1)
    return out


def _append(xml: bytes, block: re.Match, items: list[bytes], count: int) -> bytes:
    """styles.xml の block（cellXfs・borders）の末尾に items を足し、count を直す。"""
    open_end = xml.index(b">", block.start()) + 1
    head = _set_attr(xml[block.start():open_end], b"count", str(count).encode())
    close = xml.rindex(b"</", block.start(), block.end())
    return xml[:block.start()] + head + xml[open_end:close] + b"".join(items) + xml[close:]


def _cell_ref(row: int, col: int) -> str:
    name = ""
    while col:
        col, rem = divmod(col - 1, 26)
        name = chr(65 + rem) + name
    return f"{name}{row}"


def _clear_diagonals(files: dict[str, bytes], sheet_name: str, ranges) -> dict[str, bytes]:
    """ranges のセルの書式を、斜線のない罫線の書式に付け替える。書式（xf）と罫線（border）は複製して末尾に足す。"""
    sheet = sheet_part(files, sheet_name)
    styles = files.get("xl/styles.xml")
    if styles is None:
        return {}
    xml = files[sheet]
    xfs_block, borders_block = _block(styles, b"cellXfs"), _block(styles, b"borders")
    xfs = _XF.findall(xfs_block.group(2))
    borders = _BORDER.findall(borders_block.group(2))
    new_xfs: list[bytes] = []
    new_borders: list[bytes] = []
    remap: dict[int, int | None] = {}

    def fixed(s: int) -> int | None:
        if s in remap:
            return remap[s]
        remap[s] = None
        if s >= len(xfs):
            return None
        xf = xfs[s]
        bid = int(_attr(re.match(rb"<[^>]*>", xf).group(0), b"borderId") or b"0")
        if bid >= len(borders):
            return None
        nb = _without_diagonal(borders[bid])
        if nb is None:
            return None
        new_borders.append(nb)
        head = re.match(rb"<[^>]*?(?=/?>)", xf).group(0)
        head2 = _set_attr(_set_attr(head, b"borderId", str(len(borders) + len(new_borders) - 1).encode()),
                          b"applyBorder", b"1")
        new_xfs.append(head2 + xf[len(head):])
        remap[s] = len(xfs) + len(new_xfs) - 1
        return remap[s]

    changed = False
    for r1, c1, r2, c2 in ranges:
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                ref = _cell_ref(r, c).encode()
                m = re.search(rb"<(?:[\w.-]+:)?c\b[^>]*?\sr=\"" + ref + rb"\"[^>]*?(?=/?>)", xml)
                if m is None:
                    continue
                s = int(_attr(m.group(0), b"s") or b"0")
                ns = fixed(s)
                if ns is None:
                    continue
                xml = xml[:m.start()] + _set_attr(m.group(0), b"s", str(ns).encode()) + xml[m.end():]
                changed = True
    if not changed:
        return {}
    styles = _append(styles, borders_block, new_borders, len(borders) + len(new_borders))
    xfs_block = _block(styles, b"cellXfs")
    styles = _append(styles, xfs_block, new_xfs, len(xfs) + len(new_xfs))
    return {sheet: xml, "xl/styles.xml": styles}
