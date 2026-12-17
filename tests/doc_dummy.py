"""ドキュメント本体のダミー: 設計書の変更履歴と、試験の仕様書・成績書の表紙（stamp・inspect のテスト用）。

ヒアリング（docs/様式ヒアリングシート.txt）で聞いた形をまねる。位置は top・left でずらせる。
- 変更履歴: 1つの版は3行（左に 日付／版／担当 のラベル｜記入欄、右に 担当（①）か 承認｜審査｜担当（②）の
  ラベルと、その下2行分の捺印欄）。版と版のあいだに空行はない。
- 表紙: 仕様書側・成績書側の見出しの下に 作成｜審査｜承認 のラベル、その下に3行分の枠。審査の枠には斜線の罫線。
  日付は「変更履歴」シートの「作成日」のラベルの右。
"""

from __future__ import annotations

import struct
import zlib
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Border, Side
from openpyxl.utils import get_column_letter

from nohin.xlsx_pictures import Picture, add_pictures


def tiny_png(rgb=(212, 32, 32)) -> bytes:
    """2×2 の PNG（Pillow なしで作る）。"""
    def chunk(kind: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    raw = b"".join(b"\x00" + bytes(rgb) * 2 for _ in range(2))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 2, 2, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


THIN = Side(style="thin")
SLASH = Border(left=THIN, right=THIN, top=THIN, bottom=THIN, diagonal=THIN, diagonalUp=True)  # 枠の線と斜線


def _merge(ws, r1, c1, r2, c2, value=None):
    if value is not None:
        ws.cell(r1, c1, value)
    if (r1, c1) != (r2, c2):
        ws.merge_cells(f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}")


def _slash(ws, r1, c1, r2, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).border = SLASH


# ---------------------------------------------------------------- 設計書の変更履歴

def write_design_doc(p: Path, versions, *, pattern: int = 1, top: int = 5, left: int = 2, blank_after: int = 0,
                     stamp_label: str = "担当", sheet: str = "変更履歴") -> dict:
    """versions: [(日付, 版, 担当), ...]。日付は文字か date か None。

    返す値: 版ごとの「担当」の捺印欄の範囲（(min_row, min_col, max_row, max_col)）のリスト（"frames"）と、
    パターン②の承認・審査の欄（"partner"）。
    """
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.active.title = "表紙"
    wb.active["B2"] = p.stem
    ws = wb.create_sheet(sheet)
    ws.cell(max(top - 2, 1), left, "変更履歴")
    frames, partner = [], []
    rows = list(versions) + [(None, "", "")] * blank_after
    right = left + 4
    for i, (when, ver, who) in enumerate(rows):
        r = top + 3 * i
        for k, (lab, val) in enumerate((("日付", when), ("版", ver), ("担当", who))):
            ws.cell(r + k, left, lab)
            _merge(ws, r + k, left + 1, r + k, left + 2, val if val not in ("", None) else None)
        labels = [stamp_label] if pattern == 1 else ["承認", "審査", stamp_label]
        for j, lab in enumerate(labels):
            c = right + 2 * j
            _merge(ws, r, c, r, c + 1, lab)
            _merge(ws, r + 1, c, r + 2, c + 1)
            box = (r + 1, c, r + 2, c + 1)
            (frames if lab == stamp_label else partner).append(box)
    wb.save(p)
    return {"frames": frames, "partner": partner}


# ---------------------------------------------------------------- 試験の表紙

def write_test_cover(p: Path, *, level: str = "UD", report: bool = False, top: int = 4, left: int = 2,
                     created="2026/12/9", leftover: bool = False, extra_created: bool = False,
                     report_heading: bool = True) -> dict:
    """試験の仕様書（report=False）か成績書（report=True）の表紙。level は UD（単体）か SD（結合）。

    仕様書は成績書側の枠すべてに斜線。成績書は審査だけに斜線（leftover=True なら作成・承認にも消し忘れの斜線）。
    返す値: {("仕様書側"|"成績書側", "作成"|"審査"|"承認"): 枠の範囲}
    """
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "表紙"
    ws.cell(max(top - 2, 1), left, p.stem)
    boxes = {}
    for k, (side, heading) in enumerate((("仕様書側", f"{level}仕様書"), ("成績書側", f"{level}成績書"))):
        c0 = left + 6 * k
        if side == "成績書側" and not report_heading:
            continue
        _merge(ws, top, c0, top, c0 + 5, heading)
        for j, role in enumerate(("作成", "審査", "承認")):
            c = c0 + 2 * j
            _merge(ws, top + 1, c, top + 1, c + 1, role)
            _merge(ws, top + 2, c, top + 4, c + 1)
            box = (top + 2, c, top + 4, c + 1)
            boxes[(side, role)] = box
            slashed = (role == "審査" or (side == "成績書側" and (not report or leftover)))
            if slashed:
                _slash(ws, *box)
    hist = wb.create_sheet("変更履歴")
    hist["B2"], hist["C2"] = "作成日", created
    hist["B4"], hist["C4"] = "版", "1.0"
    if extra_created:
        hist["B6"], hist["C6"] = "作成日", created
    wb.save(p)
    return boxes


def put_stamps(p: Path, sheet: str, boxes, png: bytes | None = None, size_pt: float = 40.0) -> None:
    """枠に画像を貼る（クリップスタンプで押した代わり）。"""
    add_pictures(p, sheet, [Picture(range=b, png=png or tiny_png(), name=f"クリップ {i}", size_pt=size_pt)
                            for i, b in enumerate(boxes)])
