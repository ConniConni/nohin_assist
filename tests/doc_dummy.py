"""ドキュメント本体のダミー: 設計書の更新履歴と、試験の仕様書・成績書の表紙（stamp・inspect のテスト用）。

実物の形（docs/4_確認と記録/様式ヒアリングシート.txt、2026-12-26 に聞き直したもの）をまねる。位置は top・left でずらせる。
- 更新履歴: 1つの版は4行（左に Ver／更新日付／更新者／更新シート のラベル｜記入欄、右の1行目に 担当（①）か
  承認｜審査｜担当（②）のラベルと、その下2行分の捺印欄）。版と版のあいだに空行はない。
- 表紙: 左に テスト成績書、右に テスト仕様書 の見出し、その下に 承認｜審査｜作成 のラベルと枠。審査の枠には斜線の罫線。
  上のほうの大きな結合セルに、文書名（UD仕様書 など）がある。
- 試験の変更履歴: 3行目が見出し（No.｜日付｜Ver｜…）、4行目から記入。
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


# ---------------------------------------------------------------- 設計書の更新履歴

def write_design_doc(p: Path, versions, *, pattern: int = 1, top: int = 1, left: int = 1, blank_after: int = 0,
                     stamp_label: str = "担当", sheet: str = "更新履歴", merged: bool = False) -> dict:
    """versions: [(更新日付, Ver, 更新者), ...]。更新日付は文字か date か None。merged は捺印欄の2行を結合するか。

    返す値: 版ごとの「担当」の捺印欄の範囲（(min_row, min_col, max_row, max_col)）のリスト（"frames"）と、
    パターン②の承認・審査の欄（"partner"）。
    """
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.active.title = "表紙"
    wb.active["B2"] = p.stem
    ws = wb.create_sheet(sheet)
    frames, partner = [], []
    rows = list(versions) + [(None, "", "")] * blank_after
    for i, (when, ver, who) in enumerate(rows):
        r = top + 4 * i
        for k, (lab, val) in enumerate((("Ver", ver), ("更新日付", when), ("更新者", who), ("更新シート", None))):
            ws.cell(r + k, left, lab)
            if val not in ("", None):
                ws.cell(r + k, left + 1, val)
        labels = [stamp_label] if pattern == 1 else ["承認", "審査", stamp_label]
        for j, lab in enumerate(labels):
            c = left + 2 + j
            ws.cell(r, c, lab)
            box = (r + 1, c, r + 2, c)
            if merged:
                _merge(ws, *box)
            (frames if lab == stamp_label else partner).append(box)
    wb.save(p)
    return {"frames": frames, "partner": partner}


# ---------------------------------------------------------------- 試験の表紙

def write_test_cover(p: Path, *, level: str = "UD", report: bool = False, down: int = 0, right: int = 0,
                     created="2026/12/9", leftover: bool = False, two_date_headers: bool = False,
                     report_heading: bool = True, title_cells: bool = False, merged: bool = True) -> dict:
    """試験の仕様書（report=False）か成績書（report=True）の表紙。level は UD（単体）か SD（結合）。

    down・right は実物の番地（見出しが L45:AC45 と AE45:AV45）からのずれ。title_cells は文書名を1つのセルに分けて書く。
    仕様書は成績書側の枠すべてに斜線。成績書は審査だけに斜線（leftover=True なら作成・承認にも消し忘れの斜線）。
    返す値: {("仕様書側"|"成績書側", "作成"|"審査"|"承認"): 枠の範囲}
    """
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "表紙"

    def put(r1, c1, r2, c2, value=None):
        _merge(ws, r1 + down, c1 + right, r2 + down, c2 + right, value)

    title = ["○○システム", "△△サブシステム", "□□アイテム", level + ("成績書" if report else "仕様書")]
    if title_cells:
        for i, text in enumerate(title):
            put(8 + 3 * i, 9, 10 + 3 * i, 42, text)
    else:
        put(8, 9, 21, 42, "\n".join(title))         # I8:AP21
    put(30, 22, 31, 25, "Ver.")                      # V30:Y31
    put(30, 26, 31, 30, "1.00")                      # Z30:AD31
    put(34, 16, 34, 35, "株式会社○○")              # P34:AI34
    put(35, 14, 35, 25, "開発部")                    # N35:Y35
    put(35, 26, 35, 35, "第一課")                    # Z35:AI35
    boxes = {}
    for side, heading, c0 in (("成績書側", "テスト成績書", 12), ("仕様書側", "テスト仕様書", 31)):   # L45・AE45
        if side == "成績書側" and not report_heading:
            continue
        put(45, c0, 45, c0 + 17, heading)
        for j, role in enumerate(("承認", "審査", "作成")):
            c = c0 + 6 * j
            put(46, c, 46, c + 5, role)
            if merged:
                put(47, c, 50, c + 5)
            box = (47 + down, c + right, 50 + down, c + 5 + right)
            boxes[(side, role)] = box
            slashed = (role == "審査" or (side == "成績書側" and (not report or leftover)))
            if slashed:
                _slash(ws, *box)
    hist = wb.create_sheet("変更履歴")
    _merge(hist, 1, 1, 1, 7, "<変更履歴>")
    for c, text in enumerate(("No.", "日付", "Ver", "担当者", "Page", "変更内容", "備考"), start=1):
        hist.cell(3, c, text)
    for c, val in enumerate((1, created, "1.00", "佐藤", "-", "新規作成"), start=1):
        hist.cell(4, c, val)
    if two_date_headers:
        hist["J3"] = "日付"
    items = wb.create_sheet("試験項目")               # 日付を読むシートではない
    items["B2"], items["B3"] = "日付", "2020/1/1"
    wb.save(p)
    return boxes


def put_stamps(p: Path, sheet: str, boxes, png: bytes | None = None, size_pt: float = 40.0) -> None:
    """枠に画像を貼る（クリップスタンプで押した代わり）。"""
    add_pictures(p, sheet, [Picture(range=b, png=png or tiny_png(), name=f"クリップ {i}", size_pt=size_pt)
                            for i, b in enumerate(boxes)])
