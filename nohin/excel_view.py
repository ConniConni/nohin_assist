"""納品先に置いた Excel の表示（倍率 100%・A1 を選んで左上に表示）を、社内の VBA（.vbs）で整える。

- 整っているかは、xlsx・xlsm（zip）の中のシートの XML を読むだけで調べる（Excel は起動しない）。
  見るのは表示されているシートだけ（非表示のシートは VBA から選べないため）。
  - 倍率: <sheetView zoomScale> がないか 100
  - スクロール位置: <sheetView topLeftCell> がないか A1
  - 選択セル: 今の枠（ウィンドウ枠の固定があれば activePane）の <selection activeCell> がないか A1
- xls など zip でない形式は中を読めないので、毎回 VBA に渡す（整ったかは確かめられない）。
- VBA は「cscript //nologo <vbs> ファイル1 ファイル2 …」で、整っていないファイルだけを渡して1回で呼ぶ
  （ドラッグ＆ドロップで複数のファイルを落としたのと同じ）。VBA が最後に出す MsgBox を閉じるまで待つ。
  コマンドラインの長さに上限があるので、ファイルが多いときだけ何回かに分ける。
"""

from __future__ import annotations

import os
import posixpath
import subprocess
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

ZIP_EXTS = (".xlsx", ".xlsm")
EXCEL_EXTS = ZIP_EXTS + (".xls",)
MAX_CMDLINE = 30000  # Windows のコマンドラインの上限（32767 文字）より少し小さく


class ViewScriptError(Exception):
    """VBA を呼べない（Windows でない・cscript がない など）。"""


def is_excel(path: Path) -> bool:
    return path.suffix.lower() in EXCEL_EXTS


def _visible_sheets(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    """表示されているワークシートの (シート名, zip の中の XML のパス)。"""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    target = {r.get("Id"): r.get("Target", "") for r in rels.iter(f"{{{NS_PKG_REL}}}Relationship")}
    out = []
    for s in wb.iter(f"{{{NS_MAIN}}}sheet"):
        if s.get("state") in ("hidden", "veryHidden"):
            continue
        t = target.get(s.get(f"{{{NS_REL}}}id"), "")
        if not t:
            continue
        part = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join("xl", t))
        if part.startswith("xl/worksheets/"):  # グラフシートは除く
            out.append((s.get("name", ""), part))
    return out


def _sheet_problems(xml: bytes) -> list[str]:
    root = ET.fromstring(xml)
    views = root.find(f"{{{NS_MAIN}}}sheetViews")
    if views is None:
        return []
    out = []
    for v in views.findall(f"{{{NS_MAIN}}}sheetView"):
        if v.get("zoomScale", "100") != "100":
            out.append(f"倍率 {v.get('zoomScale')}%")
        if v.get("topLeftCell", "A1") != "A1":
            out.append(f"左上 {v.get('topLeftCell')}")
        pane = v.find(f"{{{NS_MAIN}}}pane")
        active = pane.get("activePane", "topLeft") if pane is not None else None
        for sel in v.findall(f"{{{NS_MAIN}}}selection"):
            if pane is not None and sel.get("pane", "topLeft") != active:
                continue
            cell = sel.get("activeCell", "A1")
            if cell != "A1":
                out.append(f"選択 {cell}")
    return out


def view_problems(path: Path) -> list[str] | None:
    """整っていないところ（「シート名: 倍率 85%」など）。整っていれば空。中を読めない形式は None。"""
    if path.suffix.lower() not in ZIP_EXTS:
        return None
    try:
        with zipfile.ZipFile(path) as z:
            return [f"{name}: {p}" for name, part in _visible_sheets(z) for p in _sheet_problems(z.read(part))]
    except (zipfile.BadZipFile, KeyError, ET.ParseError) as e:
        return [f"中を読めません（{type(e).__name__}）"]


def needs_fix(path: Path) -> bool:
    """VBA に渡すか（整っていない・中を読めない形式）。"""
    if not is_excel(path):
        return False
    p = view_problems(path)
    return p is None or bool(p)


@dataclass
class RunResult:
    calls: int
    exit_codes: list[int]


def _chunks(script: Path, files: list[Path]) -> list[list[str]]:
    base = len(f'cscript //nologo "{script}"')
    chunks: list[list[str]] = []
    cur: list[str] = []
    size = base
    for f in files:
        s = str(f)
        add = len(s) + 3  # 空白と引用符
        if cur and size + add > MAX_CMDLINE:
            chunks.append(cur)
            cur, size = [], base
        cur.append(s)
        size += add
    if cur:
        chunks.append(cur)
    return chunks


def check_runnable(script: Path) -> None:
    if os.name != "nt":
        raise ViewScriptError("Excel の表示を整える VBA（deliver.excel_view_script）は Windows でだけ使えます。"
                              "使わないときは config.toml の excel_view_script を # で消してください")
    if not script.is_file():
        raise ViewScriptError(f"deliver.excel_view_script のファイルがありません: {script}")


def run_script(script: Path, files: list[Path]) -> RunResult:
    """VBA を呼ぶ。VBA の MsgBox を閉じるまで戻らない（時間の上限は付けない）。"""
    codes = []
    chunks = _chunks(script, files)
    for args in chunks:
        try:
            proc = subprocess.run(["cscript", "//nologo", str(script), *args], check=False)
        except OSError as e:
            raise ViewScriptError(f"VBA を呼べません（cscript）: {type(e).__name__}: {e}") from e
        codes.append(proc.returncode)
    return RunResult(len(chunks), codes)
