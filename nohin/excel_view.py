"""納品先に置いた Excel の表示（倍率 100%・A1）を、社内の VBA（.vbs）で整える。

「cscript //nologo <vbs> ファイル1 ファイル2 …」で、ファイルをまとめて1回で渡す（ドラッグ＆ドロップで
複数のファイルを落としたのと同じ）。VBA が最後に出す MsgBox を閉じるまで待つ。
コマンドラインの長さに上限があるので、ファイルが多いときだけ何回かに分ける。
"""

from __future__ import annotations

import os
import stat
import subprocess
from pathlib import Path

EXCEL_EXTS = (".xlsx", ".xlsm", ".xls")
MAX_CMDLINE = 30000  # Windows のコマンドラインの上限（32767 文字）より少し小さく


class ViewScriptError(Exception):
    """VBA を呼べない（Windows でない・cscript がない など）。"""


def is_excel(path: Path) -> bool:
    return path.suffix.lower() in EXCEL_EXTS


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
                              "使わないときは config.toml の excel_view_script の行頭に # を付けてください")
    if not script.is_file():
        raise ViewScriptError(f"deliver.excel_view_script のファイルがありません: {script}")


def make_writable(path: Path) -> None:
    """読み取り専用を外す（原本の属性がコピーで写っていると、VBA が保存できない）。"""
    path.chmod(path.stat().st_mode | stat.S_IWRITE)


def run_script(script: Path, files: list[Path]) -> list[int]:
    """VBA を呼び、終了コード（呼んだ回数分）を返す。VBA の MsgBox を閉じるまで戻らない（時間の上限は付けない）。"""
    codes = []
    for args in _chunks(script, files):
        try:
            codes.append(subprocess.run(["cscript", "//nologo", str(script), *args], check=False).returncode)
        except OSError as e:
            raise ViewScriptError(f"VBA を呼べません（cscript）: {type(e).__name__}: {e}") from e
    return codes
