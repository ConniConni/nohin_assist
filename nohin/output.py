"""各コマンドの画面出力・ログ・時刻の共通部品。"""

from __future__ import annotations

import time
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from .fileops import STATS
from .model import Record

MAX_LIST = 30  # 一覧に並べる行の最大数


@dataclass
class Output:
    """画面に出し、同じ内容をログにも残す。"""
    lines: list[str] = field(default_factory=list)

    def __call__(self, text: str = "") -> None:
        print(text)
        self.lines.append(text)

    def save(self, work_dir: Path, label: str, ts: str) -> Path:
        path = work_dir / "_log" / f"{label}_{ts}.txt"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("\n".join(self.lines) + "\n", encoding="utf-8")
        return path


def now_text() -> str:
    """管理表に書く日時。"""
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def timestamp() -> str:
    """バックアップのフォルダ名・ログのファイル名に付ける日時。"""
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def row_no(rec: Record) -> str:
    return f"No.{rec.no}" if rec.no is not None else "No.-"


def print_stats(out: Callable[[str], None], started: float) -> None:
    out(f"処理時間: {time.monotonic() - started:.1f} 秒（ハッシュを計算したファイル: {STATS.files} 件・"
        f"合計 {STATS.bytes / 1024 / 1024:.1f} MB）")
