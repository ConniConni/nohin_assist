"""納品が完了したあとに、<work_dir>/_backup のバックアップを削除する（cleanup）。

- list:   判定と、消えるフォルダ・件数・サイズを出すだけ（既定）。何も変更しない。
- delete: 判定が「完了」のときだけ消す。元には戻せない。

判定は保存済みのサマリーを使わず、今のファイルを点検し直して決める。
消すのは、ツールが作った名前で、この納品の管理表の控えが入っているフォルダだけ。それ以外は残して一覧に出す
（work_dir を別の納品と共有していても、相手のバックアップを消さないため）。
今の管理表・_log・作業元・納品先・Teams のファイルは消さない。
"""

from __future__ import annotations

import os
import re
import shutil
import time
from dataclasses import dataclass, field, replace
from pathlib import Path

from .config import Delivery
from .deliver import BACKUP_LABEL, RESTORE_LABEL
from .excel_view import make_writable
from .exchange import PULL_LABEL, SEND_LABEL
from .fileops import reset_stats
from .manifest import ManifestError, ensure_not_open, read_manifest, save_manifest
from .model import Record
from .output import Output, now_text, print_stats, row_no, timestamp
from .redo import REDO_LABEL
from .refresh import refresh
from .stamp import STAMP_LABEL

LABELS = ("collect", "collect-new", REDO_LABEL, SEND_LABEL, PULL_LABEL, STAMP_LABEL, BACKUP_LABEL, RESTORE_LABEL)
_FOLDER = re.compile(rf"\d{{8}}-\d{{6}}_(?:{'|'.join(map(re.escape, LABELS))})")


@dataclass
class Folder:
    path: Path
    files: int
    bytes: int


@dataclass
class Found:
    targets: list[Folder] = field(default_factory=list)
    others: list[tuple[str, str]] = field(default_factory=list)  # 残すもの（名前, 理由）


def _files(folder: Path) -> list[Path]:
    """folder の下のファイル。リンクの先はたどらない。"""
    return [Path(base) / n for base, _, names in os.walk(folder) for n in names]


def _why_not(path: Path, root: Path, manifest_name: str) -> str:
    """消してはいけない理由（消してよければ空）。"""
    if path.is_symlink() or path.resolve().parent != root.resolve():
        return "リンク"
    if not path.is_dir() or not _FOLDER.fullmatch(path.name):
        return "ツールが作ったバックアップの名前ではない"
    # 中身のないフォルダは、前の削除でフォルダだけ消せずに残ったもの。消しても失うものはない
    if not (path / manifest_name).is_file() and any(path.iterdir()):
        return "この納品の管理表の控えがない（別の納品のバックアップかもしれない）"
    return ""


def find_backups(root: Path, manifest_name: str) -> Found:
    found = Found()
    if not root.is_dir():
        return found
    for p in sorted(root.iterdir()):
        why = _why_not(p, root, manifest_name)
        if why:
            found.others.append((p.name, why))
            continue
        files = _files(p)
        found.targets.append(Folder(p, len(files), sum(f.lstat().st_size for f in files)))
    return found


def _delete(folder: Path, manifest_name: str) -> None:
    """folder を消す。途中で失敗しても次の実行で見分けられるよう、管理表の控えは最後に消す。"""
    for f in _files(folder):
        if not f.is_symlink():
            make_writable(f)  # 読み取り専用のファイルは、Windows では消せない
    keep = folder / manifest_name
    for p in folder.iterdir():
        if p == keep:
            continue
        if p.is_dir() and not p.is_symlink():
            shutil.rmtree(p)
        else:
            p.unlink()
    keep.unlink(missing_ok=True)
    folder.rmdir()


def _clear_lost(records: list[Record], root: Path) -> None:
    """「バックアップ先」のうち、_backup の中を指していてファイルがもうないものを空にする。"""
    for r in records:
        if not r.backup.strip():
            continue
        p = Path(r.backup)
        try:
            if p.resolve().is_relative_to(root.resolve()) and not p.exists():
                r.backup = ""
        except OSError:  # 手で直されて、パスとして読めない
            continue


def _mb(size: int) -> str:
    return f"{size / 1024 / 1024:.1f} MB"


def _total(folders: list[Folder]) -> str:
    return (f"{len(folders)} フォルダ（ファイル {sum(f.files for f in folders)} 件・"
            f"{_mb(sum(f.bytes for f in folders))}）")


def run_cleanup(cfg, delivery: Delivery, mode: str) -> int:
    started = time.monotonic()
    reset_stats()
    out = Output()
    path = delivery.manifest_path
    root = delivery.work_dir / "_backup"
    if mode == "delete":
        ensure_not_open(path)
    records, confirmed = read_manifest(path)

    out(f"バックアップの削除（モード: {mode}）")
    out(f"管理表: {path}")
    out(f"バックアップ: {root}")
    out()
    if root.exists() and root.resolve() != delivery.work_dir.resolve() / root.name:
        out("_backup がリンクなので、1件も消しません。リンク先を確かめて、手で消してください。")
        return 1
    redo = [r for r in records if r.redo.strip()]
    if redo:
        out(f"「やり直し」が残っている行が {len(redo)} 件あるため、1件も消しません: {'、'.join(row_no(r) for r in redo)}")
        out("  納品のやり直しが終わってから実行してください。")
        return 1

    cfg = replace(cfg, verify_hash_on_report=True)  # 元に戻せないので、設定によらず中身まで確かめる
    summary, _ = refresh(records, cfg, delivery, [], confirmed, now_text())
    out("\n".join(summary.lines))
    out()
    if not summary.complete:
        out("判定が「未完了」のため、1件も消しません。上の理由を片づけてから実行してください。")
        print_stats(out, started)
        return 1

    found = find_backups(root, path.name)
    if found.others:
        out(f"対象外（残す）: {len(found.others)} 件")
        for name, why in found.others:
            out(f"  {name}: {why}")
        out()
    if not found.targets:
        out("消すバックアップはありません。")
        print_stats(out, started)
        return 0
    out(f"消すバックアップ: {_total(found.targets)}")
    for f in found.targets:
        out(f"  {f.path.name}: {f.files} 件・{_mb(f.bytes)}")
    out()
    if mode == "list":
        out("※ 消すと元に戻せません（ごみ箱にも入りません）。restore も、捺印前・取り込み前の原本に戻すこともできなくなります。")
        out("※ list なので何も変更していません。消すときは cleanup-delete で実行してください。")
        print_stats(out, started)
        return 0

    deleted: list[Folder] = []
    failed: list[str] = []
    for f in found.targets:
        try:
            _delete(f.path, path.name)
            deleted.append(f)
        except OSError as e:
            failed.append(f"{f.path.name}: {type(e).__name__}: {e}")
    try:
        root.rmdir()  # 空になったときだけ消える
    except OSError:
        pass

    out(f"消しました: {_total(deleted)}")
    if failed:
        out(f"消せなかったフォルダ: {len(failed)} 件（中のファイルを開いていれば閉じて、もう一度実行してください）")
        for x in failed:
            out(f"  {x}")
    _clear_lost(records, root)
    unsaved = False
    try:
        summary, issues = refresh(records, cfg, delivery, [], confirmed, now_text())
        save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)
        out(f"管理表を更新しました: {path}")
    except (ManifestError, OSError) as e:
        unsaved = True
        out(f"管理表を更新できませんでした。管理表を閉じて report を実行してください: {e}")
    print_stats(out, started)
    out(f"ログ: {out.save(delivery.work_dir, 'cleanup-delete', timestamp())}")
    return 1 if failed or unsaved else 0
