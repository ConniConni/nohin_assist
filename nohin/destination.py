"""納品先のチェック。dest_root があれば、管理表を更新するコマンドのたびに同じ警告を出す。

納品コピーを始めるまでは、納品先のフォルダを読まない（洗い出しや捺印を、納品先の状態に左右されないようにする）。
納品先を読めないときは、止まらずに警告を出す。警告が残る間は「完了」にならない。

警告の文には日時・ハッシュ・件数など変わる値を入れない（「確認済」を引き継ぐため）。
"""

from __future__ import annotations

import os
from pathlib import Path

from .checks import MAX_PATH
from .config import Config, Delivery
from .fileops import TMP_SUFFIX, dest_parts, dest_path, norm_key, sha256_of
from .model import (LEVEL_INFO, LEVEL_WARN, ST_DONE, ST_NA, ST_NG, TARGET_AUTO, TARGET_CHECK, TARGET_EXCLUDE, TARGET_MANUAL,
                    Issue, Record)
from .redo import restamp_hint, stamp_redo_choice

WHOLE = "全体"


def _same(a: Path, b: Path, verify: bool) -> bool:
    if verify:
        return sha256_of(a) == sha256_of(b)
    return a.stat().st_size == b.stat().st_size


def _error_name(e: OSError) -> str:
    """警告に書く理由。変わる値は入れず、種類と、Windows なら WinError の番号だけにする。"""
    code = getattr(e, "winerror", None)
    return type(e).__name__ + (f"・WinError {code}" if code else "")


def _delivery_started(records: list[Record]) -> bool:
    """納品先を見る段階か。False のときは納品コピーが残っているので、見なくても「完了」にはならない。

    「やり直し」で「未」に戻した行は、ハッシュが残っているので分かる。
    """
    if any(r.st_copy in (ST_DONE, ST_NG) or r.copy_hash for r in records):
        return True
    return all(r.st_copy == ST_NA for r in records if r.target in (TARGET_AUTO, TARGET_MANUAL))


def check_destination(records: list[Record], cfg: Config, delivery: Delivery) -> list[Issue]:
    root = delivery.dest_root
    if root is None:
        return []
    issues: list[Issue] = []
    readable = _delivery_started(records)
    try:
        missing = readable and not root.is_dir()
    except OSError as e:
        readable = missing = False
        issues.append(Issue(LEVEL_WARN, WHOLE, "納品先の読取不可",
                            f"納品先のフォルダを読めないため、納品先を確かめていません（{_error_name(e)}）: {root}"))
    if missing:
        # まだ納品していなければ情報だけ。ただし納品コピーが済の行（dest_root を直した・フォルダを消したなど）と、
        # 納品先(相対)が不正な行は、下の行ごとの点検で警告する
        issues.append(Issue(LEVEL_INFO, WHOLE, "納品先のフォルダなし",
                            f"納品先のフォルダがまだありません（deliver の check・overwrite で作られます）: {root}"))
    verify = cfg.verify_hash_on_report
    known: set[str] = set()
    for r in records:
        if r.target == TARGET_EXCLUDE or r.planned:
            continue
        parts = dest_parts(r, delivery)
        if parts is None:
            issues.append(Issue(LEVEL_WARN, r.project, "納品先が不正",
                                f"納品先(相対)が案件「{r.project}」の納品先のフォルダ「{'/'.join(delivery.project(r.project).dest_prefix)}」"
                                f"の外を指しています（列を直すか、collect --new で作り直す）: {r.dest_rel}", (r.id,)))
            continue
        if parts:
            known.add(norm_key("/".join(parts)))
        issues += _check_row(r, delivery, verify, readable)
    if readable:
        issues += _check_strays(records, cfg, delivery, known)
    return issues


def _check_row(r: Record, delivery: Delivery, verify: bool, readable: bool) -> list[Issue]:
    dest = dest_path(delivery, r)
    if dest is None or r.target == TARGET_CHECK:
        return []
    ids = (r.id,)
    out: list[Issue] = []
    if len(str(dest)) >= MAX_PATH:
        out.append(Issue(LEVEL_WARN, r.project, "パス長",
                         f"納品先のパスが{MAX_PATH}文字以上です（{len(str(dest))}文字）: {r.dest_rel}", ids))
    if r.st_copy != ST_DONE or not readable:
        return out
    src = Path(r.src) if r.src else None
    try:
        if not dest.is_file():
            return out + [Issue(LEVEL_WARN, r.project, "納品先なし",
                                f"納品コピーが済ですが、納品先にファイルがありません: {r.dest_rel}", ids)]
        src_ok = src is not None and src.is_file()
        if r.target == TARGET_AUTO and r.copy_hash:
            if verify:
                # VBA で表示を整えた納品先は、整えたあとのハッシュ（納品先ハッシュ）と比べる
                if sha256_of(dest) != (r.dest_hash or r.copy_hash):
                    out.append(Issue(LEVEL_WARN, r.project, "納品先の内容違い",
                                     f"納品先のファイルが、納品コピーしたときと違います: {r.dest_rel}", ids))
                elif src_ok and sha256_of(src) != r.copy_hash:
                    how = (f"（{restamp_hint(r)}）" if stamp_redo_choice(r)
                           else "（overwrite で置き直してください）")
                    out.append(Issue(LEVEL_WARN, r.project, "納品後に原本が更新",
                                     f"納品コピーのあとに原本が変わっています{how}: {r.filename}", ids))
            elif src_ok and not r.dest_hash and not _same(src, dest, False):  # 整えた納品先は原本と大きさが違う
                out.append(Issue(LEVEL_WARN, r.project, "納品先の内容違い",
                                 f"納品先と原本のサイズが違います（ハッシュの照合は設定で止めています）: {r.dest_rel}", ids))
        elif r.target in (TARGET_AUTO, TARGET_MANUAL) and src_ok and not _same(src, dest, verify):
            # 手で置いた行（ハッシュの記録がない行を含む）は、原本と比べる
            out.append(Issue(LEVEL_WARN, r.project, "手動配置の内容違い",
                             f"納品先のファイルが元ファイルと違います: {r.filename}", ids))
    except OSError as e:
        out.append(Issue(LEVEL_WARN, r.project, "納品先の読取不可",
                         f"納品先か原本を読めません（{_error_name(e)}）: {r.dest_rel}", ids))
    return out


def _check_strays(records: list[Record], cfg: Config, delivery: Delivery, known: set[str]) -> list[Issue]:
    out: list[Issue] = []
    # 納品先(相対)が空の行（同じ名前のファイルが納品先にあれば案内する）
    # 納品先のフォルダ（dest_dir）ごとに1回だけ見る（複数のアイテムが同じフォルダに入ることがある）
    folders: dict[str, str] = {}
    for proj in delivery.projects:
        name = "/".join(proj.dest_prefix)
        folders.setdefault(norm_key(name), name)
    blank: dict[tuple[str, str], list[Record]] = {}
    for r in records:
        if r.target in (TARGET_AUTO, TARGET_MANUAL) and not r.dest_rel.strip() and not r.planned:
            folder = norm_key("/".join(delivery.project(r.project).dest_prefix))
            blank.setdefault((folder, norm_key(r.filename)), []).append(r)
    for key, folder in folders.items():
        base = delivery.dest_root.joinpath(*folder.split("/"))

        def unreadable(e: OSError, base: Path = base, folder: str = folder) -> None:
            where = Path(e.filename).relative_to(base).as_posix() if e.filename else "."
            rel = folder if where == "." else f"{folder}/{where}"
            out.append(Issue(LEVEL_WARN, folder, "納品先の読取不可",
                             f"納品先のフォルダを読めないため、管理表にないファイルを確かめていません（{_error_name(e)}）: {rel}"))

        try:
            if not base.is_dir():
                continue
        except OSError as e:
            unreadable(e)
            continue
        for dirpath, dirnames, filenames in os.walk(base, onerror=unreadable):
            dirnames[:] = sorted(d for d in dirnames if not cfg.layout.ignored(d))
            for fn in sorted(filenames):
                path = Path(dirpath) / fn
                rel = f"{folder}/{path.relative_to(base).as_posix()}"
                if fn.endswith(TMP_SUFFIX):
                    out.append(Issue(LEVEL_WARN, folder, "一時ファイルの残り",
                                     f"コピーの途中で止まったときの一時ファイルが残っています（消してください）: {rel}"))
                    continue
                if cfg.layout.ignored(fn) or norm_key(rel) in known:
                    continue
                rows = blank.get((key, norm_key(fn)), [])
                hint = "（同じ名前の行の納品先(相対)が空です）" if rows else ""
                out.append(Issue(LEVEL_WARN, folder, "管理表にないファイル",
                                 f"納品先にあるのに管理表にないファイルです: {rel}{hint}", tuple(r.id for r in rows)))
    return out
