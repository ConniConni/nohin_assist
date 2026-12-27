"""① 管理表を作る・追記する（collect）と、管理表の集計（report）。

- collect: 作業元を走査して、管理表を作る。管理表があれば、新しく見つかったファイルの行だけを足す。
  check_names なら判定結果を表示するだけで、管理表は作らない。new なら今の管理表を退避して作り直す。
- report: 管理表を読み直し、サマリー・警告・捺印依頼のシートを更新する。
作業元のファイルは読むだけで、書き込まない。
"""

from __future__ import annotations

import time

from . import planned
from .checks import check_all, sort_issues
from .classify import build_record, in_scope
from .config import Delivery
from .fileops import STATS, reset_stats
from .manifest import backup_manifest, ensure_not_open, read_manifest, save_manifest
from .model import KIND_DOC, LEVEL_INFO, Issue, Record, sort_key
from .output import now_text, print_stats
from .redo import apply_redo
from .refresh import refresh
from .scan import scan_project

MAX_PRINT = 30


def run_collect(cfg, delivery: Delivery, check_names: bool = False, new: bool = False) -> int:
    """作業元を走査して、管理表を作る・追記する。check_names なら判定結果を表示するだけ。"""
    started = time.monotonic()
    reset_stats()
    now = now_text()
    scanned_records: list[Record] = []
    scan_issues: list[Issue] = []
    for proj in delivery.projects:
        files, iss = scan_project(proj, cfg)
        scan_issues += iss
        dirs = ("/".join(proj.dest_prefix), "/".join(proj.teams_prefix))
        built = (build_record(proj.name, f.rel, str(f.path), cfg, now, *dirs) for f in files)
        scanned_records += [r for r in built if in_scope(r)]
    order = {p.name: i for i, p in enumerate(delivery.projects)}
    scanned_records.sort(key=sort_key(order))

    if check_names:
        return _print_check_names(scanned_records, scan_issues, cfg, delivery)

    path = delivery.manifest_path
    ensure_not_open(path)
    confirmed: dict[str, str] = {}
    if path.exists() and not new:
        existing, confirmed = read_manifest(path)
        for line in apply_redo(path, existing, delivery.work_dir):
            print(line)
        known = {r.id for r in existing}
        found = [r for r in scanned_records if r.id not in known]
        bound, added = planned.bind(existing, found)
        records = existing + added
        bk = backup_manifest(path, delivery.work_dir, "collect")
        print(f"既存の管理表に追記します（新規 {len(found)} 件。うち未着の行に結び付けた {len(bound)} 件）。"
              f"更新前の管理表: {bk}")
        for r in bound:
            print(f"  未着 → 結び付けた: {r.project} {r.filename}")
    else:
        if path.exists():
            bk = backup_manifest(path, delivery.work_dir, "collect-new")
            path.unlink()
            print(f"管理表を作り直します。以前の管理表: {bk}")
        records = scanned_records
    planned.complete(records, cfg)
    new_planned = planned.expected(records, cfg, delivery, now)
    records += new_planned
    if new_planned:
        print(f"まだファイルがない行（未着）を {len(new_planned)} 件足しました（ファイルが置かれたら collect で結び付けます）")
    records.sort(key=sort_key(order))  # 案件・工程ごとに並べ直す（追記した行・未着の行・手で足した行も所定の位置へ）

    summary, issues = refresh(records, cfg, delivery, scan_issues, confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, reorder=True, request=summary.request)

    print(f"管理表を保存しました（案件・工程ごとに並べ直しました）: {path}")
    print("\n".join(summary.lines))
    _print_issues(issues)
    _print_stats(started)
    return 0


def _print_check_names(records: list[Record], scan_issues: list[Issue], cfg, delivery: Delivery) -> int:
    print("判定結果（管理表は作成・変更しません）")
    current = None
    for r in records:
        if r.project != current:
            current = r.project
            print(f"\n=== {current} ===")
        detail = r.doc_name if r.kind == KIND_DOC else (f"{r.side} {r.round}回目" if r.side else "")
        print(f"  {r.process}\t{r.kind}\t{detail}\t{r.target}\t{r.rel}")
    issues = sort_issues(scan_issues + check_all(records, cfg, delivery))
    print()
    print(f"警告など: {len(issues)} 件")
    _print_issues(issues)
    return 0


def run_report(cfg, delivery: Delivery) -> int:
    """管理表を読み直し、サマリーと警告を更新する。"""
    started = time.monotonic()
    reset_stats()
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    for line in apply_redo(path, records, delivery.work_dir):
        print(line)
    now = now_text()
    summary, issues = refresh(records, cfg, delivery, [], confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)
    print(f"管理表のサマリー・警告を更新しました: {path}")
    print("\n".join(summary.lines))
    _print_issues(issues)
    _print_stats(started)
    return 0


def _print_issues(issues: list[Issue]) -> None:
    shown = [i for i in issues if i.level != LEVEL_INFO and not i.confirmed]
    for i in shown[:MAX_PRINT]:
        print(f"  [{i.level}] {i.project} {i.category}: {i.message}")
    rest = len(shown) - MAX_PRINT
    if rest > 0:
        print(f"  …ほか {rest} 件（管理表の「警告」シートを参照）")
    info = sum(1 for i in issues if i.level == LEVEL_INFO)
    if info:
        print(f"  （情報 {info} 件は警告シートに記載）")


def _print_stats(started: float) -> None:
    if STATS.files:
        print_stats(print, started)
