"""コマンドライン入口。

    python -m nohin collect [-d delivery.toml] [-c config.toml] [--check-names] [--new]
    python -m nohin report  [-d delivery.toml] [-c config.toml]
    python -m nohin deliver [-d delivery.toml] [-c config.toml] [--mode list|check|overwrite]
    python -m nohin send    [-d delivery.toml] [-c config.toml] [--mode list|check|overwrite]
    python -m nohin pull    [-d delivery.toml] [-c config.toml] [--mode list|overwrite] [--allow-changed-src] [--allow-unstamped]
    python -m nohin restore [-d delivery.toml] [-c config.toml] No [No ...]
    python -m nohin stamp   [-d delivery.toml] [-c config.toml] [--mode list|overwrite]
    python -m nohin cleanup [-d delivery.toml] [-c config.toml] [--mode list|delete]
    python -m nohin inspect <レビュー記録表.xlsx>
    python -m nohin stamp-image [-c config.toml] [--dept 所属] [--date 2026-11-30] [--name 名前] [-o 印影.png]
"""

from __future__ import annotations

import argparse
import sys
import time
from datetime import datetime
from pathlib import Path

from openpyxl.utils import get_column_letter

from . import __version__
from .checks import check_all, sort_issues
from .classify import build_record, in_scope
from .dates import parse_date
from . import planned
from .config import ConfigError, find_config, find_config_for_inspect, load_config, load_delivery
from .deliver import MODES, run_deliver, run_restore
from .exchange import PULL_MODES, SEND_MODES, run_pull, run_send
from .fileops import STATS, reset_stats
from .manifest import ManifestError, backup_manifest, ensure_not_open, read_manifest, save_manifest
from .redo import apply_redo
from .model import KIND_DOC, LEVEL_INFO, Issue, Record, sort_key
from .refresh import refresh as _refresh
from .review_table import ROW_NO_FINDING_MARK, list_drawings, range_label, read_review_table
from .scan import scan_project

MAX_PRINT = 30


def _load(args):
    dpath = Path(args.delivery).resolve()
    cfg = load_config(find_config(dpath, args.config))
    return cfg, load_delivery(dpath, cfg)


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


def cmd_collect(args) -> int:
    started = time.monotonic()
    reset_stats()
    cfg, delivery = _load(args)
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    scanned_records: list[Record] = []
    scan_issues: list[Issue] = []
    for proj in delivery.projects:
        files, iss = scan_project(proj, cfg)
        scan_issues += iss
        own = "/".join(proj.own_teams_prefix) if delivery.own_teams_root else None
        dirs = ("/".join(proj.dest_prefix), "/".join(proj.teams_prefix), own)
        built = (build_record(proj.name, f.rel, str(f.path), cfg, now, *dirs) for f in files)
        scanned_records += [r for r in built if in_scope(r)]
    order = {p.name: i for i, p in enumerate(delivery.projects)}
    scanned_records.sort(key=sort_key(order))

    if args.check_names:
        return _print_check_names(scanned_records, scan_issues, cfg, delivery)

    path = delivery.manifest_path
    ensure_not_open(path)
    confirmed: dict[str, str] = {}
    if path.exists() and not args.new:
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

    summary, issues = _refresh(records, cfg, delivery, scan_issues, confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, reorder=True, request=summary.request)

    print(f"管理表を保存しました（案件・工程ごとに並べ直しました）: {path}")
    print("\n".join(summary.lines))
    _print_issues(issues)
    _print_stats(started)
    return 0


def _print_stats(started: float) -> None:
    if STATS.files:
        print(f"処理時間: {time.monotonic() - started:.1f} 秒（ハッシュを計算したファイル: {STATS.files} 件・"
              f"合計 {STATS.bytes / 1024 / 1024:.1f} MB）")


def _print_check_names(records: list[Record], scan_issues: list[Issue], cfg, delivery) -> int:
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


def cmd_report(args) -> int:
    started = time.monotonic()
    reset_stats()
    cfg, delivery = _load(args)
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    for line in apply_redo(path, records, delivery.work_dir):
        print(line)
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    summary, issues = _refresh(records, cfg, delivery, [], confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)
    print(f"管理表のサマリー・警告を更新しました: {path}")
    print("\n".join(summary.lines))
    _print_issues(issues)
    _print_stats(started)
    return 0


def cmd_deliver(args) -> int:
    cfg, delivery = _load(args)
    return run_deliver(cfg, delivery, args.mode)


def cmd_send(args) -> int:
    cfg, delivery = _load(args)
    return run_send(cfg, delivery, args.mode)


def cmd_pull(args) -> int:
    cfg, delivery = _load(args)
    return run_pull(cfg, delivery, args.mode, allow_changed_src=args.allow_changed_src,
                    allow_unstamped=args.allow_unstamped)


def cmd_restore(args) -> int:
    cfg, delivery = _load(args)
    return run_restore(cfg, delivery, args.nos)


def cmd_cleanup(args) -> int:
    from .cleanup import run_cleanup

    cfg, delivery = _load(args)
    return run_cleanup(cfg, delivery, args.mode)


def cmd_stamp(args) -> int:
    from .stamp import run_stamp

    cfg, delivery = _load(args)
    return run_stamp(cfg, delivery, args.mode)


def cmd_inspect(args) -> int:
    """レビュー記録表1つの読み取り結果を表示する（読み取り専用）。"""
    cfg = load_config(find_config_for_inspect(args.config))
    path = Path(args.file).resolve()
    if not path.exists():
        print(f"エラー: ファイルが見つかりません: {path}", file=sys.stderr)
        return 2
    rt = cfg.review_table
    res = read_review_table(path, rt)
    print(f"ファイル: {path}")
    print(f"設定: {cfg.path}")
    if not res.readable:
        print(f"読み取れません: {res.error}")
        return 1
    print(f"シート: {', '.join(res.sheets)}（読むシート: {'・'.join(rt.sheet_names)}）")
    if not res.has_table:
        print("指摘の表: 見つかりません")
        print(f"  探した見出し（2段まで）: 指摘事項={list(rt.finding_labels)} / 指摘日={list(rt.finding_date_labels)} / "
              f"変更承認={list(rt.change_stamp_labels)} / 完了日={list(rt.done_date_labels)} / "
              f"確認者={list(rt.confirm_stamp_labels)}")
    else:
        print(f"指摘の表: シート「{res.sheet}」の {res.header_row} 行目が見出し（データは {res.data_start} 行目から）")
        print("  列: " + "、".join(f"{t}={get_column_letter(c)}" for c, t in res.headers))
        if not res.approvals:
            print(f"承認欄: 見つかりません（見出し行より上に「{'・'.join(rt.approval_labels)}」がない）")
        for lab, box in res.approvals:
            print(f"承認欄: ラベル {range_label(lab)} → 承認印の枠 {range_label(box)}")
        print(f"行（{len(res.rows)} 件。空行は省略）:")
        for x in res.rows:
            print(f"  {x.row}行目 {x.label:<8} {x.kind}")
            if x.kind == ROW_NO_FINDING_MARK:
                continue
            for s in (x.change, x.confirm):
                print(f"      {s.label}（枠 {range_label(s.range)}）: {_slot_text(s)}")
        for lab, raw, d in res.review_dates:
            print(f"実施日: ラベル {range_label(lab)} →「{raw}」"
                  f"（{d.isoformat() if d else '日付として読めない'}）")
        appr = res.approval_date.isoformat() if res.approval_date else "まだ押せない"
        print(f"承認欄の日付（{res.approval_date_source}）: {appr}")
        print(f"処置: {'完了' if res.action_done else '未完了'}"
              f"（指摘 {len(res.findings)} 件、完了 {sum(1 for x in res.findings if x.done)} 件"
              f"（うち完了日なしで完了 {sum(1 for x in res.findings if x.closed_without_date)} 件））")
    _print_doc_forms(path, cfg)
    try:
        drawings = list_drawings(path)
    except Exception as e:  # 描画の解析に失敗しても、ほかの結果は表示する
        print(f"画像・図形: 読み取れません（{type(e).__name__}）")
        return 0
    print(f"画像・図形: {len(drawings)} 件")
    for d in drawings:
        print(f"  シート「{d.sheet}」 {d.kind} 「{d.name}」 {d.cells()}（{d.anchor}）")
    return 0


def _print_doc_forms(path: Path, cfg) -> None:
    """ドキュメント本体の捺印欄（設計書の変更履歴・試験の表紙）が見つかれば、探した結果を出す。"""
    from .doc_forms import read_cover, read_history

    ds = cfg.doc_stamp
    hist, cover = read_history(path, ds), read_cover(path, ds)
    if hist.readable and hist.sheet and (hist.versions or not cover.sides):  # 試験の変更履歴には版の表がない
        print(f"変更履歴（設計書）: シート「{hist.sheet}」、版 {len(hist.versions)} つ")
        for i, v in enumerate(hist.versions, start=1):
            box = f"{v.stamp.role} {range_label(v.stamp.label)} → 枠 {range_label(v.stamp.box)}" if v.stamp else "枠なし"
            mark = "  ← 押す版" if v is hist.target else ""
            when = v.date.isoformat() if v.date else (f"日付として読めない「{v.raw}」" if v.raw else "日付なし")
            print(f"  {i} 番目: 日付 {range_label(v.label)}（{when}） {box}"
                  f"{'（' + v.problem + '）' if v.problem else ''}{mark}")
        for why, what in ((hist.manual, "手で押す"), (hist.waiting, "まだ押せない")):
            if why:
                print(f"  {what}: {why}")
    if cover.readable and (cover.sides or cover.sheet or "見出しが見つからない" not in cover.manual):
        print(f"表紙（試験の仕様書・成績書）: シート「{cover.sheet}」")
        for side in cover.sides.values():
            print(f"  {side.side}: 見出し {range_label(side.heading)}")
            for role, fr in side.frames.items():
                state = "斜線あり" if fr.diagonal else ("文字あり「" + fr.text + "」" if fr.text else "空")
                print(f"    {role}: ラベル {range_label(fr.label)} → 枠 {range_label(fr.box)}（{state}）")
        if cover.date_label:
            when = cover.date.isoformat() if cover.date else f"日付として読めない「{cover.date_raw}」"
            print(f"  作成日: ラベル {range_label(cover.date_label)}（{when}）")
        for why, what in ((cover.manual, "手で押す"), (cover.waiting, "まだ押せない")):
            if why:
                print(f"  {what}: {why}")


def _slot_text(s) -> str:
    if not s.required:
        return f"不要（「{s.mark}」）" if s.mark else f"不要（{s.date_label}が「{s.date_raw}」）"
    if s.missing:
        return "まだ押せない（空の列: " + "・".join(s.missing) + "）"
    if s.date is None:
        return f"押せるが{s.date_label}が日付として読めない（「{s.date_raw}」）"
    return f"押せる（{s.date_label} {s.date.isoformat()}）"


def cmd_stamp_image(args) -> int:
    """印影の画像（PNG）を作る。中身を確かめるためのもので、Excel には貼らない。"""
    from .stamp_image import StampImageError, render

    cfg = load_config(find_config_for_inspect(args.config))
    si = cfg.stamp_image
    dept = cfg.department if args.dept is None else args.dept
    name = cfg.handler if args.name is None else args.name
    if not name.strip():
        print("エラー: 名前がありません。--name で指定するか、config.toml の [stamp] に handler を書いてください",
              file=sys.stderr)
        return 2
    if args.date:
        d = parse_date(args.date)
        if d is None:
            print(f"エラー: --date を日付として読めません: {args.date}（例: 2026-11-30）", file=sys.stderr)
            return 2
    else:
        d = datetime.now().date()
    date_text = d.strftime(si.date_format)
    out = Path(args.output or f"印影_{name.strip()}_{d.strftime('%Y%m%d')}.png").resolve()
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


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="nohin", description=f"納品サポートツール v{__version__}")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def common(p):
        p.add_argument("-d", "--delivery", default="delivery.toml", help="納品ごとの設定ファイル（既定: delivery.toml）")
        p.add_argument("-c", "--config", default=None, help="共通設定ファイル（既定: delivery.toml と同じ場所かツールのフォルダの config.toml）")

    p = sub.add_parser("collect", help="納品対象を洗い出して管理表を作成・追記する")
    common(p)
    p.add_argument("--check-names", action="store_true", help="判定結果を表示するだけ（管理表は作らない）")
    p.add_argument("--new", action="store_true", help="既存の管理表を退避して作り直す")
    p.set_defaults(func=cmd_collect)

    p = sub.add_parser("report", help="管理表を集計し、サマリーと警告を更新する")
    common(p)
    p.set_defaults(func=cmd_report)

    p = sub.add_parser("deliver", help="前の工程が済んだ行を納品先にコピーする（既定は一覧を出すだけ）")
    common(p)
    p.add_argument("--mode", choices=MODES, default="list",
                   help="list: 一覧のみ（既定）/ check: 同名で内容の違うファイルがあれば止める / overwrite: 退避してから上書き")
    p.set_defaults(func=cmd_deliver)

    p = sub.add_parser("send", help="取引先捺印が必要で前の工程が済んだ行を Teams に送る（既定は一覧を出すだけ）")
    common(p)
    p.add_argument("--mode", choices=SEND_MODES, default="list",
                   help="list: 一覧のみ（既定）/ check: 同名で内容の違うファイルがあれば止める / overwrite: 退避してから上書き")
    p.set_defaults(func=cmd_send)

    p = sub.add_parser("pull", help="取引先から Teams に返ってきたファイルを作業元に取り込む（既定は一覧を出すだけ）")
    common(p)
    p.add_argument("--mode", choices=PULL_MODES, default="list",
                   help="list: 一覧のみ（既定）/ overwrite: 原本を退避してから、返ってきたファイルで上書き")
    p.add_argument("--allow-changed-src", action="store_true",
                   help="送付後に原本が変わった行も取り込む（原本で直した分は返却ファイルで上書きされる。退避先には残る）")
    p.add_argument("--allow-unstamped", action="store_true",
                   help="取引先の印影が足りないレビュー記録表も取り込む（枠からずれて押してあるのを目で確かめたとき。取引先捺印は未のまま）")
    p.set_defaults(func=cmd_pull)

    p = sub.add_parser("restore", help="納品コピーで上書きした納品先のファイルを、バックアップから戻す")
    common(p)
    p.add_argument("nos", nargs="+", type=int, metavar="No", help="管理表の No（複数可）")
    p.set_defaults(func=cmd_restore)

    p = sub.add_parser("cleanup", help="納品が完了したあとに、_backup のバックアップを削除する（既定は一覧を出すだけ）")
    common(p)
    p.add_argument("--mode", choices=("list", "delete"), default="list",
                   help="list: 一覧のみ（既定）/ delete: 判定が「完了」のときだけ消す（元に戻せない）")
    p.set_defaults(func=cmd_cleanup)

    p = sub.add_parser("stamp", help="社内レビュー記録表の捺印欄に印影を貼る（既定は一覧を出すだけ）")
    common(p)
    p.add_argument("--mode", choices=("list", "overwrite"), default="list",
                   help="list: 一覧のみ（既定）/ overwrite: 原本を退避してから印影を貼る")
    p.set_defaults(func=cmd_stamp)

    p = sub.add_parser("inspect", help="レビュー記録表1つの読み取り結果を表示する（読み取り専用）")
    p.add_argument("file", help="レビュー記録表（.xlsx）")
    p.add_argument("-c", "--config", default=None, help="共通設定ファイル（既定: ツールのフォルダの config.toml、なければ config.example.toml）")
    p.set_defaults(func=cmd_inspect)

    p = sub.add_parser("stamp-image", help="印影の画像（PNG）を作る（Excel には貼らない。見た目の確認用）")
    p.add_argument("-c", "--config", default=None, help="共通設定ファイル（既定: ツールのフォルダの config.toml、なければ config.example.toml）")
    p.add_argument("--dept", default=None, help="所属（既定: config.toml の [stamp] department）")
    p.add_argument("--date", default=None, help="日付（例: 2026-11-30。既定: 今日）")
    p.add_argument("--name", default=None, help="名前（既定: config.toml の [stamp] handler）")
    p.add_argument("-o", "--output", default=None, help="書き出す PNG のパス（既定: 印影_<名前>_<日付>.png）")
    p.set_defaults(func=cmd_stamp_image)

    args = ap.parse_args(argv)
    try:
        return args.func(args)
    except (ConfigError, ManifestError) as e:
        print(f"エラー: {e}", file=sys.stderr)
        return 2
