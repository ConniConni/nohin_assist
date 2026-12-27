"""コマンドライン入口。コマンドの定義と呼び出しだけを置く（処理の本体は各ファイルの run_*）。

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
from pathlib import Path

from . import __version__
from .collect import run_collect, run_report
from .config import ConfigError, find_config, find_config_for_inspect, load_config, load_delivery
from .deliver import MODES, run_deliver, run_restore
from .exchange import PULL_MODES, SEND_MODES, run_pull, run_send
from .manifest import ManifestError
from .stamp import STAMP_MODES, run_stamp


def _load(args):
    dpath = Path(args.delivery).resolve()
    cfg = load_config(find_config(dpath, args.config))
    return cfg, load_delivery(dpath, cfg)


def cmd_collect(args) -> int:
    cfg, delivery = _load(args)
    return run_collect(cfg, delivery, check_names=args.check_names, new=args.new)


def cmd_report(args) -> int:
    cfg, delivery = _load(args)
    return run_report(cfg, delivery)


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
    cfg, delivery = _load(args)
    return run_stamp(cfg, delivery, args.mode)


def cmd_inspect(args) -> int:
    from .inspect_file import run_inspect

    cfg = load_config(find_config_for_inspect(args.config))
    return run_inspect(cfg, Path(args.file).resolve())


def cmd_stamp_image(args) -> int:
    from .stamp_image import run_stamp_image

    cfg = load_config(find_config_for_inspect(args.config))
    return run_stamp_image(cfg, dept=args.dept, date_arg=args.date, name=args.name, output=args.output)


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

    p = sub.add_parser("stamp", help="社内レビュー記録表・ドキュメントの捺印欄に印影を貼る（既定は一覧を出すだけ）")
    common(p)
    p.add_argument("--mode", choices=STAMP_MODES, default="list",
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
