"""客先 Teams のチェック。teams_root があれば collect・report などのたびに同じ警告を出す。

取り込んだあとで客先 Teams のファイルが変わった行を知らせる（Teams で直して押し直してもらった版を取り込み忘れない）。
警告の文には日時・ハッシュなど変わる値を入れない（「確認済」を引き継ぐため）。
"""

from __future__ import annotations

from pathlib import Path

from .config import RETURN_DIR, Delivery
from .fileops import sha256_of, teams_parts
from .model import LEVEL_WARN, REDO_PULL, REDO_SEND, ST_DONE, TARGET_AUTO, Issue, Record

CAT_TEAMS_UPDATED = "取り込み後に Teams が更新"


def returned_path(cfg, delivery: Delivery, parts: list[str]) -> Path:
    """取引先が返してくるファイルの場所（[exchange] return_mode による）。"""
    if cfg.exchange.return_mode == RETURN_DIR:
        return delivery.teams_root.joinpath(*parts[:-1], cfg.exchange.return_dir, parts[-1])
    return delivery.teams_root.joinpath(*parts)


def check_teams(records: list[Record], cfg, delivery: Delivery) -> list[Issue]:
    if delivery.teams_root is None or not delivery.teams_root.is_dir():
        return []
    verify = cfg.verify_hash_on_report
    out: list[Issue] = []
    for r in records:
        if (r.planned or r.target != TARGET_AUTO or r.st_send != ST_DONE or r.st_partner != ST_DONE
                or not r.pull_at.strip() or not r.src):
            continue
        parts = teams_parts(r, delivery)
        if not parts:
            continue
        teams, src = returned_path(cfg, delivery, parts), Path(r.src)
        try:
            if not teams.is_file() or not src.is_file():
                continue
            same = (sha256_of(teams) == sha256_of(src)) if verify else teams.stat().st_size == src.stat().st_size
        except OSError:
            continue
        if not same:
            out.append(Issue(LEVEL_WARN, r.project, CAT_TEAMS_UPDATED,
                             f"取り込んだあとで、客先 Teams のファイルが作業元と違っています（どちらが新しいかは更新日時で確かめる）。"
                             f"Teams で直して押し直してもらったなら、管理表の「やり直し」で「{REDO_PULL}」を選んで pull-overwrite。"
                             f"作業元を直したなら「{REDO_SEND}」を選んで送り直す: {r.filename}", (r.id,)))
    return out
