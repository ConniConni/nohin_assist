"""まだファイルがない行（未着）を管理表に載せ、ファイルが置かれたら結び付ける。

未着の行は2種類ある（どちらも ID が「予定:」で始まる）。
- collect が作る行: 工程ごとにあるはずのドキュメント（config.toml の documents）と、
  レビュー記録表・チェックリスト（[[processes]] の review_sides の社内外の1回目。片方だけあるときはもう片方）。
- 管理表に手で足した行: ID を空のまま、案件と、ファイル名や工程・種別などを書いた行。

collect で新しく見つかったファイルは、まず未着の行に結び付け（その行が普通の行になる）、
結び付く行がなければ、これまでどおり末尾に足す。
結び付ける条件: 案件が同じで、未着の行に書いてある 工程・種別・文書名・社内外・回数・ファイル名 がすべて一致する
（空の列は見ない）。案件しか書いていない行には結び付けない。
"""

from __future__ import annotations

import unicodedata
from dataclasses import fields

from .classify import classify_name, set_flow, stamp_needs
from .config import Config, Delivery
from .model import (KIND_CL, KIND_DOC, KIND_OTHER, KIND_RV, LEVEL_WARN, PLANNED_PREFIX, STATUS_KEYS, TARGET_AUTO,
                    TARGET_EXCLUDE, TARGETS, Issue, Record)

MATCH_KEYS = ("process", "kind", "doc_name", "side", "round", "filename")
# 結び付けたときに、未着の行に人が書いた値を残す列（空なら見つかったファイルの値）
KEEP_KEYS = ("note", "handler", "approver")
CAT_PLANNED = "未着"


def _norm(v) -> str:
    return unicodedata.normalize("NFKC", str(v)).strip().lower() if v not in (None, "") else ""


def _matches(p: Record, r: Record) -> bool:
    if p.project != r.project:
        return False
    keys = [k for k in MATCH_KEYS if _norm(getattr(p, k))]
    return bool(keys) and all(_norm(getattr(p, k)) == _norm(getattr(r, k)) for k in keys)


def bind(records: list[Record], found: list[Record]) -> tuple[list[Record], list[Record]]:
    """found（新しく見つかったファイルの行）を、records の未着の行に結び付ける。

    戻り値: (結び付けた行, 結び付かずに残った found)。結び付けた行は records の中の行そのもの（上書きする）。
    """
    waiting = [p for p in records if p.planned]
    bound, rest = [], []
    for r in found:
        p = next((p for p in waiting if _matches(p, r)), None)
        if p is None:
            rest.append(r)
            continue
        waiting.remove(p)
        _merge(p, r)
        bound.append(p)
    return bound, rest


def _merge(p: Record, r: Record) -> None:
    keep = {k: getattr(p, k) for k in KEEP_KEYS if getattr(p, k)}
    target = p.target if p.target in TARGETS and p.target != TARGET_AUTO else None  # 人が除外・手動にした行
    for f in fields(Record):
        if f.name not in ("no", "extra", "sheet_row"):
            setattr(p, f.name, getattr(r, f.name))
    p.extra = r.extra
    for k, v in keep.items():
        setattr(p, k, v)
    if target:
        p.target = target


def complete(records: list[Record], cfg: Config) -> None:
    """手で足した未着の行の空欄を埋める。ファイル名があれば工程・種別などを名前から読み、対象・ステータスを入れる。"""
    for r in records:
        if not r.planned:
            continue
        if not r.target:
            r.target = TARGET_AUTO
        r.process = _process_code(r.process, cfg)
        if r.doc_name and not r.kind:  # 文書名だけ書いた行: 種別と工程を補う
            r.doc_name = r.doc_name.strip()
            rules = [d for d in cfg.documents if d.name == r.doc_name and (not r.process or d.process == r.process)]
            if len(rules) == 1:
                r.kind, r.process = KIND_DOC, r.process or rules[0].process
            elif r.doc_name in (cfg.review_record.kind, cfg.checklist.kind):
                r.kind = KIND_RV if r.doc_name == cfg.review_record.kind else KIND_CL
        if r.filename and not r.kind:
            info = classify_name(r.filename, cfg)
            if info.kind != KIND_OTHER:
                rr = cfg.review_record if info.kind == KIND_RV else cfg.checklist
                r.kind = info.kind
                r.doc_name = r.doc_name or (info.doc_rule.name if info.doc_rule else rr.kind)
                r.side = r.side or info.side
                r.round = r.round or info.round
                r.process = r.process or (info.name_code or "")
        if any(not getattr(r, k) for k in STATUS_KEYS):
            needs = stamp_needs(r.kind, r.doc_name, r.side, cfg)
            given = {k: getattr(r, k) for k in STATUS_KEYS + ("handler", "approver") if getattr(r, k)}
            set_flow(r, cfg, *(needs or (False, False)))
            for k, v in given.items():
                setattr(r, k, v)


def _process_code(value: str, cfg: Config) -> str:
    """工程の書き方のゆれをそろえる: 40（Excel が 040 を数値にしたもの）→ 040、040.設計（フォルダ名）→ 040。"""
    v = unicodedata.normalize("NFKC", value or "").strip()
    if not v or v in cfg.processes:
        return v
    if v.isdigit() and v.zfill(3) in cfg.processes:
        return v.zfill(3)
    by_folder = {unicodedata.normalize("NFKC", p.folder): p.code for p in cfg.processes.values()}
    return by_folder.get(v, v)


def expected(records: list[Record], cfg: Config, delivery: Delivery, now: str) -> list[Record]:
    """まだ管理表にない、あるはずのファイルの未着の行を作る。

    すでにある行（除外・未着を含む）があれば作らない。消しても次の collect でまた作られるので、
    納品しないものは「対象」を「除外」にする。
    """
    out: list[Record] = []
    for proj in delivery.projects:
        mine = [r for r in records if r.project == proj.name]
        codes = list(proj.processes) or sorted({r.process for r in mine if r.process in cfg.processes})
        for code in codes:
            here = [r for r in mine if r.process == code]
            for rule in cfg.documents_for(code):
                if not any(r.kind == KIND_DOC and r.doc_name == rule.name for r in here):
                    out.append(_new(proj.name, code, KIND_DOC, rule.name, "", None, cfg, now))
            have = {(r.kind, r.side, r.round) for r in here if r.kind in (KIND_RV, KIND_CL)}
            want: list[tuple[str, str, int]] = []
            for side in cfg.processes[code].review_sides:  # 記録表もチェックリストもない社内外は1回目をそろえて
                if not any(s == side for _, s, _ in have):
                    want += [(KIND_RV, side, 1), (KIND_CL, side, 1)]
            for kind, side, rnd in sorted(have, key=lambda x: (x[1], x[2] or 0, x[0])):  # 片方だけあるもの
                other = KIND_CL if kind == KIND_RV else KIND_RV
                if side and rnd and (other, side, rnd) not in have:
                    want.append((other, side, rnd))
            for kind, side, rnd in want:
                rr = cfg.review_record if kind == KIND_RV else cfg.checklist
                out.append(_new(proj.name, code, kind, rr.kind, side, rnd, cfg, now))
    return out


def _new(project: str, code: str, kind: str, doc_name: str, side: str, rnd: int | None, cfg: Config,
         now: str) -> Record:
    what = doc_name if kind == KIND_DOC else f"{kind}({side})({rnd}回目)"
    rec = Record(project=project, process=code, kind=kind, doc_name=doc_name, side=side, round=rnd,
                 id=f"{PLANNED_PREFIX}{project}/{code}/{what}", added_at=now)
    set_flow(rec, cfg, *(stamp_needs(kind, doc_name, side, cfg) or (False, False)))
    return rec


def describe(r: Record) -> str:
    parts = [f"工程 {r.process}" if r.process else "", r.doc_name if r.kind == KIND_DOC else r.kind,
             f"{r.side}" if r.side else "", f"{r.round}回目" if r.round else "", r.filename]
    return " ".join(p for p in parts if p)


def check_planned(records: list[Record]) -> list[Issue]:
    out = []
    files = [r for r in records if not r.planned]
    for r in records:
        if not r.planned or r.target == TARGET_EXCLUDE:
            continue
        if not any(_norm(getattr(r, k)) for k in MATCH_KEYS) or not r.project:
            out.append(Issue(LEVEL_WARN, r.project or "-", CAT_PLANNED,
                             f"No.{r.no} 手で足した行に、案件と、ファイル名か工程・種別などを書いてください"
                             "（書くまでファイルと結び付けません）", (r.id,)))
            continue
        # ファイルの行がすでにある（その行ができたあとに手で足した）なら、結び付けられないので消してもらう
        same = [f for f in files if r.filename and _matches(r, f)]
        if same:
            nos = "・".join(f"No.{f.no}" for f in same)
            out.append(Issue(LEVEL_WARN, r.project, CAT_PLANNED,
                             f"No.{r.no} {describe(r)} は、すでにファイルの行（{nos}）があります。"
                             "この行は消すか「除外」にしてください", (r.id,)))
            continue
        out.append(Issue(LEVEL_WARN, r.project, CAT_PLANNED, f"まだファイルがありません: {describe(r)}", (r.id,)))
    return out
