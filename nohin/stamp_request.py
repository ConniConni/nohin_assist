"""顧客に捺印を依頼するファイルの一覧（管理表の「捺印依頼」シート）を作る。

- 載せる行: 対象が自動・手動で、取引先捺印が要る（「不要」でない）行。未着の行（まだファイルがない）は載せない。
- パス: 顧客の Teams の四半期（[delivery] の quarter）のフォルダから書く。
  「Teams格納先(相対)」に四半期があればそこから、なければ teams_root の四半期のフォルダからつなぐ。
  四半期が見つからなければ「Teams格納先(相対)」のまま。
- 捺印: 取引先捺印が済なら「済」、それ以外（未・NG）は「未」。
- 案件（delivery.toml の順）→ 工程 → 種別 → 社内外 → 回数 → ファイル名 の順に並べる。
- 貼り付け用の一覧（メール・Teams にそのまま貼る）には「未」だけを載せる。
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from .model import KIND_DOC, ST_DONE, ST_NA, TARGET_AUTO, TARGET_MANUAL, Record, sort_key

MARK_DONE, MARK_TODO = "済", "未"


@dataclass
class RequestRow:
    project: str
    process: str
    kind: str      # 表示用の種別（ドキュメントは文書名）
    path: str      # 四半期のフォルダからのパス（\ 区切り）
    mark: str      # 済 / 未


@dataclass
class StampRequest:
    rows: list[RequestRow]
    text: list[str]   # 貼り付け用の一覧（1行ずつ）


def _split(path: str) -> list[str]:
    return [p for p in re.split(r"[\\/]", path) if p]


def request_path(rec: Record, delivery) -> str:
    rel = _split(rec.teams_rel)
    q = delivery.quarter
    if q and q in rel:
        return "\\".join(rel[rel.index(q):])
    root = _split(str(delivery.teams_root)) if delivery.teams_root else []
    if q and q in root:
        i = len(root) - 1 - root[::-1].index(q)
        return "\\".join(root[i:] + rel)
    return "\\".join(rel)


def build(records: list[Record], cfg, delivery) -> StampRequest:
    order = {p.name: i for i, p in enumerate(delivery.projects)}
    targets = [r for r in records
               if r.target in (TARGET_AUTO, TARGET_MANUAL) and not r.planned and r.st_partner != ST_NA]
    targets.sort(key=sort_key(order))
    rows = [RequestRow(r.project, r.process, r.doc_name if r.kind == KIND_DOC else r.kind,
                       request_path(r, delivery), MARK_DONE if r.st_partner == ST_DONE else MARK_TODO)
            for r in targets]

    text: list[str] = []
    project = process = None
    for row in rows:
        if row.mark != MARK_TODO:
            continue
        if row.project != project:
            if text:
                text.append("")
            text.append(f"【{row.project}】")
            project, process = row.project, None
        if row.process != process:
            proc = cfg.processes.get(row.process)
            text.append(f"＜{proc.folder if proc else row.process}＞")
            process = row.process
        text.append(row.path)
    return StampRequest(rows, text)
