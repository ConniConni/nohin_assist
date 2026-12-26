"""ドキュメント本体の捺印欄を探す（読み取り専用）。stamp と inspect が使う。

セルの番地は決め打ちにしない。見出し・ラベルを探して、その下の結合セルを枠にする（config.toml の [doc_stamp]）。
見つからない・2つ以上見つかるときは推測せず、manual（手で押す理由）を返す。

- 設計書の「更新履歴」: 1つの版は、左に Ver／更新日付／更新者／更新シート のラベルと記入欄が縦に並び、
  右の1行目（Ver の行）に「担当」のラベル、その下の2行分が捺印欄。更新日付が入っている最後の版に、その日付で押す。
- 試験の仕様書・成績書の表紙: 「テスト仕様書」「テスト成績書」の見出しの下に「承認｜審査｜作成」のラベルが並び、
  ラベルの下が枠。日付は「変更履歴」シートの表の、「日付」の見出しのすぐ下のセル。枠の斜線はセルの罫線で見分ける。
"""

from __future__ import annotations

import warnings
from dataclasses import dataclass, field
import datetime as dt
from pathlib import Path

from openpyxl import load_workbook

from .config import DocStampConfig
from .dates import parse_date
from .review_table import READABLE_EXTS, CellRange, _Merged, norm

SIDE_SPEC = "仕様書側"
SIDE_REPORT = "成績書側"
ROLE_CREATE, ROLE_REVIEW, ROLE_APPROVE = "作成", "審査", "承認"
COVER_SEARCH_ROWS = 10   # 見出しの下でラベルを探す行数
HISTORY_BOX_ROWS = 2     # 設計書の捺印欄の行数（セルが結合されていないとき）


@dataclass
class Frame:
    role: str                  # 担当 / 作成 / 審査 / 承認
    label: CellRange
    box: CellRange
    text: str = ""             # 枠の中の文字（最初に見つかったもの）
    diagonal: bool = False     # 枠のセルに罫線の斜線がある


@dataclass
class Version:
    label: CellRange           # 「更新日付」のラベル
    raw: str                   # 日付の記入欄の文字
    date: dt.date | None
    stamp: Frame | None = None
    problem: str = ""          # 捺印欄が決まらない理由


@dataclass
class FormResult:
    path: Path
    readable: bool = False
    error: str = ""
    sheet: str = ""
    manual: str = ""           # 推測で押さないときの理由（手で押す）
    waiting: str = ""          # まだ押せない理由（日付がない など）


@dataclass
class HistoryResult(FormResult):
    versions: list[Version] = field(default_factory=list)
    target: Version | None = None   # 押す版（日付が入っている最後の版）

    @property
    def target_no(self) -> int:
        return self.versions.index(self.target) + 1 if self.target else 0


@dataclass
class CoverSide:
    side: str
    heading: CellRange
    frames: dict[str, Frame] = field(default_factory=dict)


@dataclass
class CoverResult(FormResult):
    sides: dict[str, CoverSide] = field(default_factory=dict)
    date_label: CellRange | None = None
    date_raw: str = ""
    date: dt.date | None = None


def _text(v) -> str:
    return "" if v is None else str(v).strip()


class _Sheet:
    """1シートの値と結合セル。行・列は 1 始まり。"""

    def __init__(self, ws):
        self.ws = ws
        self.rows = list(ws.iter_rows(values_only=True))
        self.merged = _Merged(ws)

    def value(self, row: int, col: int):
        if 1 <= row <= len(self.rows) and 1 <= col <= len(self.rows[row - 1]):
            return self.rows[row - 1][col - 1]
        return None

    def find(self, labels) -> list[CellRange]:
        """文字が labels のどれかと一致するセル（結合セルは左上だけ）の範囲。"""
        keys = {norm(x) for x in labels}
        out = []
        for r, values in enumerate(self.rows, start=1):
            for c, v in enumerate(values, start=1):
                if v is not None and norm(v) in keys:
                    rng = self.merged.of(r, c)
                    if rng[:2] == (r, c):
                        out.append(rng)
        return out

    def right_of(self, rng: CellRange) -> CellRange:
        return self.merged.of(rng[0], rng[3] + 1)

    def below(self, rng: CellRange) -> CellRange:
        return self.merged.of(rng[2] + 1, rng[1])

    def frame(self, role: str, label: CellRange, rows: int = 1) -> Frame:
        """ラベルの下の枠。結合セルならその範囲、1行しかなければラベルの幅で rows 行分。"""
        box = self.below(label)
        if box[0] == box[2]:
            box = (box[0], min(box[1], label[1]), box[0] + rows - 1, max(box[3], label[3]))
        texts = (_text(self.value(r, c)) for r in range(box[0], box[2] + 1) for c in range(box[1], box[3] + 1))
        return Frame(role=role, label=label, box=box, text=next((x for x in texts if x), ""),
                     diagonal=self.has_diagonal(box))

    def has_diagonal(self, box: CellRange) -> bool:
        for r in range(box[0], box[2] + 1):
            for c in range(box[1], box[3] + 1):
                b = self.ws.cell(r, c).border
                if b is not None and (b.diagonalUp or b.diagonalDown) and b.diagonal is not None \
                        and b.diagonal.style:
                    return True
        return False


def _open(path: Path, res: FormResult):
    if path.suffix.lower() not in READABLE_EXTS:
        res.error = f"{path.suffix or '拡張子なし'} は読み取れません（.xlsx / .xlsm のみ）"
        return None
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = load_workbook(path, data_only=True)
    except Exception as e:  # 壊れたファイル・パスワード付きなど
        res.error = f"開けません（壊れている・パスワード付き・Excel 以外の可能性）: {type(e).__name__}"
        return None
    res.readable = True
    return wb


def _sheets(wb) -> list:
    return [ws for ws in wb.worksheets if hasattr(ws, "iter_rows") and hasattr(ws, "merged_cells")]


# ---------------------------------------------------------------- 設計書の更新履歴

def read_history(path: str | Path, cfg: DocStampConfig) -> HistoryResult:
    path = Path(path)
    res = HistoryResult(path=path)
    wb = _open(path, res)
    if wb is None:
        return res
    try:
        names = {norm(x) for x in cfg.history_sheet_names}
        found = [ws for ws in _sheets(wb) if norm(ws.title) in names]
        if not found:
            res.manual = f"更新履歴のシートが見つからない（{'・'.join(cfg.history_sheet_names)}）"
            return res
        if len(found) > 1:
            res.manual = f"更新履歴のシートが2つ以上ある（{'・'.join(ws.title for ws in found)}）"
            return res
        sh = _Sheet(found[0])
        res.sheet = sh.ws.title
        _read_versions(sh, res, cfg)
    finally:
        wb.close()
    return res


def _read_versions(sh: _Sheet, res: HistoryResult, cfg: DocStampConfig) -> None:
    labels = sorted(sh.find(cfg.history_date_labels))
    if not labels:
        res.manual = f"更新履歴に「{'・'.join(cfg.history_date_labels)}」のラベルが見つからない"
        return
    stamp_labels = sh.find(cfg.history_stamp_labels)
    for i, lab in enumerate(labels):
        cell = sh.right_of(lab)
        raw = _text(sh.value(cell[0], cell[1]))
        v = Version(label=lab, raw=raw, date=parse_date(sh.value(cell[0], cell[1])) if raw else None)
        # 「担当」は版の1行目（Ver の行）にあり、更新日付より上。前の版の更新日付より下で探す
        own = [x for x in stamp_labels
               if (labels[i - 1][0] if i else 0) < x[0] <= lab[0] and x[1] > cell[3]]
        if not own:
            v.problem = f"更新日付の右上に「{'・'.join(cfg.history_stamp_labels)}」のラベルがない"
        elif len(own) > 1:
            v.problem = f"更新日付の右上に「{'・'.join(cfg.history_stamp_labels)}」のラベルが2つ以上ある"
        else:
            v.stamp = sh.frame("担当", own[0], rows=HISTORY_BOX_ROWS)
        res.versions.append(v)
    for v, nxt in zip(res.versions, res.versions[1:]):
        # 次の版の始まりは「担当」の行（なければ更新日付の行）
        if v.stamp and v.stamp.box[2] >= (nxt.stamp.label if nxt.stamp else nxt.label)[0]:
            v.problem = "担当の枠が次の版の行にかかっている"

    dated = [v for v in res.versions if v.date]
    if not dated:
        bad = [v for v in res.versions if v.raw]
        res.waiting = "更新日付が読めない" if bad else "更新日付が入っていない"
        return
    res.target = dated[-1]
    after = res.versions[res.versions.index(res.target) + 1:]
    unreadable = [v for v in after if v.raw]
    if unreadable:
        res.waiting = f"{res.versions.index(unreadable[0]) + 1} 番目の版の更新日付が読めない（「{unreadable[0].raw}」）"
    elif res.target.problem:
        res.manual = res.target.problem


# ---------------------------------------------------------------- 試験の表紙

def read_cover(path: str | Path, cfg: DocStampConfig) -> CoverResult:
    path = Path(path)
    res = CoverResult(path=path)
    wb = _open(path, res)
    if wb is None:
        return res
    try:
        sheets = [_Sheet(ws) for ws in _sheets(wb)]
        _read_cover(sheets, res, cfg)
        _read_created_date(sheets, res, cfg)
    finally:
        wb.close()
    return res


def _read_cover(sheets: list[_Sheet], res: CoverResult, cfg: DocStampConfig) -> None:
    hits = []
    for sh in sheets:
        spec, report = (_headings(sh, x, cfg) for x in (cfg.spec_headings, cfg.report_headings))
        if spec or report:
            hits.append((sh, spec, report))
    if not hits:
        res.manual = f"表紙の見出しが見つからない（{'・'.join(cfg.spec_headings + cfg.report_headings)}）"
        return
    # 同じ文字がほかのシートにもあるときは、見出しの下に作成などのラベルがあるシートだけにする
    hits = [h for h in hits if any(_role_labels(h[0], x, cfg)[0] for x in h[1] + h[2])] or hits
    if len(hits) > 1:
        res.manual = f"表紙の見出しが2つ以上のシートにある（{'・'.join(h[0].ws.title for h in hits)}）"
        return
    sh, spec, report = hits[0]
    res.sheet = sh.ws.title
    for side, found in ((SIDE_SPEC, spec), (SIDE_REPORT, report)):
        if len(found) != 1:
            what = "見つからない" if not found else "2つ以上ある"
            res.manual = f"表紙の{side}の見出しが{what}"
            return
        cs = CoverSide(side=side, heading=found[0])
        why = _read_side(sh, cs, cfg)
        if why:
            res.manual = why
            return
        res.sides[side] = cs


def _headings(sh: _Sheet, labels, cfg: DocStampConfig) -> list[CellRange]:
    """捺印欄の見出し。同じ文字がほかにもあるとき（文書名など）は、下に作成などのラベルがあるものだけにする。"""
    found = sh.find(labels)
    return [x for x in found if _role_labels(sh, x, cfg)[0]] or found


def _role_labels(sh: _Sheet, heading: CellRange, cfg: DocStampConfig) -> tuple[int, dict[str, list[CellRange]]]:
    """見出しの列の中で、見出しの下にある最初のラベルの行と、その行の 作成・審査・承認 のラベル。なければ行は 0。"""
    _, c1, bottom, c2 = heading
    roles = ((ROLE_CREATE, cfg.create_labels), (ROLE_REVIEW, cfg.review_labels), (ROLE_APPROVE, cfg.approve_labels))
    found = {role: [x for x in sh.find(labels) if c1 <= x[1] <= c2 and bottom < x[0] <= bottom + COVER_SEARCH_ROWS]
             for role, labels in roles if labels}
    row = min((x[0] for xs in found.values() for x in xs), default=0)
    return row, {role: [x for x in xs if x[0] == row] for role, xs in found.items()}


def _read_side(sh: _Sheet, cs: CoverSide, cfg: DocStampConfig) -> str:
    """見出しの列の中で、見出しの下の行から 作成・審査・承認 のラベルを探す。問題があれば理由を返す。"""
    row, found = _role_labels(sh, cs.heading, cfg)
    if not row:
        return f"{cs.side}の見出しの下に「{'・'.join(cfg.create_labels)}」などのラベルが見つからない"
    for role, here in found.items():
        if len(here) > 1:
            return f"{cs.side}の「{role}」のラベルが2つ以上ある"
        if here:
            if sh.below(here[0])[:2] == sh.below(here[0])[2:] and here[0][1] != here[0][3]:
                return f"{cs.side}の「{role}」のラベルの下のセルが結合されておらず、枠の範囲が決まらない"
            cs.frames[role] = sh.frame(role, here[0])
    if ROLE_CREATE not in cs.frames:
        return f"{cs.side}に「{'・'.join(cfg.create_labels)}」のラベルが見つからない"
    return ""


def _read_created_date(sheets: list[_Sheet], res: CoverResult, cfg: DocStampConfig) -> None:
    """「変更履歴」シートの表の、「日付」の見出しのすぐ下のセルを読む。"""
    names = {norm(x) for x in cfg.created_sheet_names}
    label = "・".join(cfg.created_date_labels)
    here = [sh for sh in sheets if norm(sh.ws.title) in names]
    found = [(sh, x) for sh in here for x in sh.find(cfg.created_date_labels)]
    if len(found) != 1:
        if not here:
            why = f"「{'・'.join(cfg.created_sheet_names)}」のシートが見つからない"
        else:
            why = f"変更履歴の「{label}」の見出しが{'2つ以上ある' if found else '見つからない'}"
        res.manual = res.manual or why
        return
    sh, lab = found[0]
    cell = sh.below(lab)
    res.date_label = lab
    res.date_raw = _text(sh.value(cell[0], cell[1]))
    res.date = parse_date(sh.value(cell[0], cell[1])) if res.date_raw else None
    if res.date is None:
        res.waiting = "変更履歴の日付が読めない" if res.date_raw else "変更履歴の日付が入っていない"
