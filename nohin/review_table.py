"""レビュー記録表の中身を読み取り専用で調べる。

様式（レビュー記録表 FM）の前提:
- 読むのは「レビュー記録」シート（設定の sheet_names）。説明や FMT のシートは見ない。
- 指摘の表の見出しは2段（例: 18行目に「指摘事項」「処置」「結果」、19行目に「変更承認」「完了日」「確認者」）。
  見出しの文字で探すので、上部の行が増えて表がずれても追従できる。
- 行ごとの捺印は2か所。変更承認は指摘日の日付、確認者は完了日の日付で押す。
  どちらも、その欄より左の列がすべて記入済み（「-」を含む）なら押せる。欄に「-」があればその印は不要。
- 承認欄: 見出しより上で「R責任者」のラベルを探し、その直下のセルを承認印の枠とする。
  押せるのは、すべての指摘が完了したとき。日付は最も遅い完了日（完了日がすべて「-」なら実施日）。
- 完了日が「-」「ー」など（not_required_marks）の行（質問など、修正のない指摘）は、左の列がすべて記入済みなら
  完了と数える。その行の確認者の印は不要。
  指摘がない記録表は、見出しより上の「実施日」などのラベル（review_date_labels）の右のセルの日付で押す。
- 指摘事項の欄が「指摘事項なし」など（no_finding_marks）や「-」「ー」など（not_required_marks）の行は指摘として数えない。
- 画像・図形: xlsx の描画 XML から一覧を取り出す（前半は inspect での表示のみ）。

ファイルは保存しない。openpyxl はセルの値と結合セルの取得だけに使う。
"""

from __future__ import annotations

import posixpath
import re
import unicodedata
import warnings
import zipfile
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from .config import ReviewTableConfig
from .dates import parse_date, parse_leading_date

# 行の分類
ROW_FINDING = "指摘"
ROW_NO_FINDING_MARK = "指摘なしの印"
ROW_STRAY = "指摘欄が空の行に記入"

READABLE_EXTS = (".xlsx", ".xlsm")

# 見出しで探す列: (役割, 設定のキー)。すべてそろう行を見出しとみなす
ROLES = (("finding", "finding_labels"), ("finding_date", "finding_date_labels"),
         ("change_stamp", "change_stamp_labels"), ("done_date", "done_date_labels"),
         ("confirm_stamp", "confirm_stamp_labels"))

CellRange = tuple[int, int, int, int]  # (min_row, min_col, max_row, max_col) 1 始まり


def norm(value) -> str:
    """比較用の文字列: NFKC 正規化して空白・改行を除く。"""
    if value is None:
        return ""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(value)))


def range_label(rng: CellRange | None) -> str:
    if not rng:
        return ""
    r1, c1, r2, c2 = rng
    a = f"{get_column_letter(c1)}{r1}"
    return a if (r1, c1) == (r2, c2) else f"{a}:{get_column_letter(c2)}{r2}"


@dataclass
class StampSlot:
    """行ごとの捺印欄1つ（変更承認・確認者）。"""
    label: str
    mark: str = ""                       # 欄の文字（「-」なら不要）
    range: CellRange | None = None       # 押印セルの範囲（結合を考慮）
    required: bool = True
    missing: list[str] = field(default_factory=list)  # この欄より左で空の列（見出しの文字）
    date_na: bool = False                # 日付の欄が「-」など（確認者なら、完了日のない完了）
    date_label: str = ""
    date_raw: str = ""
    date: date | None = None

    @property
    def ready(self) -> bool:
        """押す欄で、左の列がすべて記入済み。"""
        return self.required and not self.missing

    @property
    def ok(self) -> bool:
        """押せる、または押さなくてよい。"""
        return not self.required or not self.missing

    @property
    def bad_date(self) -> bool:
        """押す欄なのに、日付の欄に日付として読めない文字が入っている。"""
        return self.required and bool(self.date_raw.strip()) and self.date is None


@dataclass
class TableRow:
    sheet: str
    row: int
    kind: str
    no: str = ""
    finding: str = ""
    change: StampSlot | None = None     # 変更承認
    confirm: StampSlot | None = None    # 確認者

    @property
    def label(self) -> str:
        return f"No.{self.no}" if self.no else f"{self.row}行目"

    @property
    def done(self) -> bool:
        """完了日が日付として入っている。または完了日が「-」などで、左の列がすべて記入済み（質問など）。"""
        if self.confirm is None:
            return False
        return self.confirm.date is not None or self.closed_without_date

    @property
    def closed_without_date(self) -> bool:
        """完了日が「-」などで、左の列がすべて記入済み（修正のない指摘。確認者の印は不要）。"""
        return self.confirm is not None and self.confirm.date_na and not self.confirm.missing


@dataclass
class ReviewTableResult:
    path: Path
    error: str = ""                     # 読めなかった理由（空なら読めた）
    sheet: str = ""
    header_row: int | None = None
    data_start: int | None = None
    columns: dict[str, int] = field(default_factory=dict)          # 役割 → 列番号
    headers: list[tuple[int, str]] = field(default_factory=list)   # 見出しの列（下の段）: (列番号, 文字)
    approvals: list[tuple[CellRange, CellRange]] = field(default_factory=list)  # (ラベル, 枠)
    approval_texts: list[str] = field(default_factory=list)  # 承認印の枠の左上のセルの文字（approvals と同じ順）
    review_dates: list[tuple[CellRange, str, date | None]] = field(default_factory=list)  # 実施日: (ラベル, 文字, 日付)
    rows: list[TableRow] = field(default_factory=list)
    sheets: list[str] = field(default_factory=list)

    @property
    def readable(self) -> bool:
        return not self.error

    @property
    def has_table(self) -> bool:
        return self.header_row is not None

    @property
    def findings(self) -> list[TableRow]:
        return [r for r in self.rows if r.kind == ROW_FINDING]

    @property
    def strays(self) -> list[TableRow]:
        return [r for r in self.rows if r.kind == ROW_STRAY]

    @property
    def latest_date(self) -> date | None:
        ds = [r.confirm.date for r in self.findings if r.confirm and r.confirm.date]
        return max(ds) if ds else None

    @property
    def action_done(self) -> bool:
        """すべての指摘が完了した（完了日がある、または完了日が「-」などで左の列が埋まっている）。"""
        return all(r.done for r in self.findings)

    @property
    def review_date(self) -> date | None:
        """レビューの実施日。ラベルが複数あって日付が食い違うときは None。"""
        ds = {d for _, _, d in self.review_dates if d}
        return ds.pop() if len(ds) == 1 else None

    @property
    def review_date_problem(self) -> str:
        """実施日が決まらない理由（決まれば空）。"""
        if self.review_date:
            return ""
        if not self.review_dates:
            return "実施日のラベルが見つからない"
        ds = {d for _, _, d in self.review_dates if d}
        if len(ds) > 1:
            return "実施日が複数あり、日付が食い違う"
        raws = "・".join(f"「{raw}」" for _, raw, _ in self.review_dates if raw)
        return f"実施日の{raws}を日付として読めない" if raws else "実施日が空"

    @property
    def approval_date_source(self) -> str:
        if self.findings and not (self.action_done and self.latest_date is None):
            return "最も遅い完了日"
        return "実施日"  # 指摘なし、または指摘がすべて完了日「-」など

    @property
    def approval_date(self) -> date | None:
        """承認欄（R責任者）に押す日付。指摘があればすべて完了したときの最も遅い完了日、指摘がなければ実施日。

        指摘がすべて完了日「-」など（質問だけの記録表）なら実施日。
        指摘がなくても、指摘事項が空の行に記入がある（指摘の書き漏れかもしれない）ときは決めない。
        """
        if self.findings:
            if not self.action_done:
                return None
            return self.latest_date or self.review_date
        if self.strays:
            return None
        return self.review_date

    def bad_dates(self) -> list[tuple[TableRow, StampSlot]]:
        """押す欄なのに、日付が読めない行。"""
        return [(r, s) for r in self.findings for s in (r.change, r.confirm) if s and s.bad_date]


class _Merged:
    def __init__(self, ws):
        self.ranges = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]

    def of(self, row: int, col: int) -> CellRange:
        for r1, c1, r2, c2 in self.ranges:
            if r1 <= row <= r2 and c1 <= col <= c2:
                return (r1, c1, r2, c2)
        return (row, col, row, col)


@dataclass
class _Header:
    top: int
    bottom: int
    columns: dict[str, int]
    leaves: list[tuple[int, str]]  # 一番下の段の見出し（データの列）


def _find_header(head: list[tuple], merged: _Merged, cfg: ReviewTableConfig) -> _Header | None:
    """2段までの見出しを探す。上の段だけ・下の段だけの見出しは、結合セルで判断する。"""
    labels = {role: {norm(x) for x in getattr(cfg, key)} for role, key in ROLES}
    no_labels = {norm(x) for x in cfg.no_labels}
    for i in range(1, len(head) + 1):
        cells = [(r, c, norm(v)) for r in (i, i + 1) if r <= len(head)
                 for c, v in enumerate(head[r - 1], start=1) if v is not None and norm(v)]
        found = {}
        for role, texts in labels.items():
            hit = next(((r, c) for r, c, t in cells if t in texts), None)
            if hit is None:
                break
            found[role] = hit
        else:
            top = min(r for r, _ in found.values())
            bottom = max(merged.of(r, c)[2] for r, c in found.values())
            # 見出しの段 = top〜bottom（1段の見出しなら次の行のデータは含めない）
            heads = [(r, c, t, merged.of(r, c)) for r, c, t in cells
                     if top <= r <= bottom and merged.of(r, c)[:2] == (r, c)]

            def has_sub(rng):  # 下の段に、この見出しの列の範囲に入る見出しがある（「処置」「結果」など）
                return any(r2 > rng[2] and rng[1] <= c2 <= rng[3] for r2, c2, _, _ in heads)

            # データの列 = 下に別の見出しがない見出し（上の段だけで結合していなくてもよい）
            leaves = sorted((c, t) for _, c, t, rng in heads if not has_sub(rng))
            have = {c for c, _ in leaves}
            leaves += [(c, t) for r, c, t in cells if (r, c) in found.values() and c not in have]
            leaves.sort()
            columns = {role: c for role, (_, c) in found.items()}
            no = next((c for c, t in leaves if t in no_labels), None)
            if no is not None:
                columns["no"] = no
            return _Header(top, bottom, columns, leaves)
    return None


def _pick_sheets(wb, cfg: ReviewTableConfig) -> list:
    sheets = [ws for ws in wb.worksheets if hasattr(ws, "iter_rows") and hasattr(ws, "merged_cells")]
    names = {norm(n) for n in cfg.sheet_names}
    chosen = [ws for ws in sheets if norm(ws.title) in names]
    return chosen or sheets  # 名前の合うシートがなければ全シート（先頭から）


def read_review_table(path: str | Path, cfg: ReviewTableConfig) -> ReviewTableResult:
    path = Path(path)
    res = ReviewTableResult(path=path)
    if path.suffix.lower() not in READABLE_EXTS:
        res.error = f"{path.suffix or '拡張子なし'} は読み取れません（.xlsx / .xlsm のみ）"
        return res
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = load_workbook(path, data_only=True)
    except Exception as e:  # 壊れたファイル・パスワード付きなど
        res.error = f"開けません（壊れている・パスワード付き・Excel 以外の可能性）: {type(e).__name__}"
        return res

    try:
        res.sheets = list(wb.sheetnames)
        for ws in _pick_sheets(wb, cfg):
            head = list(ws.iter_rows(min_row=1, max_row=cfg.header_search_rows, values_only=True))
            merged = _Merged(ws)
            hdr = _find_header(head, merged, cfg)
            if not hdr:
                continue
            res.sheet = ws.title
            res.header_row, res.columns, res.headers = hdr.top, hdr.columns, hdr.leaves
            res.data_start = hdr.bottom + 1
            res.rows = _read_rows(ws, merged, res.data_start, hdr, cfg)
            res.approvals = _find_approvals(head[:hdr.top - 1], merged, cfg)
            res.approval_texts = [_text_at(head, box[0], box[1]) for _, box in res.approvals]
            res.review_dates = _find_review_dates(head[:hdr.top - 1], merged, cfg)
            break
    finally:
        wb.close()
    return res


def _read_rows(ws, merged: _Merged, start: int, hdr: _Header, cfg: ReviewTableConfig) -> list[TableRow]:
    na = {norm(x) for x in cfg.not_required_marks}
    no_finding = {norm(x) for x in cfg.no_finding_marks}
    optional = {norm(x) for x in cfg.optional_labels}
    cols = hdr.columns
    names = dict(hdr.leaves)
    stamps = (cols["change_stamp"], cols["confirm_stamp"])
    # 記入を確かめる列: 見出しのある列のうち、No. と捺印欄を除いたもの
    content = [(c, t) for c, t in hdr.leaves if c not in stamps and c != cols.get("no")]
    max_col = max(c for c, _ in hdr.leaves)
    out: list[TableRow] = []
    blank = 0

    for r, values in enumerate(ws.iter_rows(min_row=start, max_col=max_col, values_only=True), start=start):
        def at(c):
            return values[c - 1] if c - 1 < len(values) else None

        text = {c: norm(at(c)) for c, _ in content}
        marks = [norm(at(c)) for c in stamps]
        if not any(text.values()) and all(m in ("", *na) for m in marks):
            blank += 1
            if blank >= cfg.blank_stop_rows:
                break
            continue
        blank = 0

        finding = text[cols["finding"]]
        if finding in no_finding or finding in na:
            kind = ROW_NO_FINDING_MARK
        elif not finding:
            kind = ROW_STRAY
        else:
            kind = ROW_FINDING

        def slot(stamp_col: int, mark: str, date_col: int, na_date_skips: bool) -> StampSlot:
            raw = at(date_col)
            date_na = norm(raw) in na
            return StampSlot(
                label=names[stamp_col], mark=mark, range=merged.of(r, stamp_col),
                required=mark not in na and not (na_date_skips and date_na),
                missing=[t for c, t in content if c < stamp_col and t not in optional and not text[c]],
                date_label=names.get(date_col, ""), date_raw="" if raw is None else str(raw), date=parse_date(raw),
                date_na=date_na)

        no_val = at(cols["no"]) if "no" in cols else None
        out.append(TableRow(
            sheet=ws.title, row=r, kind=kind,
            no=norm(no_val) if no_val is not None else "",
            finding=finding,
            change=slot(cols["change_stamp"], marks[0], cols["finding_date"], na_date_skips=False),
            # 完了日が「-」など（質問など、修正のない指摘）なら確認者の印は不要
            confirm=slot(cols["confirm_stamp"], marks[1], cols["done_date"], na_date_skips=True),
        ))
    return out


def _text_at(rows: list[tuple], row: int, col: int) -> str:
    if row - 1 < len(rows) and col - 1 < len(rows[row - 1]):
        return norm(rows[row - 1][col - 1])
    return ""


def _find_approvals(rows: list[tuple], merged: _Merged, cfg: ReviewTableConfig) -> list[tuple[CellRange, CellRange]]:
    labels = {norm(x) for x in cfg.approval_labels}
    found = []
    for r, values in enumerate(rows, start=1):
        for c, v in enumerate(values, start=1):
            if v is not None and norm(v) in labels:
                lab = merged.of(r, c)
                if lab[:2] != (r, c):
                    continue  # 結合セルの左上以外は飛ばす
                box = merged.of(lab[2] + 1, lab[1])
                found.append((lab, box))
    return found


def _find_review_dates(rows: list[tuple], merged: _Merged, cfg: ReviewTableConfig
                       ) -> list[tuple[CellRange, str, date | None]]:
    """実施日のラベルを探し、すぐ右のセル（空ならラベルのすぐ下のセル）の値を読む。結合セルは左上の値。"""
    labels = {norm(x) for x in cfg.review_date_labels}
    found = []

    def raw_at(r, c):
        return rows[r - 1][c - 1] if r - 1 < len(rows) and c - 1 < len(rows[r - 1]) else None

    for r, values in enumerate(rows, start=1):
        for c, v in enumerate(values, start=1):
            if v is None or norm(v) not in labels:
                continue
            lab = merged.of(r, c)
            if lab[:2] != (r, c):
                continue
            right = merged.of(lab[0], lab[3] + 1)
            value = raw_at(right[0], right[1])
            if not norm(value):
                below = merged.of(lab[2] + 1, lab[1])
                value = raw_at(below[0], below[1])
            raw = "" if value is None else str(value)
            found.append((lab, raw, parse_leading_date(value)))
    return found


# ---------------------------------------------------------------- 画像・図形の一覧（inspect 用）

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
ANCHORS = ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")
OBJECT_KINDS = {"pic": "画像", "sp": "図形", "grpSp": "グループ", "graphicFrame": "グラフ等", "cxnSp": "線"}


@dataclass
class DrawingObject:
    sheet: str
    kind: str
    name: str
    anchor: str
    from_cell: tuple[int, int] | None  # (row, col) 1 始まり
    to_cell: tuple[int, int] | None

    def cells(self) -> str:
        def lab(rc):
            return f"{get_column_letter(rc[1])}{rc[0]}" if rc else "?"
        if self.from_cell is None:
            return "（セルに固定されていない）"
        return lab(self.from_cell) if not self.to_cell else f"{lab(self.from_cell)}〜{lab(self.to_cell)}"


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _rels(zf: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    base_dir, name = posixpath.split(part)
    rel_path = posixpath.join(base_dir, "_rels", name + ".rels")
    if rel_path not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read(rel_path))
    out = {}
    for rel in root:
        target = rel.get("Target", "")
        resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base_dir, target))
        out[rel.get("Id")] = (rel.get("Type", ""), resolved)
    return out


def _cell(el) -> tuple[int, int] | None:
    if el is None:
        return None
    vals = {_local(c.tag): c.text for c in el}
    try:
        return int(vals["row"]) + 1, int(vals["col"]) + 1
    except (KeyError, TypeError, ValueError):
        return None


def list_drawings(path: str | Path) -> list[DrawingObject]:
    """ファイル内の画像・図形を、シートごとにアンカーのセルと一緒に返す。"""
    out: list[DrawingObject] = []
    with zipfile.ZipFile(path) as zf:
        wb_rels = _rels(zf, "xl/workbook.xml")
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        for sh in wb.iter(f"{{{NS_MAIN}}}sheet"):
            rid = sh.get(f"{{{NS_REL}}}id")
            if rid not in wb_rels:
                continue
            sheet_part = wb_rels[rid][1]
            for typ, target in _rels(zf, sheet_part).values():
                if not typ.endswith("/drawing") or target not in zf.namelist():
                    continue
                root = ET.fromstring(zf.read(target))
                for anchor in root.iter():
                    aname = _local(anchor.tag)
                    if aname not in ANCHORS:
                        continue
                    obj = next((c for c in anchor if _local(c.tag) in OBJECT_KINDS), None)
                    kind = OBJECT_KINDS.get(_local(obj.tag), "不明") if obj is not None else "不明"
                    cnv = next((e for e in (obj.iter() if obj is not None else []) if _local(e.tag) == "cNvPr"), None)
                    frm = next((c for c in anchor if _local(c.tag) == "from"), None)
                    to = next((c for c in anchor if _local(c.tag) == "to"), None)
                    out.append(DrawingObject(sheet=sh.get("name", ""), kind=kind,
                                             name=cnv.get("name", "") if cnv is not None else "",
                                             anchor=aname, from_cell=_cell(frm), to_cell=_cell(to)))
    return out
