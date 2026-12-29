"""管理表（xlsx）の作成・読み込み・更新。

- 管理表シートは、人が並べ替えや書式変更をしても壊れないよう、ID 列で行を探して値だけを書き換える。
- 見出しにない列（人が追加した列）には触らない。
- サマリー・警告シートは毎回作り直す。警告シートの「確認済」は引き継ぐ。
"""

from __future__ import annotations

import shutil
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .fileops import is_editing
from .model import (ATTR_TO_HEADER, COLUMNS, HEADER_HELP, HEADER_TO_ATTR, ISSUES_HELP, LEVEL_ERROR, LEVEL_WARN,
                    PLANNED_PREFIX, REDO_CHOICES, REQUEST_HELP, STATUS_KEYS, STATUSES, TARGETS, VERDICT_HELP, Issue, Record)
from .output import timestamp

SHEET_MAIN = "管理表"
SHEET_SUMMARY = "サマリー"
SHEET_ISSUES = "警告"
SHEET_REQUEST = "捺印依頼"
VALIDATION_ROWS = 5000
HELP_AUTHOR = "納品サポートツール"  # 見出しの説明（コメント）の作成者。人が付けたコメントと見分ける
# この列のどれかに書いてあれば、ID が空でも手で足した行として読む
HAND_HEADERS = ("案件", "工程", "種別", "文書名", "社内外", "回数", "ファイル名")
REQUIRED_HEADERS = ("ID", "ファイル名", "対象") + tuple(ATTR_TO_HEADER[k] for k in STATUS_KEYS)

FILL_HEADER = PatternFill("solid", fgColor="E7E6E6")
FILL_DONE = PatternFill("solid", fgColor="C6EFCE")
FILL_NG = PatternFill("solid", fgColor="FFC7CE")
FILL_CHECK = PatternFill("solid", fgColor="FFEB9C")
# 条件付き書式の塗りつぶし。Excel は条件付き書式の単色の塗りを bgColor から読む（fgColor だけだと色なしになる）。
# セルに直接塗る FILL_* は fgColor から読むので、条件付き書式には別に作ったこちらを使う。
CF_FILL_DONE = PatternFill("solid", fgColor="C6EFCE", bgColor="C6EFCE")
CF_FILL_NG = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE")
CF_FILL_CHECK = PatternFill("solid", fgColor="FFEB9C", bgColor="FFEB9C")
CF_FILL_MANUAL = PatternFill("solid", fgColor="BDD7EE", bgColor="BDD7EE")  # 手動（人が納品先に置く）: 水色
# 捺印依頼シートの行の塗り: 指摘展開が済（A〜F）はピンク、取引先捺印が済（A〜G）はグレー
FILL_SHARED = PatternFill("solid", fgColor="FCE4EC")
FILL_STAMPED = PatternFill("solid", fgColor="D9D9D9")
FONT_NA = Font(color="A6A6A6")
FONT_BOLD = Font(bold=True)


class ManifestError(Exception):
    """管理表を読み書きできない。"""


# ---------------------------------------------------------------- 排他・バックアップ

def ensure_not_open(path: Path) -> None:
    """Excel で開いているときにできる ~$ ファイルがあれば止める。"""
    if is_editing(path):
        raise ManifestError(f"管理表が Excel で開かれています。閉じてから再実行してください: {path}")
    if path.exists():
        try:
            with path.open("r+b"):
                pass
        except PermissionError as e:
            raise ManifestError(f"管理表に書き込めません（開いている可能性があります）: {path}") from e


def save_workbook(wb, path: Path) -> None:
    """一時ファイルに保存してから置き換える（途中で失敗しても、元の管理表は残る）。"""
    tmp = path.with_name(path.stem + ".tmp.xlsx")
    wb.save(tmp)
    tmp.replace(path)


def backup_manifest(path: Path, work_dir: Path, label: str) -> Path | None:
    if not path.exists():
        return None
    ts = timestamp()
    dest = work_dir / "_backup" / f"{ts}_{label}" / path.name
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, dest)
    return dest


# ---------------------------------------------------------------- 読み込み

def _cell_str(v) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _header_map(ws) -> dict[str, int]:
    hm = {}
    for cell in ws[1]:
        if cell.value is not None:
            hm[str(cell.value).strip()] = cell.column
    return hm


def read_manifest(path: Path) -> tuple[list[Record], dict[str, str]]:
    """管理表を読む。戻り値: (行の一覧, 警告キー → 確認済マーク)。"""
    if not path.exists():
        raise ManifestError(f"管理表がありません。先に collect を実行してください: {path}")
    try:
        wb = load_workbook(path)
    except Exception as e:  # 壊れたファイル・別形式
        raise ManifestError(f"管理表を開けません: {path} ({e})") from e
    if SHEET_MAIN not in wb.sheetnames:
        raise ManifestError(f"管理表に「{SHEET_MAIN}」シートがありません: {path}")
    ws = wb[SHEET_MAIN]
    hm = _header_map(ws)
    missing = [h for h in REQUIRED_HEADERS if h not in hm]
    if missing:
        raise ManifestError(f"管理表の見出しが足りません（列を消したり名前を変えたりしていませんか）: {missing}")

    records = []
    seen = set()
    hand_cols = [hm[h] for h in HAND_HEADERS if h in hm]
    # 手で足した行に振る ID が、すでにある ID（行を挿入してずれた前回の手入力の行など）と重ならないようにする
    taken = {_cell_str(ws.cell(row, hm["ID"]).value) for row in range(2, ws.max_row + 1)}
    for row in range(2, ws.max_row + 1):
        rid = _cell_str(ws.cell(row, hm["ID"]).value)
        if not rid:
            if not any(_cell_str(ws.cell(row, c).value) for c in hand_cols):
                continue
            rid = f"{PLANNED_PREFIX}手入力/{row}"  # 手で足した行。未着の行として扱い、保存のときにこの行へ ID を書く
            while rid in taken or rid in seen:
                rid += "+"
        if rid in seen:
            raise ManifestError(f"管理表の ID が重複しています（行をコピーしていませんか）: {rid}")
        seen.add(rid)
        rec = Record()
        for header, col in hm.items():
            attr = HEADER_TO_ATTR.get(header)
            if not attr:
                continue
            v = _cell_str(ws.cell(row, col).value)
            if attr in ("no", "round"):
                setattr(rec, attr, int(v) if v.isdigit() else None)
            else:
                setattr(rec, attr, v)
        rec.id, rec.sheet_row = rid, row
        _restore_filename(rec)
        records.append(rec)

    confirmed = {}
    if SHEET_ISSUES in wb.sheetnames:
        wi = wb[SHEET_ISSUES]
        ih = _header_map(wi)
        if "キー" in ih and "確認済" in ih:
            for row in range(2, wi.max_row + 1):
                k = _cell_str(wi.cell(row, ih["キー"]).value)
                c = _cell_str(wi.cell(row, ih["確認済"]).value)
                if k and c:
                    confirmed[k] = c
    return records, confirmed


def _restore_filename(rec: Record) -> None:
    """ファイルのある行の「ファイル名」は ID（案件/置き場所/ファイル名）の末尾から決まる。

    管理表で手で直されていたら元に戻し、直されていた値を残す（checks が警告を出す）。
    ファイル名を直すときは作業元のフォルダで直す（管理表を直しても、元のファイルとの結び付きは変わらない）。
    """
    if rec.planned or "/" not in rec.id:
        return
    real = rec.id.rsplit("/", 1)[1]
    if rec.filename != real:
        rec.edited_filename = rec.filename
        rec.filename = real


# ---------------------------------------------------------------- 書き込み

def _new_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_MAIN
    for i, (attr, header, width, detail) in enumerate(COLUMNS, start=1):
        c = ws.cell(1, i, header)
        c.fill, c.font = FILL_HEADER, FONT_BOLD
        c.alignment = Alignment(vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = width
    last = get_column_letter(len(COLUMNS))
    filename_col = [a for a, *_ in COLUMNS].index("filename") + 1
    ws.freeze_panes = ws.cell(2, filename_col + 1)
    ws.auto_filter.ref = f"A1:{last}{VALIDATION_ROWS}"

    def col_of(attr):
        return get_column_letter([a for a, *_ in COLUMNS].index(attr) + 1)

    dv_target = DataValidation(type="list", formula1='"' + ",".join(TARGETS) + '"', allow_blank=False)
    dv_status = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=False)
    ws.add_data_validation(dv_target)
    ws.add_data_validation(dv_status)
    dv_target.add(f"{col_of('target')}2:{col_of('target')}{VALIDATION_ROWS}")
    st_range = f"{col_of(STATUS_KEYS[0])}2:{col_of(STATUS_KEYS[-1])}{VALIDATION_ROWS}"
    dv_status.add(st_range)
    _add_redo_validation(ws, [a for a, *_ in COLUMNS].index("redo") + 1)

    cf = ws.conditional_formatting
    cf.add(st_range, CellIsRule(operator="equal", formula=['"済"'], fill=CF_FILL_DONE))
    cf.add(st_range, CellIsRule(operator="equal", formula=['"NG"'], fill=CF_FILL_NG))
    cf.add(st_range, CellIsRule(operator="equal", formula=['"不要"'], font=FONT_NA))
    tg_range = f"{col_of('target')}2:{col_of('target')}{VALIDATION_ROWS}"
    cf.add(tg_range, CellIsRule(operator="equal", formula=['"要確認"'], fill=CF_FILL_CHECK))
    cf.add(tg_range, CellIsRule(operator="equal", formula=['"除外"'], font=FONT_NA))
    ws.column_dimensions[col_of("warning")].font = Font(color="C00000")

    detail_cols = [i for i, (_, _, _, d) in enumerate(COLUMNS, start=1) if d]
    if detail_cols:
        ws.column_dimensions.group(get_column_letter(detail_cols[0]), get_column_letter(detail_cols[-1]),
                                   hidden=True, outline_level=1)
    ws.sheet_properties.outlinePr.summaryRight = False
    return wb


def save_manifest(path: Path, records: list[Record], issues: list[Issue], summary_rows: list[list],
                  confirmed: dict[str, str] | None = None, *, reorder: bool = False, request=None) -> None:
    """管理表を保存する（なければ新規作成）。records の順に No を振り直す。

    reorder なら、管理表シートの行も records の順に並べ直す（collect）。行は丸ごと動かすので、人が足した列の値や
    セルの書式・コメントも一緒に動く。reorder でなければ行の位置は変えず、新しい行は末尾に足す。
    """
    ensure_not_open(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = load_workbook(path) if path.exists() else _new_workbook()
    ws = wb[SHEET_MAIN]
    _fix_cf_fills(ws)
    hm = _header_map(ws)
    _ensure_manual_fill(ws, hm)
    for attr, header, *_ in COLUMNS:  # 人が消した列（前の版の管理表になかった列）は末尾に足す
        if header not in hm:
            col = ws.max_column + 1
            ws.cell(1, col, header).font = FONT_BOLD
            hm[header] = col
            if attr == "redo":
                _add_redo_validation(ws, col)
    _set_header_help(ws, hm)

    id_col = hm["ID"]
    row_of = {}
    used = 1  # 何か書いてある最後の行（手で足した ID のない行も含める。その下に追記して上書きしない）
    cols = [hm[h] for _, h, *_ in COLUMNS if h in hm and h != "No"]
    for row in range(2, ws.max_row + 1):
        v = _cell_str(ws.cell(row, id_col).value)
        if v:
            row_of[v] = row
        if v or any(_cell_str(ws.cell(row, c).value) for c in cols):
            used = row
    next_row = used + 1
    if reorder:
        _reorder_rows(ws, records, row_of, used)

    for i, rec in enumerate(records, start=1):
        rec.no = i
        # 読んだ行に書き戻す（手で足した行の ID、未着の行に結び付けたファイルの ID はまだシートにない）
        row = rec.sheet_row or row_of.get(rec.id)
        if row is None:
            row, next_row = next_row, next_row + 1
        for attr, header, *_ in COLUMNS:
            v = getattr(rec, attr)
            ws.cell(row, hm[header], "" if v is None else v)

    _write_issues(wb, records, issues, confirmed or {})
    _write_summary(wb, summary_rows)
    if request is not None:
        _write_request(wb, request)
    wb.active = wb.sheetnames.index(SHEET_MAIN)
    save_workbook(wb, path)


def _reorder_rows(ws, records: list[Record], row_of: dict[str, int], used: int) -> None:
    """データ行（2行目〜used）を records の順に並べ直し、各 record の sheet_row を新しい行にする。

    records にない行（空でない行が残っていた場合）は、並べた行のあとに元の順で置く。空の行は詰める。
    新しい record（まだシートにない）の行は空の行にしておき、呼び出し元が値を書く。
    """
    width = ws.max_column
    snap = {}
    for row in range(2, used + 1):
        cells = [ws.cell(row, c) for c in range(1, width + 1)]
        snap[row] = ([(c.value, copy(c._style), copy(c.hyperlink) if c.hyperlink else None,
                       copy(c.comment) if c.comment else None) for c in cells],
                     ws.row_dimensions[row].height if row in ws.row_dimensions else None)
    order: list[int | None] = []
    claimed = set()
    for rec in records:
        src = rec.sheet_row or row_of.get(rec.id)
        if src in snap and src not in claimed:
            claimed.add(src)
            order.append(src)
        else:
            order.append(None)
    rest = [r for r in snap if r not in claimed and any(v[0] not in (None, "") for v in snap[r][0])]
    order += rest

    last = max(used, len(order) + 1)
    for i, src in enumerate(order, start=2):
        cells, height = snap[src] if src is not None else ([None] * width, None)
        for c in range(1, width + 1):
            cell = ws.cell(i, c)
            v = cells[c - 1]
            if v is None:
                cell.value, cell._style, cell.hyperlink, cell.comment = None, StyleArray(), None, None
            else:
                cell.value, cell._style, cell.hyperlink, cell.comment = v[0], copy(v[1]), v[2], v[3]
        ws.row_dimensions[i].height = height
    for i in range(len(order) + 2, last + 1):  # 詰めたあとに残る行を空にする
        for c in range(1, width + 1):
            cell = ws.cell(i, c)
            cell.value, cell._style, cell.hyperlink, cell.comment = None, StyleArray(), None, None
        ws.row_dimensions[i].height = None
    for i, rec in enumerate(records, start=2):
        rec.sheet_row = i


def _add_help(cell, text: str) -> None:
    """セルに、マウスを乗せると出る説明（コメント）を付ける。"""
    lines = sum(1 + len(line) // 25 for line in text.split("\n"))  # 幅 360 で1行に25文字ほど入る
    cell.comment = Comment(text, HELP_AUTHOR, width=360, height=20 * lines + 16)


def _set_header_help(ws, hm: dict[str, int]) -> None:
    """見出しに説明のコメントを付ける（前の版で作った管理表にも足す）。人が付けたコメントは残す。

    コメントの枠の大きさは読み込むと既定に戻るので、保存のたびに付け直す。
    """
    for attr, text in HEADER_HELP.items():
        cell = ws.cell(1, hm[ATTR_TO_HEADER[attr]])
        if cell.comment and cell.comment.author != HELP_AUTHOR:
            continue
        _add_help(cell, text)


def _add_redo_validation(ws, col: int) -> None:
    """「やり直し」列の入力規則（選んだ段階から後ろのステータスを未に戻す。nohin/redo.py）。"""
    dv = DataValidation(type="list", formula1='"' + ",".join(REDO_CHOICES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    letter = get_column_letter(col)
    dv.add(f"{letter}2:{letter}{VALIDATION_ROWS}")


def _fix_cf_fills(ws) -> None:
    """前の版で作った管理表の条件付き書式は、塗りの色が fgColor だけで Excel では色なしになる。bgColor を補う。"""
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            f = rule.dxf.fill if rule.dxf else None
            if (isinstance(f, PatternFill) and f.patternType == "solid" and f.fgColor is not None
                    and f.fgColor.type == "rgb" and f.fgColor.rgb != "00000000"
                    and (f.bgColor is None or (f.bgColor.type == "rgb" and f.bgColor.rgb == "00000000"))):
                rule.dxf.fill = PatternFill("solid", fgColor=f.fgColor, bgColor=f.fgColor)


def _ensure_manual_fill(ws, hm: dict[str, int]) -> None:
    """「対象」が「手動」のセルを水色にする条件付き書式を足す（前の版で作った管理表にもない場合は足す）。"""
    if "対象" not in hm:
        return
    formula = '"手動"'
    if any(r.formula and r.formula[0] == formula for cf in ws.conditional_formatting for r in cf.rules):
        return
    col = get_column_letter(hm["対象"])
    ws.conditional_formatting.add(f"{col}2:{col}{VALIDATION_ROWS}",
                                  CellIsRule(operator="equal", formula=[formula], fill=CF_FILL_MANUAL))


def _replace_sheet(wb, name: str, index: int):
    if name in wb.sheetnames:
        del wb[name]
    return wb.create_sheet(name, index)


def _write_issues(wb, records: list[Record], issues: list[Issue], confirmed: dict[str, str]) -> None:
    ws = _replace_sheet(wb, SHEET_ISSUES, len(wb.sheetnames))
    no_of = {r.id: r.no for r in records}
    headers = [("区分", 8), ("案件", 14), ("種類", 14), ("内容", 90), ("対象No", 12), ("確認済", 8), ("キー", 30)]
    for i, (h, w) in enumerate(headers, start=1):
        c = ws.cell(1, i, h)
        c.fill, c.font = FILL_HEADER, FONT_BOLD
        if h in ISSUES_HELP:
            _add_help(c, ISSUES_HELP[h])
        ws.column_dimensions[get_column_letter(i)].width = w
    for r, iss in enumerate(issues, start=2):
        nos = ", ".join(str(no_of[x]) for x in iss.row_ids if x in no_of)
        mark = iss.confirmed or confirmed.get(iss.key, "")
        values = [iss.level, iss.project, iss.category, iss.message, nos, mark, iss.key]
        for c, v in enumerate(values, start=1):
            ws.cell(r, c, v)
        if iss.level == LEVEL_ERROR:
            ws.cell(r, 1).fill = FILL_NG
        elif iss.level == LEVEL_WARN:
            ws.cell(r, 1).fill = FILL_CHECK
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{max(2, len(issues) + 1)}"
    ws.column_dimensions["G"].hidden = True
    dv = DataValidation(type="list", formula1='"確認済"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"F2:F{max(2, len(issues) + 200)}")


def _write_request(wb, request) -> None:
    """捺印依頼シート: 取引先捺印が要るファイルの一覧（四半期のフォルダからのパス）と、貼り付け用の一覧。"""
    ws = _replace_sheet(wb, SHEET_REQUEST, len(wb.sheetnames))
    # E は空けておく（F 展開・G 捺印）
    headers = [("案件", 14), ("工程", 14), ("種別", 16), ("パス（四半期から）", 100), ("", 3), ("展開", 6), ("捺印", 6)]
    for i, (h, w) in enumerate(headers, start=1):
        if h:
            c = ws.cell(1, i, h)
            c.fill, c.font = FILL_HEADER, FONT_BOLD
            if h in REQUEST_HELP:
                _add_help(c, REQUEST_HELP[h])
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    r = 2
    project = None
    for row in request.rows:
        if row.project != project:
            ws.cell(r, 1, f"■ {row.project}").font = FONT_BOLD
            project, r = row.project, r + 1
        for c, v in ((1, row.project), (2, row.process_label or row.process), (3, row.kind), (4, row.path),
                     (6, row.share), (7, row.mark)):
            ws.cell(r, c, v)
        # 捺印が済なら A〜G をグレー、そうでなく展開が済なら A〜F をピンク
        fill, last = (FILL_STAMPED, 7) if row.mark == "済" else (FILL_SHARED, 6) if row.share == "済" else (None, 0)
        for c in range(1, last + 1):
            ws.cell(r, c).fill = fill
        r += 1
    if not request.rows:
        ws.cell(r, 1, "取引先捺印が要るファイルはありません")
        r += 1
    r += 1
    ws.cell(r, 1, "■ 貼り付け用（捺印が未のもの）").font = FONT_BOLD
    r += 1
    for line in request.text or ["捺印が未のファイルはありません"]:
        ws.cell(r, 1, line)
        r += 1


def _write_summary(wb, rows: list[list]) -> None:
    ws = _replace_sheet(wb, SHEET_SUMMARY, 0)
    widths = [16, 14, 10, 10, 10, 10, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for r, row in enumerate(rows, start=1):
        for c, v in enumerate(row, start=1):
            cell = ws.cell(r, c, v)
            if isinstance(v, str) and v.startswith("■"):
                cell.font = FONT_BOLD
        if row and row[0] == "判定":
            ws.cell(r, 2).fill = FILL_DONE if row[1] == "完了" else FILL_CHECK
            _add_help(ws.cell(r, 1), VERDICT_HELP)
