"""管理表の「やり直し」列。

送付後の修正依頼や納品後の修正で、ある段階からやり直す行に、人が「送付から」などを選ぶ。
管理表を読み込んだコマンドが、選んだ段階から後ろのステータスを「未」に戻し、列を空にして保存する。
戻すのは値を選んだ行だけ。「不要」は「不要」のまま。戻す前の管理表は _backup に退避する。
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from .manifest import SHEET_MAIN, _header_map, backup_manifest, ensure_not_open
from .model import (COLUMNS, REDO_CHOICES, REDO_COPY, REDO_PULL, REDO_SELF, REDO_SEND, STATUS_HEADERS, ST_NA,
                    ST_TODO, Record)

REDO_LABEL = "やり直し"

# 選んだ段階から後ろのステータス（指摘展開は戻さない。戻すときは手で）
REDO_KEYS = {
    REDO_SELF: ("st_self", "st_send", "st_partner", "st_copy"),
    REDO_SEND: ("st_send", "st_partner", "st_copy"),
    REDO_PULL: ("st_partner", "st_copy"),
    REDO_COPY: ("st_copy",),
}
# ステータスを戻すときに一緒に消す記録（取り込みからやり直すときは、取り込み日時を「取り込み後に Teams が更新」の点検に使うので残す）
CLEAR_WITH = {
    "st_self": ("self_at",),
    "st_send": ("send_at", "send_size", "send_mtime", "pull_at"),   # 送り直したら、前の取り込みは関係ない
    "st_partner": (),
    "st_copy": ("copy_at",),   # ハッシュは残す（VBA で整えた納品先を、次の deliver で「同じ内容」と見分けるため）
}


def reset_row(rec: Record, choice: str) -> list[str]:
    """rec のステータスを choice の段階から「未」に戻す。戻したステータスの見出しを返す。"""
    changed = []
    for key in REDO_KEYS[choice]:
        if getattr(rec, key) == ST_NA:
            continue
        if getattr(rec, key) != ST_TODO:
            changed.append(STATUS_HEADERS[key])
        setattr(rec, key, ST_TODO)
        for attr in CLEAR_WITH[key]:
            setattr(rec, attr, "")
    rec.redo = ""
    return changed


def apply_redo(path: Path, records: list[Record], work_dir: Path, save: bool = True) -> list[str]:
    """「やり直し」が選ばれた行のステータスを戻す。画面に出す行を返す（何もなければ空）。

    save なら管理表に書き戻す（戻す前の管理表は _backup に退避する）。list のコマンドは save=False で、
    戻したあとの状態を一覧に出すだけにする（管理表は変えず、次に書き込むコマンドで戻す）。
    """
    picked = [r for r in records if r.redo.strip()]
    if not picked:
        return []
    lines: list[str] = []
    done: list[Record] = []
    for r in picked:
        choice = r.redo.strip()
        no = f"No.{r.no}" if r.no else r.id
        if choice not in REDO_CHOICES:
            lines.append(f"  {no} {r.filename}: 「{choice}」は選べる値ではないので、そのままにしました"
                         f"（{'／'.join(REDO_CHOICES)} から選ぶ）")
            continue
        changed = reset_row(r, choice)
        what = "・".join(changed) + "を未に" if changed else "戻すステータスなし（すでに未か不要）"
        lines.append(f"  {no} {r.filename}: {choice}（{what}）")
        done.append(r)
    if done and save:
        ensure_not_open(path)
        bk = backup_manifest(path, work_dir, REDO_LABEL)
        write_rows(path, done)
        head = f"やり直し: {len(done)} 行のステータスを戻しました（戻す前の管理表: {bk}）"
    elif done:
        head = f"やり直し: {len(done)} 行を戻した状態で一覧を出します（list なので管理表には書いていません）"
    else:
        head = "やり直し: 戻した行はありません"
    return [head] + lines


def write_rows(path: Path, records: list[Record]) -> None:
    """管理表シートの、records の行の値だけを書き換える（ほかのシート・行には触らない）。"""
    wb = load_workbook(path)
    ws = wb[SHEET_MAIN]
    hm = _header_map(ws)
    for rec in records:
        row = rec.sheet_row
        if row is None:
            continue
        for attr, header, *_ in COLUMNS:
            if header in hm and header != "No":
                v = getattr(rec, attr)
                ws.cell(row, hm[header], "" if v is None else v)
    tmp = path.with_name(path.stem + ".tmp.xlsx")
    wb.save(tmp)
    tmp.replace(path)


def stamp_redo_choice(rec: Record) -> str:
    """原本を直したときに選ぶ「やり直し」の値（捺印が要らない行は空）。

    取引先捺印が要る行は送付から（自社の印も押し直すときは、人が「自社捺印から」を選ぶ）、
    自社捺印だけが要る行（社内レビュー記録表など）は自社捺印から。
    """
    if rec.st_send != ST_NA or rec.st_partner != ST_NA:
        return REDO_SEND
    if rec.st_self != ST_NA:
        return REDO_SELF
    return ""


def restamp_hint(rec: Record) -> str:
    choice = stamp_redo_choice(rec)
    return (f"捺印をやり直すなら、管理表の「やり直し」で「{choice}」を選ぶ。"
            f"捺印に関係ない直しなら「{REDO_COPY}」を選ぶ")
