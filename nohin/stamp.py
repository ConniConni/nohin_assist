"""② 自社捺印（stamp）: 社内レビュー記録表と、ドキュメント本体の捺印欄に印影の画像を貼る。

ドキュメント本体（delivery.toml で stamp_documents = true の案件だけ。探し方は nohin/doc_forms.py）:
- 設計書: 更新履歴の、更新日付が入っている最後の版の「担当」に、担当者の名前・その版の日付で押す
- 試験の仕様書: 表紙の仕様書側の「作成」（単体は「承認」も）に、変更履歴の日付で押す
- 試験の成績書: 表紙の成績書側の「作成」（単体は「承認」も）に押す。作成・承認の枠に消し忘れの斜線があれば消す。
  仕様書側が空なら、対の仕様書（同じ案件・ファイル名の「_」から後ろが同じ）の仕様書側の印影を、同じ大きさで写す

社内レビュー記録表:

押す欄（config.toml の [stamp] slots で選ぶ。既定は3つとも）:
- 変更承認（行ごと）: 承認者の名前、日付は指摘日
- 確認者（行ごと）: 対応者の名前、日付は完了日
- R責任者（承認欄）: 承認者の名前、日付は最も遅い完了日。指摘がすべて完了してから押す。
  指摘なしの記録表は日付が決まらないので押さない（一覧に「手で押す」と出す）

押せる欄は、その欄より左の列がすべて記入済みで、日付が読める欄だけ。
文字が入っている欄・画像の中心が欄の中にある欄は、押してあるとみなして飛ばす（何度実行しても二重に押さない）。

- list: 一覧を出すだけ。作業元・管理表のどれも変更しない（ログも書かない）。
- overwrite: 作業元の原本を _backup に退避してから、原本に印影を貼る。
押す欄（設定で外した欄も含む）がすべて押してある記録表は、「自社捺印」を「済」にする。
"""

from __future__ import annotations

import shutil
import time
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

from .config import SLOT_APPROVAL, SLOT_CHANGE, SLOT_CONFIRM, Delivery
from .doc_forms import ROLE_APPROVE, ROLE_CREATE, SIDE_REPORT, SIDE_SPEC, Frame, read_cover, read_history
from .deliver import MAX_LIST, Output, _no, _print_stats
from .fileops import CopyError, backup_file, copy_verified, is_editing, norm_key, reset_stats
from .manifest import ensure_not_open, read_manifest, save_manifest
from .redo import apply_redo
from .model import (KIND_DOC, KIND_RV, LEVEL_ERROR, ST_DONE, ST_NA, ST_NG, TARGET_AUTO, TARGET_CHECK,
                    TARGET_EXCLUDE, TARGET_MANUAL, Record)
from .refresh import refresh
from .review_table import READABLE_EXTS, CellRange, ReviewTableResult, range_label, read_review_table
from .xlsx_pictures import Picture, add_pictures, in_range, placed_pictures, read_pictures

STAMP_MODES = ("list", "overwrite")
STAMP_LABEL = "自社捺印"
PICTURE_PREFIX = "nohin印影"

# 分類
CAT_STAMP = "押す"
CAT_READY = "済にできる"          # 押す欄がすべて押してある（押す画像はない）
CAT_WAIT = "押せる欄なし"          # まだ押せない・手で押す欄だけ
CAT_BLOCKED = "押せない"
CAT_DONE = "自社捺印が済"
CAT_COPIED = "納品コピーが済"
CAT_MANUAL = "手動"
CAT_CHECK = "要確認"
CAT_EXCLUDE = "除外"

FORM_RV, FORM_HISTORY, FORM_COVER = "記録表", "更新履歴", "表紙"
ROLE_HANDLER = "担当"
HANDLER_ROLES = (SLOT_CONFIRM, ROLE_HANDLER, ROLE_CREATE)       # 担当者（[stamp] handler・管理表の「対応者」）の名前で押す欄
APPROVER_ROLES = (SLOT_CHANGE, SLOT_APPROVAL, ROLE_APPROVE)     # 承認者（[stamp] approver・管理表の「承認者」）の名前で押す欄


@dataclass
class Slot:
    role: str             # 変更承認 / 確認者 / R責任者
    where: str            # 表示用（No.1 や R責任者）
    range: CellRange | None
    name: str = ""
    date: date | None = None
    png: bytes | None = None   # ほかのファイル（仕様書）から写す印影。あれば印影を作らずにこれを貼る
    width_emu: int = 0
    height_emu: int = 0
    source: str = ""           # 写したファイルの名前


@dataclass
class Plan:
    rec: Record
    cat: str
    note: str = ""
    sheet: str = ""
    stamps: list[Slot] = field(default_factory=list)    # これから押す欄
    filled: int = 0                                     # 押してある欄の数
    waiting: list[str] = field(default_factory=list)    # まだ押せない欄（理由つき）
    manual: list[str] = field(default_factory=list)     # 手で押す欄（理由つき）
    approval: CellRange | None = None
    approval_date: date | None = None
    form: str = FORM_RV
    clear: list[CellRange] = field(default_factory=list)   # 罫線の斜線を消す枠

    @property
    def complete_after(self) -> bool:
        """押す画像を貼り終えたら、押す欄がすべて埋まるか。"""
        return not self.waiting and not self.manual


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def _stamp_ts() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


# ---------------------------------------------------------------- 分類

def is_target(r: Record, cfg=None, delivery: Delivery | None = None) -> bool:
    """自社捺印を stamp で扱う行: 自社捺印が要るレビュー記録表（社内）と、押せるドキュメント。"""
    if r.st_self == ST_NA:
        return False
    if r.kind == KIND_RV:
        return True
    return is_doc_target(r, cfg, delivery)


def is_doc_target(r: Record, cfg, delivery: Delivery | None) -> bool:
    """ドキュメントの行で、stamp_documents = true の案件の、[doc_stamp] に書いた文書。"""
    return (cfg is not None and delivery is not None and r.kind == KIND_DOC and r.st_self != ST_NA
            and r.doc_name in cfg.doc_stamp.doc_names and delivery.project(r.project).stamp_documents)


def manual_docs(records: list[Record], cfg, delivery: Delivery | None) -> list[Record]:
    """自社捺印が未のドキュメントで、stamp では押さないもの（手で押す）。"""
    return [r for r in records if r.kind == KIND_DOC and r.st_self not in (ST_NA, ST_DONE) and not r.planned
            and r.target != TARGET_EXCLUDE and not is_doc_target(r, cfg, delivery)]


def plan_rows(records: list[Record], cfg, delivery: Delivery | None = None) -> list[Plan]:
    plans = []
    for r in records:
        if not is_target(r, cfg, delivery) or r.planned:  # 未着の行はまだファイルがない
            continue
        plans.append(_plan(r, cfg, records))
    return plans


def _plan(r: Record, cfg, records: list[Record] = ()) -> Plan:
    if r.target == TARGET_EXCLUDE:
        return Plan(r, CAT_EXCLUDE)
    if r.target == TARGET_CHECK:
        return Plan(r, CAT_CHECK)
    if r.target == TARGET_MANUAL:
        return Plan(r, CAT_MANUAL)
    if r.target != TARGET_AUTO:
        return Plan(r, CAT_BLOCKED, note=f"対象の値「{r.target}」が不正")
    if r.st_self == ST_DONE:
        return Plan(r, CAT_DONE)
    if r.st_copy == ST_DONE:
        return Plan(r, CAT_COPIED, note="原本を変えると納品先と食い違うため押さない")
    src = Path(r.src) if r.src else None
    if src is None or not src.is_file():
        return Plan(r, CAT_BLOCKED, note="元ファイルなし")
    if src.suffix.lower() not in READABLE_EXTS:
        return Plan(r, CAT_BLOCKED, note=f"{src.suffix} には貼れません（.xlsx / .xlsm のみ）")
    if is_editing(src):
        return Plan(r, CAT_BLOCKED, note="元ファイルが Excel で開かれている")
    if r.kind != KIND_RV:
        try:
            return _finish(_doc_plan(r, src, cfg, records))
        except Exception as e:  # 1ファイルの想定外の問題で、全体を止めない
            return Plan(r, CAT_BLOCKED, note=f"読めない（{type(e).__name__}: {e}）")
    try:
        res = read_review_table(src, cfg.review_table)
        if not res.readable:
            return Plan(r, CAT_BLOCKED, note=res.error)
        if not res.has_table:
            return Plan(r, CAT_BLOCKED, note="指摘の表が見つからない")
        pics = placed_pictures(src, res.sheet)
    except Exception as e:  # 1ファイルの想定外の問題で、全体を止めない
        return Plan(r, CAT_BLOCKED, note=f"読めない（{type(e).__name__}: {e}）")
    return _finish(_slots(r, res, [x.center for x in pics], cfg))


def _finish(p: Plan) -> Plan:
    if p.cat:
        return p
    if p.stamps or p.clear:
        p.cat = CAT_STAMP
    elif p.complete_after:
        p.cat = CAT_READY
    else:
        p.cat = CAT_WAIT
    return p


def slot_names(r: Record, cfg) -> dict[str, str]:
    """欄ごとに押す名前。管理表の「承認者」「対応者」を優先し、空なら config.toml の [stamp] の名前を使う。

    管理表の名前は collect で行を作ったときに config.toml から写す。あとから config.toml に名前を書いても
    既存の行は空のままなので、ここで補う。
    """
    approver = r.approver.strip() or cfg.approver.strip()
    handler = r.handler.strip() or cfg.handler.strip()
    return {SLOT_CHANGE: approver, SLOT_CONFIRM: handler, SLOT_APPROVAL: approver}


def _slots(r: Record, res: ReviewTableResult, centers, cfg) -> Plan:
    p = Plan(r, "", sheet=res.sheet)
    selected = cfg.stamp_slots
    names = slot_names(r, cfg)
    name_col = {SLOT_CHANGE: "承認者", SLOT_CONFIRM: "対応者", SLOT_APPROVAL: "承認者"}
    name_key = {SLOT_CHANGE: "approver", SLOT_CONFIRM: "handler", SLOT_APPROVAL: "approver"}

    def has_picture(rng) -> bool:
        return any(in_range(c, rng) for c in centers)

    def judge(role: str, where: str, rng, text: str, missing: list[str], when: date | None, raw: str,
              date_label: str, extra_wait: str = "") -> None:
        if text or has_picture(rng):
            p.filled += 1
            return
        label = f"{where} {role}"
        if role not in selected:
            p.manual.append(f"{label}（設定で押さない欄）")
        elif extra_wait:
            p.waiting.append(f"{label}（{extra_wait}）")
        elif missing:
            p.waiting.append(f"{label}（空の列: {'・'.join(missing)}）")
        elif when is None:
            why = f"「{raw}」を日付として読めない" if raw.strip() else "空"
            p.waiting.append(f"{label}（{date_label}が{why}）")
        elif not names[role]:
            p.waiting.append(f"{label}（管理表の「{name_col[role]}」と config.toml の [stamp] {name_key[role]} が空）")
        else:
            p.stamps.append(Slot(role, where, rng, names[role], when))

    for x in res.findings:
        for role, s in ((SLOT_CHANGE, x.change), (SLOT_CONFIRM, x.confirm)):
            if s is None or not s.required:
                continue
            judge(role, x.label, s.range, s.mark, s.missing, s.date, s.date_raw, s.date_label)

    if len(res.approvals) != 1:
        why = "見つからない" if not res.approvals else "複数あり、どれか決められない"
        p.waiting.append(f"{SLOT_APPROVAL}（承認欄が{why}）")
        return p
    box = res.approvals[0][1]
    text = res.approval_texts[0] if res.approval_texts else ""
    p.approval = box
    p.approval_date = res.approval_date
    if res.findings:
        pending = "" if res.action_done else "完了日のない指摘がある"
        if not pending and res.latest_date is None:  # 指摘がすべて完了日「-」など: 実施日で押す
            pending = res.review_date_problem
    elif res.strays:
        pending = "指摘事項が空の行に記入がある"
    else:  # 指摘なし: レビューの実施日で押す
        pending = res.review_date_problem
    judge(SLOT_APPROVAL, "承認欄", box, text, [], res.approval_date, "", res.approval_date_source, extra_wait=pending)
    return p


# ---------------------------------------------------------------- ドキュメント本体

def _doc_plan(r: Record, src: Path, cfg, records) -> Plan:
    ds = cfg.doc_stamp
    if r.doc_name in ds.history_docs:
        return _history_plan(r, src, cfg)
    return _cover_plan(r, src, cfg, records)


def _doc_names(r: Record, cfg) -> dict[str, str]:
    handler = r.handler.strip() or cfg.handler.strip()
    approver = r.approver.strip() or cfg.approver.strip()
    return {**{x: handler for x in HANDLER_ROLES}, **{x: approver for x in APPROVER_ROLES}}


def _judge_frame(p: Plan, role: str, where: str, fr: Frame, when: date | None, names: dict[str, str],
                 centers, waiting_date: str = "") -> None:
    if fr.text or any(in_range(c, fr.box) for c in centers):
        p.filled += 1
        return
    label = f"{where} {role}"
    if when is None:
        p.waiting.append(f"{label}（{waiting_date or '日付がない'}）")
    elif not names[role]:
        col, key = ("対応者", "handler") if role in HANDLER_ROLES else ("承認者", "approver")
        p.waiting.append(f"{label}（管理表の「{col}」と config.toml の [stamp] {key} が空）")
    else:
        p.stamps.append(Slot(role, where, fr.box, names[role], when))


def _history_plan(r: Record, src: Path, cfg) -> Plan:
    res = read_history(src, cfg.doc_stamp)
    if not res.readable:
        return Plan(r, CAT_BLOCKED, note=res.error)
    p = Plan(r, "", sheet=res.sheet, form=FORM_HISTORY)
    if res.manual:
        p.manual.append(f"更新履歴（{res.manual}）")
        return p
    if res.waiting:
        p.waiting.append(f"更新履歴（{res.waiting}）")
        return p
    v = res.target
    p.approval, p.approval_date = v.stamp.box, v.date
    centers = [x.center for x in placed_pictures(src, res.sheet)]
    _judge_frame(p, ROLE_HANDLER, f"更新履歴 {res.target_no} 番目の版", v.stamp, v.date, _doc_names(r, cfg), centers)
    return p


def _cover_plan(r: Record, src: Path, cfg, records) -> Plan:
    ds = cfg.doc_stamp
    res = read_cover(src, ds)
    if not res.readable:
        return Plan(r, CAT_BLOCKED, note=res.error)
    p = Plan(r, "", sheet=res.sheet, form=FORM_COVER)
    if res.manual:
        p.manual.append(f"表紙（{res.manual}）")
        return p
    is_report = r.doc_name in ds.report_docs
    own = res.sides[SIDE_REPORT if is_report else SIDE_SPEC]
    roles = [ROLE_CREATE] + ([ROLE_APPROVE] if r.doc_name in ds.approve_docs else [])
    lacking = [x for x in roles if x not in own.frames]
    if lacking:
        p.manual.append(f"{own.side}（「{'・'.join(lacking)}」の枠が見つからない）")
        return p
    centers = [x.center for x in placed_pictures(src, res.sheet)]
    names = _doc_names(r, cfg)
    p.approval, p.approval_date = own.frames[ROLE_CREATE].box, res.date
    for role in roles:
        fr = own.frames[role]
        if fr.diagonal:
            if not is_report:  # 仕様書の自社の枠に斜線があるのは想定外
                p.manual.append(f"{own.side} {role}（枠に斜線がある）")
                continue
            p.clear.append(fr.box)
        _judge_frame(p, role, own.side, fr, res.date, names, centers, waiting_date=res.waiting)
    if is_report:
        other = own.frames.get(ROLE_APPROVE)
        if ROLE_APPROVE not in roles and other is not None and other.diagonal:
            p.clear.append(other.box)  # 結合の承認は取引先が押すので、斜線を消して空けておく
        _plan_copy(p, r, res.sides[SIDE_SPEC], roles, centers, cfg, records)
    return p


def _item(name: str) -> str:
    stem = Path(name).stem
    return norm_key(stem.split("_", 1)[1]) if "_" in stem else ""


def pair_spec(r: Record, records, cfg) -> tuple[Record | None, str]:
    """成績書の対の仕様書（同じ案件で、ファイル名の「_」から後ろが同じ）。見つからなければ理由を返す。"""
    ds = cfg.doc_stamp
    i = ds.report_docs.index(r.doc_name) if r.doc_name in ds.report_docs else -1
    if not 0 <= i < len(ds.spec_docs):
        return None, "対の仕様書の文書名が決まらない（[doc_stamp] の report_docs と spec_docs を同じ順に書く）"
    spec_name = ds.spec_docs[i]
    found = [x for x in records if x.project == r.project and x.doc_name == spec_name and not x.planned
             and x.target != TARGET_EXCLUDE and _item(x.filename) == _item(r.filename)]
    if not found:
        return None, f"仕様書が見つからない（{spec_name}_{Path(r.filename).stem.split('_', 1)[-1]}）"
    if len(found) > 1:
        return None, f"仕様書が2つ以上ある（{'、'.join(x.filename for x in found)}）"
    return found[0], ""


def _plan_copy(p: Plan, r: Record, side, roles: list[str], centers, cfg, records) -> None:
    """成績書の仕様書側が空なら、対の仕様書の仕様書側の印影を写す。"""
    empty = []
    for role in roles:
        fr = side.frames.get(role)
        if fr is None:
            p.manual.append(f"{SIDE_SPEC} {role}（枠が見つからない）")
        elif fr.text or any(in_range(c, fr.box) for c in centers):
            p.filled += 1
        else:
            empty.append((role, fr))
    if not empty:
        return
    label = f"{SIDE_SPEC} {'・'.join(x for x, _ in empty)}"
    spec, why = pair_spec(r, records, cfg)
    if spec is None:
        p.manual.append(f"{label}（{why}）")
        return
    path = Path(spec.src) if spec.src else None
    if path is None or not path.is_file():
        p.manual.append(f"{label}（仕様書のファイルがない: {spec.filename}）")
        return
    sres = read_cover(path, cfg.doc_stamp)
    if not sres.readable or sres.manual:
        p.manual.append(f"{label}（仕様書の表紙を読めない: {sres.error or sres.manual}）")
        return
    for role, fr in empty:
        sfr = sres.sides[SIDE_SPEC].frames.get(role)
        pics = read_pictures(path, sres.sheet, sfr.box) if sfr else []
        if not pics:
            p.waiting.append(f"{SIDE_SPEC} {role}（仕様書が未捺印: {spec.filename}）")
        elif len(pics) > 1:
            p.manual.append(f"{SIDE_SPEC} {role}（仕様書の枠に画像が2つ以上ある: {spec.filename}）")
        else:
            x = pics[0]
            p.stamps.append(Slot(role, SIDE_SPEC, fr.box, png=x.png, width_emu=x.width_emu,
                                 height_emu=x.height_emu, source=spec.filename))


# ---------------------------------------------------------------- 表示

def print_plan(plans: list[Plan], out: Output, docs_by_hand: int = 0) -> None:
    by: dict[str, list[Plan]] = {}
    for p in plans:
        by.setdefault(p.cat, []).append(p)
    stamp = [p for p in by.get(CAT_STAMP, []) if p.form == FORM_RV]
    total = sum(len(p.stamps) for p in stamp)
    out(f"押す記録表（社内レビュー記録表）: {len(stamp)} 件（印影 {total} 個）")
    for p in stamp:
        counts = {role: sum(1 for s in p.stamps if s.role == role) for role in (SLOT_CHANGE, SLOT_CONFIRM, SLOT_APPROVAL)}
        detail = "・".join(f"{k} {v}" for k, v in counts.items() if v)
        after = "押したあと自社捺印を済にする" if p.complete_after else "押したあとも残りの欄がある"
        out(f"  {_no(p.rec)}  {p.rec.filename}  {detail}（{after}）")
        for s in p.stamps:
            out(f"      {s.where} {s.role}: 枠 {range_label(s.range)}  {s.date.isoformat()}  {s.name}")
        _print_rest(p, out)

    docs = [p for p in by.get(CAT_STAMP, []) if p.form != FORM_RV]
    if docs:
        out()
        out(f"押すドキュメント: {len(docs)} 件（印影 {sum(len(p.stamps) for p in docs)} 個）")
        for p in docs:
            after = "押したあと自社捺印を済にする" if p.complete_after else "押したあとも残りの欄がある"
            out(f"  {_no(p.rec)}  {p.rec.filename}  {p.form}（{after}）")
            for box in p.clear:
                out(f"      斜線を消す: 枠 {range_label(box)}")
            for s in p.stamps:
                if s.png is not None:
                    out(f"      {s.where} {s.role}: 枠 {range_label(s.range)}  ← {s.source} から写す")
                else:
                    out(f"      {s.where} {s.role}: 枠 {range_label(s.range)}  {s.date.isoformat()}  {s.name}")
            _print_rest(p, out)

    ready = by.get(CAT_READY, [])
    if ready:
        out()
        out(f"{CAT_READY}（押す欄がすべて押してある）: {len(ready)} 件")
        for p in ready:
            out(f"  {_no(p.rec)}  {p.rec.filename}")

    wait = by.get(CAT_WAIT, [])
    if wait:
        out()
        out(f"{CAT_WAIT}（まだ押せない欄・手で押す欄だけ）: {len(wait)} 件")
        for p in wait:
            out(f"  {_no(p.rec)}  {p.rec.filename}")
            _print_rest(p, out)

    blocked = by.get(CAT_BLOCKED, [])
    if blocked:
        out()
        out(f"{CAT_BLOCKED}: {len(blocked)} 件")
        for p in blocked:
            out(f"  {_no(p.rec)}  {p.rec.filename}  {p.note}")

    out()
    out("飛ばした行:")
    for cat in (CAT_DONE, CAT_COPIED, CAT_MANUAL, CAT_CHECK, CAT_EXCLUDE):
        rows = by.get(cat, [])
        if cat == CAT_COPIED and rows:
            out(f"  {cat} {len(rows)} 件（{rows[0].note}）  " + "、".join(f"{_no(p.rec)} {p.rec.filename}" for p in rows))
        elif cat in (CAT_MANUAL, CAT_CHECK) and rows:
            out(f"  {cat} {len(rows)} 件  " + "、".join(f"{_no(p.rec)} {p.rec.filename}" for p in rows))
        else:
            out(f"  {cat} {len(rows)} 件")
    if docs_by_hand:
        out(f"  ドキュメント（手で押す。stamp_documents が false の案件・[doc_stamp] にない文書） {docs_by_hand} 件")


def _print_rest(p: Plan, out: Output) -> None:
    for title, items in (("まだ押せない", p.waiting), ("手で押す", p.manual)):
        for x in items[:MAX_LIST]:
            out(f"      {title}: {x}")
        if len(items) > MAX_LIST:
            out(f"      {title}: …ほか {len(items) - MAX_LIST} 欄")


# ---------------------------------------------------------------- 書き込み

def _picture(s: Slot, png: bytes, size: float) -> Picture:
    if s.png is not None:
        return Picture(range=s.range, png=s.png, width_emu=s.width_emu, height_emu=s.height_emu,
                       name=f"{PICTURE_PREFIX} {s.where} {s.role}", descr=f"{PICTURE_PREFIX}:copy:{s.source}")
    d = s.date.isoformat()
    return Picture(range=s.range, png=png, size_pt=size,
                   name=f"{PICTURE_PREFIX} {s.role} {s.where}",
                   descr=f"{PICTURE_PREFIX}:{s.role}:{d}:{s.name}")


def _render_all(plans: list[Plan], cfg) -> dict[tuple[str, date], bytes]:
    """押す印影の画像（名前・日付ごとに1つ）を先に作る。作れなければ何も変更しないうちに止まる。"""
    from .stamp_image import render_png

    si = cfg.stamp_image
    images: dict[tuple[str, date], bytes] = {}
    for p in plans:
        for s in p.stamps:
            if s.png is not None:
                continue
            key = (s.name, s.date)
            if key not in images:
                images[key], _ = render_png(cfg.department, s.date.strftime(si.date_format), s.name, si)
    return images


def _mark_done(p: Plan, now: str) -> None:
    r = p.rec
    r.st_self, r.self_at = ST_DONE, now
    r.stamp_sheet = p.sheet
    r.stamp_cell = range_label(p.approval) if p.approval else ""
    r.stamp_date = p.approval_date.isoformat() if p.approval_date else ""


def _record_names(p: Plan) -> None:
    """config.toml の名前で押したときは、管理表の空の「承認者」「対応者」にその名前を残す。"""
    r = p.rec
    for s in p.stamps:
        if s.png is not None:
            continue
        if s.role in HANDLER_ROLES and not r.handler.strip():
            r.handler = s.name
        elif s.role in APPROVER_ROLES and not r.approver.strip():
            r.approver = s.name


def _verify(src: Path, p: Plan, before: int, cfg) -> str:
    """貼ったあとのファイルを読み直す。問題があれば理由を返す。"""
    if p.form == FORM_HISTORY:
        res = read_history(src, cfg.doc_stamp)
        if not res.readable or res.sheet != p.sheet:
            return "貼ったあとのファイルで更新履歴を読めない"
    elif p.form == FORM_COVER:
        res = read_cover(src, cfg.doc_stamp)
        if not res.readable or res.sheet != p.sheet:
            return "貼ったあとのファイルで表紙を読めない"
        left = [f for side in res.sides.values() for f in side.frames.values() if f.box in p.clear and f.diagonal]
        if left:
            return "貼ったあとのファイルで斜線が消えていない"
    else:
        res = read_review_table(src, cfg.review_table)
        if not res.readable or not res.has_table or res.sheet != p.sheet:
            return "貼ったあとのファイルで指摘の表を読めない"
    after = len(placed_pictures(src, p.sheet))
    if after != before + len(p.stamps):
        return f"貼ったあとの画像の数が合わない（前 {before}・後 {after}・貼った {len(p.stamps)}）"
    return ""


def _stamp_file(p: Plan, src: Path, images, backup_root: Path, cfg) -> str:
    """1ファイルに貼る。失敗したら原本を元に戻し、理由を返す（成功なら空）。"""
    if is_editing(src):
        return "元ファイルが Excel で開かれています"
    try:
        before = len(placed_pictures(src, p.sheet))
        saved = backup_file(src, backup_root / "作業元", [p.rec.project, *p.rec.rel.split("/")])
    except Exception as e:
        return f"原本を退避できません（{type(e).__name__}: {e}）。原本は変えていません"
    try:
        pics = [_picture(s, images[(s.name, s.date)] if s.png is None else s.png, cfg.stamp_image.diameter)
                for s in p.stamps]
        add_pictures(src, p.sheet, pics, clear_diagonal=p.clear)
        why = _verify(src, p, before, cfg)
    except Exception as e:
        why = f"{type(e).__name__}: {e}"
    if not why:
        return ""
    try:
        copy_verified(saved, src)
        return f"{why}（原本を元に戻しました）"
    except (OSError, CopyError) as e:
        return f"{why}。原本を戻せませんでした（{type(e).__name__}）。退避した原本: {saved}"


def run_stamp(cfg, delivery: Delivery, mode: str) -> int:
    started = time.monotonic()
    reset_stats()
    out = Output()
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    for line in apply_redo(path, records, delivery.work_dir, save=mode != "list"):
        out(line)
    now = _now()
    _, issues = refresh(records, cfg, delivery, [], confirmed, now)
    blocked = {rid for i in issues if i.level == LEVEL_ERROR and i.category == "元ファイルなし" for rid in i.row_ids}
    plans = plan_rows(records, cfg, delivery)
    for p in plans:
        if p.rec.id in blocked and p.cat in (CAT_STAMP, CAT_READY, CAT_WAIT):
            p.cat, p.note, p.stamps, p.clear = CAT_BLOCKED, "元ファイルなし", [], []

    out(f"自社捺印（モード: {mode}）")
    out(f"管理表: {path}")
    out(f"押す欄: {'・'.join(cfg.stamp_slots) or 'なし'}（config.toml の [stamp] slots）")
    out()
    print_plan(plans, out, len(manual_docs(records, cfg, delivery)))
    out()

    if mode == "list":
        out("※ list なので何も変更していません。押すときは overwrite で実行してください。")
        _print_stats(out, started)
        return 0

    ts = _stamp_ts()
    targets = [p for p in plans if p.cat in (CAT_STAMP, CAT_READY)]
    if not targets:
        out("押すファイル・済にできるファイルがないため、何も変更していません。")
        _print_stats(out, started)
        out(f"ログ: {out.save(delivery.work_dir, f'stamp-{mode}', ts)}")
        return 0

    try:
        images = _render_all(targets, cfg)
    except Exception as e:  # Pillow がない・フォントが読めない など
        out(f"印影の画像を作れないため、何も変更していません: {e}")
        out(f"ログ: {out.save(delivery.work_dir, f'stamp-{mode}', ts)}")
        return 2

    ensure_not_open(path)
    backup_root = delivery.work_dir / "_backup" / f"{ts}_{STAMP_LABEL}"
    backup_root.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, backup_root / path.name)

    stamped = pictures = done = 0
    left: list[str] = []
    failed: list[str] = []
    for p in targets:
        rec, src = p.rec, Path(p.rec.src)
        if p.stamps or p.clear:
            why = _stamp_file(p, src, images, backup_root, cfg)
            if why:
                rec.st_self = ST_NG
                failed.append(f"{_no(rec)} {rec.filename}: {why}")
                continue
            stamped += 1
            pictures += len(p.stamps)
            _record_names(p)
        if p.complete_after:
            _mark_done(p, now)
            done += 1
        else:
            left.append(f"{_no(rec)} {rec.filename}: 残り {len(p.waiting) + len(p.manual)} 欄")

    summary, issues = refresh(records, cfg, delivery, [], confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)

    out(f"印影を貼ったファイル: {stamped} 件（印影 {pictures} 個）。"
        f"自社捺印を済にした行: {done} 件")
    if stamped:
        out(f"貼る前の原本の退避先: {backup_root / '作業元'}")
    if left:
        out(f"押したが、残りの欄があるため自社捺印を未のままにした行: {len(left)} 件")
        for x in left:
            out(f"  {x}")
    if failed:
        out(f"失敗した行（自社捺印を NG にした行を含む）: {len(failed)} 件")
        for f in failed:
            out(f"  {f}")
    out(f"管理表を更新しました: {path}")
    out("\n".join(summary.lines))
    _print_stats(out, started)
    out(f"ログ: {out.save(delivery.work_dir, f'stamp-{mode}', ts)}")
    return 1 if failed else 0
