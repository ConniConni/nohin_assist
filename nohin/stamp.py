"""② 自社捺印（stamp）: 社内レビュー記録表の捺印欄に印影の画像を貼る。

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
from .deliver import MAX_LIST, Output, _no, _print_stats
from .fileops import CopyError, backup_file, copy_verified, is_editing, reset_stats
from .manifest import ensure_not_open, read_manifest, save_manifest
from .redo import apply_redo
from .model import (KIND_RV, LEVEL_ERROR, ST_DONE, ST_NA, ST_NG, TARGET_AUTO, TARGET_CHECK, TARGET_EXCLUDE,
                    TARGET_MANUAL, Record)
from .refresh import refresh
from .review_table import READABLE_EXTS, CellRange, ReviewTableResult, range_label, read_review_table
from .xlsx_pictures import Picture, add_pictures, in_range, placed_pictures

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


@dataclass
class Slot:
    role: str             # 変更承認 / 確認者 / R責任者
    where: str            # 表示用（No.1 や R責任者）
    range: CellRange | None
    name: str = ""
    date: date | None = None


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

    @property
    def complete_after(self) -> bool:
        """押す画像を貼り終えたら、押す欄がすべて埋まるか。"""
        return not self.waiting and not self.manual


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def _stamp_ts() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


# ---------------------------------------------------------------- 分類

def is_target(r: Record) -> bool:
    """自社捺印を stamp で扱う行: 自社捺印が要るレビュー記録表（社内）。"""
    return r.kind == KIND_RV and r.st_self != ST_NA


def plan_rows(records: list[Record], cfg) -> list[Plan]:
    plans = []
    for r in records:
        if not is_target(r) or r.planned:  # 未着の行はまだファイルがない
            continue
        plans.append(_plan(r, cfg))
    return plans


def _plan(r: Record, cfg) -> Plan:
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
    try:
        res = read_review_table(src, cfg.review_table)
        if not res.readable:
            return Plan(r, CAT_BLOCKED, note=res.error)
        if not res.has_table:
            return Plan(r, CAT_BLOCKED, note="指摘の表が見つからない")
        pics = placed_pictures(src, res.sheet)
    except Exception as e:  # 1ファイルの想定外の問題で、全体を止めない
        return Plan(r, CAT_BLOCKED, note=f"読めない（{type(e).__name__}: {e}）")
    p = _slots(r, res, [x.center for x in pics], cfg)
    if p.stamps:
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


# ---------------------------------------------------------------- 表示

def print_plan(plans: list[Plan], out: Output) -> None:
    by: dict[str, list[Plan]] = {}
    for p in plans:
        by.setdefault(p.cat, []).append(p)
    stamp = by.get(CAT_STAMP, [])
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


def _print_rest(p: Plan, out: Output) -> None:
    for title, items in (("まだ押せない", p.waiting), ("手で押す", p.manual)):
        for x in items[:MAX_LIST]:
            out(f"      {title}: {x}")
        if len(items) > MAX_LIST:
            out(f"      {title}: …ほか {len(items) - MAX_LIST} 欄")


# ---------------------------------------------------------------- 書き込み

def _picture(s: Slot, png: bytes, size: float) -> Picture:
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
        if s.role == SLOT_CONFIRM and not r.handler.strip():
            r.handler = s.name
        elif s.role in (SLOT_CHANGE, SLOT_APPROVAL) and not r.approver.strip():
            r.approver = s.name


def _verify(src: Path, p: Plan, before: int, cfg) -> str:
    """貼ったあとのファイルを読み直す。問題があれば理由を返す。"""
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
        pics = [_picture(s, images[(s.name, s.date)], cfg.stamp_image.diameter) for s in p.stamps]
        add_pictures(src, p.sheet, pics)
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
    plans = plan_rows(records, cfg)
    for p in plans:
        if p.rec.id in blocked and p.cat in (CAT_STAMP, CAT_READY, CAT_WAIT):
            p.cat, p.note, p.stamps = CAT_BLOCKED, "元ファイルなし", []

    out(f"自社捺印（モード: {mode}）")
    out(f"管理表: {path}")
    out(f"押す欄: {'・'.join(cfg.stamp_slots) or 'なし'}（config.toml の [stamp] slots）")
    out()
    print_plan(plans, out)
    out()

    if mode == "list":
        out("※ list なので何も変更していません。押すときは overwrite で実行してください。")
        _print_stats(out, started)
        return 0

    ts = _stamp_ts()
    targets = [p for p in plans if p.cat in (CAT_STAMP, CAT_READY)]
    if not targets:
        out("押す記録表・済にできる記録表がないため、何も変更していません。")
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
        if p.stamps:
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

    out(f"印影を貼った記録表: {stamped} 件（印影 {pictures} 個）。"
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
