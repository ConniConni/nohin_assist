"""③ Teams 経由の受け渡し: 取引先送付（send）と、取引先から返ってきたファイルの引き戻し（pull）。

Teams は OneDrive で同期したローカルフォルダとして扱う（delivery.toml の teams_root）。
取引先の返し方・同期の待ち時間は config.toml の [exchange] で変えられる（会社 PC で確かめるまでの仮置き）。

send（作業元 → Teams）
- list: 一覧を出すだけ。作業元・Teams・管理表のどれも変更しない（ログも書かない）。
- check: Teams に内容の違う同名ファイルが1件でもあれば、1件も送らずに止める。
- overwrite: Teams の内容の違うファイルを _backup に退避してから上書きする。
作業元の原本は読むだけ。
送り先のフォルダは取引先と共有している既存のもの。ツールでは作らず、なければその行を送らずに警告する。

pull（Teams → 作業元）
- list: 一覧を出すだけ。
- overwrite: 返ってきたファイルで作業元の原本を上書きする。上書き前の原本は _backup に退避する。
送付後に原本が変わっている行・Excel で開かれている行は取り込まない。
レビュー記録表は、返ってきたファイルに取引先の印影がそろっていなければ取り込まない（原本は送ったときのまま残り、
取引先が押し直して返せば、そのまま取り込める）。
人が確かめて取り込むと決めた行は、allow_changed_src・allow_unstamped で取り込める。
"""

from __future__ import annotations

import shutil
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

from .config import RETURN_DIR, SLOT_APPROVAL, ConfigError, Delivery
from .deliver import MAX_LIST, Output, _no, _print_stats
from .fileops import (CopyError, backup_file, copy_verified, is_editing, missing_folder_note, reset_stats, sha256_of,
                      teams_parts)
from .manifest import ensure_not_open, read_manifest, save_manifest
from .redo import apply_redo
from .model import (KIND_RV, LEVEL_ERROR, STATUS_HEADERS, ST_DONE, ST_NA, ST_NG, ST_TODO, TARGET_AUTO, TARGET_CHECK,
                    TARGET_EXCLUDE, TARGET_MANUAL, Issue, Record)
from .refresh import refresh
from .review_table import read_review_table
from .xlsx_pictures import in_range, placed_pictures

SEND_MODES = ("list", "check", "overwrite")
PULL_MODES = ("list", "overwrite")
SEND_LABEL = "取引先送付"
PULL_LABEL = "引き戻し"
SEND_PREREQ = ("st_share", "st_self")  # 取引先送付より前の工程
BLOCKING_CATEGORIES = ("元ファイルなし",)
MTIME_FMT = "%Y-%m-%d %H:%M:%S"

# 分類（send・pull 共通）
CAT_SEND = "送付対象"
CAT_PULL = "取り込み対象"
CAT_MANUAL = "手で受け渡し"
CAT_BAD_PATH = "Teams格納先が不正"
CAT_NO_FOLDER = "Teams にフォルダなし"
CAT_BLOCKED = "受け渡しできない"
CAT_PENDING = "前の工程が未"
CAT_CHECK = "要確認"
CAT_NOT_NEEDED = "取引先捺印が不要"
CAT_EXCLUDE = "除外"
CAT_SENT = "送付済"
CAT_NOT_SENT = "未送付"
CAT_DONE = "取引先捺印が済"
CAT_WAITING = "未返却"
CAT_SYNCING = "同期待ち"
CAT_UNSTAMPED = "印影が足りない（取り込まない）"
UNSTAMPED_HINT = "取引先に押し直しを頼む。枠からずれて押してあるだけなら、目で確かめて pull-overwrite-force で取り込む"

# Teams 側の状態（send）
NEW, SAME, DIFF = "新規", "同じ内容", "内容が違う"


@dataclass
class Item:
    rec: Record
    cat: str
    state: str = ""
    path: Path | None = None   # Teams 側のファイル
    parts: list[str] | None = None  # Teams 側のファイルの teams_root からの部品
    note: str = ""


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def _stamp() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def _mtime_text(path: Path) -> str:
    return datetime.fromtimestamp(path.stat().st_mtime).strftime(MTIME_FMT)


def _require_teams(delivery: Delivery) -> Path:
    if delivery.teams_root is None:
        raise ConfigError(f"delivery.toml の [delivery] に teams_root（Teams の同期フォルダ）を書いてください: {delivery.path}")
    return delivery.teams_root


def _parts(rec: Record, delivery: Delivery) -> list[str] | None:
    """Teams格納先の部品。Teams格納先(相対)が空なら納品先(相対)を Teams のフォルダに置き換えて使う。"""
    return teams_parts(rec, delivery)


def _bad_path_note(r: Record, delivery: Delivery) -> str:
    teams_dir = "/".join(delivery.project(r.project).teams_prefix)
    if r.teams_rel.strip():
        return (f"{r.teams_rel}（先頭が Teams のフォルダ「{teams_dir}」と違う、またはファイル名がない。"
                "列を直すか、collect --new で作り直す）")
    if r.dest_rel.strip():
        return f"納品先(相対) {r.dest_rel} から Teams の場所を決められない（Teams格納先(相対)に書く）"
    return "（Teams格納先・納品先が空）"


def _common_skip(r: Record) -> Item | None:
    if r.target == TARGET_EXCLUDE:
        return Item(r, CAT_EXCLUDE)
    if r.target == TARGET_CHECK:
        return Item(r, CAT_CHECK)
    if r.target not in (TARGET_AUTO, TARGET_MANUAL):
        return Item(r, CAT_BLOCKED, note=f"対象の値「{r.target}」が不正")
    if r.st_send == ST_NA or r.st_partner == ST_NA:
        return Item(r, CAT_NOT_NEEDED)
    return None


def _blocked_ids(issues: list[Issue]) -> dict[str, list[str]]:
    out: dict[str, list[str]] = {}
    for i in issues:
        if i.level == LEVEL_ERROR and i.category in BLOCKING_CATEGORIES:
            for rid in i.row_ids:
                out.setdefault(rid, []).append(i.category)
    return out


# ---------------------------------------------------------------- send

def classify_send(records: list[Record], delivery: Delivery, issues: list[Issue]) -> list[Item]:
    blocked = _blocked_ids(issues)
    items: list[Item] = []
    for r in records:
        if r.planned:  # まだファイルがない（警告シートの「未着」に出る）
            continue
        skip = _common_skip(r)
        if skip:
            items.append(skip)
            continue
        if r.st_send == ST_DONE:
            items.append(Item(r, CAT_SENT, note=r.send_at))
            continue
        parts = _parts(r, delivery)
        if not parts:
            items.append(Item(r, CAT_BAD_PATH, note=_bad_path_note(r, delivery)))
            continue
        path = delivery.teams_root.joinpath(*parts)
        if r.target == TARGET_MANUAL:
            items.append(Item(r, CAT_MANUAL, path=path, parts=parts))
            continue
        pending = [STATUS_HEADERS[k] for k in SEND_PREREQ if getattr(r, k) not in (ST_DONE, ST_NA)]
        if pending:
            items.append(Item(r, CAT_PENDING, note="・".join(pending)))
            continue
        src = Path(r.src) if r.src else None
        reasons = list(blocked.get(r.id, []))
        if src is None or not src.is_file():
            if "元ファイルなし" not in reasons:
                reasons.append("元ファイルなし")
        elif is_editing(src):
            reasons.append("元ファイルが Excel で開かれている")
        elif path.is_file() and is_editing(path):
            reasons.append("Teams のファイルが Excel で開かれている")
        if reasons:
            items.append(Item(r, CAT_BLOCKED, path=path, parts=parts, note="・".join(reasons)))
            continue
        if not path.parent.is_dir():
            # Teams のフォルダは取引先と共有している既存のもの。ツールでは作らない
            note = missing_folder_note(delivery.teams_root, parts)
            items.append(Item(r, CAT_NO_FOLDER, path=path, parts=parts, note=note))
            continue
        try:
            state = NEW if not path.is_file() else (SAME if sha256_of(path) == sha256_of(src) else DIFF)
        except OSError as e:
            items.append(Item(r, CAT_BLOCKED, path=path, parts=parts, note=f"読めない（{type(e).__name__}: {e}）"))
            continue
        items.append(Item(r, CAT_SEND, state=state, path=path, parts=parts))
    return items


def _rel_of(it: Item) -> str:
    return "/".join(it.parts or []) or it.rec.filename


def print_send_plan(items: list[Item], out: Output) -> None:
    by: dict[str, list[Item]] = {}
    for it in items:
        by.setdefault(it.cat, []).append(it)
    send = by.get(CAT_SEND, [])
    counts = {s: sum(1 for i in send if i.state == s) for s in (NEW, SAME, DIFF)}
    out(f"送付対象（自動）: {len(send)} 件")
    out(f"  {NEW} {counts[NEW]} 件 / {SAME} {counts[SAME]} 件 / {DIFF} {counts[DIFF]} 件")
    for it in [i for i in send if i.state == DIFF]:
        out(f"  {_no(it.rec)}  {_rel_of(it)}  → {DIFF}（Teams に違う内容の同名ファイルがあります）")
    rest = [i for i in send if i.state != DIFF]
    for it in rest[:MAX_LIST]:
        out(f"  {_no(it.rec)}  {_rel_of(it)}  → {it.state}")
    if len(rest) > MAX_LIST:
        out(f"  …ほか {len(rest) - MAX_LIST} 件")
    no_folder = by.get(CAT_NO_FOLDER, [])
    if no_folder:
        out()
        out(f"警告: {CAT_NO_FOLDER}（送り先のフォルダがないため送りません。フォルダは作りません）: {len(no_folder)} 件")
        out("  管理表の「Teams格納先(相対)」を既存のフォルダに合わせるか、Teams にフォルダがあるかを確かめてください。")
        for it in no_folder:
            out(f"  {_no(it.rec)}  {it.rec.filename}  {it.note}")
    _print_common(by, out, (CAT_MANUAL, CAT_BAD_PATH, CAT_BLOCKED))
    out()
    out("飛ばした行:")
    _print_pending(by, out)
    for cat in (CAT_SENT, CAT_CHECK, CAT_EXCLUDE, CAT_NOT_NEEDED):
        _print_count(by, out, cat)


def _print_common(by: dict[str, list[Item]], out: Output, cats: tuple[str, ...]) -> None:
    for cat in cats:
        rows = by.get(cat, [])
        if not rows:
            continue
        out()
        out(f"{cat}: {len(rows)} 件")
        for it in rows:
            where = f"  Teams: {_rel_of(it)}" if it.path is not None and cat == CAT_MANUAL else ""
            out(f"  {_no(it.rec)}  {it.rec.filename}  {it.note}{where}".rstrip())


def _print_pending(by: dict[str, list[Item]], out: Output) -> None:
    pending = by.get(CAT_PENDING, [])
    shown = f"（最初の{MAX_LIST}件を表示）" if len(pending) > MAX_LIST else ""
    out(f"  {CAT_PENDING} {len(pending)} 件{shown}")
    for it in pending[:MAX_LIST]:
        out(f"    {_no(it.rec)}  {it.rec.filename}  （未: {it.note}）")


def _print_count(by: dict[str, list[Item]], out: Output, cat: str) -> None:
    rows = by.get(cat, [])
    if cat == CAT_CHECK and rows:
        out(f"  {cat} {len(rows)} 件  " + "、".join(f"{_no(i.rec)} {i.rec.filename}" for i in rows))
    elif rows or cat in (CAT_CHECK, CAT_EXCLUDE):
        out(f"  {cat} {len(rows)} 件")


def _mark_sent(rec: Record, src: Path, parts: list[str], now: str) -> None:
    rec.st_send, rec.send_at = ST_DONE, now
    rec.send_size, rec.send_mtime = str(src.stat().st_size), _mtime_text(src)
    if not rec.teams_rel.strip():
        rec.teams_rel = "/".join(parts)


def run_send(cfg, delivery: Delivery, mode: str) -> int:
    started = time.monotonic()
    reset_stats()
    _require_teams(delivery)
    out = Output()
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    for line in apply_redo(path, records, delivery.work_dir, save=mode != "list"):
        out(line)
    now = _now()
    _, issues = refresh(records, cfg, delivery, [], confirmed, now)
    items = classify_send(records, delivery, issues)

    out(f"取引先送付（モード: {mode}）")
    out(f"管理表: {path}")
    out(f"Teams: {delivery.teams_root}")
    out()
    print_send_plan(items, out)
    out()

    if mode == "list":
        out("※ list なので何も変更していません。送るときは check か overwrite で実行してください。")
        _print_stats(out, started)
        return 0

    ts = _stamp()
    targets = [i for i in items if i.cat == CAT_SEND]
    diffs = [i for i in targets if i.state == DIFF]
    if mode == "check" and diffs:
        out(f"Teams に内容の違う同名ファイルが {len(diffs)} 件あるため、1件も送らずに止めました。")
        out("  内容を確かめてから、overwrite（既存のファイルを退避してから上書き）で実行してください。")
        _print_stats(out, started)
        out(f"ログ: {out.save(delivery.work_dir, f'send-{mode}', ts)}")
        return 1

    ensure_not_open(path)
    backup_root = delivery.work_dir / "_backup" / f"{ts}_{SEND_LABEL}"
    backup_root.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, backup_root / path.name)

    done = {NEW: 0, SAME: 0, DIFF: 0}
    failed: list[str] = []
    for it in targets:
        rec, dest, src, parts = it.rec, it.path, Path(it.rec.src), it.parts
        try:
            if it.state == DIFF:
                backup_file(dest, backup_root / "Teams", parts)
            if it.state != SAME:
                copy_verified(src, dest, make_dirs=False)  # 既存のフォルダにだけ置く
            _mark_sent(rec, src, parts, now)
            done[it.state] += 1
        except (OSError, CopyError) as e:
            rec.st_send = ST_NG
            failed.append(f"{_no(rec)} {_rel_of(it)}: {type(e).__name__}: {e}")

    summary, issues = refresh(records, cfg, delivery, [], confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)

    out(f"送りました: {NEW} {done[NEW]} 件、上書き（退避してから）{done[DIFF]} 件。{SAME}で済にしたもの {done[SAME]} 件")
    if done[DIFF]:
        out(f"上書き前の Teams のファイルの退避先: {backup_root / 'Teams'}")
    if failed:
        out(f"失敗して NG にした行: {len(failed)} 件")
        for f in failed:
            out(f"  {f}")
    no_folder = sum(1 for i in items if i.cat == CAT_NO_FOLDER)
    if no_folder:
        out(f"警告: Teams に送り先のフォルダがないため送らなかった行が {no_folder} 件あります（一覧の「{CAT_NO_FOLDER}」）")
    out(f"管理表を更新しました: {path}")
    out("\n".join(summary.lines))
    _print_stats(out, started)
    out(f"ログ: {out.save(delivery.work_dir, f'send-{mode}', ts)}")
    return 1 if failed else 0


# ---------------------------------------------------------------- pull

def returned_path(cfg, delivery: Delivery, parts: list[str]) -> Path:
    """取引先が返してくるファイルの場所（[exchange] return_mode による）。"""
    if cfg.exchange.return_mode == RETURN_DIR:
        return delivery.teams_root.joinpath(*parts[:-1], cfg.exchange.return_dir, parts[-1])
    return delivery.teams_root.joinpath(*parts)


def _src_changed(rec: Record, src: Path) -> bool:
    """送付したときから原本が変わったか（送付時のサイズ・更新日時と比べる）。"""
    return str(src.stat().st_size) != rec.send_size.strip() or _mtime_text(src) != rec.send_mtime.strip()


SRC_CHANGED_NOTE = "送付後に元ファイルが変わっている"


def classify_pull(records: list[Record], cfg, delivery: Delivery, issues: list[Issue],
                  now_ts: float | None = None, allow_changed_src: bool = False,
                  allow_unstamped: bool = False) -> list[Item]:
    """allow_changed_src: 送付後に原本が変わった行も取り込み対象にする（原本で直した分は返却ファイルで上書きされる）。
    allow_unstamped: 取引先の印影が足りないレビュー記録表も取り込み対象にする（取引先捺印は未のまま）。
    """
    now_ts = time.time() if now_ts is None else now_ts
    settle = cfg.exchange.settle_minutes * 60
    blocked = _blocked_ids(issues)
    items: list[Item] = []
    for r in records:
        if r.planned:  # まだファイルがない（警告シートの「未着」に出る）
            continue
        skip = _common_skip(r)
        if skip:
            items.append(skip)
            continue
        if r.st_partner == ST_DONE:
            items.append(Item(r, CAT_DONE))
            continue
        if r.st_send != ST_DONE:
            items.append(Item(r, CAT_NOT_SENT))
            continue
        parts = _parts(r, delivery)
        if not parts:
            items.append(Item(r, CAT_BAD_PATH, note=_bad_path_note(r, delivery)))
            continue
        path = returned_path(cfg, delivery, parts)
        if r.target == TARGET_MANUAL:
            items.append(Item(r, CAT_MANUAL, path=path, parts=parts))
            continue
        src = Path(r.src) if r.src else None
        reasons = list(blocked.get(r.id, []))
        if src is None or not src.is_file():
            if "元ファイルなし" not in reasons:
                reasons.append("元ファイルなし")
        if reasons:
            items.append(Item(r, CAT_BLOCKED, path=path, parts=parts, note="・".join(reasons)))
            continue
        if not path.is_file():
            items.append(Item(r, CAT_WAITING, path=path, parts=parts))
            continue
        try:
            if sha256_of(path) == sha256_of(src):
                note = "取り込み済み。取引先捺印を確かめて済にしてください" if r.pull_at else "送ったときのまま"
                items.append(Item(r, CAT_WAITING, path=path, parts=parts, note=note))
                continue
            if now_ts - path.stat().st_mtime < settle:
                items.append(Item(r, CAT_SYNCING, path=path, parts=parts, note=f"更新から {cfg.exchange.settle_minutes} 分経っていない"))
                continue
            reasons = []
            src_changed = _src_changed(r, src)
            if src_changed and not allow_changed_src:
                reasons.append(f"{SRC_CHANGED_NOTE}（手で確かめてください）")
            if is_editing(src):
                reasons.append("元ファイルが Excel で開かれている")
            if is_editing(path):
                reasons.append("Teams のファイルが Excel で開かれている")
        except OSError as e:
            items.append(Item(r, CAT_BLOCKED, path=path, parts=parts, note=f"読めない（{type(e).__name__}: {e}）"))
            continue
        if reasons:
            items.append(Item(r, CAT_BLOCKED, path=path, parts=parts, note="・".join(reasons)))
            continue
        notes = [f"{SRC_CHANGED_NOTE}。原本で直した分は上書きされる"] if src_changed else []
        if r.kind == KIND_RV:
            problems = partner_stamp_problems(path, cfg)
            if problems and not allow_unstamped:
                items.append(Item(r, CAT_UNSTAMPED, path=path, parts=parts,
                                  note="・".join(problems) + f"（{UNSTAMPED_HINT}）"))
                continue
            if problems:
                notes.append("・".join(problems) + "。取り込むが取引先捺印は未のまま")
        items.append(Item(r, CAT_PULL, path=path, parts=parts, note="。".join(notes)))
    return items


def print_pull_plan(items: list[Item], out: Output) -> None:
    by: dict[str, list[Item]] = {}
    for it in items:
        by.setdefault(it.cat, []).append(it)
    pull = by.get(CAT_PULL, [])
    out(f"取り込み対象（取引先から返ってきたファイル）: {len(pull)} 件")
    for it in pull[:MAX_LIST]:
        out(f"  {_no(it.rec)}  {it.rec.filename}  ← {it.path}" + (f"  （{it.note}）" if it.note else ""))
    if len(pull) > MAX_LIST:
        out(f"  …ほか {len(pull) - MAX_LIST} 件")
    _print_common(by, out, (CAT_UNSTAMPED, CAT_SYNCING, CAT_MANUAL, CAT_BAD_PATH, CAT_BLOCKED))
    waiting = by.get(CAT_WAITING, [])
    if waiting:
        out()
        out(f"{CAT_WAITING}: {len(waiting)} 件")
        for it in waiting[:MAX_LIST]:
            out(f"  {_no(it.rec)}  {it.rec.filename}" + (f"  （{it.note}）" if it.note else ""))
        if len(waiting) > MAX_LIST:
            out(f"  …ほか {len(waiting) - MAX_LIST} 件")
    out()
    out("飛ばした行:")
    for cat in (CAT_NOT_SENT, CAT_DONE, CAT_CHECK, CAT_EXCLUDE, CAT_NOT_NEEDED):
        _print_count(by, out, cat)


def partner_stamp_problems(path: Path | str, cfg) -> list[str]:
    """社外のレビュー記録表（FM 様式）で、取引先の印影が足りない枠（空なら、そろっている）。

    取引先は行ごとの「変更承認」「確認者」と、承認欄の「R責任者」を押す。
    押す欄（「-」でない欄）すべてと R責任者の枠に、文字か画像の印影（画像の中心が枠の中にあるもの）があればそろっている。
    枠からずれて押した印影・図形やグループにした印は数えられない。
    """
    try:
        res = read_review_table(path, cfg.review_table)
        if not res.readable or not res.has_table:
            return ["指摘の表が見つからない"]
        centers = [p.center for p in placed_pictures(path, res.sheet)]
    except Exception as e:  # 読めないときは、そろっているとはみなさない
        return [f"記録表を読めません（{type(e).__name__}）"]

    def pressed(text: str, rng) -> bool:
        return bool(text) or any(in_range(c, rng) for c in centers)

    problems = []
    slots = [s for r in res.findings for s in (r.change, r.confirm) if s is not None and s.required]
    empty = [s for s in slots if not pressed(s.mark, s.range)]
    if empty:
        problems.append(f"変更承認・確認者で印影のない枠 {len(empty)} 件")
    if len(res.approvals) != 1:
        problems.append(f"{SLOT_APPROVAL}の承認欄が{'見つからない' if not res.approvals else '複数あり、どれか決められない'}")
    elif not pressed(res.approval_texts[0] if res.approval_texts else "", res.approvals[0][1]):
        problems.append(f"{SLOT_APPROVAL}の枠に印影がない")
    return problems


def partner_stamp_state(rec: Record, cfg) -> tuple[str, str]:
    """取り込んだあとの取引先捺印のステータスと、その理由。

    レビュー記録表は、取引先の印影がそろっていれば済、足りなければ未のまま人が確かめる
    （ふだんは印影がそろったものだけを取り込むので、未になるのは pull-overwrite-force で取り込んだときだけ）。
    ドキュメント・チェックリストは、返ってきたことをもって済とする（仮）。
    """
    if rec.kind != KIND_RV:
        return ST_DONE, ""
    problems = partner_stamp_problems(rec.src, cfg)
    if problems:
        return ST_TODO, "・".join(problems) + "（枠からずれた印影は数えられないので、目で確かめて済にする）"
    return ST_DONE, ""


def run_pull(cfg, delivery: Delivery, mode: str, allow_changed_src: bool = False,
             allow_unstamped: bool = False) -> int:
    started = time.monotonic()
    reset_stats()
    _require_teams(delivery)
    out = Output()
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    for line in apply_redo(path, records, delivery.work_dir, save=mode != "list"):
        out(line)
    now = _now()
    _, issues = refresh(records, cfg, delivery, [], confirmed, now)
    items = classify_pull(records, cfg, delivery, issues, allow_changed_src=allow_changed_src,
                          allow_unstamped=allow_unstamped)

    also = [x for x, on in (("送付後に原本が変わった行", allow_changed_src), ("印影が足りない記録表", allow_unstamped)) if on]
    out(f"引き戻し（モード: {mode}）" + (f"（{'・'.join(also)}も取り込む）" if also else ""))
    out(f"管理表: {path}")
    out(f"Teams: {delivery.teams_root}（返し方: {cfg.exchange.return_mode}）")
    out()
    print_pull_plan(items, out)
    out()

    if mode == "list":
        out("※ list なので何も変更していません。取り込むときは overwrite で実行してください。")
        _print_stats(out, started)
        return 0

    ts = _stamp()
    targets = [i for i in items if i.cat == CAT_PULL]
    ensure_not_open(path)
    backup_root = delivery.work_dir / "_backup" / f"{ts}_{PULL_LABEL}"
    backup_root.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, backup_root / path.name)

    pulled: list[Item] = []
    unconfirmed: list[str] = []
    failed: list[str] = []
    for it in targets:
        rec, src = it.rec, Path(it.rec.src)
        try:
            backup_file(src, backup_root / "作業元", [rec.project, *rec.rel.split("/")])
            copy_verified(it.path, src)
        except (OSError, CopyError) as e:
            rec.st_partner = ST_NG
            failed.append(f"{_no(rec)} {rec.filename}: {type(e).__name__}: {e}")
            continue
        rec.pull_at = now
        rec.st_partner, why = partner_stamp_state(rec, cfg)
        if why:
            unconfirmed.append(f"{_no(rec)} {rec.filename}: {why}")
        pulled.append(it)

    summary, issues = refresh(records, cfg, delivery, [], confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)

    out(f"取り込みました: {len(pulled)} 件（取引先捺印を済にしたもの {len(pulled) - len(unconfirmed)} 件）")
    if pulled:
        out(f"上書き前の原本の退避先: {backup_root / '作業元'}")
    changed = [it for it in pulled if SRC_CHANGED_NOTE in it.note]
    if changed:
        out(f"送付後に原本が変わっていたが取り込んだ行: {len(changed)} 件（原本で直した分は上の退避先に残っています）")
        for it in changed:
            out(f"  {_no(it.rec)} {it.rec.filename}")
    if unconfirmed:
        out(f"取り込んだが、取引先捺印を未のままにした行: {len(unconfirmed)} 件")
        for u in unconfirmed:
            out(f"  {u}")
    if failed:
        out(f"失敗して NG にした行: {len(failed)} 件")
        for f in failed:
            out(f"  {f}")
    out(f"管理表を更新しました: {path}")
    out("\n".join(summary.lines))
    _print_stats(out, started)
    out(f"ログ: {out.save(delivery.work_dir, f'pull-{mode}', ts)}")
    return 1 if failed else 0
