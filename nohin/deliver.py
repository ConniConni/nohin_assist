"""④ 納品コピー（deliver）と、納品コピーのバックアップからの復元（restore）。

- list: 一覧を出すだけ。作業元・納品先・管理表のどれも変更しない（ログも書かない）。
- check: 内容の違う同名ファイルが1件でもあれば、1件もコピーせずに止める。
- overwrite: 内容の違う既存ファイルを _backup に退避してから上書きする。
作業元の原本は読むだけで、restore も含めて一切書き込まない。

delivery.toml に own_teams_root（自社の Teams）があれば、納品先と同じファイルを自社の Teams にも置く。
- 置き場所は管理表の「自社Teams(相対)」（空なら納品先(相対)の dest_dir を own_teams_dir に置き換える）。
- 自社の Teams のフォルダは作らない。なければその行は納品先にもコピーせず、警告する。
- 内容の違う同名ファイルの扱い（check で止める・overwrite で退避して上書き）は納品先と同じ。
- 納品先と自社の Teams の両方に置けたら「納品コピー」を済にする。
- restore が戻すのは納品先だけ（自社の Teams は戻さない）。

config.toml に deliver.excel_view_script（社内の VBA）があれば、納品先に置いた Excel の表示
（倍率 100%・A1）を整える（excel_view.py）。
- コピーし終えてから、整っていない Excel だけを VBA に1回で渡す。整ったかは xlsx の中を読んで確かめ、
  整っていないように見えれば注意を出す（VBA を呼べなかったときだけ NG）。
- 自社の Teams には、整えたあとの納品先のファイルを置く。
- 整えた納品先は原本と中身が違うので、整えたあとのハッシュを「納品先ハッシュ」に残す。
  「ハッシュ」は原本のハッシュのまま（納品後に原本が変わったかを見るため）。次の deliver では、
  原本が「ハッシュ」と同じで、納品先が「納品先ハッシュ」と同じなら「同じ内容」とみなす。
"""

from __future__ import annotations

import shutil
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from .config import ConfigError, Delivery
from .excel_view import ViewScriptError, check_runnable, is_excel, needs_fix, run_script, view_problems
from .fileops import (STATS, CopyError, backup_file, copy_verified, dest_parts, dest_path, is_editing,
                      missing_folder_note, norm_key, own_teams_parts, reset_stats, sha256_of, suggest_dest_rel)
from .manifest import ensure_not_open, read_manifest, save_manifest
from .redo import apply_redo, restamp_hint, stamp_redo_choice
from .model import (LEVEL_ERROR, STATUS_HEADERS, STATUS_KEYS, ST_DONE, ST_NA, ST_NG, ST_TODO, TARGET_AUTO,
                    TARGET_CHECK, TARGET_EXCLUDE, TARGET_MANUAL, Issue, Record)
from .refresh import refresh

MODES = ("list", "check", "overwrite")
MAX_LIST = 30
BACKUP_LABEL = "納品コピー"
OWN_BACKUP_DIR = "自社Teams"  # _backup/<日時>_納品コピー/ の下で、自社の Teams から退避したファイルを置くフォルダ
RESTORE_LABEL = "restore"
BLOCKING_CATEGORIES = ("納品先衝突", "元ファイルなし")
PREREQ_KEYS = STATUS_KEYS[:-1]  # 納品コピーより前の工程

# 分類
CAT_COPY = "コピー対象"
CAT_MANUAL = "手で配置"
CAT_NO_DEST = "納品先が空"
CAT_BAD_DEST = "納品先が不正"
CAT_NO_OWN_FOLDER = "自社 Teams にフォルダなし"
CAT_BLOCKED = "コピーできない"
CAT_PENDING = "前の工程が未"
CAT_CHECK = "要確認"
CAT_NOT_NEEDED = "納品コピーが不要"
CAT_EXCLUDE = "除外"

# 納品先の状態
NEW, SAME, DIFF = "新規", "同じ内容", "内容が違う"


@dataclass
class Item:
    rec: Record
    cat: str
    state: str = ""           # NEW / SAME / DIFF（コピー対象・手で配置）
    dest: Path | None = None
    note: str = ""            # 理由・候補など
    hash: str = ""            # SAME のときの原本のハッシュ
    own: Path | None = None   # 自社の Teams に置くファイル（own_teams_root がなければ None）
    own_parts: list[str] | None = None
    own_state: str = ""       # NEW / SAME / DIFF（自社の Teams）

    @property
    def differs(self) -> bool:
        """納品先か自社の Teams に、内容の違う同名ファイルがある。"""
        return self.state == DIFF or self.own_state == DIFF


@dataclass
class Output:
    """画面に出し、同じ内容をログにも残す。"""
    lines: list[str] = field(default_factory=list)

    def __call__(self, text: str = "") -> None:
        print(text)
        self.lines.append(text)

    def save(self, work_dir: Path, label: str, ts: str) -> Path:
        path = work_dir / "_log" / f"{label}_{ts}.txt"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("\n".join(self.lines) + "\n", encoding="utf-8")
        return path


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def _stamp() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")


def _require_dest(delivery: Delivery) -> Path:
    if delivery.dest_root is None:
        raise ConfigError(f"delivery.toml の [delivery] に dest_root（納品先のフォルダ）を書いてください: {delivery.path}")
    return delivery.dest_root


def _no(rec: Record) -> str:
    return f"No.{rec.no}" if rec.no is not None else "No.-"


# ---------------------------------------------------------------- 分類

def _dest_state(src: Path, dest: Path, rec: Record) -> tuple[str, str]:
    """(NEW / SAME / DIFF, SAME のときの原本のハッシュ)。

    VBA で表示を整えた納品先は原本と中身が違う。原本が納品コピーしたとき（ハッシュ）のままで、
    納品先が整えたあと（納品先ハッシュ）のままなら、同じ内容とみなす。
    """
    if not dest.is_file():
        return NEW, ""
    h, hs = sha256_of(dest), sha256_of(src)
    if h == hs or (rec.dest_hash and h == rec.dest_hash and hs == rec.copy_hash):
        return SAME, hs
    return DIFF, ""


def _changed_after_copy(r: Record, src: Path) -> bool:
    """納品コピーが済の、捺印が要る行で、原本が納品コピーしたときから変わったか。

    捺印をやり直さずに置き直すと、押していない版が納品されるので、overwrite でも置き直さない。
    捺印の要らない行（チェックリストなど）は、今までどおり置き直せる。
    """
    if r.st_copy != ST_DONE or not r.copy_hash or not stamp_redo_choice(r):
        return False
    try:
        return sha256_of(src) != r.copy_hash
    except OSError:
        return False


def classify_rows(records: list[Record], cfg, delivery: Delivery, issues: list[Issue]) -> list[Item]:
    """管理表の各行を、コピーするか・なぜ飛ばすかに分ける（records は enrich 済み）。"""
    blocked: dict[str, list[str]] = {}
    for i in issues:
        if i.level == LEVEL_ERROR and i.category in BLOCKING_CATEGORIES:
            for rid in i.row_ids:
                blocked.setdefault(rid, []).append(i.category)
    items: list[Item] = []
    for r in records:
        if r.planned:  # まだファイルがない（警告シートの「未着」に出る）
            continue
        if r.target == TARGET_EXCLUDE:
            items.append(Item(r, CAT_EXCLUDE))
            continue
        if r.target == TARGET_CHECK:
            items.append(Item(r, CAT_CHECK))
            continue
        if r.target not in (TARGET_AUTO, TARGET_MANUAL):
            items.append(Item(r, CAT_BLOCKED, note=f"対象の値「{r.target}」が不正"))
            continue
        if r.st_copy == ST_NA:
            items.append(Item(r, CAT_NOT_NEEDED))
            continue
        parts = dest_parts(r, delivery)
        src = Path(r.src) if r.src else None
        if parts is None:
            items.append(Item(r, CAT_BAD_DEST, note=r.dest_rel))
            continue
        if not parts:
            cat = CAT_MANUAL if r.target == TARGET_MANUAL else CAT_NO_DEST
            sug = suggest_dest_rel(r, cfg, delivery)
            items.append(Item(r, cat, note=f"候補: {sug}" if sug else "候補なし"))
            continue
        dest = delivery.dest_root.joinpath(*parts)
        if r.target == TARGET_MANUAL:
            it = Item(r, CAT_MANUAL, dest=dest)
            if not dest.is_file():
                it.state = "なし"
            elif src is not None and src.is_file():
                try:
                    it.state = _dest_state(src, dest, r)[0]
                except OSError as e:
                    it.state, it.note = "読めない", type(e).__name__
            else:
                it.state = "あり（元ファイルなし）"
            items.append(it)
            continue
        pending = [STATUS_HEADERS[k] for k in PREREQ_KEYS if getattr(r, k) not in (ST_DONE, ST_NA)]
        if pending:
            items.append(Item(r, CAT_PENDING, note="・".join(pending)))
            continue
        reasons = list(blocked.get(r.id, []))
        if src is None or not src.is_file():
            if "元ファイルなし" not in reasons:
                reasons.append("元ファイルなし")
        elif _changed_after_copy(r, src):
            reasons.append(f"納品後に原本が変わった（{restamp_hint(r)}）")
        elif is_editing(src):
            reasons.append("元ファイルが Excel で開かれている")
        if reasons:
            items.append(Item(r, CAT_BLOCKED, dest=dest, note="・".join(reasons)))
            continue
        it = Item(r, CAT_COPY, dest=dest)
        if delivery.own_teams_root is not None and not _classify_own(it, src, delivery):
            items.append(it)
            continue
        try:
            it.state, it.hash = _dest_state(src, dest, r)
            if it.own is not None:
                it.own_state = _dest_state(src, it.own, r)[0]
        except OSError as e:
            items.append(Item(r, CAT_BLOCKED, dest=dest, note=f"読めない（{type(e).__name__}: {e}）"))
            continue
        items.append(it)
    return items


def _classify_own(it: Item, src: Path, delivery: Delivery) -> bool:
    """自社の Teams の置き場所を決める。置けなければ it の分類と理由を書き換えて False を返す。"""
    r, root = it.rec, delivery.own_teams_root
    parts = own_teams_parts(r, delivery)
    if not parts:
        own_dir = "/".join(delivery.project(r.project).own_teams_prefix)
        it.cat, it.note = CAT_BLOCKED, (f"自社Teams(相対) {r.own_teams_rel} が不正（先頭が自社 Teams のフォルダ「{own_dir}」と違う。"
                                        "列を直すか、collect --new で作り直す）")
        return False
    own = root.joinpath(*parts)
    if not own.parent.is_dir():
        it.cat, it.note = CAT_NO_OWN_FOLDER, missing_folder_note(root, parts)
        return False
    if own.is_file() and is_editing(own):
        it.cat, it.note = CAT_BLOCKED, "自社 Teams のファイルが Excel で開かれている"
        return False
    it.own, it.own_parts = own, parts
    return True


# ---------------------------------------------------------------- 表示

def print_plan(items: list[Item], out: Output) -> None:
    by: dict[str, list[Item]] = {}
    for it in items:
        by.setdefault(it.cat, []).append(it)
    copy = by.get(CAT_COPY, [])
    own = any(i.own is not None for i in copy)
    counts = {s: sum(1 for i in copy if i.state == s) for s in (NEW, SAME, DIFF)}
    out(f"コピー対象（自動）: {len(copy)} 件")
    out(f"  納品先: {NEW} {counts[NEW]} 件 / {SAME} {counts[SAME]} 件 / {DIFF} {counts[DIFF]} 件")
    if own:
        oc = {s: sum(1 for i in copy if i.own_state == s) for s in (NEW, SAME, DIFF)}
        out(f"  自社 Teams: {NEW} {oc[NEW]} 件 / {SAME} {oc[SAME]} 件 / {DIFF} {oc[DIFF]} 件")
    for it in [i for i in copy if i.differs]:
        where = "・".join(w for w, st in (("納品先", it.state), ("自社 Teams", it.own_state)) if st == DIFF)
        out(f"  {_no(it.rec)}  {it.rec.dest_rel}  → {DIFF}（{where}に違う内容の同名ファイルがあります）")
    news = [i for i in copy if not i.differs and NEW in (i.state, i.own_state)]
    for it in news[:MAX_LIST]:
        detail = f"納品先 {it.state}・自社 Teams {it.own_state}" if it.own is not None else NEW
        out(f"  {_no(it.rec)}  {it.rec.dest_rel}  → {detail}")
    if len(news) > MAX_LIST:
        out(f"  …ほか {len(news) - MAX_LIST} 件")

    no_folder = by.get(CAT_NO_OWN_FOLDER, [])
    if no_folder:
        out()
        out(f"警告: {CAT_NO_OWN_FOLDER}（置き場所のフォルダがないため、納品先にもコピーしません。フォルダは作りません）: {len(no_folder)} 件")
        out("  管理表の「自社Teams(相対)」か delivery.toml の own_teams_dir を、既存のフォルダに合わせてください。")
        for it in no_folder:
            out(f"  {_no(it.rec)}  {it.rec.filename}  {it.note}")

    manual = by.get(CAT_MANUAL, [])
    if manual:
        out()
        out(f"手で配置（手動）: {len(manual)} 件")
        for it in manual:
            if it.dest is None:
                out(f"  {_no(it.rec)}  {it.rec.filename}  納品先(相対)が空です")
                out(f"         {it.note}")
            else:
                out(f"  {_no(it.rec)}  {it.rec.filename}  納品先: {it.state}" + (f"（{it.note}）" if it.note else ""))

    for cat, title in ((CAT_NO_DEST, "納品先(相対)が空（自動）"), (CAT_BAD_DEST, "納品先(相対)が不正（案件の納品先のフォルダの外を指している）"),
                       (CAT_BLOCKED, "コピーできない")):
        rows = by.get(cat, [])
        if not rows:
            continue
        out()
        out(f"{title}: {len(rows)} 件")
        for it in rows:
            out(f"  {_no(it.rec)}  {it.rec.filename}  {it.note}")

    out()
    out("飛ばした行:")
    pending = by.get(CAT_PENDING, [])
    shown = f"（最初の{MAX_LIST}件を表示）" if len(pending) > MAX_LIST else ""
    out(f"  {CAT_PENDING} {len(pending)} 件{shown}")
    for it in pending[:MAX_LIST]:
        out(f"    {_no(it.rec)}  {it.rec.filename}  （未: {it.note}）")
    check = by.get(CAT_CHECK, [])
    out(f"  {CAT_CHECK} {len(check)} 件" + ("  " + "、".join(f"{_no(i.rec)} {i.rec.filename}" for i in check) if check else ""))
    out(f"  {CAT_EXCLUDE} {len(by.get(CAT_EXCLUDE, []))} 件")
    if by.get(CAT_NOT_NEEDED):
        out(f"  {CAT_NOT_NEEDED} {len(by[CAT_NOT_NEEDED])} 件")


def _print_stats(out: Output, started: float) -> None:
    out(f"処理時間: {time.monotonic() - started:.1f} 秒（ハッシュを計算したファイル: {STATS.files} 件・"
        f"合計 {STATS.bytes / 1024 / 1024:.1f} MB）")


# ---------------------------------------------------------------- deliver

def _mark_done(rec: Record, h: str, dest_h: str, now: str) -> None:
    rec.st_copy, rec.copy_at, rec.copy_hash, rec.dest_hash = ST_DONE, now, h, dest_h


def _place_own(it: Item, src: Path, backup_root: Path, recheck: bool = False) -> None:
    """自社の Teams に置く。既存のフォルダにだけ置き、内容の違うファイルは退避してから上書きする。

    recheck なら、置くファイル（VBA で整え直した納品先）と比べ直してから置く。
    """
    rec, own = it.rec, it.own
    if recheck:
        it.own_state = NEW if not own.is_file() else (SAME if sha256_of(own) == sha256_of(src) else DIFF)
    if it.own_state == DIFF:
        if is_editing(own):
            raise CopyError("自社 Teams のファイルが Excel で開かれています（納品先はコピー済み）")
        backup_file(own, backup_root / OWN_BACKUP_DIR, it.own_parts)
    if it.own_state != SAME:
        try:
            copy_verified(src, own, make_dirs=False)
        except (OSError, CopyError) as e:
            raise CopyError(f"自社 Teams に置けません（納品先はコピー済み）: {e}") from e
    if not rec.own_teams_rel.strip():
        rec.own_teams_rel = "/".join(it.own_parts)


def _wants_view_fix(it: Item, path: Path) -> bool:
    """VBA に渡すか。path はコピーする行なら原本（list のとき）か納品先、同じ内容の行なら納品先。

    コピーし直す行（新規・内容が違う）は、整っていないか中を読めない形式（xls）なら渡す。
    同じ内容の行は、まだ VBA を通していない（納品先ハッシュが空）xlsx・xlsm で、整っていないときだけ渡す
    （xls や、VBA のあとも整わなかったファイルを、deliver のたびに渡さないため）。
    """
    if not is_excel(path):
        return False
    try:
        if it.state != SAME:
            return needs_fix(path)
        return not it.rec.dest_hash and bool(view_problems(path))
    except OSError:
        return it.state != SAME


def _print_view_plan(items: list[Item], out: Output) -> None:
    """VBA に渡す見込みの件数を出す（コピーできる行だけ）。"""
    n = sum(1 for it in items if it.cat == CAT_COPY
            and _wants_view_fix(it, it.dest if it.state == SAME else Path(it.rec.src)))
    out(f"Excel の表示（倍率 100%・A1）を VBA で整える見込み: {n} 件")


def _fix_views(script: Path, placed: list[tuple[Item, str]], out: Output
               ) -> tuple[list[tuple[Item, str]], set[str], list[str], list[str]]:
    """納品先の Excel のうち整っていないものを VBA で整える。

    戻り値: (このあと自社 Teams に置き・記録する行, VBA に渡した行の ID, 失敗の一覧, 注意の一覧)。
    VBA を呼べなかったときだけ、渡した行を NG にする。VBA のあとも整っていないように見える行は、
    注意を出して進める（NG にすると、整え直した納品先が原本と違うため、次の check が毎回止まる）。
    """
    todo = [(it, h) for it, h in placed if _wants_view_fix(it, it.dest)]
    if not todo:
        out("Excel の表示（倍率 100%・A1）: 整える必要のあるファイルはありませんでした")
        return placed, set(), [], []
    out(f"Excel の表示（倍率 100%・A1）を VBA で整えます: {len(todo)} 件（VBA のメッセージを閉じるまで待ちます）")
    try:
        result = run_script(script, [it.dest for it, _ in todo])
    except ViewScriptError as e:
        ids = {it.rec.id for it, _ in todo}
        for it, _ in todo:
            it.rec.st_copy = ST_NG
        return ([(it, h) for it, h in placed if it.rec.id not in ids], set(),
                [f"{_no(it.rec)} {it.rec.dest_rel}: 表示を整えられません: {e}" for it, _ in todo], [])
    warns: list[str] = []
    if any(result.exit_codes):
        warns.append(f"VBA の終了コードが 0 ではありません: {result.exit_codes}")
    for it, _ in todo:
        try:
            problems = view_problems(it.dest)
        except OSError as e:
            problems = [f"読めない（{type(e).__name__}）"]
        if problems:
            warns.append(f"{_no(it.rec)} {it.rec.dest_rel}: VBA のあとも表示が整っていないように見えます（"
                         + "、".join(problems[:3]) + ("…" if len(problems) > 3 else "") + "）")
    return placed, {it.rec.id for it, _ in todo}, [], warns


def run_deliver(cfg, delivery: Delivery, mode: str) -> int:
    started = time.monotonic()
    reset_stats()
    _require_dest(delivery)
    out = Output()
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    for line in apply_redo(path, records, delivery.work_dir, save=mode != "list"):
        out(line)
    now = _now()
    _, issues = refresh(records, cfg, delivery, [], confirmed, now)
    items = classify_rows(records, cfg, delivery, issues)

    out(f"納品コピー（モード: {mode}）")
    out(f"管理表: {path}")
    out(f"納品先: {delivery.dest_root}")
    if delivery.own_teams_root is not None:
        out(f"自社 Teams: {delivery.own_teams_root}")
    out()
    print_plan(items, out)
    out()

    script = cfg.excel_view_script
    if script is not None:
        _print_view_plan(items, out)
        out()

    if mode == "list":
        out("※ list なので何も変更していません。コピーするときは check か overwrite で実行してください。")
        _print_stats(out, started)
        return 0

    ts = _stamp()
    targets = [i for i in items if i.cat == CAT_COPY]
    diffs = [i for i in targets if i.differs]
    if mode == "check" and diffs:
        out(f"納品先か自社 Teams に内容の違う同名ファイルが {len(diffs)} 件あるため、1件もコピーせずに止めました。")
        out("  内容を確かめてから、overwrite（既存のファイルを退避してから上書き）で実行してください。")
        _print_stats(out, started)
        out(f"ログ: {out.save(delivery.work_dir, f'deliver-{mode}', ts)}")
        return 1

    ensure_not_open(path)  # 結果を記録できないのにコピーだけ進まないよう、先に確かめる
    if script is not None:
        try:
            check_runnable(script)
        except ViewScriptError as e:
            raise ConfigError(str(e)) from e
    backup_root = delivery.work_dir / "_backup" / f"{ts}_{BACKUP_LABEL}"
    backup_root.mkdir(parents=True, exist_ok=True)
    shutil.copy2(path, backup_root / path.name)

    done = {NEW: 0, SAME: 0, DIFF: 0}
    own_done = {NEW: 0, SAME: 0, DIFF: 0}
    failed: list[str] = []
    skipped: list[str] = []

    # 1. 納品先にコピーする（自社の Teams と管理表の記録は、表示を整えてから）
    placed: list[tuple[Item, str]] = []  # (行, 原本のハッシュ)
    for it in targets:
        rec, dest = it.rec, it.dest
        src = Path(rec.src)
        if it.state == DIFF and is_editing(dest):
            skipped.append(f"{_no(rec)} {rec.dest_rel}（納品先が Excel で開かれています）")
            continue
        try:
            if it.state == SAME:
                h = it.hash
            elif it.state == NEW:
                h = copy_verified(src, dest)
            else:
                saved = backup_file(dest, backup_root, dest_parts(rec, delivery))
                rec.backup = str(saved)
                h = copy_verified(src, dest)
            placed.append((it, h))
        except (OSError, CopyError) as e:
            rec.st_copy = ST_NG
            failed.append(f"{_no(rec)} {rec.dest_rel}: {type(e).__name__}: {e}")

    # 2. 納品先の Excel の表示を整える（VBA）
    fixed: set[str] = set()
    view_warns: list[str] = []
    if script is not None:
        placed, fixed, view_failed, view_warns = _fix_views(script, placed, out)
        failed += view_failed

    # 3. 自社の Teams に置き、管理表に記録する
    for it, h in placed:
        rec, dest = it.rec, it.dest
        src = Path(rec.src)
        try:
            # 整えた行と、前に整えた納品先が「同じ内容」の行は、納品先のハッシュを残す（原本と同じなら空）
            dest_h = sha256_of(dest) if rec.id in fixed or (it.state == SAME and rec.dest_hash) else ""
            if dest_h == h:
                dest_h = ""
            if it.own is not None:
                _place_own(it, dest if script is not None else src, backup_root, recheck=rec.id in fixed)
                own_done[it.own_state] += 1
            unchanged = it.state == SAME and it.own_state in ("", SAME) and rec.id not in fixed
            if not (unchanged and rec.st_copy == ST_DONE and rec.copy_hash == h and rec.dest_hash == dest_h):
                _mark_done(rec, h, dest_h, now)
            done[it.state] += 1
        except (OSError, CopyError) as e:
            rec.st_copy = ST_NG
            failed.append(f"{_no(rec)} {rec.dest_rel}: {type(e).__name__}: {e}")

    summary, issues = refresh(records, cfg, delivery, [], confirmed, now)
    save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)

    out(f"コピーしました: {NEW} {done[NEW]} 件、上書き（退避してから）{done[DIFF]} 件。"
        f"{SAME}で済にしたもの {done[SAME]} 件")
    if delivery.own_teams_root is not None:
        out(f"自社 Teams: {NEW} {own_done[NEW]} 件、上書き（退避してから）{own_done[DIFF]} 件、{SAME} {own_done[SAME]} 件")
    if done[DIFF] or own_done[DIFF]:
        out(f"上書き前のファイルの退避先: {backup_root}（自社 Teams の分は {OWN_BACKUP_DIR}\\ の下）")
    no_folder = sum(1 for i in items if i.cat == CAT_NO_OWN_FOLDER)
    if no_folder:
        out(f"警告: 自社 Teams に置き場所のフォルダがないため、コピーしなかった行が {no_folder} 件あります（一覧の「{CAT_NO_OWN_FOLDER}」）")
    if view_warns:
        out(f"注意: Excel の表示（倍率 100%・A1）: {len(view_warns)} 件（納品先を開いて確かめてください。"
            "「納品コピー」は済にしています）")
        for w in view_warns:
            out(f"  {w}")
    for s in skipped:
        out(f"  飛ばした: {s}")
    if failed:
        out(f"失敗して NG にした行: {len(failed)} 件")
        for f in failed:
            out(f"  {f}")
    out(f"管理表を更新しました: {path}")
    out("\n".join(summary.lines))
    _print_stats(out, started)
    out(f"ログ: {out.save(delivery.work_dir, f'deliver-{mode}', ts)}")
    return 1 if failed else 0


# ---------------------------------------------------------------- restore

def _is_deliver_backup(backup: Path, delivery: Delivery, parts: list[str]) -> bool:
    """backup が <work_dir>/_backup/<ts>_納品コピー/<納品先(相対)> であるか。"""
    try:
        rel = backup.resolve().relative_to((delivery.work_dir / "_backup").resolve())
    except ValueError:
        return False
    return (len(rel.parts) >= 2 and rel.parts[0].endswith(f"_{BACKUP_LABEL}")
            and norm_key("/".join(rel.parts[1:])) == norm_key("/".join(parts)))


def run_restore(cfg, delivery: Delivery, nos: list[int]) -> int:
    started = time.monotonic()
    reset_stats()
    _require_dest(delivery)
    out = Output()
    path = delivery.manifest_path
    records, confirmed = read_manifest(path)
    by_no = {r.no: r for r in records}
    ensure_not_open(path)
    ts = _stamp()
    keep_root = delivery.work_dir / "_backup" / f"{ts}_{RESTORE_LABEL}"
    out(f"納品コピーのバックアップから戻します: {', '.join(f'No.{n}' for n in nos)}")

    todo: list[tuple[Record, Path, list[str], Path]] = []
    refused: list[str] = []
    for n in nos:
        rec = by_no.get(n)
        if rec is None:
            refused.append(f"No.{n}: 管理表にありません")
            continue
        parts = dest_parts(rec, delivery)
        dest = dest_path(delivery, rec)
        if not parts or dest is None:
            refused.append(f"No.{n}: 納品先(相対)が空か不正です")
            continue
        if not rec.backup.strip():
            refused.append(f"No.{n}: バックアップがありません（新規でコピーした行は戻せません。"
                           "間違えて置いた場合は、納品先のファイルを手で消して納品コピーを「未」に戻してください）")
            continue
        backup = Path(rec.backup)
        if not _is_deliver_backup(backup, delivery, parts):
            refused.append(f"No.{n}: 納品コピーのバックアップではないため戻しません: {backup}")
            continue
        if not backup.is_file():
            refused.append(f"No.{n}: バックアップのファイルが見つかりません: {backup}")
            continue
        if is_editing(dest):
            refused.append(f"No.{n}: 納品先が Excel で開かれています: {rec.dest_rel}")
            continue
        todo.append((rec, dest, parts, backup))

    failed: list[str] = []
    restored = 0
    if todo:
        keep_root.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, keep_root / path.name)
    for rec, dest, parts, backup in todo:
        try:
            kept = backup_file(dest, keep_root, parts) if dest.is_file() else None
            copy_verified(backup, dest)
            rec.st_copy, rec.copy_at, rec.copy_hash, rec.dest_hash = ST_TODO, "", "", ""
            rec.backup = str(kept) if kept else ""
            restored += 1
            out(f"  {_no(rec)} 戻しました: {rec.dest_rel}")
        except (OSError, CopyError) as e:
            failed.append(f"{_no(rec)} {rec.dest_rel}: {type(e).__name__}: {e}")

    for x in refused:
        out(f"  戻さなかった: {x}")
    for x in failed:
        out(f"  失敗: {x}")
    if todo:
        summary, issues = refresh(records, cfg, delivery, [], confirmed, _now())
        save_manifest(path, records, issues, summary.rows, confirmed, request=summary.request)
        out(f"{restored} 件を戻し、納品コピーを「未」にしました。戻す前の納品先のファイル: {keep_root}")
        out(f"管理表を更新しました: {path}")
    else:
        out("戻せる行がないため、何も変更していません。")
    _print_stats(out, started)
    out(f"ログ: {out.save(delivery.work_dir, 'restore', ts)}")
    return 1 if (refused or failed) else 0
