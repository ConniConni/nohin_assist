"""シナリオテスト用のデータを作る（自動テストと、会社 PC での手順書の両方で使う）。

    python -m tests.scenario_data scenario                     # scenario/ に実際に近い納品（standard）を作る
    python -m tests.scenario_data scenario --pattern basic     # ほかのパターン（docs/シナリオテスト.md のデータパターン）
    python -m tests.scenario_data scenario --partner-return    # 送ったファイルを、取引先が押して返したことにする

デモ（tests/dummy.py の make_demo）は判定の例外を集めたデータで、通しでは「完了」にならない。
こちらは、規則どおりで、納品1回分を最後（report の「判定: 完了」）まで通せるデータにする。
データパターンの一覧は docs/シナリオテスト.md にある。

standard（make_standard）: 3案件・アイテム混在・工程は案件ごと・レビュー複数回（下の STANDARD を参照）。
basic（make_scenario）: 小さな1案件。そのシナリオで見ることだけを速く流す。

basic で作るもの（案件S。工程は 040 と 060 の2つ）:
  040.設計   機能設計書_S.xlsx                        自社捺印（手）・取引先捺印
             成果物/内部Rv/レビュー記録表(社内)(1回目)  指摘2件（完了）→ stamp で押す
             成果物/外部Rv/レビュー記録表(社外)(1回目)  指摘2件（完了）→ 指摘展開・取引先捺印
             成果物/内部Rv・外部Rv/チェックリスト        納品コピーだけ
  060.UD作成 単体試験仕様書_S.xlsx                     自社捺印（手）だけ
             成果物/内部Rv/レビュー記録表(社内)(1回目)  指摘なし → R責任者だけを実施日で押す（planned なら置かない）
             成果物/内部Rv/チェックリスト                納品コピーだけ
フォルダ: src（作業元）・teams（顧客の Teams）・own_teams（自社の Teams）・dest（納品先）・work（管理表）
Teams のフォルダはあらかじめ作っておく（ツールは Teams のフォルダを作らない）。
"""

from __future__ import annotations

import argparse
import re
import shutil
from pathlib import Path

from openpyxl import Workbook

from tests.dummy import COMPLETE, DOCS, FOLDERS, ROOT, Finding, cl_name, rv_name, write_review_record

PROJECT = "案件S"
TAG = "S"
HANDLER, APPROVER, DEPARTMENT = "佐藤", "山田", "開発部"

DOC_DESIGN = "機能設計書_S.xlsx"
DOC_UT = "単体試験仕様書_S.xlsx"
RV_IN_040 = rv_name("040", "社内", 1, TAG)
RV_EX_040 = rv_name("040", "社外", 1, TAG)
RV_IN_060 = rv_name("060", "社内", 1, TAG)
CL_IN_040 = cl_name("040", "社内", 1, TAG)
CL_EX_040 = cl_name("040", "社外", 1, TAG)
CL_IN_060 = cl_name("060", "社内", 1, TAG)
# doc_stamp のパターンだけ: 070（単体試験の消化）の成績書と、その社内レビュー
DOC_UR = "単体試験成績書_S.xlsx"
RV_IN_070 = rv_name("070", "社内", 1, TAG)
CL_IN_070 = cl_name("070", "社内", 1, TAG)
# 設計書の更新履歴の版（更新日付, Ver, 更新者）
HISTORY = [("2026/11/20", "1.0", HANDLER), ("2026/12/9", "1.1", HANDLER)]


def rv_dir(code: str, side: str) -> str:
    return f"{FOLDERS[code]}/成果物/{'内部Rv' if side == '社内' else '外部Rv'}"


# 作業元の相対パス（src/案件S からの相対）
SRC = {
    DOC_DESIGN: f"{FOLDERS['040']}/{DOC_DESIGN}",
    DOC_UT: f"{FOLDERS['060']}/{DOC_UT}",
    RV_IN_040: f"{rv_dir('040', '社内')}/{RV_IN_040}",
    RV_EX_040: f"{rv_dir('040', '社外')}/{RV_EX_040}",
    RV_IN_060: f"{rv_dir('060', '社内')}/{RV_IN_060}",
    CL_IN_040: f"{rv_dir('040', '社内')}/{CL_IN_040}",
    CL_EX_040: f"{rv_dir('040', '社外')}/{CL_EX_040}",
    CL_IN_060: f"{rv_dir('060', '社内')}/{CL_IN_060}",
    DOC_UR: f"{FOLDERS['070']}/{DOC_UR}",
    RV_IN_070: f"{rv_dir('070', '社内')}/{RV_IN_070}",
    CL_IN_070: f"{rv_dir('070', '社内')}/{CL_IN_070}",
}
# 期待するステータス（指摘展開, 自社捺印, 取引先送付, 取引先捺印, 納品コピー）
INITIAL = {
    DOC_DESIGN: ("不要", "未", "未", "未", "未"),
    DOC_UT: ("不要", "未", "不要", "不要", "未"),
    RV_IN_040: ("不要", "未", "不要", "不要", "未"),
    RV_EX_040: ("未", "不要", "未", "未", "未"),
    RV_IN_060: ("不要", "未", "不要", "不要", "未"),
    CL_IN_040: ("不要", "不要", "不要", "不要", "未"),
    CL_EX_040: ("不要", "不要", "不要", "不要", "未"),
    CL_IN_060: ("不要", "不要", "不要", "不要", "未"),
}
PARTNER = (DOC_DESIGN, RV_EX_040)   # 取引先捺印が要る（Teams で受け渡す）ファイル


def teams_rel(name: str) -> str:
    """顧客の Teams・自社の Teams・納品先での相対パス（案件フォルダからの相対）。記録表とチェックリストは 成果物 の直下。"""
    src = SRC[name]
    code_dir = src.split("/")[0]
    return f"{code_dir}/{name}" if src.count("/") == 1 else f"{code_dir}/成果物/{name}"


def write_book(p: Path, text: str) -> Path:
    """Excel で開ける小さな xlsx（ドキュメント・チェックリストの代わり。会社 PC で人が開いて直せるように）。"""
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    wb.active.title = "表紙"
    wb.active["B2"] = text
    wb.save(p)
    return p


def _write_config(out: Path, *, return_dir: bool = False) -> None:
    cfg = (ROOT / "config.example.toml").read_text(encoding="utf-8")
    cfg = re.sub(r'(?m)^handler = ""', f'handler = "{HANDLER}"', cfg)
    cfg = re.sub(r'(?m)^approver = ""', f'approver = "{APPROVER}"', cfg)
    cfg = re.sub(r'(?m)^department = ""', f'department = "{DEPARTMENT}"', cfg)
    if return_dir:
        cfg = cfg.replace('return_mode = "same_name"', 'return_mode = "return_dir"')
    (out / "config.toml").write_text(cfg, encoding="utf-8")


def make_scenario(out: Path, *, planned: bool = False, leftover: bool = False, return_dir: bool = False,
                  doc_stamp: bool = False) -> Path:
    """基本の案件を out に作り直す。

    planned   : 単体の社内レビュー記録表を置かない（未着の行になる）
    leftover  : 納品先に前回の納品の残り（設計の社内レビュー記録表の古い版と、管理表にないファイル）を置く
    return_dir: 取引先が「返却」フォルダに返す設定（config.toml の [exchange] return_mode）にする
    doc_stamp : ドキュメントを本物の形（設計書の更新履歴・試験の表紙）にし、stamp_documents = true にする。
                070（単体試験の消化）の成績書と社内レビューも足す（11行）
    """
    from tests.doc_dummy import write_design_doc, write_test_cover

    if out.exists():
        shutil.rmtree(out)
    src = out / "src" / PROJECT
    codes = ("040", "060", "070") if doc_stamp else ("040", "060")
    if doc_stamp:
        write_design_doc(src / SRC[DOC_DESIGN], HISTORY, pattern=2)
        write_test_cover(src / SRC[DOC_UT], created="2026/11/25")
        write_test_cover(src / SRC[DOC_UR], report=True, created="2026/12/5")
        write_review_record(src / SRC[RV_IN_070], [])
        write_book(src / SRC[CL_IN_070], "チェックリスト（シナリオ用）")
    else:
        write_book(src / SRC[DOC_DESIGN], "機能設計書（シナリオ用）")
        write_book(src / SRC[DOC_UT], "単体試験仕様書（シナリオ用）")
    write_review_record(src / SRC[RV_IN_040], COMPLETE)
    write_review_record(src / SRC[RV_EX_040], COMPLETE)
    if not planned:
        write_review_record(src / SRC[RV_IN_060], [])            # 指摘なし（R責任者は実施日で押す）
    for name in (CL_IN_040, CL_EX_040, CL_IN_060):
        write_book(src / SRC[name], "チェックリスト（シナリオ用）")
    for code in codes:
        (src / FOLDERS[code] / "back").mkdir(parents=True, exist_ok=True)
        for base in ("teams", "own_teams"):                       # Teams のフォルダはある前提
            (out / base / PROJECT / FOLDERS[code] / "成果物").mkdir(parents=True, exist_ok=True)
    if leftover:
        dest = out / "dest" / PROJECT
        write_review_record(dest / teams_rel(RV_IN_040), COMPLETE[:1])   # 前回の版（指摘1件、印なし）
        write_book(dest / FOLDERS["040"] / "前回の資料.xlsx", "管理表にないファイル")

    _write_config(out, return_dir=return_dir)
    (out / "delivery.toml").write_text(
        '[delivery]\nname = "シナリオ納品"\nwork_dir = "work"\n'
        'dest_root = "dest"\nteams_root = "teams"\nown_teams_root = "own_teams"\n\n'
        f'[[projects]]\nname = "{PROJECT}"\nroot = "src/{PROJECT}"\nprocesses = {list(codes)!r}\n'.replace("'", '"')
        + ("stamp_documents = true\n" if doc_stamp else ""),
        encoding="utf-8")
    return out


# ---- 実際に近い納品（standard・missing）
# 1回の納品に3案件。アイテムが1つの案件と2つの案件が混ざり、工程は案件ごとに違う。
# レビューは、調査・設計が複数回、CD〜SD消化は1回（試験は社外も1回）。
QUARTER = "2026_4Q"
# [[projects]] の name → (案件のフォルダ, アイテムのフォルダ, ファイル名の印, 納品先のフォルダ, 工程)
STANDARD = {
    "案件A": ("案件A", "本体", "A", "発注A", ("030", "040", "050", "060", "070", "080", "090")),
    "案件B_1": ("案件B", "アイテム1", "B1", "発注B", ("030", "040")),
    "案件B_2": ("案件B", "アイテム2", "B2", "発注B", ("030", "040")),
    "案件C": ("案件C", "本体", "C", "発注C", ("060", "070", "080", "090")),
}
# 工程ごとのレビュー（社内外, 回数）。案件Bは設計まで、社外は1回
REVIEWS_STD = {"030": [("社内", 1), ("社内", 2), ("社外", 1), ("社外", 2)],
               "040": [("社内", 1), ("社内", 2), ("社外", 1), ("社外", 2)],
               "050": [("社内", 1)], "060": [("社内", 1)], "070": [("社内", 1)],
               "080": [("社内", 1), ("社外", 1)], "090": [("社内", 1), ("社外", 1)]}
REVIEWS_B = {"030": [("社内", 1), ("社内", 2), ("社外", 1)], "040": [("社内", 1), ("社内", 2), ("社外", 1)]}
# 記録表の中身を混ぜる: 指摘あり（完了）・指摘なし・質問だけ（変更承認は「-」）
QUESTION = [Finding("仕様の確認（質問）", category="質問", handling="回答", change="-", target="-",
                    change_mark="-", result="回答を確認")]
CONTENTS = (COMPLETE, [], QUESTION)
# missing で抜くファイル: 案件A 040 の社内1回目の記録表、案件C 080 の社内チェックリスト（1回目）、
# 案件B_1 040 の社内2回目のチェックリスト
MISSING = (rv_name("040", "社内", 1, "A"), cl_name("080", "社内", 1, "C"), cl_name("040", "社内", 2, "B1"))


def standard_files(pname: str) -> dict[str, str]:
    """1案件（アイテム）分のファイル名 → アイテムのフォルダからの相対パス。"""
    _, _, tag, _, codes = STANDARD[pname]
    reviews = REVIEWS_B if pname.startswith("案件B") else REVIEWS_STD
    files = {}
    for code in codes:
        for d in DOCS[code]:
            files[f"{d}_{tag}.xlsx"] = f"{FOLDERS[code]}/{d}_{tag}.xlsx"
        for side, n in reviews[code]:
            for name in (rv_name(code, side, n, tag), cl_name(code, side, n, tag)):
                files[name] = f"{rv_dir(code, side)}/{name}"
    return files


def item_root(out: Path, pname: str) -> Path:
    case, item, *_ = STANDARD[pname]
    return out / "src" / case / item


def make_standard(out: Path, *, missing: bool = False) -> Path:
    """実際に近い納品（3案件・アイテム混在・工程は案件ごと・レビュー複数回）を out に作り直す。

    実際の構成に合わせて、納品先は <発注>\\<工程>（アイテムをまとめる）、顧客の Teams は <四半期>\\<案件>\\<アイテム>、
    自社の Teams は <案件>\\<四半期>\\<アイテム> にする（README「納品先・Teams のフォルダの書き方」の例）。
    missing: 「よくある不足」（MISSING のファイル）を置かない。
    """
    if out.exists():
        shutil.rmtree(out)
    projects = []
    k = 0
    for pname, (case, item, tag, order, codes) in STANDARD.items():
        root = item_root(out, pname)
        for name, rel in standard_files(pname).items():
            if missing and name in MISSING:
                continue
            if name.startswith("レビュー記録表"):
                write_review_record(root / rel, CONTENTS[k % len(CONTENTS)])
                k += 1
            else:
                write_book(root / rel, f"{name}（シナリオ用）")
        for code in codes:
            (root / FOLDERS[code] / "back").mkdir(parents=True, exist_ok=True)
            for teams in (out / "teams" / QUARTER / case / item, out / "own_teams" / case / QUARTER / item):
                (teams / FOLDERS[code] / "成果物").mkdir(parents=True, exist_ok=True)
        procs = ", ".join(f'"{c}"' for c in codes)
        projects.append(
            f'[[projects]]\nname = "{pname}"\nroot = "src/{case}/{item}"\nprocesses = [{procs}]\n'
            f'dest_dir = "{order}"\nteams_dir = "{case}/{item}"\nown_teams_dir = "{case}/{{quarter}}/{item}"\n')
    _write_config(out)
    (out / "delivery.toml").write_text(
        f'[delivery]\nname = "シナリオ納品"\nwork_dir = "work"\nquarter = "{QUARTER}"\n'
        'dest_root = "dest"\nteams_root = "teams/{quarter}"\nown_teams_root = "own_teams"\n\n' + "\n".join(projects),
        encoding="utf-8")
    return out


RETURNED_MARK = "（取引先捺印済み）"


def _already_returned(path: Path, is_rv: bool, cfg) -> bool:
    """取引先がもう押して返したファイルか（記録表は印影がそろっている、ほかは返却の印の文字がある）。"""
    if is_rv:
        from nohin.exchange import partner_stamp_problems
        return not partner_stamp_problems(path, cfg)
    from openpyxl import load_workbook
    try:
        return str(load_workbook(path).active["B2"].value or "").endswith(RETURNED_MARK)
    except Exception:  # 小さな xlsx でないもの（手で置いたものなど）は、まだ返していないとみなす
        return False


def partner_return(out: Path, *, skip_approval: tuple[str, ...] = (), age_seconds: int = 600) -> list[str]:
    """取引先の返却をまとめてまねる。送ったまま返っていない行を、取引先が押して同じ場所に返したことにする。

    ドキュメント・チェックリストは中身に「取引先捺印済み」と書き足し、レビュー記録表は取引先印の枠すべてに
    画像の印影を貼る（skip_approval に書いたファイルは R責任者の枠を押さない＝押し忘れ）。
    同期待ち（既定2分）を待たなくてよいように、ファイルの更新日時を age_seconds 秒前にする。
    返したファイル名の一覧を返す。
    """
    import os
    import time

    from nohin.config import load_config, load_delivery
    from nohin.fileops import teams_parts
    from nohin.manifest import read_manifest
    from nohin.model import KIND_RV, ST_DONE
    from nohin.teams_check import returned_path
    from tests.test_exchange import stamp_partner_pictures

    cfg = load_config(out / "config.toml")
    delivery = load_delivery(str(out / "delivery.toml"), cfg)
    returned = []
    for r in read_manifest(delivery.manifest_path)[0]:
        if r.st_send != ST_DONE or r.st_partner == ST_DONE:
            continue
        parts = teams_parts(r, delivery)
        path = delivery.teams_root.joinpath(*parts) if parts else None
        if path is None or not path.is_file() or _already_returned(path, r.kind == KIND_RV, cfg):
            continue   # 送っていない・もう返してある
        back = returned_path(cfg, delivery, parts)
        if back != path:
            back.parent.mkdir(parents=True, exist_ok=True)
            back.write_bytes(path.read_bytes())
        if r.kind == KIND_RV:
            stamp_partner_pictures(back, skip_approval=r.filename in skip_approval)
        else:
            write_book(back, f"{r.filename}{RETURNED_MARK}")
        t = time.time() - age_seconds
        os.utime(back, (t, t))
        returned.append(r.filename)
    return returned


PATTERNS = ("basic", "planned", "leftover", "return_dir", "doc_stamp", "standard", "missing")

if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="シナリオテスト用のデータを作る")
    ap.add_argument("out", nargs="?", default="scenario")
    ap.add_argument("--pattern", choices=PATTERNS, default="standard",
                    help="standard: 実際に近い納品（3案件） / missing: standard から記録表・チェックリストを抜く / "
                         "basic: 小さな1案件 / planned: basic に未着あり / leftover: 納品先に前回の残り / "
                         "return_dir: 返却フォルダに返す / doc_stamp: basic のドキュメントを本物の形にして stamp で押す")
    ap.add_argument("--partner-return", action="store_true",
                    help="データを作らず、送ったまま返っていないファイルを取引先が押して返したことにする")
    ap.add_argument("--skip-approval", action="append", default=[], metavar="ファイル名",
                    help="--partner-return で、R責任者を押し忘れたことにするレビュー記録表（何回でも書ける）")
    args = ap.parse_args()
    target = Path(args.out).resolve()
    if args.partner_return:
        names = partner_return(target, skip_approval=tuple(args.skip_approval))
        print(f"取引先が押して返したことにしました: {len(names)} 件")
        for n in names:
            print(f"  {n}")
        raise SystemExit(0)
    if args.pattern in ("standard", "missing"):
        make_standard(target, missing=args.pattern == "missing")
    else:
        make_scenario(target, **({args.pattern: True} if args.pattern != "basic" else {}))
    print(f"シナリオのデータを作りました（{args.pattern}）: {target}")
    print(f"  python -m nohin collect -d {target / 'delivery.toml'}")
