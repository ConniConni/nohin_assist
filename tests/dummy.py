"""ダミーのプロジェクトルートを作る（テストと動作確認用）。

    python -m tests.dummy demo        # demo/ に3案件分と delivery.toml を作る
"""

from __future__ import annotations

import shutil
import sys
from dataclasses import dataclass, replace
from datetime import date
from pathlib import Path

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parent.parent

FOLDERS = {"030": "030.調査", "040": "040.設計", "050": "050.製造", "060": "060.UD作成",
           "070": "070.UD消化", "080": "080.SD作成", "090": "090.SD消化"}
CL = {"030": "調査", "040": "設計", "050": "CD", "060": "UD仕様書", "070": "UD結果", "080": "SD仕様書",
      "090": "試験結果報告書"}
RV = {"030": "調査", "040": "設計", "050": "CD", "060": "UD作成", "070": "UD消化", "080": "SD作成",
      "090": "試験結果報告書"}
DOCS = {"030": ["調査検討書"], "040": ["機能設計書"], "050": [], "060": ["単体試験仕様書"],
        "070": ["単体試験成績書"], "080": ["結合試験仕様書"], "090": ["結合試験成績書", "試験結果報告書"]}
# 工程ごとのレビュー（社内外, 回数）
REVIEWS = {"030": [("社内", 1), ("社外", 1)], "040": [("社内", 1), ("社外", 1)], "050": [("社内", 1)],
           "060": [("社内", 1)], "070": [("社内", 1)], "080": [("社内", 1), ("社外", 1)],
           "090": [("社内", 1), ("社外", 1)]}


def touch(p: Path, data: bytes = b"dummy") -> Path:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_bytes(data)
    return p


@dataclass(frozen=True)
class Finding:
    """レビュー記録表の指摘1行。空文字の欄は空のまま。「-」は記入済みとして扱われる。"""
    finding: str
    finding_date: object = date(2026, 11, 10)
    item: str = "2章"
    by: str = "山田"
    category: str = "誤り"
    handling: str = "修正"
    due: object = date(2026, 11, 30)
    change: str = "修正しました"
    target: str = "機能設計書"
    change_mark: str = ""      # 変更承認の欄（「-」なら不要）
    result: str = "修正を確認"
    person: str = "佐藤"
    done: object = date(2026, 11, 20)
    confirm_mark: str = ""     # 確認者の欄（「-」なら不要）


COMPLETE = [Finding("誤字があります", done=date(2026, 11, 18)), Finding("条件分岐の記載漏れ")]
# 処置（変更対象まで）は済み、結果はまだ
IN_ACTION = Finding("説明不足", result="", person="", done="")

# 指摘の表の列（レビュー記録表 FM）: (見出し, 上の段の見出し, 開始列, 終了列)。上の段が None なら2段結合
TABLE_COLUMNS = [
    ("No", None, "B", "C"), ("指摘日", None, "D", "G"), ("項目(ドキュメン章 etc.)", None, "H", "M"),
    ("指摘事項", None, "N", "Z"), ("指摘者", None, "AA", "AC"), ("指摘区分", None, "AD", "AE"),
    ("対処区分", None, "AF", "AG"), ("期限", None, "AH", "AK"),
    ("調査結果/変更内容", "処置", "AL", "AW"), ("変更対象", "処置", "AX", "BA"), ("変更承認", "処置", "BB", "BE"),
    ("変更結果", "結果", "BF", "BQ"), ("担当", "結果", "BR", "BT"), ("完了日", "結果", "BU", "BX"),
    ("確認者", "結果", "BY", "CB"),
]
TEMPLATE_ROWS = 3  # 様式に最初からある指摘の行数


HELD = "2026/11/10 14:10~15:00"  # 記録表の「日時」（レビューの実施日）


def _merge(ws, r1, c1, r2, c2, value=None):
    if value is not None:
        ws[f"{c1}{r1}"] = value
    if (r1, c1) != (r2, c2):
        ws.merge_cells(f"{c1}{r1}:{c2}{r2}")


def _write_sheet(ws, findings, *, extra_upper_rows: int, with_table: bool, with_approval: bool,
                 held=HELD) -> None:
    _merge(ws, 2, "B", 4, "W", "レビュー記録表")
    _merge(ws, 2, "X", 4, "AD", "レビュー名称")
    _merge(ws, 2, "AE", 4, "BX", "〇〇 設計レビュー")
    if with_approval:
        _merge(ws, 2, "BY", 3, "CB", "R責任者")
        _merge(ws, 4, "BY", 6, "CB")  # 承認印の枠
    _merge(ws, 5, "B", 6, "F", "場所")
    _merge(ws, 5, "G", 6, "W", "ビデオ会議(MicrosoftTeams)")
    _merge(ws, 5, "X", 6, "AD", "ドキュメント名称")
    for i in range(3 + extra_upper_rows):  # ドキュメントが4つ以上あると行が挿入されて、以降がずれる
        ws[f"AE{5 + i}"] = f"{chr(ord('A') + i)}: 機能設計書_画面{i + 1}.xlsx"
    s = extra_upper_rows  # ずれ
    _merge(ws, 8 + s, "B", 9 + s, "F", "日時")
    if held not in ("", None):
        ws[f"G{8 + s}"] = held
    _merge(ws, 8 + s, "X", 9 + s, "AD", "出席者")
    ws[f"AE{8 + s}"] = "山田、佐藤"
    if not with_table:
        ws[f"B{18 + s}"] = "（指摘の表なし）"
        return
    done = sum(1 for f in findings if isinstance(f.done, date))
    ws[f"B{16 + s}"], ws[f"I{16 + s}"] = "全指摘数", len(findings)
    ws[f"B{17 + s}"], ws[f"I{17 + s}"] = "解決要素数", 0
    ws[f"X{17 + s}"], ws[f"Y{17 + s}"], ws[f"AA{17 + s}"], ws[f"AB{17 + s}"] = "済", done, "未", len(findings) - done
    h = 18 + s
    _merge(ws, h, "AL", h, "BE", "処置")
    _merge(ws, h, "BF", h, "CB", "結果")
    for label, upper, c1, c2 in TABLE_COLUMNS:
        if upper is None:
            _merge(ws, h, c1, h + 1, c2, label)
        else:
            _merge(ws, h + 1, c1, h + 1, c2, label)
    r = h + 2
    for n in range(1, max(len(findings), TEMPLATE_ROWS) + 1):
        for _, _, c1, c2 in TABLE_COLUMNS:
            _merge(ws, r, c1, r, c2)
        ws[f"B{r}"] = n  # 様式の空き行にも No. は入っている
        if n <= len(findings):
            f = findings[n - 1]
            values = [f.finding_date, f.item, f.finding, f.by, f.category, f.handling, f.due, f.change, f.target,
                      f.change_mark, f.result, f.person, f.done, f.confirm_mark]
            for (_, _, c1, _), v in zip(TABLE_COLUMNS[1:], values):
                if v not in ("", None):
                    ws[f"{c1}{r}"] = v
        r += 1
    ws[f"B{r + 6}"] = "備考: 特になし"  # 空行が続いたあとの表の外（指摘として数えない）


def write_review_record(p: Path, findings=COMPLETE, *, extra_upper_rows: int = 0, with_table: bool = True,
                        with_approval: bool = True, sheet_title: str = "レビュー記録", held=HELD) -> Path:
    """文字だけが入ったレビュー記録表（レビュー記録表 FM の形の xlsx）を作る。印影はまだ入れない。

    シートは「レビュー記録」「説明→」「レビュー記録表FMT」「説明」。FMT は同じ見出しの空の表（読まれてはいけない）。
    上部: 承認欄（BY2:CB3「R責任者」の下の BY4:CB6）、場所・ドキュメント名称・日時・出席者。
    held は「日時」の右（G8）の値（レビューの実施日。指摘なしの承認欄の日付になる）。
    指摘の表: 18・19行目の2段の見出し、20行目から指摘（様式の3行より多ければ行を足す）、空行のあとに備考。
    """
    p.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title
    _write_sheet(ws, list(findings), extra_upper_rows=extra_upper_rows, with_table=with_table,
                 with_approval=with_approval, held=held)
    wb.create_sheet("説明→")
    _write_sheet(wb.create_sheet("レビュー記録表FMT"), [], extra_upper_rows=0, with_table=True, with_approval=True,
                 held="")
    wb.create_sheet("説明")["B2"] = "記入のしかた"
    wb.save(p)
    return p


def rv_name(code, side, n, tag="xxx"):
    return f"レビュー記録表({side})({n}回目)_{RV[code]}_{tag}.xlsx"


def cl_name(code, side, n, tag="xxx"):
    return f"{code}_レビューチェックリスト_{CL[code]}({side})({n}回目)_{tag}.xlsx"


def make_clean_project(root: Path, codes=tuple(FOLDERS), date_dirs: bool = False, tag: str = "xxx") -> Path:
    """規則どおりのプロジェクトを作る。date_dirs=True ならパターン2（日付フォルダ）。"""
    for code in codes:
        base = root / FOLDERS[code]
        for d in DOCS[code]:
            touch(base / f"{d}_{tag}.xlsx")
        (base / "back").mkdir(parents=True, exist_ok=True)
        for side, n in REVIEWS[code]:
            sub = base / "成果物" / ("内部Rv" if side == "社内" else "外部Rv")
            if date_dirs:
                sub = sub / f"2026110{n}"
            write_review_record(sub / rv_name(code, side, n, tag))
            touch(sub / cl_name(code, side, n, tag))
    return root


def make_demo(out: Path) -> Path:
    if out.exists():
        shutil.rmtree(out)
    a = make_clean_project(out / "src" / "案件A", tag="A")
    # 案件A: 例外をいくつか入れる
    touch(a / "040.設計" / "back" / "機能設計書_A_旧版.xlsx")                          # back は対象外
    write_review_record(a / "040.設計" / "成果物" / "内部Rv" / rv_name("040", "社内", 2, "A"))  # 2回目（チェックリストなし）
    touch(a / "040.設計" / "メモ.txt")                                                 # 規則外（対象外）
    touch(a / "040.設計" / "成果物" / "内部Rv" / "レビュー記録表_設計_A.xlsx")          # 規則外（名前の誤り→要確認）
    write_review_record(a / "060.UD作成" / "成果物" / "外部Rv" / rv_name("060", "社内", 1, "A2"))  # 社内外の不一致
    touch(a / "080.SD作成" / "成果物" / "内部Rv" / "080_レビューチェックリスト_SD仕様書（社内）（2回目）_A.xlsx")  # 全角括弧
    touch(a / "040.設計" / "~$機能設計書_A.xlsx")                                       # Excel の一時ファイル（無視）
    touch(a / "040.設計" / "作業用" / "機能設計書_A_作業中.xlsx")                        # 直下以外のフォルダ（載せない）
    touch(a / "040.設計" / "成果物" / "外部Rv" / "機能設計書_A.xlsx")                    # レビューフォルダのドキュメントの写し（載せない）
    write_review_record(a / "040.設計" / "成果物" / "内部Rv" / "過去分" / rv_name("040", "社内", 1, "A_old"))  # 日付でないフォルダ（載せない）
    touch(a / "040.設計" / "機能設計書_A_画面2.xlsx")                                   # 複数あってよい（allow_multiple）

    # 案件A: レビュー記録表の中身
    rv = lambda code, side, n: a / FOLDERS[code] / "成果物" / ("内部Rv" if side == "社内" else "外部Rv") / rv_name(code, side, n, "A")  # noqa: E731
    write_review_record(rv("040", "社内", 1), COMPLETE + [Finding("用語の不統一", done=date(2026, 11, 19)),
                                                          Finding("図の番号ずれ", done=date(2026, 11, 17))],
                        extra_upper_rows=3)                                                 # ドキュメント・指摘が多く行がずれる
    write_review_record(rv("040", "社外", 1), [COMPLETE[0], IN_ACTION])                      # 処置中（結果がまだ）
    write_review_record(rv("030", "社内", 1), [Finding("誤記", target="", result="", person="", done="")])  # 変更対象が空
    write_review_record(rv("030", "社外", 1), [Finding("誤記", done="11/20")])                # 完了日が読めない（年がない）
    write_review_record(rv("050", "社内", 1), [
        COMPLETE[0],
        Finding("質問", change="回答のみ", target="-", change_mark="－"),                    # 変更承認は不要（全角）
        Finding("確認事項", change="-", target="-", change_mark="-", result="-", confirm_mark="-"),  # どちらも不要
        Finding("〇〇の扱いを教えてください", category="質問", handling="回答", change="ドキュメントの修正なし",
                target="ー", result="回答を確認", done="ー")])                                # 完了日が「ー」（確認者は不要で完了）
    write_review_record(rv("070", "社内", 1), [Finding("指摘事項なし", finding_date="", item="", by="", category="",
                                                       handling="", due="", change="", target="", result="",
                                                       person="", done="")])                # 指摘事項なしの印
    write_review_record(rv("080", "社内", 1), [COMPLETE[0], replace(COMPLETE[1], finding="")])  # 指摘欄が空の行に記入
    write_review_record(rv("090", "社内", 1), with_table=False)                             # 表なし（FMT シートは読まない）
    write_review_record(rv("090", "社外", 1), [])                                           # 指摘0件（図形の「指摘事項なし」の形）

    b = make_clean_project(out / "src" / "案件B", codes=("030", "040"), date_dirs=True, tag="B")
    write_review_record(b / "040.設計" / "成果物" / "外部Rv" / "20261120" / rv_name("040", "社外", 3, "B"))  # 2回目が抜け
    touch(b / "040.設計" / "成果物" / "外部Rv" / "20261120" / cl_name("040", "社外", 3, "B"))
    touch(b / "060.UD作成" / "単体試験仕様書_B.xlsx")                                     # 対象工程外（読み飛ばし）

    c = make_clean_project(out / "src" / "案件C", codes=("060", "070", "080", "090"), tag="C")
    (c / "090.SD消化" / "試験結果報告書_C.xlsx").unlink()                                  # ドキュメントの欠け
    touch(c / "080.SD作成" / "結合試験仕様書_C_v2.xlsx")                                   # ドキュメント重複
    write_review_record(c / "060.UD作成" / "成果物" / "内部Rv" / rv_name("060", "社内", 1, "C"),
                        with_approval=False)                                                  # 承認欄なし

    # 納品先: 前回の作業が一部残っている状態にする
    d = out / "dest" / "案件A"
    touch(d / "030.調査" / "調査検討書_A.xlsx")                                       # 原本と同じ内容（コピー済みとみなす）
    touch(d / "040.設計" / "成果物" / cl_name("040", "社外", 1, "A"), b"old version")  # 原本と内容が違う（check で止まる）
    touch(d / "040.設計" / "古い資料.xlsx")                                           # 管理表にないファイル
    touch(d / "030.調査" / "~$調査検討書_A.xlsx")                                      # Excel の一時ファイル（無視）

    shutil.copy(ROOT / "config.example.toml", out / "config.toml")
    (out / "delivery.toml").write_text(
        '[delivery]\nname = "デモ納品"\nwork_dir = "work"\ndest_root = "dest"\nteams_root = "teams"\n\n'
        '[[projects]]\nname = "案件A"\nroot = "src/案件A"\nallow_multiple = ["機能設計書"]\n\n'
        '[[projects]]\nname = "案件B"\nroot = "src/案件B"\nprocesses = ["030", "040"]\n\n'
        '[[projects]]\nname = "案件C"\nroot = "src/案件C"\nprocesses = ["060", "070", "080", "090"]\n',
        encoding="utf-8")
    return out


if __name__ == "__main__":
    target = Path(sys.argv[1] if len(sys.argv) > 1 else "demo").resolve()
    make_demo(target)
    print(f"ダミーを作成しました: {target}")
    print(f"  python -m nohin collect -d {target / 'delivery.toml'}")
