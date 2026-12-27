"""様式のファイル1つの読み取り結果を表示する（inspect。読み取り専用）。

レビュー記録表の指摘の表・承認欄、ドキュメントの捺印欄、貼ってある画像・図形を出す。様式が読めないときの調査に使う。
"""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl.utils import get_column_letter

from .doc_forms import read_cover, read_history
from .review_table import ROW_NO_FINDING_MARK, list_drawings, range_label, read_review_table


def run_inspect(cfg, path: Path) -> int:
    """レビュー記録表1つの読み取り結果を表示する（読み取り専用）。"""
    if not path.exists():
        print(f"エラー: ファイルが見つかりません: {path}", file=sys.stderr)
        return 2
    rt = cfg.review_table
    res = read_review_table(path, rt)
    print(f"ファイル: {path}")
    print(f"設定: {cfg.path}")
    if not res.readable:
        print(f"読み取れません: {res.error}")
        return 1
    print(f"シート: {', '.join(res.sheets)}（読むシート: {'・'.join(rt.sheet_names)}）")
    if not res.has_table:
        print("指摘の表: 見つかりません")
        print(f"  探した見出し（2段まで）: 指摘事項={list(rt.finding_labels)} / 指摘日={list(rt.finding_date_labels)} / "
              f"変更承認={list(rt.change_stamp_labels)} / 完了日={list(rt.done_date_labels)} / "
              f"確認者={list(rt.confirm_stamp_labels)}")
    else:
        print(f"指摘の表: シート「{res.sheet}」の {res.header_row} 行目が見出し（データは {res.data_start} 行目から）")
        print("  列: " + "、".join(f"{t}={get_column_letter(c)}" for c, t in res.headers))
        if not res.approvals:
            print(f"承認欄: 見つかりません（見出し行より上に「{'・'.join(rt.approval_labels)}」がない）")
        for lab, box in res.approvals:
            print(f"承認欄: ラベル {range_label(lab)} → 承認印の枠 {range_label(box)}")
        print(f"行（{len(res.rows)} 件。空行は省略）:")
        for x in res.rows:
            print(f"  {x.row}行目 {x.label:<8} {x.kind}")
            if x.kind == ROW_NO_FINDING_MARK:
                continue
            for s in (x.change, x.confirm):
                print(f"      {s.label}（枠 {range_label(s.range)}）: {_slot_text(s)}")
        for lab, raw, d in res.review_dates:
            print(f"実施日: ラベル {range_label(lab)} →「{raw}」"
                  f"（{d.isoformat() if d else '日付として読めない'}）")
        appr = res.approval_date.isoformat() if res.approval_date else "まだ押せない"
        print(f"承認欄の日付（{res.approval_date_source}）: {appr}")
        print(f"処置: {'完了' if res.action_done else '未完了'}"
              f"（指摘 {len(res.findings)} 件、完了 {sum(1 for x in res.findings if x.done)} 件"
              f"（うち完了日なしで完了 {sum(1 for x in res.findings if x.closed_without_date)} 件））")
    _print_doc_forms(path, cfg)
    try:
        drawings = list_drawings(path)
    except Exception as e:  # 描画の解析に失敗しても、ほかの結果は表示する
        print(f"画像・図形: 読み取れません（{type(e).__name__}）")
        return 0
    print(f"画像・図形: {len(drawings)} 件")
    for d in drawings:
        print(f"  シート「{d.sheet}」 {d.kind} 「{d.name}」 {d.cells()}（{d.anchor}）")
    return 0


def _print_doc_forms(path: Path, cfg) -> None:
    """ドキュメント本体の捺印欄（設計書の更新履歴・試験の表紙）が見つかれば、探した結果を出す。"""
    ds = cfg.doc_stamp
    hist, cover = read_history(path, ds), read_cover(path, ds)
    if hist.readable and hist.sheet and (hist.versions or not cover.sides):
        print(f"更新履歴（設計書）: シート「{hist.sheet}」、版 {len(hist.versions)} つ")
        for i, v in enumerate(hist.versions, start=1):
            box = f"{v.stamp.role} {range_label(v.stamp.label)} → 枠 {range_label(v.stamp.box)}" if v.stamp else "枠なし"
            mark = "  ← 押す版" if v is hist.target else ""
            when = v.date.isoformat() if v.date else (f"日付として読めない「{v.raw}」" if v.raw else "日付なし")
            print(f"  {i} 番目: 更新日付 {range_label(v.label)}（{when}） {box}"
                  f"{'（' + v.problem + '）' if v.problem else ''}{mark}")
        for why, what in ((hist.manual, "手で押す"), (hist.waiting, "まだ押せない")):
            if why:
                print(f"  {what}: {why}")
    if cover.readable and (cover.sides or cover.sheet or "見出しが見つからない" not in cover.manual):
        print(f"表紙（試験の仕様書・成績書）: シート「{cover.sheet}」")
        for side in cover.sides.values():
            print(f"  {side.side}: 見出し {range_label(side.heading)}")
            for role, fr in side.frames.items():
                state = "斜線あり" if fr.diagonal else ("文字あり「" + fr.text + "」" if fr.text else "空")
                print(f"    {role}: ラベル {range_label(fr.label)} → 枠 {range_label(fr.box)}（{state}）")
        if cover.date_label:
            when = cover.date.isoformat() if cover.date else f"日付として読めない「{cover.date_raw}」"
            print(f"  日付（変更履歴）: 見出し {range_label(cover.date_label)}（{when}）")
        for why, what in ((cover.manual, "手で押す"), (cover.waiting, "まだ押せない")):
            if why:
                print(f"  {what}: {why}")


def _slot_text(s) -> str:
    if not s.required:
        return f"不要（「{s.mark}」）" if s.mark else f"不要（{s.date_label}が「{s.date_raw}」）"
    if s.missing:
        return "まだ押せない（空の列: " + "・".join(s.missing) + "）"
    if s.date is None:
        return f"押せるが{s.date_label}が日付として読めない（「{s.date_raw}」）"
    return f"押せる（{s.date_label} {s.date.isoformat()}）"
