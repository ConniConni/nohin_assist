"""管理表の1行（Record）と列定義、ステータス値。"""

from __future__ import annotations

from dataclasses import dataclass, field, fields

# 種別
KIND_DOC = "ドキュメント"
KIND_RV = "レビュー記録表"
KIND_CL = "チェックリスト"
KIND_OTHER = "規則外"

# 対象
TARGET_AUTO = "自動"
TARGET_MANUAL = "手動"
TARGET_EXCLUDE = "除外"
TARGET_CHECK = "要確認"
TARGETS = (TARGET_AUTO, TARGET_MANUAL, TARGET_EXCLUDE, TARGET_CHECK)

# ステータス
ST_TODO = "未"
ST_DONE = "済"
ST_NG = "NG"
ST_NA = "不要"
STATUSES = (ST_TODO, ST_DONE, ST_NG, ST_NA)

# 工程ステータス列（この順に進む）
STATUS_KEYS = ("st_share", "st_self", "st_send", "st_partner", "st_copy")

# 「やり直し」列で選べる値（選んだ段階から後ろのステータスを未に戻す。nohin/redo.py）
REDO_SELF = "自社捺印から"
REDO_SEND = "送付から"
REDO_PULL = "取り込みから"
REDO_COPY = "納品コピーから"
REDO_CHOICES = (REDO_SELF, REDO_SEND, REDO_PULL, REDO_COPY)

# まだファイルがない行（未着）の ID の頭。collect が作る行と、管理表に手で足した行（ID が空の行）に付ける
PLANNED_PREFIX = "予定:"

# レビュー記録表の状況（前半）
RV_UNREAD = "読取不可"
RV_NO_TABLE = "表なし"
RV_NO_FINDING = "指摘なし"
RV_IN_PROGRESS = "処置中"
RV_ACTION_DONE = "処置完了"


@dataclass
class Record:
    # --- 表示列 ---
    no: int | None = None
    project: str = ""
    process: str = ""          # 置かれている工程フォルダの工程番号
    kind: str = ""
    doc_name: str = ""
    side: str = ""             # 社内 / 社外
    round: int | None = None   # 回数
    filename: str = ""
    target: str = TARGET_AUTO
    st_share: str = ST_NA      # 指摘展開（社外レビュー記録表の1回目の展開）
    st_self: str = ST_NA
    st_send: str = ST_NA
    st_partner: str = ST_NA
    st_copy: str = ST_TODO
    redo: str = ""             # やり直し（選んだ段階から後ろのステータスを未に戻す。戻したら空にする）
    rv_state: str = ""         # 記録表の状況
    rv_progress: str = ""      # 指摘の進捗
    rv_approval_date: str = "" # 承認印の日付（社内: 最新の処置日）
    warning: str = ""
    note: str = ""
    # --- 詳細列（グループ化して折りたたむ） ---
    id: str = ""               # 案件名/相対パス（行の識別子）
    src: str = ""              # 元ファイルの絶対パス
    rel: str = ""              # プロジェクトルートからの相対パス（/ 区切り）
    dest_rel: str = ""         # 納品先（相対）
    teams_rel: str = ""        # Teams 格納先（相対）。顧客の Teams
    handler: str = ""          # 対応者（行ごとの自社印）
    approver: str = ""         # 承認者（社内レビュー記録表の承認欄）
    stamp_sheet: str = ""
    stamp_cell: str = ""
    date_cell: str = ""
    stamp_date: str = ""
    self_at: str = ""
    send_at: str = ""
    send_size: str = ""
    send_mtime: str = ""
    pull_at: str = ""
    copy_at: str = ""
    copy_hash: str = ""        # 納品コピーしたときの原本のハッシュ
    dest_hash: str = ""        # VBA で表示を整えたあとの納品先のハッシュ（整えなかった行は空。納品先は原本と同じ）
    backup: str = ""
    added_at: str = ""
    rv_sheet: str = ""
    rv_header_row: str = ""
    rv_read_at: str = ""
    rv_approval_basis: str = ""  # 承認印を検出したときの最新処置日（後半で使用）
    # --- 管理表には書かない作業用の値 ---
    extra: dict = field(default_factory=dict, compare=False, repr=False)
    sheet_row: int | None = field(default=None, compare=False, repr=False)  # 読んだ管理表の行（ID を書き戻す先）
    # 管理表の「ファイル名」が手で直されていたときの、直されていた値（ファイル名は ID から戻す）
    edited_filename: str | None = field(default=None, compare=False, repr=False)

    @property
    def planned(self) -> bool:
        """まだファイルがない行（未着）。ファイルが置かれると collect が結び付けて普通の行になる。"""
        return self.id.startswith(PLANNED_PREFIX)


# (属性名, 見出し, 列幅, 詳細列か)
COLUMNS: list[tuple[str, str, int, bool]] = [
    ("no", "No", 5, False),
    ("project", "案件", 14, False),
    ("process", "工程", 6, False),
    ("kind", "種別", 13, False),
    ("doc_name", "文書名", 14, False),
    ("side", "社内外", 7, False),
    ("round", "回数", 6, False),
    ("filename", "ファイル名", 48, False),
    ("target", "対象", 8, False),
    ("st_share", "指摘展開", 9, False),
    ("st_self", "自社捺印", 9, False),
    ("st_send", "取引先送付", 10, False),
    ("st_partner", "取引先捺印", 10, False),
    ("st_copy", "納品コピー", 10, False),
    ("redo", "やり直し", 12, False),
    ("rv_state", "記録表の状況", 12, False),
    ("rv_progress", "指摘の進捗", 26, False),
    ("rv_approval_date", "承認印の日付", 12, False),
    ("warning", "警告", 24, False),
    ("note", "備考", 24, False),
    ("id", "ID", 40, True),
    ("src", "元パス", 60, True),
    ("rel", "相対パス", 48, True),
    ("dest_rel", "納品先(相対)", 48, True),
    ("teams_rel", "Teams格納先(相対)", 48, True),
    ("handler", "対応者", 10, True),
    ("approver", "承認者", 10, True),
    ("stamp_sheet", "押印シート", 10, True),
    ("stamp_cell", "押印セル", 10, True),
    ("date_cell", "日付セル", 10, True),
    ("stamp_date", "印影日付", 11, True),
    ("self_at", "自社捺印日時", 16, True),
    ("send_at", "送付日時", 16, True),
    ("send_size", "送付時サイズ", 12, True),
    ("send_mtime", "送付時更新日時", 16, True),
    ("pull_at", "引き戻し日時", 16, True),
    ("copy_at", "納品コピー日時", 16, True),
    ("copy_hash", "ハッシュ", 20, True),
    ("dest_hash", "納品先ハッシュ", 20, True),
    ("backup", "バックアップ先", 40, True),
    ("added_at", "追加日時", 16, True),
    ("rv_sheet", "記録表シート", 14, True),
    ("rv_header_row", "見出し行", 8, True),
    ("rv_read_at", "記録表読取日時", 16, True),
    ("rv_approval_basis", "承認印検出時の最新処置日", 14, True),
]

# 見出しに付ける説明（マウスを乗せると出るコメント）。見ただけで分かる列には付けない
HEADER_HELP: dict[str, str] = {
    "target": ("このファイルを納品の対象にするか。\n"
               "自動: ツールが送付・コピーする\n"
               "手動: 人が送付・コピーする\n"
               "除外: 納品しない\n"
               "要確認: ツールが判断できなかった。ほかの3つのどれかに直す"),
    "st_share": ("社外レビュー記録表の指摘を、取引先に展開したか。\n"
                 "指摘を書いたらすぐ展開し、人が「済」にする。\n"
                 "社外レビュー記録表以外は「不要」。"),
    "st_self": ("自社の印を押したか。\n"
                "stamp で必要な欄がすべて埋まると「済」になる。\n"
                "手で押したものは、人が「済」にする。"),
    "st_send": ("捺印をもらうファイルを、取引先の Teams に置いたか。\n"
                "send で送ると「済」になる。"),
    "st_partner": ("取引先の印が入ったファイルを、作業元に取り込んだか。\n"
                   "pull で取り込むと「済」になる。"),
    "st_copy": ("納品先にコピーしたか。\n"
                "deliver でコピーすると「済」になる。\n"
                "「対象」が「手動」の行は、人がコピーして「済」にする。"),
    "redo": ("済ませた工程をやり直すときに、戻す段階を選ぶ。ふだんは空。\n"
             "次に bat を実行すると、選んだ段階から後ろが「未」に戻り、この欄は空になる。"),
    "rv_state": ("レビュー記録表を読み取った結果。ツールが書くので、直しても元に戻る。\n"
                 "処置完了 / 処置中 / 指摘なし / 表なし / 読取不可"),
    "rv_progress": ("レビュー記録表の指摘の件数。ツールが書くので、直しても元に戻る。\n"
                    "変更承認可・確認者可: その欄に押せる（または「-」で不要の）指摘の数"),
    "rv_approval_date": ("社内レビュー記録表の「R責任者」の欄に押す日付。ツールが書く。\n"
                         "最も遅い完了日。指摘がない、または完了日がすべて「-」ならレビューの実施日。\n"
                         "まだ押せないときは空。"),
    "warning": ("この行に出ている警告の種類。ツールが書く。\n"
                "詳しい内容は「警告」シートにある。"),
    "note": "自由に書ける欄。ツールは書き換えない。",
    "id": ("行とファイルを結び付ける欄。書き換えない。\n"
           "手で行を足すときは、空のままにする（ツールが書く）。"),
    "dest_rel": ("納品先のどこに置くか（納品先のフォルダからのパス）。人が直してよい。\n"
                 "空の行はコピーできない。deliver の一覧に出る「候補: …」を写す。"),
    "teams_rel": ("取引先の Teams のどこに置くか（teams_root からのパス）。\n"
                  "Teams の実際のフォルダと違うときは、人が直してよい。\n"
                  "空なら「納品先(相対)」から決める。"),
    "handler": ("印影に使う、対応者（作業担当者）の名前。\n"
                "空なら config.toml の handler の名前で押す。"),
    "approver": ("印影に使う、承認者（PJ責任者）の名前。\n"
                 "空なら config.toml の approver の名前で押す。"),
}
# ほかのシートの説明（見出しの文字 → 説明）
VERDICT_HELP = ("次のすべてを満たすと「完了」になる。\n"
                "・対象が「要確認」の行がない\n"
                "・まだファイルがない行（未着）がない\n"
                "・対象の行のステータスが、すべて「済」か「不要」\n"
                "・エラー・警告が、解消したか「確認済」\n"
                "未完了の理由は、この下に出る。")
ISSUES_HELP: dict[str, str] = {
    "区分": ("エラー・警告: 直すか「確認済」にするまで、判定が「完了」にならない\n"
             "情報: 知らせるだけ。判定には影響しない"),
    "対象No": "「管理表」シートの「No」。どの行の警告かを表す。",
    "確認済": ("問題ないと判断したエラー・警告を「確認済」にする。「情報」には要らない。\n"
               "次に保存しても残るが、警告の内容が変わると外れる。\n"
               "「管理表」シートの「対象」を直しただけでは、確認済にならない。"),
}
REQUEST_HELP: dict[str, str] = {
    "案件": ("取引先に捺印を依頼するファイルの一覧。見るだけのシート。\n"
             "保存のたびに作り直すので、書き込んでも消える。\n"
             "依頼の前に report.bat を実行して、最新にする。"),
    "展開": ("「管理表」シートの「指摘展開」の写し。\n"
             "「済」で、捺印がまだの行はピンクになる。"),
    "捺印": ("取引先の捺印（「管理表」シートの「取引先捺印」の写し）。自社の印ではない。\n"
             "「済」の行はグレーになる。"),
}

KIND_ORDER = {KIND_DOC: 0, KIND_RV: 1, KIND_CL: 2, KIND_OTHER: 3}


def sort_key(project_order: dict[str, int]):
    """管理表の並び: 案件（delivery.toml の順）→ 工程 → 種別 → 社内外 → 回数 → ファイル名。"""
    def key(r: Record):
        return (project_order.get(r.project, 99), r.process, KIND_ORDER.get(r.kind, 9),
                r.side, r.round or 0, r.filename)
    return key


HEADER_TO_ATTR = {h: a for a, h, _, _ in COLUMNS}
ATTR_TO_HEADER = {a: h for a, h, _, _ in COLUMNS}
STATUS_HEADERS = {k: ATTR_TO_HEADER[k] for k in STATUS_KEYS}

_RECORD_FIELDS = {f.name for f in fields(Record)}
assert all(a in _RECORD_FIELDS for a, *_ in COLUMNS)
assert all(a in ATTR_TO_HEADER for a in HEADER_HELP)


@dataclass
class Issue:
    level: str        # エラー / 警告 / 情報
    project: str
    category: str     # 短い区分名
    message: str
    row_ids: tuple[str, ...] = ()
    confirmed: str = ""  # 人が「確認済」にした印

    @property
    def key(self) -> str:
        """確認済マークを引き継ぐための識別子。"""
        return f"{self.category}|{self.project}|{self.message}"


LEVEL_ERROR = "エラー"
LEVEL_WARN = "警告"
LEVEL_INFO = "情報"
LEVEL_ORDER = {LEVEL_ERROR: 0, LEVEL_WARN: 1, LEVEL_INFO: 2}
