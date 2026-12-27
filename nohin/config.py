"""config.toml（共通ルール）と delivery.toml（納品ごと）の読み込みと検証。"""

from __future__ import annotations

import difflib
import re
import tomllib
from dataclasses import dataclass, field
from pathlib import Path


class ConfigError(Exception):
    """設定ファイルの内容に問題がある。"""


@dataclass(frozen=True)
class Process:
    code: str
    folder: str
    cl_name: str
    rv_name: str
    review_sides: tuple[str, ...] = ()  # レビューを行う社内外。collect で、まだない記録表・チェックリストの「未着」の行を作る


# ドキュメントの捺印欄の様式（stamp で押す場所）。[[documents]] の stamp_form に書く
FORM_HISTORY = "更新履歴"   # 設計書: 更新履歴の、更新日付が入っている最後の版の「担当」
FORM_SPEC = "仕様書"        # 試験の仕様書: 表紙の仕様書側の「作成」（と「承認」）
FORM_REPORT = "成績書"      # 試験の成績書: 表紙の成績書側の「作成」（と「承認」）。仕様書側には対の仕様書の印影を写す
STAMP_FORMS = (FORM_HISTORY, FORM_SPEC, FORM_REPORT)


@dataclass(frozen=True)
class DocRule:
    process: str
    name: str
    patterns: tuple[re.Pattern, ...]
    self_stamp: bool
    partner_stamp: bool
    stamp_form: str = ""  # 捺印欄の様式（STAMP_FORMS のどれか。空なら stamp では押さず、手で押す）
    spec_name: str = ""   # 成績書だけ: 対の仕様書の name

    @property
    def stamps_approval(self) -> bool:
        """表紙の「承認」も自社が押すか。取引先の捺印が要る文書（結合試験など）の承認は、取引先が押す。"""
        return not self.partner_stamp


@dataclass(frozen=True)
class ReviewRule:
    kind: str  # "レビュー記録表" / "チェックリスト"
    patterns: tuple[re.Pattern, ...]
    self_stamp_sides: tuple[str, ...]     # 自社が押す社内外（空なら押さない）
    partner_stamp_sides: tuple[str, ...]  # 取引先が押す社内外（空なら押さない）


@dataclass(frozen=True)
class Layout:
    process_dir_pattern: re.Pattern
    excluded_dirs: tuple[str, ...]
    deliverable_dir: str
    review_dirs: dict[str, str]
    date_dir_pattern: re.Pattern
    ignore_patterns: tuple[re.Pattern, ...]

    def ignored(self, name: str) -> bool:
        """読み飛ばすファイル・フォルダの名前か（Excel の一時ファイルなど）。"""
        return any(p.search(name) for p in self.ignore_patterns)


@dataclass(frozen=True)
class ReviewTableConfig:
    """レビュー記録表の中身（指摘の表・承認欄）を読むための設定。文字は正規化して比較する。"""
    sheet_names: tuple[str, ...] = ("レビュー記録",)
    finding_labels: tuple[str, ...] = ("指摘事項",)
    finding_date_labels: tuple[str, ...] = ("指摘日",)
    change_stamp_labels: tuple[str, ...] = ("変更承認",)
    done_date_labels: tuple[str, ...] = ("完了日",)
    confirm_stamp_labels: tuple[str, ...] = ("確認者",)
    no_labels: tuple[str, ...] = ("No.", "No", "NO.", "番号")
    optional_labels: tuple[str, ...] = ()
    approval_labels: tuple[str, ...] = ("R責任者",)
    review_date_labels: tuple[str, ...] = ("レビュー実施日", "実施日", "日時")
    not_required_marks: tuple[str, ...] = ("-", "ー", "―", "‐", "−", "—", "─")
    no_finding_marks: tuple[str, ...] = ("指摘事項なし", "指摘なし", "以下余白")
    blank_stop_rows: int = 5
    header_search_rows: int = 200


RT_LIST_KEYS = ("sheet_names", "finding_labels", "finding_date_labels", "change_stamp_labels", "done_date_labels",
                "confirm_stamp_labels", "no_labels", "optional_labels", "approval_labels", "review_date_labels",
                "not_required_marks", "no_finding_marks")
RT_REQUIRED_KEYS = ("finding_labels", "finding_date_labels", "change_stamp_labels", "done_date_labels",
                    "confirm_stamp_labels", "approval_labels")


RETURN_SAME_NAME = "same_name"    # 取引先が、送ったファイルを同じ場所・同じ名前で上書きして返す
RETURN_DIR = "return_dir"         # 取引先が、送った場所の下の返却用フォルダに置いて返す
RETURN_MODES = (RETURN_SAME_NAME, RETURN_DIR)


@dataclass(frozen=True)
class ExchangeConfig:
    """③ Teams 経由の受け渡しの設定。会社 PC で確かめるまでの仮置き（docs/使い方.md の「Step 3 の仮置き」）。"""
    return_mode: str = RETURN_SAME_NAME
    return_dir: str = "返却"
    settle_minutes: int = 2  # Teams 側の更新からこの分数が経つまでは、同期中とみなして取り込まない


@dataclass(frozen=True)
class DocStampConfig:
    """ドキュメント本体への自社捺印（stamp）。見出し・ラベルを探して、その下の枠に押す。文字は正規化して比較する。

    押すのは delivery.toml の [[projects]] で stamp_documents = true の案件だけ。
    """
    # 設計書（stamp_form = "更新履歴"）: 更新日付が入っている最後の版の「担当」に押す
    history_sheet_names: tuple[str, ...] = ("更新履歴",)
    history_date_labels: tuple[str, ...] = ("更新日付",)
    history_stamp_labels: tuple[str, ...] = ("担当",)
    # 試験（stamp_form = "仕様書"・"成績書"）: 表紙の仕様書側・成績書側の「作成」（と「承認」）に押す
    spec_headings: tuple[str, ...] = ("テスト仕様書",)
    report_headings: tuple[str, ...] = ("テスト成績書",)
    create_labels: tuple[str, ...] = ("作成",)
    review_labels: tuple[str, ...] = ("審査",)
    approve_labels: tuple[str, ...] = ("承認",)
    # 日付は「変更履歴」シートの表の、日付の見出しの下（1行目）を読む
    created_sheet_names: tuple[str, ...] = ("変更履歴",)
    created_date_labels: tuple[str, ...] = ("日付",)


# 社内レビュー記録表で自社が押す欄: 行ごとの変更承認（承認者）・確認者（対応者）と、承認欄の R責任者（承認者）
SLOT_CHANGE, SLOT_CONFIRM, SLOT_APPROVAL = "変更承認", "確認者", "R責任者"
STAMP_SLOTS = (SLOT_CHANGE, SLOT_CONFIRM, SLOT_APPROVAL)


@dataclass(frozen=True)
class StampImageConfig:
    """② 自社捺印で使う印影の画像（クリップスタンプの日付印に合わせる）。大きさの単位は pt。"""
    diameter: float = 40.0
    line: float = 0.25            # 円と区切り線の太さ
    dept_size: float = 4.0        # 所属
    date_size: float = 6.0        # 日付
    name_size: float = 11.0       # 名前
    color: str = "#D42020"
    date_format: str = "%y/%m/%d"
    font_path: str = ""           # 空なら MS Pゴシック（Windows）→ ほかのゴシック体の順に探す
    font_index: int = -1          # .ttc の何番目の書体か（-1 なら自動）
    dpi: int = 1200
    gap: float = 0.8              # 日付の文字と区切り線の間
    margin: float = 0.6           # 文字と円の左右の間
    shrink_step: float = 0.25     # はみ出すときに文字を小さくする刻み
    dept_offset: float = 0.9      # 所属を段の真ん中から区切り線側に寄せる幅
    name_offset: float = 1.0      # 名前を段の真ん中から区切り線側に寄せる幅


@dataclass(frozen=True)
class Config:
    path: Path
    layout: Layout
    processes: dict[str, Process]
    documents: tuple[DocRule, ...]
    review_record: ReviewRule
    checklist: ReviewRule
    handler: str = ""      # 行ごとの自社印（対応者）の既定値
    approver: str = ""     # 社内レビュー記録表の承認者の既定値
    department: str = ""   # 印影の上の段（所属）
    stamp_slots: tuple[str, ...] = STAMP_SLOTS  # stamp で押す欄（社内レビュー記録表）
    stamp_image: StampImageConfig = field(default_factory=StampImageConfig)
    review_table: ReviewTableConfig = field(default_factory=ReviewTableConfig)
    verify_hash_on_report: bool = True  # report のたびに納品先・原本のハッシュを照合するか
    excel_view_script: Path | None = None  # deliver で納品先の Excel の表示（倍率・A1）を整える VBA（.vbs）
    exchange: ExchangeConfig = field(default_factory=ExchangeConfig)
    doc_stamp: DocStampConfig = field(default_factory=DocStampConfig)

    def process_by_rv_name(self, name: str) -> Process | None:
        return next((p for p in self.processes.values() if p.rv_name == name), None)

    def document(self, name: str, process: str = "") -> DocRule | None:
        """文書名のルール。同じ名前が複数の工程にあれば、process のものを優先する。"""
        found = [d for d in self.documents if d.name == name]
        return next((d for d in found if d.process == process), found[0] if found else None)

    def documents_for(self, code: str) -> list[DocRule]:
        return [d for d in self.documents if d.process == code]


@dataclass(frozen=True)
class Project:
    name: str
    root: Path
    processes: tuple[str, ...] = ()  # 空なら「フォルダがある工程すべて」
    allow_multiple: tuple[str, ...] = ()  # 同じ工程に複数あってよいドキュメント名（重複チェックしない）
    dest_dir: str = ""   # 納品先でのフォルダ（dest_root からの相対。空なら name）。複数の projects で同じでよい
    teams_dir: str = ""  # 顧客の Teams でのフォルダ（teams_root からの相対。空なら name）。例: "略称/アイテム名"
    stamp_documents: bool = False  # stamp でドキュメント本体（設計書・試験の仕様書・成績書）にも押すか（今の FM の案件だけ）

    @property
    def dest_prefix(self) -> list[str]:
        return split_dir(self.dest_dir or self.name)

    @property
    def teams_prefix(self) -> list[str]:
        return split_dir(self.teams_dir or self.name)


def split_dir(path: str) -> list[str]:
    return [p for p in path.replace("\\", "/").split("/") if p]


@dataclass(frozen=True)
class Delivery:
    path: Path
    name: str
    work_dir: Path
    projects: tuple[Project, ...] = field(default_factory=tuple)
    dest_root: Path | None = None  # 納品先のルート（なければ納品先のチェックと deliver は行わない）
    teams_root: Path | None = None  # 顧客の Teams（同期フォルダ）のルート（なければ send・pull は使えない）
    quarter: str = ""  # 四半期のフォルダ名。パスの {quarter} をこれに置き換える

    @property
    def manifest_path(self) -> Path:
        return self.work_dir / f"納品管理表_{_safe_filename(self.name)}.xlsx"

    def project(self, name: str) -> Project:
        """管理表の「案件」の値から [[projects]] を引く。delivery.toml から消えた案件は name だけの既定で返す。"""
        return next((p for p in self.projects if p.name == name), None) or Project(name=name, root=Path())


def _safe_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", name).strip() or "delivery"


def _load_toml(path: Path) -> dict:
    if not path.exists():
        raise ConfigError(f"設定ファイルが見つかりません: {path}")
    try:
        with path.open("rb") as f:
            return tomllib.load(f)
    except tomllib.TOMLDecodeError as e:
        raise ConfigError(f"{path.name} の書式が正しくありません: {e}") from e


def _fields(cls) -> tuple[str, ...]:
    return tuple(cls.__dataclass_fields__)


REVIEW_RULE_KEYS = ("patterns", "self_stamp_sides", "partner_stamp_sides")
# 節の名前 → 書ける項目。ここにない項目があれば止める（書き間違いや前の版の項目が、黙って無視されないように）
CONFIG_KEYS = {
    "stamp": ("handler", "approver", "department", "slots"),
    "processes": _fields(Process),
    "documents": _fields(DocRule),
    "review_record": REVIEW_RULE_KEYS,
    "checklist": REVIEW_RULE_KEYS,
    "deliver": ("verify_hash_on_report", "excel_view_script"),
    "exchange": _fields(ExchangeConfig),
    "stamp_image": _fields(StampImageConfig),
    "layout": _fields(Layout),
    "review_table": _fields(ReviewTableConfig),
    "doc_stamp": _fields(DocStampConfig),
}
DELIVERY_KEYS = {
    "delivery": ("name", "work_dir", "dest_root", "teams_root", "quarter"),
    "projects": _fields(Project),
}
REPEATED = ("processes", "documents", "projects")  # [[ ]] で並べて書く節


def _header(section: str) -> str:
    return f"[[{section}]]" if section in REPEATED else f"[{section}]"


def _hint(key: str, allowed, sections: dict[str, tuple[str, ...]]) -> str:
    """使えない項目について、書こうとしたと思われるもの（この節で代わりに使う項目・ほかの節の項目・似た名前）。"""
    longer = next((k for k in allowed if k.startswith(f"{key}_")), None)  # self_stamp → self_stamp_sides
    if longer:
        return f"（{longer} で決めます）"
    home = next((s for s, keys in sections.items() if key in keys), None)
    if home:
        return f"（{_header(home)} の項目では？ 見出しの下に書いてください）"
    # 1〜2文字の違いだけを候補にする。緩めると、廃止した own_teams_root に teams_root（顧客への送り先）を勧めてしまう
    near = difflib.get_close_matches(key, allowed, n=1, cutoff=0.9)
    return f"（{near[0]} の書き間違い？）" if near else ""


def _check_keys(raw: dict, sections: dict[str, tuple[str, ...]], filename: str) -> None:
    """節と項目の名前を確かめる。使えないものがあれば、まとめて示して止める。"""
    bad = []
    for section, value in raw.items():
        if section not in sections:
            is_section = isinstance(value, dict) or (isinstance(value, list) and value
                                                     and all(isinstance(t, dict) for t in value))
            label = f"[{section}]" if is_section else f"見出しの外の {section}"
            bad.append(label + _hint(section, sections, sections))
            continue
        repeated = section in REPEATED
        tables = value if repeated else [value]
        if not isinstance(tables, list) or not all(isinstance(t, dict) for t in tables):
            raise ConfigError(f"{filename} の {section} は、{_header(section)} の見出しの下に項目を並べて書いてください")
        for i, table in enumerate(tables, 1):
            where = _header(section)
            if repeated:
                where += f"（{table.get('name') or table.get('code') or f'{i}番目'}）"
            bad += [f"{where} の {key}{_hint(key, sections[section], sections)}"
                    for key in table if key not in sections[section]]
    if bad:
        raise ConfigError(f"{filename} に使えない項目があります。\n" + "\n".join(f"  - {b}" for b in bad)
                          + "\n書き間違いなら名前を直し、前の版の項目ならその行を消してください。")


def _compile(pattern: str, where: str, required_groups: tuple[str, ...] = ()) -> re.Pattern:
    try:
        rx = re.compile(pattern)
    except re.error as e:
        raise ConfigError(f"{where} の正規表現が正しくありません: {pattern!r} ({e})") from e
    missing = [g for g in required_groups if g not in rx.groupindex]
    if missing:
        raise ConfigError(f"{where} のパターンに名前付きグループ {missing} がありません: {pattern!r}")
    return rx


def _require(d: dict, key: str, where: str):
    if key not in d:
        raise ConfigError(f"{where} に `{key}` がありません")
    return d[key]


def _review_rule(d: dict, kind: str, where: str, groups: tuple[str, ...]) -> ReviewRule:
    pats = _require(d, "patterns", where)
    if not pats:
        raise ConfigError(f"{where}.patterns が空です")
    if "self_stamp_sides" not in d:  # 書き忘れを「押さない」とみなすと、捺印が要る記録表まで不要になる
        raise ConfigError(f"[{where}] に self_stamp_sides（自社が押す社内外）を書いてください"
                          "（見本の値: [review_record] は [\"社内\"]、[checklist] は []＝押さない）")
    return ReviewRule(
        kind=kind,
        patterns=tuple(_compile(p, f"{where}.patterns", groups) for p in pats),
        self_stamp_sides=_sides(d["self_stamp_sides"], f"{where}.self_stamp_sides"),
        partner_stamp_sides=_sides(d.get("partner_stamp_sides", []), f"{where}.partner_stamp_sides"),
    )


SIDES = ("社内", "社外")


def _sides(value, where: str) -> tuple[str, ...]:
    if not isinstance(value, list) or not all(isinstance(x, str) for x in value):
        raise ConfigError(f"{where} は文字列のリストで書いてください（例: [\"社内\", \"社外\"]）")
    bad = [x for x in value if x not in SIDES]
    if bad:
        raise ConfigError(f"{where} に使えない値があります: {bad}（{'・'.join(SIDES)} のどれか）")
    return tuple(dict.fromkeys(value))


def load_config(path: str | Path) -> Config:
    """config.toml を読む。間違いが複数あれば、下の順で最初に見つかったものを示して止める。"""
    path = Path(path).resolve()
    raw = _load_toml(path)
    _check_keys(raw, CONFIG_KEYS, path.name)

    layout = _layout(raw.get("layout", {}))
    processes = _processes(_require(raw, "processes", "config"))
    documents = _documents(raw.get("documents", []), processes)
    review_table = _review_table(raw.get("review_table", {}))
    verify_hash, view_script = _deliver(raw.get("deliver", {}), path.parent)
    exchange = _exchange(raw.get("exchange", {}))
    stamp_image = _stamp_image(raw.get("stamp_image", {}))
    doc_stamp = _doc_stamp(raw.get("doc_stamp", {}))
    stamp = raw.get("stamp", {})
    stamp_slots = _stamp_slots(stamp)
    review_record = _review_rule(_require(raw, "review_record", "config"), "レビュー記録表",
                                 "review_record", ("side", "round", "pname"))
    checklist = _review_rule(_require(raw, "checklist", "config"), "チェックリスト",
                             "checklist", ("code", "pname", "side", "round"))

    return Config(
        path=path,
        layout=layout,
        processes=processes,
        documents=documents,
        review_record=review_record,
        checklist=checklist,
        handler=stamp.get("handler", ""),
        approver=stamp.get("approver", ""),
        department=stamp.get("department", ""),
        stamp_slots=stamp_slots,
        stamp_image=stamp_image,
        review_table=review_table,
        verify_hash_on_report=verify_hash,
        excel_view_script=view_script,
        exchange=exchange,
        doc_stamp=doc_stamp,
    )


# ---------------------------------------------------------------- config.toml の節ごとの読み込み

def _str_list(value, where: str) -> tuple[str, ...]:
    if not isinstance(value, list) or not all(isinstance(x, str) for x in value):
        raise ConfigError(f"{where} は文字列のリストで書いてください")
    return tuple(value)


def _layout(d: dict) -> Layout:
    layout = Layout(
        process_dir_pattern=_compile(d.get("process_dir_pattern", r"^(\d{3})\."), "layout.process_dir_pattern"),
        excluded_dirs=tuple(s.lower() for s in d.get("excluded_dirs", ["back"])),
        deliverable_dir=d.get("deliverable_dir", "成果物"),
        review_dirs=dict(d.get("review_dirs", {"内部Rv": "社内", "外部Rv": "社外"})),
        date_dir_pattern=_compile(d.get("date_dir_pattern", r"^\d{8}$"), "layout.date_dir_pattern"),
        ignore_patterns=tuple(_compile(p, "layout.ignore_patterns") for p in d.get("ignore_patterns", [r"^~\$"])),
    )
    if layout.process_dir_pattern.groups < 1:
        raise ConfigError("layout.process_dir_pattern には工程番号を取り出す () が1つ必要です")
    return layout


def _processes(tables: list[dict]) -> dict[str, Process]:
    processes: dict[str, Process] = {}
    for i, p in enumerate(tables):
        where = f"processes[{i}]"
        proc = Process(
            code=str(_require(p, "code", where)),
            folder=_require(p, "folder", where),
            cl_name=_require(p, "cl_name", where),
            rv_name=_require(p, "rv_name", where),
            review_sides=_sides(p.get("review_sides", []), f"{where}.review_sides"),
        )
        if proc.code in processes:
            raise ConfigError(f"工程番号 {proc.code} が重複しています")
        processes[proc.code] = proc
    return processes


def _documents(tables: list[dict], processes: dict[str, Process]) -> tuple[DocRule, ...]:
    docs = []
    for i, d in enumerate(tables):
        where = f"documents[{i}]"
        code = str(_require(d, "process", where))
        if code not in processes:
            raise ConfigError(f"{where}.process={code} は processes にない工程番号です")
        docs.append(DocRule(
            process=code,
            name=_require(d, "name", where),
            patterns=tuple(_compile(p, f"{where}.patterns") for p in _require(d, "patterns", where)),
            self_stamp=bool(d.get("self_stamp", False)),
            partner_stamp=bool(d.get("partner_stamp", False)),
            stamp_form=d.get("stamp_form", ""),
            spec_name=d.get("spec_name", ""),
        ))
    _check_stamp_forms(docs)
    return tuple(docs)


def _check_stamp_forms(docs: list[DocRule]) -> None:
    """[[documents]] の stamp_form と、成績書の spec_name（対の仕様書）を確かめる。"""
    specs = [d.name for d in docs if d.stamp_form == FORM_SPEC]
    for d in docs:
        where = f"[[documents]]（{d.name}）"
        if d.stamp_form not in ("", *STAMP_FORMS):
            raise ConfigError(f"{where} の stamp_form は {' / '.join(STAMP_FORMS)} のどれかで書いてください"
                              f"（手で押すなら書かない）: {d.stamp_form!r}")
        if d.stamp_form == FORM_REPORT and d.spec_name not in specs:
            raise ConfigError(f"{where} の spec_name に、対の仕様書の name を書いてください"
                              f"（stamp_form が「{FORM_SPEC}」の文書: {'・'.join(specs) or 'なし'}）")
        if d.stamp_form != FORM_REPORT and d.spec_name:
            raise ConfigError(f"{where} の spec_name は、stamp_form が「{FORM_REPORT}」の文書にだけ書いてください")


def _review_table(d: dict) -> ReviewTableConfig:
    defaults = ReviewTableConfig()
    kwargs = {}
    for key in RT_LIST_KEYS:
        if key in d:
            kwargs[key] = _str_list(d[key], f"review_table.{key}")
    for key in ("blank_stop_rows", "header_search_rows"):
        if key in d:
            v = d[key]
            if not isinstance(v, int) or v < 1:
                raise ConfigError(f"review_table.{key} は1以上の整数で書いてください")
            kwargs[key] = v
    for key in RT_REQUIRED_KEYS:
        if not kwargs.get(key, getattr(defaults, key)):
            raise ConfigError(f"review_table.{key} が空です")
    return ReviewTableConfig(**kwargs)


def _deliver(d: dict, base: Path) -> tuple[bool, Path | None]:
    """(report でハッシュを照合するか, Excel の表示を整える VBA)。VBA の相対パスは base（config.toml の場所）から。"""
    verify = d.get("verify_hash_on_report", True)
    if not isinstance(verify, bool):
        raise ConfigError("deliver.verify_hash_on_report は true か false で書いてください")
    view_script = d.get("excel_view_script")
    if view_script is not None:
        if not isinstance(view_script, str) or not view_script.strip():
            raise ConfigError("deliver.excel_view_script は VBA（.vbs）のパスを '...' で書いてください")
        view_script = (base / view_script.strip()).resolve()
    return verify, view_script


def _exchange(d: dict) -> ExchangeConfig:
    return_mode = d.get("return_mode", RETURN_SAME_NAME)
    if return_mode not in RETURN_MODES:
        raise ConfigError(f"exchange.return_mode は {' / '.join(RETURN_MODES)} のどれかで書いてください: {return_mode!r}")
    return_dir = d.get("return_dir", "返却")
    if not isinstance(return_dir, str) or not return_dir.strip() or re.search(r'[\\/:*?"<>|]', return_dir):
        raise ConfigError("exchange.return_dir はフォルダ名1つ（区切り文字なし）で書いてください")
    settle = d.get("settle_minutes", 2)
    if not isinstance(settle, int) or isinstance(settle, bool) or settle < 0:
        raise ConfigError("exchange.settle_minutes は0以上の整数で書いてください")
    return ExchangeConfig(return_mode=return_mode, return_dir=return_dir.strip(), settle_minutes=settle)


def _stamp_slots(d: dict) -> tuple[str, ...]:
    """[stamp] の slots。書いた順ではなく、STAMP_SLOTS の順で返す。"""
    slots = d.get("slots", list(STAMP_SLOTS))
    if not isinstance(slots, list) or not all(isinstance(x, str) for x in slots):
        raise ConfigError(f"stamp.slots は欄の名前のリストで書いてください（例: {list(STAMP_SLOTS)}）")
    unknown = [x for x in slots if x not in STAMP_SLOTS]
    if unknown:
        raise ConfigError(f"stamp.slots に使えない名前があります: {unknown}（使えるのは {' / '.join(STAMP_SLOTS)}）")
    return tuple(x for x in STAMP_SLOTS if x in slots)


def _doc_stamp(d: dict) -> DocStampConfig:
    out = DocStampConfig(**{key: _str_list(v, f"doc_stamp.{key}") for key, v in d.items()})
    for key in ("history_sheet_names", "history_date_labels", "history_stamp_labels", "spec_headings",
                "report_headings", "create_labels", "approve_labels", "created_sheet_names",
                "created_date_labels"):
        if not getattr(out, key):
            raise ConfigError(f"doc_stamp.{key} が空です")
    return out


def _stamp_image(d: dict) -> StampImageConfig:
    kw = {}
    for key in ("diameter", "line", "dept_size", "date_size", "name_size", "gap", "margin", "shrink_step"):
        if key in d:
            v = d[key]
            if isinstance(v, bool) or not isinstance(v, (int, float)) or v <= 0:
                raise ConfigError(f"stamp_image.{key} は 0 より大きい数で書いてください")
            kw[key] = float(v)
    for key in ("dept_offset", "name_offset"):
        if key in d:
            v = d[key]
            if isinstance(v, bool) or not isinstance(v, (int, float)) or v < 0:
                raise ConfigError(f"stamp_image.{key} は 0 以上の数で書いてください")
            kw[key] = float(v)
    for key in ("color", "date_format", "font_path"):
        if key in d:
            if not isinstance(d[key], str):
                raise ConfigError(f"stamp_image.{key} は文字列で書いてください")
            kw[key] = d[key]
    if "color" in kw and not re.fullmatch(r"#[0-9A-Fa-f]{6}", kw["color"]):
        raise ConfigError("stamp_image.color は #RRGGBB の形で書いてください（例: \"#D42020\"）")
    for key, low in (("font_index", -1), ("dpi", 72)):
        if key in d:
            v = d[key]
            if isinstance(v, bool) or not isinstance(v, int) or v < low:
                raise ConfigError(f"stamp_image.{key} は {low} 以上の整数で書いてください")
            kw[key] = v
    return StampImageConfig(**kw)


PLACEHOLDERS = ("quarter",)


def _fill(value: str, quarter: str, where: str) -> str:
    """パスの {quarter} を [delivery] の quarter に置き換える。"""
    for name in re.findall(r"\{([^{}]*)\}", value):
        if name not in PLACEHOLDERS:
            raise ConfigError(f"{where} の {{{name}}} は使えません（使えるのは {{quarter}} だけ）: {value}")
        if not quarter:
            raise ConfigError(f"{where} に {{quarter}} があります。[delivery] に quarter（例: \"2026_4Q\"）を書いてください")
    return value.replace("{quarter}", quarter)


def _rel_dir(value, where: str, quarter: str = "") -> str:
    """dest_dir・teams_dir: ルートからの相対フォルダ。区切りを / にそろえて返す（空ならそのまま空）。"""
    if not isinstance(value, str):
        raise ConfigError(f"{where} はフォルダの文字列で書いてください")
    raw = _fill(value, quarter, where).strip().replace("\\", "/")
    if raw.startswith("/") or re.match(r"^[A-Za-z]:", raw):
        raise ConfigError(f"{where} はルート（dest_root・teams_root）からの相対で書いてください: {value}")
    parts = split_dir(raw)
    if any(p in (".", "..") for p in parts):
        raise ConfigError(f"{where} に . や .. は使えません: {value}")
    return "/".join(parts)


def load_delivery(path: str | Path, cfg: Config | None = None) -> Delivery:
    path = Path(path).resolve()
    raw = _load_toml(path)
    _check_keys(raw, DELIVERY_KEYS, path.name)
    base = path.parent

    def resolve(p: str) -> Path:
        q = Path(p)
        return q if q.is_absolute() else (base / q)

    dv = _require(raw, "delivery", "delivery")
    name = _require(dv, "name", "delivery")
    work_dir = resolve(dv.get("work_dir", "work"))
    dest_raw = dv.get("dest_root", "")
    if not isinstance(dest_raw, str):
        raise ConfigError("delivery.dest_root はパスの文字列で書いてください")
    dest_root = resolve(dest_raw) if dest_raw.strip() else None
    quarter = dv.get("quarter", "")
    if not isinstance(quarter, str) or re.search(r'[\\/:*?"<>|{}]', quarter):
        raise ConfigError(f"delivery.quarter はフォルダ名に使える1つの名前で書いてください（例: \"2026_4Q\"）: {quarter}")
    quarter = quarter.strip()

    def root_of(key: str) -> Path | None:
        v = dv.get(key, "")
        if not isinstance(v, str):
            raise ConfigError(f"delivery.{key} はパスの文字列で書いてください")
        v = _fill(v, quarter, f"delivery.{key}")
        return resolve(v) if v.strip() else None

    teams_root = root_of("teams_root")

    projects = []
    names = set()
    for i, p in enumerate(_require(raw, "projects", "delivery")):
        where = f"projects[{i}]"
        pname = _require(p, "name", where)
        if pname in names:
            raise ConfigError(f"案件名 {pname} が重複しています")
        names.add(pname)
        procs = tuple(str(c) for c in p.get("processes", []))
        if cfg is not None:
            unknown = [c for c in procs if c not in cfg.processes]
            if unknown:
                raise ConfigError(f"{where}.processes に未定義の工程番号があります: {unknown}")
        multi = p.get("allow_multiple", [])
        if not isinstance(multi, list) or not all(isinstance(s, str) for s in multi):
            raise ConfigError(f"{where}.allow_multiple はドキュメント名の配列で書いてください（例: [\"機能設計書\"]）")
        if cfg is not None:
            doc_names = {d.name for d in cfg.documents}
            unknown = [s for s in multi if s not in doc_names]
            if unknown:
                raise ConfigError(f"{where}.allow_multiple に config.toml の documents にない名前があります: {unknown}")
        if not isinstance(pname, str) or not pname.strip() or re.search(r'[\\/:*?"<>|]', pname):
            raise ConfigError(f"{where}.name は、フォルダ名に使える1つの名前で書いてください（\\ / : * ? \" < > | は使えない）: {pname}")
        dirs = {key: _rel_dir(p.get(key, ""), f"{where}.{key}", quarter) for key in ("dest_dir", "teams_dir")}
        stamp_docs = p.get("stamp_documents", False)
        if not isinstance(stamp_docs, bool):
            raise ConfigError(f"{where}.stamp_documents は true か false で書いてください")
        if stamp_docs and cfg is not None and not any(d.stamp_form for d in cfg.documents):
            raise ConfigError(f"{where}.stamp_documents が true ですが、config.toml の [[documents]] に stamp_form が"
                              "1つもありません。config.example.toml を見て、stamp で押す文書に書いてください")
        root = _require(p, "root", where)
        if not isinstance(root, str):
            raise ConfigError(f"{where}.root はパスの文字列で書いてください")
        root = resolve(_fill(root, quarter, f"{where}.root"))
        projects.append(Project(name=pname, root=root, processes=procs,
                                allow_multiple=tuple(multi), stamp_documents=stamp_docs, **dirs))
    if not projects:
        raise ConfigError("delivery.toml に [[projects]] が1つもありません")
    return Delivery(path=path, name=name, work_dir=work_dir, projects=tuple(projects), dest_root=dest_root,
                    teams_root=teams_root, quarter=quarter)


TOOL_DIR = Path(__file__).resolve().parent.parent


def find_config_for_inspect(explicit: str | None) -> Path:
    """inspect 用: 明示指定 → ツールのフォルダの config.toml → config.example.toml。"""
    if explicit:
        return Path(explicit)
    for c in (TOOL_DIR / "config.toml", TOOL_DIR / "config.example.toml"):
        if c.exists():
            return c
    raise ConfigError("config.toml が見つかりません")


def find_config(delivery_path: Path, explicit: str | None) -> Path:
    """config.toml を探す: 明示指定 → delivery.toml と同じ場所 → ツールのフォルダ。"""
    if explicit:
        return Path(explicit)
    candidates = [delivery_path.parent / "config.toml", Path(__file__).resolve().parent.parent / "config.toml"]
    for c in candidates:
        if c.exists():
            return c
    raise ConfigError("config.toml が見つかりません。config.example.toml をコピーして作成してください")
