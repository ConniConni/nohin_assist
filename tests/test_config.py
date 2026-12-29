"""設定ファイルの項目名の検証と、config.toml の見本と、見本に載せていない設定の一覧（docs/1_準備/設定項目の一覧.md）が、コードの既定値と合っているか。"""

import re
import tempfile
import tomllib
import unittest
from dataclasses import asdict
from pathlib import Path

from nohin.config import (ConfigError, DocStampConfig, ExchangeConfig, ReviewTableConfig, StampImageConfig, load_config,
                          load_delivery)

ROOT = Path(__file__).resolve().parent.parent
EXAMPLE = ROOT / "config.example.toml"
LISTING = ROOT / "docs" / "1_準備" / "設定項目の一覧.md"
SECTIONS = {"exchange": ExchangeConfig(), "stamp_image": StampImageConfig(), "review_table": ReviewTableConfig(),
            "doc_stamp": DocStampConfig()}


def listing_toml() -> str:
    """一覧の ```toml の中身をつなげたもの（書き方の例は ```text なので入らない）。"""
    return "\n".join(re.findall(r"^```toml\n(.*?)^```", LISTING.read_text(encoding="utf-8"), re.M | re.S))


class DefaultSettingsTest(unittest.TestCase):
    def test_example_omits_sections_and_uses_defaults(self):
        raw = tomllib.loads(EXAMPLE.read_text(encoding="utf-8"))
        cfg = load_config(EXAMPLE)
        for name, default in SECTIONS.items():
            self.assertNotIn(name, raw)
            self.assertEqual(getattr(cfg, name), default)

    def test_listing_matches_defaults(self):
        """一覧には、すべての項目が既定値で載っている（項目の書き忘れ・値のずれがない）。"""
        listed = tomllib.loads(listing_toml())
        self.assertEqual(set(listed), set(SECTIONS))
        for name, default in SECTIONS.items():
            expected = {k: list(v) if isinstance(v, tuple) else v for k, v in asdict(default).items()}
            self.assertEqual(listed[name], expected, name)

    def test_listing_can_be_added_to_example(self):
        """一覧の節を見本の一番下に写しても、そのまま読める。"""
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "config.toml"
            p.write_text(EXAMPLE.read_text(encoding="utf-8") + "\n" + listing_toml(), encoding="utf-8")
            cfg = load_config(p)
        for name, default in SECTIONS.items():
            self.assertEqual(getattr(cfg, name), default)


class UnknownKeyTest(unittest.TestCase):
    """知らない項目は黙って無視せず、どこの何かを示して止める。"""

    def error(self, load, text: str) -> str:
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / ("config.toml" if load is load_config else "delivery.toml")
            p.write_text(text, encoding="utf-8")
            with self.assertRaises(ConfigError) as cm:
                load(p)
        return str(cm.exception)

    def config_error(self, extra: str) -> str:
        return self.error(load_config, EXAMPLE.read_text(encoding="utf-8") + "\n" + extra + "\n")

    def test_misspelled_key_in_each_section(self):
        for name in SECTIONS:
            self.assertIn(f"[{name}] の xyz", self.config_error(f"[{name}]\nxyz = 1"))
        out = self.config_error("[exchange]\nsetle_minutes = 5")
        self.assertIn("config.toml に使えない項目があります", out)
        self.assertIn("[exchange] の setle_minutes（settle_minutes の書き間違い？）", out)

    def test_missing_header(self):
        """見出しを書き忘れて一番下に足すと [layout] に入る。どの節の項目かを示す。"""
        self.assertIn("[layout] の color（[stamp_image] の項目では？", self.config_error('color = "#C00000"'))
        text = 'handler = "佐藤"\n' + EXAMPLE.read_text(encoding="utf-8")
        self.assertIn("見出しの外の handler（[stamp] の項目では？", self.error(load_config, text))

    def test_unknown_section(self):
        self.assertIn("[exchnge]（exchange の書き間違い？）", self.config_error("[exchnge]\nsettle_minutes = 5"))

    def test_old_config_keys(self):
        """前の版の項目（v0.1.1 の見出し・名前）。無視すると、知らないうちに既定値で動いてしまう。"""
        self.assertIn("[review_table] の action_labels",
                      self.config_error('[review_table]\naction_labels = ["処置欄"]'))
        text = EXAMPLE.read_text(encoding="utf-8").replace('handler = ""', 'default_stamper = "佐藤"', 1)
        self.assertIn("[stamp] の default_stamper", self.error(load_config, text))

    def test_delivery_lists_all_problems(self):
        out = self.error(load_delivery, '[delivery]\nname = "x"\nown_teams_root = "own"\n[[projects]]\nname = "案件A"\n'
                                        'root = "a"\nown_teams_dir = "a"\nallow-multiple = []\n')
        self.assertIn("delivery.toml に使えない項目があります", out)
        self.assertIn("[delivery] の own_teams_root", out)
        self.assertIn("[[projects]]（案件A） の own_teams_dir", out)
        self.assertIn("allow-multiple（allow_multiple の書き間違い？）", out)

    def test_removed_keys_get_no_suggestion(self):
        """廃止した項目に、似た名前の別の項目を勧めない（own_teams_root → teams_root にすると、送り先が変わってしまう）。"""
        out = self.error(load_delivery, '[delivery]\nname = "x"\nown_teams_root = "own"\n[[projects]]\nname = "案件A"\n'
                                        'root = "a"\nown_teams_dir = "a"\n')
        old = "\n".join(f'{k} = ["x"]' for k in ("action_labels", "date_labels", "self_stamp_labels",
                                                 "partner_stamp_labels"))
        out += self.config_error(f"[review_table]\n{old}")
        self.assertEqual(out.count("  - "), 6)
        self.assertNotIn("書き間違い？", out)

    def test_self_stamp_is_replaced_by_sides(self):
        """v0.9.3 までの [review_record]・[checklist] の self_stamp。documents の項目だと案内しない。"""
        text = EXAMPLE.read_text(encoding="utf-8")
        out = self.error(load_config, text.replace("\nself_stamp_sides = ", "\nself_stamp = true\nself_stamp_sides = "))
        for name in ("review_record", "checklist"):
            self.assertIn(f"[{name}] の self_stamp（self_stamp_sides で決めます）", out)
        self.assertNotIn("[[documents]]", out)

    def test_stamp_sides(self):
        """書き忘れると、社内の記録表まで「捺印不要」になる。書き忘れと値の誤りは止める。"""
        text = EXAMPLE.read_text(encoding="utf-8")
        cfg = load_config(EXAMPLE)
        self.assertEqual((cfg.review_record.self_stamp_sides, cfg.review_record.partner_stamp_sides),
                         (("社内",), ("社外",)))
        self.assertEqual((cfg.checklist.self_stamp_sides, cfg.checklist.partner_stamp_sides), ((), ()))
        line = 'self_stamp_sides = ["社内"]'
        self.assertEqual(text.count(line), 1)
        for new, message in (("", r"[review_record] に self_stamp_sides"),
                             ('self_stamp_sides = ["内部"]', "review_record.self_stamp_sides に使えない値"),
                             ("self_stamp_sides = true", "review_record.self_stamp_sides は文字列のリスト")):
            self.assertIn(message, self.error(load_config, text.replace(line, new)))
        out = self.error(load_config, text.replace("\nself_stamp_sides = []\n", "\n"))
        self.assertIn("[checklist] に self_stamp_sides", out)
        self.assertIn("[checklist] は []", out)  # 記録表の値を写して、チェックリストまで捺印が要ることにしないように

    def test_old_doc_lists_stop(self):
        """v0.9.3 までは、押す文書を [doc_stamp] に並べていた。残っていれば止める。"""
        out = self.config_error('[doc_stamp]\nhistory_docs = ["機能設計書"]\napprove_docs = ["単体試験仕様書"]')
        self.assertIn("[doc_stamp] の history_docs", out)
        self.assertIn("[doc_stamp] の approve_docs", out)

    def test_wrong_brackets(self):
        out = self.error(load_delivery, '[delivery]\nname = "x"\n[projects]\nname = "案件A"\nroot = "a"\n')
        self.assertIn("[[projects]] の見出しの下に", out)

    def test_delivery_example(self):
        """見本は、コメントの例を外しても使えない項目で止まらない。"""
        text = (ROOT / "delivery.example.toml").read_text(encoding="utf-8")
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "delivery.toml"
            keys = r"quarter|dest_root|teams_root|dest_dir|teams_dir|name|root|stamp_documents"
            p.write_text(re.sub(rf"(?m)^# (\[\[projects\]\]$|(?:{keys}) = )", r"\1", text), encoding="utf-8")
            self.assertEqual(len(load_delivery(p).projects), 5)


class StampFormTest(unittest.TestCase):
    """[[documents]] の stamp_form（捺印欄の様式）と spec_name（成績書の対の仕様書）。"""

    def load(self, old: str = "", new: str = ""):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "config.toml"
            text = EXAMPLE.read_text(encoding="utf-8")
            self.assertIn(old, text)
            p.write_text(text.replace(old, new) if old else text, encoding="utf-8")
            return load_config(p)

    def test_example(self):
        """見本の様式・対の仕様書・承認も自社が押すか（結合の承認は取引先が押す）。"""
        self.assertEqual({d.name: (d.stamp_form, d.spec_name, d.stamps_approval) for d in self.load().documents
                          if d.stamp_form},
                         {"機能設計書": ("更新履歴", "", False),
                          "単体試験仕様書": ("仕様書", "", True), "単体試験成績書": ("成績書", "単体試験仕様書", True),
                          "結合試験仕様書": ("仕様書", "", False), "結合試験成績書": ("成績書", "結合試験仕様書", False)})

    def test_bad_values(self):
        for old, new, message in (
                ('stamp_form = "更新履歴"', 'stamp_form = "設計書"', "機能設計書.*更新履歴 / 仕様書 / 成績書"),
                ('spec_name = "単体試験仕様書"\n', "", "単体試験成績書.*対の仕様書の name"),
                ('spec_name = "単体試験仕様書"', 'spec_name = "機能設計書"', "単体試験成績書.*対の仕様書の name"),
                ('stamp_form = "更新履歴"', 'stamp_form = "更新履歴"\nspec_name = "単体試験仕様書"', "だけ書いて")):
            with self.subTest(new=new), self.assertRaisesRegex(ConfigError, message):
                self.load(old, new)

    def test_stamp_documents_without_any_form(self):
        """前の版の [[documents]] のままだと、どの文書も手で押すことになる。黙って進めない。"""
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "config.toml"
            p.write_text(re.sub(r"(?m)^(stamp_form|spec_name) = .*\n", "", EXAMPLE.read_text(encoding="utf-8")),
                         encoding="utf-8")
            cfg = load_config(p)
            q = Path(d) / "delivery.toml"
            text = '[delivery]\nname = "x"\n[[projects]]\nname = "案件A"\nroot = "a"\n'
            q.write_text(text, encoding="utf-8")
            load_delivery(q, cfg)
            q.write_text(text + "stamp_documents = true\n", encoding="utf-8")
            with self.assertRaisesRegex(ConfigError, "stamp_form が1つもありません"):
                load_delivery(q, cfg)


if __name__ == "__main__":
    unittest.main()
