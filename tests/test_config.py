"""config.toml の見本と、見本に載せていない設定の一覧（docs/設定項目の一覧.md）が、コードの既定値と合っているか。"""

import re
import tempfile
import tomllib
import unittest
from dataclasses import asdict
from pathlib import Path

from nohin.config import DocStampConfig, ExchangeConfig, ReviewTableConfig, StampImageConfig, load_config

ROOT = Path(__file__).resolve().parent.parent
EXAMPLE = ROOT / "config.example.toml"
LISTING = ROOT / "docs" / "設定項目の一覧.md"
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


if __name__ == "__main__":
    unittest.main()
