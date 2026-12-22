"""cases.json の全ケースを参照実装で検証する。

実行: python3 -m unittest discover -s tests -v
"""

import json
import unittest
from pathlib import Path

from rules import LintConfig, normalize

CASES = json.loads(
    (Path(__file__).parent / "cases.json").read_text(encoding="utf-8")
)["cases"]


class TestCases(unittest.TestCase):
    def test_all_cases(self):
        for case in CASES:
            with self.subTest(case=case["name"]):
                result, _ = normalize(case["input"])
                self.assertEqual(result, case["expected"])

    def test_clean_text_reports_no_rules(self):
        _, applied = normalize("東京 大阪 123")
        self.assertEqual(applied, [])

    def test_wave_dash_reverse_direction(self):
        cfg = LintConfig(wave_dash_to_fullwidth=False)
        result, _ = normalize("1\uff5e2", cfg)
        self.assertEqual(result, "1\u301c2")

    def test_rule_can_be_disabled(self):
        cfg = LintConfig(fullwidth_to_halfwidth=False)
        result, _ = normalize("１２３", cfg)
        self.assertEqual(result, "１２３")


if __name__ == "__main__":
    unittest.main()
