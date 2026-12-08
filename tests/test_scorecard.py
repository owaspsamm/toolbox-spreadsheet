import unittest
from pathlib import Path

from openpyxl import load_workbook


class ScorecardDataBarTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        template = Path(__file__).resolve().parents[1] / "resources/SAMM_spreadsheet.xlsx"
        cls.workbook = load_workbook(template)
        cls.addClassCleanup(cls.workbook.close)
        cls.scorecard = cls.workbook["Scorecard"]

    def assert_data_bar_scale(self, cell, maximum):
        bars = [
            rule.dataBar
            for formatting in self.scorecard.conditional_formatting
            if cell in formatting.sqref
            for rule in self.scorecard.conditional_formatting[formatting]
            if rule.type == "dataBar"
        ]
        self.assertEqual(len(bars), 1, f"{cell} should have one data bar")
        limits = [(limit.type, limit.val) for limit in bars[0].cfvo]
        self.assertEqual(limits, [("num", 0), ("num", maximum)])

    def test_verification_summary_uses_the_business_function_scale(self):
        for cell in ("J17", "J37", "J57", "J76", "J97"):
            with self.subTest(cell=cell):
                self.assert_data_bar_scale(cell, 3)

    def test_operations_bars_use_the_maturity_level_scale(self):
        for start_row in (26, 46, 66, 85, 106):
            for row in range(start_row, start_row + 3):
                for column in "DEF":
                    cell = f"{column}{row}"
                    with self.subTest(cell=cell):
                        self.assert_data_bar_scale(cell, 1)


if __name__ == "__main__":
    unittest.main()
