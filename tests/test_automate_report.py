"""Unit tests for automate_report.py.

Run from the project root:
    python -m unittest discover -s tests
"""

import math
import sys
import tempfile
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).parent.parent))
from automate_report import load_and_clean, parse_money  # noqa: E402


class TestParseMoney(unittest.TestCase):
    def test_plain_numbers_pass_through(self):
        self.assertEqual(parse_money(1234.5), 1234.5)
        self.assertEqual(parse_money(42), 42.0)
        self.assertEqual(parse_money("1234.50"), 1234.50)

    def test_anglo_format(self):
        self.assertEqual(parse_money("€1,234.50"), 1234.50)
        self.assertEqual(parse_money("$1,234,567.89"), 1234567.89)
        self.assertEqual(parse_money("1,234"), 1234.0)

    def test_european_format(self):
        # Regression: these used to parse as 1.2345 / 123450 etc.
        self.assertEqual(parse_money("1.234,50 €"), 1234.50)
        self.assertEqual(parse_money("1.234.567,89"), 1234567.89)
        self.assertEqual(parse_money("1 234,50"), 1234.50)
        self.assertEqual(parse_money("1234,50"), 1234.50)
        self.assertEqual(parse_money("12,5"), 12.5)

    def test_negatives(self):
        self.assertEqual(parse_money("-€1,234.50"), -1234.50)
        self.assertEqual(parse_money("(1,234.50)"), -1234.50)
        self.assertEqual(parse_money("1.234,50-"), -1234.50)

    def test_unparseable_is_nan(self):
        for value in (None, "", "n/a", "€", float("nan")):
            self.assertTrue(math.isnan(parse_money(value)), value)


class TestLoadAndClean(unittest.TestCase):
    def test_dedupes_drops_and_normalises(self):
        rows = [
            # order_id, date, region, product, sales_rep, qty, price, revenue
            (1, "2025-01-05", " NORTH ", "widget", "anna", 2, 10.0, "€20.00"),
            (1, "2025-01-05", "North", "Widget", "Anna", 2, 10.0, "€20.00"),
            (2, "2025-01-06", "south", "Gadget", None, 1, 5.0, "5,00"),
            (3, "not-a-date", "East", "Widget", "Ben", 1, 5.0, "€5.00"),
            (4, "2025-01-07", "East", "Widget", "Ben", 1, 5.0, "-€5.00"),
        ]
        frame = pd.DataFrame(rows, columns=[
            "Order ID", "Date", "Region", "Product", "Sales Rep",
            "Quantity", "Unit Price", "Revenue"])
        with tempfile.TemporaryDirectory() as tmp:
            frame.to_csv(Path(tmp) / "sales.csv", index=False)
            df, stats = load_and_clean(Path(tmp))

        self.assertEqual(stats["rows_read"], 5)
        self.assertEqual(stats["duplicates_removed"], 1)
        self.assertEqual(stats["rows_dropped"], 2)  # bad date + negative
        self.assertEqual(stats["rows_clean"], 2)
        self.assertEqual(list(df["region"]), ["North", "South"])
        self.assertEqual(list(df["revenue"]), [20.0, 5.0])
        self.assertEqual(df.loc[df["order_id"] == 2, "sales_rep"].iloc[0],
                         "Unassigned")
        self.assertEqual(list(df["month"]), ["2025-01", "2025-01"])


if __name__ == "__main__":
    unittest.main()
