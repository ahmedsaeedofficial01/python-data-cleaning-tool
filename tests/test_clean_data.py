"""
Unit tests for the Python Data Cleaning Tool.

Run from the project root with:
    python -m unittest discover -s tests -v
"""

import csv
import sys
import tempfile
import unittest
from pathlib import Path

# Make the src folder importable so we can import clean_data.
PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))

import clean_data


class TestColumnNames(unittest.TestCase):
    """Column names should become lowercase with underscores."""

    def test_spaces_and_capitals(self):
        self.assertEqual(clean_data.standardize_column_name(" Order ID "), "order_id")

    def test_brackets_and_units(self):
        self.assertEqual(
            clean_data.standardize_column_name("Unit Price (PKR)"),
            "unit_price_pkr",
        )

    def test_hyphens(self):
        self.assertEqual(
            clean_data.standardize_column_name("Customer-Name"), "customer_name"
        )


class TestCleanValue(unittest.TestCase):
    """Single cell values should be trimmed and standardized."""

    def test_trims_spaces(self):
        self.assertEqual(clean_data.clean_value("  Ali Khan  "), "Ali Khan")

    def test_collapses_inner_spaces(self):
        self.assertEqual(clean_data.clean_value("Ali    Khan"), "Ali Khan")

    def test_missing_tokens_become_empty(self):
        for token in ["", "N/A", "null", "-", None]:
            self.assertEqual(clean_data.clean_value(token), "")

    def test_currency_string_becomes_number(self):
        self.assertEqual(clean_data.clean_value("Rs 1,250"), 1250)
        self.assertEqual(clean_data.clean_value("PKR 3,999"), 3999)
        self.assertEqual(clean_data.clean_value("450.00"), 450)

    def test_leading_zero_code_is_preserved(self):
        self.assertEqual(clean_data.clean_value("00123"), "00123")

    def test_dates_become_iso(self):
        self.assertEqual(clean_data.clean_value("26/12/2026"), "2026-12-26")
        self.assertEqual(clean_data.clean_value("20 Dec 2026"), "2026-12-20")
        self.assertEqual(clean_data.clean_value("2026-12-20"), "2026-12-20")

    def test_capitalize_option(self):
        self.assertEqual(clean_data.clean_value("LAHORE", capitalize=True), "Lahore")
        self.assertEqual(clean_data.clean_value("karachi", capitalize=True), "Karachi")

    def test_capitalize_keeps_short_acronyms(self):
        self.assertEqual(
            clean_data.clean_value("USB-C Cable", capitalize=True), "USB-C Cable"
        )

    def test_capitalize_does_not_break_emails(self):
        self.assertEqual(
            clean_data.clean_value("ali.khan@example.com", capitalize=True),
            "ali.khan@example.com",
        )


class TestCleanDataset(unittest.TestCase):
    """Whole-dataset cleaning: duplicates, missing counts, renamed columns."""

    def setUp(self):
        self.headers = [" Order ID ", "City", "Unit Price (PKR)"]
        self.rows = [
            ["1001", "LAHORE", "Rs 1,250"],
            ["1002", "", "450"],
            # Same order as row 1, written differently: should be a duplicate.
            ["1001", "Lahore", "1250"],
        ]

    def test_duplicates_removed(self):
        _, cleaned_rows, report = clean_data.clean_dataset(
            self.headers, self.rows, capitalize=True
        )
        self.assertEqual(report["rows_before"], 3)
        self.assertEqual(report["rows_after"], 2)
        self.assertEqual(report["duplicates_removed"], 1)
        self.assertEqual(len(cleaned_rows), 2)

    def test_missing_values_counted(self):
        _, _, report = clean_data.clean_dataset(self.headers, self.rows)
        self.assertEqual(report["missing_before"]["city"], 1)

    def test_columns_renamed(self):
        new_headers, _, report = clean_data.clean_dataset(self.headers, self.rows)
        self.assertEqual(new_headers, ["order_id", "city", "unit_price_pkr"])
        self.assertIn("Order ID", report["renamed_columns"])


class TestFileRoundTrip(unittest.TestCase):
    """CSV and Excel files should be written and read back correctly."""

    def test_csv_round_trip(self):
        headers = ["order_id", "city"]
        rows = [[1001, "Lahore"], [1002, "Karachi"]]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "out.csv"
            clean_data.write_csv_file(path, headers, rows)
            with open(path, newline="", encoding="utf-8") as file:
                read_back = list(csv.reader(file))
        self.assertEqual(read_back[0], headers)
        self.assertEqual(read_back[1], ["1001", "Lahore"])

    def test_excel_round_trip(self):
        headers = ["order_id", "city", "unit_price_pkr"]
        rows = [[1001, "Lahore", 1250], [1002, "Karachi", 450]]
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "out.xlsx"
            clean_data.write_excel_file(path, headers, rows)
            read_headers, read_rows = clean_data.read_excel_file(path)
        self.assertEqual(read_headers, headers)
        self.assertEqual(read_rows, rows)


class TestMainErrors(unittest.TestCase):
    """The CLI should fail politely on bad input."""

    def test_missing_file_returns_error_code(self):
        self.assertEqual(clean_data.main(["does-not-exist.csv"]), 1)

    def test_unsupported_type_returns_error_code(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "data.txt"
            path.write_text("hello", encoding="utf-8")
            self.assertEqual(clean_data.main([str(path)]), 1)


if __name__ == "__main__":
    unittest.main()
