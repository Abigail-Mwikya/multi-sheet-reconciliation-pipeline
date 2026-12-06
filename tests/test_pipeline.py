import csv
import subprocess
import sys
import unittest
from collections import Counter
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK_PATH = ROOT / "data" / "raw" / "daily_records_october.xlsx"
CLEANED_PATH = ROOT / "data" / "processed" / "consolidated_clean.csv"
DUPLICATES_PATH = ROOT / "data" / "processed" / "duplicates_audit.csv"
LOG_PATH = ROOT / "data" / "processed" / "consolidation.log"
NUMERIC_COLUMNS = ("amount", "debit", "credit")


def _header_key(value):
    return "".join(character for character in str(value).lower() if character.isalnum())


def _number(value):
    return Decimal(str(value)) if value not in (None, "") else Decimal("0")


def _read_csv(path):
    with path.open(newline="", encoding="utf-8") as csv_file:
        return list(csv.DictReader(csv_file))


def _raw_totals():
    totals = {column: Decimal("0") for column in NUMERIC_COLUMNS}
    workbook = load_workbook(WORKBOOK_PATH, read_only=True, data_only=True)
    try:
        for worksheet in workbook.worksheets:
            rows = worksheet.iter_rows(values_only=True)
            headers = next(rows, ())
            columns = {_header_key(header): index for index, header in enumerate(headers)}
            transaction_id_column = columns.get("transactionid", columns.get("txnid"))
            numeric_columns = {
                column: columns[
                    {
                        "amount": "amountusd" if "amountusd" in columns else "amount",
                        "debit": "debitamount" if "debitamount" in columns else "debit",
                        "credit": "creditamount" if "creditamount" in columns else "credit",
                    }[column]
                ]
                for column in NUMERIC_COLUMNS
            }
            for row in rows:
                if not any(value is not None and value != "" for value in row):
                    continue
                transaction_id = row[transaction_id_column]
                if str(transaction_id or "").strip().upper() == "SUMMARY":
                    continue
                for column, index in numeric_columns.items():
                    totals[column] += _number(row[index] if index < len(row) else None)
    finally:
        workbook.close()
    return totals


class PipelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.run_result = subprocess.run(
            [sys.executable, str(ROOT / "src" / "consolidate.py")],
            cwd=ROOT,
            check=True,
            capture_output=True,
            text=True,
        )
        cls.cleaned_rows = _read_csv(CLEANED_PATH)
        cls.duplicate_rows = _read_csv(DUPLICATES_PATH)
        cls.raw_totals = _raw_totals()
        cls.log_text = LOG_PATH.read_text(encoding="utf-8")

    def test_consolidated_transaction_ids_are_unique(self):
        counts = Counter(row["transaction_id"].strip().casefold() for row in self.cleaned_rows)
        duplicates = [transaction_id for transaction_id, count in counts.items() if count > 1]
        self.assertEqual([], duplicates)

    def test_cleaned_headers_are_normalized_and_source_sheet_is_kept(self):
        with CLEANED_PATH.open(newline="", encoding="utf-8") as csv_file:
            headers = next(csv.reader(csv_file))
        self.assertEqual(
            [
                "transaction_id",
                "account_id",
                "date",
                "description",
                "amount",
                "debit",
                "credit",
                "source_sheet",
            ],
            headers,
        )
        self.assertTrue(all(row["source_sheet"] for row in self.cleaned_rows))

    def test_summary_rows_are_excluded(self):
        leaked = [
            row
            for row in self.cleaned_rows
            if row["transaction_id"].strip().upper() == "SUMMARY"
        ]
        self.assertEqual([], leaked)

    def test_summary_is_counted_and_reported_to_console_and_log(self):
        expected_lines = (
            "Raw row count (nonblank data rows, including summaries): 22",
            "Summary rows removed: 1",
            "Rows before duplicate removal: 21",
            "Duplicate count (flagged in audit): 3",
            "Final clean row count: 18",
            "Count reconciliation (raw - summaries - duplicates - clean): 0",
        )
        for line in expected_lines:
            with self.subTest(line=line):
                self.assertIn(line, self.run_result.stdout)
                self.assertIn(line, self.log_text)

    def test_numeric_reconciliation_variances_are_zero(self):
        self.assertIn("0.00", self.run_result.stdout)
        self.assertIn("Variance amount", self.run_result.stdout)
        self.assertIn("Variance debit", self.run_result.stdout)
        self.assertIn("Variance credit", self.run_result.stdout)
        self.assertIn("0.00", self.log_text)

    def test_numeric_columns_contain_valid_numbers(self):
        for row_number, row in enumerate(self.cleaned_rows, start=2):
            for column in NUMERIC_COLUMNS:
                with self.subTest(row=row_number, column=column):
                    value = row[column].strip()
                    if column == "amount":
                        self.assertTrue(value, "amount must not be blank")
                    if value:
                        number = Decimal(value)
                        self.assertTrue(number.is_finite())

    def test_cleaned_plus_duplicate_totals_match_raw_totals(self):
        for column in NUMERIC_COLUMNS:
            cleaned_total = sum(
                (_number(row[column]) for row in self.cleaned_rows), Decimal("0")
            )
            duplicate_total = sum(
                (_number(row[column]) for row in self.duplicate_rows), Decimal("0")
            )
            with self.subTest(column=column):
                self.assertEqual(
                    self.raw_totals[column], cleaned_total + duplicate_total
                )


if __name__ == "__main__":
    unittest.main()
