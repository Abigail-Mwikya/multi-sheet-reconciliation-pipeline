"""Consolidate and reconcile the daily transaction workbook."""

import csv
import logging
import re
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
INPUT_PATH = ROOT / "data" / "raw" / "daily_records_october.xlsx"
OUTPUT_DIR = ROOT / "data" / "processed"
CONSOLIDATED_PATH = OUTPUT_DIR / "consolidated_clean.csv"
DUPLICATES_PATH = OUTPUT_DIR / "duplicates_audit.csv"
LOG_PATH = OUTPUT_DIR / "consolidation.log"

CANONICAL_COLUMNS = (
    "transaction_id",
    "account_id",
    "date",
    "description",
    "amount",
    "debit",
    "credit",
)
OUTPUT_COLUMNS = (*CANONICAL_COLUMNS, "source_sheet")
AUDIT_COLUMNS = (
    *CANONICAL_COLUMNS,
    "source_sheet",
    "source_row",
    "kept_source_sheet",
    "kept_source_row",
    "reason",
)

HEADER_ALIASES = {
    "transactionid": "transaction_id",
    "txnid": "transaction_id",
    "accountid": "account_id",
    "accountnumber": "account_id",
    "date": "date",
    "description": "description",
    "memo": "description",
    "amount": "amount",
    "amountusd": "amount",
    "debit": "debit",
    "debitamount": "debit",
    "credit": "credit",
    "creditamount": "credit",
}
TOTAL_FIELDS = ("amount", "debit", "credit")
SUMMARY_LABEL = re.compile(
    r"^(?:(?:daily|grand)\s+)?(?:sub)?total\b|^summary\b", re.IGNORECASE
)


def _header_key(value: Any) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


def _normalize_value(value: Any) -> Any:
    if isinstance(value, str):
        return value.strip()
    return value


def _amount(value: Any, *, sheet: str, row: int, column: str) -> Decimal:
    if value is None or (isinstance(value, str) and not value.strip()):
        return Decimal("0")
    if isinstance(value, bool):
        raise ValueError(f"{sheet} row {row}: {column} must be a number, not a boolean")

    text = str(value).strip().replace(",", "").replace("$", "")
    if text.startswith("(") and text.endswith(")"):
        text = f"-{text[1:-1]}"
    try:
        amount = Decimal(text)
    except InvalidOperation as error:
        raise ValueError(
            f"{sheet} row {row}: invalid {column} value {value!r}"
        ) from error
    if not amount.is_finite():
        raise ValueError(f"{sheet} row {row}: {column} must be finite")
    return amount


def _row_dict(
    values: tuple[Any, ...], columns: dict[str, int], *, sheet: str, row: int
) -> dict[str, Any]:
    result = {
        column: _normalize_value(values[index]) if index < len(values) else None
        for column, index in columns.items()
    }
    for column in CANONICAL_COLUMNS:
        result.setdefault(column, None)

    for column in TOTAL_FIELDS:
        value = result[column]
        result[column] = (
            ""
            if value is None or (isinstance(value, str) and not value)
            else format(_amount(value, sheet=sheet, row=row, column=column), "f")
        )
    return result


def _is_summary_row(values: tuple[Any, ...], columns: dict[str, int]) -> bool:
    for column in ("transaction_id", "description"):
        index = columns[column]
        value = values[index] if index < len(values) else None
        if value is not None and SUMMARY_LABEL.match(str(value).strip()):
            return True
    return False


def _decimal(value: Any) -> Decimal:
    return Decimal(value) if value not in (None, "") else Decimal("0")


def _format_total(value: Decimal) -> str:
    return f"{value:.2f}"


def _load_transactions() -> tuple[
    list[dict[str, Any]],
    dict[str, dict[str, Any]],
    dict[str, int],
    dict[str, int],
]:
    if not INPUT_PATH.is_file():
        raise FileNotFoundError(f"Input workbook not found: {INPUT_PATH}")

    workbook = load_workbook(INPUT_PATH, read_only=True, data_only=True)
    transactions: list[dict[str, Any]] = []
    raw_totals: dict[str, dict[str, Any]] = {}
    raw_row_counts: dict[str, int] = {}
    summary_counts: dict[str, int] = {}

    try:
        for worksheet in workbook.worksheets:
            raw_row_counts[worksheet.title] = 0
            summary_counts[worksheet.title] = 0
            rows = worksheet.iter_rows(values_only=True)
            try:
                headers = next(rows)
            except StopIteration:
                raw_totals[worksheet.title] = {
                    "row_count": 0,
                    **{field: Decimal("0") for field in TOTAL_FIELDS},
                }
                continue

            columns: dict[str, int] = {}
            for index, header in enumerate(headers):
                canonical = HEADER_ALIASES.get(_header_key(header))
                if canonical:
                    if canonical in columns:
                        raise ValueError(
                            f"{worksheet.title}: multiple columns map to {canonical!r}"
                        )
                    columns[canonical] = index

            missing = set(CANONICAL_COLUMNS) - columns.keys()
            if missing:
                raise ValueError(
                    f"{worksheet.title}: missing required columns: "
                    f"{', '.join(sorted(missing))}"
                )

            sheet_totals: dict[str, Any] = {
                "row_count": 0,
                **{field: Decimal("0") for field in TOTAL_FIELDS},
            }
            for row_number, values in enumerate(rows, start=2):
                if not any(value is not None and value != "" for value in values):
                    continue
                raw_row_counts[worksheet.title] += 1
                if _is_summary_row(values, columns):
                    summary_counts[worksheet.title] += 1
                    continue
                transaction_id_index = columns["transaction_id"]
                transaction_id = (
                    values[transaction_id_index]
                    if transaction_id_index < len(values)
                    else None
                )
                record = _row_dict(
                    values, columns, sheet=worksheet.title, row=row_number
                )
                transaction_id = record["transaction_id"]
                if not transaction_id:
                    raise ValueError(
                        f"{worksheet.title} row {row_number}: transaction_id is empty"
                    )
                sheet_totals["row_count"] += 1
                for field in TOTAL_FIELDS:
                    sheet_totals[field] += _decimal(record[field])

                record["source_sheet"] = worksheet.title
                record["source_row"] = row_number
                transactions.append(record)

            raw_totals[worksheet.title] = sheet_totals
    finally:
        workbook.close()

    return transactions, raw_totals, raw_row_counts, summary_counts


def _write_csv(
    path: Path, columns: tuple[str, ...], rows: list[dict[str, Any]]
) -> None:
    with path.open("w", newline="", encoding="utf-8") as output_file:
        writer = csv.DictWriter(output_file, fieldnames=columns, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def _reconciliation_report(
    raw_row_counts: dict[str, int],
    summary_counts: dict[str, int],
    raw_totals: dict[str, dict[str, Any]],
    duplicate_counts: dict[str, int],
    duplicate_totals: dict[str, dict[str, Any]],
    cleaned_totals: dict[str, dict[str, Any]],
) -> str:
    total_raw_rows = sum(raw_row_counts.values())
    total_summaries = sum(summary_counts.values())
    total_transactions = sum(sheet["row_count"] for sheet in raw_totals.values())
    total_duplicates = sum(duplicate_counts.values())
    total_cleaned = sum(sheet["row_count"] for sheet in cleaned_totals.values())

    lines = [
        "Consolidation summary",
        f"Raw row count (nonblank data rows, including summaries): {total_raw_rows}",
        f"Summary rows removed: {total_summaries}",
        f"Rows before duplicate removal: {total_transactions}",
        f"Duplicate count (flagged in audit): {total_duplicates}",
        f"Final clean row count: {total_cleaned}",
        "Count reconciliation (raw - summaries - duplicates - clean): "
        f"{total_raw_rows - total_summaries - total_duplicates - total_cleaned}",
        "",
        "Per-sheet numeric reconciliation; raw transaction totals exclude summary rows.",
        "Variance = raw transaction total - duplicate audit total - clean total.",
    ]

    headers = [
        "Sheet",
        "Raw rows",
        "Summary removed",
        "Before dedup",
        "Duplicates",
        "Clean rows",
    ]
    for field in TOTAL_FIELDS:
        headers.extend(
            (f"Raw {field}", f"Duplicate {field}", f"Clean {field}", f"Variance {field}")
        )

    table_rows: list[list[str]] = []
    for sheet, raw in raw_totals.items():
        cleaned = cleaned_totals[sheet]
        duplicate = duplicate_totals[sheet]
        row = [
            sheet,
            str(raw_row_counts[sheet]),
            str(summary_counts[sheet]),
            str(raw["row_count"]),
            str(duplicate_counts[sheet]),
            str(cleaned["row_count"]),
        ]
        for field in TOTAL_FIELDS:
            row.extend(
                (
                    _format_total(raw[field]),
                    _format_total(duplicate[field]),
                    _format_total(cleaned[field]),
                    _format_total(raw[field] - duplicate[field] - cleaned[field]),
                )
            )
        table_rows.append(row)

    total_row = [
        "TOTAL",
        str(total_raw_rows),
        str(total_summaries),
        str(total_transactions),
        str(total_duplicates),
        str(total_cleaned),
    ]
    for field in TOTAL_FIELDS:
        raw_total = sum(
            (sheet[field] for sheet in raw_totals.values()), Decimal("0")
        )
        duplicate_total = sum(
            (sheet[field] for sheet in duplicate_totals.values()), Decimal("0")
        )
        cleaned_total = sum(
            (sheet[field] for sheet in cleaned_totals.values()), Decimal("0")
        )
        total_row.extend(
            (
                _format_total(raw_total),
                _format_total(duplicate_total),
                _format_total(cleaned_total),
                _format_total(raw_total - duplicate_total - cleaned_total),
            )
        )
    table_rows.append(total_row)

    widths = [
        max(len(value) for value in column)
        for column in zip(headers, *table_rows)
    ]
    lines.append(" | ".join(value.ljust(widths[index]) for index, value in enumerate(headers)))
    lines.append("-+-".join("-" * width for width in widths))
    for row in table_rows:
        lines.append(
            " | ".join(
                value.ljust(widths[index]) if index == 0 else value.rjust(widths[index])
                for index, value in enumerate(row)
            )
        )
    return "\n".join(lines)


def _log_and_print(report: str) -> None:
    logger = logging.getLogger(f"{__name__}.report")
    logger.setLevel(logging.INFO)
    logger.propagate = False
    handler = logging.FileHandler(LOG_PATH, mode="w", encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
    logger.addHandler(handler)
    try:
        for line in report.splitlines():
            logger.info(line)
    finally:
        logger.removeHandler(handler)
        handler.close()
    print(report)


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    transactions, raw_totals, raw_row_counts, summary_counts = _load_transactions()

    first_occurrence: dict[str, dict[str, Any]] = {}
    cleaned: list[dict[str, Any]] = []
    duplicates: list[dict[str, Any]] = []
    duplicate_counts = {sheet: 0 for sheet in raw_totals}
    duplicate_totals = {
        sheet: {
            "row_count": 0,
            **{field: Decimal("0") for field in TOTAL_FIELDS},
        }
        for sheet in raw_totals
    }
    cleaned_totals = {
        sheet: {
            "row_count": 0,
            **{field: Decimal("0") for field in TOTAL_FIELDS},
        }
        for sheet in raw_totals
    }

    for record in transactions:
        key = str(record["transaction_id"]).strip().casefold()
        if key in first_occurrence:
            first = first_occurrence[key]
            duplicates.append(
                {
                    **record,
                    "kept_source_sheet": first["source_sheet"],
                    "kept_source_row": first["source_row"],
                    "reason": "duplicate transaction_id",
                }
            )
            duplicate_counts[record["source_sheet"]] += 1
            duplicate_total = duplicate_totals[record["source_sheet"]]
            duplicate_total["row_count"] += 1
            for field in TOTAL_FIELDS:
                duplicate_total[field] += _decimal(record[field])
            continue

        first_occurrence[key] = record
        cleaned.append(record)
        sheet_total = cleaned_totals[record["source_sheet"]]
        sheet_total["row_count"] += 1
        for field in TOTAL_FIELDS:
            sheet_total[field] += _decimal(record[field])

    _write_csv(CONSOLIDATED_PATH, OUTPUT_COLUMNS, cleaned)
    _write_csv(DUPLICATES_PATH, AUDIT_COLUMNS, duplicates)
    report = _reconciliation_report(
        raw_row_counts,
        summary_counts,
        raw_totals,
        duplicate_counts,
        duplicate_totals,
        cleaned_totals,
    )
    report = (
        f"{report}\n\nConsolidated CSV: {CONSOLIDATED_PATH}"
        f"\nDuplicates audit: {DUPLICATES_PATH}\nLog file: {LOG_PATH}"
    )
    _log_and_print(report)


if __name__ == "__main__":
    main()
