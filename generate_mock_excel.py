"""Generate a messy five-day transaction workbook for reconciliation testing."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


OUTPUT_PATH = Path(__file__).parent / "data" / "raw" / "daily_records_october.xlsx"

SHEETS = [
    {
        "name": "Oct_01",
        "headers": ["Transaction ID", "Account ID", "Date", "Description", "Amount", "Debit", "Credit"],
        "rows": [
            ["TXN-1001", "ACCT-204", "2026-10-01", "Payroll deposit", 2450.00, None, 2450.00],
            ["TXN-1002", "ACCT-317", "2026-10-01", "Grocery store", -86.42, 86.42, None],
            ["TXN-1003", "ACCT-108", "2026-10-01", "Electric utility", -124.80, 124.80, None],
            ["TXN-1004", "ACCT-552", "2026-10-01", "Online transfer", -300.00, 300.00, None],
        ],
    },
    {
        "name": "Oct_02",
        "headers": ["Transaction_ID", "Account_ID", "Date", "Description", "Amount (USD)", "Debit", "Credit"],
        "rows": [
            ["TXN-1005", "ACCT-108", "2026-10-02", "Fuel station", -54.17, 54.17, None],
            ["TXN-1006", "ACCT-204", "2026-10-02", "Restaurant", -42.60, 42.60, None],
            ["TXN-1007", "ACCT-317", "2026-10-02", "Monthly subscription", -12.99, 12.99, None],
            ["TXN-1008", "ACCT-552", "2026-10-02", "Refund", 28.50, None, 28.50],
        ],
    },
    {
        "name": "Oct_03",
        "headers": ["Txn ID", "Account Number", "Date", "Memo", "Amount", "Debit Amount", "Credit Amount"],
        "rows": [
            ["TXN-1009", "ACCT-204", "2026-10-03", "Pharmacy", -19.35, 19.35, None],
            ["TXN-1010", "ACCT-317", "2026-10-03", "Internet bill", -79.99, 79.99, None],
            ["TXN-1011", "ACCT-303", "2026-10-03", "Cash withdrawal", -100.00, 100.00, None],
            ["TXN-1012", "ACCT-108", "2026-10-03", "Interest credit", 3.42, None, 3.42],
        ],
    },
    {
        "name": "Oct_04",
        "headers": ["Transaction ID", "Account ID", "Date", "Description", "Amount", "Debit", "Credit"],
        "rows": [
            ["TXN-1005", "ACCT-108", "2026-10-04", "Fuel station", -54.17, 54.17, None],
            ["TXN-1002", "ACCT-317", "2026-10-04", "Grocery store", -86.42, 86.42, None],
            ["TXN-1013", "ACCT-552", "2026-10-04", "Car insurance", -142.75, 142.75, None],
            ["TXN-1014", "ACCT-204", "2026-10-04", "Book shop", -31.20, None, None],
            ["TXN-1015", "ACCT-108", "2026-10-04", "Consulting payment", 875.00, None, 875.00],
        ],
    },
    {
        "name": "Oct_05",
        "headers": ["Transaction ID", "Account ID", "Date", "Description", "Amount", "Debit", "Credit"],
        "rows": [
            ["TXN-1016", "ACCT-317", "2026-10-05", "Transit pass", -65.00, 65.00, None],
            ["TXN-1017", "ACCT-552", "2026-10-05", "Home supplies", -47.83, 47.83, None],
            ["TXN-1011", "ACCT-303", "2026-10-05", "Cash withdrawal", -100.00, 100.00, None],
            ["TXN-1018", "ACCT-204", "2026-10-05", "Mobile phone bill", -58.25, 58.25, None],
        ],
        "summary": True,
    },
]


def main() -> None:
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    workbook.remove(workbook.active)

    for sheet_data in SHEETS:
        worksheet = workbook.create_sheet(sheet_data["name"])
        worksheet.append(sheet_data["headers"])
        for cell in worksheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")

        for row in sheet_data["rows"]:
            worksheet.append(row)

        if sheet_data.get("summary"):
            total_amount = sum(row[4] for row in sheet_data["rows"] if row[4] is not None)
            total_debit = sum(row[5] for row in sheet_data["rows"] if row[5] is not None)
            total_credit = sum(row[6] for row in sheet_data["rows"] if row[6] is not None)
            worksheet.append(
                ["SUMMARY", "", "2026-10-05", "Daily total", total_amount, total_debit, total_credit]
            )
            for cell in worksheet[worksheet.max_row]:
                cell.font = Font(bold=True)

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for column in worksheet.columns:
            width = max(len(str(cell.value or "")) for cell in column) + 2
            worksheet.column_dimensions[column[0].column_letter].width = min(width, 24)

    workbook.save(OUTPUT_PATH)
    print(f"Created {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
