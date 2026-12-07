# Multi-Sheet Financial Reconciliation Pipeline

An automated, governed Python ETL pipeline that consolidates multi-sheet Excel workbooks into a single clean dataset, isolates duplicate transactions for audit, and enforces strict reconciliation checks without modifying source files.

## Business Problem
Monthly operational and financial records often arrive split across multiple Excel tabs with inconsistent column headers, embedded subtotal rows, and duplicate transaction entries. Manually merging sheets risks double-counting revenue or expenses, silently dropping anomalies, and altering raw source files.

This pipeline automates the consolidation process while preserving a complete audit trail from raw input to cleaned output.

## Key Features
- *Non-Destructive Ingestion:* Reads raw .xlsx workbooks in read-only mode, leaving source files completely untouched (verified via SHA-256 hash check).
- *Schema Normalization:* Standardizes column headers across all worksheets into consistent snake_case fields and tracks the originating sheet for every record.
- *Summary Row Filtering:* Detects and removes embedded subtotal/total rows so summary figures are never double-counted as individual transactions.
- *Duplicate Quarantine & Audit:* Flags duplicate transaction records and exports them to data/processed/duplicates_audit.csv rather than silently discarding them.
- *Automated Reconciliation Summary:* Logs raw vs. cleaned row counts, removed summary rows, quarantined duplicates, and numeric column totals (Amount, Debit, Credit) to consolidation.log.
- *Governance & Data Security:* Enforces agent and engineering guardrails via AGENTS.md and excludes raw data files from version control via .gitignore.

## Project Structure
```text
multi-sheet-reconciliation-pipeline/
├── AGENTS.md                  # Engineering and data governance rules
├── .gitignore                 # Excludes raw data and local artifacts from Git
├── generate_mock_excel.py     # Generates synthetic multi-sheet Excel test data
├── src/
│   └── consolidate.py         # Core consolidation, cleaning, and reconciliation script
├── tests/
│   └── test_pipeline.py       # Automated unit and reconciliation verification tests
└── data/
    ├── raw/                   # Local input workbooks (ignored by Git)
    └── processed/             # Generated clean CSV, duplicate audit CSV, and logs
