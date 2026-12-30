# Batch PDF & CSV Invoice Data Pipeline (Portfolio Demo)

> **Note:** Self-initiated portfolio demo using synthetic sample invoices and vendor exports.

A production-style Python CLI that ingests mixed folders of **PDF invoices** and **messy CSV exports**, normalizes inconsistent date/number formats, validates every record with **Pydantic v2**, detects duplicates across sources, quarantines invalid rows without crashing the batch, and exports clean **CSV**, a styled **multi-sheet Excel report (`.xlsx`)**, and a **structured JSON error log**.

## What It Solves
- **Mixed inputs:** Extracts fields from text-based PDFs (`pypdf`) and auto-detects `;` vs `,` delimiters plus UTF-8 (with BOM) or Windows-1252 (`cp1252`) vendor CSVs.
- **Format chaos:** Normalizes ISO (`YYYY-MM-DD`), EU (`DD.MM.YYYY`), and US (`MM/DD/YYYY` when slash-separated) dates, European (`1.250,50`) and US (`1,250.50`) decimals, and currency symbols (`€`, `$`, `£`). Ambiguous dot-grouped numbers like `1.000` are quarantined instead of mis-scaled.
- **Data integrity & safety:** Verifies `net_amount * (1 + tax_rate) == total_amount` (±0.02 rounding tolerance), catches duplicate `invoice_id`s across PDF and CSV files, and neutralizes spreadsheet formula injection (`=`, `+`, `-`, `@`) in CSV/Excel outputs.
- **Zero silent failures:** Invalid rows/PDFs or unreadable CSVs are isolated in `validation_errors.json` and the Excel `Quarantined Issues` tab while all valid records export cleanly.

## Quick Start
```bash
pip install -e ".[dev]"
python -m doc_pipeline run --input sample_data --output output_example
```

Run automated tests:
```bash
pytest -v
```

## Outputs
| File | Description |
|---|---|
| `clean_records.csv` | Standardized UTF-8 CSV sorted by date and invoice ID |
| `clean_report.xlsx` | 3-sheet Excel workbook (`Clean Invoices` with currency-aware `SUMIF` formulas, `Summary`, `Quarantined Issues`) |
| `validation_errors.json` | Machine-readable diagnostics with source file, row location, error type, and raw fields |

## About this project

Personal demo project with fictional sample data, built with AI coding agents.
