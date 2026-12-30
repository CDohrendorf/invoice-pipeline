"""Automated pytest suite for the PDF/CSV invoice pipeline."""

from __future__ import annotations

import csv
import json
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from openpyxl import load_workbook

from doc_pipeline.cli import main as cli_main
from doc_pipeline.exporter import export_clean_csv, export_error_report, export_excel_report
from doc_pipeline.parsers import (
    extract_csv_invoices,
    extract_pdf_invoice,
    parse_date_flexible,
    parse_decimal_flexible,
    parse_tax_rate,
    run_pipeline,
)

SAMPLE_DIR = Path(__file__).resolve().parents[1] / "sample_data"


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("2026-03-14", date(2026, 3, 14)),
        ("14.03.2026", date(2026, 3, 14)),
        ("03/22/2026", date(2026, 3, 22)),
        ("2026/04/02", date(2026, 4, 2)),
    ],
)
def test_parse_date_flexible(raw: str, expected: date) -> None:
    assert parse_date_flexible(raw) == expected


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("1.250,50", Decimal("1250.50")),
        ("1,250.50", Decimal("1250.50")),
        ("€ 890,00", Decimal("890.00")),
        ("$650.00", Decimal("650.00")),
        ("42,5", Decimal("42.50")),
    ],
)
def test_parse_decimal_flexible(raw: str, expected: Decimal) -> None:
    assert parse_decimal_flexible(raw) == expected


def test_parse_tax_rate_percent_and_decimal() -> None:
    assert parse_tax_rate("19%") == Decimal("0.1900")
    assert parse_tax_rate("7") == Decimal("0.0700")
    assert parse_tax_rate("0.19") == Decimal("0.1900")


def test_extract_valid_pdf_invoice() -> None:
    rec, issue = extract_pdf_invoice(SAMPLE_DIR / "invoice_2026_101.pdf")
    assert issue is None
    assert rec is not None
    assert rec.invoice_id == "INV-2026-101"
    assert rec.currency == "EUR"
    assert rec.total_amount == Decimal("1487.50")


def test_extract_corrupt_pdf_quarantined() -> None:
    rec, issue = extract_pdf_invoice(SAMPLE_DIR / "invoice_2026_103_missing_total.pdf")
    assert rec is None
    assert issue is not None
    assert issue.error_type == "VALIDATION_ERROR"
    assert "total_amount" in issue.message


def test_extract_messy_csv_normalizes_and_quarantines() -> None:
    records, issues = extract_csv_invoices(SAMPLE_DIR / "vendor_export_messy.csv")
    ids = [r.invoice_id for _, r in records]
    assert "INV-2026-201" in ids
    assert "INV-2026-202" in ids
    assert "INV-2026-203" in ids
    assert "INV-2026-206" in ids
    # Row 204 (invalid date) and Row 205 (math mismatch) must be quarantined
    assert len(issues) == 2
    messages = " | ".join(i.message for i in issues)
    assert "Unrecognized date format" in messages
    assert "does not match" in messages


def test_ambiguous_dot_thousands_separator_quarantined() -> None:
    with pytest.raises(ValueError, match="Ambiguous"):
        parse_decimal_flexible("1.000")
    with pytest.raises(ValueError, match="Ambiguous"):
        parse_decimal_flexible("1.250.000")


def test_cp1252_csv_and_binary_csv_do_not_crash_batch(tmp_path: Path) -> None:
    cp1252_csv = tmp_path / "mueller.csv"
    cp1252_csv.write_bytes(
        "Invoice No;Date;Vendor;Currency;Net;VAT;Total;Status\n"
        "INV-9001;14.03.2026;Müller Technik GmbH;EUR;100,00;19%;119,00;Bezahlt\n".encode("cp1252")
    )
    corrupt_csv = tmp_path / "corrupt.csv"
    corrupt_csv.write_bytes(b"\x00\xff\xfe\x00not-a-csv")

    result = run_pipeline(tmp_path)
    assert len(result.records_valid) == 1
    assert result.records_valid[0].vendor == "Müller Technik GmbH"
    assert len(result.issues) == 1
    assert result.issues[0].error_type == "PARSE_ERROR"


def test_spreadsheet_formula_injection_is_neutralized(tmp_path: Path) -> None:
    malicious = tmp_path / "inject.csv"
    malicious.write_text(
        "Invoice No;Date;Vendor;Currency;Net;VAT;Total;Status\n"
        "INV-9002;2026-04-01;=1+1;EUR;100.00;19%;119.00;Paid\n",
        encoding="utf-8",
    )
    result = run_pipeline(tmp_path)
    csv_out = export_clean_csv(result, tmp_path / "out.csv")
    xlsx_out = export_excel_report(result, tmp_path / "out.xlsx")

    with csv_out.open(encoding="utf-8") as handle:
        row = next(csv.DictReader(handle))
    assert row["vendor"] == "'=1+1"

    wb = load_workbook(xlsx_out, data_only=False)
    vendor_cell = wb["Clean Invoices"]["C2"]
    assert vendor_cell.data_type == "s"
    assert vendor_cell.value == "'=1+1"


def test_run_pipeline_deduplicates_across_pdf_and_csv() -> None:
    result = run_pipeline(SAMPLE_DIR)
    assert result.files_scanned == 4
    valid_ids = [r.invoice_id for r in result.records_valid]
    assert valid_ids == [
        "INV-2026-101",
        "INV-2026-201",
        "INV-2026-102",
        "INV-2026-202",
        "INV-2026-203",
        "INV-2026-206",
    ]
    error_types = sorted(i.error_type for i in result.issues)
    assert error_types == ["DUPLICATE", "VALIDATION_ERROR", "VALIDATION_ERROR", "VALIDATION_ERROR"]
    dup_issue = next(i for i in result.issues if i.error_type == "DUPLICATE")
    assert dup_issue.location == "row 2"


def test_exports_csv_excel_and_error_json(tmp_path: Path) -> None:
    result = run_pipeline(SAMPLE_DIR)
    csv_out = export_clean_csv(result, tmp_path / "clean_records.csv")
    xlsx_out = export_excel_report(result, tmp_path / "clean_report.xlsx")
    err_out = export_error_report(result, tmp_path / "validation_errors.json")

    with csv_out.open(encoding="utf-8") as handle:
        rows = list(csv.DictReader(handle))
    assert len(rows) == 6
    assert rows[0]["invoice_id"] == "INV-2026-101"

    wb = load_workbook(xlsx_out, data_only=False)
    assert wb.sheetnames == ["Clean Invoices", "Summary", "Quarantined Issues"]
    ws = wb["Clean Invoices"]
    assert ws["G8"].value == '=SUMIF(D2:D7,"EUR",G2:G7)'
    assert ws["G9"].value == '=SUMIF(D2:D7,"USD",G2:G7)'

    err_payload = json.loads(err_out.read_text(encoding="utf-8"))
    assert err_payload["summary"]["valid_records"] == 6
    assert err_payload["summary"]["quarantined_issues"] == 4


def test_cli_normal_and_strict_exit_codes(tmp_path: Path) -> None:
    code_ok = cli_main(["run", "--input", str(SAMPLE_DIR), "--output", str(tmp_path / "run1")])
    assert code_ok == 0
    assert (tmp_path / "run1" / "clean_report.xlsx").exists()

    code_strict = cli_main(
        ["run", "--input", str(SAMPLE_DIR), "--output", str(tmp_path / "run2"), "--strict"]
    )
    assert code_strict == 2
