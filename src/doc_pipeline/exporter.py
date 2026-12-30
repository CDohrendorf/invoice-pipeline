"""Exporters for clean CSV, styled multi-sheet Excel (.xlsx), and JSON error reports."""

from __future__ import annotations

import csv
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import PipelineResult

CSV_HEADERS = [
    "invoice_id",
    "issue_date",
    "vendor",
    "currency",
    "net_amount",
    "tax_rate",
    "total_amount",
    "status",
    "source_file",
]

FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")


def sanitize_spreadsheet_cell(value: str) -> str:
    """Neutralize CSV/Excel formula injection (OWASP CSV injection defense)."""
    if value and value[0] in FORMULA_PREFIXES:
        return f"'{value}"
    return value


def export_clean_csv(result: PipelineResult, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(CSV_HEADERS)
        for rec in result.records_valid:
            writer.writerow(
                [
                    sanitize_spreadsheet_cell(rec.invoice_id),
                    rec.issue_date.isoformat(),
                    sanitize_spreadsheet_cell(rec.vendor),
                    rec.currency,
                    f"{rec.net_amount:.2f}",
                    f"{rec.tax_rate:.4f}",
                    f"{rec.total_amount:.2f}",
                    rec.status,
                    sanitize_spreadsheet_cell(rec.source_file),
                ]
            )
    return output_path


def export_error_report(result: PipelineResult, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "summary": {
            "files_scanned": result.files_scanned,
            "valid_records": len(result.records_valid),
            "quarantined_issues": len(result.issues),
            "totals_by_currency": {k: f"{v:.2f}" for k, v in result.totals_by_currency.items()},
        },
        "issues": [issue.model_dump(mode="json") for issue in result.issues],
    }
    output_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return output_path


def export_excel_report(result: PipelineResult, output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    bold_font = Font(bold=True)
    warn_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

    # Sheet 1: Clean Invoices
    ws = wb.active
    ws.title = "Clean Invoices"
    headers = [
        "Invoice ID",
        "Issue Date",
        "Vendor",
        "Currency",
        "Net Amount",
        "Tax Rate",
        "Total Amount",
        "Status",
        "Source File",
    ]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    for rec in result.records_valid:
        row_idx = ws.max_row + 1
        row_values = [
            sanitize_spreadsheet_cell(rec.invoice_id),
            rec.issue_date.isoformat(),
            sanitize_spreadsheet_cell(rec.vendor),
            rec.currency,
            float(rec.net_amount),
            float(rec.tax_rate),
            float(rec.total_amount),
            rec.status,
            sanitize_spreadsheet_cell(rec.source_file),
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            if isinstance(val, str):
                cell.data_type = "s"

    for row_idx in range(2, len(result.records_valid) + 2):
        ws.cell(row=row_idx, column=5).number_format = "#,##0.00"
        ws.cell(row=row_idx, column=6).number_format = "0.0%"
        ws.cell(row=row_idx, column=7).number_format = "#,##0.00"

    if result.records_valid:
        last_data_row = len(result.records_valid) + 1
        for offset, currency in enumerate(sorted(result.totals_by_currency.keys()), start=1):
            sum_row = last_data_row + offset
            ws.cell(row=sum_row, column=1, value=f"TOTAL ({currency})").font = bold_font
            net_sum = ws.cell(
                row=sum_row,
                column=5,
                value=f'=SUMIF(D2:D{last_data_row},"{currency}",E2:E{last_data_row})',
            )
            net_sum.font = bold_font
            net_sum.number_format = "#,##0.00"
            tot_sum = ws.cell(
                row=sum_row,
                column=7,
                value=f'=SUMIF(D2:D{last_data_row},"{currency}",G2:G{last_data_row})',
            )
            tot_sum.font = bold_font
            tot_sum.number_format = "#,##0.00"

    ws.freeze_panes = "A2"
    _autofit_columns(ws)

    # Sheet 2: Summary
    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    for col_idx in (1, 2):
        ws_sum.cell(row=1, column=col_idx).fill = header_fill
        ws_sum.cell(row=1, column=col_idx).font = header_font

    ws_sum.append(["Files Scanned", result.files_scanned])
    ws_sum.append(["Valid Invoices", len(result.records_valid)])
    ws_sum.append(["Quarantined Issues", len(result.issues)])
    for currency, total in result.totals_by_currency.items():
        ws_sum.append([f"Total ({currency})", float(total)])
        ws_sum.cell(row=ws_sum.max_row, column=2).number_format = "#,##0.00"
    _autofit_columns(ws_sum)

    # Sheet 3: Quarantined Issues
    ws_err = wb.create_sheet("Quarantined Issues")
    err_headers = ["Source File", "Location", "Error Type", "Message"]
    ws_err.append(err_headers)
    for col_idx in range(1, len(err_headers) + 1):
        ws_err.cell(row=1, column=col_idx).fill = header_fill
        ws_err.cell(row=1, column=col_idx).font = header_font

    for issue in result.issues:
        row_idx = ws_err.max_row + 1
        err_vals = [
            sanitize_spreadsheet_cell(issue.source_file),
            sanitize_spreadsheet_cell(issue.location),
            issue.error_type,
            sanitize_spreadsheet_cell(issue.message),
        ]
        for col_idx, val in enumerate(err_vals, start=1):
            cell = ws_err.cell(row=row_idx, column=col_idx, value=val)
            cell.data_type = "s"
            cell.fill = warn_fill
    ws_err.freeze_panes = "A2"
    _autofit_columns(ws_err)

    wb.save(str(output_path))
    return output_path


def _autofit_columns(ws) -> None:
    for col_cells in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col_cells)
        col_letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[col_letter].width = min(max_len + 4, 52)
