"""Command-line entry point for the PDF/CSV invoice pipeline."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .exporter import export_clean_csv, export_error_report, export_excel_report
from .parsers import run_pipeline


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="doc-pipeline",
        description="Batch extract, normalize, validate, and export PDF/CSV invoice folders.",
    )
    sub = parser.add_subparsers(dest="command", required=True)
    run_cmd = sub.add_parser("run", help="Process a folder of PDF and CSV files.")
    run_cmd.add_argument("--input", required=True, type=Path, help="Input directory containing PDF/CSV files.")
    run_cmd.add_argument("--output", required=True, type=Path, help="Output directory for CSV, XLSX, and error JSON.")
    run_cmd.add_argument(
        "--strict",
        action="store_true",
        help="Return exit code 2 if any record is quarantined.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.command == "run":
        if not args.input.exists() or not args.input.is_dir():
            print(f"Error: input directory not found: {args.input}", file=sys.stderr)
            return 1

        result = run_pipeline(args.input)
        csv_path = export_clean_csv(result, args.output / "clean_records.csv")
        xlsx_path = export_excel_report(result, args.output / "clean_report.xlsx")
        err_path = export_error_report(result, args.output / "validation_errors.json")

        totals_str = ", ".join(f"{cur} {val:,.2f}" for cur, val in result.totals_by_currency.items()) or "none"
        print(f"Scanned files   : {result.files_scanned}")
        print(f"Valid invoices  : {len(result.records_valid)}")
        print(f"Quarantined     : {len(result.issues)}")
        print(f"Totals          : {totals_str}")
        print(f"Clean CSV       : {csv_path}")
        print(f"Excel Report    : {xlsx_path}")
        print(f"Error Report    : {err_path}")

        if args.strict and result.issues:
            return 2
        return 0
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
