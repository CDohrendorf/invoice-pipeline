"""Parsers and normalizers for PDF invoices and messy vendor CSV exports."""

from __future__ import annotations

import csv
import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from pydantic import ValidationError
from pypdf import PdfReader

from .models import InvoiceRecord, PipelineResult, ValidationIssue

CURRENCY_MAP = {
    "EUR": "EUR",
    "€": "EUR",
    "EURO": "EUR",
    "USD": "USD",
    "$": "USD",
    "US$": "USD",
    "GBP": "GBP",
    "£": "GBP",
}

STATUS_MAP = {
    "PAID": "PAID",
    "BEZAHLT": "PAID",
    "SETTLED": "PAID",
    "OPEN": "OPEN",
    "OFFEN": "OPEN",
    "UNPAID": "OPEN",
    "OVERDUE": "OVERDUE",
    "UEBERFAELLIG": "OVERDUE",
    "ÜBERFÄLLIG": "OVERDUE",
}

DATE_FORMATS = (
    "%Y-%m-%d",
    "%d.%m.%Y",
    "%Y/%m/%d",
    "%m/%d/%Y",
)

PDF_FIELD_PATTERNS: dict[str, re.Pattern[str]] = {
    "invoice_id": re.compile(r"Invoice\s*(?:No\.?|Number|ID)\s*[:#]\s*([A-Za-z0-9\-_]+)", re.I),
    "issue_date": re.compile(r"(?:Issue\s*)?Date\s*:\s*([0-9./\-]+)", re.I),
    "vendor": re.compile(r"Vendor\s*:\s*(.+)", re.I),
    "currency": re.compile(r"Currency\s*:\s*([A-Za-z€$£]+)", re.I),
    "net_amount": re.compile(r"Net\s*Amount\s*:\s*([0-9.,\s€$£]+)", re.I),
    "tax_rate": re.compile(r"Tax\s*Rate\s*:\s*([0-9.,\s%]+)", re.I),
    "total_amount": re.compile(r"Total\s*Amount\s*:\s*([0-9.,\s€$£]+)", re.I),
    "status": re.compile(r"Status\s*:\s*([A-Za-zÄÖÜäöüß]+)", re.I),
}


def parse_date_flexible(raw: str) -> date:
    """Parse common ISO, EU (DD.MM.YYYY), and US (MM/DD/YYYY) dates."""
    text = raw.strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Unrecognized date format: {raw!r}")


def parse_decimal_flexible(raw: str) -> Decimal:
    """Normalize European ('1.250,50') and US ('1,250.50') decimal strings.

    Rejects ambiguous dot-grouped integers like '1.000' (could mean 1.000 or 1000)
    so bad inputs are quarantined instead of silently mis-scaled by 1000x.
    """
    text = re.sub(r"[€$£\s]", "", raw.strip())
    if not text:
        raise ValueError("Empty numeric value")

    if "," in text and "." in text:
        # Whichever separator comes last is the decimal mark.
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        # Single comma with 1-2 trailing digits -> decimal comma; else thousands sep.
        parts = text.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2):
            text = f"{parts[0]}.{parts[1]}"
        else:
            text = text.replace(",", "")
    elif "." in text:
        # Reject ambiguous thousands-grouped values like "1.000" or "1.250.000"
        if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", text):
            raise ValueError(
                f"Ambiguous thousands/decimal separator in {raw!r}; use explicit decimals (e.g. '1000.00' or '1.000,00')"
            )

    try:
        return Decimal(text).quantize(Decimal("0.01"))
    except InvalidOperation as exc:
        raise ValueError(f"Invalid decimal number: {raw!r}") from exc


def parse_tax_rate(raw: str) -> Decimal:
    """Accept either percentage ('19%', '19') or decimal ('0.19')."""
    text = raw.strip()
    is_pct = "%" in text
    cleaned = text.replace("%", "").replace(",", ".").strip()
    try:
        value = Decimal(cleaned)
    except InvalidOperation as exc:
        raise ValueError(f"Invalid tax rate: {raw!r}") from exc

    if is_pct or value > Decimal("1"):
        value = value / Decimal("100")
    return value.quantize(Decimal("0.0001"))


def normalize_currency(raw: str) -> str:
    key = raw.strip().upper()
    if key in CURRENCY_MAP:
        return CURRENCY_MAP[key]
    raise ValueError(f"Unsupported currency: {raw!r}")


def normalize_status(raw: str | None) -> str:
    if not raw or not raw.strip():
        return "OPEN"
    key = raw.strip().upper()
    if key in STATUS_MAP:
        return STATUS_MAP[key]
    raise ValueError(f"Unsupported status: {raw!r}")


def build_invoice_record(raw: dict[str, Any], source_file: str) -> InvoiceRecord:
    """Convert raw extracted string fields into a validated InvoiceRecord."""
    missing = [
        k
        for k in ("invoice_id", "issue_date", "vendor", "currency", "net_amount", "tax_rate", "total_amount")
        if not str(raw.get(k, "")).strip()
    ]
    if missing:
        raise ValueError(f"Missing required field(s): {', '.join(missing)}")

    return InvoiceRecord(
        invoice_id=str(raw["invoice_id"]),
        issue_date=parse_date_flexible(str(raw["issue_date"])),
        vendor=str(raw["vendor"]).strip(),
        currency=normalize_currency(str(raw["currency"])),
        net_amount=parse_decimal_flexible(str(raw["net_amount"])),
        tax_rate=parse_tax_rate(str(raw["tax_rate"])),
        total_amount=parse_decimal_flexible(str(raw["total_amount"])),
        status=normalize_status(raw.get("status")),
        source_file=source_file,
    )


def extract_pdf_invoice(pdf_path: Path) -> tuple[InvoiceRecord | None, ValidationIssue | None]:
    """Extract structured invoice fields from a text-based PDF."""
    try:
        reader = PdfReader(str(pdf_path))
        full_text = "\n".join(page.extract_text() or "" for page in reader.pages)
    except Exception as exc:
        return None, ValidationIssue(
            source_file=pdf_path.name,
            location="pdf",
            error_type="PARSE_ERROR",
            message=f"Could not read PDF: {exc}",
        )

    extracted: dict[str, str] = {}
    for field_name, pattern in PDF_FIELD_PATTERNS.items():
        match = pattern.search(full_text)
        if match:
            extracted[field_name] = match.group(1).strip()

    try:
        record = build_invoice_record(extracted, source_file=pdf_path.name)
        return record, None
    except (ValueError, ValidationError) as exc:
        return None, ValidationIssue(
            source_file=pdf_path.name,
            location="pdf",
            error_type="VALIDATION_ERROR",
            message=_format_error(exc),
            raw_data=extracted,
        )


def _detect_delimiter(sample_text: str) -> str:
    semicolons = sample_text.count(";")
    commas = sample_text.count(",")
    return ";" if semicolons > commas else ","


def _read_text_with_fallback(path: Path) -> str:
    """Read UTF-8 (with optional BOM) first, falling back to Windows-1252."""
    raw_bytes = path.read_bytes()
    if b"\x00" in raw_bytes:
        raise ValueError("Binary NUL bytes detected in CSV file")
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return raw_bytes.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ValueError("Unsupported character encoding (tried UTF-8 and Windows-1252)")


def extract_csv_invoices(csv_path: Path) -> tuple[list[tuple[int, InvoiceRecord]], list[ValidationIssue]]:
    """Parse messy vendor CSV files with automatic delimiter, encoding, and header normalization."""
    records: list[tuple[int, InvoiceRecord]] = []
    issues: list[ValidationIssue] = []

    try:
        raw_text = _read_text_with_fallback(csv_path)
    except (OSError, ValueError) as exc:
        issues.append(
            ValidationIssue(
                source_file=csv_path.name,
                location="file",
                error_type="PARSE_ERROR",
                message=f"Could not decode CSV: {exc}",
            )
        )
        return records, issues

    lines = raw_text.splitlines()
    first_line = lines[0] if lines else ""
    delimiter = _detect_delimiter(first_line)

    reader = csv.DictReader(lines, delimiter=delimiter)
    alias_map = {
        "invoice_no": "invoice_id",
        "invoice_number": "invoice_id",
        "invoice": "invoice_id",
        "id": "invoice_id",
        "date": "issue_date",
        "invoice_date": "issue_date",
        "supplier": "vendor",
        "company": "vendor",
        "net": "net_amount",
        "subtotal": "net_amount",
        "vat": "tax_rate",
        "tax": "tax_rate",
        "total": "total_amount",
        "gross": "total_amount",
    }

    for raw_row in reader:
        row_num = reader.line_num
        normalized_row: dict[str, Any] = {}
        for k, v in raw_row.items():
            if k is None:
                continue
            key = k.strip().lower().replace(" ", "_")
            canonical = alias_map.get(key, key)
            normalized_row[canonical] = (v or "").strip()

        # Skip completely blank lines
        if not any(normalized_row.values()):
            continue

        try:
            record = build_invoice_record(normalized_row, source_file=csv_path.name)
            records.append((row_num, record))
        except (ValueError, ValidationError) as exc:
            issues.append(
                ValidationIssue(
                    source_file=csv_path.name,
                    location=f"row {row_num}",
                    error_type="VALIDATION_ERROR",
                    message=_format_error(exc),
                    raw_data=normalized_row,
                )
            )

    return records, issues


def _format_error(exc: Exception) -> str:
    if isinstance(exc, ValidationError):
        parts = [f"{'.'.join(str(x) for x in err['loc']) or 'record'}: {err['msg']}" for err in exc.errors()]
        return "; ".join(parts)
    return str(exc)


def run_pipeline(input_dir: Path) -> PipelineResult:
    """Scan a directory for PDF and CSV files, validate, and deduplicate by invoice_id."""
    files = sorted(
        p for p in input_dir.iterdir() if p.is_file() and p.suffix.lower() in {".pdf", ".csv"}
    )
    seen_ids: dict[str, str] = {}
    valid_records: list[InvoiceRecord] = []
    all_issues: list[ValidationIssue] = []

    def accept_or_duplicate(rec: InvoiceRecord, location: str) -> None:
        if rec.invoice_id in seen_ids:
            all_issues.append(
                ValidationIssue(
                    source_file=rec.source_file,
                    location=location,
                    error_type="DUPLICATE",
                    message=f"Duplicate invoice_id {rec.invoice_id} (already seen in {seen_ids[rec.invoice_id]})",
                    raw_data={"invoice_id": rec.invoice_id, "vendor": rec.vendor, "total_amount": str(rec.total_amount)},
                )
            )
            return
        seen_ids[rec.invoice_id] = rec.source_file
        valid_records.append(rec)

    for path in files:
        if path.suffix.lower() == ".pdf":
            rec, issue = extract_pdf_invoice(path)
            if issue:
                all_issues.append(issue)
            elif rec:
                accept_or_duplicate(rec, "pdf")
        elif path.suffix.lower() == ".csv":
            recs, issues = extract_csv_invoices(path)
            all_issues.extend(issues)
            for row_num, rec in recs:
                accept_or_duplicate(rec, f"row {row_num}")

    valid_records.sort(key=lambda r: (r.issue_date, r.invoice_id))
    return PipelineResult(
        files_scanned=len(files),
        records_valid=valid_records,
        issues=all_issues,
    )
