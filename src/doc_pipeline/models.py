"""Pydantic schemas for normalized invoice records and pipeline diagnostics."""

from __future__ import annotations

from datetime import date
from decimal import Decimal
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator


class InvoiceRecord(BaseModel):
    """Normalized, validated invoice record ready for CSV/Excel export."""

    model_config = ConfigDict(str_strip_whitespace=True)

    invoice_id: str = Field(..., min_length=3, max_length=64)
    issue_date: date
    vendor: str = Field(..., min_length=2, max_length=120)
    currency: Literal["EUR", "USD", "GBP"]
    net_amount: Decimal = Field(..., gt=Decimal("0"))
    tax_rate: Decimal = Field(..., ge=Decimal("0"), le=Decimal("0.30"))
    total_amount: Decimal = Field(..., gt=Decimal("0"))
    status: Literal["PAID", "OPEN", "OVERDUE"] = "OPEN"
    source_file: str

    @field_validator("invoice_id")
    @classmethod
    def normalize_invoice_id(cls, value: str) -> str:
        cleaned = value.strip().upper()
        if " " in cleaned:
            raise ValueError("invoice_id must not contain spaces")
        return cleaned

    @model_validator(mode="after")
    def check_total_consistency(self) -> "InvoiceRecord":
        expected = (self.net_amount * (Decimal("1") + self.tax_rate)).quantize(
            Decimal("0.01")
        )
        if abs(expected - self.total_amount) > Decimal("0.02"):
            raise ValueError(
                f"total_amount ({self.total_amount}) does not match "
                f"net_amount * (1 + tax_rate) ({expected})"
            )
        return self


class ValidationIssue(BaseModel):
    """Structured record of a skipped/quarantined row or PDF."""

    source_file: str
    location: str
    error_type: Literal["PARSE_ERROR", "VALIDATION_ERROR", "DUPLICATE"]
    message: str
    raw_data: dict[str, Any] = Field(default_factory=dict)


class PipelineResult(BaseModel):
    """Aggregated outcome of one batch pipeline run."""

    files_scanned: int
    records_valid: list[InvoiceRecord] = Field(default_factory=list)
    issues: list[ValidationIssue] = Field(default_factory=list)

    @property
    def totals_by_currency(self) -> dict[str, Decimal]:
        totals: dict[str, Decimal] = {}
        for rec in self.records_valid:
            totals[rec.currency] = totals.get(rec.currency, Decimal("0.00")) + rec.total_amount
        return dict(sorted(totals.items()))
