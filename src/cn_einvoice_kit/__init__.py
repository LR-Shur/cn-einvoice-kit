"""cn-einvoice-kit: Offline China e-Invoice (XML / OFD / PDF) parser, auditor, and exporter."""

from __future__ import annotations

from cn_einvoice_kit.auditor import audit_invoices
from cn_einvoice_kit.exporters import export_csv, export_excel, export_json
from cn_einvoice_kit.models import (
    STATUS_BUYER_MISMATCH,
    STATUS_DUPLICATE,
    STATUS_MATH_MISMATCH,
    STATUS_OK,
    STATUS_PARSE_ERROR,
    AuditSummary,
    InvoiceLineItem,
    InvoiceRecord,
)
from cn_einvoice_kit.parsers import SUPPORTED_EXTENSIONS, parse_folder, parse_invoice

__version__ = "0.1.0"

__all__ = [
    "__version__",
    "SUPPORTED_EXTENSIONS",
    "STATUS_OK",
    "STATUS_DUPLICATE",
    "STATUS_MATH_MISMATCH",
    "STATUS_BUYER_MISMATCH",
    "STATUS_PARSE_ERROR",
    "InvoiceLineItem",
    "InvoiceRecord",
    "AuditSummary",
    "parse_invoice",
    "parse_folder",
    "audit_invoices",
    "export_excel",
    "export_csv",
    "export_json",
]
