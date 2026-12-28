"""Data models for China e-Invoice parsing and financial auditing."""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Dict, List

STATUS_OK = "OK"
STATUS_DUPLICATE = "DUPLICATE"
STATUS_MATH_MISMATCH = "MATH_MISMATCH"
STATUS_BUYER_MISMATCH = "BUYER_MISMATCH"
STATUS_PARSE_ERROR = "PARSE_ERROR"

STATUS_LABELS_ZH: Dict[str, str] = {
    STATUS_OK: "正常",
    STATUS_DUPLICATE: "重复发票",
    STATUS_MATH_MISMATCH: "勾稽异常",
    STATUS_BUYER_MISMATCH: "抬头不符",
    STATUS_PARSE_ERROR: "解析异常",
}


@dataclass
class InvoiceLineItem:
    """Single goods or service line item extracted from an e-invoice."""

    name: str = ""
    spec: str = ""
    unit: str = ""
    quantity: str = ""
    unit_price: str = ""
    amount: float = 0.0
    tax_rate: str = ""
    tax_amount: float = 0.0

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class InvoiceRecord:
    """Normalized China e-Invoice record extracted from XML, OFD, or PDF."""

    invoice_number: str = ""
    issue_date: str = ""
    buyer_name: str = ""
    buyer_tax_id: str = ""
    seller_name: str = ""
    seller_tax_id: str = ""
    amount_excl_tax: float = 0.0
    tax_amount: float = 0.0
    total_amount: float = 0.0
    is_red_invoice: bool = False
    source_format: str = ""
    source_file: str = ""
    sha256: str = ""
    warnings: List[str] = field(default_factory=list)
    status: str = STATUS_OK

    # Additional structured metadata & audit flags
    invoice_type: str = ""
    invoice_code: str = ""
    main_item: str = ""
    remarks: str = ""
    items: List[InvoiceLineItem] = field(default_factory=list)
    is_duplicate: bool = False
    is_math_valid: bool = True
    is_buyer_matched: bool = True
    parse_error: str = ""

    @property
    def file_name(self) -> str:
        return Path(self.source_file).name if self.source_file else ""

    @property
    def status_label_zh(self) -> str:
        return STATUS_LABELS_ZH.get(self.status, self.status)

    def to_dict(self) -> Dict[str, Any]:
        data = asdict(self)
        data["file_name"] = self.file_name
        data["items"] = [item.to_dict() for item in self.items]
        return data


@dataclass
class AuditSummary:
    """Aggregate audit statistics across a batch of parsed invoices."""

    total_files: int = 0
    ok_count: int = 0
    duplicate_count: int = 0
    math_mismatch_count: int = 0
    buyer_mismatch_count: int = 0
    parse_error_count: int = 0
    red_invoice_count: int = 0
    sum_excl_tax: float = 0.0
    sum_tax: float = 0.0
    sum_total: float = 0.0
    dedup_excl_tax: float = 0.0
    dedup_tax: float = 0.0
    dedup_total: float = 0.0
    format_counts: Dict[str, int] = field(default_factory=dict)

    @property
    def anomaly_count(self) -> int:
        return max(0, self.total_files - self.ok_count)

    @property
    def blocked_duplicate_amount(self) -> float:
        return round(self.sum_total - self.dedup_total, 2)

    def to_dict(self) -> Dict[str, Any]:
        data = asdict(self)
        data["anomaly_count"] = self.anomaly_count
        data["blocked_duplicate_amount"] = self.blocked_duplicate_amount
        return data
