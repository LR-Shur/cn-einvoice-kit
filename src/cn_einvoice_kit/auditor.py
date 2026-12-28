"""Financial auditor for China e-Invoices (duplicate, SHA-256, trial balance, buyer check)."""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path
from typing import Dict, Sequence

from cn_einvoice_kit.models import (
    STATUS_BUYER_MISMATCH,
    STATUS_DUPLICATE,
    STATUS_MATH_MISMATCH,
    STATUS_OK,
    STATUS_PARSE_ERROR,
    AuditSummary,
    InvoiceRecord,
)


def _normalize_company_name(name: str) -> str:
    if not name:
        return ""
    s = name.strip().replace("（", "(").replace("）", ")")
    return re.sub(r"\s+", "", s).lower()


def _format_ref_name(first: InvoiceRecord, current: InvoiceRecord) -> str:
    if first.file_name == current.file_name and first.source_file:
        return f"{Path(first.source_file).parent.name}/{first.file_name}"
    return first.file_name or first.source_file


def summarize_records(records: Sequence[InvoiceRecord]) -> AuditSummary:
    """Compute an AuditSummary from already-audited records without mutating flags."""
    summary = AuditSummary(total_files=len(records))
    format_counts: Dict[str, int] = defaultdict(int)

    for rec in records:
        format_counts[rec.source_format or "UNKNOWN"] += 1
        if rec.status == STATUS_OK:
            summary.ok_count += 1
        if rec.is_duplicate:
            summary.duplicate_count += 1
        if not rec.is_math_valid:
            summary.math_mismatch_count += 1
        if not rec.is_buyer_matched:
            summary.buyer_mismatch_count += 1
        if rec.parse_error:
            summary.parse_error_count += 1
        if rec.is_red_invoice and not rec.parse_error:
            summary.red_invoice_count += 1

        summary.sum_excl_tax = round(summary.sum_excl_tax + rec.amount_excl_tax, 2)
        summary.sum_tax = round(summary.sum_tax + rec.tax_amount, 2)
        summary.sum_total = round(summary.sum_total + rec.total_amount, 2)
        if not rec.is_duplicate:
            summary.dedup_excl_tax = round(summary.dedup_excl_tax + rec.amount_excl_tax, 2)
            summary.dedup_tax = round(summary.dedup_tax + rec.tax_amount, 2)
            summary.dedup_total = round(summary.dedup_total + rec.total_amount, 2)

    summary.format_counts = dict(sorted(format_counts.items()))
    return summary


def audit_invoices(
    records: Sequence[InvoiceRecord],
    expected_buyer: str = "",
    math_tolerance: float = 0.02,
) -> AuditSummary:
    """Audit a batch of invoices in-place and return an AuditSummary.

    Checks performed (idempotent across repeated invocations):
    1. Duplicate invoice number across mixed XML / OFD / PDF formats.
    2. Byte-identical SHA-256 clones (even when renamed or lacking invoice number).
    3. Trial balance check: ``|amount_excl_tax + tax_amount - total_amount| <= math_tolerance``.
    4. Buyer title consistency against ``expected_buyer`` (if provided).
    """
    expected_norm = _normalize_company_name(expected_buyer)
    seen_numbers: Dict[str, InvoiceRecord] = {}
    seen_hashes: Dict[str, InvoiceRecord] = {}

    for rec in records:
        # Reset audit state while preserving original parse_error for idempotency
        rec.warnings = [rec.parse_error] if rec.parse_error else []
        rec.is_duplicate = False
        rec.is_math_valid = True
        rec.is_buyer_matched = True

        # 1. Cross-format duplicate invoice number detection
        inv_num = (rec.invoice_number or "").strip()
        if inv_num and not rec.parse_error:
            if len(inv_num) >= 20:
                num_key = inv_num
            elif rec.invoice_code:
                num_key = f"{rec.invoice_code}:{inv_num}"
            else:
                num_key = inv_num

            if num_key in seen_numbers:
                first = seen_numbers[num_key]
                ref = _format_ref_name(first, rec)
                rec.is_duplicate = True
                rec.warnings.append(f"发票号码与 {ref} 重复（跨格式查重拦截）")
            else:
                seen_numbers[num_key] = rec

        # 2. Byte-identical SHA-256 clone detection (excludes parse-failed / 0-byte files)
        if rec.sha256 and not rec.parse_error:
            if rec.sha256 in seen_hashes:
                first = seen_hashes[rec.sha256]
                ref = _format_ref_name(first, rec)
                if not rec.is_duplicate:
                    rec.is_duplicate = True
                    rec.warnings.append(f"文件 SHA-256 与 {ref} 完全一致（疑似改名重复提交）")
                else:
                    rec.warnings.append(f"同时与 {ref} 文件 SHA-256 完全一致")
            else:
                seen_hashes[rec.sha256] = rec

        # 3. Trial balance check: |excl_tax + tax - total| <= math_tolerance (works for red-ink negatives too!)
        if not rec.parse_error and abs(rec.amount_excl_tax) > 0.0 and abs(rec.total_amount) > 0.0:
            computed = round(rec.amount_excl_tax + rec.tax_amount, 2)
            if abs(computed - rec.total_amount) > math_tolerance:
                rec.is_math_valid = False
                rec.warnings.append(
                    f"勾稽校验异常：不含税金额({rec.amount_excl_tax:.2f}) + 税额({rec.tax_amount:.2f}) "
                    f"= {computed:.2f} != 价税合计({rec.total_amount:.2f})"
                )

        # 4. Buyer title consistency check
        if expected_norm and not rec.parse_error:
            buyer_norm = _normalize_company_name(rec.buyer_name)
            if expected_norm not in buyer_norm:
                rec.is_buyer_matched = False
                rec.warnings.append(
                    f"购买方抬头不符：期望包含「{expected_buyer.strip()}」，实际为「{rec.buyer_name or '未识别'}」"
                )

        # 5. Final status priority
        if rec.parse_error:
            rec.status = STATUS_PARSE_ERROR
        elif rec.is_duplicate:
            rec.status = STATUS_DUPLICATE
        elif not rec.is_math_valid:
            rec.status = STATUS_MATH_MISMATCH
        elif not rec.is_buyer_matched:
            rec.status = STATUS_BUYER_MISMATCH
        else:
            rec.status = STATUS_OK

    return summarize_records(records)
