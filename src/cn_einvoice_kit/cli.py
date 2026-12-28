"""Command-line interface for cn-einvoice-kit."""

from __future__ import annotations

import argparse
import sys
import unicodedata
from pathlib import Path
from typing import List, Optional, Sequence, Tuple

from cn_einvoice_kit import __version__
from cn_einvoice_kit.auditor import audit_invoices
from cn_einvoice_kit.exporters import export_csv, export_excel, export_json
from cn_einvoice_kit.models import STATUS_OK, AuditSummary, InvoiceRecord
from cn_einvoice_kit.parsers import parse_folder

_STATUS_SHORT = {
    "OK": "OK",
    "DUPLICATE": "DUP",
    "MATH_MISMATCH": "MATH_ERR",
    "BUYER_MISMATCH": "BUYER_ERR",
    "PARSE_ERROR": "PARSE_ERR",
}


def _configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if callable(reconfigure):
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _display_width(text: str) -> int:
    width = 0
    for ch in text:
        width += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return width


def _truncate_display(text: str, max_width: int) -> str:
    if _display_width(text) <= max_width:
        return text
    if max_width <= 3:
        return "." * max_width
    out: List[str] = []
    cur = 0
    limit = max_width - 3
    for ch in text:
        w = 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
        if cur + w > limit:
            break
        out.append(ch)
        cur += w
    return "".join(out) + "..."


def _pad_cell(text: str, width: int, align: str = "left") -> str:
    clipped = _truncate_display(text, width)
    pad = max(0, width - _display_width(clipped))
    if align == "right":
        return (" " * pad) + clipped
    if align == "center":
        left = pad // 2
        return (" " * left) + clipped + (" " * (pad - left))
    return clipped + (" " * pad)


def _format_table(records: Sequence[InvoiceRecord]) -> str:
    columns: List[Tuple[str, int, str]] = [
        ("#", 3, "right"),
        ("Status", 9, "left"),
        ("Fmt", 4, "left"),
        ("Date", 10, "left"),
        ("Invoice Number", 20, "left"),
        ("Seller", 22, "left"),
        ("Total (CNY)", 12, "right"),
        ("File", 28, "left"),
    ]

    header_line = "  ".join(_pad_cell(title, w, align) for title, w, align in columns)
    sep_line = "  ".join("-" * w for _, w, _ in columns)
    lines = [header_line, sep_line]

    for idx, rec in enumerate(records, start=1):
        status_txt = _STATUS_SHORT.get(rec.status, rec.status)
        if rec.is_red_invoice and rec.status == STATUS_OK:
            status_txt = "OK(RED)"
        amt_txt = f"{rec.total_amount:,.2f}" if (rec.total_amount != 0.0 or not rec.parse_error) else "-"
        row_vals = [
            str(idx),
            status_txt,
            rec.source_format or "-",
            rec.issue_date or "-",
            rec.invoice_number or "-",
            rec.seller_name or "-",
            amt_txt,
            rec.file_name or "-",
        ]
        lines.append(
            "  ".join(
                _pad_cell(val, w, align)
                for val, (_, w, align) in zip(row_vals, columns)
            )
        )
    return "\n".join(lines)


def _format_summary(records: Sequence[InvoiceRecord], summary: AuditSummary) -> str:
    fmt_str = ", ".join(f"{k}={v}" for k, v in sorted(summary.format_counts.items())) or "none"
    out: List[str] = [
        "",
        "Audit Summary",
        "-------------",
        f"  Files scanned      : {summary.total_files} ({fmt_str})",
        f"  Passed (OK)        : {summary.ok_count} (red-ink credit notes: {summary.red_invoice_count})",
        f"  Anomalies          : {summary.anomaly_count} "
        f"(duplicate={summary.duplicate_count}, math={summary.math_mismatch_count}, "
        f"buyer={summary.buyer_mismatch_count}, parse_err={summary.parse_error_count})",
        f"  Gross total        : CNY {summary.sum_total:,.2f} "
        f"(excl_tax={summary.sum_excl_tax:,.2f}, tax={summary.sum_tax:,.2f})",
        f"  Deduplicated total : CNY {summary.dedup_total:,.2f} "
        f"(blocked duplicate={summary.blocked_duplicate_amount:,.2f})",
    ]

    flagged = [r for r in records if r.status != STATUS_OK or r.warnings]
    if flagged:
        out.append("")
        out.append("Audit Warnings")
        out.append("--------------")
        for rec in flagged:
            reason = "; ".join(rec.warnings) if rec.warnings else rec.parse_error
            out.append(f"  [{rec.status}] {rec.file_name}: {reason}")
    return "\n".join(out)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="cn-einvoice",
        description="Offline China e-Invoice (XML / OFD / PDF) parser, auditor, and exporter.",
    )
    parser.add_argument(
        "-V",
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )

    subparsers = parser.add_subparsers(dest="command", required=True)
    p_parse = subparsers.add_parser(
        "parse",
        help="Parse and audit an invoice file or directory of mixed XML / OFD / PDF invoices.",
    )
    p_parse.add_argument(
        "target",
        help="Path to an invoice file (.xml / .ofd / .pdf) or directory to scan.",
    )
    p_parse.add_argument(
        "--excel",
        metavar="OUT.xlsx",
        help="Export styled 2-sheet Excel workbook with =SUM() formulas.",
    )
    p_parse.add_argument(
        "--csv",
        metavar="OUT.csv",
        help="Export UTF-8-BOM CSV file.",
    )
    p_parse.add_argument(
        "--json",
        metavar="OUT.json",
        help="Export structured UTF-8 JSON report.",
    )
    p_parse.add_argument(
        "--buyer",
        default="",
        metavar="NAME",
        help="Expected buyer company name for title consistency audit.",
    )
    p_parse.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 2 if any duplicate, math mismatch, buyer mismatch, or parse error is detected.",
    )
    p_parse.add_argument(
        "--no-recursive",
        action="store_true",
        help="Do not scan subdirectories when target is a folder.",
    )
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    _configure_stdio()
    parser = _build_parser()
    args = parser.parse_args(argv)

    if args.command == "parse":
        target = Path(args.target)
        if not target.exists():
            print(f"Error: target path does not exist: {target}", file=sys.stderr)
            return 1

        records = parse_folder(target, recursive=not args.no_recursive)
        if not records:
            print(f"Error: no supported invoice files (.xml/.ofd/.pdf) found in: {target}", file=sys.stderr)
            return 1

        summary = audit_invoices(records, expected_buyer=args.buyer)
        print(_format_table(records))
        print(_format_summary(records, summary))

        exported: List[str] = []
        if args.excel:
            out_xlsx = export_excel(records, args.excel, summary=summary)
            exported.append(f"  Excel : {out_xlsx}")
        if args.csv:
            out_csv = export_csv(records, args.csv)
            exported.append(f"  CSV   : {out_csv}")
        if args.json:
            out_json = export_json(records, args.json, summary=summary)
            exported.append(f"  JSON  : {out_json}")

        if exported:
            print("\nExported Files")
            print("--------------")
            for line in exported:
                print(line)

        if args.strict and summary.anomaly_count > 0:
            return 2
        return 0

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
