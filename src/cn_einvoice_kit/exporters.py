"""Exporters for China e-Invoice records: UTF-8-BOM CSV, JSON, and styled 2-sheet Excel."""

from __future__ import annotations

import csv
import json
from collections import defaultdict
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Union

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from cn_einvoice_kit.auditor import summarize_records
from cn_einvoice_kit.models import (
    STATUS_LABELS_ZH,
    STATUS_OK,
    AuditSummary,
    InvoiceRecord,
)

# Visual styling palette
_FONT_NAME = "Microsoft YaHei"
_HEADER_FILL = PatternFill("solid", fgColor="1E293B")
_SUBHEADER_FILL = PatternFill("solid", fgColor="334155")
_ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")
_WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")
_TOTAL_FILL = PatternFill("solid", fgColor="E2E8F0")
_DEDUP_FILL = PatternFill("solid", fgColor="ECFDF5")
_ALERT_FILL = PatternFill("solid", fgColor="FEE2E2")
_RED_INK_FILL = PatternFill("solid", fgColor="FFF7ED")
_OK_FILL = PatternFill("solid", fgColor="DCFCE7")
_KPI_FILL = PatternFill("solid", fgColor="F1F5F9")

_HEADER_FONT = Font(name=_FONT_NAME, size=10, bold=True, color="FFFFFF")
_SECTION_FONT = Font(name=_FONT_NAME, size=11, bold=True, color="FFFFFF")
_BODY_FONT = Font(name=_FONT_NAME, size=10, color="0F172A")
_BOLD_FONT = Font(name=_FONT_NAME, size=10, bold=True, color="0F172A")
_ALERT_FONT = Font(name=_FONT_NAME, size=10, bold=True, color="991B1B")
_RED_INK_FONT = Font(name=_FONT_NAME, size=10, bold=True, color="C2410C")
_OK_FONT = Font(name=_FONT_NAME, size=10, bold=True, color="166534")

_THIN = Side(style="thin", color="CBD5E1")
_DARK = Side(style="thin", color="0F172A")
_DOUBLE = Side(style="double", color="1E293B")

_CELL_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HEADER_BORDER = Border(left=_DARK, right=_DARK, top=_DARK, bottom=_DARK)
_TOTAL_BORDER = Border(left=_THIN, right=_THIN, top=_DARK, bottom=_DOUBLE)

_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
_ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

_CURRENCY_FMT = "¥#,##0.00"


def _display_width(value: object) -> float:
    if value is None:
        return 0.0
    s = str(value)
    if s.startswith("="):
        return 14.0
    return sum(2.05 if ord(ch) > 127 else 1.05 for ch in s)


def _auto_fit_columns(ws, min_width: float = 10.0, max_width: float = 44.0) -> None:
    col_widths: Dict[int, float] = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue
            w = _display_width(cell.value) + 3.5
            if w > col_widths.get(cell.column, min_width):
                col_widths[cell.column] = w
    for col_idx, w in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = max(min_width, min(w, max_width))


def _style_header_row(ws, row_idx: int, col_count: int, fill=None, height: float = 28.0) -> None:
    ws.row_dimensions[row_idx].height = height
    for col_idx in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        cell.font = _HEADER_FONT
        cell.fill = fill or _HEADER_FILL
        cell.alignment = _ALIGN_CENTER
        cell.border = _HEADER_BORDER


def _build_sheet1_ledger(wb: Workbook, records: Sequence[InvoiceRecord]) -> None:
    ws = wb.active
    ws.title = "发票明细汇总"
    ws.views.sheetView[0].showGridLines = True

    headers = [
        "序号",           # A (1)
        "审计状态",       # B (2)
        "格式",           # C (3)
        "红字票",         # D (4)
        "发票号码",       # E (5)
        "开票日期",       # F (6)
        "销售方名称",     # G (7)
        "不含税金额",     # H (8)
        "税额",           # I (9)
        "价税合计",       # J (10)
        "购买方名称",     # K (11)
        "购买方税号",     # L (12)
        "销售方税号",     # M (13)
        "主要商品/服务",  # N (14)
        "发票代码",       # O (15)
        "源文件",         # P (16)
        "异常说明/备注",  # Q (17)
    ]
    ws.append(headers)
    _style_header_row(ws, 1, len(headers))

    for idx, rec in enumerate(records, start=1):
        note_parts: List[str] = []
        if rec.warnings:
            note_parts.append("；".join(rec.warnings))
        if rec.remarks:
            note_parts.append(f"备注：{rec.remarks}")
        note_text = " | ".join(note_parts)

        status_zh = STATUS_LABELS_ZH.get(rec.status, rec.status)
        ws.append(
            [
                idx,
                status_zh,
                rec.source_format,
                "红字" if rec.is_red_invoice else "",
                rec.invoice_number,
                rec.issue_date,
                rec.seller_name,
                round(rec.amount_excl_tax, 2),
                round(rec.tax_amount, 2),
                round(rec.total_amount, 2),
                rec.buyer_name,
                rec.buyer_tax_id,
                rec.seller_tax_id,
                rec.main_item,
                rec.invoice_code,
                rec.file_name,
                note_text,
            ]
        )
        r_idx = idx + 1
        ws.row_dimensions[r_idx].height = 22.0

        is_flagged = rec.status != STATUS_OK or rec.is_duplicate or not rec.is_math_valid or not rec.is_buyer_matched or bool(rec.parse_error)
        if is_flagged:
            row_fill = _ALERT_FILL
        elif rec.is_red_invoice:
            row_fill = _RED_INK_FILL
        else:
            row_fill = _ZEBRA_FILL if idx % 2 == 0 else _WHITE_FILL

        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = row_fill
            cell.border = _CELL_BORDER
            if is_flagged and c_idx == 2:
                cell.font = _ALERT_FONT
            elif rec.is_red_invoice and c_idx in (4, 8, 9, 10):
                cell.font = _RED_INK_FONT
            else:
                cell.font = _BODY_FONT

            if c_idx in (1, 2, 3, 4, 6):
                cell.alignment = _ALIGN_CENTER
            elif c_idx in (8, 9, 10):
                cell.alignment = _ALIGN_RIGHT
                cell.number_format = _CURRENCY_FMT
            elif c_idx in (5, 12, 13, 15):
                cell.alignment = _ALIGN_LEFT
                cell.number_format = "@"  # Preserve 20-digit invoice numbers & 18-char tax IDs as text
            else:
                cell.alignment = _ALIGN_LEFT

    last_data_row = len(records) + 1

    # Gross Totals row with real Excel =SUM() formulas
    total_row = last_data_row + 1
    ws.row_dimensions[total_row].height = 25.0
    ws.cell(row=total_row, column=1, value="合计")
    ws.cell(row=total_row, column=2, value=f"共 {len(records)} 张")
    if records:
        ws.cell(row=total_row, column=8, value=f"=SUM(H2:H{last_data_row})")
        ws.cell(row=total_row, column=9, value=f"=SUM(I2:I{last_data_row})")
        ws.cell(row=total_row, column=10, value=f"=SUM(J2:J{last_data_row})")
    else:
        ws.cell(row=total_row, column=8, value=0.0)
        ws.cell(row=total_row, column=9, value=0.0)
        ws.cell(row=total_row, column=10, value=0.0)

    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=total_row, column=c_idx)
        cell.font = _BOLD_FONT
        cell.fill = _TOTAL_FILL
        cell.border = _TOTAL_BORDER
        if c_idx in (8, 9, 10):
            cell.alignment = _ALIGN_RIGHT
            cell.number_format = _CURRENCY_FMT
        elif c_idx in (1, 2):
            cell.alignment = _ALIGN_CENTER
        else:
            cell.alignment = _ALIGN_LEFT

    # Deduplicated Reimbursable Totals row with real Excel =SUMIF() formulas
    dedup_row = total_row + 1
    ws.row_dimensions[dedup_row].height = 24.0
    ws.cell(row=dedup_row, column=1, value="去重合计")
    ws.cell(row=dedup_row, column=2, value="剔除重复票")
    if records:
        ws.cell(row=dedup_row, column=8, value=f'=SUMIF(B2:B{last_data_row},"<>重复发票",H2:H{last_data_row})')
        ws.cell(row=dedup_row, column=9, value=f'=SUMIF(B2:B{last_data_row},"<>重复发票",I2:I{last_data_row})')
        ws.cell(row=dedup_row, column=10, value=f'=SUMIF(B2:B{last_data_row},"<>重复发票",J2:J{last_data_row})')
    else:
        ws.cell(row=dedup_row, column=8, value=0.0)
        ws.cell(row=dedup_row, column=9, value=0.0)
        ws.cell(row=dedup_row, column=10, value=0.0)

    for c_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=dedup_row, column=c_idx)
        cell.font = _OK_FONT if c_idx in (1, 2, 10) else _BOLD_FONT
        cell.fill = _DEDUP_FILL
        cell.border = _CELL_BORDER
        if c_idx in (8, 9, 10):
            cell.alignment = _ALIGN_RIGHT
            cell.number_format = _CURRENCY_FMT
        elif c_idx in (1, 2):
            cell.alignment = _ALIGN_CENTER
        else:
            cell.alignment = _ALIGN_LEFT

    ws.freeze_panes = "A2"
    if records:
        ws.auto_filter.ref = f"A1:Q{last_data_row}"
    _auto_fit_columns(ws)
    ws.column_dimensions["E"].width = 24.0
    ws.column_dimensions["L"].width = 22.0
    ws.column_dimensions["M"].width = 22.0
    ws.column_dimensions["Q"].width = 44.0


def _build_sheet2_audit(
    wb: Workbook,
    records: Sequence[InvoiceRecord],
    summary: AuditSummary,
) -> None:
    ws = wb.create_sheet("审计与异常汇总")
    ws.views.sheetView[0].showGridLines = True

    ws.merge_cells("A1:I1")
    title = ws["A1"]
    title.value = "cn-einvoice-kit · 电子发票合规与防重复报销审计汇总"
    title.font = _SECTION_FONT
    title.fill = _HEADER_FILL
    title.alignment = _ALIGN_LEFT
    ws.row_dimensions[1].height = 30.0

    fmt_desc = " / ".join(f"{k}: {v}张" for k, v in sorted(summary.format_counts.items())) or "无"
    kpi_rows = [
        ("扫描文件总数", f"{summary.total_files} 张", "正常通过票据", f"{summary.ok_count} 张", "格式分布", fmt_desc),
        ("重复报销拦截", f"{summary.duplicate_count} 张", "勾稽金额异常", f"{summary.math_mismatch_count} 张", "抬头不符 / 解析异常", f"{summary.buyer_mismatch_count} 张 / {summary.parse_error_count} 张"),
        ("原始价税合计", summary.sum_total, "去重可报销合计", summary.dedup_total, "已拦截重复金额", summary.blocked_duplicate_amount),
        ("红字冲销票据", f"{summary.red_invoice_count} 张", "去重不含税合计", summary.dedup_excl_tax, "去重税额合计", summary.dedup_tax),
    ]

    for idx, row_vals in enumerate(kpi_rows, start=2):
        ws.row_dimensions[idx].height = 24.0
        for pair_i in range(3):
            lbl_col = pair_i * 3 + 1
            val_col = lbl_col + 1
            ws.merge_cells(start_row=idx, start_column=val_col, end_row=idx, end_column=val_col + 1)
            lbl_cell = ws.cell(row=idx, column=lbl_col, value=row_vals[pair_i * 2])
            val_cell = ws.cell(row=idx, column=val_col, value=row_vals[pair_i * 2 + 1])

            lbl_cell.font = _BOLD_FONT
            lbl_cell.fill = _KPI_FILL
            lbl_cell.alignment = _ALIGN_LEFT
            lbl_cell.border = _CELL_BORDER

            val_cell.fill = _WHITE_FILL
            val_cell.border = _CELL_BORDER
            ws.cell(row=idx, column=val_col + 1).border = _CELL_BORDER

            if isinstance(val_cell.value, float):
                val_cell.number_format = _CURRENCY_FMT
                val_cell.alignment = _ALIGN_RIGHT
                val_cell.font = _ALERT_FONT if (idx == 4 and pair_i == 2 and val_cell.value > 0) else _BOLD_FONT
            else:
                val_cell.alignment = _ALIGN_LEFT
                val_cell.font = _BODY_FONT

    # Format breakdown with real =SUM() formulas
    fmt_sec_row = 7
    ws.merge_cells(start_row=fmt_sec_row, start_column=1, end_row=fmt_sec_row, end_column=6)
    f_title = ws.cell(row=fmt_sec_row, column=1, value="一、按文件格式汇总（已剔除重复票据）")
    f_title.font = _SECTION_FONT
    f_title.fill = _SUBHEADER_FILL
    f_title.alignment = _ALIGN_LEFT
    ws.row_dimensions[fmt_sec_row].height = 26.0

    fmt_hdr_row = fmt_sec_row + 1
    fmt_headers = ["文件格式", "去重张数", "不含税金额", "税额", "价税合计", "红字票张数"]
    for c_idx, h in enumerate(fmt_headers, start=1):
        ws.cell(row=fmt_hdr_row, column=c_idx, value=h)
    _style_header_row(ws, fmt_hdr_row, len(fmt_headers), fill=_HEADER_FILL, height=24.0)

    fmt_agg: Dict[str, List[float]] = defaultdict(lambda: [0, 0.0, 0.0, 0.0, 0])
    for rec in records:
        if rec.is_duplicate:
            continue
        bucket = fmt_agg[rec.source_format or "UNKNOWN"]
        bucket[0] += 1
        bucket[1] = round(bucket[1] + rec.amount_excl_tax, 2)
        bucket[2] = round(bucket[2] + rec.tax_amount, 2)
        bucket[3] = round(bucket[3] + rec.total_amount, 2)
        if rec.is_red_invoice and not rec.parse_error:
            bucket[4] += 1

    sorted_fmts = sorted(fmt_agg.items())
    f_start = fmt_hdr_row + 1
    f_end = f_start + len(sorted_fmts) - 1
    f_tot_row = f_end + 1 if sorted_fmts else f_start

    for offset, (fmt, vals) in enumerate(sorted_fmts):
        r_idx = f_start + offset
        ws.row_dimensions[r_idx].height = 22.0
        row_data = [fmt, int(vals[0]), vals[1], vals[2], vals[3], int(vals[4])]
        fill = _ZEBRA_FILL if offset % 2 == 1 else _WHITE_FILL
        for c_idx, v in enumerate(row_data, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=v)
            cell.font = _BODY_FONT
            cell.fill = fill
            cell.border = _CELL_BORDER
            if c_idx in (1, 2, 6):
                cell.alignment = _ALIGN_CENTER
            else:
                cell.alignment = _ALIGN_RIGHT
                cell.number_format = _CURRENCY_FMT

    ws.row_dimensions[f_tot_row].height = 24.0
    ws.cell(row=f_tot_row, column=1, value="格式合计")
    if sorted_fmts:
        ws.cell(row=f_tot_row, column=2, value=f"=SUM(B{f_start}:B{f_end})")
        ws.cell(row=f_tot_row, column=3, value=f"=SUM(C{f_start}:C{f_end})")
        ws.cell(row=f_tot_row, column=4, value=f"=SUM(D{f_start}:D{f_end})")
        ws.cell(row=f_tot_row, column=5, value=f"=SUM(E{f_start}:E{f_end})")
        ws.cell(row=f_tot_row, column=6, value=f"=SUM(F{f_start}:F{f_end})")
    else:
        for c_idx in range(2, 7):
            ws.cell(row=f_tot_row, column=c_idx, value=0)

    for c_idx in range(1, 7):
        cell = ws.cell(row=f_tot_row, column=c_idx)
        cell.font = _BOLD_FONT
        cell.fill = _TOTAL_FILL
        cell.border = _TOTAL_BORDER
        if c_idx in (1, 2, 6):
            cell.alignment = _ALIGN_CENTER
        else:
            cell.alignment = _ALIGN_RIGHT
            cell.number_format = _CURRENCY_FMT

    # Itemized Anomaly Table
    anom_sec_row = f_tot_row + 2
    ws.merge_cells(start_row=anom_sec_row, start_column=1, end_row=anom_sec_row, end_column=9)
    a_title = ws.cell(row=anom_sec_row, column=1, value="二、异常与风险票据明细清单")
    a_title.font = _SECTION_FONT
    a_title.fill = _SUBHEADER_FILL
    a_title.alignment = _ALIGN_LEFT
    ws.row_dimensions[anom_sec_row].height = 26.0

    anom_hdr_row = anom_sec_row + 1
    anom_headers = [
        "序号",
        "异常类型",
        "源文件",
        "格式",
        "发票号码",
        "开票日期",
        "销售方名称",
        "价税合计",
        "详细审计警告说明",
    ]
    for c_idx, h in enumerate(anom_headers, start=1):
        ws.cell(row=anom_hdr_row, column=c_idx, value=h)
    _style_header_row(ws, anom_hdr_row, len(anom_headers), fill=_HEADER_FILL, height=24.0)

    flagged = [r for r in records if r.status != STATUS_OK or r.warnings]
    if not flagged:
        ok_row = anom_hdr_row + 1
        ws.merge_cells(start_row=ok_row, start_column=1, end_row=ok_row, end_column=9)
        c = ws.cell(row=ok_row, column=1, value="全部发票查重、勾稽与抬头审计均已通过，未发现异常票据。")
        c.font = _OK_FONT
        c.fill = _OK_FILL
        c.alignment = _ALIGN_CENTER
        c.border = _CELL_BORDER
        ws.row_dimensions[ok_row].height = 28.0
    else:
        for i, rec in enumerate(flagged, start=1):
            r_idx = anom_hdr_row + i
            ws.row_dimensions[r_idx].height = 26.0
            vals = [
                i,
                STATUS_LABELS_ZH.get(rec.status, rec.status),
                rec.file_name,
                rec.source_format,
                rec.invoice_number,
                rec.issue_date,
                rec.seller_name,
                round(rec.total_amount, 2),
                "；".join(rec.warnings) if rec.warnings else rec.parse_error,
            ]
            for c_idx, v in enumerate(vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=v)
                cell.fill = _ALERT_FILL
                cell.border = _CELL_BORDER
                cell.font = _ALERT_FONT if c_idx == 2 else _BODY_FONT
                if c_idx in (1, 2, 4, 6):
                    cell.alignment = _ALIGN_CENTER
                elif c_idx == 5:
                    cell.alignment = _ALIGN_LEFT
                    cell.number_format = "@"
                elif c_idx == 8:
                    cell.alignment = _ALIGN_RIGHT
                    cell.number_format = _CURRENCY_FMT
                elif c_idx == 9:
                    cell.alignment = _ALIGN_LEFT_WRAP
                else:
                    cell.alignment = _ALIGN_LEFT

    _auto_fit_columns(ws)
    ws.column_dimensions["C"].width = 30.0
    ws.column_dimensions["E"].width = 24.0
    ws.column_dimensions["I"].width = 50.0


def export_excel(
    records: Sequence[InvoiceRecord],
    output_path: Union[str, Path],
    summary: Optional[AuditSummary] = None,
) -> Path:
    """Export a styled 2-sheet Excel workbook with real =SUM()/=SUMIF() formulas."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    effective_summary = summary if summary is not None else summarize_records(records)

    wb = Workbook()
    _build_sheet1_ledger(wb, records)
    _build_sheet2_audit(wb, records, effective_summary)
    wb.save(str(out))
    return out.resolve()


def export_csv(
    records: Sequence[InvoiceRecord],
    output_path: Union[str, Path],
) -> Path:
    """Export invoice records to a UTF-8-BOM CSV file (Excel-friendly encoding)."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    headers = [
        "status",
        "source_format",
        "is_red_invoice",
        "invoice_number",
        "invoice_code",
        "issue_date",
        "buyer_name",
        "buyer_tax_id",
        "seller_name",
        "seller_tax_id",
        "amount_excl_tax",
        "tax_amount",
        "total_amount",
        "main_item",
        "source_file",
        "sha256",
        "warnings",
    ]
    with out.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for rec in records:
            writer.writerow(
                [
                    rec.status,
                    rec.source_format,
                    "true" if rec.is_red_invoice else "false",
                    rec.invoice_number,
                    rec.invoice_code,
                    rec.issue_date,
                    rec.buyer_name,
                    rec.buyer_tax_id,
                    rec.seller_name,
                    rec.seller_tax_id,
                    f"{rec.amount_excl_tax:.2f}",
                    f"{rec.tax_amount:.2f}",
                    f"{rec.total_amount:.2f}",
                    rec.main_item,
                    rec.file_name,
                    rec.sha256,
                    "; ".join(rec.warnings),
                ]
            )
    return out.resolve()


def export_json(
    records: Sequence[InvoiceRecord],
    output_path: Union[str, Path],
    summary: Optional[AuditSummary] = None,
) -> Path:
    """Export invoice records and audit summary to formatted UTF-8 JSON."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    effective_summary = summary if summary is not None else summarize_records(records)

    payload = {
        "summary": effective_summary.to_dict(),
        "invoices": [rec.to_dict() for rec in records],
    }
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return out.resolve()
