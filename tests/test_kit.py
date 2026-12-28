"""Comprehensive pytest suite for cn-einvoice-kit."""

from __future__ import annotations

import csv
import json
import shutil
import zipfile
from pathlib import Path

import openpyxl
import pytest

from cn_einvoice_kit import (
    STATUS_BUYER_MISMATCH,
    STATUS_DUPLICATE,
    STATUS_MATH_MISMATCH,
    STATUS_OK,
    STATUS_PARSE_ERROR,
    InvoiceRecord,
    audit_invoices,
    export_csv,
    export_excel,
    export_json,
    parse_folder,
    parse_invoice,
)
from cn_einvoice_kit.cli import main as cli_main

REPO_ROOT = Path(__file__).resolve().parents[1]
SAMPLE_DIR = REPO_ROOT / "examples" / "sample_invoices"
DEMO_BUYER = "示例科技有限公司"


# ---------------------------------------------------------------------------
# Helpers for zero-extra-dependency synthetic fixtures in unit tests
# ---------------------------------------------------------------------------
def _make_minimal_ofd(
    out_path: Path,
    *,
    attach_xml: bytes | None = None,
    custom_datas: dict[str, str] | None = None,
    text_lines: list[tuple[float, float, str]] | None = None,
) -> Path:
    ofd_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" DocType="OFD" Version="1.1">'
        "<ofd:DocBody><ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody>"
        "</ofd:OFD>"
    )
    cd_xml = ""
    if custom_datas:
        entries = "".join(
            f'<ofd:CustomData Name="{k}">{v}</ofd:CustomData>' for k, v in custom_datas.items()
        )
        cd_xml = f"<ofd:CustomDatas>{entries}</ofd:CustomDatas>"

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">'
        f"{cd_xml}"
        '<ofd:Pages><ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/></ofd:Pages>'
        "</ofd:Document>"
    )
    objs = []
    for idx, (x, y, txt) in enumerate(text_lines or []):
        objs.append(
            f'<ofd:TextObject ID="{idx + 1}" Boundary="{x} {y} 90 6" Font="1" Size="3">'
            f'<ofd:TextCode X="0" Y="3">{txt}</ofd:TextCode></ofd:TextObject>'
        )
    content_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">'
        f'<ofd:Content><ofd:Layer ID="1">{"".join(objs)}</ofd:Layer></ofd:Content>'
        "</ofd:Page>"
    )
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("OFD.xml", ofd_xml.encode("utf-8"))
        zf.writestr("Doc_0/Document.xml", doc_xml.encode("utf-8"))
        zf.writestr("Doc_0/Pages/Page_0/Content.xml", content_xml.encode("utf-8"))
        if attach_xml is not None:
            zf.writestr("Doc_0/Attachs/original_invoice.xml", attach_xml)
    return out_path


# ---------------------------------------------------------------------------
# 1. Sample Dataset End-to-End Verification (All 8 Sanitized Samples)
# ---------------------------------------------------------------------------
def test_sample_dataset_mixed_formats_and_audit():
    records = parse_folder(SAMPLE_DIR)
    assert len(records) == 8

    summary = audit_invoices(records, expected_buyer=DEMO_BUYER)
    assert summary.total_files == 8
    assert summary.format_counts == {"OFD": 1, "PDF": 4, "XML": 3}
    assert summary.ok_count == 5
    assert summary.duplicate_count == 1
    assert summary.math_mismatch_count == 1
    assert summary.parse_error_count == 1
    assert summary.buyer_mismatch_count == 0
    assert summary.red_invoice_count == 1
    assert summary.anomaly_count == 3

    by_name = {r.file_name: r for r in records}

    # 1) UTF-8 数电专票 XML
    r1 = by_name["01_shudian_cloud_vat.xml"]
    assert r1.status == STATUS_OK
    assert r1.source_format == "XML"
    assert r1.invoice_number == "26112000000100010001"
    assert r1.issue_date == "2026-03-02"
    assert r1.buyer_name == DEMO_BUYER
    assert r1.seller_name == "云端算力服务有限公司"
    assert r1.amount_excl_tax == 1000.00
    assert r1.tax_amount == 60.00
    assert r1.total_amount == 1060.00
    assert r1.is_red_invoice is False
    assert len(r1.items) == 2
    assert len(r1.sha256) == 64

    # 2) GBK-encoded 数电普票 XML
    r2 = by_name["02_shudian_express_gbk.xml"]
    assert r2.status == STATUS_OK
    assert r2.seller_name == "速达物流有限公司"
    assert r2.total_amount == 159.00

    # 3) Red-ink credit note XML (-¥330.00)
    r3 = by_name["03_red_ink_credit_note.xml"]
    assert r3.status == STATUS_OK
    assert r3.is_red_invoice is True
    assert r3.amount_excl_tax == -300.00
    assert r3.tax_amount == -30.00
    assert r3.total_amount == -330.00
    assert r3.is_math_valid is True

    # 4) GB/T 33190 OFD
    r4 = by_name["04_gbt33190_hotel.ofd"]
    assert r4.status == STATUS_OK
    assert r4.source_format == "OFD"
    assert r4.invoice_number == "26312000000400040004"
    assert r4.seller_name == "星悦商旅酒店有限公司"
    assert r4.total_amount == 530.00

    # 5) Text-layer 数电专票 PDF
    r5 = by_name["05_shudian_hardware.pdf"]
    assert r5.status == STATUS_OK
    assert r5.source_format == "PDF"
    assert r5.invoice_number == "26112000000500050005"
    assert r5.buyer_name == DEMO_BUYER
    assert r5.seller_name == "明睿电子设备有限公司"
    assert r5.total_amount == 2825.00

    # 6) Cross-format duplicate PDF (matches 01_shudian_cloud_vat.xml!)
    r6 = by_name["06_duplicate_cloud_vat.pdf"]
    assert r6.status == STATUS_DUPLICATE
    assert r6.is_duplicate is True
    assert r6.invoice_number == r1.invoice_number
    assert any("01_shudian_cloud_vat.xml" in w for w in r6.warnings)

    # 7) Math mismatch PDF (200 + 26 != 256)
    r7 = by_name["07_math_mismatch_office.pdf"]
    assert r7.status == STATUS_MATH_MISMATCH
    assert r7.is_math_valid is False
    assert r7.amount_excl_tax == 200.00
    assert r7.tax_amount == 26.00
    assert r7.total_amount == 256.00

    # 8) Non-invoice contract PDF rejected cleanly
    r8 = by_name["08_non_invoice_contract.pdf"]
    assert r8.status == STATUS_PARSE_ERROR
    assert r8.parse_error != ""
    assert r8.total_amount == 0.0

    # Gross vs Deduplicated totals
    expected_gross = round(1060.00 + 159.00 - 330.00 + 530.00 + 2825.00 + 1060.00 + 256.00, 2)
    expected_dedup = round(expected_gross - 1060.00, 2)
    assert summary.sum_total == expected_gross
    assert summary.dedup_total == expected_dedup
    assert summary.blocked_duplicate_amount == 1060.00


# ---------------------------------------------------------------------------
# 2. OFD 3-Layer Parsing (Layer 2 CustomDatas & Layer 3 Pure TextCode)
# ---------------------------------------------------------------------------
def test_ofd_layer2_customdatas_and_layer3_textcode(tmp_path: Path):
    # Layer 2 only (no Attachs XML, minimal empty Content.xml)
    ofd_l2 = _make_minimal_ofd(
        tmp_path / "layer2_customdatas.ofd",
        custom_datas={
            "发票号码": "26112000009900010002",
            "开票日期": "2026年04月01日",
            "购买方名称": DEMO_BUYER,
            "销售方名称": "示例电信有限公司",
            "合计金额": "300.00",
            "合计税额": "18.00",
            "价税合计": "318.00",
        },
    )
    rec2 = parse_invoice(ofd_l2)
    assert rec2.status == STATUS_OK
    assert rec2.invoice_number == "26112000009900010002"
    assert rec2.issue_date == "2026-04-01"
    assert rec2.seller_name == "示例电信有限公司"
    assert rec2.total_amount == 318.00

    # Layer 3 ONLY (pure coordinate-sorted TextCode, red-ink negative -¥330.00 & ¥-330.00)
    ofd_l3 = _make_minimal_ofd(
        tmp_path / "layer3_textcode_red.ofd",
        text_lines=[
            (70.0, 10.0, "电子发票（普通发票）"),
            (140.0, 18.0, "发票号码：26122000009900020003"),
            (140.0, 24.0, "开票日期：2026年04月02日"),
            (12.0, 36.0, f"购买方名称：{DEMO_BUYER}"),
            (110.0, 36.0, "销售方名称：示例出行科技有限公司"),
            (12.0, 58.0, "*运输服务*客运退票冲销  -300.00  10%  -30.00"),
            (12.0, 96.0, "合 计  -¥300.00  -¥30.00"),
            (12.0, 106.0, "价税合计（小写） ¥-330.00"),
        ],
    )
    rec3 = parse_invoice(ofd_l3)
    assert rec3.status == STATUS_OK
    assert rec3.invoice_number == "26122000009900020003"
    assert rec3.buyer_name == DEMO_BUYER
    assert rec3.seller_name == "示例出行科技有限公司"
    assert rec3.amount_excl_tax == -300.00
    assert rec3.tax_amount == -30.00
    assert rec3.total_amount == -330.00
    assert rec3.is_red_invoice is True
    summ = audit_invoices([rec3], expected_buyer=DEMO_BUYER)
    assert summ.ok_count == 1
    assert summ.red_invoice_count == 1


# ---------------------------------------------------------------------------
# 3. Legacy Namespaced XML, GBK/UTF-8-BOM Fallback & Red-Ink Negative Numbers
# ---------------------------------------------------------------------------
def test_namespaced_legacy_xml_and_encoding_fallback(tmp_path: Path):
    xml_ns = tmp_path / "legacy_namespaced_red.xml"
    xml_ns.write_text(
        """<?xml version="1.0" encoding="UTF-8"?>
<fp:TaxML xmlns:fp="http://example.invalid/vat/v1">
  <fp:FpDM>011002300111</fp:FpDM>
  <fp:FpHM>66881234</fp:FpHM>
  <fp:Kprq>20260325</fp:Kprq>
  <fp:GmfMc>示例科技（北京）有限公司</fp:GmfMc>
  <fp:GmfNsrsbh>91110108MA00DEMO01</fp:GmfNsrsbh>
  <fp:XsfMc>示例速运有限公司</fp:XsfMc>
  <fp:XsfNsrsbh>91110105MA00DEMO09</fp:XsfNsrsbh>
  <fp:Hjbhsje>-100.00</fp:Hjbhsje>
  <fp:Hjse>-6.00</fp:Hjse>
  <fp:Jshj>-106.00</fp:Jshj>
  <fp:Spxx>
    <fp:Spmc>*物流辅助服务*红字冲销快递费</fp:Spmc>
    <fp:Je>-100.00</fp:Je>
    <fp:Sl>0.06</fp:Sl>
    <fp:Se>-6.00</fp:Se>
  </fp:Spxx>
</fp:TaxML>""",
        encoding="utf-8-sig",
    )
    rec = parse_invoice(xml_ns)
    assert rec.status == STATUS_OK
    assert rec.invoice_code == "011002300111"
    assert rec.invoice_number == "66881234"
    assert rec.issue_date == "2026-03-25"
    assert rec.total_amount == -106.00
    assert rec.is_red_invoice is True
    assert len(rec.items) == 1 and rec.items[0].tax_rate == "6%"

    # Full-width vs half-width parentheses normalization in buyer check
    summ = audit_invoices([rec], expected_buyer="示例科技(北京)有限公司")
    assert summ.ok_count == 1
    assert rec.is_buyer_matched is True

    # Mismatched declared encoding (declares UTF-8, actually encoded in GBK!)
    gbk_mismatched = tmp_path / "mismatched_decl_gbk.xml"
    raw_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        "<EInvoice><EInvoiceData>"
        "<BuyerInformation><BuyerName>示例科技有限公司</BuyerName></BuyerInformation>"
        "<SellerInformation><SellerName>中文GBK销售方有限公司</SellerName></SellerInformation>"
        "<BasicInformation><TotalAmWithoutTax>100.00</TotalAmWithoutTax>"
        "<TotalTaxAm>6.00</TotalTaxAm><TotalTax-includedAmount>106.00</TotalTax-includedAmount></BasicInformation>"
        "</EInvoiceData><TaxSupervisionInfo><InvoiceNumber>26112000008800010001</InvoiceNumber>"
        "<IssueTime>2026-03-26</IssueTime></TaxSupervisionInfo></EInvoice>"
    )
    gbk_mismatched.write_bytes(raw_xml.encode("gbk"))
    rec_gbk = parse_invoice(gbk_mismatched)
    assert rec_gbk.status == STATUS_OK
    assert rec_gbk.seller_name == "中文GBK销售方有限公司"
    assert rec_gbk.total_amount == 106.00


# ---------------------------------------------------------------------------
# 4. Edge-Case Hardening: 0-Byte Files, Corrupt Files, SHA-256 Clones, Encrypted PDF
# ---------------------------------------------------------------------------
def test_zero_byte_corrupt_and_unsupported_files(tmp_path: Path):
    # 0-byte guards across all 3 formats (must NOT be flagged as SHA-256 duplicates!)
    z_xml = tmp_path / "empty.xml"
    z_ofd = tmp_path / "empty.ofd"
    z_pdf = tmp_path / "empty.pdf"
    z_pdf2 = tmp_path / "empty_copy.pdf"
    for p in (z_xml, z_ofd, z_pdf, z_pdf2):
        p.write_bytes(b"")

    # Corrupt files
    c_xml = tmp_path / "corrupt.xml"
    c_ofd = tmp_path / "corrupt.ofd"
    c_pdf = tmp_path / "corrupt.pdf"
    non_inv_xml = tmp_path / "config.xml"
    c_xml.write_bytes(b"<broken><xml")
    c_ofd.write_bytes(b"NOT_A_ZIP_CONTAINER")
    c_pdf.write_bytes(b"%PDF-1.4\nCORRUPT_GARBAGE")
    non_inv_xml.write_text("<Settings><Debug>true</Debug></Settings>", encoding="utf-8")

    recs = parse_folder(tmp_path)
    summary = audit_invoices(recs)
    assert len(recs) == 8
    assert summary.parse_error_count == 8
    assert summary.duplicate_count == 0
    assert all(r.status == STATUS_PARSE_ERROR for r in recs)

    # Unsupported extension & missing file
    txt_file = tmp_path / "notes.txt"
    txt_file.write_text("hello", encoding="utf-8")
    assert parse_invoice(txt_file).status == STATUS_PARSE_ERROR
    assert parse_invoice(tmp_path / "does_not_exist.pdf").status == STATUS_PARSE_ERROR


def test_sha256_renamed_clone_and_buyer_mismatch_idempotency(tmp_path: Path):
    # Two byte-identical XMLs without invoice numbers -> caught by SHA-256
    xml_bytes = (
        b'<?xml version="1.0" encoding="UTF-8"?>'
        b"<EInvoice><EInvoiceData>"
        b"<BuyerInformation><BuyerName>\xe4\xb8\xaa\xe4\xba\xba</BuyerName></BuyerInformation>"
        b"<SellerInformation><SellerName>Demo Cafe</SellerName></SellerInformation>"
        b"<BasicInformation><TotalAmWithoutTax>50.00</TotalAmWithoutTax>"
        b"<TotalTaxAm>3.00</TotalTaxAm><TotalTax-includedAmount>53.00</TotalTax-includedAmount></BasicInformation>"
        b"</EInvoiceData></EInvoice>"
    )
    f1 = tmp_path / "orig.xml"
    f2 = tmp_path / "renamed_clone.xml"
    f1.write_bytes(xml_bytes)
    f2.write_bytes(xml_bytes)

    recs = parse_folder(tmp_path)
    s1 = audit_invoices(recs, expected_buyer=DEMO_BUYER)
    assert s1.duplicate_count == 1
    assert s1.buyer_mismatch_count == 2
    by_n = {r.file_name: r for r in recs}
    assert by_n["orig.xml"].status == STATUS_BUYER_MISMATCH
    assert by_n["renamed_clone.xml"].status == STATUS_DUPLICATE
    assert any("SHA-256" in w for w in by_n["renamed_clone.xml"].warnings)

    # Re-auditing without expected_buyer must cleanly reset buyer_mismatch (idempotent!)
    s2 = audit_invoices(recs, expected_buyer="")
    assert s2.buyer_mismatch_count == 0
    assert s2.duplicate_count == 1
    assert s2.ok_count == 1


def test_encrypted_pdf_gives_clean_password_hint(tmp_path: Path, monkeypatch):
    """Test encrypted PDF handling both with and without optional pymupdf fallback."""
    pymupdf = pytest.importorskip("pymupdf")
    from cn_einvoice_kit import parsers

    enc_pdf = tmp_path / "encrypted_invoice.pdf"
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 72), "Secret Invoice")
    doc.save(
        str(enc_pdf),
        encryption=pymupdf.PDF_ENCRYPT_AES_256,
        user_pw="secret123",
        owner_pw="owner123",
    )
    doc.close()

    # Path A: default (with pymupdf installed)
    rec_with = parse_invoice(enc_pdf)
    assert rec_with.status == STATUS_PARSE_ERROR
    assert "加密" in rec_with.parse_error or "密码" in rec_with.parse_error

    # Path B: minimal core-only mode (pymupdf absent)
    monkeypatch.setattr(parsers, "pymupdf", None)
    rec_without = parse_invoice(enc_pdf)
    assert rec_without.status == STATUS_PARSE_ERROR
    assert "加密" in rec_without.parse_error or "密码" in rec_without.parse_error


def test_pdf_parsing_without_optional_pymupdf(monkeypatch):
    """Verify core pdfplumber-only path handles all PDF samples when pymupdf is absent."""
    from cn_einvoice_kit import parsers

    monkeypatch.setattr(parsers, "pymupdf", None)
    r_ok = parse_invoice(SAMPLE_DIR / "05_shudian_hardware.pdf")
    assert r_ok.status == STATUS_OK
    assert r_ok.invoice_number == "26112000000500050005"
    assert r_ok.buyer_name == DEMO_BUYER
    assert r_ok.seller_name == "明睿电子设备有限公司"
    assert r_ok.total_amount == 2825.00

    r_contract = parse_invoice(SAMPLE_DIR / "08_non_invoice_contract.pdf")
    assert r_contract.status == STATUS_PARSE_ERROR


def test_personal_buyer_tax_id_assignment_and_red_ink_text():
    """Personal buyer with 1 tax ID assigns that ID to seller, and red-ink text parses negative."""
    from cn_einvoice_kit.parsers import _populate_record_from_text

    text_personal = """
电子发票（普通发票）
发票号码：26332000007700010001
开票日期：2026年03月21日
名称：个人（示例）    名称：示例咖啡有限公司
统一社会信用代码/纳税人识别号：91330106MA00CAFE01
*餐饮服务*美式咖啡  1  60.00  6%  3.60
合 计  ¥60.00  ¥3.60
价税合计（大写）陆拾叁元陆角  （小写）¥63.60
"""
    rec = InvoiceRecord(source_format="PDF", source_file="personal.pdf")
    assert _populate_record_from_text(text_personal, rec) is True
    assert rec.buyer_name == "个人（示例）"
    assert rec.buyer_tax_id == ""
    assert rec.seller_name == "示例咖啡有限公司"
    assert rec.seller_tax_id == "91330106MA00CAFE01"
    assert rec.total_amount == 63.60

    text_red = """
电子发票（普通发票）
发票号码：26332000007700020002
开票日期：2026年03月22日
购买方名称：示例科技有限公司
销售方名称：示例咖啡有限公司
*餐饮服务*退款冲销  -300.00  10%  -30.00
合 计  -¥300.00  -¥30.00
价税合计（大写）负数参佰叁拾元整  （小写）-¥330.00
"""
    rec_red = InvoiceRecord(source_format="PDF", source_file="red.pdf")
    assert _populate_record_from_text(text_red, rec_red) is True
    assert rec_red.is_red_invoice is True
    assert rec_red.amount_excl_tax == -300.00
    assert rec_red.tax_amount == -30.00
    assert rec_red.total_amount == -330.00


def test_traditional_8digit_duplicate_uses_code_and_number(tmp_path: Path):
    """Legacy 8-digit invoices with distinct invoice_code are NOT false-positive duplicates."""
    xml_tpl = """<?xml version="1.0" encoding="UTF-8"?>
<TaxML>
  <FpDM>{code}</FpDM>
  <FpHM>88102031</FpHM>
  <Kprq>2026-03-15</Kprq>
  <GmfMc>示例科技有限公司</GmfMc>
  <XsfMc>示例办公有限公司</XsfMc>
  <Hjbhsje>100.00</Hjbhsje>
  <Hjse>13.00</Hjse>
  <Jshj>113.00</Jshj>
</TaxML>"""
    f1 = tmp_path / "legacy_a.xml"
    f2 = tmp_path / "legacy_b.xml"
    f3 = tmp_path / "legacy_a_dup.xml"
    f1.write_text(xml_tpl.format(code="011002300111"), encoding="utf-8")
    f2.write_text(xml_tpl.format(code="033002500222"), encoding="utf-8")
    f3.write_text(xml_tpl.format(code="011002300111") + "<!-- copy -->", encoding="utf-8")

    recs = parse_folder(tmp_path)
    summary = audit_invoices(recs)
    assert summary.total_files == 3
    assert summary.ok_count == 2
    assert summary.duplicate_count == 1


def test_recursive_flag_and_export_preserves_audit_state(tmp_path: Path):
    sub = tmp_path / "nested"
    sub.mkdir()
    shutil.copy2(SAMPLE_DIR / "01_shudian_cloud_vat.xml", tmp_path)
    shutil.copy2(SAMPLE_DIR / "02_shudian_express_gbk.xml", sub)

    assert len(parse_folder(tmp_path, recursive=False)) == 1
    recs = parse_folder(tmp_path, recursive=True)
    assert len(recs) == 2

    # Audit with mismatched buyer, then call export_excel with summary=None -> must preserve BUYER_MISMATCH!
    audit_invoices(recs, expected_buyer="另一家公司")
    assert all(r.status == STATUS_BUYER_MISMATCH for r in recs)
    xlsx = export_excel(recs, tmp_path / "preserve_state.xlsx")
    wb = openpyxl.load_workbook(xlsx)
    ws1 = wb["发票明细汇总"]
    assert ws1["B2"].value == "抬头不符"
    assert ws1["B3"].value == "抬头不符"


def test_cli_single_file_and_no_recursive(tmp_path: Path):
    # Single-file strict pass on red-ink credit note
    rc_single = cli_main(
        [
            "parse",
            str(SAMPLE_DIR / "03_red_ink_credit_note.xml"),
            "--buyer",
            DEMO_BUYER,
            "--strict",
        ]
    )
    assert rc_single == 0

    # --no-recursive skips nested anomaly file
    nested = tmp_path / "sub"
    nested.mkdir()
    shutil.copy2(SAMPLE_DIR / "01_shudian_cloud_vat.xml", tmp_path)
    shutil.copy2(SAMPLE_DIR / "07_math_mismatch_office.pdf", nested)
    assert cli_main(["parse", str(tmp_path), "--no-recursive", "--strict"]) == 0
    assert cli_main(["parse", str(tmp_path), "--strict"]) == 2


# ---------------------------------------------------------------------------
# 5. Exporters Verification (2-Sheet Excel =SUM()/=SUMIF(), UTF-8-BOM CSV, JSON)
# ---------------------------------------------------------------------------
def test_exporters_excel_csv_json(tmp_path: Path):
    records = parse_folder(SAMPLE_DIR)
    summary = audit_invoices(records, expected_buyer=DEMO_BUYER)

    # Excel 2-sheet workbook
    xlsx_path = export_excel(records, tmp_path / "ledger.xlsx", summary=summary)
    assert xlsx_path.exists()

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    assert wb.sheetnames == ["发票明细汇总", "审计与异常汇总"]

    ws1 = wb["发票明细汇总"]
    assert ws1.freeze_panes == "A2"
    assert ws1.auto_filter.ref == "A1:Q9"
    # Row 10 = Gross Total (=SUM), Row 11 = Deduplicated Total (=SUMIF)
    assert ws1["H10"].value == "=SUM(H2:H9)"
    assert ws1["I10"].value == "=SUM(I2:I9)"
    assert ws1["J10"].value == "=SUM(J2:J9)"
    assert ws1["J11"].value == '=SUMIF(B2:B9,"<>重复发票",J2:J9)'

    # 20-digit invoice number stored with text format "@"
    assert ws1["E2"].number_format == "@"

    # Anomaly rows highlighted in rose (#FEE2E2): duplicate + math mismatch + parse error = 3 rows
    rose_rows = [
        r
        for r in range(2, 10)
        if ws1.cell(r, 2).value != "正常"
        and (ws1.cell(r, 2).fill.fgColor.rgb or "").endswith("FEE2E2")
    ]
    assert len(rose_rows) == 3

    # Sheet 2 has format =SUM formulas and all 3 anomaly rows
    ws2 = wb["审计与异常汇总"]
    sum_formulas = [
        cell.value
        for row in ws2.iter_rows()
        for cell in row
        if isinstance(cell.value, str) and cell.value.startswith("=SUM(")
    ]
    assert len(sum_formulas) >= 5

    # CSV UTF-8-BOM
    csv_path = export_csv(records, tmp_path / "ledger.csv")
    raw_csv = csv_path.read_bytes()
    assert raw_csv.startswith(b"\xef\xbb\xbf")
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    assert len(rows) == 8
    red_rows = [r for r in rows if r["is_red_invoice"] == "true"]
    assert len(red_rows) == 1 and red_rows[0]["total_amount"] == "-330.00"

    # JSON
    json_path = export_json(records, tmp_path / "ledger.json", summary=summary)
    payload = json.loads(json_path.read_text(encoding="utf-8"))
    assert payload["summary"]["total_files"] == 8
    assert payload["summary"]["duplicate_count"] == 1
    assert len(payload["invoices"]) == 8


# ---------------------------------------------------------------------------
# 6. CLI Verification (Exit Codes 0 / 1 / 2, Exports, --buyer, --strict)
# ---------------------------------------------------------------------------
def test_cli_parse_exports_and_strict_exit_codes(tmp_path: Path, capsys):
    out_xlsx = tmp_path / "cli_out.xlsx"
    out_csv = tmp_path / "cli_out.csv"
    out_json = tmp_path / "cli_out.json"

    # Non-strict mode returns 0 even with anomalies present
    rc = cli_main(
        [
            "parse",
            str(SAMPLE_DIR),
            "--buyer",
            DEMO_BUYER,
            "--excel",
            str(out_xlsx),
            "--csv",
            str(out_csv),
            "--json",
            str(out_json),
        ]
    )
    assert rc == 0
    assert out_xlsx.exists() and out_csv.exists() and out_json.exists()
    captured = capsys.readouterr()
    assert "Audit Summary" in captured.out
    assert "DUP" in captured.out
    assert "MATH_ERR" in captured.out
    assert "PARSE_ERR" in captured.out

    # --strict mode returns exit code 2 when anomalies exist
    rc_strict = cli_main(["parse", str(SAMPLE_DIR), "--buyer", DEMO_BUYER, "--strict"])
    assert rc_strict == 2

    # --strict mode returns exit code 0 on a clean folder with zero anomalies
    clean_dir = tmp_path / "clean_only"
    clean_dir.mkdir()
    shutil.copy2(SAMPLE_DIR / "01_shudian_cloud_vat.xml", clean_dir)
    shutil.copy2(SAMPLE_DIR / "03_red_ink_credit_note.xml", clean_dir)
    shutil.copy2(SAMPLE_DIR / "04_gbt33190_hotel.ofd", clean_dir)
    rc_clean = cli_main(["parse", str(clean_dir), "--buyer", DEMO_BUYER, "--strict"])
    assert rc_clean == 0

    # Missing target path returns exit code 1
    rc_missing = cli_main(["parse", str(tmp_path / "nonexistent_dir")])
    assert rc_missing == 1
