"""Offline 3-format China e-Invoice parser (XML / GB/T 33190 OFD / PDF)."""

from __future__ import annotations

import hashlib
import re
import zipfile
from pathlib import Path
from typing import Iterable, List, Optional, Sequence, Tuple, Union

import lxml.etree as ET
import pdfplumber

from cn_einvoice_kit.models import (
    STATUS_OK,
    STATUS_PARSE_ERROR,
    InvoiceLineItem,
    InvoiceRecord,
)

try:
    import pymupdf  # type: ignore[import-not-found]
except ImportError:  # pragma: no cover - optional fallback dependency
    pymupdf = None

SUPPORTED_EXTENSIONS = frozenset({".xml", ".ofd", ".pdf"})

_AMT_TOKEN = r"((?:-\s*[¥￥]|[¥￥]\s*-|[¥￥]|-)?\s*\d[\d,]*\.\d{2})"


# ---------------------------------------------------------------------------
# Low-level helpers
# ---------------------------------------------------------------------------
def _compute_sha256(file_path: Path) -> str:
    digest = hashlib.sha256()
    with file_path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_float(val: object) -> float:
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s:
        return 0.0
    s = (
        s.replace("¥", "")
        .replace("￥", "")
        .replace(",", "")
        .replace(" ", "")
        .replace("元", "")
    )
    if s in ("*", "**", "***", "-", "--", "免税", "不征税"):
        return 0.0
    try:
        return round(float(s), 2)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        return round(float(m.group(0)), 2) if m else 0.0


def _normalize_date(raw: str) -> str:
    if not raw:
        return ""
    s = str(raw).strip()
    m = re.search(r"(\d{4})\s*[年\-/\.]\s*(\d{1,2})\s*[月\-/\.]\s*(\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 2000 <= y <= 2099 and 1 <= mo <= 12 and 1 <= d <= 31:
            return f"{y:04d}-{mo:02d}-{d:02d}"
    m2 = re.search(r"\b(20\d{2})(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])\b", s)
    if m2:
        return f"{m2.group(1)}-{m2.group(2)}-{m2.group(3)}"
    return ""


def _normalize_tax_rate(raw: str) -> str:
    if not raw:
        return ""
    s = str(raw).strip()
    if not s:
        return ""
    if "%" in s or "免税" in s or "不征税" in s or "*" in s:
        return s
    try:
        f = float(s)
        if 0 < f < 1:
            pct = f * 100.0
            return f"{int(pct)}%" if abs(pct - round(pct)) < 1e-6 else f"{pct:.1f}%"
        if f == 0:
            return "0%"
        return f"{int(f)}%" if abs(f - round(f)) < 1e-6 else f"{f:.1f}%"
    except ValueError:
        return s


def _local_name(tag: object) -> str:
    if not isinstance(tag, str):
        return ""
    if "}" in tag:
        return tag.rsplit("}", 1)[1]
    if ":" in tag:
        return tag.rsplit(":", 1)[1]
    return tag


def _clean_text(s: str) -> str:
    if not s:
        return ""
    return re.sub(r"\s+", " ", s).strip()


def _mark_red_invoice(record: InvoiceRecord, extra_hint: bool = False) -> None:
    if (
        extra_hint
        or record.total_amount < 0
        or record.amount_excl_tax < 0
        or record.tax_amount < 0
        or "红字" in record.invoice_type
        or "负数" in record.invoice_type
    ):
        record.is_red_invoice = True


def _parse_xml_bytes(raw_bytes: bytes) -> ET._Element:
    """Parse XML bytes safely across UTF-8, UTF-8-BOM, GB18030, GBK, and UTF-16."""
    if not raw_bytes or not raw_bytes.strip():
        raise ValueError("XML 文件内容为空")

    # Attempt 1: strict lxml parse using XML declaration encoding (XXE disabled)
    try:
        parser = ET.XMLParser(resolve_entities=False, no_network=True, recover=False)
        root = ET.fromstring(raw_bytes, parser=parser)
        if root is not None:
            return root
    except Exception:
        pass

    # Attempt 2: fallback decoding across common Chinese XML encodings
    text: Optional[str] = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk", "utf-16"):
        try:
            decoded = raw_bytes.decode(enc)
            if "<" in decoded and ">" in decoded:
                text = decoded
                break
        except UnicodeDecodeError:
            continue

    if text is None:
        raise ValueError("无法识别 XML 字符编码（已尝试 UTF-8 / GB18030 / GBK / UTF-16）")

    # Strip conflicting encoding="..." declaration before re-parsing as UTF-8
    text_clean = re.sub(
        r"(<\?xml[^>]*?)\s+encoding\s*=\s*['\"][^'\"]+['\"]",
        r"\1",
        text,
        count=1,
        flags=re.IGNORECASE,
    )
    parser = ET.XMLParser(resolve_entities=False, no_network=True, recover=True)
    root = ET.fromstring(text_clean.encode("utf-8"), parser=parser)
    if root is None:
        raise ValueError("XML 根节点解析失败")
    return root


# ---------------------------------------------------------------------------
# 1. XML E-Invoice Parser (2024-2026 数电票 XML + Legacy Tax-Control XML)
# ---------------------------------------------------------------------------
def _first_xml_text(root: ET._Element, tag_names: Sequence[str]) -> str:
    wanted = {t.lower() for t in tag_names}
    for el in root.iter():
        if _local_name(el.tag).lower() in wanted:
            txt = (el.text or "").strip()
            if txt:
                return txt
    return ""


def _child_text(parent: ET._Element, tag_names: Sequence[str]) -> str:
    wanted = {t.lower() for t in tag_names}
    for el in parent.iter():
        if el is parent:
            continue
        if _local_name(el.tag).lower() in wanted:
            txt = (el.text or "").strip()
            if txt:
                return txt
    return ""


def _populate_record_from_xml_root(root: ET._Element, record: InvoiceRecord) -> bool:
    """Populate InvoiceRecord from an XML root element. Returns True if invoice data found."""
    inv_type = ""
    for parent_tag in ("generalorspecialvat", "einvoicetype"):
        for el in root.iter():
            if _local_name(el.tag).lower() == parent_tag:
                label = _child_text(el, ("LabelName", "Name"))
                if label:
                    if "专用" in label:
                        inv_type = "电子发票（增值税专用发票）"
                    elif "普通" in label:
                        inv_type = "电子发票（普通发票）"
                    else:
                        inv_type = label
                    break
        if inv_type:
            break

    if not inv_type:
        raw_type = _first_xml_text(
            root,
            ("InvoiceTypeName", "Fplxmc", "InvoiceType", "EInvoiceTypeName", "Fplx"),
        )
        if raw_type:
            type_map = {
                "01": "电子发票（增值税专用发票）",
                "02": "电子发票（普通发票）",
                "31": "电子发票（增值税专用发票）",
                "32": "电子发票（普通发票）",
            }
            inv_type = type_map.get(raw_type, raw_type)
    if inv_type and not record.invoice_type:
        record.invoice_type = inv_type

    inv_no = _first_xml_text(
        root,
        ("InvoiceNumber", "FpHM", "Fphm", "InvoiceNo", "fpHm", "DZfphm"),
    )
    inv_code = _first_xml_text(
        root,
        ("InvoiceCode", "FpDM", "Fpdm", "fpDm"),
    )
    issue_time = _first_xml_text(
        root,
        ("IssueTime", "Kprq", "IssueDate", "RequestTime", "BillingDate", "kprq"),
    )
    buyer_name = _first_xml_text(
        root,
        ("BuyerName", "GmfMc", "Gmfmc", "Gfmc", "PurchaserName", "BuyerTitle", "gmfMc"),
    )
    buyer_tax = _first_xml_text(
        root,
        ("BuyerIdNum", "GmfNsrsbh", "Gmfnsrsbh", "Gfsh", "BuyerTaxNo", "BuyerTaxID", "PurchaserTaxNo"),
    )
    seller_name = _first_xml_text(
        root,
        ("SellerName", "XsfMc", "Xsfmc", "Xfmc", "SellerTitle", "xsfMc"),
    )
    seller_tax = _first_xml_text(
        root,
        ("SellerIdNum", "XsfNsrsbh", "Xsfnsrsbh", "Xfsh", "SellerTaxNo", "SellerTaxID"),
    )
    excl_raw = _first_xml_text(
        root,
        ("TotalAmWithoutTax", "Hjbhsje", "Hjje", "TaxExclusiveTotalAmount", "AmountWithoutTax"),
    )
    tax_raw = _first_xml_text(
        root,
        ("TotalTaxAm", "Hjse", "TaxTotalAmount", "TotalTax"),
    )
    total_raw = _first_xml_text(
        root,
        (
            "TotalTax-includedAmount",
            "TotalTaxIncludedAmount",
            "Jshj",
            "Jshjxx",
            "TaxInclusiveTotalAmount",
            "TotalAmount",
        ),
    )
    remarks = _first_xml_text(root, ("Remark", "Bz", "Notes", "Memo", "AdditionalNote"))
    red_hint = bool(
        _first_xml_text(root, ("BlueInvoiceNumber", "RedInvoiceMark", "RedInfoNo", "Hzxxbbh"))
    )

    if inv_no and not record.invoice_number:
        record.invoice_number = re.sub(r"\s+", "", inv_no)
    if inv_code and not record.invoice_code:
        record.invoice_code = re.sub(r"\s+", "", inv_code)
    if issue_time and not record.issue_date:
        record.issue_date = _normalize_date(issue_time)
    if buyer_name and not record.buyer_name:
        record.buyer_name = _clean_text(buyer_name)
    if buyer_tax and not record.buyer_tax_id:
        record.buyer_tax_id = re.sub(r"\s+", "", buyer_tax).upper()
    if seller_name and not record.seller_name:
        record.seller_name = _clean_text(seller_name)
    if seller_tax and not record.seller_tax_id:
        record.seller_tax_id = re.sub(r"\s+", "", seller_tax).upper()
    if excl_raw and record.amount_excl_tax == 0.0:
        record.amount_excl_tax = _safe_float(excl_raw)
    if tax_raw and record.tax_amount == 0.0:
        record.tax_amount = _safe_float(tax_raw)
    if total_raw and record.total_amount == 0.0:
        record.total_amount = _safe_float(total_raw)
    if remarks and not record.remarks:
        record.remarks = _clean_text(remarks)

    item_container_tags = {
        "issuiteminformation",
        "goodsinfo",
        "spxx",
        "common_fpkj_xmxx",
        "item",
        "detail",
        "goodsdetail",
    }
    if not record.items:
        extracted_items: List[InvoiceLineItem] = []
        for el in root.iter():
            if _local_name(el.tag).lower() in item_container_tags:
                name = _child_text(el, ("ItemName", "Spmc", "Xmmc", "GoodsName", "Name", "SpMc"))
                if not name:
                    continue
                extracted_items.append(
                    InvoiceLineItem(
                        name=_clean_text(name),
                        spec=_clean_text(_child_text(el, ("SpecMod", "Ggxh", "Specification", "Model"))),
                        unit=_clean_text(_child_text(el, ("MeaUnits", "Dw", "Unit", "Jldw"))),
                        quantity=_clean_text(_child_text(el, ("Quantity", "Spsl", "Xmsl", "Num"))),
                        unit_price=_clean_text(_child_text(el, ("UnPrice", "Dj", "Xmdj", "Price"))),
                        amount=_safe_float(_child_text(el, ("Amount", "Je", "Xmje"))),
                        tax_rate=_normalize_tax_rate(_child_text(el, ("TaxRate", "Sl", "Slv"))),
                        tax_amount=_safe_float(_child_text(el, ("ComTaxAm", "Se", "TaxAmount"))),
                    )
                )
        if extracted_items:
            record.items = extracted_items

    if record.items and not record.main_item:
        record.main_item = record.items[0].name

    if record.total_amount == 0.0 and record.amount_excl_tax != 0.0:
        record.total_amount = round(record.amount_excl_tax + record.tax_amount, 2)

    _mark_red_invoice(record, extra_hint=red_hint)

    return bool(
        record.invoice_number
        or record.total_amount != 0.0
        or record.seller_name
        or record.buyer_name
    )


def _parse_xml_file(file_path: Path, record: InvoiceRecord) -> None:
    raw = file_path.read_bytes()
    root = _parse_xml_bytes(raw)
    if not _populate_record_from_xml_root(root, record):
        record.parse_error = "XML 文件中未识别到有效的中国电子发票核心字段"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)


# ---------------------------------------------------------------------------
# 2. Unified Plain-Text Extractor (PDF & OFD Page Content.xml)
# ---------------------------------------------------------------------------
def _extract_valid_tax_ids(text: str) -> List[str]:
    """Extract plausible Chinese taxpayer identification numbers (18-char USCC or 15-char)."""
    results: List[str] = []
    for m in re.finditer(
        r"(?:统一社会信用代码(?:/纳税人识别号)?|纳税人识别号|税\s*号)\s*[:：]?\s*([0-9A-Za-z]{15,20})",
        text,
    ):
        cand = m.group(1).upper()
        # Exclude pure 20-digit e-invoice numbers
        if len(cand) == 20 and cand.isdigit():
            continue
        if cand not in results:
            results.append(cand)
    if len(results) >= 2:
        return results

    for m in re.finditer(r"(?<![0-9A-Za-z])([159Y][0-9A-Z]\d{6}[0-9A-Z]{10})(?![0-9A-Za-z])", text):
        cand = m.group(1).upper()
        if any(ch.isalpha() for ch in cand) and cand not in results:
            results.append(cand)
    return results


def _clean_entity_name(raw: str) -> str:
    s = raw.strip()
    s = re.split(
        r"(?:\s{2,}|\s+(?:名\s*称|购\s*买\s*方|销\s*售\s*方|纳税人识别号|统一社会信用代码|开票日期|发票号码|地址|开户行|税号)\s*[:：]?)",
        s,
        maxsplit=1,
    )[0]
    s = re.sub(r"^(?:购|销)\s*", "", s).strip()
    s = re.sub(r"\s+[购买销售方信息]+$", "", s).strip()
    return s.strip("：: \t")


def _has_invoice_structural_signals(norm_text: str, lines: Sequence[str]) -> bool:
    """Reject non-invoice documents (e.g. contracts, quotations, generic reports)."""
    anchor_score = 0

    # Header-style invoice title (avoid matching contract prose like "乙方开具增值税专用发票")
    title_pat = re.compile(
        r"(?:电子发票\s*[（(]\s*(?:增值税专用发票|普通发票)\s*[）)]"
        r"|增值税(?:电子)?(?:专用|普通)发票"
        r"|铁路电子客票"
        r"|航空运输电子客票行程单)"
    )
    for ln in lines[:12]:
        if len(ln) <= 32 and title_pat.search(ln) and not re.search(r"(?:开具|提供|出具|收到|合同|协议)", ln):
            anchor_score += 2
            break

    has_inv_no_label = bool(re.search(r"发\s*票\s*号\s*码\s*[:：]?\s*\d{8,20}", norm_text))
    if has_inv_no_label:
        anchor_score += 2
    if re.search(r"发\s*票\s*代\s*码\s*[:：]?\s*\d{10,12}", norm_text):
        anchor_score += 1
    if re.search(r"开\s*票\s*日\s*期\s*[:：]?", norm_text):
        anchor_score += 1
    if re.search(r"价\s*税\s*合\s*计", norm_text):
        anchor_score += 1
    if re.search(r"购\s*买\s*方", norm_text) or re.search(r"销\s*[售货]\s*方", norm_text):
        anchor_score += 1
    if re.search(r"纳税人识别号|统一社会信用代码", norm_text):
        anchor_score += 1

    # Explicit contract guard when no invoice number label exists
    is_contract_like = bool(
        re.search(r"(?:合\s*同|协\s*议)", norm_text)
        and re.search(r"甲\s*方", norm_text)
        and re.search(r"乙\s*方", norm_text)
    )
    if is_contract_like and not has_inv_no_label:
        return False

    return anchor_score >= 2


def _populate_record_from_text(text: str, record: InvoiceRecord) -> bool:
    """Extract structured Chinese e-invoice fields from plain text (PDF / OFD Content.xml)."""
    if not text or not text.strip():
        return False

    norm_text = text.replace("\u3000", " ").replace("\xa0", " ")
    lines = [ln.strip() for ln in norm_text.splitlines() if ln.strip()]

    if not _has_invoice_structural_signals(norm_text, lines):
        return False

    # 1. Invoice Type
    if not record.invoice_type:
        type_patterns = [
            (r"电子发票\s*[（(]\s*增值税专用发票\s*[）)]", "电子发票（增值税专用发票）"),
            (r"电子发票\s*[（(]\s*普通发票\s*[）)]", "电子发票（普通发票）"),
            (r"增值税电子专用发票", "增值税电子专用发票"),
            (r"增值税电子普通发票", "增值税电子普通发票"),
            (r"增值税专用发票", "增值税专用发票"),
            (r"增值税普通发票", "增值税普通发票"),
            (r"铁路电子客票", "铁路电子客票"),
            (r"航空运输电子客票行程单", "航空运输电子客票行程单"),
        ]
        for pat, label in type_patterns:
            if re.search(pat, norm_text):
                record.invoice_type = label
                break

    # 2. Invoice Number (20-digit 数电票 or 8-digit traditional)
    if not record.invoice_number:
        m = re.search(r"发\s*票\s*号\s*码\s*[:：]?\s*(\d{20}|\d{8})\b", norm_text)
        if m:
            record.invoice_number = m.group(1)
        else:
            m2 = re.search(r"(?<!\d)(2[0-9]\d{18})(?!\d)", norm_text)
            if m2:
                record.invoice_number = m2.group(1)
            else:
                m3 = re.search(r"No\.?\s*[:：]?\s*(\d{8})\b", norm_text, re.IGNORECASE)
                if m3:
                    record.invoice_number = m3.group(1)

    # 3. Invoice Code (10 or 12 digits; empty for 20-digit 数电票)
    if not record.invoice_code and len(record.invoice_number) != 20:
        m = re.search(r"发\s*票\s*代\s*码\s*[:：]?\s*(\d{10,12})\b", norm_text)
        if m:
            record.invoice_code = m.group(1)

    # 4. Issue Date
    if not record.issue_date:
        m = re.search(
            r"开\s*票\s*日\s*期\s*[:：]?\s*(\d{4}\s*[年\-/\.]\s*\d{1,2}\s*[月\-/\.]\s*\d{1,2}\s*日?)",
            norm_text,
        )
        if m:
            record.issue_date = _normalize_date(m.group(1))
        else:
            m2 = re.search(r"(\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日)", norm_text)
            if m2:
                record.issue_date = _normalize_date(m2.group(1))
            else:
                m3 = re.search(r"\b(20\d{2}-\d{2}-\d{2})\b", norm_text)
                if m3:
                    record.issue_date = m3.group(1)

    # 5. Buyer & Seller Names
    if not record.buyer_name:
        mb = re.search(r"购\s*买\s*方\s*名\s*称\s*[:：]\s*([^\n]+)", norm_text)
        if mb:
            record.buyer_name = _clean_entity_name(mb.group(1))
    if not record.seller_name:
        ms = re.search(r"销\s*[售货]\s*方\s*名\s*称\s*[:：]\s*([^\n]+)", norm_text)
        if ms:
            record.seller_name = _clean_entity_name(ms.group(1))

    if not record.buyer_name or not record.seller_name:
        generic_names: List[str] = []
        for ln in lines:
            matches = list(re.finditer(r"名\s*称\s*[:：]\s*", ln))
            if not matches:
                continue
            for idx, m in enumerate(matches):
                start = m.end()
                end = matches[idx + 1].start() if idx + 1 < len(matches) else len(ln)
                cleaned = _clean_entity_name(ln[start:end].strip())
                prefix = ln[max(0, m.start() - 6) : m.start()]
                if any(bad in prefix for bad in ("项目", "服务", "货物", "商品", "甲方", "乙方", "丙方", "合同", "协议")):
                    continue
                if cleaned:
                    generic_names.append(cleaned)
        if generic_names:
            if not record.buyer_name:
                record.buyer_name = generic_names[0]
            if not record.seller_name and len(generic_names) >= 2:
                record.seller_name = generic_names[1]

    # 6. Buyer & Seller Tax IDs
    if not record.buyer_tax_id or not record.seller_tax_id:
        mb_tax = re.search(r"购\s*买\s*方\s*(?:纳税人识别号|税号)\s*[:：]\s*([0-9A-Za-z]{15,20})", norm_text)
        if mb_tax and not record.buyer_tax_id:
            record.buyer_tax_id = mb_tax.group(1).upper()
        ms_tax = re.search(r"销\s*[售货]\s*方\s*(?:纳税人识别号|税号)\s*[:：]\s*([0-9A-Za-z]{15,20})", norm_text)
        if ms_tax and not record.seller_tax_id:
            record.seller_tax_id = ms_tax.group(1).upper()

        tax_ids = _extract_valid_tax_ids(norm_text)
        if tax_ids:
            buyer_is_personal = bool(record.buyer_name and "个人" in record.buyer_name and len(tax_ids) == 1)
            if buyer_is_personal:
                if not record.seller_tax_id:
                    record.seller_tax_id = tax_ids[0]
            else:
                if not record.buyer_tax_id:
                    record.buyer_tax_id = tax_ids[0]
                if not record.seller_tax_id and len(tax_ids) >= 2:
                    record.seller_tax_id = tax_ids[1]

    # 7. Amounts (supports both "-¥330.00" and "¥-330.00" red-ink credit notes!)
    if record.total_amount == 0.0:
        total_patterns = [
            rf"价\s*税\s*合\s*计[^\n]*?[（(]\s*小\s*写\s*[）)]\s*[:：]?\s*{_AMT_TOKEN}",
            rf"[（(]\s*小\s*写\s*[）)]\s*[:：]?\s*{_AMT_TOKEN}",
            rf"价\s*税\s*合\s*计\s*[:：]?\s*{_AMT_TOKEN}",
        ]
        for pat in total_patterns:
            m = re.search(pat, norm_text)
            if m:
                record.total_amount = _safe_float(m.group(1))
                break

    if record.amount_excl_tax == 0.0:
        m = re.search(
            rf"(?:合\s*计\s*金\s*额|不\s*含\s*税\s*金\s*额)\s*[:：]?\s*{_AMT_TOKEN}",
            norm_text,
        )
        if m:
            record.amount_excl_tax = _safe_float(m.group(1))

    if record.tax_amount == 0.0:
        m = re.search(
            rf"(?:合\s*计\s*税\s*额|税\s*额\s*合\s*计)\s*[:：]?\s*{_AMT_TOKEN}",
            norm_text,
        )
        if m:
            record.tax_amount = _safe_float(m.group(1))

    if record.amount_excl_tax == 0.0 or record.tax_amount == 0.0:
        for ln in lines:
            if "价税合计" in ln or "价 税 合 计" in ln:
                continue
            m = re.search(
                rf"合\s*计\s+{_AMT_TOKEN}(?:\s+{_AMT_TOKEN}|\s+(\*{{1,3}}|免税|不征税))?",
                ln,
            )
            if m:
                if record.amount_excl_tax == 0.0:
                    record.amount_excl_tax = _safe_float(m.group(1))
                if record.tax_amount == 0.0 and m.group(2):
                    record.tax_amount = _safe_float(m.group(2))
                break

    # 8. Line items (*Category*ItemName ...)
    if not record.items:
        found_items: List[InvoiceLineItem] = []
        for ln in lines:
            m_star = re.search(r"(\*[^*\s]{1,24}\*[^\s¥￥]{1,48})", ln)
            if not m_star:
                continue
            item_name = m_star.group(1).strip()
            rest = ln[m_star.end() :].strip()
            rate_m = re.search(r"(\d{1,2}(?:\.\d+)?%|免税|不征税)", rest)
            tax_rate = rate_m.group(1) if rate_m else ""
            nums = re.findall(_AMT_TOKEN, rest)
            item_amount = 0.0
            item_tax = 0.0
            if len(nums) >= 2:
                item_amount = _safe_float(nums[-2])
                item_tax = _safe_float(nums[-1])
            elif len(nums) == 1:
                item_amount = _safe_float(nums[0])
            found_items.append(
                InvoiceLineItem(
                    name=item_name,
                    amount=item_amount,
                    tax_rate=tax_rate,
                    tax_amount=item_tax,
                )
            )
        if found_items:
            record.items = found_items

    if not record.main_item:
        if record.items:
            record.main_item = record.items[0].name
        else:
            m_star = re.search(r"(\*[^*\s]{1,24}\*[^\s¥￥]{1,48})", norm_text)
            if m_star:
                record.main_item = m_star.group(1).strip()

    # 9. Remarks
    if not record.remarks:
        m_rem = re.search(r"备\s*注\s*[:：]\s*([^\n]+)", norm_text)
        if m_rem:
            rem = _clean_text(m_rem.group(1))
            if rem and rem not in ("无", "-"):
                record.remarks = rem

    if record.total_amount == 0.0 and record.amount_excl_tax != 0.0:
        record.total_amount = round(record.amount_excl_tax + record.tax_amount, 2)

    _mark_red_invoice(record, extra_hint=("红字" in norm_text and record.total_amount < 0))

    return bool(record.invoice_number or record.total_amount != 0.0)


# ---------------------------------------------------------------------------
# 3. GB/T 33190 OFD 3-Layer Parser (Attachs XML -> CustomDatas -> TextCode)
# ---------------------------------------------------------------------------
_OFD_CUSTOM_FIELD_MAP = {
    "发票号码": "invoice_number",
    "invoiceno": "invoice_number",
    "invoicenumber": "invoice_number",
    "fphm": "invoice_number",
    "发票代码": "invoice_code",
    "invoicecode": "invoice_code",
    "fpdm": "invoice_code",
    "开票日期": "issue_date",
    "issuedate": "issue_date",
    "kprq": "issue_date",
    "购买方名称": "buyer_name",
    "购方名称": "buyer_name",
    "buyername": "buyer_name",
    "购买方纳税人识别号": "buyer_tax_id",
    "购方税号": "buyer_tax_id",
    "buyertaxid": "buyer_tax_id",
    "销售方名称": "seller_name",
    "销方名称": "seller_name",
    "sellername": "seller_name",
    "销售方纳税人识别号": "seller_tax_id",
    "销方税号": "seller_tax_id",
    "sellertaxid": "seller_tax_id",
    "合计金额": "amount_excl_tax",
    "不含税金额": "amount_excl_tax",
    "合计税额": "tax_amount",
    "税额": "tax_amount",
    "价税合计": "total_amount",
    "发票类型": "invoice_type",
    "发票种类": "invoice_type",
    "货物或应税劳务名称": "main_item",
    "商品名称": "main_item",
    "项目名称": "main_item",
    "备注": "remarks",
}


def _apply_ofd_custom_datas(root: ET._Element, record: InvoiceRecord) -> bool:
    found = False
    for el in root.iter():
        if _local_name(el.tag).lower() != "customdata":
            continue
        key = (el.attrib.get("Name") or el.attrib.get("name") or "").strip()
        val = _clean_text(el.text or "")
        if not key or not val:
            continue
        mapped = _OFD_CUSTOM_FIELD_MAP.get(key) or _OFD_CUSTOM_FIELD_MAP.get(key.lower())
        if not mapped:
            continue
        found = True
        if mapped == "invoice_number" and not record.invoice_number:
            record.invoice_number = re.sub(r"\s+", "", val)
        elif mapped == "invoice_code" and not record.invoice_code:
            record.invoice_code = re.sub(r"\s+", "", val)
        elif mapped == "issue_date" and not record.issue_date:
            record.issue_date = _normalize_date(val)
        elif mapped == "buyer_name" and not record.buyer_name:
            record.buyer_name = val
        elif mapped == "buyer_tax_id" and not record.buyer_tax_id:
            record.buyer_tax_id = re.sub(r"\s+", "", val).upper()
        elif mapped == "seller_name" and not record.seller_name:
            record.seller_name = val
        elif mapped == "seller_tax_id" and not record.seller_tax_id:
            record.seller_tax_id = re.sub(r"\s+", "", val).upper()
        elif mapped == "amount_excl_tax" and record.amount_excl_tax == 0.0:
            record.amount_excl_tax = _safe_float(val)
        elif mapped == "tax_amount" and record.tax_amount == 0.0:
            record.tax_amount = _safe_float(val)
        elif mapped == "total_amount" and record.total_amount == 0.0:
            record.total_amount = _safe_float(val)
        elif mapped == "invoice_type" and not record.invoice_type:
            record.invoice_type = val
        elif mapped == "main_item" and not record.main_item:
            record.main_item = val
        elif mapped == "remarks" and not record.remarks:
            record.remarks = val
    if found:
        _mark_red_invoice(record)
    return found


def _extract_ofd_content_text(content_xml_bytes: bytes) -> str:
    """Extract coordinate-sorted text from OFD Page Content.xml <TextObject>/<TextCode>."""
    root = _parse_xml_bytes(content_xml_bytes)
    fragments: List[Tuple[float, float, str]] = []
    for el in root.iter():
        if _local_name(el.tag).lower() != "textobject":
            continue
        boundary = (el.attrib.get("Boundary") or "").strip().split()
        bx, by = 0.0, 0.0
        if len(boundary) >= 2:
            try:
                bx = float(boundary[0])
                by = float(boundary[1])
            except ValueError:
                pass
        for tc in el.iter():
            if _local_name(tc.tag).lower() != "textcode":
                continue
            txt = (tc.text or "").strip()
            if not txt:
                continue
            tx, ty = bx, by
            try:
                if "X" in tc.attrib:
                    tx = bx + float(tc.attrib["X"])
                if "Y" in tc.attrib:
                    ty = by + float(tc.attrib["Y"])
            except ValueError:
                pass
            fragments.append((ty, tx, txt))

    if not fragments:
        for idx, el in enumerate(root.iter()):
            if _local_name(el.tag).lower() == "textcode":
                txt = (el.text or "").strip()
                if txt:
                    fragments.append((float(idx), 0.0, txt))

    if not fragments:
        return ""

    fragments.sort(key=lambda item: (item[0], item[1]))
    rows: List[List[Tuple[float, float, str]]] = []
    for frag in fragments:
        if not rows or abs(frag[0] - rows[-1][0][0]) > 3.0:
            rows.append([frag])
        else:
            rows[-1].append(frag)

    lines: List[str] = []
    for row in rows:
        row.sort(key=lambda item: item[1])
        lines.append("  ".join(item[2] for item in row))
    return "\n".join(lines)


def _parse_ofd_file(file_path: Path, record: InvoiceRecord) -> None:
    if not zipfile.is_zipfile(file_path):
        raise ValueError("OFD 文件损坏或不是有效的 ZIP 容器")

    with zipfile.ZipFile(file_path, "r") as zf:
        names = zf.namelist()

        # Layer 1: Embedded invoice XML attachment
        attach_xmls = [
            n
            for n in names
            if n.lower().endswith(".xml")
            and any(kw in n.lower() for kw in ("attach", "original_invoice", "einvoice", "invoice"))
        ]
        for xml_name in attach_xmls:
            try:
                root = _parse_xml_bytes(zf.read(xml_name))
                _populate_record_from_xml_root(root, record)
            except Exception:
                continue

        # Layer 2: OFD.xml & Doc_*/Document.xml CustomDatas metadata
        meta_xmls = [
            n
            for n in names
            if n.lower() == "ofd.xml" or n.lower().endswith("/document.xml") or n.lower() == "document.xml"
        ]
        for meta_name in meta_xmls:
            try:
                root = _parse_xml_bytes(zf.read(meta_name))
                _apply_ofd_custom_datas(root, record)
            except Exception:
                continue

        # Layer 3: Coordinate-sorted <TextCode> from Doc_*/Pages/Page_*/Content.xml
        content_xmls = sorted(
            n for n in names if n.lower().endswith("/content.xml") or n.lower() == "content.xml"
        )
        page_texts: List[str] = []
        for cname in content_xmls:
            try:
                txt = _extract_ofd_content_text(zf.read(cname))
                if txt:
                    page_texts.append(txt)
            except Exception:
                continue
        if page_texts:
            _populate_record_from_text("\n".join(page_texts), record)

        # Fallback: scan any remaining XML inside the OFD archive if core fields still empty
        if not (record.invoice_number or record.total_amount != 0.0 or record.seller_name):
            visited = set(attach_xmls) | set(meta_xmls) | set(content_xmls)
            for n in names:
                if n.lower().endswith(".xml") and n not in visited:
                    try:
                        root = _parse_xml_bytes(zf.read(n))
                        if _populate_record_from_xml_root(root, record):
                            break
                    except Exception:
                        continue

    _mark_red_invoice(record)

    if not (record.invoice_number or record.total_amount != 0.0):
        record.parse_error = "OFD 文件内未提取到有效的发票号码或金额字段"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)


# ---------------------------------------------------------------------------
# 4. PDF E-Invoice Parser (pdfplumber primary + optional PyMuPDF fallback)
# ---------------------------------------------------------------------------
def _is_password_error(exc: Exception) -> bool:
    desc = f"{type(exc).__name__} {exc}".lower()
    return "password" in desc or "encrypt" in desc


def _extract_pdf_text_pdfplumber(file_path: Path) -> str:
    texts: List[str] = []
    with pdfplumber.open(str(file_path)) as pdf:
        for page in pdf.pages:
            t = page.extract_text(x_tolerance=2, y_tolerance=3) or page.extract_text() or ""
            if t.strip():
                texts.append(t)
    return "\n".join(texts)


def _extract_pdf_text_pymupdf(file_path: Path) -> str:
    if pymupdf is None:
        return ""
    texts: List[str] = []
    with pymupdf.open(str(file_path)) as doc:
        if doc.needs_pass:
            raise PermissionError("PDF 已加密（需要密码），请先解密后再解析")
        for page in doc:
            t = page.get_text("text") or ""
            if t.strip():
                texts.append(t)
    return "\n".join(texts)


def _parse_pdf_file(file_path: Path, record: InvoiceRecord) -> None:
    primary_text = ""
    fallback_text = ""
    primary_exc: Optional[Exception] = None

    try:
        primary_text = _extract_pdf_text_pdfplumber(file_path)
    except Exception as exc:
        primary_exc = exc
        if _is_password_error(exc):
            raise ValueError("PDF 已加密（需要密码），请先解密后再解析") from exc

    if primary_text.strip():
        _populate_record_from_text(primary_text, record)

    needs_fallback = not primary_text.strip() or not (
        record.invoice_number
        and record.total_amount != 0.0
        and record.seller_name
        and record.buyer_name
    )

    if needs_fallback and pymupdf is not None:
        try:
            fallback_text = _extract_pdf_text_pymupdf(file_path)
            if fallback_text.strip():
                _populate_record_from_text(fallback_text, record)
        except PermissionError as exc:
            raise ValueError(str(exc)) from exc
        except Exception as exc:
            if not primary_text.strip():
                if _is_password_error(exc):
                    raise ValueError("PDF 已加密（需要密码），请先解密后再解析") from exc
                raise ValueError(f"PDF 文件损坏或无法读取（{exc}）") from exc
    elif primary_exc is not None and not primary_text.strip():
        raise ValueError(f"PDF 文件损坏或无法读取（{primary_exc}）") from primary_exc

    if not primary_text.strip() and not fallback_text.strip():
        record.parse_error = "PDF 未包含可提取文本层（可能为纯扫描图片或加密损坏文件）"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)
        return

    _mark_red_invoice(record)

    if not (record.invoice_number or record.total_amount != 0.0):
        record.parse_error = "PDF 文本中未识别到中国电子发票标准字段（可能为合同、收据或非发票文件）"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------
def parse_invoice(file_path: Union[str, Path]) -> InvoiceRecord:
    """Parse a single .xml, .ofd, or .pdf China e-invoice without raising on bad input."""
    path = Path(file_path)
    ext = path.suffix.lower()
    fmt = ext.lstrip(".").upper() if ext else "UNKNOWN"

    record = InvoiceRecord(
        source_format=fmt,
        source_file=str(path.resolve()) if path.exists() else str(path),
    )

    if not path.exists() or not path.is_file():
        record.parse_error = f"文件不存在或不可访问：{path.name}"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)
        return record

    if ext not in SUPPORTED_EXTENSIONS:
        record.parse_error = f"不支持的票据格式：{ext or '无扩展名'}（仅支持 XML / OFD / PDF）"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)
        return record

    # 0-byte file guard across all formats
    if path.stat().st_size == 0:
        record.parse_error = f"{fmt} 文件为空（0 字节）"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)
        return record

    try:
        record.sha256 = _compute_sha256(path)
    except Exception as exc:
        record.parse_error = f"读取文件校验和失败：{exc}"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)
        return record

    try:
        if ext == ".xml":
            _parse_xml_file(path, record)
        elif ext == ".ofd":
            _parse_ofd_file(path, record)
        elif ext == ".pdf":
            _parse_pdf_file(path, record)
    except Exception as exc:
        record.parse_error = f"解析异常：{exc}"
        record.status = STATUS_PARSE_ERROR
        record.warnings.append(record.parse_error)
        return record

    if not record.parse_error:
        record.status = STATUS_OK
    return record


def discover_invoice_files(
    target: Union[str, Path, Iterable[Union[str, Path]]],
    recursive: bool = True,
) -> List[Path]:
    """Discover .xml, .ofd, and .pdf files from a file, directory, or iterable of paths."""
    raw_paths = [target] if isinstance(target, (str, Path)) else list(target)
    discovered: List[Path] = []
    seen: set[str] = set()

    for raw in raw_paths:
        p = Path(raw)
        if not p.exists():
            continue
        if p.is_file():
            if p.suffix.lower() in SUPPORTED_EXTENSIONS:
                resolved = p.resolve()
                key = str(resolved).lower()
                if key not in seen:
                    seen.add(key)
                    discovered.append(resolved)
        elif p.is_dir():
            iterator = p.rglob("*") if recursive else p.iterdir()
            candidates = sorted(
                (f for f in iterator if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS),
                key=lambda x: str(x).lower(),
            )
            for f in candidates:
                resolved = f.resolve()
                key = str(resolved).lower()
                if key not in seen:
                    seen.add(key)
                    discovered.append(resolved)
    return discovered


def parse_folder(
    target: Union[str, Path, Iterable[Union[str, Path]]],
    recursive: bool = True,
) -> List[InvoiceRecord]:
    """Parse all supported China e-invoices (.xml / .ofd / .pdf) under a directory or file path."""
    files = discover_invoice_files(target, recursive=recursive)
    return [parse_invoice(f) for f in files]
