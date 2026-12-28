"""Generate 8 sanitized synthetic China e-Invoice samples (XML / OFD / PDF).

All company names, taxpayer IDs, invoice numbers, and amounts in this script are
100% synthetic placeholder data created strictly for testing and demonstration.
"""

from __future__ import annotations

import argparse
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple
from xml.sax.saxutils import escape as xml_escape

from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas as rl_canvas

DEMO_BUYER_NAME = "示例科技有限公司"
DEMO_BUYER_TAX_ID = "91110108MA00DEMO01"

_FONT_REG = "STSong-Light"
_FONT_BOLD = "STSong-Light"
_FONTS_READY = False


def _setup_fonts() -> Tuple[str, str]:
    global _FONTS_READY, _FONT_REG, _FONT_BOLD
    if _FONTS_READY:
        return _FONT_REG, _FONT_BOLD

    msyh = Path(r"C:\Windows\Fonts\msyh.ttc")
    msyhbd = Path(r"C:\Windows\Fonts\msyhbd.ttc")
    if msyh.exists():
        pdfmetrics.registerFont(TTFont("DEMO_MSYH", str(msyh), subfontIndex=0))
        _FONT_REG = "DEMO_MSYH"
    else:
        pdfmetrics.registerFont(UnicodeCIDFont("STSong-Light"))
        _FONT_REG = "STSong-Light"

    if msyhbd.exists():
        pdfmetrics.registerFont(TTFont("DEMO_MSYH_B", str(msyhbd), subfontIndex=0))
        _FONT_BOLD = "DEMO_MSYH_B"
    else:
        _FONT_BOLD = _FONT_REG

    _FONTS_READY = True
    return _FONT_REG, _FONT_BOLD


def build_shudian_xml(
    invoice_number: str,
    issue_date: str,
    invoice_type_label: str,
    buyer_name: str,
    buyer_tax: str,
    seller_name: str,
    seller_tax: str,
    excl_tax: float,
    tax_amount: float,
    total_amount: float,
    items: List[Dict[str, object]],
    remark: str = "",
    encoding: str = "UTF-8",
    blue_invoice_number: str = "",
) -> bytes:
    """Build synthetic 2024-2026 China 数电票 XML bytes."""
    item_blocks: List[str] = []
    for it in items:
        item_blocks.append(
            f"""    <IssuItemInformation>
      <ItemName>{xml_escape(str(it["name"]))}</ItemName>
      <SpecMod>{xml_escape(str(it.get("spec", "")))}</SpecMod>
      <MeaUnits>{xml_escape(str(it.get("unit", "项")))}</MeaUnits>
      <Quantity>{xml_escape(str(it.get("qty", "1")))}</Quantity>
      <UnPrice>{xml_escape(str(it.get("price", f"{float(it['amount']):.2f}")))}</UnPrice>
      <Amount>{float(it["amount"]):.2f}</Amount>
      <TaxRate>{xml_escape(str(it.get("rate", "0.06")))}</TaxRate>
      <ComTaxAm>{float(it["tax"]):.2f}</ComTaxAm>
    </IssuItemInformation>"""
        )
    red_block = (
        f"      <BlueInvoiceNumber>{xml_escape(blue_invoice_number)}</BlueInvoiceNumber>\n"
        if blue_invoice_number
        else ""
    )
    xml_str = f"""<?xml version="1.0" encoding="{encoding}"?>
<EInvoice>
  <Header>
    <EIid>{xml_escape(invoice_number)}</EIid>
    <Version>0.3</Version>
    <InherentLabel>
      <GeneralOrSpecialVAT>
        <LabelCode>02</LabelCode>
        <LabelName>{xml_escape(invoice_type_label)}</LabelName>
      </GeneralOrSpecialVAT>
    </InherentLabel>
  </Header>
  <EInvoiceData>
    <SellerInformation>
      <SellerIdNum>{xml_escape(seller_tax)}</SellerIdNum>
      <SellerName>{xml_escape(seller_name)}</SellerName>
    </SellerInformation>
    <BuyerInformation>
      <BuyerIdNum>{xml_escape(buyer_tax)}</BuyerIdNum>
      <BuyerName>{xml_escape(buyer_name)}</BuyerName>
    </BuyerInformation>
    <BasicInformation>
      <TotalAmWithoutTax>{excl_tax:.2f}</TotalAmWithoutTax>
      <TotalTaxAm>{tax_amount:.2f}</TotalTaxAm>
      <TotalTax-includedAmount>{total_amount:.2f}</TotalTax-includedAmount>
{red_block}      <Drawer>开票员示例</Drawer>
      <RequestTime>{xml_escape(issue_date)} 10:15:00</RequestTime>
    </BasicInformation>
{chr(10).join(item_blocks)}
    <AdditionalInformation>
      <Remark>{xml_escape(remark)}</Remark>
    </AdditionalInformation>
  </EInvoiceData>
  <TaxSupervisionInfo>
    <InvoiceNumber>{xml_escape(invoice_number)}</InvoiceNumber>
    <IssueTime>{xml_escape(issue_date)}</IssueTime>
    <TaxBureauName>电子发票服务平台示例</TaxBureauName>
  </TaxSupervisionInfo>
</EInvoice>
"""
    return xml_str.encode(encoding)


def create_ofd_invoice(
    out_path: Path,
    invoice_number: str,
    issue_date: str,
    invoice_type: str,
    buyer_name: str,
    buyer_tax: str,
    seller_name: str,
    seller_tax: str,
    excl_tax: float,
    tax_amount: float,
    total_amount: float,
    items: List[Dict[str, object]],
    remark: str = "",
    include_attach_xml: bool = True,
    include_custom_datas: bool = True,
) -> None:
    """Build a synthetic GB/T 33190 OFD ZIP package."""
    ofd_xml = """<?xml version="1.0" encoding="UTF-8"?>
<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" DocType="OFD" Version="1.1">
  <ofd:DocBody>
    <ofd:DocInfo>
      <ofd:DocID>CN-EINVOICE-KIT-SYNTHETIC-OFD</ofd:DocID>
      <ofd:Creator>cn-einvoice-kit synthetic sample generator</ofd:Creator>
    </ofd:DocInfo>
    <ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot>
  </ofd:DocBody>
</ofd:OFD>
"""
    custom_datas_xml = ""
    if include_custom_datas:
        custom_datas_xml = f"""  <ofd:CustomDatas>
    <ofd:CustomData Name="发票类型">{xml_escape(invoice_type)}</ofd:CustomData>
    <ofd:CustomData Name="发票号码">{xml_escape(invoice_number)}</ofd:CustomData>
    <ofd:CustomData Name="开票日期">{xml_escape(issue_date)}</ofd:CustomData>
    <ofd:CustomData Name="购买方名称">{xml_escape(buyer_name)}</ofd:CustomData>
    <ofd:CustomData Name="购买方纳税人识别号">{xml_escape(buyer_tax)}</ofd:CustomData>
    <ofd:CustomData Name="销售方名称">{xml_escape(seller_name)}</ofd:CustomData>
    <ofd:CustomData Name="销售方纳税人识别号">{xml_escape(seller_tax)}</ofd:CustomData>
    <ofd:CustomData Name="合计金额">{excl_tax:.2f}</ofd:CustomData>
    <ofd:CustomData Name="合计税额">{tax_amount:.2f}</ofd:CustomData>
    <ofd:CustomData Name="价税合计">{total_amount:.2f}</ofd:CustomData>
    <ofd:CustomData Name="备注">{xml_escape(remark)}</ofd:CustomData>
  </ofd:CustomDatas>"""

    document_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:CommonData>
    <ofd:PageArea><ofd:PhysicalBox>0 0 210 140</ofd:PhysicalBox></ofd:PageArea>
  </ofd:CommonData>
{custom_datas_xml}
  <ofd:Pages>
    <ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/>
  </ofd:Pages>
</ofd:Document>
"""
    date_cn = f"{issue_date[:4]}年{issue_date[5:7]}月{issue_date[8:10]}日"
    text_objects: List[Tuple[float, float, str]] = [
        (70.0, 10.0, invoice_type),
        (140.0, 18.0, f"发票号码：{invoice_number}"),
        (140.0, 24.0, f"开票日期：{date_cn}"),
        (12.0, 36.0, f"购买方名称：{buyer_name}"),
        (12.0, 42.0, f"购买方纳税人识别号：{buyer_tax}"),
        (110.0, 36.0, f"销售方名称：{seller_name}"),
        (110.0, 42.0, f"销售方纳税人识别号：{seller_tax}"),
    ]
    y_cursor = 58.0
    for it in items:
        line = (
            f"{it['name']}  {it.get('unit', '项')}  {it.get('qty', '1')}  "
            f"{float(it['amount']):.2f}  {it.get('rate_str', '6%')}  {float(it['tax']):.2f}"
        )
        text_objects.append((12.0, y_cursor, line))
        y_cursor += 7.0

    def _fmt_rmb(v: float) -> str:
        return f"-¥{abs(v):.2f}" if v < 0 else f"¥{v:.2f}"

    text_objects.extend(
        [
            (12.0, 96.0, f"合 计  {_fmt_rmb(excl_tax)}  {_fmt_rmb(tax_amount)}"),
            (12.0, 106.0, f"价税合计（小写）{_fmt_rmb(total_amount)}"),
            (12.0, 118.0, f"备注：{remark}"),
        ]
    )

    obj_xml = "\n".join(
        f'      <ofd:TextObject ID="{100 + idx}" Boundary="{x:.1f} {y:.1f} 90 6" Font="1" Size="3.2">'
        f'<ofd:TextCode X="0" Y="3.2">{xml_escape(txt)}</ofd:TextCode></ofd:TextObject>'
        for idx, (x, y, txt) in enumerate(text_objects)
    )
    content_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">
  <ofd:Content>
    <ofd:Layer ID="1">
{obj_xml}
    </ofd:Layer>
  </ofd:Content>
</ofd:Page>
"""
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("OFD.xml", ofd_xml.encode("utf-8"))
        zf.writestr("Doc_0/Document.xml", document_xml.encode("utf-8"))
        zf.writestr("Doc_0/Pages/Page_0/Content.xml", content_xml.encode("utf-8"))
        if include_attach_xml:
            attach_bytes = build_shudian_xml(
                invoice_number=invoice_number,
                issue_date=issue_date,
                invoice_type_label=invoice_type,
                buyer_name=buyer_name,
                buyer_tax=buyer_tax,
                seller_name=seller_name,
                seller_tax=seller_tax,
                excl_tax=excl_tax,
                tax_amount=tax_amount,
                total_amount=total_amount,
                items=items,
                remark=remark,
            )
            zf.writestr("Doc_0/Attachs/original_invoice.xml", attach_bytes)


def create_pdf_invoice(
    out_path: Path,
    invoice_number: str,
    issue_date: str,
    invoice_type: str,
    buyer_name: str,
    buyer_tax: str,
    seller_name: str,
    seller_tax: str,
    excl_tax: float,
    tax_amount: float,
    total_amount: float,
    items: List[Dict[str, object]],
    invoice_code: str = "",
    remark: str = "",
    side_by_side: bool = True,
) -> None:
    """Render a synthetic Chinese e-Invoice text-layer PDF (210mm x 140mm)."""
    font_reg, font_bold = _setup_fonts()
    page_w, page_h = 210 * mm, 140 * mm
    c = rl_canvas.Canvas(str(out_path), pagesize=(page_w, page_h))

    crimson = colors.HexColor("#9F1239")
    slate = colors.HexColor("#0F172A")
    muted = colors.HexColor("#475569")

    def _fmt_rmb(v: float) -> str:
        return f"-¥{abs(v):.2f}" if v < 0 else f"¥{v:.2f}"

    c.setStrokeColor(crimson)
    c.setLineWidth(1.2)
    c.rect(10 * mm, 10 * mm, page_w - 20 * mm, page_h - 20 * mm)

    c.setFillColor(crimson)
    c.setFont(font_bold, 15)
    c.drawCentredString(page_w / 2.0, page_h - 19 * mm, invoice_type)
    c.setLineWidth(0.8)
    c.line(62 * mm, page_h - 21.5 * mm, page_w - 62 * mm, page_h - 21.5 * mm)
    c.line(62 * mm, page_h - 22.8 * mm, page_w - 62 * mm, page_h - 22.8 * mm)

    y_meta = page_h - 16 * mm
    c.setFillColor(slate)
    c.setFont(font_reg, 8.5)
    date_cn = f"{issue_date[:4]}年{issue_date[5:7]}月{issue_date[8:10]}日"
    if invoice_code:
        c.drawString(136 * mm, y_meta, f"发票代码：{invoice_code}")
        c.drawString(136 * mm, y_meta - 5 * mm, f"发票号码：{invoice_number}")
        c.drawString(136 * mm, y_meta - 10 * mm, f"开票日期：{date_cn}")
    else:
        c.drawString(136 * mm, y_meta - 2 * mm, f"发票号码：{invoice_number}")
        c.drawString(136 * mm, y_meta - 8 * mm, f"开票日期：{date_cn}")

    box_top = page_h - 30 * mm
    box_x = 12 * mm
    box_w = page_w - 24 * mm

    if side_by_side:
        box_h = 22 * mm
        c.setStrokeColor(crimson)
        c.setLineWidth(0.7)
        c.rect(box_x, box_top - box_h, box_w, box_h)
        c.line(box_x + box_w / 2.0, box_top, box_x + box_w / 2.0, box_top - box_h)

        c.setFont(font_bold, 8.5)
        c.setFillColor(crimson)
        c.drawString(box_x + 3 * mm, box_top - 6 * mm, "购买方信息")
        c.drawString(box_x + box_w / 2.0 + 3 * mm, box_top - 6 * mm, "销售方信息")

        c.setFont(font_reg, 8.5)
        c.setFillColor(slate)
        c.drawString(box_x + 3 * mm, box_top - 12.5 * mm, f"名称：{buyer_name}")
        c.drawString(box_x + box_w / 2.0 + 3 * mm, box_top - 12.5 * mm, f"名称：{seller_name}")
        c.drawString(box_x + 3 * mm, box_top - 18.5 * mm, f"统一社会信用代码/纳税人识别号：{buyer_tax}")
        c.drawString(box_x + box_w / 2.0 + 3 * mm, box_top - 18.5 * mm, f"统一社会信用代码/纳税人识别号：{seller_tax}")
        tbl_top = box_top - box_h
    else:
        box_h = 18 * mm
        c.setStrokeColor(crimson)
        c.setLineWidth(0.7)
        c.rect(box_x, box_top - box_h, box_w, box_h)
        c.setFont(font_bold, 8.5)
        c.setFillColor(crimson)
        c.drawString(box_x + 3 * mm, box_top - 6 * mm, "购买方")
        c.setFont(font_reg, 8.5)
        c.setFillColor(slate)
        c.drawString(box_x + 20 * mm, box_top - 6 * mm, f"名 称：{buyer_name}")
        c.drawString(box_x + 20 * mm, box_top - 13 * mm, f"纳税人识别号：{buyer_tax}")
        tbl_top = box_top - box_h

    tbl_h = 44 * mm if side_by_side else 36 * mm
    c.setStrokeColor(crimson)
    c.rect(box_x, tbl_top - tbl_h, box_w, tbl_h)

    c.setFont(font_bold, 8.0)
    c.setFillColor(crimson)
    c.drawString(box_x + 3 * mm, tbl_top - 5.5 * mm, "项目名称")
    c.drawString(box_x + 86 * mm, tbl_top - 5.5 * mm, "单位")
    c.drawString(box_x + 100 * mm, tbl_top - 5.5 * mm, "数量")
    c.drawRightString(box_x + 138 * mm, tbl_top - 5.5 * mm, "金额")
    c.drawRightString(box_x + 156 * mm, tbl_top - 5.5 * mm, "税率")
    c.drawRightString(box_x + box_w - 3 * mm, tbl_top - 5.5 * mm, "税额")
    c.line(box_x, tbl_top - 8 * mm, box_x + box_w, tbl_top - 8 * mm)

    c.setFont(font_reg, 8.3)
    c.setFillColor(slate)
    ry = tbl_top - 14 * mm
    for it in items:
        c.drawString(box_x + 3 * mm, ry, str(it["name"]))
        c.drawString(box_x + 86 * mm, ry, str(it.get("unit", "项")))
        c.drawString(box_x + 100 * mm, ry, str(it.get("qty", "1")))
        c.drawRightString(box_x + 138 * mm, ry, f"{float(it['amount']):.2f}")
        c.drawRightString(box_x + 156 * mm, ry, str(it.get("rate_str", "6%")))
        c.drawRightString(box_x + box_w - 3 * mm, ry, f"{float(it['tax']):.2f}")
        ry -= 7 * mm

    sum_y = tbl_top - tbl_h + 4 * mm
    c.setFont(font_bold, 8.5)
    c.drawString(box_x + 3 * mm, sum_y, "合 计")
    c.drawRightString(box_x + 138 * mm, sum_y, _fmt_rmb(excl_tax))
    c.drawRightString(box_x + box_w - 3 * mm, sum_y, _fmt_rmb(tax_amount))

    tot_h = 10 * mm
    tot_top = tbl_top - tbl_h
    c.setStrokeColor(crimson)
    c.rect(box_x, tot_top - tot_h, box_w, tot_h)
    c.setFont(font_bold, 9.0)
    c.setFillColor(crimson)
    c.drawString(box_x + 3 * mm, tot_top - 6.8 * mm, "价税合计（大写）")
    c.setFillColor(slate)
    c.drawString(box_x + 42 * mm, tot_top - 6.8 * mm, "详见小写金额")
    c.setFillColor(crimson)
    c.drawString(box_x + 125 * mm, tot_top - 6.8 * mm, "（小写）")
    c.setFillColor(slate)
    c.setFont(font_bold, 10.0)
    c.drawString(box_x + 144 * mm, tot_top - 6.8 * mm, _fmt_rmb(total_amount))

    rem_top = tot_top - tot_h
    if not side_by_side:
        s_h = 16 * mm
        c.setStrokeColor(crimson)
        c.rect(box_x, rem_top - s_h, box_w, s_h)
        c.setFont(font_bold, 8.5)
        c.setFillColor(crimson)
        c.drawString(box_x + 3 * mm, rem_top - 5.5 * mm, "销售方")
        c.setFont(font_reg, 8.5)
        c.setFillColor(slate)
        c.drawString(box_x + 20 * mm, rem_top - 5.5 * mm, f"名 称：{seller_name}")
        c.drawString(box_x + 20 * mm, rem_top - 12 * mm, f"纳税人识别号：{seller_tax}")
        rem_top -= s_h

    rem_h = max(12 * mm, rem_top - 12 * mm)
    c.setStrokeColor(crimson)
    c.rect(box_x, rem_top - rem_h, box_w, rem_h)
    c.setFont(font_reg, 8.0)
    c.setFillColor(muted)
    c.drawString(box_x + 3 * mm, rem_top - 6 * mm, f"备注：{remark or '无'}")

    c.showPage()
    c.save()


def create_non_invoice_contract_pdf(out_path: Path) -> None:
    """Create a synthetic non-invoice service contract PDF to test rejection."""
    font_reg, font_bold = _setup_fonts()
    page_w, page_h = 210 * mm, 297 * mm
    c = rl_canvas.Canvas(str(out_path), pagesize=(page_w, page_h))

    c.setFont(font_bold, 16)
    c.drawCentredString(page_w / 2.0, page_h - 30 * mm, "技术服务采购合同")

    c.setFont(font_reg, 10.5)
    lines = [
        "合同编号：HT-2026-DEMO-0088",
        "签订日期：2026年03月01日",
        f"甲方名称：{DEMO_BUYER_NAME}",
        "乙方名称：云端算力服务有限公司",
        "",
        "第一条 服务内容",
        "乙方向甲方提供年度基础设施运维与技术咨询服务。",
        "",
        "第二条 合同金额与付款方式",
        "本合同总金额（小写）：¥50,000.00",
        "合 计  ¥50,000.00",
        "乙方在收到甲方付款后 5 个工作日内向甲方开具增值税专用发票。",
        "",
        "（本文件为合成非发票合同测试样本，应被解析器拒绝，不纳入报销台账）",
    ]
    y = page_h - 50 * mm
    for ln in lines:
        c.drawString(22 * mm, y, ln)
        y -= 9 * mm

    c.showPage()
    c.save()


def generate_sample_dataset(output_dir: Path) -> List[Path]:
    """Generate 8 sanitized synthetic sample files covering all key formats & edge cases."""
    output_dir.mkdir(parents=True, exist_ok=True)
    created: List[Path] = []

    # 1. Standard UTF-8 20-digit 数电专票 XML
    p1 = output_dir / "01_shudian_cloud_vat.xml"
    p1.write_bytes(
        build_shudian_xml(
            invoice_number="26112000000100010001",
            issue_date="2026-03-02",
            invoice_type_label="电子发票（增值税专用发票）",
            buyer_name=DEMO_BUYER_NAME,
            buyer_tax=DEMO_BUYER_TAX_ID,
            seller_name="云端算力服务有限公司",
            seller_tax="91330106MA00TEST01",
            excl_tax=1000.00,
            tax_amount=60.00,
            total_amount=1060.00,
            items=[
                {"name": "*信息技术服务*云服务器月租", "unit": "月", "qty": "1", "price": "800.00", "amount": 800.00, "rate": "0.06", "tax": 48.00},
                {"name": "*信息技术服务*对象存储资源包", "unit": "份", "qty": "1", "price": "200.00", "amount": 200.00, "rate": "0.06", "tax": 12.00},
            ],
            remark="3月云资源账单（合成示例）",
            encoding="UTF-8",
        )
    )
    created.append(p1)

    # 2. GBK-encoded 20-digit 数电普票 XML
    p2 = output_dir / "02_shudian_express_gbk.xml"
    p2.write_bytes(
        build_shudian_xml(
            invoice_number="26442000000200020002",
            issue_date="2026-03-05",
            invoice_type_label="电子发票（普通发票）",
            buyer_name=DEMO_BUYER_NAME,
            buyer_tax=DEMO_BUYER_TAX_ID,
            seller_name="速达物流有限公司",
            seller_tax="91440300MA00TEST02",
            excl_tax=150.00,
            tax_amount=9.00,
            total_amount=159.00,
            items=[
                {"name": "*物流辅助服务*标准快递费", "unit": "票", "qty": "5", "price": "30.00", "amount": 150.00, "rate": "0.06", "tax": 9.00},
            ],
            remark="GBK编码数电票样本",
            encoding="GBK",
        )
    )
    created.append(p2)

    # 3. Red-ink credit note XML (-¥330.00)
    p3 = output_dir / "03_red_ink_credit_note.xml"
    p3.write_bytes(
        build_shudian_xml(
            invoice_number="26312000000300030003",
            issue_date="2026-03-08",
            invoice_type_label="电子发票（普通发票）",
            buyer_name=DEMO_BUYER_NAME,
            buyer_tax=DEMO_BUYER_TAX_ID,
            seller_name="云端算力服务有限公司",
            seller_tax="91330106MA00TEST01",
            excl_tax=-300.00,
            tax_amount=-30.00,
            total_amount=-330.00,
            items=[
                {"name": "*信息技术服务*云资源退订红字冲销", "unit": "项", "qty": "-1", "price": "300.00", "amount": -300.00, "rate": "0.10", "tax": -30.00},
            ],
            remark="对应蓝字发票红字冲销示例",
            encoding="UTF-8",
            blue_invoice_number="26112000000100010001",
        )
    )
    created.append(p3)

    # 4. GB/T 33190 OFD archive
    p4 = output_dir / "04_gbt33190_hotel.ofd"
    create_ofd_invoice(
        out_path=p4,
        invoice_number="26312000000400040004",
        issue_date="2026-03-10",
        invoice_type="电子发票（普通发票）",
        buyer_name=DEMO_BUYER_NAME,
        buyer_tax=DEMO_BUYER_TAX_ID,
        seller_name="星悦商旅酒店有限公司",
        seller_tax="91310115MA00TEST04",
        excl_tax=500.00,
        tax_amount=30.00,
        total_amount=530.00,
        items=[
            {"name": "*住宿服务*出差标准间住宿费", "unit": "间夜", "qty": "1", "amount": 500.00, "rate": "0.06", "rate_str": "6%", "tax": 30.00},
        ],
        remark="差旅住宿国标OFD样本",
        include_attach_xml=True,
        include_custom_datas=True,
    )
    created.append(p4)

    # 5. Text-layer 20-digit 数电专票 PDF
    p5 = output_dir / "05_shudian_hardware.pdf"
    create_pdf_invoice(
        out_path=p5,
        invoice_number="26112000000500050005",
        issue_date="2026-03-14",
        invoice_type="电子发票（增值税专用发票）",
        buyer_name=DEMO_BUYER_NAME,
        buyer_tax=DEMO_BUYER_TAX_ID,
        seller_name="明睿电子设备有限公司",
        seller_tax="91110302MA00TEST05",
        excl_tax=2500.00,
        tax_amount=325.00,
        total_amount=2825.00,
        items=[
            {"name": "*计算机配套产品*27英寸办公显示器", "unit": "台", "qty": "1", "amount": 2500.00, "rate_str": "13%", "tax": 325.00},
        ],
        remark="研发工位显示器采购",
        side_by_side=True,
    )
    created.append(p5)

    # 6. Cross-format duplicate PDF (same 20-digit invoice number as 01_shudian_cloud_vat.xml!)
    p6 = output_dir / "06_duplicate_cloud_vat.pdf"
    create_pdf_invoice(
        out_path=p6,
        invoice_number="26112000000100010001",
        issue_date="2026-03-02",
        invoice_type="电子发票（增值税专用发票）",
        buyer_name=DEMO_BUYER_NAME,
        buyer_tax=DEMO_BUYER_TAX_ID,
        seller_name="云端算力服务有限公司",
        seller_tax="91330106MA00TEST01",
        excl_tax=1000.00,
        tax_amount=60.00,
        total_amount=1060.00,
        items=[
            {"name": "*信息技术服务*云服务器月租", "unit": "月", "qty": "1", "amount": 800.00, "rate_str": "6%", "tax": 48.00},
            {"name": "*信息技术服务*对象存储资源包", "unit": "份", "qty": "1", "amount": 200.00, "rate_str": "6%", "tax": 12.00},
        ],
        remark="XML+PDF 跨格式重复报销测试样本",
        side_by_side=True,
    )
    created.append(p6)

    # 7. Math-mismatch PDF (200.00 + 26.00 = 226.00 != 256.00)
    p7 = output_dir / "07_math_mismatch_office.pdf"
    create_pdf_invoice(
        out_path=p7,
        invoice_number="26112000000700070007",
        issue_date="2026-03-18",
        invoice_type="电子发票（普通发票）",
        buyer_name=DEMO_BUYER_NAME,
        buyer_tax=DEMO_BUYER_TAX_ID,
        seller_name="晨曦办公用品有限公司",
        seller_tax="91110105MA00TEST07",
        excl_tax=200.00,
        tax_amount=26.00,
        total_amount=256.00,  # Intentional 30.00 discrepancy
        items=[
            {"name": "*办公用品*A4复印纸及中性笔套装", "unit": "批", "qty": "1", "amount": 200.00, "rate_str": "13%", "tax": 26.00},
        ],
        remark="勾稽异常测试（不含税+税额≠价税合计）",
        side_by_side=True,
    )
    created.append(p7)

    # 8. Non-invoice service contract PDF
    p8 = output_dir / "08_non_invoice_contract.pdf"
    create_non_invoice_contract_pdf(p8)
    created.append(p8)

    return created


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate 8 sanitized synthetic e-invoice samples.")
    parser.add_argument(
        "--out",
        type=Path,
        default=Path(__file__).resolve().parent / "sample_invoices",
        help="Output directory for generated sample files.",
    )
    args = parser.parse_args()
    files = generate_sample_dataset(args.out)
    print(f"Generated {len(files)} synthetic samples in {args.out.resolve()}:")
    for f in files:
        print(f"  - {f.name} ({f.stat().st_size:,} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
