# cn-einvoice-kit

[中文文档](README.md)

Offline parser, financial auditor, and ledger exporter for China e-Invoices (2024–2026 digital `数电票` XML, GB/T 33190 OFD, and text-layer PDF). Pure Python CLI and library under the MIT License — **100% local, zero network calls, zero telemetry**.

## What It Solves

Monthly and year-end reimbursement folders in China typically mix `.xml` originals, `.ofd` national-standard archives, and `.pdf` renderings from dozens of vendors. Common real-world headaches include:

- The same invoice submitted twice in two different formats (`.xml` + `.pdf`) or renamed as a duplicate copy.
- Legacy tax-control XML files encoded in GBK/GB18030 or declaring mismatched encodings.
- Red-ink credit notes (`-¥330.00` / `¥-330.00`) losing their minus sign in naive regex parsers.
- Non-invoice PDFs (such as procurement contracts) or 0-byte/corrupt files mixed into the reimbursement archive.
- Strict corporate compliance policies prohibiting uploading invoice PDFs/XMLs to cloud APIs.

`cn-einvoice-kit` parses all three formats locally, audits cross-format duplicates, SHA-256 clones, trial balance math (`|excl_tax + tax - total| <= 0.02`), and buyer title consistency, then exports styled Excel workbooks (with live `=SUM()` and `=SUMIF()` formulas), UTF-8-BOM CSV, or JSON.

## Installation

Requires Python `>= 3.10`. Core dependencies: `lxml`, `pdfplumber`, `openpyxl`.

```bash
# Install from source
pip install -e .

# Optional: add PyMuPDF as a secondary PDF text extraction engine
pip install -e ".[pymupdf]"
```

## CLI Usage

Parse a folder of mixed XML / OFD / PDF invoices, audit buyer titles, and export ledgers:

```bash
cn-einvoice parse examples/sample_invoices \
  --buyer "示例科技有限公司" \
  --excel ledger.xlsx \
  --csv ledger.csv \
  --json ledger.json
```

Use `--strict` in CI or reimbursement approval pipelines to exit with code `2` whenever any duplicate, math mismatch, buyer mismatch, or parse error is found:

```bash
cn-einvoice parse ./reimbursement_202603 --buyer "示例科技有限公司" --strict
```

### Real Captured Terminal Output

Output from `cn-einvoice parse examples/sample_invoices --buyer "示例科技有限公司"` on the 8 synthetic sample files included in this repository:

![cn-einvoice-kit CLI demo output](docs/cli_demo.png)

```text
  #  Status     Fmt   Date        Invoice Number        Seller                   Total (CNY)  File
---  ---------  ----  ----------  --------------------  ----------------------  ------------  ----------------------------
  1  OK         XML   2026-03-02  26112000000100010001  云端算力服务有限公司        1,060.00  01_shudian_cloud_vat.xml
  2  OK         XML   2026-03-05  26442000000200020002  速达物流有限公司              159.00  02_shudian_express_gbk.xml
  3  OK(RED)    XML   2026-03-08  26312000000300030003  云端算力服务有限公司         -330.00  03_red_ink_credit_note.xml
  4  OK         OFD   2026-03-10  26312000000400040004  星悦商旅酒店有限公司          530.00  04_gbt33190_hotel.ofd
  5  OK         PDF   2026-03-14  26112000000500050005  明睿电子设备有限公司        2,825.00  05_shudian_hardware.pdf
  6  DUP        PDF   2026-03-02  26112000000100010001  云端算力服务有限公司        1,060.00  06_duplicate_cloud_vat.pdf
  7  MATH_ERR   PDF   2026-03-18  26112000000700070007  晨曦办公用品有限公司          256.00  07_math_mismatch_office.pdf
  8  PARSE_ERR  PDF   -           -                     -                                  -  08_non_invoice_contract.pdf

Audit Summary
-------------
  Files scanned      : 8 (OFD=1, PDF=4, XML=3)
  Passed (OK)        : 5 (red-ink credit notes: 1)
  Anomalies          : 3 (duplicate=1, math=1, buyer=0, parse_err=1)
  Gross total        : CNY 5,560.00 (excl_tax=5,050.00, tax=480.00)
  Deduplicated total : CNY 4,500.00 (blocked duplicate=1,060.00)

Audit Warnings
--------------
  [DUPLICATE] 06_duplicate_cloud_vat.pdf: 发票号码与 01_shudian_cloud_vat.xml 重复（跨格式查重拦截）
  [MATH_MISMATCH] 07_math_mismatch_office.pdf: 勾稽校验异常：不含税金额(200.00) + 税额(26.00) = 226.00 != 价税合计(256.00)
  [PARSE_ERROR] 08_non_invoice_contract.pdf: PDF 文本中未识别到中国电子发票标准字段（可能为合同、收据或非发票文件）
```

## Python API

```python
from cn_einvoice_kit import audit_invoices, export_excel, export_json, parse_folder

records = parse_folder("examples/sample_invoices")
summary = audit_invoices(records, expected_buyer="示例科技有限公司")

export_excel(records, "reimbursement_ledger.xlsx", summary=summary)
export_json(records, "reimbursement_audit.json", summary=summary)

print(f"Scanned {summary.total_files} files, blocked {summary.duplicate_count} duplicates")
print(f"Deduplicated reimbursable total: CNY {summary.dedup_total:,.2f}")
```

## Verified Benchmark

Measured with [benchmarks/run_benchmark.py](benchmarks/run_benchmark.py) across 50 synthetic mixed-format invoices (20 XML + 15 OFD covering all 3 OFD layers + 15 PDF covering side-by-side and legacy layouts), median of 3 runs on Windows 10 / Python 3.11.7 / AMD Ryzen 7 5800X3D (single-threaded):

| Workload | Files | Total Time | Avg / Invoice | Throughput |
| --- | ---: | ---: | ---: | ---: |
| XML Parse (UTF-8 + GBK) | 20 | 48.0 ms | 2.40 ms | 417.1 inv/s |
| OFD Parse (3-layer mix) | 15 | 53.1 ms | 3.54 ms | 282.4 inv/s |
| PDF Parse (text-layer) | 15 | 441.7 ms | 29.45 ms | 34.0 inv/s |
| **50-Invoice Mixed Parse + Audit** | **50** | **567.4 ms** | **11.35 ms** | **88.1 inv/s** |
| 2-Sheet Styled Excel Export (`=SUM` / `=SUMIF`) | 50 | 90.2 ms | — | — |
| **Total End-to-End (Parse + Audit + Excel)** | **50** | **657.7 ms** | **13.15 ms** | **76.0 inv/s** |

Reproduce locally:

```bash
python benchmarks/run_benchmark.py
```

## Format & Edge-Case Coverage

| Area | Supported Behavior |
| --- | --- |
| XML (数电票 & Legacy) | Supports 2024–2026 digital e-invoice tags and namespaced legacy tax-control tags; automatic UTF-8 / UTF-8-BOM / GB18030 / GBK / UTF-16 fallback; XXE disabled (`resolve_entities=False, no_network=True`) |
| GB/T 33190 OFD | 3-layer extraction: (1) embedded `Attachs/*.xml` -> (2) `Document.xml` `<CustomDatas>` -> (3) coordinate-sorted `<TextCode>` from `Pages/Page_*/Content.xml` |
| Text-Layer PDF | Primary `pdfplumber` extractor with optional `pymupdf` fallback; handles both side-by-side digital layouts and top-bottom legacy layouts; clear password hint on encrypted PDFs |
| Red-Ink Credit Notes | Preserves negative signs (`-¥330.00`, `¥-330.00`, `-330.00`), flags `is_red_invoice=True`, passes negative trial-balance checks |
| Cross-Format Audit | Deduplicates 20-digit digital numbers and `code:number` legacy pairs across XML/OFD/PDF; detects renamed byte-identical clones via SHA-256; trial balance check (`<= 0.02`); buyer title check |
| Defensive Parsing | Rejects non-invoice contracts/documents; guards 0-byte and corrupt archives/XMLs cleanly as `PARSE_ERROR` without polluting duplicate hashes; assigns single tax ID to seller when buyer is `个人` |
| Exporters | 2-sheet `.xlsx` (text-formatted 20-digit invoice IDs, rose anomaly highlighting, live `=SUM`/`=SUMIF` formulas), UTF-8-BOM `.csv`, structured `.json` |

> Non-goals: `cn-einvoice-kit` intentionally excludes OCR for image-only scanned PDFs and does not call external tax-bureau verification APIs.

## Testing & License

```bash
pytest -v
```

Licensed under the [MIT License](LICENSE) (Copyright © 2026 XiaoShu Studio). All sample files under `examples/sample_invoices/` are synthetically generated via [examples/generate_samples.py](examples/generate_samples.py) and contain zero real company or personal data.

---

## Offline Windows Desktop App for Non-Technical Staff

`cn-einvoice-kit` is an MIT-licensed Python CLI and library built for developers and automated workflows. For finance or admin teammates who do not use Python and also need a drag-and-drop UI with **undoable batch file renaming and A4 2-up/4-up cut-line imposition printing**, we maintain a standalone offline Win64 desktop app built on the same parsing core — **BillCraft Studio (票据工坊)**:

- Zero-upload browser checker (pure client-side): https://lr-shur.github.io/tools/invoice-xml-check.html
- Windows desktop homepage & free trial: https://lr-shur.github.io/studio/
- Companion MCP Server (`cn-einvoice-mcp`): https://github.com/LR-Shur/cn-einvoice-mcp
