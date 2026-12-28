# cn-einvoice-kit

[English Documentation](README_EN.md)

离线解析、查重审计与台账导出工具包，面向中国电子发票（数电票 XML / 国标 GB/T 33190 OFD / 文本层 PDF）。纯 Python CLI 与库，MIT 协议开源，**零联网请求、零数据上传**。

## 解决什么问题

每到月底或年底集中报销，财务和研发同学常会收到一个塞满杂乱文件的目录：同一张发票既有 `.xml` 原件又附带 `.pdf` 渲染件、部分老税控系统导出的 XML 实际为 GBK 编码、退票冲销产生 `-¥330.00` 红字负票、目录里混入采购合同或 0 字节损坏文件，甚至出现价税勾稽对不上的异常票据。

大多数企业内控不允许把包含税号与采购明细的发票上传到在线 SaaS 接口。`cn-einvoice-kit` 提供一个纯本地、可脚本化、可嵌入 CI/报销流水线的底层解析与审计核心：

- 统一解析 **XML**（2024–2026 数电票 + 传统税控 XML）、**OFD**（GB/T 33190 三层解析）与 **PDF**（文本层数电票与传统票）。
- 跨格式防重复报销：自动拦截同一发票号码在不同格式（如 XML + PDF）间的重复提交，以及改名后的 SHA-256 完全副本。
- 财务基础勾稽校验：`不含税金额 + 税额 == 价税合计`（容差 `0.02` 元），支持红字负数发票与购买方抬头一致性核验。
- 一键导出带真实 `=SUM()` / `=SUMIF()` 公式与异常高亮的双表 Excel、UTF-8-BOM CSV 和结构化 JSON。

## 安装

要求 Python `>= 3.10`。核心依赖仅 3 个纯解析/导出库：`lxml`、`pdfplumber`、`openpyxl`。

```bash
# 从源码安装（本地开发/克隆仓库后）
pip install -e .

# 可选：安装 PyMuPDF 作为复杂排版 PDF 的第二解析引擎
pip install -e ".[pymupdf]"
```

## 命令行快速开始

解析目录中的所有混合票据，核验购买方抬头，并导出带公式的双表 Excel：

```bash
cn-einvoice parse examples/sample_invoices \
  --buyer "示例科技有限公司" \
  --excel ledger.xlsx \
  --csv ledger.csv \
  --json ledger.json
```

自动化脚本或审批流水线可追加 `--strict` 参数——只要存在重复发票、勾稽异常、抬头不符或解析失败，进程即返回非零退出码 `2`：

```bash
cn-einvoice parse ./reimbursement_202603 --buyer "示例科技有限公司" --strict
```

### 真实终端输出示例

运行 `cn-einvoice parse examples/sample_invoices --buyer "示例科技有限公司"` 的实际输出（仓库自带 8 份脱敏合成测试票据）：

![cn-einvoice-kit 终端实测输出](docs/cli_demo.png)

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

## Python API 示例

```python
from cn_einvoice_kit import audit_invoices, export_excel, export_json, parse_folder

records = parse_folder("examples/sample_invoices")
summary = audit_invoices(records, expected_buyer="示例科技有限公司")

export_excel(records, "reimbursement_ledger.xlsx", summary=summary)
export_json(records, "reimbursement_audit.json", summary=summary)

print(f"扫描 {summary.total_files} 份，拦截重复 {summary.duplicate_count} 份")
print(f"去重可报销合计: CNY {summary.dedup_total:,.2f}")
```

单文件解析同样不抛出未捕获异常（损坏文件会写入 `record.parse_error` 并将 `record.status` 标记为 `"PARSE_ERROR"`）：

```python
from cn_einvoice_kit import parse_invoice

rec = parse_invoice("examples/sample_invoices/03_red_ink_credit_note.xml")
print(rec.invoice_number, rec.total_amount, rec.is_red_invoice)
# 26312000000300030003 -330.0 True
```

## 实测性能基准

使用仓库内 [benchmarks/run_benchmark.py](benchmarks/run_benchmark.py) 在 50 份合成混合票据（20 XML + 15 OFD 覆盖全部三层结构 + 15 PDF 覆盖左右/上下两种版式）上连续运行 3 次取中位数。测试环境：Windows 10 / Python 3.11.7 / AMD Ryzen 7 5800X3D（单线程）。

| 测试项 | 样本量 | 总耗时 | 单张均值 | 吞吐率 |
| --- | ---: | ---: | ---: | ---: |
| XML 解析（UTF-8 + GBK 混合） | 20 份 | 48.0 ms | 2.40 ms | 417.1 张/秒 |
| OFD 解析（三层结构混合） | 15 份 | 53.1 ms | 3.54 ms | 282.4 张/秒 |
| PDF 解析（文本层版式） | 15 份 | 441.7 ms | 29.45 ms | 34.0 张/秒 |
| **50 份混合端到端解析 + 查重审计** | **50 份** | **567.4 ms** | **11.35 ms** | **88.1 张/秒** |
| 双表 Excel 导出（含 `=SUM`/`=SUMIF` 公式与样式） | 50 份 | 90.2 ms | — | — |
| **端到端总计（解析 + 审计 + Excel 导出）** | **50 份** | **657.7 ms** | **13.15 ms** | **76.0 张/秒** |

本地复现基准测试：

```bash
python benchmarks/run_benchmark.py
```

## 格式与边界情况支持矩阵

| 能力维度 | 支持细节 |
| --- | --- |
| 数电票 / 传统 XML | 兼容 2024–2026 数电票标签与传统税控命名空间标签（`FpHM`/`GmfMc`/`Jshj` 等）；自动回退 UTF-8 / UTF-8-BOM / GB18030 / GBK / UTF-16；禁用外部实体（防 XXE） |
| 国标 GB/T 33190 OFD | 三层递进解析：① `Attachs/*.xml` 原始发票附件 → ② `Document.xml` `<CustomDatas>` → ③ `Pages/Page_*/Content.xml` 按坐标行聚类的 `<TextCode>` |
| 文本层 PDF | 主引擎 `pdfplumber`，可选 `pymupdf` 兜底；兼容左右并列数电票与上下分布传统电子票；加密 PDF 给出明确解密提示 |
| 红字冲销发票 | 完整保留 `-¥330.00`、`¥-330.00`、`-330.00` 负号，自动标记 `is_red_invoice=True`，负数勾稽校验正常通过 |
| 跨格式查重与防篡改 | 20 位数电票按号码全局查重、8 位传统票按「代码+号码」查重（跨 XML/OFD/PDF 生效）；改名副本按 SHA-256 拦截；价税勾稽容差 `0.02` 元 |
| 健壮性与抗干扰 | 自动拒绝非发票合同 PDF；0 字节文件与损坏压缩包/XML 优雅降级为 `PARSE_ERROR`，不污染查重哈希池；`个人` 抬头单税号正确归属销售方 |
| 导出格式 | 双表 `.xlsx`（20 位票号强制文本格式 `@` 防科学计数法、异常行浅红高亮、`=SUM`/`=SUMIF` 实时公式）、UTF-8-BOM `.csv`、结构化 `.json` |

> 说明：本工具专注于标准电子发票的结构化文本解析，**不包含**纯扫描图片 PDF 的 OCR 识别，也**不连接**税务局在线查验接口。

## 测试与开源协议

```bash
pytest -v
```

本项目基于 [MIT License](LICENSE) 开源（Copyright © 2026 XiaoShu Studio）。仓库内 `examples/sample_invoices/` 下的全部示例文件均由 [examples/generate_samples.py](examples/generate_samples.py) 合成，不含任何真实企业或个人隐私信息。

---

## 面向非技术人员的 Windows 离线桌面端

`cn-einvoice-kit` 面向开发者与自动化脚本场景（MIT 开源）。如果你的财务或行政同事不熟悉 Python 命令行，除了发票解析查重和台账导出外，还需要**可视化拖拽操作、可撤销批量重命名、以及 A4 二合一/四合一省纸裁剪线拼版打印**，我们也基于同一套离线解析核心维护了独立 Windows 64 位桌面端 **BillCraft Studio（票据工坊）**：

- 浏览器零上传在线体检体验（纯前端离线解析）：https://lr-shur.github.io/tools/invoice-xml-check.html
- Windows 桌面端主页与免费体验版：https://lr-shur.github.io/studio/
- 配套 AI Agent MCP Server（`cn-einvoice-mcp`）：https://github.com/LR-Shur/cn-einvoice-mcp
