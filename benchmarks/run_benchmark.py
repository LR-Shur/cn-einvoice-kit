"""Reproducible 50-invoice mixed-format benchmark for cn-einvoice-kit."""

from __future__ import annotations

import platform
import sys
import tempfile
import time
from pathlib import Path
from typing import Dict, List

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from cn_einvoice_kit import audit_invoices, export_excel, parse_folder, parse_invoice  # noqa: E402
from examples.generate_samples import (  # noqa: E402
    DEMO_BUYER_NAME,
    DEMO_BUYER_TAX_ID,
    build_shudian_xml,
    create_ofd_invoice,
    create_pdf_invoice,
)


def build_benchmark_corpus(out_dir: Path, n_xml: int = 20, n_ofd: int = 15, n_pdf: int = 15) -> Dict[str, List[Path]]:
    out_dir.mkdir(parents=True, exist_ok=True)
    buckets: Dict[str, List[Path]] = {"XML": [], "OFD": [], "PDF": []}

    for i in range(n_xml):
        inv_no = f"26112000010000{i:06d}"
        excl = round(100.0 + i * 25.0, 2)
        tax = round(excl * 0.06, 2)
        tot = round(excl + tax, 2)
        p = out_dir / f"bench_xml_{i:02d}.xml"
        p.write_bytes(
            build_shudian_xml(
                invoice_number=inv_no,
                issue_date=f"2026-03-{(i % 28) + 1:02d}",
                invoice_type_label="电子发票（增值税专用发票）",
                buyer_name=DEMO_BUYER_NAME,
                buyer_tax=DEMO_BUYER_TAX_ID,
                seller_name=f"示例云服务商{i:02d}有限公司",
                seller_tax=f"91330106MA00XML{i:03d}",
                excl_tax=excl,
                tax_amount=tax,
                total_amount=tot,
                items=[{"name": "*信息技术服务*云资源月费", "amount": excl, "rate": "0.06", "tax": tax}],
                encoding="GBK" if i % 4 == 0 else "UTF-8",
            )
        )
        buckets["XML"].append(p)

    for i in range(n_ofd):
        inv_no = f"26312000020000{i:06d}"
        excl = round(200.0 + i * 30.0, 2)
        tax = round(excl * 0.06, 2)
        tot = round(excl + tax, 2)
        p = out_dir / f"bench_ofd_{i:02d}.ofd"
        # Mix all 3 OFD layers: Layer 1 (attach XML), Layer 2 (CustomDatas), Layer 3 (TextCode only)
        mode = i % 3
        create_ofd_invoice(
            out_path=p,
            invoice_number=inv_no,
            issue_date=f"2026-03-{(i % 28) + 1:02d}",
            invoice_type="电子发票（普通发票）",
            buyer_name=DEMO_BUYER_NAME,
            buyer_tax=DEMO_BUYER_TAX_ID,
            seller_name=f"示例商旅酒店{i:02d}有限公司",
            seller_tax=f"91310115MA00OFD{i:03d}",
            excl_tax=excl,
            tax_amount=tax,
            total_amount=tot,
            items=[{"name": "*住宿服务*出差住宿费", "amount": excl, "rate": "0.06", "rate_str": "6%", "tax": tax}],
            include_attach_xml=(mode == 0),
            include_custom_datas=(mode in (0, 1)),
        )
        buckets["OFD"].append(p)

    for i in range(n_pdf):
        inv_no = f"26442000030000{i:06d}"
        excl = round(300.0 + i * 50.0, 2)
        tax = round(excl * 0.13, 2)
        tot = round(excl + tax, 2)
        p = out_dir / f"bench_pdf_{i:02d}.pdf"
        create_pdf_invoice(
            out_path=p,
            invoice_number=inv_no,
            issue_date=f"2026-03-{(i % 28) + 1:02d}",
            invoice_type="电子发票（增值税专用发票）",
            buyer_name=DEMO_BUYER_NAME,
            buyer_tax=DEMO_BUYER_TAX_ID,
            seller_name=f"示例设备供应{i:02d}有限公司",
            seller_tax=f"91440300MA00PDF{i:03d}",
            excl_tax=excl,
            tax_amount=tax,
            total_amount=tot,
            items=[{"name": "*电子设备*办公外设", "amount": excl, "rate_str": "13%", "tax": tax}],
            side_by_side=(i % 2 == 0),
        )
        buckets["PDF"].append(p)

    return buckets


def run_benchmark(runs: int = 3) -> None:
    print(f"Environment: Python {platform.python_version()} | {platform.system()} {platform.release()} | {platform.machine()}")
    with tempfile.TemporaryDirectory(prefix="cn_einvoice_bench_") as tmp_str:
        tmp = Path(tmp_str)
        corpus_dir = tmp / "corpus_50"
        buckets = build_benchmark_corpus(corpus_dir, n_xml=20, n_ofd=15, n_pdf=15)

        # Warm-up 1 file per format to avoid one-time import/font cache skew
        for fmt in ("XML", "OFD", "PDF"):
            _ = parse_invoice(buckets[fmt][0])

        # Per-format timing (median of `runs`)
        fmt_stats = {}
        for fmt in ("XML", "OFD", "PDF"):
            files = buckets[fmt]
            times_ms: List[float] = []
            for _ in range(runs):
                t0 = time.perf_counter()
                recs = [parse_invoice(f) for f in files]
                elapsed_ms = (time.perf_counter() - t0) * 1000.0
                assert all(r.status == "OK" for r in recs)
                times_ms.append(elapsed_ms)
            med_ms = sorted(times_ms)[runs // 2]
            fmt_stats[fmt] = (len(files), med_ms, med_ms / len(files), len(files) / (med_ms / 1000.0))

        # Full end-to-end 50-invoice parse + audit + Excel export timing (median of `runs`)
        e2e_parse_audit_ms: List[float] = []
        e2e_excel_ms: List[float] = []
        for idx in range(runs):
            t0 = time.perf_counter()
            recs = parse_folder(corpus_dir)
            summary = audit_invoices(recs, expected_buyer=DEMO_BUYER_NAME)
            t1 = time.perf_counter()
            export_excel(recs, tmp / f"out_{idx}.xlsx", summary=summary)
            t2 = time.perf_counter()
            assert summary.total_files == 50 and summary.ok_count == 50
            e2e_parse_audit_ms.append((t1 - t0) * 1000.0)
            e2e_excel_ms.append((t2 - t1) * 1000.0)

        med_pa = sorted(e2e_parse_audit_ms)[runs // 2]
        med_xl = sorted(e2e_excel_ms)[runs // 2]
        med_total = med_pa + med_xl

        print("\nPer-Format Parse Benchmark (median of 3 runs):")
        print(f"  {'Format':<8} {'Files':>5} {'Total (ms)':>12} {'Avg (ms/inv)':>14} {'Throughput':>14}")
        print("  " + "-" * 57)
        for fmt in ("XML", "OFD", "PDF"):
            n, tot_ms, avg_ms, tput = fmt_stats[fmt]
            print(f"  {fmt:<8} {n:>5} {tot_ms:>12.1f} {avg_ms:>14.2f} {tput:>11.1f} /s")

        print("\n50-Invoice Mixed End-to-End Benchmark (20 XML + 15 OFD + 15 PDF):")
        print(f"  Parse + Audit (50 files) : {med_pa:.1f} ms ({med_pa / 50:.2f} ms/invoice, {50 / (med_pa / 1000.0):.1f} invoices/s)")
        print(f"  2-Sheet Excel Export     : {med_xl:.1f} ms")
        print(f"  Total End-to-End         : {med_total:.1f} ms ({med_total / 1000.0:.2f} s)")


if __name__ == "__main__":
    run_benchmark()
