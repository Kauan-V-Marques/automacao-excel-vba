"""Command line interface.

python -m excel_report build --out samples/vendas_h1_2026.xlsx
python -m excel_report consolidate samples/vendas_h1_2026.xlsx --out output/report.xlsx
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from openpyxl import load_workbook

from .consolidate import ConsolidationResult, Summary, consolidate, read_workbook, summarize
from .synthetic import generate_sales
from .workbook_builder import build_workbook, write_output_sheets


def format_summary(result: ConsolidationResult, summary: Summary) -> str:
    lines = [
        f"Rows read: {result.rows_read} | consolidated: {len(result.records)} | "
        f"errors: {result.error_count} | warnings: {result.warning_count}",
        "",
        "Region".ljust(12) + "".join(m.rjust(12) for m in summary.months) + "Total".rjust(14),
    ]
    for region in summary.regions:
        cells = "".join(f"{summary.matrix[region][m]:12,.2f}" for m in summary.months)
        lines.append(region.ljust(12) + cells + f"{summary.region_total(region):14,.2f}")
    totals = "".join(f"{summary.month_total(m):12,.2f}" for m in summary.months)
    lines.append("Total".ljust(12) + totals + f"{summary.grand_total:14,.2f}")
    lines += ["", f"Average ticket: {summary.average_ticket:,.2f}", "Top products:"]
    lines += [f"  {p:<26}{v:12,.2f}" for p, v in summary.top_products]
    return "\n".join(lines)


def cmd_build(args: argparse.Namespace) -> int:
    data = generate_sales(seed=args.seed)
    result, summary = build_workbook(data, args.out)
    print(f"Workbook written to {args.out}")
    print(format_summary(result, summary))
    return 0


def cmd_consolidate(args: argparse.Namespace) -> int:
    sheets, config = read_workbook(args.workbook)
    result = consolidate(sheets, config)
    summary = summarize(result.records, list(sheets), config.valid_regions)
    if args.out:
        wb = load_workbook(args.workbook)
        write_output_sheets(wb, result, summary)
        Path(args.out).parent.mkdir(parents=True, exist_ok=True)
        wb.save(args.out)
        print(f"Report written to {args.out}")
    print(format_summary(result, summary))
    if args.issues:
        print("\nIssues:")
        for i in result.issues:
            print(
                f"  [{i.severity}] {i.sheet}!{i.row} {i.invoice_id or '-'} {i.field}: {i.message}"
            )
    return 1 if args.strict and result.error_count else 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="excel-report", description=__doc__.splitlines()[0])
    sub = parser.add_subparsers(dest="command", required=True)

    b = sub.add_parser("build", help="generate the sample workbook with synthetic data")
    b.add_argument("--out", type=Path, default=Path("samples/vendas_h1_2026.xlsx"))
    b.add_argument("--seed", type=int, default=42)
    b.set_defaults(func=cmd_build)

    c = sub.add_parser("consolidate", help="run the Python port of the VBA routine")
    c.add_argument("workbook", type=Path)
    c.add_argument("--out", type=Path, help="write a copy with the output sheets")
    c.add_argument("--issues", action="store_true", help="list every validation issue")
    c.add_argument("--strict", action="store_true", help="exit 1 when errors are found")
    c.set_defaults(func=cmd_consolidate)
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
