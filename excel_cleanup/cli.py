"""Command line:  python -m excel_cleanup --input DIR --output DIR [options]"""
from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

from .pipeline import Config, load_aliases, load_products, run
from .report_pdf import write_pdf
from .report_xlsx import write_workbook


def build_parser():
    p = argparse.ArgumentParser(prog="python -m excel_cleanup",
                                description="Tidy messy sales CSV/Excel files into one table + xlsx/PDF report.")
    p.add_argument("--input", "-i", required=True, type=Path, help="folder with the CSV / xlsx files")
    p.add_argument("--output", "-o", default=Path("out"), type=Path, help="output folder (default: out)")
    p.add_argument("--products", type=Path, help="product master CSV (code,name): unknown codes go to review")
    p.add_argument("--aliases", type=Path, help="JSON with store name variants: {\"stores\": {\"variant\": \"name\"}}")
    p.add_argument("--default-year", type=int, help="year for dates written without one (12月1日). Without it such rows go to review")
    p.add_argument("--code-width", type=int, default=5, help="digits of a product code (default 5)")
    p.add_argument("--keep-duplicates", action="store_true", help="do not remove exact duplicate rows")
    p.add_argument("--title", default="売上集計レポート", help="title of the report")
    p.add_argument("--note", default="", help="footer note of the PDF (e.g. 'All data is fictional')")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if not args.input.is_dir():
        print(f"input folder not found: {args.input}", file=sys.stderr)
        return 2
    cfg = Config(default_year=args.default_year, code_width=args.code_width,
                 keep_duplicates=args.keep_duplicates,
                 products=load_products(args.products) if args.products else {},
                 store_aliases=load_aliases(args.aliases) if args.aliases else {})
    result = run(args.input, cfg)
    if not result.clean:
        # nothing usable: say so clearly and do not write empty reports
        print(f"warning: no readable rows were found in {args.input} "
              f"({len(result.files)} file(s), {len(result.review)} row(s) need review). Nothing written.",
              file=sys.stderr)
        for f in result.files:
            print(f"  {f['file']}: {f['encoding']}", file=sys.stderr)
        return 1

    out = args.output
    out.mkdir(parents=True, exist_ok=True)
    xlsx = write_workbook(result, out / "sales_clean.xlsx", title=args.title)
    pdf = write_pdf(result, out / "sales_report.pdf", title=args.title, note=args.note)
    csv_path = out / "sales_clean.csv"
    with open(csv_path, "w", encoding="utf-8-sig", newline="") as f:  # BOM: opens correctly in Excel
        w = csv.writer(f)
        w.writerow(["日付", "店舗", "担当者", "商品コード", "商品名", "数量", "単価", "金額"])
        for r in result.clean:
            w.writerow([r["date"].isoformat(), r["store"], r["person"], r["code"], r["name"], r["qty"], r["price"], r["amount"]])

    print(f"files: {len(result.files)}  clean: {len(result.clean)}  review: {len(result.review)}  removed: {len(result.removed)}")
    for f in result.files:
        print(f"  {f['file']:<28} {f['encoding']:<18} clean={f['clean']:<3} review={f['review']:<3} removed={f['removed']}")
    for p in (xlsx, pdf, csv_path):
        if p:
            print("wrote", p)
    return 0
