"""CLI: scrape a catalogue and produce CSV + formatted Excel report.

Examples:
    python main.py --pages 3
    python main.py --pages 5 --out-dir sample_output --prefix books
"""
import argparse
import os
import sys

from report import format_console_summary, write_csv, write_xlsx
from scraper import ScraperError, scrape_catalog


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description="Scrape books.toscrape.com into CSV and an Excel report.")
    p.add_argument("--pages", type=int, default=5, help="maximum number of catalogue pages to scrape (20 items each)")
    p.add_argument("--delay", type=float, default=0.3, help="polite delay between page requests, seconds")
    p.add_argument("--out-dir", default="sample_output", help="folder for output files")
    p.add_argument("--prefix", default="books", help="output filename prefix")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if args.pages < 1:
        print("--pages must be >= 1", file=sys.stderr)
        return 2

    try:
        books = scrape_catalog(max_pages=args.pages, delay=args.delay, progress=lambda m: print("•", m))
    except ScraperError as exc:
        print(f"Scraping failed: {exc}", file=sys.stderr)
        return 1

    os.makedirs(args.out_dir, exist_ok=True)
    csv_path = os.path.join(args.out_dir, f"{args.prefix}.csv")
    xlsx_path = os.path.join(args.out_dir, f"{args.prefix}_report.xlsx")
    write_csv(books, csv_path)
    write_xlsx(books, xlsx_path)

    print(format_console_summary(books))
    print(f"\nSaved: {csv_path}")
    print(f"Saved: {xlsx_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
