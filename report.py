"""CSV / Excel report writers for scraped Book records."""
from __future__ import annotations

import csv
import statistics
from collections import Counter
from typing import Iterable, Sequence

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from scraper import Book

HEADERS = ["Title", "Price (GBP)", "Rating (1-5)", "In stock", "Product URL", "Source page"]
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY_FORMAT = '"£"#,##0.00'


def write_csv(books: Sequence[Book], path: str) -> None:
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(HEADERS)
        for b in books:
            writer.writerow([b.title, f"{b.price_gbp:.2f}", b.rating, "yes" if b.in_stock else "no", b.url, b.source_page])


def _style_header(ws, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"


def write_xlsx(books: Sequence[Book], path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Books"

    ws.append(HEADERS)
    for b in books:
        ws.append([b.title, b.price_gbp, b.rating, "yes" if b.in_stock else "no", b.url, b.source_page])

    n = len(books)
    last_row = n + 1
    _style_header(ws, len(HEADERS))
    ws.auto_filter.ref = f"A1:F{last_row}"

    for row in range(2, last_row + 1):
        ws.cell(row=row, column=2).number_format = MONEY_FORMAT
        ws.cell(row=row, column=3).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=4).alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=6).alignment = Alignment(horizontal="center")
        for col in range(1, len(HEADERS) + 1):
            ws.cell(row=row, column=col).border = BORDER
        ws.cell(row=row, column=5).font = Font(color="0563C1", underline="single", size=10)

    if n:
        ws.conditional_formatting.add(
            f"C2:C{last_row}",
            ColorScaleRule(start_type="num", start_value=1, start_color="F8CBAD",
                           mid_type="num", mid_value=3, mid_color="FFE699",
                           end_type="num", end_value=5, end_color="A9D08E"),
        )

    widths = {"A": 46, "B": 14, "C": 13, "D": 10, "E": 62, "F": 12}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # ----------------------------- Summary ------------------------------ #
    summary = wb.create_sheet("Summary")
    summary["A1"] = "Catalogue Scraping Report"
    summary["A1"].font = Font(bold=True, size=16, color="1F3864")
    summary["A2"] = f"Source: books.toscrape.com  ·  {n} products across {len({b.source_page for b in books})} page(s)"
    summary["A2"].font = Font(italic=True, color="595959", size=10)

    metrics = [
        ("Total products", f"=COUNTA(Books!A2:A{max(last_row, 2)})"),
        ("Catalogue value (GBP)", f"=SUM(Books!B2:B{max(last_row, 2)})"),
        ("Average price (GBP)", f"=IFERROR(AVERAGE(Books!B2:B{max(last_row, 2)}),0)"),
        ("In stock", f'=COUNTIF(Books!D2:D{max(last_row, 2)},"yes")'),
        ("5-star products", f"=COUNTIF(Books!C2:C{max(last_row, 2)},5)"),
    ]
    summary["A4"], summary["B4"] = "Metric", "Value"
    for c in ("A4", "B4"):
        summary[c].fill = HEADER_FILL
        summary[c].font = HEADER_FONT
        summary[c].border = BORDER
    for i, (label, formula) in enumerate(metrics, start=5):
        summary.cell(row=i, column=1, value=label).border = BORDER
        val = summary.cell(row=i, column=2, value=formula)
        val.border = BORDER
        val.font = Font(bold=True)
        if "GBP" in label:
            val.number_format = MONEY_FORMAT
        if label == "Total products":
            val.number_format = "0"
        if label in ("In stock", "5-star products"):
            val.number_format = "0"

    # Products per rating table (drives the chart)
    summary["D4"], summary["E4"] = "Rating", "Products"
    for c in ("D4", "E4"):
        summary[c].fill = HEADER_FILL
        summary[c].font = HEADER_FONT
        summary[c].border = BORDER
    for idx, rating in enumerate(range(1, 6), start=5):
        summary.cell(row=idx, column=4, value=rating).alignment = Alignment(horizontal="center")
        summary.cell(row=idx, column=4).border = BORDER
        cell = summary.cell(row=idx, column=5,
                            value=f"=COUNTIF(Books!C2:C{max(last_row, 2)},{rating})")
        cell.border = BORDER
        cell.alignment = Alignment(horizontal="center")

    chart = BarChart()
    chart.type = "col"
    chart.title = "Products by rating"
    chart.y_axis.title = "Products"
    chart.x_axis.title = "Rating (stars)"
    chart.legend = None
    data = Reference(summary, min_col=5, min_row=4, max_row=9)
    cats = Reference(summary, min_col=4, min_row=5, max_row=9)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 7.5
    chart.width = 12
    summary.add_chart(chart, "D12")

    # Top 5 most expensive (computed in Python for reliability)
    top = sorted(books, key=lambda b: b.price_gbp, reverse=True)[:5]
    summary["A12"] = "Top 5 most expensive"
    summary["A12"].font = Font(bold=True, size=12, color="1F3864")
    summary["A13"], summary["B13"] = "Title", "Price (GBP)"
    for c in ("A13", "B13"):
        summary[c].fill = HEADER_FILL
        summary[c].font = HEADER_FONT
        summary[c].border = BORDER
    for i, b in enumerate(top, start=14):
        summary.cell(row=i, column=1, value=b.title).border = BORDER
        p = summary.cell(row=i, column=2, value=b.price_gbp)
        p.number_format = MONEY_FORMAT
        p.border = BORDER

    summary.column_dimensions["A"].width = 34
    summary.column_dimensions["B"].width = 18
    summary.column_dimensions["C"].width = 4
    summary.column_dimensions["D"].width = 10
    summary.column_dimensions["E"].width = 12

    wb.save(path)


def summarize(books: Sequence[Book]) -> dict:
    prices = [b.price_gbp for b in books]
    return {
        "count": len(books),
        "in_stock": sum(1 for b in books if b.in_stock),
        "avg_price": statistics.mean(prices) if prices else 0.0,
        "min_price": min(prices) if prices else 0.0,
        "max_price": max(prices) if prices else 0.0,
        "total_value": sum(prices),
        "ratings": dict(sorted(Counter(b.rating for b in books).items())),
        "top": sorted(books, key=lambda b: b.price_gbp, reverse=True)[:3],
    }


def format_console_summary(books: Sequence[Book]) -> str:
    s = summarize(books)
    lines = [
        "",
        "=" * 62,
        f"  Scraped products : {s['count']}",
        f"  In stock         : {s['in_stock']}",
        f"  Average price    : GBP {s['avg_price']:.2f}",
        f"  Price range      : GBP {s['min_price']:.2f} – {s['max_price']:.2f}",
        f"  Catalogue value  : GBP {s['total_value']:.2f}",
        f"  Ratings          : " + ", ".join(f"{'★' * k}: {v}" for k, v in s["ratings"].items()),
        "  Top 3 by price:",
    ]
    for b in s["top"]:
        lines.append(f"    - {b.title} ({b.rating}★) — GBP {b.price_gbp:.2f}")
    lines.append("=" * 62)
    return "\n".join(lines)
