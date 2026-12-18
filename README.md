# Catalogue Scraper → Excel Report (Python)

Scrapes a paginated online catalogue and produces two deliverables: a clean **CSV** and a formatted **Excel report** with a summary sheet, key metrics, conditional formatting and a chart.

Demo target: [books.toscrape.com](https://books.toscrape.com) — a public sandbox created specifically for scraping practice.

![Python](https://img.shields.io/badge/Python-3.10%2B-blue) ![Tests](https://img.shields.io/badge/tests-11%20passing-success)

---

## What it does

- **Paginated scraping** — follows the "next" link, respects a `--pages` limit and a polite delay between requests.
- **Real-world robustness** — retries transient network errors with exponential backoff; a single bad page never crashes the run silently; deduplicates products by URL.
- **Structured data** — title, price, rating (1–5), stock status, product URL and source page for every item.
- **Excel report** — a formatted `Books` sheet (frozen header, autofilter, currency format, color scale on ratings) plus a `Summary` sheet with formula-driven metrics, a **bar chart** of products by rating and a **Top 5 most expensive** table.
- **CSV export** — UTF-8 with BOM so Excel opens it correctly in any locale.
- **CLI** — `python main.py --pages 3`.
- **Tested offline** — 11 unit tests run against saved HTML fixtures and a fake HTTP session (no network needed).

---

## Sample output

Real run: `python main.py --pages 3`

```
• page 1: 20 items
• page 2: 20 items
• page 3: 20 items

==============================================================
  Scraped products : 60
  In stock         : 60
  Average price    : GBP 35.00
  Price range      : GBP 12.84 – 57.31
  Catalogue value  : GBP 2100.16
  Ratings          : ★: 15, ★★: 8, ★★★: 13, ★★★★: 10, ★★★★★: 14
  Top 3 by price:
    - Slow States of Collapse: Poems (3★) — GBP 57.31
    - Our Band Could Be Your Life: Scenes from the American Indie Underground, 1981-1991 (3★) — GBP 57.25
    - The Past Never Ends (4★) — GBP 56.50
==============================================================

Saved: sample_output/books.csv
Saved: sample_output/books_report.xlsx
```

Generated files in [`sample_output/`](sample_output/):

- `books.csv` — 60 rows
- `books_report.xlsx` — open in Excel / LibreOffice / Google Sheets to see the styled sheets and chart

---

## Preview

![Catalogue Scraper → Excel Report cover](docs/cover.png)

The cover shows the real numbers and products from the 3-page run in `sample_output/`. Open `sample_output/books_report.xlsx` in Excel to see the full workbook with both sheets and the chart.

---

## Project structure

```
books-scraper-report/
├── scraper.py        # fetch with retries, HTML parsing, pagination, dedupe
├── report.py         # CSV + styled XLSX with Summary sheet and BarChart
├── main.py           # CLI entry point
├── test_scraper.py   # 11 unit tests (offline fixtures + fake session)
├── fixtures/         # saved HTML pages for deterministic tests
├── requirements.txt
└── sample_output/    # result of a live 3-page run
```

## Quick start

```bash
pip install -r requirements.txt
python main.py --pages 3
```

Options:

| Flag | Default | Description |
|---|---|---|
| `--pages` | `5` | max catalogue pages to scrape (20 items per page) |
| `--delay` | `0.3` | pause between requests, seconds |
| `--out-dir` | `sample_output` | output folder |
| `--prefix` | `books` | output filename prefix |

## Tests

```bash
python -m unittest test_scraper -v
```

```
Ran 11 tests in 0.39s
OK
```

Covered: page parsing, field validation, price variants (`£51.77`, `Â£1,234.50`), last-page detection, deduplication, pagination limits, retry + give-up behavior, CSV structure/BOM, XLSX structure/formulas/Top-5 table/chart.

## Adapting to another website

1. Rewrite `parse_catalog_page()` selectors for the target HTML (browser DevTools → Inspect element).
2. Adjust `start_url` and pagination logic in `scrape_catalog()` (some sites use `?page=N` instead of a "next" link).
3. Update `HEADERS` and field mapping in `report.py` if you need different columns.
4. If the site renders data with JavaScript, swap `requests` for Playwright/Selenium — the parsing and reporting layers stay the same.

## Ethical scraping notes

The demo only targets a site explicitly built for scraping practice. For real projects: check the site's Terms of Service and `robots.txt`, keep delays polite, identify your bot with a clear User-Agent, and never scrape personal data without a lawful basis.
