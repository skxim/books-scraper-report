import csv
import os
import tempfile
import unittest
from unittest import mock

import requests
from openpyxl import load_workbook

from report import write_csv, write_xlsx
from scraper import (
    Book,
    ScraperError,
    dedupe_books,
    fetch_html,
    parse_catalog_page,
    parse_price,
    scrape_catalog,
)

HERE = os.path.dirname(os.path.abspath(__file__))
PAGE1_URL = "https://books.toscrape.com/catalogue/page-1.html"
PAGE2_URL = "https://books.toscrape.com/catalogue/page-2.html"


def fixture(name):
    with open(os.path.join(HERE, "fixtures", name), encoding="utf-8") as f:
        return f.read()


class FakeResponse:
    def __init__(self, text, status=200):
        self.text = text
        self.status_code = status
        self.encoding = "utf-8"

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(f"HTTP {self.status_code}")


class FakeSession:
    def __init__(self, pages):
        self.pages = pages
        self.requested = []

    def get(self, url, timeout=None, headers=None):
        self.requested.append(url)
        if url not in self.pages:
            raise requests.ConnectionError(f"cannot reach {url}")
        return FakeResponse(self.pages[url])


class FlakySession(FakeSession):
    def __init__(self, pages, failures):
        super().__init__(pages)
        self.failures = failures

    def get(self, url, timeout=None, headers=None):
        if self.failures > 0:
            self.failures -= 1
            self.requested.append(url)
            raise requests.ConnectionError("temporary network error")
        return super().get(url, timeout=timeout, headers=headers)


class ParserTest(unittest.TestCase):
    def test_parse_first_page(self):
        books, next_url = parse_catalog_page(fixture("page-1.html"), PAGE1_URL, 1)
        self.assertEqual(len(books), 20)
        self.assertEqual(next_url, PAGE2_URL)

        first = books[0]
        self.assertEqual(first.title, "A Light in the Attic")
        self.assertEqual(first.price_gbp, 51.77)
        self.assertEqual(first.rating, 3)
        self.assertTrue(first.in_stock)
        self.assertEqual(
            first.url,
            "https://books.toscrape.com/catalogue/a-light-in-the-attic_1000/index.html",
        )
        self.assertEqual(first.source_page, 1)

    def test_all_parsed_values_are_valid(self):
        books, _ = parse_catalog_page(fixture("page-1.html"), PAGE1_URL, 1)
        self.assertTrue(all(1 <= b.rating <= 5 for b in books))
        self.assertTrue(all(b.price_gbp > 0 for b in books))
        self.assertTrue(all(b.title and b.url.startswith("https://") for b in books))

    def test_parse_price_variants(self):
        self.assertEqual(parse_price("£51.77"), 51.77)
        self.assertEqual(parse_price("Â£1,234.50"), 1234.50)
        self.assertEqual(parse_price(" £9.99 "), 9.99)
        with self.assertRaises(ValueError):
            parse_price("free")

    def test_last_page_has_no_next_link(self):
        # Build a minimal last page without li.next
        html = fixture("page-1.html").replace('</body>', "</body>")
        start = html.find('<li class="next">')
        if start != -1:
            end = html.find("</li>", start) + len("</li>")
            html = html[:start] + html[end:]
        books, next_url = parse_catalog_page(html, PAGE1_URL, 1)
        self.assertEqual(len(books), 20)
        self.assertIsNone(next_url)

    def test_dedupe_keeps_first_occurrence(self):
        a = Book("A", 10.0, 4, True, "https://x/1", 1)
        b = Book("B", 20.0, 5, True, "https://x/2", 1)
        a2 = Book("A again", 99.0, 1, False, "https://x/1", 2)
        self.assertEqual(dedupe_books([a, b, a2]), [a, b])


class FetchAndPaginationTest(unittest.TestCase):
    def test_scrape_catalog_follows_next_links_and_respects_max_pages(self):
        pages = {PAGE1_URL: fixture("page-1.html"), PAGE2_URL: fixture("page-2.html")}
        session = FakeSession(pages)
        books = scrape_catalog(max_pages=2, delay=0, session=session)
        self.assertEqual(len(books), 40)
        self.assertEqual(session.requested, [PAGE1_URL, PAGE2_URL])
        self.assertEqual(len({b.url for b in books}), 40)

    def test_scrape_respects_single_page_limit(self):
        pages = {PAGE1_URL: fixture("page-1.html"), PAGE2_URL: fixture("page-2.html")}
        session = FakeSession(pages)
        books = scrape_catalog(max_pages=1, delay=0, session=session)
        self.assertEqual(len(books), 20)
        self.assertEqual(session.requested, [PAGE1_URL])

    def test_fetch_retries_transient_errors(self):
        session = FlakySession({PAGE1_URL: fixture("page-1.html")}, failures=2)
        with mock.patch("scraper.time.sleep") as sleep:
            html = fetch_html(PAGE1_URL, session=session, retries=3)
        self.assertIn("A Light in the Attic", html)
        self.assertEqual(len(session.requested), 3)
        self.assertEqual(sleep.call_count, 2)

    def test_fetch_gives_up_after_retries(self):
        session = FakeSession({})
        with mock.patch("scraper.time.sleep"):
            with self.assertRaises(ScraperError):
                fetch_html(PAGE1_URL, session=session, retries=2)


class ReportTest(unittest.TestCase):
    def setUp(self):
        books, _ = parse_catalog_page(fixture("page-1.html"), PAGE1_URL, 1)
        self.books = books

    def test_csv_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "books.csv")
            write_csv(self.books, path)
            with open(path, "rb") as f:
                raw = f.read()
            self.assertTrue(raw.startswith(b"\xef\xbb\xbf"))  # UTF-8 BOM for Excel
            rows = list(csv.reader(raw.decode("utf-8-sig").splitlines()))
            self.assertEqual(len(rows), 21)
            self.assertEqual(rows[0][0], "Title")
            self.assertEqual(rows[1][0], "A Light in the Attic")
            self.assertEqual(rows[1][1], "51.77")
            self.assertEqual(rows[1][2], "3")

    def test_xlsx_export_structure(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "report.xlsx")
            write_xlsx(self.books, path)
            wb = load_workbook(path)
            self.assertEqual(wb.sheetnames, ["Books", "Summary"])

            ws = wb["Books"]
            self.assertEqual(ws.max_row, 21)
            self.assertEqual(ws["A1"].value, "Title")
            self.assertEqual(ws["B2"].value, 51.77)
            self.assertEqual(ws.freeze_panes, "A2")
            self.assertEqual(ws.auto_filter.ref, "A1:F21")

            summary = wb["Summary"]
            self.assertEqual(summary["A1"].value, "Catalogue Scraping Report")
            self.assertIn("COUNTA", summary["B5"].value)
            self.assertEqual(summary["A12"].value, "Top 5 most expensive")
            expected_top = max(self.books, key=lambda b: b.price_gbp).title
            self.assertEqual(summary["A14"].value, expected_top)
            self.assertEqual(len(summary._charts), 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
