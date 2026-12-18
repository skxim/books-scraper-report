"""Catalogue scraper: fetches paginated product pages and parses them into Book records.

Target site: https://books.toscrape.com — a public sandbox built for scraping practice.
"""
from __future__ import annotations

import re
import time
from dataclasses import asdict, dataclass
from typing import Callable, Iterable, Optional
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup

BASE_URL = "https://books.toscrape.com/catalogue/page-1.html"
RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}
USER_AGENT = "PortfolioCatalogueBot/1.0 (+educational scraping demo; respectful delay)"


class ScraperError(RuntimeError):
    pass


@dataclass(frozen=True)
class Book:
    title: str
    price_gbp: float
    rating: int
    in_stock: bool
    url: str
    source_page: int

    def as_dict(self) -> dict:
        return asdict(self)


def parse_price(text: str) -> float:
    """'£51.77' / 'Â£1,234.50' -> float."""
    cleaned = re.sub(r"[^\d.,]", "", text or "").replace(",", "")
    if not cleaned:
        raise ValueError(f"cannot parse price from {text!r}")
    return float(cleaned)


def parse_catalog_page(html: str, page_url: str, page_number: int = 1):
    """Parse one catalogue page.

    Returns (books, next_page_url_or_None).
    """
    soup = BeautifulSoup(html, "html.parser")
    books: list[Book] = []

    for card in soup.select("article.product_pod"):
        link = card.select_one("h3 a")
        price_el = card.select_one("p.price_color")
        rating_el = card.select_one("p.star-rating")
        stock_el = card.select_one("p.instock.availability")
        if link is None or price_el is None or rating_el is None:
            continue

        classes = rating_el.get("class") or []
        rating_word = next((c for c in classes if c in RATING_WORDS), "One")

        books.append(
            Book(
                title=(link.get("title") or link.get_text(strip=True)).strip(),
                price_gbp=parse_price(price_el.get_text(strip=True)),
                rating=RATING_WORDS[rating_word],
                in_stock="in stock" in (stock_el.get_text(" ", strip=True).lower() if stock_el else ""),
                url=urljoin(page_url, link.get("href", "")),
                source_page=page_number,
            )
        )

    next_link = soup.select_one("li.next a")
    next_url = urljoin(page_url, next_link["href"]) if next_link and next_link.get("href") else None
    return books, next_url


def dedupe_books(books: Iterable[Book]) -> list[Book]:
    seen, unique = set(), []
    for book in books:
        if book.url not in seen:
            seen.add(book.url)
            unique.append(book)
    return unique


def fetch_html(url: str, session: Optional[requests.Session] = None,
               retries: int = 3, backoff: float = 1.5, timeout: int = 20) -> str:
    session = session or requests.Session()
    last_error: Optional[Exception] = None
    for attempt in range(1, retries + 1):
        try:
            resp = session.get(url, timeout=timeout, headers={"User-Agent": USER_AGENT})
            resp.raise_for_status()
            resp.encoding = resp.encoding or "utf-8"
            return resp.text
        except requests.RequestException as exc:
            last_error = exc
            if attempt < retries:
                time.sleep(backoff ** (attempt - 1))
    raise ScraperError(f"failed to fetch {url} after {retries} attempts: {last_error}")


def scrape_catalog(max_pages: int = 5, delay: float = 0.3,
                   session: Optional[requests.Session] = None,
                   start_url: str = BASE_URL,
                   progress: Optional[Callable[[str], None]] = None) -> list[Book]:
    """Scrape up to ``max_pages`` catalogue pages following the 'next' link."""
    session = session or requests.Session()
    all_books: list[Book] = []
    url: Optional[str] = start_url
    page = 0

    while url and page < max_pages:
        page += 1
        html = fetch_html(url, session=session)
        books, next_url = parse_catalog_page(html, url, page)
        all_books.extend(books)
        if progress:
            progress(f"page {page}: {len(books)} items")
        url = next_url
        if url and page < max_pages:
            time.sleep(delay)

    return dedupe_books(all_books)
