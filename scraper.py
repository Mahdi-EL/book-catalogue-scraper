"""
Book catalogue scraper.

Scrapes every book from books.toscrape.com, category by category, and writes
the result to a clean Excel file.

Handles pagination, retries failed requests, and rate-limits itself so it
doesn't hammer the server.

Usage:
    python scraper.py
    python scraper.py --output my_books.xlsx --delay 0.5
"""

from __future__ import annotations

import argparse
import logging
import time
from dataclasses import dataclass, asdict
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

BASE_URL = "https://books.toscrape.com/"

# The site writes ratings as a CSS class ("star-rating Three"), not a number.
RATING_WORDS = {"One": 1, "Two": 2, "Three": 3, "Four": 4, "Five": 5}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("scraper")


@dataclass
class Book:
    """One row of the final spreadsheet."""

    title: str
    category: str
    price_gbp: float
    rating: int
    availability: str
    product_url: str
    image_url: str


def build_session() -> requests.Session:
    """A requests Session that retries automatically on network hiccups.

    Without this, one dropped connection at book 700 kills the whole run.
    """
    session = requests.Session()
    retry = Retry(
        total=4,
        backoff_factor=1,  # waits 1s, 2s, 4s, 8s between attempts
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    session.mount("https://", HTTPAdapter(max_retries=retry))
    session.mount("http://", HTTPAdapter(max_retries=retry))
    session.headers.update(
        {"User-Agent": "Mozilla/5.0 (compatible; BookScraper/1.0; educational project)"}
    )
    return session


def get_soup(session: requests.Session, url: str, delay: float) -> BeautifulSoup:
    """Fetch a page and hand back parsed HTML. Sleeps first, to stay polite."""
    time.sleep(delay)
    response = session.get(url, timeout=20)
    response.raise_for_status()
    # The site declares the wrong encoding in its headers; trust the content.
    response.encoding = response.apparent_encoding
    return BeautifulSoup(response.text, "html.parser")


def find_categories(session: requests.Session, delay: float) -> list[tuple[str, str]]:
    """Read the sidebar on the homepage and return (category_name, url) pairs."""
    soup = get_soup(session, BASE_URL, delay)
    links = soup.select("div.side_categories ul li ul li a")

    categories = []
    for link in links:
        name = link.get_text(strip=True)
        url = urljoin(BASE_URL, link["href"])
        categories.append((name, url))

    log.info("Found %d categories", len(categories))
    return categories


def parse_book(article, category: str) -> Book | None:
    """Turn one <article class="product_pod"> block into a Book.

    Returns None instead of raising if the markup is unexpected, so a single
    malformed entry can't abort a run of 1000.
    """
    try:
        link = article.h3.a
        title = link["title"].strip()
        product_url = urljoin(BASE_URL, link["href"])

        price_text = article.select_one("p.price_color").get_text(strip=True)
        # "£51.77" -> 51.77 . Strip everything that isn't a digit or a dot.
        price = float("".join(c for c in price_text if c.isdigit() or c == "."))

        # Rating lives in the class attribute: ["star-rating", "Three"]
        rating_classes = article.select_one("p.star-rating")["class"]
        rating = next(
            (RATING_WORDS[c] for c in rating_classes if c in RATING_WORDS), 0
        )

        availability = article.select_one("p.instock.availability").get_text(strip=True)

        image = article.select_one("div.image_container img")
        image_url = urljoin(BASE_URL, image["src"])

        return Book(
            title=title,
            category=category,
            price_gbp=price,
            rating=rating,
            availability=availability,
            product_url=product_url,
            image_url=image_url,
        )
    except (AttributeError, KeyError, TypeError, ValueError) as exc:
        log.warning("Skipped a malformed book entry: %s", exc)
        return None


def scrape_category(
    session: requests.Session, name: str, url: str, delay: float
) -> list[Book]:
    """Walk every page of one category and collect its books."""
    books: list[Book] = []
    page_url = url

    while page_url:
        soup = get_soup(session, page_url, delay)

        for article in soup.select("article.product_pod"):
            book = parse_book(article, name)
            if book:
                books.append(book)

        # "next" only exists while there are more pages — that's our stop signal.
        next_link = soup.select_one("li.next a")
        page_url = urljoin(page_url, next_link["href"]) if next_link else None

    log.info("%-24s %3d books", name, len(books))
    return books


def scrape_all(delay: float) -> list[Book]:
    session = build_session()
    all_books: list[Book] = []

    for name, url in find_categories(session, delay):
        all_books.extend(scrape_category(session, name, url, delay))

    return all_books


def write_excel(books: list[Book], path: str) -> None:
    """Write a formatted spreadsheet — the thing the client actually receives."""
    import pandas as pd

    df = pd.DataFrame([asdict(b) for b in books])
    df = df.rename(
        columns={
            "title": "Title",
            "category": "Category",
            "price_gbp": "Price (GBP)",
            "rating": "Rating",
            "availability": "Availability",
            "product_url": "Product URL",
            "image_url": "Image URL",
        }
    )
    df = df.sort_values(["Category", "Title"]).reset_index(drop=True)

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Books", index=False)
        sheet = writer.sheets["Books"]

        # Sensible column widths, capped so a long URL doesn't blow the layout out.
        for column_cells in sheet.columns:
            longest = max(len(str(c.value)) if c.value else 0 for c in column_cells)
            letter = column_cells[0].column_letter
            sheet.column_dimensions[letter].width = min(longest + 2, 55)

        sheet.freeze_panes = "A2"  # header stays visible while scrolling
        sheet.auto_filter.ref = sheet.dimensions  # clickable filters on every column

        from openpyxl.styles import Font

        for cell in sheet[1]:
            cell.font = Font(bold=True)

        for cell in sheet["C"][1:]:  # price column
            cell.number_format = "£#,##0.00"

    log.info("Wrote %d rows to %s", len(df), path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape books.toscrape.com to Excel.")
    parser.add_argument("--output", default="books.xlsx", help="output .xlsx path")
    parser.add_argument(
        "--delay",
        type=float,
        default=0.25,
        help="seconds to wait between requests (be polite)",
    )
    args = parser.parse_args()

    started = time.time()
    books = scrape_all(args.delay)

    if not books:
        log.error("No books scraped — the site layout may have changed.")
        return

    write_excel(books, args.output)
    log.info("Done: %d books in %.1f seconds", len(books), time.time() - started)


if __name__ == "__main__":
    main()
