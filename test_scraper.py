"""Tests for the parsing and export logic.

These run without touching the network, so a broken selector shows up in
half a second instead of halfway through a 1000-book run.

    python test_scraper.py
"""

import os
import tempfile

from bs4 import BeautifulSoup
from openpyxl import load_workbook

from scraper import Book, parse_book, write_excel

# A real <article> block copied from books.toscrape.com.
SAMPLE_HTML = """
<article class="product_pod">
    <div class="image_container">
        <a href="catalogue/a-light-in-the-attic_1000/index.html">
            <img src="media/cache/2c/da/2cdad67c44b002e7ead0cc35693c0e8b.jpg"
                 alt="A Light in the Attic" class="thumbnail">
        </a>
    </div>
    <p class="star-rating Three"></p>
    <h3>
        <a href="catalogue/a-light-in-the-attic_1000/index.html"
           title="A Light in the Attic">A Light in the ...</a>
    </h3>
    <div class="product_price">
        <p class="price_color">&pound;51.77</p>
        <p class="instock availability"><i class="icon-ok"></i> In stock</p>
    </div>
</article>
"""

# Same block with the price and rating removed — the parser must not crash.
BROKEN_HTML = """
<article class="product_pod">
    <h3><a href="x.html" title="Broken Book">Broken</a></h3>
</article>
"""


def check(condition: bool, label: str) -> None:
    if not condition:
        raise AssertionError(f"FAILED: {label}")
    print(f"  ok  {label}")


def test_parse_valid_book() -> None:
    print("parse a well-formed book:")
    article = BeautifulSoup(SAMPLE_HTML, "html.parser").article
    book = parse_book(article, "Poetry")

    check(book is not None, "returns a Book")
    check(book.title == "A Light in the Attic", "title is the full title attribute")
    check(book.price_gbp == 51.77, "price parsed as a float, currency stripped")
    check(book.rating == 3, "rating read from the CSS class ('Three' -> 3)")
    check(book.category == "Poetry", "category carried through")
    check(book.availability == "In stock", "availability text cleaned")
    check(book.product_url.startswith("https://"), "product URL made absolute")
    check(book.image_url.startswith("https://"), "image URL made absolute")


def test_parse_broken_book() -> None:
    print("parse a malformed book:")
    article = BeautifulSoup(BROKEN_HTML, "html.parser").article
    book = parse_book(article, "Poetry")
    check(book is None, "returns None rather than raising")


def test_write_excel() -> None:
    print("write the spreadsheet:")
    books = [
        Book("Book A", "Poetry", 10.5, 5, "In stock", "https://x/a", "https://x/a.jpg"),
        Book("Book B", "Fiction", 22.0, 3, "In stock", "https://x/b", "https://x/b.jpg"),
    ]

    path = os.path.join(tempfile.mkdtemp(), "books.xlsx")
    write_excel(books, path)

    sheet = load_workbook(path)["Books"]
    check(sheet.max_row == 3, "two data rows plus a header")
    check(sheet["A1"].value == "Title", "headers renamed for humans")
    check(sheet["A1"].font.bold, "header row is bold")
    check(sheet.freeze_panes == "A2", "header frozen so it stays visible")
    check(sheet.auto_filter.ref is not None, "filters enabled on every column")
    check(sheet["C2"].number_format == "£#,##0.00", "price formatted as currency")
    # Sorted by category, so Fiction comes before Poetry.
    check(sheet["A2"].value == "Book B", "rows sorted by category then title")


if __name__ == "__main__":
    test_parse_valid_book()
    test_parse_broken_book()
    test_write_excel()
    print("\nAll tests passed.")
