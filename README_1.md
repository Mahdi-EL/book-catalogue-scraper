# Book Catalogue Scraper — 1,000 products into a clean Excel database

Scrapes an entire online book catalogue (1,000 titles across 50 categories) and
delivers it as a formatted, filterable Excel file.

**Problem:** Collecting a full product catalogue by hand means opening a thousand
pages and copying seven fields from each. A day of work, and it's stale the moment
you finish.

**Solution:** One script that walks every category, follows pagination to the last
page, and writes the result to a spreadsheet in about three minutes.

**Output:** 1,000 rows × 7 columns — title, category, price, rating, availability,
product URL, image URL. Sorted, filterable, ready to use.

![Output spreadsheet](screenshot.png)

## Stack

Python · Requests · BeautifulSoup · pandas · openpyxl

## How to run

```bash
pip install -r requirements.txt
python scraper.py
```

Options:

```bash
python scraper.py --output catalogue.xlsx --delay 0.5
```

| Flag | Default | Description |
|---|---|---|
| `--output` | `books.xlsx` | Where to write the spreadsheet |
| `--delay` | `0.25` | Seconds between requests |

## Tests

```bash
python test_scraper.py
```

Tests run offline against a saved HTML fixture, so a broken selector surfaces in
under a second instead of halfway through a full run.

## Notes on the implementation

**Retries with backoff.** Network requests fail. A `Retry` adapter retries up to
four times on connection errors and on 429/5xx responses, waiting 1s, 2s, 4s, 8s
between attempts. Without it, one dropped connection at book 700 loses the run.

**Rate limiting.** A configurable delay between requests. Scraping as fast as the
network allows gets you blocked and is rude to whoever pays for the server.

**Pagination by stop signal, not page count.** The scraper follows the `next` link
until there isn't one, rather than guessing how many pages a category has. Add
books to the site and it still works.

**Per-item error isolation.** `parse_book()` returns `None` on unexpected markup
instead of raising. One malformed entry can't abort a run of a thousand.

**Encoding.** The site's headers declare an encoding that doesn't match its
content, which turns `£` into mojibake. The scraper detects the real encoding
from the bytes instead of trusting the header.

## Scope

Written against `books.toscrape.com`, a site published specifically for scraping
practice — no rate limits to abuse, no terms to violate.

For production work on a real target, the additional considerations are robots.txt
and terms of service, proxy rotation if the site rate-limits by IP, JavaScript
rendering via Playwright when content loads after page load, and GDPR compliance
where any personal data is involved.
