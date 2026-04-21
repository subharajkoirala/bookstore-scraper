# 📚 Book Store Data Scraper

A Python web scraper that collects all **1,000 books** from [books.toscrape.com](https://books.toscrape.com) across 50 pages and exports the data to both **CSV** and **formatted Excel** files.

---

## Features

- ✅ Scrapes all 1,000 books across 50 paginated pages
- ✅ Extracts: **title, price, rating, availability, category**
- ✅ Exports to **CSV** and **Excel** (with styled headers, zebra rows, summary sheet)
- ✅ CLI filters by **rating** and/or **price range**
- ✅ Polite crawling with delays — won't hammer the server
- ✅ Retry logic for failed requests

---

## Quickstart

### 1. Clone the repo

```bash
git clone https://github.com/YOUR_USERNAME/bookstore-scraper.git
cd bookstore-scraper
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

### 3. Run the scraper

```bash
python scraper.py
```

Output files will be saved to the `output/` folder:
- `output/books.csv`
- `output/books.xlsx`

---

## CLI Options

```
usage: scraper.py [-h] [--min-rating 1-5] [--max-rating 1-5]
                  [--min-price PRICE] [--max-price PRICE]
                  [--skip-categories] [--output-prefix NAME]
```

| Flag | Description |
|------|-------------|
| `--min-rating` | Minimum star rating (1–5) |
| `--max-rating` | Maximum star rating (1–5) |
| `--min-price` | Minimum price in GBP |
| `--max-price` | Maximum price in GBP |
| `--skip-categories` | Skip detail pages (faster, no category column) |
| `--output-prefix` | Custom name prefix for output files |

### Examples

```bash
# Only 4-star and 5-star books
python scraper.py --min-rating 4

# Books under £15 with at least 3 stars
python scraper.py --max-price 15 --min-rating 3

# Price range £10–£50, top rated, custom filename
python scraper.py --min-price 10 --max-price 50 --min-rating 4 --output-prefix top_picks

# Fast run — skip category fetching
python scraper.py --skip-categories
```

---

## Output

### CSV (`output/books.csv`)

| title | category | price_gbp | rating | availability | book_url |
|-------|----------|-----------|--------|--------------|----------|
| A Light in the Attic | Poetry | 51.77 | 3 | In stock | https://... |
| ... | ... | ... | ... | ... | ... |

### Excel (`output/books.xlsx`)

- **Books sheet** — all data with styled header row, zebra striping, frozen panes, auto-fit columns
- **Summary sheet** — quick stats: total books, avg/min/max price, avg rating, stock count, category count

---

## Project Structure

```
bookstore-scraper/
├── scraper.py          # Main scraper script
├── requirements.txt    # Python dependencies
├── README.md
└── output/             # Generated after running (gitignored)
    ├── books.csv
    └── books.xlsx
```

---

## Tech Stack

| Library | Purpose |
|---------|---------|
| `requests` | HTTP requests |
| `BeautifulSoup4` | HTML parsing |
| `pandas` | Data manipulation & CSV export |
| `openpyxl` | Excel file generation & styling |

---

## Notes

- Target site: [books.toscrape.com](https://books.toscrape.com) — a free, legal sandbox site built for scraping practice.
- Category data requires visiting each book's detail page (~1,000 extra requests). Use `--skip-categories` if you want a faster run.
- Estimated full run time: ~5–8 minutes with categories, ~1 minute without.

---

## License

MIT
