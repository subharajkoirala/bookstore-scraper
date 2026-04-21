"""
Book Store Data Scraper
Scrapes all 1000 books from books.toscrape.com
Author: GitHub Portfolio Project
"""

import requests
from bs4 import BeautifulSoup
import pandas as pd
import argparse
import time
import sys
from pathlib import Path

BASE_URL = "https://books.toscrape.com/"
OUTPUT_DIR = Path("output")

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}

RATING_MAP = {
    "One": 1,
    "Two": 2,
    "Three": 3,
    "Four": 4,
    "Five": 5,
}


def get_page(url: str, retries: int = 3) -> BeautifulSoup | None:
    """Fetch a page and return a BeautifulSoup object."""
    for attempt in range(retries):
        try:
            response = requests.get(url, headers=HEADERS, timeout=10)
            response.raise_for_status()
            return BeautifulSoup(response.text, "html.parser")
        except requests.RequestException as e:
            print(f"  [!] Attempt {attempt + 1}/{retries} failed: {e}")
            if attempt < retries - 1:
                time.sleep(2)
    return None


def get_category(soup: BeautifulSoup) -> str:
    """Extract category from a book detail page's breadcrumb."""
    breadcrumb = soup.select("ul.breadcrumb li")
    if len(breadcrumb) >= 3:
        return breadcrumb[-2].get_text(strip=True)
    return "Unknown"


def parse_books_from_page(soup: BeautifulSoup, page_num: int) -> list[dict]:
    """Parse all books listed on a catalogue page."""
    books = []
    articles = soup.select("article.product_pod")

    for article in articles:
        # Title
        title_tag = article.select_one("h3 a")
        title = title_tag["title"] if title_tag else "N/A"

        # Price
        price_tag = article.select_one("p.price_color")
        price_text = price_tag.get_text(strip=True) if price_tag else "£0.00"
        price = float(price_text.replace("£", "").replace("Â", "").strip())

        # Rating
        rating_tag = article.select_one("p.star-rating")
        rating_word = rating_tag["class"][1] if rating_tag else "Zero"
        rating = RATING_MAP.get(rating_word, 0)

        # Availability
        avail_tag = article.select_one("p.availability")
        availability = avail_tag.get_text(strip=True) if avail_tag else "Unknown"

        # Relative URL to book detail page
        link = title_tag["href"] if title_tag else ""
        book_url = BASE_URL + "catalogue/" + link.replace("../", "")

        books.append({
            "title": title,
            "price_gbp": price,
            "rating": rating,
            "availability": availability,
            "book_url": book_url,
            "category": None,  # filled later via detail page
        })

    return books


def scrape_categories(books: list[dict], fetch_detail: bool = True) -> list[dict]:
    """
    Optionally enrich books with categories by visiting each detail page.
    Set fetch_detail=False to skip (faster, but no category info).
    """
    if not fetch_detail:
        for book in books:
            book["category"] = "N/A"
        return books

    print("\n[*] Fetching category from book detail pages...")
    total = len(books)
    for i, book in enumerate(books):
        soup = get_page(book["book_url"])
        if soup:
            book["category"] = get_category(soup)
        else:
            book["category"] = "Unknown"

        # Progress indicator
        done = i + 1
        bar_len = 40
        filled = int(bar_len * done / total)
        bar = "█" * filled + "░" * (bar_len - filled)
        print(f"\r  [{bar}] {done}/{total}", end="", flush=True)
        time.sleep(0.05)  # be polite to the server

    print()
    return books


def scrape_all_books(skip_categories: bool = False) -> list[dict]:
    """Scrape all 50 pages of the catalogue."""
    all_books = []
    page = 1

    print("[*] Starting scrape of books.toscrape.com\n")

    while True:
        if page == 1:
            url = BASE_URL
        else:
            url = BASE_URL + f"catalogue/page-{page}.html"

        print(f"  Scraping page {page:>2}/50 — {url}")
        soup = get_page(url)

        if not soup:
            print(f"  [!] Could not fetch page {page}. Stopping.")
            break

        books = parse_books_from_page(soup, page)
        all_books.extend(books)

        # Check for next page
        next_btn = soup.select_one("li.next a")
        if not next_btn:
            break

        page += 1
        time.sleep(0.1)  # polite crawling

    print(f"\n[✓] Scraped {len(all_books)} books from {page} pages.")

    # Enrich with categories
    all_books = scrape_categories(all_books, fetch_detail=not skip_categories)
    return all_books


def apply_filters(
    df: pd.DataFrame,
    min_rating: int | None,
    max_rating: int | None,
    min_price: float | None,
    max_price: float | None,
) -> pd.DataFrame:
    """Apply optional CLI filters to the DataFrame."""
    original_len = len(df)

    if min_rating is not None:
        df = df[df["rating"] >= min_rating]
    if max_rating is not None:
        df = df[df["rating"] <= max_rating]
    if min_price is not None:
        df = df[df["price_gbp"] >= min_price]
    if max_price is not None:
        df = df[df["price_gbp"] <= max_price]

    filtered = original_len - len(df)
    if filtered:
        print(f"[*] Filters applied — {filtered} books removed, {len(df)} remaining.")

    return df


def save_outputs(df: pd.DataFrame, prefix: str = "books") -> None:
    """Save DataFrame to CSV and Excel with clean formatting."""
    OUTPUT_DIR.mkdir(exist_ok=True)

    # --- CSV ---
    csv_path = OUTPUT_DIR / f"{prefix}.csv"
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"[✓] CSV saved  → {csv_path}")

    # --- Excel ---
    xlsx_path = OUTPUT_DIR / f"{prefix}.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Books")

        ws = writer.sheets["Books"]
        wb = writer.book

        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        # Header styling
        header_fill = PatternFill("solid", fgColor="2C3E50")
        header_font = Font(bold=True, color="FFFFFF", size=11)
        header_align = Alignment(horizontal="center", vertical="center")

        thin = Side(border_style="thin", color="CCCCCC")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_align
            cell.border = border

        # Auto-fit column widths
        for col_idx, col in enumerate(df.columns, 1):
            max_len = max(
                df[col].astype(str).map(len).max(),
                len(col),
            ) + 4
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len, 60)

        # Zebra striping
        light_fill = PatternFill("solid", fgColor="F2F6FA")
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            fill = light_fill if row_idx % 2 == 0 else None
            for cell in row:
                if fill:
                    cell.fill = fill
                cell.border = border
                cell.alignment = Alignment(vertical="center")

        # Freeze header row
        ws.freeze_panes = "A2"

        # Add a summary sheet
        summary_data = {
            "Metric": [
                "Total Books",
                "Average Price (£)",
                "Cheapest Book (£)",
                "Most Expensive (£)",
                "Average Rating",
                "In Stock",
                "Out of Stock",
                "Total Categories",
            ],
            "Value": [
                len(df),
                round(df["price_gbp"].mean(), 2),
                df["price_gbp"].min(),
                df["price_gbp"].max(),
                round(df["rating"].mean(), 2),
                len(df[df["availability"].str.contains("In stock", na=False)]),
                len(df[~df["availability"].str.contains("In stock", na=False)]),
                df["category"].nunique(),
            ],
        }
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, index=False, sheet_name="Summary")

        ws2 = writer.sheets["Summary"]
        for cell in ws2[1]:
            cell.fill = PatternFill("solid", fgColor="1A5276")
            cell.font = Font(bold=True, color="FFFFFF")
        for col_idx in range(1, 3):
            ws2.column_dimensions[get_column_letter(col_idx)].width = 28

    print(f"[✓] Excel saved → {xlsx_path}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Scrape all 1000 books from books.toscrape.com",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python scraper.py
  python scraper.py --min-rating 4
  python scraper.py --max-price 20 --min-rating 3
  python scraper.py --min-price 10 --max-price 50 --min-rating 4 --max-rating 5
  python scraper.py --skip-categories   (faster, no category column)
        """,
    )
    parser.add_argument("--min-rating", type=int, choices=range(1, 6), metavar="1-5",
                        help="Minimum star rating (1–5)")
    parser.add_argument("--max-rating", type=int, choices=range(1, 6), metavar="1-5",
                        help="Maximum star rating (1–5)")
    parser.add_argument("--min-price", type=float, metavar="PRICE",
                        help="Minimum price in GBP (e.g. 10.00)")
    parser.add_argument("--max-price", type=float, metavar="PRICE",
                        help="Maximum price in GBP (e.g. 50.00)")
    parser.add_argument("--skip-categories", action="store_true",
                        help="Skip detail-page fetching (faster run, no categories)")
    parser.add_argument("--output-prefix", type=str, default="books",
                        metavar="NAME",
                        help="Prefix for output files (default: books)")
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()

    books = scrape_all_books(skip_categories=args.skip_categories)

    if not books:
        print("[!] No books scraped. Exiting.")
        sys.exit(1)

    df = pd.DataFrame(books)

    # Clean up column order
    df = df[["title", "category", "price_gbp", "rating", "availability", "book_url"]]
    df["price_gbp"] = df["price_gbp"].round(2)

    # Apply filters
    df = apply_filters(df, args.min_rating, args.max_rating, args.min_price, args.max_price)

    if df.empty:
        print("[!] No books match the given filters. Nothing to save.")
        sys.exit(0)

    # Print quick summary
    print(f"\n{'='*50}")
    print(f"  Books: {len(df)} | Avg Price: £{df['price_gbp'].mean():.2f} | Avg Rating: {df['rating'].mean():.1f}★")
    print(f"{'='*50}")

    save_outputs(df, prefix=args.output_prefix)
    print("\n[✓] Done! Check the output/ folder.\n")


if __name__ == "__main__":
    main()
