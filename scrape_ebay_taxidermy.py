#!/usr/bin/env python3
"""Scrape active eBay taxidermy listings into a validated Excel workbook.

The script intentionally favors completeness and validation over raw volume:
rows are accepted only when every required client field is present, the price is
strictly above $800, and at least three direct listing image URLs are available.
"""

from __future__ import annotations

import argparse
import json
import logging
import random
import re
import sys
import time
from dataclasses import asdict, dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Iterable
from urllib.parse import parse_qs, quote_plus, unquote, urlencode, urljoin, urlparse

import pandas as pd
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from playwright.sync_api import BrowserContext, Page, TimeoutError as PlaywrightTimeoutError
from playwright.sync_api import sync_playwright


BASE_URL = "https://www.ebay.com"
OUTPUT_DIR = Path("output")
PROGRESS_PATH = OUTPUT_DIR / "accepted_rows.jsonl"
LOG_PATH = OUTPUT_DIR / "scrape_log.txt"

COLUMNS = [
    "listing URL",
    "image URLs",
    "listing title",
    "full description text",
    "price USD",
]

DEFAULT_QUERIES = [
    "taxidermy",
    "taxidermy mount",
    "taxidermy rug",
    "taxidermy skull",
    "taxidermy bird",
    "taxidermy fish",
    "taxidermy deer",
    "taxidermy bear",
    "taxidermy coyote",
    "taxidermy bobcat",
    "taxidermy fox",
    "taxidermy moose",
    "taxidermy elk",
    "taxidermy shoulder mount",
    "taxidermy full body",
    "taxidermy antelope",
    "taxidermy bison",
    "taxidermy duck",
    "taxidermy goat",
    "taxidermy goose",
    "taxidermy hide",
    "taxidermy lion",
    "taxidermy pheasant",
    "taxidermy ram",
    "taxidermy sheep",
    "taxidermy snake",
    "taxidermy turtle",
    "taxidermy wolf",
    "taxidermy zebra",
    "bear rug taxidermy",
    "deer mount taxidermy",
    "elk mount taxidermy",
    "moose mount taxidermy",
    "shoulder mount taxidermy",
]

UNAVAILABLE_MARKERS = (
    "this listing was ended",
    "this item is out of stock",
    "this item is no longer available",
    "item ended",
    "sold out",
    "out of stock",
    "ended:",
)

PRICE_RE = re.compile(r"\$?\s*([0-9][0-9,]*(?:\.[0-9]{2})?)")
ITEM_ID_RE = re.compile(r"(?:/itm/(?:[^/?#]+/)?|item=)(\d{9,14})")
HTML_TAG_RE = re.compile(r"</?[a-zA-Z][^>]*>")
TAXIDERMY_RE = re.compile(
    r"\b(taxiderm|mount(?:ed)?|shoulder mount|full body mount|trophy|rug|hide|pelt|"
    r"skull|horn|antler|deer|bear|lion|bison|elk|moose|ram|sheep|goat|coyote|"
    r"bobcat|fox|wolf|zebra|peacock|crab|bird|fish|gnu|antelope)\b",
    re.IGNORECASE,
)
IMAGE_RE = re.compile(
    r"https?://(?:i\.ebayimg|thumbs\d*\.ebaystatic)\.com/images/[^\"'\\<>\s,)]+",
    re.IGNORECASE,
)


@dataclass(frozen=True)
class ListingRow:
    listing_url: str
    image_urls: list[str]
    listing_title: str
    full_description_text: str
    price_usd: float
    item_id: str

    def to_excel_row(self) -> dict[str, object]:
        return {
            "listing URL": self.listing_url,
            "image URLs": "\n".join(self.image_urls),
            "listing title": self.listing_title,
            "full description text": self.full_description_text,
            "price USD": self.price_usd,
        }


def configure_logging() -> None:
    OUTPUT_DIR.mkdir(exist_ok=True)
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[
            logging.FileHandler(LOG_PATH, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )


def clean_text(value: str | None) -> str:
    if not value:
        return ""
    value = re.sub(r"[\r\t]+", " ", value)
    value = re.sub(r"\n{3,}", "\n\n", value)
    value = re.sub(r"[ ]{2,}", " ", value)
    return value.strip()


def strip_html_to_text(html: str) -> str:
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    return clean_text(soup.get_text("\n", strip=True))


def is_taxidermy_related(title: str, description: str) -> bool:
    haystack = f"{title}\n{description}"
    if re.search(r"taxiderm", haystack, re.IGNORECASE):
        return True
    return bool(TAXIDERMY_RE.search(haystack))


def extract_item_id(url: str) -> str:
    match = ITEM_ID_RE.search(url)
    if match:
        return match.group(1)
    parsed = urlparse(url)
    query_id = parse_qs(parsed.query).get("item")
    return query_id[0] if query_id else url


def canonical_listing_url(url: str) -> str:
    absolute = urljoin(BASE_URL, url)
    item_id = extract_item_id(absolute)
    if item_id.isdigit():
        return f"{BASE_URL}/itm/{item_id}"
    parsed = urlparse(absolute)
    return parsed._replace(query="", fragment="").geturl()


def parse_price(text: str) -> Decimal | None:
    text = text.replace("\xa0", " ")
    match = PRICE_RE.search(text)
    if not match:
        return None
    try:
        return Decimal(match.group(1).replace(",", ""))
    except InvalidOperation:
        return None


def normalize_image_url(url: str) -> str:
    url = unquote(url).split("?")[0]
    url = url.replace("\\/", "/").replace("\\u002F", "/")
    url = re.sub(r"/s-l\d+\.(jpg|jpeg|png|webp)", r"/s-l1600.\1", url, flags=re.I)
    url = re.sub(r"/s-l\d+/", "/s-l1600/", url, flags=re.I)
    return url


def is_direct_listing_image(url: str) -> bool:
    lowered = url.lower()
    if "ebayimg.com/images/" not in lowered:
        return False
    if any(token in lowered for token in ("sprite", "blank", "loading", "logo")):
        return False
    return bool(re.search(r"/s-l\d+\.(?:jpg|jpeg|png|webp)$", lowered))


def unique_in_order(values: Iterable[str]) -> list[str]:
    seen: set[str] = set()
    unique: list[str] = []
    for value in values:
        if value and value not in seen:
            seen.add(value)
            unique.append(value)
    return unique


def build_search_url(query: str, page_number: int, buy_it_now_only: bool) -> str:
    params = {
        "_nkw": query,
        "_sacat": "0",
        "_udlo": "800.01",
        "LH_PrefLoc": "2",
        "_ipg": "240",
        "_pgn": str(page_number),
    }
    if buy_it_now_only:
        params["LH_BIN"] = "1"
    return f"{BASE_URL}/sch/i.html?{urlencode(params, quote_via=quote_plus)}"


def polite_pause(min_seconds: float, max_seconds: float) -> None:
    time.sleep(random.uniform(min_seconds, max_seconds))


def safe_goto(page: Page, url: str, timeout_ms: int = 45000) -> bool:
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=timeout_ms)
        return True
    except PlaywrightTimeoutError:
        logging.warning("Timed out loading %s", url)
        return False
    except Exception as exc:  # noqa: BLE001 - keep scraper running through transient page failures.
        logging.warning("Could not load %s: %s", url, exc)
        return False


def page_text(page: Page) -> str:
    try:
        return page.locator("body").inner_text(timeout=5000)
    except Exception:
        return ""


def detect_bot_or_block(page: Page) -> bool:
    if "splashui/challenge" in page.url.lower():
        return True
    text = page_text(page).lower()
    return any(
        marker in text
        for marker in (
            "verify yourself",
            "please verify",
            "security measure",
            "access denied",
            "captcha",
            "pardon our interruption",
        )
    )


def collect_search_listing_urls(page: Page) -> list[str]:
    urls = page.eval_on_selector_all(
        "a[href*='/itm/'], a.s-item__link",
        """elements => elements.map(element => element.href).filter(Boolean)""",
    )
    cleaned: list[str] = []
    for url in urls:
        if "/itm/" not in url:
            continue
        if "itm/123456" in url:
            continue
        cleaned.append(canonical_listing_url(url))
    return unique_in_order(cleaned)


def iter_candidate_urls(
    page: Page,
    queries: list[str],
    max_pages_per_query: int,
    known_item_ids: set[str],
    buy_it_now_only: bool,
) -> Iterable[str]:
    seen_in_search: set[str] = set()
    for query in queries:
        empty_pages = 0
        for page_number in range(1, max_pages_per_query + 1):
            search_url = build_search_url(query, page_number, buy_it_now_only)
            logging.info("Searching query=%r page=%s", query, page_number)
            if not safe_goto(page, search_url):
                continue
            if detect_bot_or_block(page):
                logging.warning("Stopping pass because eBay presented an anti-bot or verification page during search.")
                return
            polite_pause(1.0, 2.5)
            urls = collect_search_listing_urls(page)
            fresh_urls: list[str] = []
            for url in urls:
                item_id = extract_item_id(url)
                if item_id in known_item_ids or item_id in seen_in_search:
                    continue
                seen_in_search.add(item_id)
                fresh_urls.append(url)
            logging.info("Found %s fresh candidate listings", len(fresh_urls))
            if not fresh_urls:
                empty_pages += 1
                if empty_pages >= 2:
                    break
            else:
                empty_pages = 0
            yield from fresh_urls


def selector_text(page: Page, selectors: list[str], timeout_ms: int = 2500) -> str:
    for selector in selectors:
        try:
            locator = page.locator(selector).first
            if locator.count() and locator.is_visible(timeout=timeout_ms):
                text = clean_text(locator.inner_text(timeout=timeout_ms))
                if text:
                    return text
        except Exception:
            continue
    return ""


def extract_title(page: Page) -> str:
    title = selector_text(
        page,
        [
            "h1.x-item-title__mainTitle",
            "h1 span.ux-textspans",
            "h1",
            "[data-testid='x-item-title']",
        ],
    )
    if title.lower().startswith("details about"):
        title = clean_text(title.split("\n")[-1])
    return title


def extract_price(page: Page) -> Decimal | None:
    price_text = selector_text(
        page,
        [
            "[data-testid='x-price-primary']",
            ".x-price-primary",
            ".x-bin-price",
            "[itemprop='price']",
            ".notranslate",
        ],
    )
    if price_text:
        price = parse_price(price_text)
        if price is not None:
            return price
    body = page_text(page)
    for line in body.splitlines():
        if "$" in line and any(token in line.lower() for token in ("price", "buy", "us $")):
            price = parse_price(line)
            if price is not None:
                return price
    return None


def extract_images(page: Page) -> list[str]:
    html = page.content()
    candidates = IMAGE_RE.findall(html)
    try:
        dom_urls = page.eval_on_selector_all(
            "img, source",
            """elements => elements.flatMap(element => [
                element.currentSrc,
                element.src,
                element.getAttribute('data-src'),
                element.getAttribute('srcset')
            ].filter(Boolean))""",
        )
    except Exception:
        dom_urls = []
    for raw_url in dom_urls:
        for part in str(raw_url).split(","):
            candidates.extend(IMAGE_RE.findall(part.strip().split(" ")[0]))
    normalized = [normalize_image_url(url) for url in candidates]
    direct_images = [url for url in normalized if is_direct_listing_image(url)]
    return unique_in_order(direct_images)[:5]


def description_iframe_sources(page: Page, item_id: str) -> list[str]:
    sources: list[str] = []
    try:
        iframe_sources = page.eval_on_selector_all(
            "iframe",
            """elements => elements.map(element => element.src).filter(Boolean)""",
        )
        sources.extend(iframe_sources)
    except Exception:
        pass
    constructed = (
        "https://vi.vipr.ebaydesc.com/ws/eBayISAPI.dll?"
        f"ViewItemDescV4&item={item_id}&category=0&secureDesc=1"
    )
    sources.append(constructed)
    return unique_in_order([source for source in sources if "desc" in source.lower() or "ViewItemDesc" in source])


def extract_description(context: BrowserContext, page: Page, item_id: str) -> str:
    inline = selector_text(
        page,
        [
            "#vi-desc-maincntr",
            ".itemAttr",
            "[data-testid='ux-layout-section__item-description']",
            "#desc_div",
        ],
        timeout_ms=1500,
    )
    if inline and len(inline) > 60 and not HTML_TAG_RE.search(inline):
        return inline

    desc_page = context.new_page()
    try:
        for source in description_iframe_sources(page, item_id):
            if not safe_goto(desc_page, source, timeout_ms=30000):
                continue
            html = desc_page.content()
            description = strip_html_to_text(html)
            if description and len(description) > 20:
                return description
    finally:
        desc_page.close()
    return ""


def is_unavailable(page: Page) -> bool:
    text = page_text(page).lower()
    return any(marker in text for marker in UNAVAILABLE_MARKERS)


def extract_listing(context: BrowserContext, page: Page, url: str) -> ListingRow | None:
    if not safe_goto(page, url):
        return None
    if detect_bot_or_block(page):
        logging.warning("Skipped listing because eBay presented an anti-bot or verification page: %s", url)
        return None
    polite_pause(1.5, 3.2)
    item_id = extract_item_id(page.url or url)
    listing_url = canonical_listing_url(page.url or url)
    if not item_id.isdigit() or "/itm/" not in listing_url:
        logging.info("Skipped non-listing or challenge URL: %s", page.url or url)
        return None

    if is_unavailable(page):
        logging.info("Skipped unavailable listing: %s", listing_url)
        return None

    title = extract_title(page)
    price = extract_price(page)
    images = extract_images(page)
    description = extract_description(context, page, item_id)

    if not title:
        logging.info("Skipped missing title: %s", listing_url)
        return None
    if price is None or price <= Decimal("800"):
        logging.info("Skipped price <= 800 or missing: %s", listing_url)
        return None
    if len(images) < 3:
        logging.info("Skipped fewer than 3 images: %s", listing_url)
        return None
    if not description:
        logging.info("Skipped missing description: %s", listing_url)
        return None
    if not is_taxidermy_related(title, description):
        logging.info("Skipped unrelated eBay result: %s", listing_url)
        return None

    return ListingRow(
        listing_url=listing_url,
        image_urls=images[:5],
        listing_title=title,
        full_description_text=description,
        price_usd=float(price),
        item_id=item_id,
    )


def load_progress(path: Path) -> list[ListingRow]:
    if not path.exists():
        return []
    rows: list[ListingRow] = []
    with path.open("r", encoding="utf-8") as handle:
        for line in handle:
            if not line.strip():
                continue
            data = json.loads(line)
            rows.append(
                ListingRow(
                    listing_url=data["listing_url"],
                    image_urls=data["image_urls"],
                    listing_title=data["listing_title"],
                    full_description_text=data["full_description_text"],
                    price_usd=float(data["price_usd"]),
                    item_id=data["item_id"],
                )
            )
    return rows


def append_progress(path: Path, row: ListingRow) -> None:
    path.parent.mkdir(exist_ok=True)
    with path.open("a", encoding="utf-8") as handle:
        handle.write(json.dumps(asdict(row), ensure_ascii=False) + "\n")


def validate_rows(rows: list[ListingRow], min_rows: int | None = None, max_rows: int | None = None) -> None:
    if min_rows is not None and len(rows) < min_rows:
        raise ValueError(f"Expected at least {min_rows} rows, found {len(rows)}.")
    if max_rows is not None and len(rows) > max_rows:
        raise ValueError(f"Expected at most {max_rows} rows, found {len(rows)}.")
    seen_urls: set[str] = set()
    seen_ids: set[str] = set()
    for index, row in enumerate(rows, start=1):
        if not row.listing_url:
            raise ValueError(f"Row {index} is missing listing URL.")
        if "/itm/" not in row.listing_url or not row.item_id.isdigit():
            raise ValueError(f"Row {index} is not a valid eBay item URL: {row.listing_url}")
        if row.listing_url in seen_urls:
            raise ValueError(f"Duplicate listing URL: {row.listing_url}")
        seen_urls.add(row.listing_url)
        if row.item_id in seen_ids:
            raise ValueError(f"Duplicate item ID: {row.item_id}")
        seen_ids.add(row.item_id)
        if not (3 <= len(row.image_urls) <= 5):
            raise ValueError(f"Row {index} has {len(row.image_urls)} image URLs.")
        if row.price_usd <= 800:
            raise ValueError(f"Row {index} price is not strictly above 800: {row.price_usd}")
        if not row.listing_title:
            raise ValueError(f"Row {index} is missing title.")
        if not row.full_description_text or HTML_TAG_RE.search(row.full_description_text):
            raise ValueError(f"Row {index} description is missing or contains HTML.")
        if not is_taxidermy_related(row.listing_title, row.full_description_text):
            raise ValueError(f"Row {index} does not appear taxidermy-related: {row.listing_url}")


def export_excel(rows: list[ListingRow], output_path: Path) -> None:
    output_path.parent.mkdir(exist_ok=True)
    dataframe = pd.DataFrame([row.to_excel_row() for row in rows], columns=COLUMNS)
    dataframe.to_excel(output_path, index=False, engine="openpyxl")

    workbook = load_workbook(output_path)
    sheet = workbook.active
    sheet.freeze_panes = "A2"
    widths = {
        "A": 24,
        "B": 60,
        "C": 55,
        "D": 90,
        "E": 14,
    }
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    for row in sheet.iter_rows(min_row=2):
        row[0].hyperlink = row[0].value
        row[0].style = "Hyperlink"
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
        row[2].alignment = Alignment(wrap_text=True, vertical="top")
        row[3].alignment = Alignment(wrap_text=True, vertical="top")
        row[4].number_format = "0.00"
    workbook.save(output_path)


def scrape(args: argparse.Namespace) -> list[ListingRow]:
    configure_logging()
    if args.fresh and args.progress_path.exists():
        args.progress_path.unlink()
    accepted_rows = [] if args.fresh else load_progress(args.progress_path)
    known_ids = {row.item_id for row in accepted_rows}
    logging.info("Starting with %s accepted rows", len(accepted_rows))
    if len(accepted_rows) >= args.target_count:
        return accepted_rows[: args.target_count]

    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=not args.headful)
        context = browser.new_context(
            locale="en-US",
            user_agent=(
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/125.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1440, "height": 1100},
        )
        page = context.new_page()
        try:
            candidate_urls: Iterable[str]
            if args.candidate_url:
                candidate_urls = [canonical_listing_url(url) for url in args.candidate_url]
            else:
                candidate_urls = iter_candidate_urls(
                    page,
                    args.queries,
                    args.max_pages_per_query,
                    known_ids,
                    args.buy_it_now_only,
                )
            for candidate_url in candidate_urls:
                if len(accepted_rows) >= args.target_count:
                    break
                try:
                    row = extract_listing(context, page, candidate_url)
                except RuntimeError:
                    raise
                except Exception as exc:  # noqa: BLE001 - one bad page should not end the run.
                    logging.warning("Listing failed %s: %s", candidate_url, exc)
                    continue
                if row is None or row.item_id in known_ids:
                    continue
                accepted_rows.append(row)
                known_ids.add(row.item_id)
                append_progress(args.progress_path, row)
                logging.info("Accepted %s/%s: %s", len(accepted_rows), args.target_count, row.listing_url)
                polite_pause(args.min_delay, args.max_delay)
                if len(accepted_rows) >= args.target_count:
                    break
        finally:
            context.close()
            browser.close()

    return accepted_rows[: args.target_count]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--mode", choices=("sample", "full"), default="sample")
    parser.add_argument("--target-count", type=int, default=None)
    parser.add_argument("--max-pages-per-query", type=int, default=8)
    parser.add_argument("--headful", action="store_true", help="Run Chromium visibly for manual verification challenges.")
    parser.add_argument("--fresh", action="store_true", help="Ignore previously accepted progress rows.")
    parser.add_argument("--buy-it-now-only", action="store_true", help="Restrict search results to Buy-It-Now listings.")
    parser.add_argument("--min-delay", type=float, default=1.5)
    parser.add_argument("--max-delay", type=float, default=4.0)
    parser.add_argument("--query", action="append", dest="queries", help="Add a search query. May be passed multiple times.")
    parser.add_argument("--only-custom-queries", action="store_true", help="Use only --query values instead of default queries.")
    parser.add_argument("--candidate-url", action="append", help="Validate a known item URL directly. May be passed multiple times.")
    parser.add_argument("--progress-path", type=Path, default=PROGRESS_PATH)
    parser.add_argument("--output", type=Path, default=None)
    args = parser.parse_args()

    if args.target_count is None:
        args.target_count = 10 if args.mode == "sample" else 500
    if args.output is None:
        args.output = (
            OUTPUT_DIR / "sample_ebay_taxidermy.xlsx"
            if args.mode == "sample"
            else OUTPUT_DIR / "ebay_taxidermy_listings.xlsx"
        )
    if args.only_custom_queries:
        if not args.queries:
            parser.error("--only-custom-queries requires at least one --query value.")
        args.queries = unique_in_order(args.queries)
    else:
        args.queries = unique_in_order([*DEFAULT_QUERIES, *(args.queries or [])])
    return args


def main() -> int:
    args = parse_args()
    rows = scrape(args)
    min_rows = 5 if args.mode == "sample" else args.target_count
    max_rows = 10 if args.mode == "sample" else None
    validate_rows(rows, min_rows=min_rows, max_rows=max_rows)
    export_excel(rows, args.output)
    logging.info("Wrote %s validated rows to %s", len(rows), args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
