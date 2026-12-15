"""Export public Divar apartment listings."""
import argparse
import csv
import re
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit

from openpyxl import Workbook, load_workbook
from playwright.sync_api import Error, sync_playwright

DEFAULT = "https://divar.ir/s/tehran/buy-apartment/niavaran"
CARD = 'a.kt-post-card__action[href^="/v/"]'
FIELDS = ["location", "area_m2", "year", "rooms", "price_per_m2", "floor",
          "elevator", "parking", "storage", "description"]


def parse_details(text):
    lines = [line.strip().strip("\u200f") for line in text.splitlines() if line.strip()]
    result = {}
    for i, line in enumerate(lines[:-1]):
        if lines[i:i+3] == ["متراژ", "ساخت", "اتاق"]:
            result.update(zip(["area_m2", "year", "rooms"], lines[i+3:i+6]))
        if line in ("قیمت هر متر", "طبقه"):
            result["floor" if line == "طبقه" else "price_per_m2"] = lines[i+1]
        if line == "توضیحات":
            break
    if "ویژگی‌ها و امکانات" in lines:
        start = lines.index("ویژگی‌ها و امکانات") + 1
        for key, name in zip(("elevator", "parking", "storage"), ("آسانسور", "پارکینگ", "انباری")):
            for value in lines[start:start+3]:
                if value in (name, name + " ندارد"):
                    result[key] = value
    return result


def enrich(tab, row):
    tab.goto(row["url"], wait_until="domcontentloaded")
    tab.locator(".kt-unexpandable-row__value, .kt-description-row__text--primary").first.wait_for(state="attached", timeout=12000)
    tab.wait_for_function("() => document.body.innerText.includes('توضیحات') || document.body.innerText.includes('قیمت هر متر')", timeout=12000)
    row.update(parse_details(tab.locator("body").inner_text()))
    location = tab.locator(".kt-info-row__title:visible")
    if location.count():
        row["location"] = location.first.inner_text()
    paragraphs = tab.locator("p.kt-description-row__text--primary:not(.kt-description-row__text--small):visible")
    if tab.get_by_text("توضیحات", exact=True).count():
        paragraphs.first.wait_for(timeout=5000)
        row["description"] = paragraphs.first.inner_text()


def collect(url, pages, limit, details):
    seen = set()
    with sync_playwright() as p:
        try:
            browser = p.chromium.launch(channel="chrome")
        except Error:
            browser = p.chromium.launch()
        context = browser.new_context(locale="fa-IR")
        tab = context.new_page()
        detail = context.new_page() if details else None
        tab.goto(url, wait_until="domcontentloaded")
        cards = tab.locator(CARD)
        cards.first.wait_for(timeout=25000)
        for page in range(pages):
            if page:
                time.sleep(2)
                suffix = "&" if "?" in url else "?"
                tab.goto(f"{url}{suffix}page={page}", wait_until="domcontentloaded")
                cards.first.wait_for(timeout=20000)
            batch = cards.evaluate_all("""cards => cards.map(a => {
                const text = cls => a.querySelector('.kt-post-card__' + cls)?.innerText || '';
                return {url:a.href, title:text('title'), price_text:text('description'),
                        summary:text('bottom-description')};
            })""")
            if page and all(urlsplit(r["url"]).path.split("/")[-1] in seen for r in batch):
                print("No new cards on this page.")
                break
            for row in batch:
                parts = urlsplit(row["url"])
                token = parts.path.split("/")[-1]
                if parts.netloc != "divar.ir" or not token or token in seen or not row["title"]:
                    continue
                seen.add(token)
                row["ad_id"] = token
                if details:
                    row.update(dict.fromkeys(FIELDS, ""))
                    time.sleep(2)
                    try:
                        enrich(detail, row)
                    except Error as exc:
                        print("Details unavailable:", token, str(exc).splitlines()[0])
                yield row
                if len(seen) >= limit:
                    return


def safe(value):
    if isinstance(value, str) and value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def export(rows, directory):
    directory.mkdir(parents=True, exist_ok=True)
    base = directory / datetime.now().strftime("divar_%Y%m%d_%H%M%S_%f")
    book = Workbook()
    sheet = book.active
    sheet.freeze_panes = "A2"
    sheet.sheet_view.rightToLeft = True
    with base.with_suffix(".csv").open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        for values in [list(rows[0])] + [list(row.values()) for row in rows]:
            cells = [safe(v) for v in values]
            writer.writerow(cells)
            sheet.append(cells)
    sheet.auto_filter.ref = sheet.dimensions
    book.save(base.with_suffix(".xlsx"))
    return base


def config_url(path):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        config = dict(book.active.iter_rows(min_row=2, max_col=2, values_only=True))
    finally:
        book.close()
    if config.get("entrypoint_url"):
        return config["entrypoint_url"].replace("https://api.divar.ir/v8/web-search/",
                                                "https://divar.ir/s/")
    if not config.get("neighborhood"):
        raise ValueError("Missing neighborhood or entrypoint_url")
    return DEFAULT.rsplit("/", 1)[0] + "/" + str(config["neighborhood"])


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    source = parser.add_mutually_exclusive_group()
    source.add_argument("--url", help="Public Divar search URL without page parameter")
    source.add_argument("--config", type=Path, help="Legacy Excel search location")
    parser.add_argument("--pages", type=int, default=1)
    parser.add_argument("--limit", type=int, default=24)
    parser.add_argument("--details", action="store_true", help="Fetch public apartment attributes and descriptions")
    parser.add_argument("--output", type=Path, default=Path("output"))
    args = parser.parse_args()
    if min(args.pages, args.limit) < 1:
        parser.error("Pages and limit must be positive")
    try:
        url = config_url(args.config) if args.config else args.url or DEFAULT
        if not url.startswith("https://divar.ir/s/") or re.search(r"[?&]page=", url):
            raise ValueError("Use a Divar search URL without pagination")
        rows = list(collect(url, args.pages, args.limit, args.details))
        if not rows:
            raise ValueError("No public listings found")
        print(f"{len(rows)} listings saved to {export(rows, args.output)} (.csv and .xlsx)")
        if args.details:
            print("Descriptions found:", sum(bool(row["description"]) for row in rows))
    except (OSError, ValueError, KeyError, Error) as error:
        parser.exit(1, f"Export failed: {error}\n")


if __name__ == "__main__":
    main()
