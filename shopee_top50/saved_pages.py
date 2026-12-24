"""Build the Top 50 workbooks from bestseller pages the user saved by hand.

Works offline: it only reads files, and never opens Chrome or contacts Shopee.
"""

import email
import re

from datetime import datetime
from email import policy
from pathlib import Path
from urllib.parse import parse_qs, urljoin, urlsplit

from bs4 import BeautifulSoup

from .checkpoint import save_checkpoint
from .config import BASE_DIR, MAIN_CATEGORIES, OUTPUT_DIR, SAVED_PAGES_DIR, TOP_PER_CATEGORY, output_name
from .excel_export import save_results
from .rows import create_row, top_listing_rows
from .sold import parse_listing_sold
from .urls import category_ids, first_valid_image, product_key


BESTSELLER_LABELS = {"สินค้าขายดี", "สินค้าขายดีที่สุด", "ขายดี", "Top Sales"}
PRICE_LABELS = ("ราคาพิเศษสำหรับลูกค้าใหม่", "Flash Sale")
# A range needs a second ฿, or the "-99%" discount badge would look like one.
CARD_PRICE = re.compile(r"฿\s*[\d,]+(?:\.\d+)?(?:\s*[-–]\s*฿\s*[\d,]+(?:\.\d+)?)?")
# "Webpage, Complete" replaces image URLs with local copies that keep Shopee's image ID.
IMAGE_ID = re.compile(r"[a-z]{2}-\d+-[a-z0-9]+-[a-z0-9]+", re.I)


def read_saved_file(path):
    """Return (original page URL, HTML) from an .mhtml or .html file saved by a browser."""
    data = path.read_bytes()
    if path.suffix.lower() in {".mhtml", ".mht"}:
        message = email.message_from_bytes(data, policy=policy.default)
        for part in message.walk():
            if part.get_content_type() == "text/html":
                url = message.get("Snapshot-Content-Location") or part.get("Content-Location") or ""
                # Long header values can be folded across lines.
                return re.sub(r"\s+", "", str(url)), part.get_payload(decode=True).decode("utf-8", "replace")
        return "", ""
    html = data.decode("utf-8", "replace")
    match = re.search(r"saved from url=\(\d+\)(\S+)", html[:5000])
    return (match.group(1) if match else ""), html


def card_image(card, page_url):
    values = []
    for image in card.select("img"):
        for name in ("src", "data-src", "data-original"):
            value = image.get(name) or ""
            local = not urlsplit(value).scheme and not value.startswith("//")
            image_id = IMAGE_ID.match(re.split(r"[\\/]", value)[-1]) if local else None
            if image_id:
                values.append(f"https://down-th.img.susercontent.com/file/{image_id.group()}")
            elif not local or not value.startswith("."):
                values.append(value)
    return first_valid_image(values, page_url)


def page_url_from_html(soup):
    """Rebuild the listing URL when the browser did not store it in the file."""
    canonical = soup.select_one('link[rel="canonical"]')
    selected = soup.select_one(".shopee-sort-by-options__option--selected")
    current = soup.select_one(".shopee-mini-page-controller__current")
    if canonical is None:
        return ""
    page = current.get_text(strip=True) if current else "1"
    page = int(page) - 1 if page.isdecimal() and int(page) else 0
    bestseller = selected is not None and selected.get_text(strip=True) in BESTSELLER_LABELS
    return f"{canonical.get('href', '')}?page={page}" + ("&sortBy=sales" if bestseller else "")


def read_card(link, card, page_url):
    url = urljoin(page_url, link["href"])
    key = product_key(url)
    text = card.get_text("\n", strip=True)
    # The crossed-out price is the original one, not what the buyer pays.
    crossed = [price for node in card.select(".line-through")
               for price in CARD_PRICE.findall(node.get_text("\n", strip=True))]
    prices = CARD_PRICE.findall(text)
    for price in crossed:
        if price in prices:
            prices.remove(price)
    prices = {re.sub(r"\s+", "", price) for price in prices}
    notes = [label for label in PRICE_LABELS if label in text]
    if crossed:
        notes.append("ราคาเต็ม " + re.sub(r"\s+", "", crossed[0]))
    title = card.select_one(".line-clamp-2")
    star = card.select_one('img[alt="rating-star"]')
    rating = star.find_next_sibling("span") if star else None
    sold_count, sold_label = parse_listing_sold(text)
    return {
        "url": url, "shop_id": key[0], "item_id": key[1],
        "listing_title": " ".join(title.get_text(" ", strip=True).split()) if title else "",
        "listing_text": text,
        # Several different prices are ambiguous, so none is guessed.
        "listing_price": prices.pop() if len(prices) == 1 else "",
        "price_note": "; ".join(notes),
        "rating": rating.get_text(strip=True) if rating else "",
        "listing_main_image_url": card_image(card, page_url),
        "sold_count": sold_count, "sold_label": sold_label,
    }


def parse_cards(soup, page_url):
    """Return (items, unloaded positions) for the ranked grid, in page order."""
    items, unloaded = {}, []
    for position, card in enumerate(soup.select(".shopee-search-item-result__item"), 1):
        link = next((node for node in card.select("a[href]")
                     if product_key(urljoin(page_url, node["href"]))), None)
        if link is None:
            unloaded.append(position)
            continue
        item = read_card(link, card, page_url)
        items.setdefault((item["shop_id"], item["item_id"]), item)
    return list(items.values()), unloaded


def load_saved_page(path):
    """Return (category_id, page_number, rows, unloaded); raise ValueError when unusable."""
    url, html = read_saved_file(path)
    soup = BeautifulSoup(html, "html.parser")
    if not category_ids(url):
        url = page_url_from_html(soup)
    ids = category_ids(url) if url else ()
    label = next((name for key, name, _ in MAIN_CATEGORIES if ids == (key,)), None)
    if label is None:
        raise ValueError("ไม่ใช่หน้าหมวดหลักของ Shopee หรือไฟล์ไม่ได้บันทึก URL ไว้")
    query = parse_qs(urlsplit(url).query)
    if query.get("sortBy") != ["sales"]:
        raise ValueError("ไม่ใช่แท็บสินค้าขายดี (ต้องกดแท็บสินค้าขายดีก่อนบันทึก)")
    page = query.get("page", ["0"])[0]
    page_number = int(page) + 1 if page.isdecimal() else 1
    saved_at = datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    rows = []
    items, unloaded = parse_cards(soup, url)
    for item in items:
        row = create_row(item, url, page_number)
        row.update(source_category=label, sort_mode="bestseller", datetime=saved_at,
                   in_grid=True, price_note=item["price_note"], rating=item["rating"],
                   rating_source="Listing Page" if item["rating"] else "")
        rows.append(row)
    if not rows:
        raise ValueError("ไม่พบการ์ดสินค้าในไฟล์")
    return ids[0], page_number, rows, unloaded


def import_saved_pages(folder=None):
    """Write one set of result files per category; return True if every file was usable."""
    # By default also look beside the launcher, where a browser may save by mistake.
    folders = [Path(folder)] if folder else [SAVED_PAGES_DIR, BASE_DIR]
    if not folder:
        SAVED_PAGES_DIR.mkdir(parents=True, exist_ok=True)
    paths = sorted((path for place in folders if place.is_dir() for path in place.iterdir()
                    if path.suffix.lower() in {".mhtml", ".mht", ".html", ".htm"}),
                   key=lambda path: path.stat().st_mtime)
    if not paths:
        print("ไม่พบไฟล์ .mhtml หรือ .html ใน " + " หรือ ".join(map(str, folders)))
        return False
    success = True
    categories = {}
    for path in paths:
        try:
            category_id, page_number, rows, unloaded = load_saved_page(path)
        except (OSError, ValueError) as error:
            print(f"[ข้าม] {path.name}: {error}")
            success = False
            continue
        pages = categories.setdefault(category_id, {})
        if page_number in pages:
            print(f"[INFO] มีหน้า {page_number} ของหมวดนี้ซ้ำ ใช้ไฟล์ล่าสุด: {path.name}")
        pages[page_number] = rows
        print(f"[อ่านแล้ว] {path.name}: {len(rows)} สินค้า")
        if unloaded:
            print(f"[คำเตือน] มี {len(unloaded)} ช่องที่ยังไม่โหลดตอนบันทึก (ช่องที่ {', '.join(map(str, unloaded))})"
                  " อันดับจึงไม่ครบ")
            success = False

    for category_id, pages in categories.items():
        rows = [row for number in sorted(pages) for row in pages[number]]
        label = rows[0]["source_category"]
        top = top_listing_rows(rows)
        missing_pages = sorted(set(range(1, max(pages) + 1)) - set(pages))
        name = output_name(category_id, label)
        save_checkpoint(rows, OUTPUT_DIR / f"{name}_checkpoint.json")
        _, filtered, raw_ok, filtered_ok = save_results(rows, name, "อ่านจากหน้าที่ผู้ใช้บันทึกเอง")
        print(f"\n===== {label} =====")
        print(f"Top {TOP_PER_CATEGORY}: {len(top)} | มีราคา {sum(bool(row['price']) for row in top)}"
              f" | มียอดขาย {sum(row['sold_count'] is not None for row in top)}"
              f" | มีรูป {sum(bool(row['main_image_url']) for row in top)}")
        if missing_pages:
            print(f"[คำเตือน] ขาดหน้า {missing_pages} อันดับจึงไม่ถูกต้อง")
        if len(top) < TOP_PER_CATEGORY:
            print("[คำเตือน] ได้ไม่ครบ ให้เลื่อนจนสุดหน้าก่อนบันทึก หรือบันทึกหน้าถัดไปเพิ่ม")
        print("FILE:", filtered if filtered_ok else "บันทึกไม่สำเร็จ")
        success = success and raw_ok and filtered_ok and not missing_pages
    return success
