
# ==========================================================
# SHOPEE BESTSELLERS TOP 10 PER CATEGORY: 3 CHOSEN MAIN CATEGORIES
# Python + Semi-Automated Selenium
#
# Product Name
# Product URL
# Price
# Product Description
# Main Image URL
# Brand + Brand Inference
# Category
#
# Auto Scroll
# Auto Pagination
# Auto Save
#
# RAW retains occurrences; FILTERED uses Shop ID + Item ID
# NO IMAGE DOWNLOAD
# NEW FILE EVERY RUN
# ==========================================================

import argparse
import re
import json
import traceback

from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from time import sleep, monotonic
from urllib.parse import urlsplit, unquote, urljoin, urlunsplit, parse_qs
from uuid import uuid4

from bs4 import BeautifulSoup

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait

from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException,
    StaleElementReferenceException,
    ElementClickInterceptedException,
    JavascriptException
)


# ==========================================================
# 1. CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

OUTPUT_DIR = BASE_DIR / "shopee_main_categories_output"
CHROME_PROFILE = BASE_DIR / "shopee_schedule_chrome_profile"

TOP_PER_CATEGORY = 10
CATEGORIES_PER_RUN = 3
PRODUCTS_PER_BATCH = 15
BATCH_PAUSE_SECONDS = 5 * 60

MOBILE_TABLET_CATEGORY_ID = "11044951"
MOBILE_TABLET_CATEGORY_URL = "https://shopee.co.th/มือถือ-และ-แท็บเล็ต-cat.11044951"
COMPUTERS_CATEGORY_ID = "11044958"
# หมวดหลักทั้งหมดอ่านจากหน้าแรกของ Shopee แล้วเก็บในไฟล์นี้
# ลบหมวดที่ไม่ต้องการออกจากไฟล์ได้ หรืออ่านใหม่ด้วย --list-categories
SHOPEE_HOME_URL = "https://shopee.co.th/"
CATEGORY_FILE = BASE_DIR / "shopee_main_categories.json"
MIN_MAIN_CATEGORIES = 10
KNOWN_LABELS = {
    MOBILE_TABLET_CATEGORY_ID: "มือถือและแท็บเล็ต",
    COMPUTERS_CATEGORY_ID: "คอมพิวเตอร์และแล็ปท็อป",
}
# หมวดย่อยที่ยังเลือกได้ด้วย --category-id
EXTRA_TARGETS = (
    ("11045117", "โทรศัพท์มือถือ", "https://shopee.co.th/โทรศัพท์มือถือ-cat.11044951.11045117"),
    ("11045118", "แท็บเล็ต", "https://shopee.co.th/แท็บเล็ต-cat.11044951.11045118"),
)
# หมวดที่ต้องมีข้อความยืนยันว่าเป็น "มือ 1" (เกณฑ์เดิม)
# หมวดอื่นรับสินค้าที่ไม่ระบุสภาพด้วย แต่ยังตัดมือสองและรายการที่ต้องตรวจสภาพ
STRICT_NEW_CATEGORY_IDS = {MOBILE_TABLET_CATEGORY_ID, COMPUTERS_CATEGORY_ID}


OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

RUN_ID = (
    datetime.now().strftime("%Y%m%d_%H%M%S")
    + "_"
    + uuid4().hex[:6]
)

DEBUG_DIR = OUTPUT_DIR / "debug" / RUN_ID

PAGE_TIMEOUT = 20

# Product detail readiness (seconds); listing timeout is unchanged.
PRODUCT_MIN_WAIT = 10.0
PRODUCT_READY_TIMEOUT = 60.0
PRODUCT_POLL_INTERVAL = 1.5
PRODUCT_STABLE_CHECKS = 2
SCROLL_PAUSE = 2
BOTTOM_CHECKS = 5
MAX_SCROLLS_PER_PAGE = 300
SAVE_EVERY = 10
MAX_DEBUG_FILES = 3

SHOPEE_HOSTS = {
    "shopee.co.th",
    "www.shopee.co.th"
}

BLOCK_MESSAGES = (
    "access blocked",
    "access denied",
    "too many requests",
    "verify you are human",
    "verify that you are human",
    "ยืนยันว่าคุณไม่ใช่หุ่นยนต์",
    "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ",
    "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม"
)

NEXT_SELECTORS = (
    ".shopee-page-controller .shopee-icon-button--right",
    ".shopee-mini-page-controller__next-btn",
    'button[aria-label="หน้าถัดไป"]',
    'button[aria-label="Next page" i]',
    'a[rel="next"]'
)

PRICE_SELECTORS = (
    '[itemprop="price"]',
    '[data-testid="product-price"]',
    '[class*="product-price"]',
    '[class*="current-price"]',
    '[class*="sale-price"]',
    '[class*="price-main"]'
)

IMAGE_SELECTORS = (
    '[itemprop="image"]',
    '[data-testid="product-image"] img',
    '[class*="product-image"] img',
    '[class*="product-gallery"] img',
    '[class*="product-carousel"] img'
)

MODEL_PATTERN = re.compile(
    r"(?:iphone|ไอโฟน)\s*"
    r"(?:\d{1,2}|x(?:s|r)?|se|air)",
    re.IGNORECASE
)

APPLE_PATTERN = re.compile(
    r"\bapple\b|\biphone\b|"
    r"ไอโฟน|แอปเปิล|แอปเปิ้ล",
    re.IGNORECASE
)

ACCESSORY_PATTERN = re.compile(
    r"เคส|case\b|ฟิล์ม|"
    r"สายชาร์จ|หัวชาร์จ|charger\b|"
    r"อะไหล่|แบตเตอรี่|battery\b|"
    r"กระจกกันรอย|เมนบอร์ด|"
    r"กล่องเปล่า|เครื่องจำลอง|"
    r"dummy|รับซ่อม|ค่ามัดจำ|เงินดาวน์",
    re.IGNORECASE
)

PRICE_PATTERN = re.compile(
    r"฿\s*[\d,]+(?:\.\d+)?"
    r"(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?"
)

REQUIRED_FIELDS = (
    "name",
    "price",
    "description",
    "main_image_url",
    "brand",
    "category"
)


CORE_FIELDS = tuple(field for field in REQUIRED_FIELDS if field != "brand")
FIELD_SOURCES = {
    "price": "price_source",
    "main_image_url": "image_source",
    "brand": "brand_source",
    "category": "category_source",
}


class StopCollection(Exception):
    pass


# ==========================================================
# 2. DATE AND TIME
# ==========================================================

def now():

    return datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )


# ==========================================================
# 3. CLEAN TEXT
# ==========================================================

def clean_text(value):

    if value is None:
        return ""

    if isinstance(value, dict):

        return clean_text(
            value.get("name", "")
        )

    if isinstance(value, list):

        return " > ".join(
            text
            for item in value
            if (text := clean_text(item))
        )

    return str(value).strip()


# ==========================================================
# 4. PRODUCT URL PARSER
# ใช้แยก ID เท่านั้น
# ไม่ใช้ตัดสินค้าซ้ำ
# ==========================================================

def product_key(url):

    try:

        parsed = urlsplit(url)

        if parsed.scheme not in {"http", "https"}:
            return None

        if parsed.hostname not in SHOPEE_HOSTS:
            return None

        path = unquote(parsed.path).rstrip("/")

        match = re.fullmatch(
            r"/product/(\d+)/(\d+)",
            path
        )

        if match is None:

            match = re.search(
                r"(?:-i\.|/i\.)(\d+)\.(\d+)$",
                path
            )

        return match.groups() if match else None

    except (ValueError, TypeError):

        return None


# ==========================================================
# 5. NORMALIZE BRAND
# ==========================================================

NO_BRAND_VALUES = {"", "no brand", "nobrand", "ไม่มีแบรนด์", "ไม่มียี่ห้อ", "อื่นๆ", "others", "other"}


def normalize_brand(brand):
    """Turn a page brand such as "Samsung(ซัมซุง)" into one spelling per brand."""
    brand = clean_text(brand)
    parts = [part.strip() for part in re.split(r"[()（）]", brand) if part.strip()]
    # "Samsung(ซัมซุง)" or "แอปเปิล(Apple)": keep the Latin-script name.
    latin = [part for part in parts if re.search(r"[A-Za-z]", part)]
    name = (latin or parts or [""])[0]
    if name.casefold().replace(" ", "") in NO_BRAND_VALUES:
        return ""
    for canonical, pattern in TITLE_BRAND_PATTERNS:
        if pattern.fullmatch(name) or canonical.casefold() == name.casefold():
            return canonical
    return name


# ==========================================================
# 6. BRAND INFERENCE
# วิเคราะห์แบรนด์จาก Category และ Product Name
# ==========================================================

TITLE_BRAND_PATTERNS = tuple(
    (brand, re.compile(pattern, re.I))
    for brand, pattern in (
        ("Apple", r"\b(?:apple|iphone|ipad)\b|ไอโฟน|ไอแพด|แอปเปิล|แอปเปิ้ล"),
        ("Samsung", r"\bsamsung(?:hero)?\b|ซัมซุง|\bgalaxy\s*(?:tab|[asmzf]\s*\d)"),
        ("Xiaomi", r"\b(?:xiaomi|redmi)\b|เสี่ยวหมี่|เรดมี"),
        ("POCO", r"\bpoco\b"),
        ("OPPO", r"\b[o0]ppo\b|ออปโป้"),
        ("vivo", r"\bvivo\b|วีโว่"),
        ("realme", r"\brealme\b|เรียลมี"),
        ("HONOR", r"\bhonor\b|ออเนอร์"),
        ("HUAWEI", r"\bhuawei\b|หัวเว่ย"),
        ("Lenovo", r"\blenovo\b|เลอโนโว"),
        ("Sony", r"\bsony\b|\bxperia\b|โซนี่"),
        ("Nokia", r"\bnokia\b|โนเกีย"),
        ("Motorola", r"\bmotorola\b|โมโตโรล่า"),
        ("OnePlus", r"\boneplus\b"),
        ("Google", r"\bgoogle\s+pixel\b"),
        ("Nothing", r"\bnothing\s+phone\b"),
        ("Infinix", r"\binfinix\b"),
        ("TECNO", r"\btecno\b"),
        ("itel", r"\bitel\b"),
        ("ASUS", r"\basus\b|เอซุส"),
        ("TCL", r"\btcl\b"),
        ("Alldocube", r"\balldocube\b"),
        ("Teclast", r"\bteclast\b"),
        ("Blackview", r"\bblackview\b"),
        ("DOOGEE", r"\bdoogee\b"),
        ("Ulefone", r"\bulefone\b"),
        ("Beyond", r"\bbeyond\s+\d"),
    )
)


def infer_brand(product_name):
    title = clean_text(product_name)
    primary = re.split(
        r"สำหรับ|รองรับ|ใช้กับ|เข้ากันได้กับ|\b(?:for|compatible with|fits)\b", title, maxsplit=1, flags=re.I
    )[0]
    found = {}
    for brand, pattern in TITLE_BRAND_PATTERNS:
        match = pattern.search(primary)
        if match:
            found[brand] = match.start()
    if len(found) != 1:
        return "", "Missing"
    brand, position = found.popitem()
    # An accessory word before the brand ("เคส iPhone 15") marks an accessory.
    # Words after it ("แบตเตอรี่ 5000mAh", "แถมเคส", "ไม่มีสายชาร์จ") describe the phone.
    accessory = ACCESSORY_PATTERN.search(primary)
    if accessory and accessory.start() < position:
        return "", "Missing"
    return brand, "Product Name (inferred)"


# ==========================================================
# 7. CLASSIFY PRODUCT
# คัดกรองประเภทสินค้าเท่านั้น
# ไม่ตัดรายการซ้ำ
# ==========================================================

def classify_product(name, brand="", category=""):
    # The selected category, not a brand/model keyword, defines scope.
    # Missing names are retained for review.
    return "Category Product" if clean_text(name) else "Review"


# ==========================================================
# 8. VALIDATE IMAGE URL
# ==========================================================

def allowed_image_url(url):

    try:

        parsed = urlsplit(url)

        host = parsed.hostname or ""

        path = parsed.path.lower()

        if parsed.scheme != "https":

            return False

        if not path.strip("/"):

            return False

        allowed_host = (

            host == "susercontent.com"

            or host.endswith(".susercontent.com")

            or host == "shopee.co.th"

            or host.endswith(".shopee.co.th")

            or host == "shopeemobile.com"

            or host.endswith(".shopeemobile.com")

        )

        if not allowed_host:

            return False

        excluded_words = (

            "logo",

            "favicon",

            "placeholder",

            "sprite",

            "icon-",

            "payment-logo",

            "loading"

        )

        if any(
            word in path
            for word in excluded_words
        ):

            return False

        if product_key(url):
            return False

        if host in SHOPEE_HOSTS and not re.search(
            r"\.(?:jpg|jpeg|png|webp|gif|avif)(?:$|@)", path, re.I
        ) and "/file/" not in path:
            return False

        if path.endswith(".svg"):

            return False

        return True

    except (ValueError, TypeError):

        return False


def first_valid_image(values, page_url):
    """Return the first valid image URL, without retaining other images."""
    if isinstance(values, (list, tuple)):
        for item in values:
            url = first_valid_image(item, page_url)
            if url:
                return url
    elif isinstance(values, dict):
        for key in ("contentUrl", "url"):
            url = first_valid_image(values.get(key), page_url)
            if url:
                return url
    elif isinstance(values, str):
        value = values.strip()
        if value:
            url = urljoin(page_url, value)
            if allowed_image_url(url):
                return url
    return ""


# ==========================================================
# 9. READ PAGE
# อ่านข้อมูลจากหน้าผลการค้นหา
# ==========================================================

SOLD_NUMBER = r"(?P<number>(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?)"
SOLD_AMOUNT = SOLD_NUMBER + r"[ \t]*(?P<unit>พัน|หมื่น|แสน|ล้าน|[kKmM])?[ \t]*\+?"
SOLD_PERIOD = r"(?:[ \t]*(?P<monthly>/[ \t]*เดือน|ต่อเดือน|monthly|/[ \t]*month))?"
SOLD_PATTERNS = (
    re.compile(r"(?:ขายแล้ว|ขายได้|จำหน่ายแล้ว)[ \t]*" + SOLD_AMOUNT + r"(?:[ \t]*ชิ้น)?" + SOLD_PERIOD + r"(?![0-9.,])", re.I),
    re.compile(r"(?<![0-9.,])" + SOLD_AMOUNT + r"[ \t]*(?:ชิ้น[ \t]*)?(?:ขายแล้ว|sold\b)" + SOLD_PERIOD, re.I),
    re.compile(r"\bsold[ \t]+" + SOLD_AMOUNT + SOLD_PERIOD + r"(?![0-9.,])", re.I),
)
SOLD_MULTIPLIERS = {"พัน": 1_000, "หมื่น": 10_000, "แสน": 100_000,
                    "ล้าน": 1_000_000, "k": 1_000, "m": 1_000_000}


def parse_listing_sold(text):
    hits = {}
    for pattern in SOLD_PATTERNS:
        for match in pattern.finditer(text):
            number = float(match["number"].replace(",", ""))
            unit = (match["unit"] or "").casefold()
            if not unit and not number.is_integer():
                continue
            count = int(number * SOLD_MULTIPLIERS.get(unit, 1))
            hits[count] = match.group().strip()
    if len(hits) != 1:
        return None, ""
    return next(iter(hits.items()))


def exact_sold_label(label):
    """Read an integer only from a complete, unabridged public sales label."""
    text = " ".join((label or "").split())
    if "+" in text:
        return None
    for pattern in SOLD_PATTERNS:
        match = pattern.fullmatch(text)
        if match and not match["unit"] and "." not in match["number"]:
            amount = int(match["number"].replace(",", ""))
            return amount, "Monthly" if match["monthly"] else "Unspecified", text
    return None


def read_detail_sold(driver, name):
    """Find a visible sold label in the product header, near its verified title."""
    labels = driver.execute_script(r"""
        const normalize = text => (text || '').replace(/\s+/g, ' ').trim();
        const title = normalize(arguments[0]);
        const heading = Array.from(document.querySelectorAll('h1, [data-testid="product-title"]'))
            .find(node => node.getClientRects().length && normalize(node.innerText) === title);
        if (!heading) return [];
        const relevant = text => text.length <= 64 && /[0-9]/.test(text) &&
            /ขายแล้ว|ขายได้|จำหน่ายแล้ว|\bsold\b/i.test(text);
        let block = heading.parentElement;
        for (let depth = 0; block && depth < 5; depth++, block = block.parentElement) {
            if (block === document.body || normalize(block.innerText).length > 750 ||
                block.querySelector('a[href*="-i."], a[href*="/product/"]')) break;
            const nodes = Array.from(block.querySelectorAll('div, span, button, [aria-label]'));
            const matches = nodes.filter(node => node.getClientRects().length)
                .map(node => normalize(node.innerText))
                .filter(relevant);
            if (matches.length) return Array.from(new Set(matches));
        }
        return [];
    """, name)
    public_labels = [label for label in labels or [] if any(
        pattern.fullmatch(label) for pattern in SOLD_PATTERNS
    )]
    exact = [reading for label in public_labels if (reading := exact_sold_label(label)) is not None]
    if len({(reading[0], reading[1]) for reading in exact}) == 1:
        return exact[0][2]
    if not exact and len(set(public_labels)) == 1:
        return public_labels[0]
    return ""


RATING_KEYS = ("rating", "rating_count", "rating_source")

# Product header: "4.9" (average, beside the stars) and "1.3k รีวิว" (count).
READ_HEADER_RATING_JS = r"""
    const normalize = text => (text || '').replace(/\s+/g, ' ').trim();
    const visible = node => node.getClientRects().length > 0;
    const title = normalize(arguments[0]);
    const heading = Array.from(document.querySelectorAll('h1, [data-testid="product-title"]'))
        .find(node => visible(node) && normalize(node.innerText) === title);
    if (!heading) return null;
    const averageText = /^[0-5](?:[.,][0-9]{1,2})?$/;
    const countText = /^[0-9][0-9.,]*\s*(?:พัน|หมื่น|แสน|ล้าน|[kKmM])?\+?\s*(?:รีวิว|คะแนน|ratings?|reviews?)$/i;
    const noRating = /^(?:ยังไม่มีคะแนน|ยังไม่มีรีวิว|no ratings? yet|no reviews? yet)$/i;
    let block = heading.parentElement;
    for (let depth = 0; block && depth < 5; depth++, block = block.parentElement) {
        if (block === document.body || normalize(block.innerText).length > 750 ||
            block.querySelector('a[href*="-i."], a[href*="/product/"]')) break;
        const nodes = Array.from(block.querySelectorAll('button, [role="button"], div, span')).filter(visible);
        const texts = nodes.map(node => normalize(node.innerText));
        // The average sits alone in its control, next to the star icons.
        const average = nodes.find((node, i) => node.children.length === 0 && averageText.test(texts[i]) &&
            node.parentElement && normalize(node.parentElement.innerText) === texts[i]);
        const count = texts.find(text => countText.test(text));
        const none = texts.find(text => noRating.test(text));
        if (average || count || none) {
            return {average: average ? normalize(average.innerText) : '', count: count || '', none: none || ''};
        }
    }
    return null;
"""


def read_rating(driver, product, name):
    """Average rating and rating count: JSON-LD first, then the product header."""
    aggregate = product.get("aggregateRating") if isinstance(product, dict) else None
    if isinstance(aggregate, dict):
        try:
            average = round(float(str(aggregate.get("ratingValue")).replace(",", ".")), 2)
        except ValueError:
            average = None
        count = aggregate.get("ratingCount") or aggregate.get("reviewCount")
        if average is not None and 0 < average <= 5:
            return {"rating": average, "rating_count": clean_text(count), "rating_source": "Product JSON-LD"}

    header = driver.execute_script(READ_HEADER_RATING_JS, name) or {}
    average = (header.get("average") or "").replace(",", ".")
    count = re.sub(r"\s*(?:รีวิว|คะแนน|ratings?|reviews?)$", "", header.get("count") or "", flags=re.I)
    if average:
        return {"rating": float(average), "rating_count": count, "rating_source": "Product Header"}
    if header.get("none"):
        return {"rating": "", "rating_count": "0", "rating_source": "ยังไม่มีคะแนน"}
    return {"rating": "", "rating_count": count, "rating_source": "Missing"}


STOCK_INTEGER = r"(?P<count>[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)"
EXACT_STOCK_PATTERNS = (
    re.compile(
        r"(?:มีสินค้า(?:ทั้งหมด|พร้อมส่ง)?|สินค้าในสต็อก|จำนวนสินค้าในสต็อก|จำนวนสต็อก|สต็อก(?:คงเหลือ)?"
        r"|สินค้าคงเหลือ|in stock|stock(?: remaining)?|available)"
        r"\s*[:：]?\s*" + STOCK_INTEGER + r"\s*(?:ชิ้น|pieces?|items?|units?)?",
        re.I,
    ),
    re.compile(r"(?:คงเหลือ|เหลือ(?:เพียง)?|มี)\s*" + STOCK_INTEGER + r"\s*ชิ้น", re.I),
    re.compile(STOCK_INTEGER + r"\s*(?:ชิ้น|pieces?|items?|units?)?\s*(?:available|in stock)", re.I),
)
OUT_OF_STOCK_LABELS = {
    "สินค้าหมด", "หมดสต็อก", "หมดชั่วคราว", "out of stock", "sold out",
}
IN_STOCK_LABELS = {"มีสินค้า", "มีสินค้าพร้อมส่ง", "สินค้าพร้อมส่ง", "in stock", "available"}


def read_stock_panel(driver):
    """Read visible text beside the quantity control in the purchasing panel."""
    return driver.execute_script(r"""
        const normalize = (text) => (text || '').replace(/\s+/g, ' ').trim();
        const visible = (node) => node.getClientRects().length > 0;
        const quantityControls = document.querySelectorAll(
            '.shopee-input-quantity, [data-testid="quantity-selector"], ' +
            'input[aria-label="Quantity"], input[aria-label="จำนวน"]'
        );
        const groups = new Set();
        const labels = new Set();
        for (const control of quantityControls) {
            if (!visible(control)) continue;
            let block = control.parentElement;
            for (let depth = 0; block && depth < 4; depth++, block = block.parentElement) {
                if (block === document.body || normalize(block.innerText).length > 1400 ||
                    block.querySelector('a[href*="-i."], a[href*="/product/"]')) break;
                for (const node of block.querySelectorAll('div, span, p, small, button')) {
                    if (!visible(node)) continue;
                    const text = normalize(node.innerText);
                    if (text && text.length <= 72) labels.add(text);
                }
                for (const option of block.querySelectorAll(
                    '.selection-box-selected, ' +
                    '.product-variation--selected, .product-variation[aria-pressed="true"], ' +
                    '.product-variation[aria-checked="true"]'
                )) {
                    if (visible(option) && normalize(option.innerText)) {
                        groups.add(normalize(option.innerText));
                    }
                }
            }
        }
        return {labels: Array.from(labels), options: Array.from(groups)};
    """) or {}


def stock_fields(panel):
    labels = {" ".join(label.split()) for label in panel.get("labels", [])}
    counts = {}
    for label in sorted(labels):
        for pattern in EXACT_STOCK_PATTERNS:
            match = pattern.fullmatch(label)
            if match:
                counts.setdefault(int(match["count"].replace(",", "")), label)
    unavailable = next((label for label in sorted(labels) if label.casefold() in OUT_OF_STOCK_LABELS), "")
    available = next((label for label in sorted(labels) if label.casefold() in IN_STOCK_LABELS), "")
    if len(counts) > 1 or (unavailable and (available or any(counts))) or (available and 0 in counts):
        return {"stock_status": "ข้อมูลขัดกัน", "stock_label": " | ".join(
            dict.fromkeys([*counts.values(), *filter(None, (unavailable, available))])
        )}
    if counts:
        count, evidence = next(iter(counts.items()))
        result = {"stock_count": count, "stock_status": "มีสินค้า" if count else "สินค้าหมด", "stock_label": evidence}
    elif unavailable or available:
        result = {"stock_status": "สินค้าหมด" if unavailable else "มีสินค้า",
                  "stock_label": unavailable or available}
    else:
        return {"stock_status": "ไม่แสดง"}
    options = panel.get("options") or []
    result["stock_scope"] = "ตัวเลือกที่หน้าแสดง" if options else "ไม่ระบุขอบเขต"
    result["stock_options"] = " | ".join(options)
    return result


STOCK_KEYS = (
    "stock_count", "stock_status", "stock_label", "stock_scope", "stock_options",
    "stock_by_option", "stock_method", "stock_max_quantity",
)

# Stock probe: type a quantity far above any stock. Shopee lowers the box to the
# largest quantity it allows and shows "มีสินค้าทั้งหมด N ชิ้น" beside it.
# The probe never clicks add-to-cart or buy, and puts the quantity back afterwards.
STOCK_PROBE_QUANTITY = 99999
STOCK_PROBE_PAUSE = 1.2

FIND_QUANTITY_INPUT_JS = r"""
    const visible = node => node.getClientRects().length > 0;
    for (const control of document.querySelectorAll(
        '.shopee-input-quantity, [data-testid="quantity-selector"]'
    )) {
        if (!visible(control)) continue;
        const input = control.querySelector('input');
        if (input && visible(input) && !input.disabled && !input.readOnly) return input;
    }
    return Array.from(document.querySelectorAll(
        'input[aria-label="Quantity"], input[aria-label="จำนวน"]'
    )).find(node => visible(node) && !node.disabled && !node.readOnly) || null;
"""


def set_quantity(driver, field, value):
    """Replace the quantity box value like a typing user, then leave the box."""
    driver.execute_script("arguments[0].focus(); arguments[0].select();", field)
    field.send_keys(str(value))
    field.send_keys(Keys.TAB)


def probe_stock_by_quantity(driver):
    """Read the stock Shopee reveals when the quantity box exceeds it."""
    field = driver.execute_script(FIND_QUANTITY_INPUT_JS)
    if field is None:
        return {"stock_method": "ไม่พบช่องจำนวน"}
    original = (field.get_attribute("value") or "").strip()
    if not original.isdecimal() or int(original) < 1:
        original = "1"
    try:
        set_quantity(driver, field, STOCK_PROBE_QUANTITY)
        sleep(STOCK_PROBE_PAUSE)
        fields = stock_fields(read_stock_panel(driver))
        current = driver.execute_script(FIND_QUANTITY_INPUT_JS) or field
        clamped = (current.get_attribute("value") or "").replace(",", "").strip()
    except WebDriverException:
        return {"stock_method": "ทดลองกรอกจำนวนไม่สำเร็จ"}
    finally:
        try:
            current = driver.execute_script(FIND_QUANTITY_INPUT_JS)
            if current is not None:
                set_quantity(driver, current, original)
                sleep(0.3)
        except WebDriverException:
            pass

    result = {"stock_method": "กรอกจำนวนเกินสต็อก"}
    # The box value alone can be a per-order purchase limit, so it is kept
    # separately and never reported as stock without Shopee's stock label.
    if clamped.isdecimal() and 0 < int(clamped) < STOCK_PROBE_QUANTITY:
        result["stock_max_quantity"] = int(clamped)
    if fields.get("stock_count") is not None:
        result.update(fields)
    return result


def read_stock(driver):
    """Read the stock label as shown; probe the quantity box only if no number is shown."""
    fields = stock_fields(read_stock_panel(driver))
    if fields.get("stock_count") is not None:
        fields["stock_method"] = "ข้อความบนหน้า"
        return fields
    if fields.get("stock_status") == "สินค้าหมด":
        return fields
    probe = probe_stock_by_quantity(driver)
    if probe.get("stock_count") is not None:
        return probe
    fields.update({key: value for key, value in probe.items() if key != "stock_count"})
    return fields


MAX_VARIANT_COMBINATIONS = 60
VARIANT_CLICK_PAUSE = 1.2

FIND_VARIANT_GROUPS_JS = r"""
    const visible = node => node.getClientRects().length > 0;
    const control = Array.from(document.querySelectorAll(
        '.shopee-input-quantity, [data-testid="quantity-selector"]'
    )).find(visible);
    if (!control) return [];
    const optionSelector = 'button.selection-box-selected, button.selection-box-unselected, ' +
        'button.product-variation';
    let block = control.parentElement;
    for (let depth = 0; block && depth < 8; depth++, block = block.parentElement) {
        if (block === document.body || block.querySelector('a[href*="-i."], a[href*="/product/"]')) break;
        const options = Array.from(block.querySelectorAll(optionSelector)).filter(visible);
        if (!options.length) continue;
        const groups = new Map();
        for (const option of options) {
            const parent = option.parentElement;
            if (!groups.has(parent)) groups.set(parent, []);
            groups.get(parent).push(option);
        }
        return Array.from(groups.values());
    }
    return [];
"""


def option_state(driver, button):
    return driver.execute_script(r"""
        const b = arguments[0];
        const cls = b.className || '';
        return {
            text: (b.innerText || b.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim(),
            selected: /selection-box-selected|product-variation--selected/.test(cls) ||
                b.getAttribute('aria-pressed') === 'true' || b.getAttribute('aria-checked') === 'true',
            disabled: b.disabled || b.getAttribute('aria-disabled') === 'true' || /disabled/i.test(cls)
        };
    """, button)


def read_variant_stocks(driver):
    """Select each option combination, then read the count Shopee shows for it."""
    from itertools import product as combinations
    groups = driver.execute_script(FIND_VARIANT_GROUPS_JS) or []
    if not groups:
        return None
    sizes = [len(group) for group in groups]
    total = 1
    for size in sizes:
        total *= size
    if total > MAX_VARIANT_COMBINATIONS:
        return {"stock_by_option": f"ตัวเลือกมาก ({total} แบบ) ไม่ได้อ่านแยก"}
    readings = []
    for indexes in combinations(*(range(size) for size in sizes)):
        # Re-find buttons each time because Shopee may re-render the panel.
        groups = driver.execute_script(FIND_VARIANT_GROUPS_JS) or []
        if [len(group) for group in groups] != sizes:
            return {"stock_by_option": "แผงตัวเลือกเปลี่ยนระหว่างอ่าน"}
        names, unavailable = [], False
        for group, index in zip(groups, indexes):
            state = option_state(driver, group[index])
            names.append(state["text"])
            if state["disabled"]:
                unavailable = True
                break
            if not state["selected"]:
                driver.execute_script("arguments[0].click();", group[index])
                sleep(VARIANT_CLICK_PAUSE)
        name = " / ".join(names)
        if unavailable:
            readings.append((name, 0, "สินค้าหมด"))
            continue
        fields = read_stock(driver)
        readings.append((name, fields.get("stock_count"), fields.get("stock_status", "ไม่แสดง")))
    counts = [count for _, count, _ in readings if count is not None]
    result = {
        "stock_by_option": " | ".join(
            f"{name}: {count if count is not None else status}" for name, count, status in readings
        )
    }
    if counts and len(counts) == len(readings):
        result.update({
            "stock_count": sum(counts),
            "stock_status": "มีสินค้า" if sum(counts) else "สินค้าหมด",
            "stock_label": "รวมจากทุกตัวเลือก",
            "stock_scope": f"รวม {len(readings)} ตัวเลือก",
            "stock_options": "",
            "stock_method": "แยกตามตัวเลือก",
        })
    elif counts:
        result.update({
            "stock_count": sum(counts),
            "stock_status": "มีสินค้า",
            "stock_label": "รวมเฉพาะตัวเลือกที่อ่านตัวเลขได้",
            "stock_scope": f"อ่านได้ {len(counts)}/{len(readings)} ตัวเลือก",
            "stock_options": "",
            "stock_method": "แยกตามตัวเลือก",
        })
    return result


def exact_sold_fields(row):
    for source, field in (("Product page", "detail_sold_label"), ("Listing page", "sold_label")):
        reading = exact_sold_label(row.get(field))
        if reading is not None:
            amount, period, _ = reading
            return amount, source, period
    return None, "", ""


# Match the visible sort control by its label and read the selected state
# from the same element that Shopee uses to render the active sort option.
FIND_BESTSELLER_CONTROL_JS = r"""
    const sortLabels = /^(ยอดนิยม|ล่าสุด|สินค้าขายดี|สินค้าขายดีที่สุด|ขายดี|popular|latest|top sales|top selling|best selling|best sellers)$/i;
    const bestsellerLabel = /^(สินค้าขายดี|สินค้าขายดีที่สุด|ขายดี|top sales|top selling|best selling|best sellers)$/i;
    const sortText = node => (node.innerText || '').trim();
    const visible = node => node.getClientRects().length > 0;
    const sortControls = () => {
        const selector = 'button, [role="button"], [role="tab"], .shopee-sort-by-options__option, a, [tabindex]';
        const controls = Array.from(document.querySelectorAll(selector))
            .filter(node => visible(node) && sortLabels.test(sortText(node)));
        if (controls.some(node => bestsellerLabel.test(sortText(node)))) return controls;
        // Some storefront layouts put the label in a plain div or span.
        return Array.from(document.querySelectorAll('div, span'))
            .filter(node => visible(node) && sortLabels.test(sortText(node)) &&
                !Array.from(node.children).some(child => sortText(child) === sortText(node)));
    };
    const findBestsellerControl = () =>
        sortControls().find(node => bestsellerLabel.test(sortText(node)));
    const selectedControl = node => {
        const selectedClass = '.shopee-sort-by-options__option--selected, .shopee-button-solid--primary, ' +
            '[aria-selected="true"], [aria-pressed="true"], [aria-current="true"], ' +
            '[data-state="active"], [data-state="selected"]';
        if (node.matches(selectedClass) || node.parentElement?.matches(selectedClass)) return true;
        // Shopee also uses a solid orange background on the active sort button.
        for (const element of [node, node.parentElement]) {
            if (!element) continue;
            const [r, g, b] = (getComputedStyle(element).backgroundColor.match(/[0-9.]+/g) || []).map(Number);
            if (r >= 200 && g >= 35 && g <= 135 && b <= 100 && r - g >= 80 && g - b >= 15) return true;
        }
        return false;
    };
"""


def read_page(driver):

    result = driver.execute_script(FIND_BESTSELLER_CONTROL_JS + r"""

        const root =
            document.scrollingElement ||
            document.documentElement;

        const active = document.querySelector(
            '.shopee-page-controller [aria-current="page"], ' +
            '.shopee-page-controller .shopee-button-solid--primary, ' +
            '.shopee-mini-page-controller__current'
        );

        const captcha = Array.from(
            document.querySelectorAll(
                'iframe[src*="captcha"], ' +
                'iframe[src*="challenge"], ' +
                '[id*="captcha"] canvas, [class*="captcha"] canvas, ' +
                '[id*="captcha"] [role="slider"], [class*="captcha"] [role="slider"]'
            )
        ).some(
            e => e.getClientRects().length > 0
        );

        const controls = sortControls();
        const bestseller = controls.find(node => bestsellerLabel.test(sortText(node)));
        const sortBox = bestseller?.getBoundingClientRect();
        const activeControls = controls.filter(node => {
            if (sortBox && Math.abs(node.getBoundingClientRect().top - sortBox.top) > 12) return false;
            return selectedControl(node);
        });
        const otherSelected = activeControls.some(node => !bestsellerLabel.test(sortText(node)));
        const selected = !otherSelected && activeControls.some(node => bestsellerLabel.test(sortText(node)));
        const cardSelector = '.shopee-search-item-result__item, [data-sqe="item"], [data-itemid][data-shopid], ' +
            '[data-item-id][data-shop-id]';
        const gridSelector = '.shopee-search-item-result__items, ' + cardSelector;
        const links = Array.from(document.querySelectorAll('a[href], [data-href], ' +
            '[data-itemid][data-shopid], [data-item-id][data-shop-id]'));
        const productLinks = links.map(node => {
            const card = node.closest(cardSelector);
            const itemId = node.dataset?.itemid || node.dataset?.itemId;
            const shopId = node.dataset?.shopid || node.dataset?.shopId;
            const realLink = node.getAttribute('href') || node.getAttribute('data-href');
            const canonical = /^[0-9]+$/.test(shopId || '') && /^[0-9]+$/.test(itemId || '')
                ? location.origin + '/product/' + shopId + '/' + itemId : '';
            let url = '';
            try {
                if (realLink) url = new URL(realLink, location.href).href;
            } catch {
                // An invalid link can still have explicit product IDs on its card.
            }
            const a = card || node;
            const box = node.getBoundingClientRect();
            const hasPosition = box.width > 0 && box.height > 0;

            const images = [];

            for (const img of a.querySelectorAll('img')) {

                for (const value of [

                    img.currentSrc,

                    img.getAttribute('src'),

                    img.getAttribute('data-src'),

                    img.getAttribute('data-original')

                ]) {

                    if (value && !images.includes(value)) {

                        images.push(value);

                    }

                }

            }

            const text = a.innerText || '';

            const prices = text.match(
                /฿\s*[\d,]+(?:\.\d+)?(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?/g
            ) || [];

            const distinctPrices = [
                ...new Set(prices)
            ];

            return {

                url: url || canonical,
                canonical: canonical,
                in_grid: Boolean(node.closest(gridSelector)),
                above_sort: Boolean(hasPosition && sortBox && box.bottom <= sortBox.bottom),

                title: a.getAttribute('title') || '',

                text: text,

                price: distinctPrices.length === 1
                    ? distinctPrices[0]
                    : '',

                images: images

            };

        });

        return JSON.stringify({

            url: location.href,

            title: document.title,
            error_headings: Array.from(document.querySelectorAll('h1, h2, [role="alert"]'))
                .filter(node => node.getClientRects().length)
                .map(node => (node.innerText || '').trim()).slice(0, 30),

            text: (
                document.body?.innerText || ''
            ).slice(0, 12000),

            captcha: captcha,
            bestseller_selected: selected,
            other_sort_selected: otherSelected,
            bestseller_control_found: Boolean(bestseller),

            active_page:
                active?.textContent.trim() || '',

            at_bottom:
                root.scrollTop + root.clientHeight
                >= root.scrollHeight - 5,

            links: productLinks

        });

    """)

    page = json.loads(result)

    product_links = []

    page["anchor_count"] = len(page["links"])
    recognized_links = []
    for item in page["links"]:
        url = item["url"]
        key = product_key(url)
        if not key:
            url = item.get("canonical", "")
            key = product_key(url)
        if key:
            recognized_links.append((item, url, key))

    page["recognized_link_count"] = len(recognized_links)
    if category_ids(page["url"]):
        recognized_links = [entry for entry in recognized_links
                     if entry[0]["in_grid"] or not entry[0]["above_sort"]]

    for item, url, key in recognized_links:
        sold_count, sold_label = parse_listing_sold(item.get("text") or "")
        product_links.append({

            "sold_count": sold_count,
            "sold_label": sold_label,

            "url": url,

            "shop_id": key[0],

            "item_id": key[1],

            "listing_title": item.get(
                "title", ""
            ),

            "listing_text": item.get(
                "text", ""
            ),

            "listing_price": item.get(
                "price", ""
            ),

            "listing_main_image_url": first_valid_image(

                item.get("images", []),

                page["url"]

            )

        })

    page["product_links"] = product_links

    return page


# ==========================================================
# 10. CHECK ACCESS
# ==========================================================

def stop_reason(page):
    parsed = urlsplit(page["url"])
    routes = set(parsed.path.lower().split("/"))
    title = page["title"].casefold()
    body = (title + "\n" + page["text"]).casefold()

    if parsed.hostname not in SHOPEE_HOSTS:
        return "หน้าเว็บออกจาก Shopee"
    # A hard-denial is not a CAPTCHA; do not retry access denied pages.
    if ("traffic" in routes and "error" in routes) or any(
        word in body for word in ("access blocked", "access denied", "too many requests")
    ):
        return "Access Blocked: เว็บไซต์ปฏิเสธการเข้าถึง"
    if "login" in routes or "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม" in body:
        return "LOGIN"
    if (routes.intersection({"verify", "captcha", "challenge", "verification"})
        or page.get("captcha") or "captcha" in title
        or any(word in body for word in BLOCK_MESSAGES[3:-1])):
        return "CAPTCHA"
    return None


UNAVAILABLE_MESSAGES = {
    "ไม่พบสินค้า", "ไม่พบสินค้านี้", "ไม่พบรายการสินค้านี้",
    "สินค้านี้ไม่มีอยู่", "สินค้านี้ไม่มีอยู่แล้ว",
    "สินค้านี้ไม่สามารถแสดงได้", "สินค้านี้ถูกลบแล้ว",
    "product not found", "item not found", "this product does not exist",
    "this item does not exist", "this product is no longer available",
    "this item is no longer available",
}


class ProductPageIssue(Exception):
    def __init__(self, status, message):
        super().__init__(message)
        self.status = status


def check_product_unavailable(page, expected):
    # Match a visible heading/error line, never a substring of a description.
    current_key = product_key(page["url"])
    if current_key is not None and current_key != expected:
        return
    labels = [page.get("title", ""), *page.get("error_headings", [])]
    if page.get("error_headings") == []:
        text = page.get("text", "")
        if len(text) < 1500:
            labels.extend(text.splitlines())
    if any(clean_text(label).casefold().rstrip(".!。") in UNAVAILABLE_MESSAGES
           for label in labels):
        raise ProductPageIssue("Unavailable", "Shopee แสดงข้อความว่าไม่พบหรือไม่สามารถแสดงสินค้า")


def ensure_access(driver, expected_url=None):
    page = read_page(driver)
    reason = stop_reason(page)
    if reason is None:
        return page
    if reason not in {"CAPTCHA", "LOGIN"}:
        raise StopCollection(reason)

    print("\n" + "=" * 60, flush=True)
    print(f"[PAUSE] พบ {reason} — พักการเก็บข้อมูลไว้ชั่วคราว", flush=True)
    print("กรุณายืนยันตัวตนหรือเข้าสู่ระบบด้วยตนเองใน Chrome", flush=True)
    if expected_url:
        print(f"หลังยืนยัน หากไม่กลับหน้าที่กำลังทำงาน ให้เปิด URL นี้: {expected_url}", flush=True)
    print("ไม่ปิด Chrome และไม่ต้องเริ่มรันใหม่ (Ctrl+C เพื่อจบและบันทึก)", flush=True)

    print("ระบบตรวจสอบหน้าเว็บทุก 2 วินาที ไม่ต้องกด Enter", flush=True)
    wrong_page_notified = False
    while True:
        sleep(2)
        page = read_page(driver)
        reason = stop_reason(page)
        if reason in {"CAPTCHA", "LOGIN"}:
            continue
        if reason:
            raise StopCollection(reason)
        if expected_url:
            expected_key = product_key(expected_url)
            same = (product_key(page["url"]) == expected_key if expected_key
                    else urlsplit(page["url"]).path == urlsplit(expected_url).path
                    and urlsplit(page["url"]).query == urlsplit(expected_url).query)
            if not same:
                if not wrong_page_notified:
                    print("ยังไม่ได้กลับหน้าที่กำลังเก็บข้อมูล: " + expected_url, flush=True)
                    wrong_page_notified = True
                continue
        print("[RESUME] ยืนยันสำเร็จ เก็บข้อมูลต่อจากจุดเดิม", flush=True)
        page["resumed"] = True
        return page


# ==========================================================
# 11. JSON-LD
# ==========================================================

def find_json_type(data, target_type):

    if isinstance(data, dict):

        types = data.get("@type", [])

        if isinstance(types, str):

            types = [types]

        if (
            isinstance(types, list)
            and target_type in types
        ):

            return data

        for value in data.values():

            result = find_json_type(
                value,
                target_type
            )

            if result:

                return result

    elif isinstance(data, list):

        for value in data:

            result = find_json_type(
                value,
                target_type
            )

            if result:

                return result

    return {}


def read_json_ld(soup):

    result = []

    for script in soup.find_all(
        "script",
        type="application/ld+json"
    ):

        try:

            data = json.loads(
                script.string or script.get_text()
            )

            result.append(data)

        except (ValueError, TypeError):

            continue

    return result


def read_product_json(soup):

    for data in read_json_ld(soup):

        product = find_json_type(
            data,
            "Product"
        )

        if product:

            return product

    return {}


# ==========================================================
# 12. META TAG
# ==========================================================

def get_meta(soup, name):

    element = soup.find(

        "meta",

        attrs={"property": name}

    )

    if not element:

        element = soup.find(

            "meta",

            attrs={"name": name}

        )

    if element:

        return element.get(
            "content", ""
        ).strip()

    return ""


# ==========================================================
# 13. PRODUCT NAME
# ==========================================================

def read_name(product, soup):

    name = clean_text(
        product.get("name")
    )

    if name:

        return name

    heading = soup.find("h1")

    if heading:

        name = heading.get_text(
            " ", strip=True
        )

        if name:

            return name

    return get_meta(
        soup,
        "og:title"
    )


# ==========================================================
# 14. STRUCTURED PRICE
# ==========================================================

def structured_price(product):

    offers = product.get("offers") or {}

    if isinstance(offers, dict):

        low = offers.get("lowPrice")

        high = offers.get("highPrice")

        price = offers.get("price")

        if low is not None and high is not None:

            if str(low) == str(high):

                return str(low)

            return f"{low} - {high}"

        if price is not None:

            return str(price)

        if low is not None:

            return str(low)

    elif isinstance(offers, list):

        prices = []

        for offer in offers:

            if isinstance(offer, dict):

                price = offer.get("price")

                if price is not None:

                    prices.append(str(price))

        if prices:

            return " / ".join(
                dict.fromkeys(prices)
            )

    return ""


# ==========================================================
# 15. READ PRICE
# ==========================================================

def read_price(driver, product, soup, row):

    price = structured_price(product)

    if price:

        return price, "Product JSON-LD"

    price = get_meta(
        soup,
        "product:price:amount"
    )

    if price:

        return price, "Product Meta"

    # HTML Selector

    for selector in PRICE_SELECTORS:

        candidates = []

        for element in soup.select(selector):

            text = (

                element.get("content")

                or element.get_text(
                    " ", strip=True
                )

            ).strip()

            if not text:

                continue

            if PRICE_PATTERN.fullmatch(text):

                candidates.append(text)

            elif re.fullmatch(
                r"[\d,]+(?:\.\d+)?",
                text
            ):

                candidates.append(text)

        candidates = list(
            dict.fromkeys(candidates)
        )

        if len(candidates) == 1:

            return (
                candidates[0],
                "Product HTML"
            )

    # Visible DOM

    result = driver.execute_script(r"""

        const heading = document.querySelector('h1');

        if (!heading) {
            return [];
        }

        let root = heading.parentElement;

        for (
            let level = 0;
            level < 4 && root;
            level++
        ) {

            const found = [];

            for (
                const element
                of root.querySelectorAll('div, span')
            ) {

                if (element.children.length > 0) {
                    continue;
                }

                if (!element.getClientRects().length) {
                    continue;
                }

                const style = getComputedStyle(element);

                if (
                    style.visibility === 'hidden' ||
                    style.display === 'none' ||
                    style.textDecorationLine.includes('line-through') ||
                    element.closest('del, s')
                ) {
                    continue;
                }

                const text = (
                    element.innerText || ''
                ).trim();

                if (
                    /^฿\s*[\d,]+(?:\.\d+)?(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?$/.test(text)
                ) {

                    if (!found.includes(text)) {

                        found.push(text);

                    }

                }

            }

            if (found.length) {

                return found;

            }

            root = root.parentElement;

        }

        return [];

    """)

    if isinstance(result, list):

        if len(result) == 1:

            return (
                result[0],
                "Product Visible DOM"
            )

    # Listing Page Fallback

    if row.get("listing_price"):

        return (
            row["listing_price"],
            "Listing Page"
        )

    return "", "Missing"


# ==========================================================
# 16. PRODUCT DESCRIPTION
# ==========================================================

def read_description(product, soup):

    headings = {

        "รายละเอียดสินค้า",

        "คำอธิบายสินค้า",

        "Product Description"

    }

    for heading in soup.find_all(
        ["h1", "h2", "h3", "h4"]
    ):

        text = heading.get_text(
            " ", strip=True
        )

        if text not in headings:

            continue

        sibling = heading.find_next_sibling()

        if sibling:

            description = sibling.get_text(
                "\n", strip=True
            )

            if description:

                return description

    description = product.get("description") or ""

    if description:

        return BeautifulSoup(

            str(description),

            "html.parser"

        ).get_text(
            "\n",
            strip=True
        )

    return ""


# ==========================================================
# 17. READ BRAND AND CATEGORY
# ==========================================================

def read_brand_category(
    driver,
    product,
    soup,
    product_name
):

    brand = clean_text(
        product.get("brand")
    )

    category = clean_text(
        product.get("category")
    )

    brand_source = (
        "Product JSON-LD"
        if brand else ""
    )

    category_source = (
        "Product JSON-LD"
        if category else ""
    )

    # ------------------------------------------------------
    # 1. Meta Tag
    # ------------------------------------------------------

    if not brand:

        brand = (

            get_meta(soup, "product:brand")

            or get_meta(soup, "og:brand")

        )

        if brand:

            brand_source = "Product Meta"

    if not category:

        category = get_meta(
            soup,
            "product:category"
        )

        if category:

            category_source = "Product Meta"

    # ------------------------------------------------------
    # 2. HTML itemprop
    # ------------------------------------------------------

    if not brand:

        element = soup.select_one(
            '[itemprop="brand"]'
        )

        if element:

            brand = (

                element.get("content")

                or element.get_text(
                    " ", strip=True
                )

            ).strip()

            if brand:

                brand_source = "Product HTML"

    if not category:

        element = soup.select_one(
            '[itemprop="category"]'
        )

        if element:

            category = (

                element.get("content")

                or element.get_text(
                    " ", strip=True
                )

            ).strip()

            if category:

                category_source = "Product HTML"

    # ------------------------------------------------------
    # 3. Product Specifications DOM
    # ------------------------------------------------------

    if not brand or not category:

        result = driver.execute_script(r"""

            const output = {

                brand: '',

                category: ''

            };

            const brandLabels = [

                'แบรนด์',

                'ยี่ห้อ',

                'ตราสินค้า',

                'brand'

            ];

            const categoryLabels = [

                'หมวดหมู่',

                'หมวดหมู่สินค้า',

                'category'

            ];

            function normalize(text) {

                return (text || '')

                    .trim()

                    .replace(/[:：]+$/, '')

                    .trim()

                    .toLowerCase();

            }

            function visible(element) {

                return Boolean(
                    element &&
                    element.getClientRects().length
                );

            }

            const elements = document.querySelectorAll(
                'label, span, div, dt, th'
            );

            const specHeading = Array.from(
                document.querySelectorAll('h1, h2, h3, h4, div, section')
            ).find(node => visible(node) && [
                'ข้อมูลจำเพาะของสินค้า', 'ข้อมูลจำเพาะสินค้า', 'product specifications'
            ].includes(normalize(node.innerText)));

            const specRoot = specHeading ? specHeading.parentElement : null;

            for (const element of elements) {

                if (!visible(element)) {

                    continue;

                }

                const label = normalize(
                    element.innerText ||
                    element.textContent
                );

                // Shopee's spec table labels the brand row "สินค้า"; accept that
                // label only inside the spec section, where it cannot mean anything else.
                const isBrand =
                    brandLabels.includes(label) ||
                    (label === 'สินค้า' && specRoot && specRoot.contains(element));

                const isCategory =
                    categoryLabels.includes(label);

                if (!isBrand && !isCategory) {

                    continue;

                }

                let value = '';

                const sibling = element.nextElementSibling;

                if (sibling && visible(sibling)) {

                    value = (
                        sibling.innerText || ''
                    ).trim();

                }

                if (!value) {

                    continue;

                }

                if (
                    isBrand &&
                    !output.brand &&
                    value.length <= 80
                ) {

                    output.brand = value;

                }

                if (
                    isCategory &&
                    !output.category &&
                    value.length <= 300
                ) {

                    output.category = value;

                }

            }

            return output;

        """)

        if isinstance(result, dict):

            if not brand:

                brand = clean_text(
                    result.get("brand")
                )

                if brand:

                    brand_source = (
                        "Product Specifications DOM"
                    )

            if not category:

                category = clean_text(
                    result.get("category")
                )

                if category:

                    category_source = (
                        "Product Specifications DOM"
                    )

    # ------------------------------------------------------
    # 4. Breadcrumb JSON-LD
    # ------------------------------------------------------

    if not category:

        for data in read_json_ld(soup):

            breadcrumb = find_json_type(
                data,
                "BreadcrumbList"
            )

            if not breadcrumb:

                continue

            names = []

            for entry in breadcrumb.get(
                "itemListElement", []
            ):

                if not isinstance(entry, dict):

                    continue

                name = clean_text(
                    entry.get("name")
                )

                if not name:

                    item = entry.get("item")

                    if isinstance(item, dict):

                        name = clean_text(
                            item.get("name")
                        )

                if not name:

                    continue

                if name.casefold() in {

                    "shopee",

                    "home",

                    "หน้าแรก",

                    "shopee thailand"

                }:

                    continue

                if (
                    product_name
                    and name.casefold()
                    == product_name.casefold()
                ):

                    continue

                item = entry.get("item", "")

                if isinstance(item, dict):

                    item = item.get("@id") or item.get("url") or ""

                if isinstance(item, str):

                    full_url = urljoin(
                        driver.current_url,
                        item
                    )

                    if product_key(full_url):

                        continue

                names.append(name)

            if names:

                category = " > ".join(names)

                category_source = (
                    "Breadcrumb JSON-LD"
                )

                break

    # ------------------------------------------------------
    # 5. Breadcrumb HTML
    # ------------------------------------------------------

    if not category:

        selectors = (

            '[aria-label="breadcrumb" i]',

            'nav[aria-label*="breadcrumb" i]',

            '[class*="breadcrumb"]'

        )

        for selector in selectors:

            for container in soup.select(selector):

                names = []

                for anchor in container.select("a[href]"):

                    name = anchor.get_text(
                        " ", strip=True
                    )

                    href = anchor.get("href", "")

                    if not name:

                        continue

                    if name.casefold() in {

                        "home",

                        "shopee",

                        "หน้าแรก"

                    }:

                        continue

                    full_url = urljoin(
                        driver.current_url,
                        href
                    )

                    if product_key(full_url):

                        continue

                    if name == product_name:

                        continue

                    if name not in names:

                        names.append(name)

                if names:

                    category = " > ".join(names)

                    category_source = (
                        "Breadcrumb HTML"
                    )

                    break

            if category:

                break

    # Use the brand the product page states; guess from the name only without one.
    brand_raw = brand
    brand = normalize_brand(brand)
    if not brand:
        brand, brand_source = infer_brand(product_name)

    return (

        brand,

        category,

        brand_source or "Missing",

        category_source or "Missing",

        brand_raw

    )


# ==========================================================
# 18. READ MAIN IMAGE URL
# ไม่ดาวน์โหลดรูปภาพ
# ==========================================================

def read_main_image_url(driver, product, soup, row):
    """Select one main image; prefer product-specific data over fallbacks."""
    page_url = driver.current_url

    for candidate, source in (
        (product.get("image"), "Product JSON-LD"),
        (get_meta(soup, "og:image"), "Product Meta"),
        (get_meta(soup, "twitter:image"), "Product Meta"),
    ):
        image = first_valid_image(candidate, page_url)
        if image:
            return image, source

    # Prefer the rendered product gallery over raw lazy-loading attributes.
    visible_candidates = driver.execute_script("""
        const result = [];
        const selectors = [
            '[data-testid="product-image"] img',
            '[class*="product-image"] img',
            '[class*="product-gallery"] img',
            '[class*="product-carousel"] img',
            '[itemprop="image"]'
        ];
        for (const selector of selectors) {
            for (const img of document.querySelectorAll(selector)) {
                if (!img.getClientRects().length) continue;
                for (const value of [
                    img.currentSrc, img.getAttribute('src'),
                    img.getAttribute('data-src'), img.getAttribute('data-original'),
                    img.getAttribute('content')
                ]) {
                    if (value && !result.includes(value)) result.push(value);
                }
            }
        }
        return result;
    """)
    image = first_valid_image(visible_candidates, page_url)
    if image:
        return image, "Product Visible DOM"

    for selector in IMAGE_SELECTORS:
        for element in soup.select(selector):
            for attribute in ("src", "data-src", "data-original", "content", "href"):
                image = first_valid_image(element.get(attribute), page_url)
                if image:
                    return image, "Product HTML"
            for value in element.get("srcset", "").split(","):
                parts = value.strip().split()
                if parts:
                    image = first_valid_image(parts[0], page_url)
                    if image:
                        return image, "Product HTML"

    # Only use the corresponding listing card if no product image is found.
    image = first_valid_image(row.get("listing_main_image_url", ""), page_url)
    return (image, "Listing Page") if image else ("", "Missing")


# ==========================================================
# 19. CREATE PRODUCT ROW
# ==========================================================

def create_row(item, source_url, page_number):

    shop_id = item["shop_id"]

    item_id = item["item_id"]

    listing_price = item.get(
        "listing_price", ""
    )

    listing_main_image = item.get(
        "listing_main_image_url", ""
    )

    return {

        "name": item.get("listing_title", ""),

        "url": (
            "https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        ),

        "original_url": item["url"],

        "price": listing_price,

        "price_source": (
            "Listing Page"
            if listing_price else ""
        ),

        "description": "",

        "main_image_url": listing_main_image,

        "image_source": (
            "Listing Page"
            if listing_main_image else ""
        ),

        "sold_count": item.get("sold_count"),
        "sold_label": item.get("sold_label", ""),

        "listing_price": listing_price,

        "listing_main_image_url": listing_main_image,

        "shop_id": shop_id,

        "item_id": item_id,

        "brand": "",

        "category": "",

        "brand_source": "",

        "category_source": "",

        "page": page_number,

        "source_url": source_url,

        "classification": "Review",

        "status": "Link collected",

        "datetime": now()

    }


# ==========================================================
# 20. DATA STATUS
# ==========================================================

def update_status(row):

    missing = [

        field

        for field in REQUIRED_FIELDS

        if not row.get(field)

    ]

    row["status"] = (

        "Missing: " + ", ".join(missing)

        if missing

        else "Complete"

    )


# ==========================================================
# 21. DEBUG
# ==========================================================

def save_debug(driver, row):

    if all(
        row.get(field)
        for field in REQUIRED_FIELDS
    ):

        return

    DEBUG_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    existing = list(
        DEBUG_DIR.glob("debug_product_*.html")
    )

    if len(existing) >= MAX_DEBUG_FILES:

        return

    filename = (

        f"debug_product_"

        f"{row['shop_id']}_"

        f"{row['item_id']}_"

        f"{uuid4().hex[:6]}.html"

    )

    html_path = DEBUG_DIR / filename

    try:

        debug_soup = BeautifulSoup(

            driver.page_source,

            "html.parser"

        )

        for element in debug_soup.select(
            "script, input, textarea"
        ):

            element.decompose()

        html_path.write_text(

            str(debug_soup),

            encoding="utf-8"

        )

        print(
            "DEBUG HTML:",
            html_path
        )

    except (OSError, WebDriverException) as error:

        print(
            "[DEBUG WARNING]",
            error
        )


# ==========================================================
# 22. EXTRACT PRODUCT DETAILS
# ==========================================================

def wait_for_product_details(driver, row, expected):
    """Wait for core fields, then read the requested product fields."""
    started = monotonic()
    deadline = started + PRODUCT_READY_TIMEOUT
    last_signature = None
    stable_count = 0
    missing = ["name", "price", "description", "main_image_url", "category"]
    print("[WAIT] รอหน้าสินค้าโหลดข้อมูล...", flush=True)

    while True:
        page = ensure_access(driver, row["original_url"])
        if page.get("resumed"):
            started = monotonic()
            deadline = started + PRODUCT_READY_TIMEOUT
            last_signature = None
            stable_count = 0

        check_product_unavailable(page, expected)
        if product_key(page["url"]) == expected:
            state = driver.execute_script("return document.readyState")
            if state in {"interactive", "complete"}:
                soup = BeautifulSoup(driver.page_source, "html.parser")
                product = read_product_json(soup)
                name = read_name(product, soup)
                price, _ = read_price(driver, product, soup, {})
                description = read_description(product, soup)
                main_image, _ = read_main_image_url(driver, product, soup, {})
                _, category, _, _, _ = read_brand_category(
                    driver, product, soup, name
                )
                if clean_text(name).casefold() in {
                    "shopee", "shopee thailand", "shopee thailand | ช้อปปี้"
                }:
                    name = ""
                fields = {
                    "name": name, "price": price, "description": description,
                    "main_image_url": main_image, "category": category,
                }
                missing = [k for k, value in fields.items() if not value]
                signature = (name, price, description, main_image, category)
                if not missing:
                    stable_count = stable_count + 1 if signature == last_signature else 1
                    last_signature = signature
                    if (stable_count >= PRODUCT_STABLE_CHECKS
                            and monotonic() - started >= PRODUCT_MIN_WAIT
                            and monotonic() <= deadline):
                        print("[READY] ข้อมูลหลักพร้อมและคงที่ "
                              f"({monotonic() - started:.1f} วินาที)", flush=True)
                        return True
                else:
                    last_signature = None
                    stable_count = 0
            else:
                stable_count = 0
                last_signature = None
                missing = ["document ยังโหลดอยู่"]
        else:
            stable_count = 0
            last_signature = None
            missing = ["หน้าสินค้าไม่ตรงกับ URL"]

        remaining = deadline - monotonic()
        if remaining <= 0:
            print("[WAIT TIMEOUT] รอครบกำหนดแล้ว — "
                  + ("ยังขาด: " + ", ".join(missing) if missing
                     else "ข้อมูลยังไม่คงที่")
                  + " | อ่านข้อมูลที่มีและบันทึกสถานะตามจริง", flush=True)
            return False
        sleep(min(PRODUCT_POLL_INTERVAL, remaining))


NEW_TITLE = re.compile(
    r"มือ\s*(?:1(?![0-9])|หนึ่ง)|เครื่องใหม่"
    r"|สินค้าใหม่\s*100\s*%|\bbrand new\b",
    re.I,
)
NEW_DESCRIPTION = re.compile(
    r"(?:สภาพ(?:สินค้า|เครื่อง)?\s*[:：]\s*(?:ใหม่|มือ\s*(?:1(?![0-9])|หนึ่ง)|new\b)"
    r"|(?:สินค้า|ตัวเครื่อง|เครื่องนี้)\s*(?:เป็น|สภาพ)\s*(?:เครื่องใหม่|มือ\s*(?:1(?![0-9])|หนึ่ง))"
    r"|สินค้าใหม่\s*100\s*%|\bcondition\s*[:：]\s*(?:new|brand new)\b)",
    re.I,
)
NON_NEW_TEXT = re.compile(
    r"มือ\s*(?:2(?![0-9])|สอง)|เครื่อง(?:โชว์|สาธิต|รีเฟอร์บิช|ปรับสภาพ)"
    r"|(?:ไม่ใช่|เหมือน|เทียบเท่า)\s*(?:สินค้า)?(?:เครื่องใหม่|มือ\s*(?:1(?![0-9])|หนึ่ง))"
    r"|\b(?:pre[- ]?owned|second[- ]?hand|refurbished|open[- ]box|renewed)\b",
    re.I,
)
NON_NEW_DESCRIPTION = re.compile(
    r"(?:สภาพ(?:สินค้า|เครื่อง)?\s*[:：]\s*(?:ใช้แล้ว|ผ่านการใช้งาน|used\b)"
    r"|(?:สินค้า|ตัวเครื่อง|เครื่องนี้)\s*(?:เป็น|เคย)\s*(?:สินค้าที่)?(?:ใช้แล้ว|ผ่านการใช้งาน)"
    r"|\bcondition\s*[:：]\s*used\b)",
    re.I,
)


def read_structured_conditions(product):
    conditions = []
    branches = [product]
    while branches:
        branch = branches.pop()
        if isinstance(branch, list):
            branches.extend(branch)
        elif isinstance(branch, dict):
            condition = branch.get("itemCondition")
            if isinstance(condition, dict):
                condition = condition.get("@id") or condition.get("name")
            if isinstance(condition, str):
                conditions.append(condition)
            branches.extend(branch[key] for key in ("offers", "hasVariant") if key in branch)
    return conditions


def product_condition(row):
    name = row.get("name") or ""
    description = row.get("description") or ""
    conditions = {
        re.split(r"[/#]", value.strip().casefold())[-1]
        for value in row.get("declared_conditions", [])
    }
    non_new = conditions & {"usedcondition", "refurbishedcondition", "damagedcondition", "used", "refurbished"}
    if non_new:
        return "มือ 2 หรือปรับสภาพ", "itemCondition: " + ", ".join(sorted(non_new))

    for pattern, value, source in (
        (NON_NEW_TEXT, name, "ชื่อสินค้า"),
        (NON_NEW_TEXT, description, "คำอธิบาย"),
        (NON_NEW_DESCRIPTION, description, "คำอธิบาย"),
    ):
        match = pattern.search(value)
        if match:
            return "ต้องตรวจสภาพ", f"{source}: {match.group()}"

    if conditions & {"newcondition", "new"}:
        return "มือ 1", "itemCondition: NewCondition"
    for pattern, value, source in (
        (NEW_TITLE, name, "ชื่อสินค้า"),
        (NEW_DESCRIPTION, description, "คำอธิบาย"),
    ):
        match = pattern.search(value)
        if match:
            # A negation immediately before a condition claim makes it ambiguous.
            before = value[max(0, match.start() - 12):match.start()]
            if re.search(r"(?:ไม่ใช่|ไม่เป็น|ไม่ใช่สินค้า|not)\s*$", before, re.I):
                return "ต้องตรวจสภาพ", f"{source}: {before.strip()} {match.group()}"
            return "มือ 1", f"{source}: {match.group()}"
    return "ไม่ระบุสภาพ", ""


def is_accepted(row):
    """Strict categories need proof of "new"; others only reject used or doubtful items."""
    if row.get("classification") != "Category Product":
        return False
    condition = product_condition(row)[0]
    main_id = (category_ids(row.get("source_url") or "") or ("",))[0]
    if main_id in STRICT_NEW_CATEGORY_IDS:
        return condition == "มือ 1"
    return condition in {"มือ 1", "ไม่ระบุสภาพ"}


def extract_details(driver, row):

    expected = (

        row["shop_id"],

        row["item_id"]

    )

    wait_for_product_details(driver, row, expected)

    page = ensure_access(driver, row["original_url"])

    check_product_unavailable(page, expected)
    if product_key(page["url"]) != expected:
        raise ProductPageIssue("Review", "หน้าปลายทางไม่ตรงกับรหัสสินค้า")

    soup = BeautifulSoup(

        driver.page_source,

        "html.parser"

    )

    product = read_product_json(soup)
    row["declared_conditions"] = read_structured_conditions(product)

    # Name

    name = read_name(product, soup)

    if not name or clean_text(name).casefold() in {
        "shopee", "shopee thailand", "shopee thailand | ช้อปปี้"
    }:
        raise ProductPageIssue("Review", "ยังยืนยันชื่อสินค้าจากหน้าเว็บไม่ได้")
    row["name"] = name
    row["detail_sold_label"] = read_detail_sold(driver, name)
    try:
        row.update(read_rating(driver, product, name))
    except JavascriptException:
        row.update({"rating": "", "rating_count": "", "rating_source": "อ่านเรทติ้งไม่ได้"})
    for key in STOCK_KEYS:
        row.pop(key, None)

    # Price

    price, price_source = read_price(

        driver,

        product,

        soup,

        row

    )

    if price:

        row["price"] = price

        row["price_source"] = price_source

    # Description

    description = read_description(

        product,

        soup

    )

    if description:

        row["description"] = description

    # Main Image URL

    main_image, image_source = read_main_image_url(

        driver,

        product,

        soup,

        row

    )

    if main_image:

        row["main_image_url"] = main_image

        row["image_source"] = image_source

    # Brand and Category

    (

        brand,

        category,

        brand_source,

        category_source,

        brand_raw

    ) = read_brand_category(

        driver,

        product,

        soup,

        row["name"]

    )

    row["brand"] = brand
    row["brand_raw"] = brand_raw

    row["category"] = category

    row["brand_source"] = brand_source

    row["category_source"] = category_source

    # Stock: shown label first, then the quantity-box probe.
    # Runs after price is read because the probe changes the quantity box.
    try:
        row.update(read_stock(driver))
    except JavascriptException:
        row["stock_status"] = "อ่านสต็อกไม่ได้"

    # Per-option stock (clicks options, so it runs after price is read)
    try:
        variant_stock = read_variant_stocks(driver)
    except (JavascriptException, StaleElementReferenceException, ElementClickInterceptedException):
        variant_stock = {"stock_by_option": "อ่านสต็อกแยกตัวเลือกไม่ได้"}
    if variant_stock:
        row.update(variant_stock)

    # Classification

    row["classification"] = classify_product(

        row["name"],

        row["brand"],

        row["category"]

    )

    row["datetime"] = now()

    update_status(row)

    save_debug(driver, row)

    return row


# ==========================================================
# 23. AUTO SCROLL
# ไม่ตัดสินค้าซ้ำ
# ==========================================================

def collect_page_links(
    driver,
    raw_rows,
    page_number,
    checkpoint,
    source_category,
    manual_sort=False
):

    page = ensure_access(driver)
    listing_url = page["url"]

    start_index = len(raw_rows)

    observed_counts = Counter()

    rows_by_url = {}

    bottom_checks = 0

    for scroll in range(MAX_SCROLLS_PER_PAGE):
        if not bestseller_sort_valid(page, listing_url, manual_sort):
            raise StopCollection(f"หลุดจากแท็บสินค้าขายดีของหมวด {source_category}")

        current_counts = Counter()

        added = 0

        changed = False

        for item in page["product_links"]:

            url = item["url"]

            current_counts[url] += 1

            occurrence = current_counts[url]

            # ป้องกันการนับ DOM เดิมซ้ำ
            # ไม่ใช่การตัดซ้ำด้วย Shop ID + Item ID

            if occurrence > observed_counts[url]:

                row = create_row(

                    item,

                    page["url"],

                    page_number

                )

                row["source_category"] = source_category
                row["sort_mode"] = "bestseller"
                raw_rows.append(row)

                rows_by_url.setdefault(
                    url, []
                ).append(row)

                added += 1

                changed = True

            else:

                existing = rows_by_url.get(
                    url, []
                )

                if occurrence <= len(existing):

                    row = existing[occurrence - 1]

                    if row.get("sold_count") is None and item.get("sold_count") is not None:
                        row["sold_count"] = item["sold_count"]
                        row["sold_label"] = item["sold_label"]
                        changed = True

                    # เติมราคาที่โหลดภายหลัง

                    if (

                        not row["listing_price"]

                        and item.get("listing_price")

                    ):

                        row["listing_price"] = (
                            item["listing_price"]
                        )

                        row["price"] = (
                            item["listing_price"]
                        )

                        row["price_source"] = (
                            "Listing Page"
                        )

                        changed = True

                    # เติมลิงก์รูปภาพที่โหลดภายหลัง

                    if (

                        not row["listing_main_image_url"]

                        and item.get("listing_main_image_url")

                    ):

                        row["listing_main_image_url"] = (
                            item["listing_main_image_url"]
                        )

                        row["main_image_url"] = (
                            item["listing_main_image_url"]
                        )

                        row["image_source"] = (
                            "Listing Page"
                        )

                        changed = True

        observed_counts |= current_counts

        if changed:

            checkpoint()

        print(

            f"หน้า {page_number} | "

            f"Scroll {scroll + 1} | "

            f"เพิ่ม {added} | "

            f"Raw {len(raw_rows)}",

            flush=True

        )

        if page["at_bottom"] and added == 0:

            bottom_checks += 1

        else:

            bottom_checks = 0

        if bottom_checks >= BOTTOM_CHECKS:

            return (

                page,

                raw_rows[start_index:],

                True

            )

        driver.execute_script("""

            window.scrollBy(

                0,

                Math.floor(
                    window.innerHeight * 0.85
                )

            );

        """)

        sleep(SCROLL_PAUSE)

        page = ensure_access(driver, listing_url)

    return (

        page,

        raw_rows[start_index:],

        False

    )


# ==========================================================
# 24. PROCESS PRODUCT DETAILS
# ==========================================================

def inspect_product(driver, row, *, fill_only=False):
    """Read one product while preserving previous values on page errors."""
    url = row["original_url"]
    expected = (row["shop_id"], row["item_id"])
    candidate = dict(row)
    try:
        try:
            driver.get(url)
        except TimeoutException:
            # If the browser landed on an access denial, stop the whole run.
            page = ensure_access(driver, url)
            check_product_unavailable(page, expected)
            raise ProductPageIssue("Review", "หน้าสินค้าโหลดเกินเวลา")
        extract_details(driver, candidate)
        page = ensure_access(driver, url)
        check_product_unavailable(page, expected)
        if product_key(page["url"]) != expected:
            raise ProductPageIssue("Review", "หน้าปลายทางไม่ตรงกับรหัสสินค้า")
        # Do not treat listing fallback or a generic site title as verification.
        if not candidate.get("name") or clean_text(candidate["name"]).casefold() in {
            "shopee", "shopee thailand", "shopee thailand | ช้อปปี้"
        }:
            raise ProductPageIssue("Review", "ยังยืนยันชื่อสินค้าจากหน้าเว็บไม่ได้")
    except ProductPageIssue as issue:
        row["classification"] = issue.status
        row["status"] = ("Unavailable: " if issue.status == "Unavailable" else "Link review: ") + str(issue)
        row["datetime"] = now()
        print(row["status"], flush=True)
        return

    if fill_only:
        fill_blank_fields(row, candidate)
        row["classification"] = candidate["classification"]
        row["declared_conditions"] = candidate.get("declared_conditions", [])
        if candidate.get("brand_raw"):
            row["brand_raw"] = candidate["brand_raw"]
        if candidate.get("detail_sold_label"):
            row["detail_sold_label"] = candidate["detail_sold_label"]
        if candidate.get("rating") or not row.get("rating"):
            for key in RATING_KEYS:
                row[key] = candidate.get(key, "")
        for key in STOCK_KEYS:
            if key in candidate:
                row[key] = candidate[key]
            else:
                row.pop(key, None)
        row["datetime"] = candidate["datetime"]
        update_status(row)
    else:
        row.update(candidate)


# Position and listing data always come from the current run, not the cache.
LISTING_KEYS = {
    "page", "source_url", "source_category", "sort_mode", "original_url",
    "sold_count", "sold_label", "listing_price", "listing_main_image_url",
}


def process_products(
    driver,
    page_rows,
    checkpoint,
    save_excel_callback,
    opened_products,
    *,
    on_product_finished=None,
    detail_cache=None,
):

    listing_handle = driver.current_window_handle
    listing_url = driver.current_url

    checked = 0

    for row in page_rows:

        key = (row["shop_id"], row["item_id"])
        if key in opened_products:
            continue

        cached = (detail_cache or {}).get(key)
        if cached is not None:
            row.update({name: value for name, value in cached.items() if name not in LISTING_KEYS})
            opened_products.add(key)
            checkpoint()
            print("[RESUME] ใช้รายละเอียดที่อ่านไว้แล้ว:", row["url"], flush=True)
            if on_product_finished is not None:
                on_product_finished(row, cached=True)
            continue

        ensure_access(driver, listing_url)
        checked += 1

        print("\n" + "-" * 60)

        print(
            f"กำลังอ่านสินค้าลำดับที่ {checked}",
            flush=True
        )

        print(row["url"])

        detail_handle = None

        try:

            driver.switch_to.new_window("tab")

            detail_handle = (
                driver.current_window_handle
            )

            inspect_product(driver, row)

            opened_products.add(key)
            checkpoint()

            print(

                "ชื่อสินค้า:",

                row["name"] or "ไม่พบ"

            )

            print(

                "ราคา:",

                row["price"] or "ไม่พบ"

            )

            print(

                "Price Source:",

                row["price_source"] or "ไม่พบ"

            )

            print(

                "คำอธิบาย:",

                len(row["description"]),

                "ตัวอักษร"

            )

            print(

                "Brand:",

                row["brand"] or "ไม่พบ"

            )

            print(

                "Brand Source:",

                row["brand_source"] or "ไม่พบ"

            )

            print(

                "Category:",

                row["category"] or "ไม่พบ"

            )

            print(

                "Category Source:",

                row["category_source"] or "ไม่พบ"

            )

            stock_count = row.get("stock_count")
            print("Stock Count:", stock_count if stock_count is not None else "ไม่แสดง")
            print("Stock Availability:", row.get("stock_status", "ไม่แสดง"))
            print("Main Image URL:", row["main_image_url"] or "ไม่พบ")
            print("Image Source:", row["image_source"] or "ไม่พบ")

            print(

                "Classification:",

                row["classification"]

            )

            print(

                "Status:",

                row["status"]

            )

            if checked % SAVE_EVERY == 0:

                save_excel_callback()

        finally:

            if detail_handle:

                if detail_handle in driver.window_handles:

                    driver.switch_to.window(
                        detail_handle
                    )

                    driver.close()

            if listing_handle in driver.window_handles:

                driver.switch_to.window(
                    listing_handle
                )

        if on_product_finished is not None:
            on_product_finished(row)


# ==========================================================
# 25. CLICK NEXT PAGE
# ==========================================================

def click_next_page(driver):

    previous_url = driver.current_url
    ensure_access(driver, previous_url)

    for selector in NEXT_SELECTORS:

        buttons = driver.find_elements(

            By.CSS_SELECTOR,

            selector

        )

        for button in buttons:

            try:

                if not button.is_displayed():

                    continue

                if not button.is_enabled():

                    continue

                classes = (

                    button.get_attribute("class")

                    or ""

                ).lower()

                aria_disabled = button.get_attribute(
                    "aria-disabled"
                )

                if (

                    aria_disabled == "true"

                    or "disabled" in classes

                ):

                    continue

                button.click()

                return True

            except (

                StaleElementReferenceException,

                ElementClickInterceptedException

            ):
                if stop_reason(read_page(driver)):
                    ensure_access(driver, previous_url)
                    # Reacquire elements after the user solves the challenge.
                    return click_next_page(driver)
                continue

    # A challenge may have appeared after the initial check.
    if stop_reason(read_page(driver)):
        ensure_access(driver, previous_url)
        return click_next_page(driver)
    return False


# ==========================================================
# 26. WAIT FOR NEXT PAGE
# ==========================================================

def wait_for_next_page(driver, previous, manual_sort=False):

    previous_links = [

        item["url"]

        for item in previous["product_links"]

    ]

    def changed(browser):

        current = ensure_access(browser)
        if not bestseller_sort_valid(current, previous["url"], manual_sort):
            return False

        current_links = [

            item["url"]

            for item in current["product_links"]

        ]

        navigation_changed = (

            current["url"] != previous["url"]

            or current["active_page"]
            != previous["active_page"]

        )

        if not current_links:

            return False

        if (

            navigation_changed

            and current_links != previous_links

        ):

            return current

        return False

    deadline = monotonic() + PAGE_TIMEOUT
    while monotonic() < deadline:
        started = monotonic()
        result = changed(driver)
        if result:
            return result
        # Manual verification time must not consume the navigation timeout.
        elapsed = monotonic() - started
        if elapsed > 2:
            deadline += elapsed
        sleep(0.5)
    return None


# ==========================================================
# 27. CHECKPOINT
# ==========================================================

def save_checkpoint(rows, path):

    temp = path.with_suffix(".tmp")

    temp.write_text(

        json.dumps(

            rows,

            ensure_ascii=False,

            indent=2

        ),

        encoding="utf-8"

    )

    temp.replace(path)


# ==========================================================
# 28. SAFE EXCEL TEXT
# ==========================================================

def safe_text(value):

    if value is None:

        return ""

    if not isinstance(value, str):

        return value

    value = ILLEGAL_CHARACTERS_RE.sub(
        "", value
    )

    value = value[:32766]

    if value.startswith(
        ("=", "+", "-", "@")
    ):

        value = "'" + value

    return value


# ==========================================================
# 29. WRITE EXCEL SHEET
# ==========================================================

def write_sheet(sheet, rows):

    # ลำดับคอลัมน์ตายตัว ห้ามสลับ
    headers = [
        "No.",
        "category id",
        "Item ID",
        "Shop ID",
        "Product Name",
        "Product URL",
        "Category",
        "Price (THB)",
        "Product Page Sold Label",
        "เรทติ้งของสินค้า",
        "Stock Count (displayed)",
        "Main Image URL",
        "Product Description",
    ]

    sheet.append(headers)

    for number, row in enumerate(rows, start=1):

        main_image = row.get("main_image_url", "")
        category_id = (category_ids(row.get("source_url", "")) or ("",))[-1]

        values = [
            number,
            category_id,
            str(row.get("item_id") or ""),
            str(row.get("shop_id") or ""),
            row.get("name", ""),
            row.get("url", ""),
            row.get("category", ""),
            row.get("price", ""),
            row.get("detail_sold_label", ""),
            row.get("rating", ""),
            row.get("stock_count"),
            main_image,
            row.get("description", ""),
        ]

        sheet.append([

            safe_text(value)

            for value in values

        ])

        excel_row = sheet.max_row

        if row.get("url"):

            product_cell = sheet.cell(

                row=excel_row,

                column=6

            )

            product_cell.hyperlink = row["url"]

            product_cell.style = "Hyperlink"

        if main_image:

            image_cell = sheet.cell(

                row=excel_row,

                column=12

            )

            image_cell.hyperlink = main_image

            image_cell.style = "Hyperlink"

        for cell in sheet[excel_row]:

            cell.alignment = Alignment(

                vertical="top",

                wrap_text=cell.column in {

                    5, 7, 13

                }

            )

    # Header Style

    for cell in sheet[1]:

        cell.font = Font(

            bold=True,

            color="FFFFFF"

        )

        cell.fill = PatternFill(

            fill_type="solid",

            fgColor="305496"

        )

    widths = [

        8, 14, 16, 14, 55, 65, 40,
        14, 24, 16, 20, 75, 90,

    ]

    for index, width in enumerate(
        widths,
        start=1
    ):

        sheet.column_dimensions[

            get_column_letter(index)

        ].width = width

    sheet.freeze_panes = "D2"

    sheet.auto_filter.ref = sheet.dimensions


# ==========================================================
# 30. SAFE SAVE
# ==========================================================

def safe_save(book, path):

    temp = path.with_suffix(".tmp.xlsx")

    temp_saved = False
    try:

        book.save(temp)
        temp_saved = True

        temp.replace(path)

        return path

    except PermissionError:

        print(

            "[WARNING] กรุณาปิดไฟล์ Excel:",

            path.name

        )

        if temp_saved:
            backup = path.with_name(f"{path.stem}_backup_{uuid4().hex[:6]}.xlsx")
            try:
                temp.replace(backup)
                print("[BACKUP SAVED]", backup)
                return backup
            except OSError as error:
                print("[BACKUP ERROR]", error)
        return None

    except OSError as error:

        print("[SAVE ERROR]", error)

        return False

    finally:

        book.close()


# ==========================================================
# 31. SAVE RAW / FILTERED
# ==========================================================

def fill_blank_fields(target, source):
    for field in REQUIRED_FIELDS:
        if not target.get(field) and source.get(field):
            target[field] = source[field]
            if field in FIELD_SOURCES:
                key = FIELD_SOURCES[field]
                target[key] = source.get(key, "")


def group_products(rows):
    grouped = {}
    for row in rows:
        key = (str(row["shop_id"]), str(row["item_id"]))
        grouped.setdefault(key, []).append(row)
    return grouped


def merge_product_group(group):
    # Prefer a detail row, then the row with the most core fields.
    ranked = sorted(
        group,
        key=lambda row: (
            row.get("classification") == "Unavailable",
            row.get("status") != "Link collected",
            row.get("classification") == "Category Product",
            sum(bool(row.get(field)) for field in CORE_FIELDS),
            row.get("datetime") or "",
        ),
        reverse=True,
    )
    primary = ranked[0]
    merged = dict(primary)
    for row in ranked[1:]:
        fill_blank_fields(merged, row)
    # When duplicate cards show different counts, retain the lowest observed value.
    observed = [row for row in group if row.get("sold_count") is not None]
    if observed:
        sold_row = min(observed, key=lambda row: row["sold_count"])
        merged["sold_count"] = sold_row["sold_count"]
        merged["sold_label"] = sold_row.get("sold_label", "")
    if merged.get("classification") == "Category Product":
        update_status(merged)
    return primary, merged


def ranked_category_keys(rows):
    """Keep each listing's first position in Shopee's displayed order."""
    categories = {}
    for row in rows:
        label = row.get("source_category") or row.get("category") or "Unknown"
        key = (str(row["shop_id"]), str(row["item_id"]))
        categories.setdefault(label, {}).setdefault(key, None)
    return categories


def ranked_detail_candidates(raw_rows):
    grouped = group_products(raw_rows)
    primary_rows = {}
    for key, group in grouped.items():
        primary_rows[key], _ = merge_product_group(group)
    for label, keys in ranked_category_keys(raw_rows).items():
        print(f"ตรวจรายการสินค้าขายดีในหมวด {label} จาก {len(keys)} รายการ")
        accepted = 0
        for key in keys:
            row = primary_rows[key]
            # The caller updates this row and keeps one visit per listing per run.
            if row["classification"] not in {"Category Product", "Unavailable"}:
                yield row
            if is_accepted(row):
                accepted += 1
                if accepted >= TOP_PER_CATEGORY:
                    break


def build_top_rows(raw_rows, unique_rows):
    products = {
        (str(row["shop_id"]), str(row["item_id"])): row for row in unique_rows
    }
    top = {}
    for label, keys in ranked_category_keys(raw_rows).items():
        top[label] = [
            dict(products[key], source_category=label, bestseller_rank=rank)
            for rank, key in enumerate(keys, start=1)
            if is_accepted(products[key])
        ][:TOP_PER_CATEGORY]
    return top


def save_results(raw_rows, run_id, reason, *, selected_rows_by_category=None):
    unique_rows = []
    duplicates = []
    for group in group_products(raw_rows).values():
        primary, merged = merge_product_group(group)
        unique_rows.append(merged)
        duplicates.extend(row for row in group if row is not primary)
    unavailable_rows = [row for row in unique_rows if row["classification"] == "Unavailable"]

    top_by_category = (
        build_top_rows(raw_rows, unique_rows) if selected_rows_by_category is None
        else selected_rows_by_category
    )
    category_rows = [row for top_rows in top_by_category.values() for row in top_rows]
    unknown_rows = [
        row for row in unique_rows
        if row.get("sold_count") is None and row["classification"] != "Unavailable"
    ]

    review_rows = [

        row for row in unique_rows

        if row["classification"] == "Review"

    ]

    excluded_rows = [

        row for row in unique_rows

        if row["classification"] == "Excluded"

    ]

    raw_path = OUTPUT_DIR / (

        f"shopee_bestsellers_raw_no_dedup_{run_id}.xlsx"

    )

    filtered_path = OUTPUT_DIR / (

        f"shopee_bestsellers_top{TOP_PER_CATEGORY}_{run_id}.xlsx"

    )

    # RAW WORKBOOK

    raw_book = Workbook()

    raw_sheet = raw_book.active

    raw_sheet.title = "Raw Products"

    write_sheet(raw_sheet, raw_rows)

    # FILTERED WORKBOOK

    filtered_book = Workbook()

    products = filtered_book.active

    products.title = f"Top {TOP_PER_CATEGORY}"

    write_sheet(products, category_rows)
    write_sheet(filtered_book.create_sheet("Sold unknown"), unknown_rows)

    review_sheet = filtered_book.create_sheet(
        "Review"
    )

    write_sheet(review_sheet, review_rows)

    excluded_sheet = filtered_book.create_sheet(
        "Excluded"
    )

    write_sheet(excluded_sheet, excluded_rows)

    write_sheet(filtered_book.create_sheet("Duplicates"), duplicates)
    write_sheet(filtered_book.create_sheet("Unavailable"), unavailable_rows)

    for number, (label, rows) in enumerate(top_by_category.items(), 1):
        leaf = re.split(r"\s*[>›»]\s*", label)[-1]
        leaf = re.sub(r'[\\/*?:\[\]]', "_", leaf).strip().strip("'") or "Unknown"
        title = f"{number:03d} {leaf}"[:31]
        write_sheet(filtered_book.create_sheet(title), rows)

    # SUMMARY

    for book, summary_rows in ((raw_book, raw_rows), (filtered_book, unique_rows)):

        summary = book.create_sheet("Summary")

        summary.append([

            "รายการ",

            "จำนวน",

            "ความครบถ้วน (%)"

        ])

        total = len(summary_rows)

        summary.append([
            "ข้อมูลทั้งหมด",
            total
        ])

        summary.append(["รายการซ้ำส่วนเกินใน Raw", len(duplicates)])
        summary.append(["รายการขายไม่พบสินค้า", len(unavailable_rows)])
        summary.append(["จำนวนรายการสูงสุดต่อหมวด", TOP_PER_CATEGORY])
        summary.append([f"แถวสินค้าที่ผ่านเกณฑ์ใน Top {TOP_PER_CATEGORY}", len(category_rows)])
        summary.append([f"แถว Top {TOP_PER_CATEGORY} ที่หน้าเว็บแสดงยอดขายเป็นตัวเลขเต็ม",
                        sum(exact_sold_fields(row)[0] is not None for row in category_rows)])
        summary.append(["จำนวนรายการขายที่ไม่พบยอดขาย", len(unknown_rows)])
        summary.append([f"แถว Top {TOP_PER_CATEGORY} ที่มีจำนวนสต็อกแสดงบนหน้าสินค้า",
                        sum(row.get("stock_count") is not None for row in category_rows)])
        for label, rows in top_by_category.items():
            summary.append([f"Top {TOP_PER_CATEGORY} สินค้าขายดี - {label}", len(rows)])

        fields = {

            "ชื่อสินค้า": "name",

            "ลิงก์สินค้า": "url",

            "ราคาสินค้า": "price",

            "คำอธิบายสินค้า": "description",

            "Main Image URL": "main_image_url",

            "Brand": "brand",

            "Category": "category"

        }

        for label, field in fields.items():

            count = sum(

                bool(row.get(field))

                for row in summary_rows

            )

            summary.append([

                label,

                count,

                count / total if total else 0

            ])

            summary.cell(

                row=summary.max_row,

                column=3

            ).number_format = "0.00%"

        complete = sum(

            all(row.get(field) for field in CORE_FIELDS)

            for row in summary_rows

        )

        summary.append([

            "ข้อมูลหลักครบ (ไม่นับ Brand)",

            complete,

            complete / total if total else 0

        ])

        summary.cell(

            row=summary.max_row,

            column=3

        ).number_format = "0.00%"

        # Brand Source Summary

        direct_brand_count = sum(

            bool(row.get("brand"))

            and "inferred" not in row.get(
                "brand_source", ""
            )

            for row in summary_rows

        )

        category_brand_count = sum(

            row.get("brand_source")

            == "Category (inferred)"

            for row in summary_rows

        )

        name_brand_count = sum(

            row.get("brand_source")

            == "Product Name (inferred)"

            for row in summary_rows

        )

        summary.append([

            "Brand จากข้อมูลสินค้าโดยตรง",

            direct_brand_count

        ])

        summary.append([

            "Brand จาก Category",

            category_brand_count

        ])

        summary.append([

            "Brand จาก Product Name",

            name_brand_count

        ])

        summary.append([

            "รายการสินค้าในหมวด",

            sum(row["classification"] == "Category Product" for row in summary_rows)

        ])

        summary.append([

            "Review",

            sum(row["classification"] == "Review" for row in summary_rows)

        ])

        summary.append([

            "Excluded",

            sum(row["classification"] == "Excluded" for row in summary_rows)

        ])

        summary.append([
            "ตัดสินค้าซ้ำ",
            "เก็บทุกรายการ" if book is raw_book else "Shop ID + Item ID"
        ])

        summary.append([
            "สถานะ",
            reason
        ])

        for cell in summary[1]:

            cell.font = Font(

                bold=True,

                color="FFFFFF"

            )

            cell.fill = PatternFill(

                fill_type="solid",

                fgColor="305496"

            )

        summary.column_dimensions["A"].width = 45

        summary.column_dimensions["B"].width = 65

        summary.column_dimensions["C"].width = 25

    raw_saved = safe_save(
        raw_book,
        raw_path
    )

    filtered_saved = safe_save(
        filtered_book,
        filtered_path
    )

    return (

        raw_saved or raw_path,

        filtered_saved or filtered_path,

        bool(raw_saved),

        bool(filtered_saved)

    )


# ==========================================================
# 32. MAIN PROGRAM
# ==========================================================

def category_ids(url):
    parsed = urlsplit(url)
    if parsed.hostname not in SHOPEE_HOSTS or parsed.scheme != "https":
        return ()
    match = re.search(r"-cat\.(\d+(?:\.\d+)*)/?$", unquote(parsed.path))
    return tuple(match.group(1).split(".")) if match else ()


def clean_category_url(url):
    parsed = urlsplit(url)
    return urlunsplit((parsed.scheme, parsed.netloc, parsed.path, "", ""))


def bestseller_sort_valid(page, expected_url, manual_sort):
    if category_ids(page["url"]) != category_ids(expected_url) or page.get("other_sort_selected"):
        return False
    if page["bestseller_selected"]:
        return True
    if manual_sort:
        actual = parse_qs(urlsplit(page["url"]).query)
        expected = parse_qs(urlsplit(expected_url).query)
        return all(actual.get(key) == expected.get(key) for key in ("sortBy", "sort_by", "sort", "order"))
    return False


def print_listing_counts(page):
    print(f"ปุ่มสินค้าขายดีที่ตรวจพบ: {'พบ' if page.get('bestseller_control_found') else 'ไม่พบ'}"
          f" | ลิงก์บนหน้า: {page.get('anchor_count', 0)}"
          f" | ลิงก์สินค้าที่รู้จัก: {page.get('recognized_link_count', 0)}"
          f" | รายการในหมวดที่อ่านได้: {len(page['product_links'])}")


def select_bestseller_sort(driver, category_url):
    """Return True when the user confirms a tab the page cannot verify."""
    clicked_at = None
    last_page = None

    def bestseller_ready(browser):
        nonlocal clicked_at, last_page
        page = ensure_access(browser)
        last_page = page
        if category_ids(page["url"]) != category_ids(category_url):
            return False
        if page["bestseller_selected"]:
            return bool(page["product_links"] and
                        (clicked_at is None or monotonic() - clicked_at >= 2))
        if clicked_at is None and page.get("bestseller_control_found"):
            control = browser.execute_script(FIND_BESTSELLER_CONTROL_JS + "return findBestsellerControl();")
            if control is not None:
                try:
                    control.click()
                except (StaleElementReferenceException, ElementClickInterceptedException):
                    return False
                clicked_at = monotonic()
        return False

    try:
        WebDriverWait(driver, PAGE_TIMEOUT).until(bestseller_ready)
        return False
    except TimeoutException:
        if last_page is not None:
            print_listing_counts(last_page)

    print("กรุณาเลือกแท็บ สินค้าขายดี ของหมวดนี้ใน Chrome และรอให้การ์ดสินค้าแสดง")
    if input("เมื่อแท็บสินค้าขายดีถูกเลือกแล้ว ให้พิมพ์ y แล้วกด Enter (หรือกด Enter เพื่อหยุด): ").strip().lower() != "y":
        raise StopCollection("หยุดตามที่ผู้ใช้เลือกก่อนเก็บรายการสินค้าขายดี")

    def manually_confirmed(browser):
        nonlocal last_page
        page = ensure_access(browser)
        last_page = page
        return (category_ids(page["url"]) == category_ids(category_url)
                and bool(page["product_links"]) and not page.get("other_sort_selected"))

    try:
        WebDriverWait(driver, PAGE_TIMEOUT).until(manually_confirmed)
    except TimeoutException as error:
        if last_page is not None:
            print_listing_counts(last_page)
        raise StopCollection(f"ยังอ่านการ์ดสินค้าในแท็บสินค้าขายดีไม่ได้: {category_url}") from error
    return True


def open_collector_browser():
    options = webdriver.ChromeOptions()
    options.page_load_strategy = "eager"
    options.add_argument(f"--user-data-dir={CHROME_PROFILE}")
    driver = webdriver.Chrome(options=options)
    try:
        driver.set_page_load_timeout(45)
        driver.set_script_timeout(20)
        driver.maximize_window()
    except WebDriverException:
        driver.quit()
        raise
    return driver


def hold_browser_if_blocked(reason):
    """Keep Chrome open after an access denial until the user is done with it."""
    if not str(reason).startswith("Access Blocked"):
        return
    print("\n" + "=" * 60)
    print("[HOLD] Shopee ปฏิเสธการเข้าถึง หยุดเก็บข้อมูลแล้ว แต่ยังไม่ปิด Chrome")
    print("ออกจากระบบ Shopee ใน Chrome หน้าต่างนี้ได้เลย")
    try:
        input("เมื่อเสร็จแล้วกด Enter ที่นี่เพื่อปิด Chrome: ")
    except (EOFError, KeyboardInterrupt):
        print()


def prepare_chrome_profile():
    driver = open_collector_browser()
    try:
        driver.get(MOBILE_TABLET_CATEGORY_URL)
        print("เข้าสู่ระบบ Shopee ใน Chrome หน้าต่างนี้หากระบบขอ แล้วกลับมาที่หมวดมือถือและแท็บเล็ต")
        input("เมื่อเห็นหน้าหมวดแล้วกด Enter เพื่อปิด Chrome และบันทึกโปรไฟล์: ")
        page = read_page(driver)
        if stop_reason(page) or category_ids(page["url"]) != (MOBILE_TABLET_CATEGORY_ID,):
            print("ยังยืนยันหน้าหมวดไม่ได้ กรุณารัน --prepare-profile อีกครั้งเพื่อเตรียมโปรไฟล์")
            return 1
        print("เตรียมโปรไฟล์ Chrome แล้ว")
        return 0
    finally:
        driver.quit()


@dataclass
class CollectionResult:
    finished: bool
    files_saved: bool
    top_count: int
    reason: str
    category_label: str = ""

    @property
    def exit_code(self):
        return 0 if self.finished and self.files_saved and self.top_count > 0 else 1


@dataclass
class BatchProgress:
    goal: int
    count: int = 0


def make_category_label(category_id, text, url):
    """Prefer the visible name; fall back to the name inside the URL."""
    if category_id in KNOWN_LABELS:
        return KNOWN_LABELS[category_id]
    text = " ".join((text or "").split())
    if text and len(text) <= 60:
        return text
    slug = unquote(urlsplit(url).path).strip("/").rsplit("-cat.", 1)[0]
    return slug.replace("-", " ").strip() or category_id


def read_main_categories(driver):
    """Read level-1 category links (exactly one category ID) from the home page."""
    links = driver.execute_script(r"""
        return Array.from(document.querySelectorAll('a[href*="-cat."]'))
            .map(node => ({url: node.href, text: (node.innerText || node.textContent || '').trim()}));
    """) or []
    found = {}
    for link in links:
        ids = category_ids(link["url"])
        if len(ids) != 1:
            continue
        entry = (ids[0], make_category_label(ids[0], link["text"], link["url"]), clean_category_url(link["url"]))
        found.setdefault(ids[0], entry)
    return list(found.values())


def discover_main_categories():
    """Open the home page, wait until the category list is stable, then save it."""
    driver = open_collector_browser()
    try:
        driver.get(SHOPEE_HOME_URL)
        ensure_access(driver)

        def wait_for_list():
            previous = []
            deadline = monotonic() + PAGE_TIMEOUT
            while monotonic() < deadline:
                ensure_access(driver)
                current = read_main_categories(driver)
                if len(current) >= MIN_MAIN_CATEGORIES and current == previous:
                    break
                previous = current
                driver.execute_script("window.scrollBy(0, Math.floor(window.innerHeight * 0.5));")
                sleep(SCROLL_PAUSE)
            return previous

        targets = wait_for_list()
        if len(targets) < MIN_MAIN_CATEGORIES:
            print(f"อ่านหมวดหลักได้เพียง {len(targets)} หมวด")
            input("ปิดหน้าต่างโฆษณาและเลื่อนให้เห็นส่วน หมวดหมู่ ในหน้าแรก แล้วกด Enter: ")
            targets = wait_for_list()
        if len(targets) < MIN_MAIN_CATEGORIES:
            raise StopCollection(f"อ่านหมวดหลักจากหน้าแรกได้ไม่ครบ ({len(targets)} หมวด)")
    except StopCollection as error:
        hold_browser_if_blocked(error)
        raise
    finally:
        driver.quit()
    save_checkpoint([{"id": i, "name": n, "url": u} for i, n, u in targets], CATEGORY_FILE)
    print(f"บันทึกหมวดหลัก {len(targets)} หมวด: {CATEGORY_FILE}", flush=True)
    return targets


def load_main_categories():
    if not CATEGORY_FILE.exists():
        return discover_main_categories()
    try:
        entries = json.loads(CATEGORY_FILE.read_text(encoding="utf-8-sig"))
        targets = [(str(entry["id"]), str(entry["name"]), str(entry["url"])) for entry in entries]
    except (ValueError, KeyError, TypeError) as error:
        raise StopCollection(f"ไฟล์หมวดไม่ถูกต้อง: {CATEGORY_FILE.name} ({error})") from error
    if not targets or any((category_ids(url) or ("",))[-1] != cid for cid, _, url in targets):
        raise StopCollection(f"รหัสและ URL ในไฟล์ {CATEGORY_FILE.name} ไม่ตรงกัน")
    if len({cid for cid, _, _ in targets}) != len(targets) or len({n for _, n, _ in targets}) != len(targets):
        raise StopCollection(f"มีหมวดหรือชื่อหมวดซ้ำในไฟล์ {CATEGORY_FILE.name}")
    return targets


def choose_categories(targets):
    """Let the user pick CATEGORIES_PER_RUN categories by list number."""
    wanted = min(CATEGORIES_PER_RUN, len(targets))
    if len(targets) == wanted:
        return targets
    print_categories(targets)
    while True:
        answer = input(f"พิมพ์หมายเลข {wanted} หมวด คั่นด้วยช่องว่าง เช่น 1 4 7 (กด Enter = {wanted} หมวดแรก): ").strip()
        if not answer:
            return targets[:wanted]
        parts = [part for part in re.split(r"[\s,]+", answer) if part]
        numbers = list(dict.fromkeys(int(part) for part in parts if part.isdecimal()))
        if len(parts) == len(numbers) == wanted and all(1 <= n <= len(targets) for n in numbers):
            return [targets[n - 1] for n in numbers]
        print(f"กรุณาเลือก {wanted} หมายเลขที่ไม่ซ้ำกัน ระหว่าง 1-{len(targets)}")


def select_targets(requested_ids):
    targets = load_main_categories()
    if not requested_ids:
        return choose_categories(targets)
    available = {entry[0]: entry for entry in (*EXTRA_TARGETS, *targets)}
    unknown = [cid for cid in requested_ids if cid not in available]
    if unknown:
        raise StopCollection("ไม่รู้จักรหัสหมวด: " + ", ".join(unknown) + " (ดูรายการด้วย --list-categories)")
    return [available[cid] for cid in dict.fromkeys(requested_ids)]


def print_categories(targets):
    for number, (cid, label, _) in enumerate(targets, 1):
        print(f"{number:>2}. {cid}  {label}")


def latest_unfinished_state():
    for path in sorted(OUTPUT_DIR.glob("run_state_*.json"), key=lambda p: p.stat().st_mtime, reverse=True):
        try:
            state = json.loads(path.read_text(encoding="utf-8"))
        except ValueError:
            continue
        if any(entry[0] not in state["done"] for entry in state["targets"]):
            return path, state
    raise StopCollection("ไม่พบรอบที่เก็บค้างไว้")


def load_partial_details(paths):
    """Details already read in earlier attempts at the same category."""
    details = {}
    for name in paths:
        try:
            rows = load_recovery_rows(OUTPUT_DIR / name)
        except (ValueError, OSError):
            continue
        for row in rows:
            if row["classification"] == "Category Product":
                details[(str(row["shop_id"]), str(row["item_id"]))] = row
    return details


def top_rows_for(label, rows):
    unique_rows = [merge_product_group(group)[1] for group in group_products(rows).values()]
    return build_top_rows(rows, unique_rows).get(label, [])


def run_collection(requested_ids=None, resume=False):
    if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
        return None
    if resume:
        state_path, state = latest_unfinished_state()
        targets = [tuple(entry) for entry in state["targets"]]
        print(f"เก็บต่อจาก {state_path.name}: เสร็จแล้ว {len(state['done'])}/{len(targets)} หมวด")
    else:
        targets = select_targets(requested_ids)
        state_path = OUTPUT_DIR / f"run_state_{RUN_ID}.json"
        state = {"targets": targets, "done": {}, "partials": {}}
        save_checkpoint(state, state_path)
    print("\nหมวดที่จะเก็บ:")
    print_categories(targets)

    batch = BatchProgress(goal=TOP_PER_CATEGORY * len(targets))
    raw_all = []
    selected_rows = {label: [] for _, label, _ in targets}
    statuses = []
    finished = True

    for number, (category_id, label, url) in enumerate(targets, 1):
        if category_id in state["done"]:
            done = state["done"][category_id]
            try:
                rows = load_recovery_rows(OUTPUT_DIR / done["checkpoint"])
            except (ValueError, OSError) as error:
                print(f"อ่านผลเดิมของหมวด {label} ไม่ได้ จะเก็บใหม่: {error}")
                del state["done"][category_id]
            else:
                raw_all.extend(rows)
                selected_rows[label] = top_rows_for(label, rows)
                batch.count += len(selected_rows[label])
                statuses.append(f"{label} {len(selected_rows[label])}/{TOP_PER_CATEGORY} • {done['reason']}")
                continue

        print(f"\n##### หมวดที่ {number}/{len(targets)}: {label} #####", flush=True)
        partials = state["partials"].setdefault(category_id, [])
        detail_cache = load_partial_details(partials)
        run_id = f"{RUN_ID}_{category_id}"
        checkpoint_name = f"shopee_bestsellers_checkpoint_no_dedup_{run_id}.json"
        partials.append(checkpoint_name)
        save_checkpoint(state, state_path)

        category_rows = []
        try:
            result = main(category_id, label, url, raw_rows=category_rows, batch=batch,
                          run_id=run_id, detail_cache=detail_cache)
        except Exception:
            traceback.print_exc()
            result = CollectionResult(False, False, 0, "บันทึกผลหมวดไม่สำเร็จ", label)
        raw_all.extend(category_rows)
        selected_rows[label] = top_rows_for(label, category_rows)
        statuses.append(f"{label} {len(selected_rows[label])}/{TOP_PER_CATEGORY} • {result.reason}")
        if not result.finished or not result.files_saved:
            finished = False
            print("[STOP] หยุดที่หมวดนี้ รัน --resume เพื่อเก็บต่อ", flush=True)
            break
        if result.top_count > 0:
            state["done"][category_id] = {"checkpoint": checkpoint_name, "reason": result.reason}
            save_checkpoint(state, state_path)

    reason = " | ".join(statuses)
    raw_path, filtered_path, raw_saved, filtered_saved = save_results(
        raw_all, f"{RUN_ID}_combined", reason, selected_rows_by_category=selected_rows
    )
    total = sum(map(len, selected_rows.values()))
    print(f"ผลรวม {total}/{batch.goal} รายการ", flush=True)
    for status in statuses:
        print(" -", status)
    if filtered_saved:
        print(f"ไฟล์ผลรวม: {filtered_path}", flush=True)
    if raw_saved:
        print(f"ไฟล์ข้อมูลดิบรวม: {raw_path}", flush=True)
    scope = " + ".join(label for _, label, _ in targets) if len(targets) <= 3 else f"{len(targets)} หมวด"
    return CollectionResult(finished and total == batch.goal, raw_saved and filtered_saved, total, reason, scope)


def main(category_id, category_label, category_url, *, raw_rows, batch, run_id, detail_cache=None):

    print("=" * 60)

    print(f"Shopee Bestsellers Top {TOP_PER_CATEGORY} — {category_label}")

    print("Python + Semi-Automated Selenium")

    print("Product Details + Main Image URL")

    print("Brand Inference + Category")

    strict = category_ids(category_url)[0] in STRICT_NEW_CATEGORY_IDS
    rule = "เฉพาะสินค้าที่ยืนยันว่าเป็นมือ 1" if strict else "ไม่รวมมือสองและรายการที่ต้องตรวจสภาพ"
    print(f"TOP {TOP_PER_CATEGORY}: แท็บสินค้าขายดีของหมวด {category_label} ({rule})")
    print(f"เก็บชุดละ {PRODUCTS_PER_BATCH} รายการ พัก {BATCH_PAUSE_SECONDS // 60} นาทีระหว่างชุด")

    print("NO IMAGE DOWNLOAD")

    print("=" * 60)

    opened_products = set()
    confirmed_count = 0

    completed_pages = set()

    driver = None

    page_number = 1

    reason = "จบการทำงาน"
    collection_finished = False

    checkpoint_path = OUTPUT_DIR / (

        f"shopee_bestsellers_checkpoint_no_dedup_{run_id}.json"

    )

    def checkpoint():

        save_checkpoint(

            raw_rows,

            checkpoint_path

        )

    def save_excel_callback(reason="กำลังเก็บข้อมูล"):
        checkpoint()
        save_results(raw_rows, run_id, reason)

    def after_product(row, cached=False):
        nonlocal confirmed_count
        if not is_accepted(row):
            return
        confirmed_count += 1
        batch.count += 1
        # Cached rows open no page, so they need no pause.
        if not cached and batch.count < batch.goal and batch.count % PRODUCTS_PER_BATCH == 0:
            minutes = BATCH_PAUSE_SECONDS // 60
            message = f"เก็บสินค้าที่ผ่านเกณฑ์รวม {batch.count}/{batch.goal} รายการ พัก {minutes} นาที"
            save_excel_callback(message)
            print(f"[BATCH PAUSE] {message}", flush=True)
            sleep(BATCH_PAUSE_SECONDS)
            print("[BATCH RESUME] เริ่มเก็บรายการถัดไป", flush=True)

    try:

        print(

            "\nกำลังเปิด Chrome...",

            flush=True

        )

        driver = open_collector_browser()
        driver.get(category_url)

        main_page = ensure_access(driver)
        root_url = clean_category_url(main_page["url"])
        expected_ids = category_ids(category_url)
        if category_ids(root_url) != expected_ids:
            # Shopee can return to its home page after a manual sign-in.
            driver.get(category_url)
            root_url = clean_category_url(ensure_access(driver)["url"])
            if category_ids(root_url) != expected_ids:
                raise StopCollection(f"ยังยืนยันหน้าหมวด {category_label} ไม่ได้: {category_url}")
        source_url = root_url
        source_category = category_label
        print(f"\n===== หมวด: {source_category} =====", flush=True)
        current_url = driver.current_url
        current_page = parse_qs(urlsplit(current_url).query).get("page", ["0"])
        if clean_category_url(current_url) != source_url or current_page != ["0"]:
            driver.get(source_url)
        ensure_access(driver, source_url)
        manual_sort = select_bestseller_sort(driver, source_url)
        completed_pages = set()
        page_number = 1
        while True:

            page = ensure_access(driver)

            signature = (

                page["url"],

                page["active_page"]

            )

            if signature in completed_pages:

                reason = (
                    "พบหน้าผลการค้นหาเดิมซ้ำ"
                )

                break

            completed_pages.add(signature)

            print("\n" + "=" * 60)

            print(

                f"กำลังรวบรวมลิงก์หน้า "
                f"{page_number}",

                flush=True

            )

            print("=" * 60)

            page, page_rows, reached_bottom = (

                collect_page_links(

                    driver,

                    raw_rows,

                    page_number,

                    checkpoint,
                    source_category,
                    manual_sort

                )

            )

            if not page_rows:

                reason = (

                    f"ไม่พบสินค้าในหน้า "
                    f"{page_number}"

                )

                break

            print(

                "\nจำนวนสินค้าในหน้านี้:",

                len(page_rows)

            )

            print(

                "มีราคาจากหน้าค้นหา:",

                sum(

                    bool(row["listing_price"])

                    for row in page_rows

                )

            )

            print(

                "มีลิงก์รูปจากหน้าค้นหา:",

                sum(

                    bool(row["listing_main_image_url"])

                    for row in page_rows

                )

            )

            save_excel_callback()

            print(

                f"\nเก็บข้อมูลหน้า "
                f"{page_number} เรียบร้อย"

            )

            print(

                "จำนวนข้อมูลทั้งหมด:",

                len(raw_rows)

            )

            process_products(
                driver, ranked_detail_candidates(raw_rows),
                checkpoint, save_excel_callback, opened_products,
                on_product_finished=after_product, detail_cache=detail_cache,
            )
            if confirmed_count >= TOP_PER_CATEGORY:
                reason = f"เก็บสินค้าที่ผ่านเกณฑ์ครบ {TOP_PER_CATEGORY} รายการในหมวด {category_label}"
                break

            if not reached_bottom:

                reason = (

                    "เลื่อนถึงขีดจำกัดก่อนท้ายหน้า"

                )

                break

            previous = ensure_access(driver)

            if not click_next_page(driver):

                reason = (

                    "ถึงหน้าสุดท้ายหรือ"
                    "ไม่พบปุ่มหน้าถัดไป"

                )

                break

            print(

                f"กำลังเปิดหน้า "
                f"{page_number + 1}...",

                flush=True

            )

            next_page = wait_for_next_page(

                driver,

                previous,
                manual_sort

            )

            if next_page is None:

                reason = (

                    "ไม่พบผลการค้นหาหน้าใหม่"

                )

                break

            page_number += 1

        collection_finished = True
        reason = f"จบการเก็บหมวด {category_label}: {reason}"

    except StopCollection as error:

        reason = str(error)

        print(

            "\nหยุดการทำงาน:",

            reason

        )

    except KeyboardInterrupt:

        reason = "ผู้ใช้กด Ctrl+C"

        print("\nกำลังบันทึกข้อมูล...")

    except TimeoutException:

        reason = (

            "เว็บไซต์โหลดเกินเวลาที่กำหนด"

        )

    except WebDriverException as error:

        reason = (

            "Selenium หรือ Chrome ไม่ตอบสนอง"

        )

        print(error)

        traceback.print_exc()

    except Exception as error:

        reason = f"เกิดข้อผิดพลาด: {error}"

        traceback.print_exc()

    finally:

        try:

            checkpoint()

            (

                raw_path,

                filtered_path,

                raw_saved,

                filtered_saved

            ) = save_results(

                raw_rows,

                run_id,

                reason

            )

            print("\n" + "=" * 60)

            print("ผลการเก็บข้อมูล")

            print("=" * 60)

            print(

                "Raw:",

                len(raw_rows)

            )

            for label, field in (

                ("มีชื่อสินค้า", "name"),

                ("มีราคาสินค้า", "price"),

                ("มีคำอธิบาย", "description"),

                ("มี Main Image URL", "main_image_url"),

                ("มี Brand", "brand"),

                ("มี Category", "category")

            ):

                count = sum(

                    bool(row.get(field))

                    for row in raw_rows

                )

                print(

                    f"{label}: "

                    f"{count}/{len(raw_rows)}"

                )

            print(

                "Brand จาก Category:",

                sum(

                    row.get("brand_source")

                    == "Category (inferred)"

                    for row in raw_rows

                )

            )

            print(

                "Brand จาก Product Name:",

                sum(

                    row.get("brand_source")

                    == "Product Name (inferred)"

                    for row in raw_rows

                )

            )

            print(

                "ข้อมูลครบทุกช่อง:",

                sum(

                    row["status"] == "Complete"

                    for row in raw_rows

                )

            )

            print(

                "สินค้าทุกแบรนด์รวมรายการซ้ำ:",

                sum(

                    row["classification"]

                    == "Category Product"

                    for row in raw_rows

                )

            )

            print(

                "สถานะ:",

                reason

            )

            print("\nRAW FILE:")

            print(

                raw_path

                if raw_saved

                else "บันทึกไม่สำเร็จ"

            )

            print("\nFILTERED FILE:")

            print(

                filtered_path

                if filtered_saved

                else "บันทึกไม่สำเร็จ"

            )

            print("\nCHECKPOINT:")

            print(checkpoint_path)

            if DEBUG_DIR.exists():

                print("\nDEBUG FOLDER:")

                print(DEBUG_DIR)

        finally:

            if driver is not None:

                hold_browser_if_blocked(reason)

                try:

                    driver.quit()

                except WebDriverException:

                    pass

        print("\nจบการทำงานของโปรแกรม")

    unique_rows = [merge_product_group(group)[1] for group in group_products(raw_rows).values()]
    top_count = sum(map(len, build_top_rows(raw_rows, unique_rows).values()))
    return CollectionResult(collection_finished, raw_saved and filtered_saved, top_count, reason, category_label)


# ==========================================================
# 33. RUN PROGRAM
# ==========================================================

def load_recovery_rows(path):
    rows = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(rows, list) or not rows:
        raise ValueError("Checkpoint ต้องมีรายการสินค้าอย่างน้อย 1 รายการ")
    for number, row in enumerate(rows, 1):
        if not isinstance(row, dict):
            raise ValueError(f"รายการ {number} มีรูปแบบไม่ถูกต้อง")
        key = (str(row.get("shop_id", "")), str(row.get("item_id", "")))
        urls = (row.get("url"), row.get("original_url"))
        if any(not isinstance(url, str) or product_key(url) != key for url in urls):
            raise ValueError(f"URL หรือรหัสสินค้าไม่ตรงกันในรายการ {number}")
        if row.get("sort_mode") != "bestseller":
            raise ValueError("กรุณาใช้ Checkpoint จากโหมดเก็บสินค้าขายดี")
        if not row.get("classification") or not row.get("status"):
            raise ValueError(f"รายการ {number} ขาด classification หรือ status")
    return rows


def recovery_menu():
    print("\n1. เริ่มเก็บข้อมูลใหม่")
    print("2. อ่านรายละเอียดจากลิงก์ที่ค้างใน Checkpoint")
    print("3. เติมเฉพาะข้อมูลหลักที่ว่างจาก Checkpoint")
    print("4. แปลง Checkpoint เป็น Excel แบบออฟไลน์")
    print("5. เก็บต่อจากรอบที่ค้างไว้")
    print("0. ออก")
    choice = input("เลือกเมนู: ").strip()
    if choice in {"1", "5"}:
        try:
            run_collection(resume=choice == "5")
        except (StopCollection, WebDriverException, OSError) as error:
            print("หยุดก่อนเลือกหมวด:", error)
        return
    if choice not in {"2", "3", "4"}:
        return

    paths = sorted(
        OUTPUT_DIR.glob("shopee_bestsellers_checkpoint*.json"),
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )
    for number, path in enumerate(paths, 1):
        print(f"{number}. {path.name}")
    selection = input("พิมพ์หมายเลขหรือพาธไฟล์ Checkpoint: ").strip().strip('"')
    try:
        if selection.isdecimal():
            index = int(selection) - 1
            if not 0 <= index < len(paths):
                raise ValueError("หมายเลขไม่ถูกต้อง")
            source = paths[index]
        else:
            source = Path(selection).expanduser()
        rows = load_recovery_rows(source)
    except (ValueError, OSError) as error:
        print("โหลด Checkpoint ไม่สำเร็จ:", error)
        return

    recovery_id = f"{RUN_ID}_recovery"
    target = OUTPUT_DIR / f"shopee_bestsellers_checkpoint_{recovery_id}.json"
    reason = "ส่งออกข้อมูลที่มีใน Checkpoint"
    driver = None
    try:
        if choice == "4":
            return

        pending = []
        for group in group_products(rows).values():
            primary, merged = merge_product_group(group)
            if merged["classification"] == "Unavailable":
                continue
            if choice == "2":
                selected = all(row["status"] == "Link collected" for row in group)
            else:
                selected = any(not merged.get(field) for field in CORE_FIELDS)
            if selected:
                pending.append((primary, merged))

        print(f"รายการขายที่ต้องอ่าน {len(pending)} รายการ")
        if not pending:
            reason = "ไม่มีรายการที่ตรงเงื่อนไข"
            return
        if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
            reason = "ยกเลิกการเก็บข้อมูล"
            return

        options = webdriver.ChromeOptions()
        options.page_load_strategy = "eager"
        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(45)
        driver.set_script_timeout(20)
        driver.maximize_window()
        driver.get(MOBILE_TABLET_CATEGORY_URL)
        input("เข้าสู่ระบบด้วยตนเองหากจำเป็น แล้วกด Enter: ")
        ensure_access(driver)

        for number, (primary, merged) in enumerate(pending, 1):
            print(f"\nกำลังอ่านสินค้า {number}/{len(pending)}: {merged['url']}", flush=True)
            inspect_product(driver, merged, fill_only=True)
            primary.update(merged)
            save_checkpoint(rows, target)
        reason = "อ่านรายการที่เลือกเสร็จแล้ว"
    except StopCollection as error:
        reason = str(error)
        print(reason)
    except (TimeoutException, WebDriverException) as error:
        reason = f"หยุดเนื่องจาก Chrome หรือการเชื่อมต่อ: {type(error).__name__}"
        print(reason)
    except KeyboardInterrupt:
        reason = "ผู้ใช้หยุดโปรแกรม"
    finally:
        try:
            save_checkpoint(rows, target)
            raw, filtered, raw_ok, filtered_ok = save_results(rows, recovery_id, reason)
            print("RAW:", raw if raw_ok else "บันทึกไม่สำเร็จ")
            print("FILTERED:", filtered if filtered_ok else "บันทึกไม่สำเร็จ")
            print("CHECKPOINT:", target)
        finally:
            if driver is not None:
                hold_browser_if_blocked(reason)
                try:
                    driver.quit()
                except WebDriverException:
                    pass


def run_cli():
    parser = argparse.ArgumentParser(description="Shopee Bestsellers by Main Category — Manual Start")
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--menu", action="store_true", help="Open the category queue and recovery menu")
    modes.add_argument("--prepare-profile", action="store_true", help="Open the dedicated Chrome profile for sign-in")
    modes.add_argument("--list-categories", action="store_true", help="Read the main categories from Shopee again and list them")
    modes.add_argument("--resume", action="store_true", help="Continue the latest unfinished run")
    modes.add_argument(
        "--category-id", nargs="+", metavar="ID",
        help="Run only these categories; default is to choose from the list",
    )
    args = parser.parse_args()
    if args.prepare_profile:
        return prepare_chrome_profile()
    if args.menu:
        recovery_menu()
        return 0

    try:
        if args.list_categories:
            print_categories(discover_main_categories())
            return 0
        result = run_collection(requested_ids=args.category_id, resume=args.resume)
    except StopCollection as error:
        print(f"หยุดก่อนเลือกหมวด: {error}", flush=True)
        result = CollectionResult(False, False, 0, str(error))
    except KeyboardInterrupt:
        print("\nยกเลิกการเก็บข้อมูล")
        return 130
    except Exception:
        traceback.print_exc()
        result = CollectionResult(False, False, 0, "เริ่มงานไม่สำเร็จ")
    if result is None:
        return 0
    return result.exit_code


if __name__ == "__main__":
    raise SystemExit(run_cli())
