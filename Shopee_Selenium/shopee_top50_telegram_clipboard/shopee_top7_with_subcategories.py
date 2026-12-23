
# ==========================================================
# SHOPEE MAIN CATEGORY BESTSELLERS TOP 7 + SUBCATEGORIES TOP 5 COLLECTOR
# Python + Semi-Automated Selenium (main categories and their subcategories)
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
import os
import subprocess
import traceback
import warnings

from collections import Counter
from dataclasses import dataclass
from datetime import datetime
from getpass import GetPassWarning, getpass
from secrets import token_hex
from pathlib import Path
from time import sleep, monotonic
from urllib.parse import urlsplit, unquote, urljoin, urlunsplit, parse_qs
from urllib.request import Request, urlopen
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
    JavascriptException,
    TimeoutException,
    WebDriverException,
    StaleElementReferenceException,
    ElementClickInterceptedException
)


# ==========================================================
# 1. CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

OUTPUT_DIR = BASE_DIR / "shopee_top7_with_subcategories_output"
CHROME_PROFILE = BASE_DIR / "shopee_schedule_chrome_profile"
# ใช้การตั้งค่า Telegram ร่วมกับไฟล์ Top 50 เดิม ห้ามเปลี่ยนชื่อ
TELEGRAM_SERVICE = "Shopee Top 50 Telegram"
TELEGRAM_ACCOUNT = "collector"

TOP_PER_CATEGORY = 7
TOP_PER_SUBCATEGORY = 5
# จำนวนหมวดย่อยสูงสุดต่อหมวดหลัก (None = ทุกหมวดย่อยที่พบ)
MAX_SUBCATEGORIES = None
PRODUCTS_PER_BATCH = 20
BATCH_PAUSE_SECONDS = 3 * 60

COMPUTERS_CATEGORY_ID = "11044958"
# 3 หมวดที่เก็บ ตามลำดับ (ต้องมีหมวดคอมพิวเตอร์ 11044958 เพราะใช้เป็นหน้าเตรียมโปรไฟล์)
MAIN_CATEGORIES = (
    ("11044946", "อุปกรณ์อิเล็กทรอนิกส์", "https://shopee.co.th/Electronics-Accessories-cat.11044946"),
    ("11044951", "มือถือและแท็บเล็ต", "https://shopee.co.th/มือถือ-และ-แท็บเล็ต-cat.11044951"),
    ("11044958", "คอมพิวเตอร์และแล็ปท็อป", "https://shopee.co.th/คอมพิวเตอร์และแล็ปท็อป-cat.11044958"),
)
COMPUTERS_CATEGORY_URL = next(url for key, _, url in MAIN_CATEGORIES if key == COMPUTERS_CATEGORY_ID)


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
PRODUCT_BRAND_WAIT = 15.0  # Brand is optional after this elapsed time.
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


class AccessBlocked(StopCollection):
    """Shopee refused access: stop collecting, but leave the page open for the user."""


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

def normalize_brand(brand):

    brand = clean_text(brand)

    normalized = re.sub(
        r"\s+",
        "",
        brand.casefold()
    )

    apple_names = {

        "apple",

        "apple(แอปเปิล)",

        "apple(แอปเปิ้ล)",

        "แอปเปิล",

        "แอปเปิ้ล",

        "แอปเปิล(apple)",

        "แอปเปิ้ล(apple)"

    }

    if normalized in apple_names:

        return "Apple"

    return brand


# ==========================================================
# 6. BRAND INFERENCE
# วิเคราะห์แบรนด์จาก Category และ Product Name
# ==========================================================

def infer_brand(product_name, category):

    product_name = clean_text(product_name)

    category = clean_text(category)

    # Brand names explicitly mentioned as the product brand.
    # Do not infer a maker from compatibility references or a list of brands.
    compatibility = re.compile(
        r"สำหรับ|รองรับ|ใช้กับ|เข้ากันได้กับ|\b(?:for|compatible with|fits)\b",
        re.I,
    )
    own_title = compatibility.split(product_name, maxsplit=1)[0].strip()
    electronic_brands = (
        ("JBL", r"\bjbl\b"),
        ("Marshall", r"\bmarshall\b|มาร์แชล"),
        ("Sony", r"\bsony\b|โซนี่"),
        ("Anker", r"\banker\b"),
        ("soundcore", r"\bsoundcore\b"),
        ("AUKEY", r"\baukey\b"),
        ("Bose", r"\bbose\b"),
        ("Edifier", r"\bedifier\b"),
        ("Sennheiser", r"\bsennheiser\b"),
        ("Audio-Technica", r"audio[- ]technica"),
        ("Logitech", r"\blogitech\b"),
        ("Razer", r"\brazer\b"),
        ("HyperX", r"\bhyperx\b"),
        ("SteelSeries", r"\bsteelseries\b"),
        ("Baseus", r"\bbaseus\b"),
        ("UGREEN", r"\bugreen\b"),
        ("REMAX", r"\bremax\b"),
        ("Eloop", r"\beloop\b"),
        ("Orsen", r"\borsen\b"),
        ("CUKTECH", r"\bcuktech\b"),
        ("Amazfit", r"\bamazfit\b"),
        ("imoo", r"\bimoo\b"),
        ("Jabra", r"\bjabra\b"),
        ("FiiO", r"\bfiio\b"),
        ("Shokz", r"\bshokz\b"),
        ("QCY", r"\bqcy\b"),
        ("Haylou", r"\bhaylou\b"),
        ("Harman Kardon", r"harman[ -]kardon"),
        ("Yamaha", r"\byamaha\b|ยามาฮ่า"),
    )
    matches = [(brand, re.search(pattern, own_title, re.I))
               for brand, pattern in electronic_brands]
    matches = [(brand, m) for brand, m in matches if m]
    if len(matches) == 1:
        brand, m = matches[0]
        # Accessories naming a third-party device are ambiguous; require
        # a brand prefix for accessory titles, rather than guessing.
        prefix = re.sub(r"[^\wก-๙]", "", own_title[:m.start()])
        if not ACCESSORY_PATTERN.search(own_title) or not prefix:
            if not re.search(r"\b(?:compatible|replacement)\b|อะไหล่ทดแทน", own_title, re.I):
                return brand, "Product Name (inferred)"
    if len(matches) > 1 or (own_title != product_name and not matches):
        return "", "Missing"

    # ไม่อนุมาน Apple จากชื่ออุปกรณ์เสริม

    if ACCESSORY_PATTERN.search(product_name):

        return "", "Missing"

    if ACCESSORY_PATTERN.search(category):

        return "", "Missing"

    # ------------------------------------------------------
    # วิธีที่ 1: อ่านจาก Category
    # ------------------------------------------------------

    if category:

        parts = re.split(
            r"\s*[>›»]\s*",
            category
        )

        parts = [
            normalize_brand(part)
            for part in parts
            if part.strip()
        ]

        if parts:

            if parts[-1] == "Apple":

                return (
                    "Apple",
                    "Category (inferred)"
                )

    # ------------------------------------------------------
    # วิธีที่ 2: วิเคราะห์จากชื่อสินค้า
    # ------------------------------------------------------

    if product_name:

        if (
            APPLE_PATTERN.search(product_name)
            and MODEL_PATTERN.search(product_name)
        ):

            return (
                "Apple",
                "Product Name (inferred)"
            )

    # Other brands: use only explicit, unambiguous tokens in the name.
    for brand, pattern in (
        ("Apple", r"\b(?:iphone|ipad|apple)\b|ไอโฟน|ไอแพด|แอปเปิล"),
        ("Samsung", r"\bsamsung\b|ซัมซุง"),
        ("Xiaomi", r"\bxiaomi\b|เสี่ยวหมี่"),
        ("OPPO", r"\boppo\b"),
        ("vivo", r"\bvivo\b"),
        ("realme", r"\brealme\b"),
        ("HONOR", r"\bhonor\b"),
        ("Huawei", r"\bhuawei\b|หัวเว่ย"),
        ("Lenovo", r"\blenovo\b"),
        ("OnePlus", r"\boneplus\b"),
        ("POCO", r"\bpoco\b"),
        ("Motorola", r"\bmotorola\b"),
    ):
        if re.search(pattern, product_name, re.I):
            return brand, "Product Name (inferred)"

    return "", "Missing"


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


def stop_error(reason):
    return (AccessBlocked if reason.startswith("Access Blocked") else StopCollection)(reason)


def wait_before_closing(driver):
    """Keep the blocked Shopee page open until the user is done with it."""
    print("\n[BLOCKED] หยุดเก็บข้อมูลแล้ว และเปิดหน้า Shopee ค้างไว้ให้", flush=True)
    try:
        input("ใช้งาน Chrome หน้าต่างนี้ต่อได้ เมื่อเสร็จแล้วกด Enter เพื่อปิด Chrome: ")
    except (EOFError, KeyboardInterrupt):
        pass
    finally:
        try:
            driver.quit()
        except WebDriverException:
            pass


def ensure_access(driver, expected_url=None):
    page = read_page(driver)
    reason = stop_reason(page)
    if reason is None:
        return page
    if reason not in {"CAPTCHA", "LOGIN"}:
        raise stop_error(reason)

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
            raise stop_error(reason)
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

            for (const element of elements) {

                if (!visible(element)) {

                    continue;

                }

                const label = normalize(
                    element.innerText ||
                    element.textContent
                );

                const isBrand =
                    brandLabels.includes(label);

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

    # ======================================================
    # 6. BRAND INFERENCE
    # ส่วนที่แก้ไขใหม่
    # ======================================================

    if not brand:

        brand, brand_source = infer_brand(

            product_name,

            category

        )

    # ทำให้ APPLE(แอปเปิล) และ Apple
    # อยู่ในรูปแบบเดียวกัน

    brand = normalize_brand(brand)

    return (

        brand,

        category,

        brand_source or "Missing",

        category_source or "Missing"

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
    """Wait for core fields, giving Brand a short grace period."""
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
                brand, category, _, _ = read_brand_category(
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
                            and (brand or monotonic() - started >= PRODUCT_BRAND_WAIT)
                            and monotonic() <= deadline):
                        print("[READY] ข้อมูลหลักพร้อมและคงที่ "
                              f"({monotonic() - started:.1f} วินาที)", flush=True)
                        if not brand:
                            print("[INFO] ไม่พบ Brand ภายในเวลารอที่กำหนด — บันทึกข้อมูลหลักตามที่พบจริง", flush=True)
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


def is_confirmed_new(row):
    return row.get("classification") == "Category Product" and product_condition(row)[0] == "มือ 1"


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

        category_source

    ) = read_brand_category(

        driver,

        product,

        soup,

        row["name"]

    )

    row["brand"] = brand

    row["category"] = category

    row["brand_source"] = brand_source

    row["category_source"] = category_source

    # Stock runs after price is read because it changes the quantity box
    # and clicks product options.
    try:
        row.update(read_stock(driver))
    except JavascriptException:
        row["stock_status"] = "อ่านสต็อกไม่ได้"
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


def process_products(
    driver,
    page_rows,
    checkpoint,
    save_excel_callback,
    opened_products,
    *,
    on_product_finished=None,
):

    listing_handle = driver.current_window_handle
    listing_url = driver.current_url

    checked = 0

    for row in page_rows:

        key = (row["shop_id"], row["item_id"])
        if key in opened_products:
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

            print("Rating:", row.get("rating") or "ไม่พบ", "|", row.get("rating_source", ""))
            stock_count = row.get("stock_count")
            print("Stock Count:", stock_count if stock_count is not None else "ไม่แสดง")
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

        except AccessBlocked:

            # Leave the blocked product tab open.
            detail_handle = None
            raise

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
    columns = (
        ("No.", 8),
        ("category id", 14),
        ("Item ID", 16),
        ("Shop ID", 14),
        ("Product Name", 55),
        ("Product URL", 65),
        ("Category", 40),
        ("Price (THB)", 14),
        ("Product Page Sold Label", 24),
        ("เรทติ้งของสินค้า", 16),
        ("Stock Count (displayed)", 24),
        ("Main Image URL", 75),
        ("Product Description", 90),
        ("หมวดที่เก็บ", 50),
    )
    headers = [header for header, _ in columns]
    link_columns = [headers.index(name) + 1 for name in ("Product URL", "Main Image URL")]
    wrap_columns = {headers.index(name) + 1 for name in ("Product Name", "Category", "Product Description")}

    sheet.append(headers)

    for number, row in enumerate(rows, start=1):
        values = [
            number,
            (category_ids(row.get("source_url") or "") or ("",))[-1],
            # Text keeps Excel from showing long IDs in scientific notation.
            str(row.get("item_id") or ""),
            str(row.get("shop_id") or ""),
            row.get("name", ""),
            row.get("url", ""),
            row.get("category", ""),
            row.get("price", ""),
            row.get("detail_sold_label", ""),
            row.get("rating", ""),
            row.get("stock_count"),
            row.get("main_image_url", ""),
            row.get("description", ""),
            row.get("source_category", ""),
        ]
        sheet.append([safe_text(value) for value in values])
        excel_row = sheet.max_row

        for column in link_columns:
            if values[column - 1]:
                cell = sheet.cell(row=excel_row, column=column)
                cell.hyperlink = values[column - 1]
                cell.style = "Hyperlink"

        for cell in sheet[excel_row]:
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column in wrap_columns)

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="305496")

    for index, (_, width) in enumerate(columns, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    sheet.freeze_panes = "F2"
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


def bestseller_category_keys(rows):
    """Keep each listing's first position in Shopee's displayed order."""
    categories = {}
    for row in rows:
        label = row.get("source_category") or row.get("category") or "Unknown"
        key = (str(row["shop_id"]), str(row["item_id"]))
        categories.setdefault(label, {}).setdefault(key, None)
    return categories


def category_limit(label):
    """Subcategory labels look like 'หมวดหลัก > หมวดย่อย'."""
    return TOP_PER_SUBCATEGORY if " > " in label else TOP_PER_CATEGORY


def ranked_detail_candidates(raw_rows, label):
    """Yield products of one category that still need reading, in displayed order."""
    primary_rows = {}
    for key, group in group_products(raw_rows).items():
        primary_rows[key], _ = merge_product_group(group)
    keys = bestseller_category_keys(raw_rows).get(label, {})
    print(f"ตรวจรายการสินค้าขายดีในหมวด {label} จาก {len(keys)} รายการ")
    accepted = 0
    for key in keys:
        row = primary_rows[key]
        # A product already read in another category is counted, not opened again.
        if row["classification"] not in {"Category Product", "Unavailable"}:
            yield row
        if is_confirmed_new(row):
            accepted += 1
            if accepted >= category_limit(label):
                break


def build_top_rows(raw_rows, unique_rows):
    products = {
        (str(row["shop_id"]), str(row["item_id"])): row for row in unique_rows
    }
    # The same product can be listed in a main category and its subcategory.
    source_urls = {}
    for row in raw_rows:
        source_urls.setdefault(row.get("source_category"), row.get("source_url", ""))
    top = {}
    for label, keys in bestseller_category_keys(raw_rows).items():
        top[label] = [
            dict(products[key], source_category=label, bestseller_rank=rank,
                 source_url=source_urls.get(label) or products[key].get("source_url", ""))
            for rank, key in enumerate(keys, start=1)
            if is_confirmed_new(products[key])
        ][:category_limit(label)]
    return top


def confirmed_in_category(raw_rows, label):
    unique_rows = [merge_product_group(group)[1] for group in group_products(raw_rows).values()]
    return len(build_top_rows(raw_rows, unique_rows).get(label, []))


def save_results(raw_rows, run_id, reason):
    unique_rows = []
    duplicates = []
    for group in group_products(raw_rows).values():
        primary, merged = merge_product_group(group)
        unique_rows.append(merged)
        duplicates.extend(row for row in group if row is not primary)
    unavailable_rows = [row for row in unique_rows if row["classification"] == "Unavailable"]

    top_by_category = build_top_rows(raw_rows, unique_rows)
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

        f"main_bestsellers_raw_no_dedup_{run_id}.xlsx"

    )

    filtered_path = OUTPUT_DIR / (

        f"main_bestsellers_top7_sub5_{run_id}.xlsx"

    )

    # RAW WORKBOOK

    raw_book = Workbook()

    raw_sheet = raw_book.active

    raw_sheet.title = "Raw Products"

    write_sheet(raw_sheet, raw_rows)

    # FILTERED WORKBOOK

    filtered_book = Workbook()

    products = filtered_book.active

    products.title = "Top 7 + Sub 5"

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
        summary.append(["จำนวนรายการสูงสุดต่อหมวดหลัก", TOP_PER_CATEGORY])
        summary.append(["จำนวนรายการสูงสุดต่อหมวดย่อย", TOP_PER_SUBCATEGORY])
        summary.append(["แถวสินค้ามือ 1 ทั้งหมด (หมวดหลัก + หมวดย่อย)", len(category_rows)])
        summary.append(["แถวสินค้ามือ 1 ที่หน้าเว็บแสดงยอดขายเป็นตัวเลขเต็ม",
                        sum(exact_sold_fields(row)[0] is not None for row in category_rows)])
        summary.append(["จำนวนรายการขายที่ไม่พบยอดขาย", len(unknown_rows)])
        for label, rows in top_by_category.items():
            summary.append([f"Top {category_limit(label)} สินค้าขายดี - {label}", len(rows)])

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


READ_CATEGORY_LINKS_JS = r"""
    return Array.from(document.querySelectorAll('a[href*="-cat."]')).map(node => ({
        url: node.href,
        text: (node.innerText || node.textContent || '').replace(/\s+/g, ' ').trim()
    }));
"""

# Open the "เพิ่มเติม" list in the same sidebar block as the subcategory links.
EXPAND_SUBCATEGORIES_JS = r"""
    const link = Array.from(document.querySelectorAll('a[href*="-cat."]'))
        .find(node => node.getClientRects().length && node.href.includes('-cat.' + arguments[0] + '.'));
    let block = link?.parentElement;
    for (let depth = 0; block && depth < 5; depth++, block = block.parentElement) {
        if (block === document.body || block.querySelector('a[href*="-i."], a[href*="/product/"]')) break;
        const isMore = node => /^(เพิ่มเติม|more)$/i.test((node.innerText || '').trim());
        // Click the innermost label so the event reaches whichever parent handles it.
        const more = Array.from(block.querySelectorAll('*')).find(node =>
            node.getClientRects().length && isMore(node) && !Array.from(node.children).some(isMore));
        if (more) { more.click(); return true; }
    }
    return false;
"""


def parse_subcategories(links, category_id):
    """Keep direct subcategories of one main category, in sidebar order."""
    found = {}
    for link in links or []:
        url = clean_category_url(link.get("url") or "")
        ids = category_ids(url)
        name = clean_text(link.get("text")).replace(">", "/")
        if len(ids) == 2 and ids[0] == category_id and name:
            found.setdefault(ids[1], (name, url))
    return list(found.values())


def find_subcategories(driver, category_id):
    deadline = monotonic() + PAGE_TIMEOUT
    while True:
        ensure_access(driver)
        found = parse_subcategories(driver.execute_script(READ_CATEGORY_LINKS_JS), category_id)
        if found or monotonic() >= deadline:
            break
        sleep(1)
    if found and driver.execute_script(EXPAND_SUBCATEGORIES_JS, category_id):
        sleep(1.5)
        ensure_access(driver)
        expanded = parse_subcategories(driver.execute_script(READ_CATEGORY_LINKS_JS), category_id)
        if len(expanded) > len(found):
            found = expanded
    return found[:MAX_SUBCATEGORIES]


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


def prepare_chrome_profile():
    driver = open_collector_browser()
    try:
        driver.get(COMPUTERS_CATEGORY_URL)
        print("เข้าสู่ระบบ Shopee ใน Chrome หน้าต่างนี้หากระบบขอ แล้วกลับมาที่หมวดคอมพิวเตอร์และแล็ปท็อป")
        input("เมื่อเห็นหน้าหมวดแล้วกด Enter เพื่อปิด Chrome และบันทึกโปรไฟล์: ")
        page = read_page(driver)
        if stop_reason(page) or category_ids(page["url"]) != (COMPUTERS_CATEGORY_ID,):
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
    # Set only when Shopee blocked access; the caller closes this browser.
    open_driver: object = None

    @property
    def exit_code(self):
        return 0 if self.finished and self.files_saved and self.top_count > 0 else 1


def run_collection(category_ids_to_run=tuple(entry[0] for entry in MAIN_CATEGORIES)):
    """Collect each main category into its own files; return True if all finished."""
    if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
        return None
    targets = [entry for entry in MAIN_CATEGORIES if entry[0] in category_ids_to_run]
    success = True
    for number, (category_id, label, url) in enumerate(targets, 1):
        print(f"\n##### หมวดที่ {number}/{len(targets)}: {label} ({category_id}) #####", flush=True)
        try:
            result = main(category_id, label, url, f"{category_id}_{RUN_ID}")
        except Exception:
            traceback.print_exc()
            result = CollectionResult(False, False, 0, "บันทึกผลไม่สำเร็จ", label)
        send_collection_result(result)
        if result.open_driver is not None:
            wait_before_closing(result.open_driver)
        success = success and result.exit_code == 0
        # A block, a crash or Ctrl+C ends the whole run instead of trying the next category.
        if not result.finished or not result.files_saved:
            if len(targets) > 1:
                print(f"\nหยุดที่หมวด {label}: {result.reason}", flush=True)
                print(f"เก็บต่อจากหมวดนี้ด้วย: --start-from {category_id}", flush=True)
            return False
    return success


def main(category_id, category_label, category_url, run_id):

    print("=" * 60)

    print("Shopee Bestsellers — Main Category Top 7 + Subcategories Top 5")

    print("Python + Semi-Automated Selenium")

    print("Product Details + Main Image URL")

    print("Brand Inference + Category")

    print(f"เฉพาะสินค้ามือ 1 ในแท็บสินค้าขายดีของหมวด {category_label}: "
          f"หมวดหลัก {TOP_PER_CATEGORY} รายการ หมวดย่อยละ {TOP_PER_SUBCATEGORY} รายการ")
    print(f"เก็บชุดละ {PRODUCTS_PER_BATCH} รายการ พัก {BATCH_PAUSE_SECONDS // 60} นาทีระหว่างชุด")

    print("NO IMAGE DOWNLOAD")

    print("=" * 60)

    raw_rows = []
    opened_products = set()
    confirmed_count = 0

    driver = None

    reason = "จบการทำงาน"
    collection_finished = False
    access_blocked = False

    checkpoint_path = OUTPUT_DIR / (

        f"main_bestsellers_checkpoint_no_dedup_{run_id}.json"

    )

    def checkpoint():

        save_checkpoint(

            raw_rows,

            checkpoint_path

        )

    def save_excel_callback(reason="กำลังเก็บข้อมูล"):
        checkpoint()
        save_results(raw_rows, run_id, reason)

    def after_product(row):
        nonlocal confirmed_count
        if not is_confirmed_new(row):
            return
        confirmed_count += 1
        if confirmed_count % PRODUCTS_PER_BATCH == 0:
            minutes = BATCH_PAUSE_SECONDS // 60
            message = f"เก็บสินค้ามือ 1 ได้ {confirmed_count} รายการ พัก {minutes} นาที"
            save_excel_callback(message)
            print(f"[BATCH PAUSE] {message}", flush=True)
            sleep(BATCH_PAUSE_SECONDS)
            print("[BATCH RESUME] เริ่มเก็บรายการถัดไป", flush=True)

    def collect_category(source_category, source_url):
        """Collect one main category or subcategory; None if its page did not open."""
        print(f"\n===== หมวด: {source_category} =====", flush=True)
        driver.get(source_url)
        page = ensure_access(driver, source_url)
        if category_ids(page["url"]) != category_ids(source_url):
            return None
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
                driver, ranked_detail_candidates(raw_rows, source_category),
                checkpoint, save_excel_callback, opened_products,
                on_product_finished=after_product,
            )
            if confirmed_in_category(raw_rows, source_category) >= category_limit(source_category):
                reason = f"เก็บสินค้ามือ 1 ครบ {category_limit(source_category)} รายการ"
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

        return reason

    try:

        print(

            "\nกำลังเปิด Chrome...",

            flush=True

        )

        driver = open_collector_browser()
        driver.get(category_url)

        main_page = ensure_access(driver)
        root_url = clean_category_url(main_page["url"])
        expected_ids = (category_id,)
        if category_ids(root_url) != expected_ids:
            # Shopee can return to its home page after a manual sign-in.
            driver.get(category_url)
            root_url = clean_category_url(ensure_access(driver)["url"])
            if category_ids(root_url) != expected_ids:
                raise StopCollection(f"ยังยืนยันหน้าหมวด {category_label} ไม่ได้: {category_url}")
        subcategories = find_subcategories(driver, category_id)
        print(f"พบหมวดย่อย {len(subcategories)} หมวด: "
              + ", ".join(name for name, _ in subcategories), flush=True)

        reason = collect_category(category_label, root_url)
        if reason is None:
            raise StopCollection(f"ยังยืนยันหน้าหมวด {category_label} ไม่ได้: {category_url}")
        save_excel_callback()
        skipped = []
        for number, (name, url) in enumerate(subcategories, 1):
            label = f"{category_label} > {name}"
            print(f"\n----- หมวดย่อยที่ {number}/{len(subcategories)}: {name} -----", flush=True)
            sub_reason = collect_category(label, url)
            if sub_reason is None:
                print(f"[SKIP] เปิดหน้าหมวดย่อยไม่ได้: {url}", flush=True)
                skipped.append(name)
                continue
            print(f"จบหมวดย่อย {name}: ได้ {confirmed_in_category(raw_rows, label)}"
                  f"/{TOP_PER_SUBCATEGORY} รายการ ({sub_reason})", flush=True)
            save_excel_callback()

        if not subcategories:
            reason += " | ไม่พบรายชื่อหมวดย่อยบนหน้าเว็บ"
        else:
            reason += f" | หมวดย่อย {len(subcategories) - len(skipped)}/{len(subcategories)} หมวด"
        if skipped:
            reason += " (ข้าม: " + ", ".join(skipped) + ")"
        collection_finished = True
        reason = f"จบการเก็บหมวด {category_label}: {reason}"

    except StopCollection as error:

        reason = str(error)
        access_blocked = isinstance(error, AccessBlocked)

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

            if driver is not None and not access_blocked:

                try:

                    driver.quit()

                except WebDriverException:

                    pass

        print("\nจบการทำงานของโปรแกรม")

    unique_rows = [merge_product_group(group)[1] for group in group_products(raw_rows).values()]
    top_count = sum(map(len, build_top_rows(raw_rows, unique_rows).values()))
    return CollectionResult(collection_finished, raw_saved and filtered_saved, top_count, reason, category_label,
                            open_driver=driver if access_blocked else None)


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


def recovery_start_page(rows):
    """Return the (label, URL) of the main category the checkpoint came from."""
    for row in rows:
        ids = category_ids(row.get("source_url") or "")
        for category_id, label, url in MAIN_CATEGORIES:
            if ids and ids[0] == category_id:
                return label, url
    return next((label, url) for key, label, url in MAIN_CATEGORIES if key == COMPUTERS_CATEGORY_ID)


def recovery_menu():
    print("\n1. เริ่มเก็บข้อมูลใหม่")
    print("2. อ่านรายละเอียดจากลิงก์ที่ค้างใน Checkpoint")
    print("3. เติมเฉพาะข้อมูลหลักที่ว่างจาก Checkpoint")
    print("4. แปลง Checkpoint เป็น Excel แบบออฟไลน์")
    print("0. ออก")
    choice = input("เลือกเมนู: ").strip()
    if choice == "1":
        try:
            run_collection()
        except (StopCollection, WebDriverException) as error:
            print("หยุดก่อนเลือกหมวด:", error)
        return
    if choice not in {"2", "3", "4"}:
        return

    paths = sorted(
        OUTPUT_DIR.glob("main_bestsellers_checkpoint*.json"),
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
    target = OUTPUT_DIR / f"main_bestsellers_checkpoint_{recovery_id}.json"
    reason = "ส่งออกข้อมูลที่มีใน Checkpoint"
    driver = None
    access_blocked = False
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
        start_label, start_url = recovery_start_page([primary for primary, _ in pending])
        print(f"เปิดหน้าหมวดของ Checkpoint: {start_label}", flush=True)
        driver.get(start_url)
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
        access_blocked = isinstance(error, AccessBlocked)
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
            if driver is not None and access_blocked:
                wait_before_closing(driver)
            elif driver is not None:
                try:
                    driver.quit()
                except WebDriverException:
                    pass


class TelegramError(Exception):
    pass


def telegram_request(token, method, fields=None):
    if not re.fullmatch(r"[0-9]+:[A-Za-z0-9_-]+", token):
        raise TelegramError("รูปแบบโทเคนไม่ถูกต้อง")
    request = Request(
        f"https://api.telegram.org/bot{token}/{method}",
        data=json.dumps(fields or {}).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urlopen(request, timeout=10) as response:
            payload = json.load(response)
    except (OSError, ValueError):
        # Exception text can contain the URL, which includes the bot token.
        raise TelegramError("ติดต่อ Telegram Bot API ไม่สำเร็จ") from None
    if not isinstance(payload, dict) or not payload.get("ok"):
        raise TelegramError("Telegram Bot API ปฏิเสธคำขอ")
    return payload["result"]


def windows_credential_store():
    try:
        from keyring.backends.Windows import WinVaultKeyring
        return WinVaultKeyring()
    except ImportError:
        raise TelegramError("ต้องติดตั้ง keyring บน Windows ด้วย Python ตัวเดียวกับที่รันโค้ด") from None


def telegram_token_from_clipboard():
    powershell = Path(os.environ.get("SystemRoot", r"C:\Windows")) / (
        "System32/WindowsPowerShell/v1.0/powershell.exe"
    )
    try:
        result = subprocess.run(
            [str(powershell), "-NoProfile", "-NonInteractive", "-Command", "Get-Clipboard -Raw"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=10,
        )
    except (OSError, subprocess.TimeoutExpired):
        raise TelegramError("Could not read the Windows clipboard.") from None
    token = result.stdout.strip()
    if result.returncode or not re.fullmatch(r"[0-9]+:[A-Za-z0-9_-]+", token):
        raise TelegramError("Clipboard is not a Bot Token. Copy only the new token from BotFather and retry.")
    return token


def setup_telegram(*, use_clipboard=False):
    try:
        store = windows_credential_store()
        if use_clipboard:
            token = telegram_token_from_clipboard()
        else:
            with warnings.catch_warnings():
                warnings.simplefilter("error", GetPassWarning)
                token = getpass("วาง Bot Token จาก BotFather แล้วกด Enter (โทเคนจะไม่แสดง): ").strip()
        try:
            bot = telegram_request(token, "getMe")
        except TelegramError:
            if use_clipboard:
                raise TelegramError("Telegram rejected the token or could not be reached. Check the new token and your connection.") from None
            raise
        pairing_code = "shopee-" + token_hex(4)
        if use_clipboard:
            print(f"Open the private Telegram chat with @{bot['username']} and press Start.")
            print(f"Send this code to the bot: {pairing_code}")
            input("After sending, press Enter here: ")
        else:
            print(f"เปิดแชตส่วนตัวกับ @{bot['username']} ใน Telegram แล้วกด Start")
            print(f"ส่งข้อความนี้ถึงบอต: {pairing_code}")
            input("ส่งรหัสแล้วให้กด Enter ที่นี่: ")
        updates = telegram_request(token, "getUpdates", {"allowed_updates": ["message"], "timeout": 0})
        chat_ids = set()
        for update in updates:
            message = update.get("message", {})
            chat = message.get("chat", {})
            if (message.get("text") == pairing_code and chat.get("type") == "private"
                    and type(chat.get("id")) is int and chat["id"] > 0):
                chat_ids.add(chat["id"])
        if len(chat_ids) != 1:
            if use_clipboard:
                raise TelegramError("Pairing code not found in a private chat. Copy the Bot Token and run setup again.")
            raise TelegramError("ไม่พบรหัสจับคู่ในแชตส่วนตัว กรุณารัน --setup-telegram ใหม่")
        chat_id = chat_ids.pop()
        telegram_request(token, "sendMessage", {
            "chat_id": chat_id,
            "text": "เชื่อมต่อ Telegram กับงานเก็บ Top 7 สินค้าขายดีของ Shopee แล้ว",
        })
        store.set_password(TELEGRAM_SERVICE, TELEGRAM_ACCOUNT, json.dumps({"token": token, "chat_id": chat_id}))
        print("Telegram setup complete." if use_clipboard else "ตั้งค่า Telegram สำเร็จ")
        return 0
    except (TelegramError, EOFError, GetPassWarning) as error:
        prefix = "Telegram setup failed" if use_clipboard else "ตั้งค่า Telegram ไม่สำเร็จ"
        print(f"{prefix}: {error}")
    except KeyboardInterrupt:
        print("\nยกเลิกการตั้งค่า Telegram")
    except Exception:
        print("ตั้งค่า Telegram ไม่สำเร็จ กรุณาตรวจสอบ Windows Credential Manager และการเชื่อมต่อ")
    return 1


def send_collection_result(result):
    try:
        store = windows_credential_store()
        stored = store.get_password(TELEGRAM_SERVICE, TELEGRAM_ACCOUNT)
        if stored is None:
            print("[Telegram] ยังไม่ได้ตั้งค่าการแจ้งเตือน")
            return
        config = json.loads(stored)
        if type(config["chat_id"]) is not int or config["chat_id"] <= 0:
            raise TelegramError("ข้อมูลแชต Telegram ไม่ถูกต้อง")
        if "CAPTCHA" in result.reason:
            status = "รอบนี้หยุด • Shopee ขอให้ยืนยัน CAPTCHA"
        elif "LOGIN" in result.reason:
            status = "รอบนี้หยุด • Shopee ขอให้เข้าสู่ระบบใหม่"
        elif "Access Blocked" in result.reason:
            status = "รอบนี้หยุด • Shopee จำกัดการเข้าถึง"
        elif not result.category_label:
            status = "รอบนี้เริ่มเก็บหมวดถัดไปไม่ได้"
        elif not result.files_saved:
            status = "รอบนี้มีปัญหาขณะบันทึกไฟล์"
        elif result.finished:
            status = "เก็บข้อมูลเสร็จ" if result.top_count else "รอบนี้ไม่พบสินค้ามือ 1"
        else:
            status = "รอบนี้หยุดก่อนเก็บเสร็จ"
        scope = f" • {result.category_label}" if result.category_label else ""
        message = f"Shopee สินค้าขายดี Top 7 + หมวดย่อย Top 5{scope}\n{status}\nเวลา {now()} • {result.top_count} แถวสินค้ามือ 1 (หมวดหลัก + หมวดย่อย)"
        telegram_request(config["token"], "sendMessage", {"chat_id": config["chat_id"], "text": message})
        print("[Telegram] ส่งแจ้งเตือนแล้ว")
    except TelegramError as error:
        print(f"[Telegram] {error}")
    except Exception:
        print("[Telegram] อ่านการตั้งค่าหรือส่งการแจ้งเตือนไม่สำเร็จ")


def run_cli():
    parser = argparse.ArgumentParser(description="Shopee Bestsellers Top 7 + Subcategories Top 5 Collector — Manual Start")
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--menu", action="store_true", help="Open the collection and recovery menu")
    modes.add_argument("--prepare-profile", action="store_true", help="Open the dedicated Chrome profile for sign-in")
    modes.add_argument("--setup-telegram", action="store_true", help="Pair a private Telegram chat on this Windows account")
    modes.add_argument("--setup-telegram-clipboard", action="store_true", help="Pair using a Bot Token copied to the Windows clipboard")
    modes.add_argument("--all", action="store_true", help="Collect every main category (the default)")
    category_choices = [entry[0] for entry in MAIN_CATEGORIES]
    modes.add_argument("--category-id", choices=category_choices,
                       help="Collect only this main category")
    parser.add_argument("--start-from", choices=category_choices, help="Skip the categories before this one")
    args = parser.parse_args()
    if args.start_from and args.category_id:
        parser.error("--start-from ใช้คู่กับ --category-id ไม่ได้")
    if args.category_id:
        selected = [args.category_id]
    else:
        first = category_choices.index(args.start_from) if args.start_from else 0
        selected = category_choices[first:]
    if args.setup_telegram or args.setup_telegram_clipboard:
        return setup_telegram(use_clipboard=args.setup_telegram_clipboard)
    if args.prepare_profile:
        return prepare_chrome_profile()
    if args.menu:
        recovery_menu()
        return 0

    try:
        success = run_collection(selected)
    except KeyboardInterrupt:
        print("\nยกเลิกการเก็บข้อมูล")
        return 130
    return 0 if success is None or success else 1


if __name__ == "__main__":
    raise SystemExit(run_cli())
