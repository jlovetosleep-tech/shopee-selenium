
# ==========================================================
# SHOPEE BEAUTY & PERSONAL CARE BESTSELLERS COLLECTOR
# Python + Semi-Automated Selenium
#
# Product Name
# Product URL
# Item ID
# Category
# Price / Sold / Stock / Main Image URL
#
# หมวดหลัก เก็บทีละหมวดตามลำดับ: ความงามและของใช้ส่วนตัว (cat.11044959) -> เครื่องใช้ในบ้าน (cat.11044956)
# เก็บสินค้าขายดี Top 7 ต่อหมวด (ปรับที่ MAX_PRODUCTS)
# คอลัมน์: ชื่อสินค้า / ลิงก์สินค้า / รหัสสินค้า / หมวดหมู่ / ราคา / ยอดขาย / สต็อก / ลิงก์รูปภาพ
# สต็อก: อ่านข้อความบนหน้า ถ้าไม่มีตัวเลข พิมพ์ 99999 ในช่องจำนวนแล้วอ่าน "มีสินค้าทั้งหมด N ชิ้น"
#        (ไม่กดใส่รถเข็นหรือซื้อ และคืนช่องจำนวนเป็นค่าเดิม) มีหลายตัวเลือก: อ่านทีละตัวแล้วรวม
#
# Auto Scroll
# Auto Pagination (?page=N&sortBy=sales)
# Auto Save
#
# RAW retains occurrences; FILTERED uses Shop ID + Item ID
# Access Blocked / CAPTCHA / LOGIN: ไม่ปิด Chrome รอผู้ใช้จัดการเองแล้วเก็บต่อ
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
from random import uniform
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
from urllib3.exceptions import HTTPError
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait

from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException,
    StaleElementReferenceException,
    ElementClickInterceptedException,
    JavascriptException,
    InvalidSessionIdException,
    NoSuchWindowException,
)


# ==========================================================
# 1. CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

OUTPUT_DIR = BASE_DIR / "shopee_beauty_bestsellers_output"
# ใช้โปรไฟล์ Chrome เดียวกับไฟล์เดิม (ล็อกอินไว้แล้วใช้ต่อได้เลย)
CHROME_PROFILE = BASE_DIR / "shopee_schedule_chrome_profile"
TELEGRAM_SERVICE = "Shopee Top 50 Telegram"
TELEGRAM_ACCOUNT = "collector"

MAX_PRODUCTS = 7                 # เก็บ Top 7 ต่อหมวด (0 = เก็บสินค้าขายดีทุกรายการที่ Shopee แสดง)

# True  = เปิดหน้าสินค้าทีละตัวเพื่ออ่านชื่อและหมวดหมู่ (breadcrumb) แบบไฟล์เดิม
# False = อ่านจากหน้ารายการอย่างเดียว (เร็วกว่า เข้าเว็บน้อยกว่า หมวดหมู่ = หมวดหลัก)
READ_PRODUCT_PAGE = True

CATEGORY_ID = "11044959"
CATEGORY_LABEL = "ความงามและของใช้ส่วนตัว"
CATEGORY_URL = "https://shopee.co.th/ความงามและของใช้ส่วนตัว-cat.11044959"
CATEGORY_TARGETS = (
    (CATEGORY_ID, CATEGORY_LABEL, CATEGORY_URL),
    ("11044956", "เครื่องใช้ในบ้าน", "https://shopee.co.th/เครื่องใช้ในบ้าน-cat.11044956"),
)
CATEGORY_IDS_BY_LABEL = {label: category_id for category_id, label, _ in CATEGORY_TARGETS}
ALL_CATEGORY_LABELS = " + ".join(CATEGORY_IDS_BY_LABEL)


OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

RUN_ID = (
    datetime.now().strftime("%Y%m%d_%H%M%S")
    + "_"
    + uuid4().hex[:6]
)

DEBUG_DIR = OUTPUT_DIR / "debug" / RUN_ID
KEEP_BROWSER_OPEN_ON_STOP = True   # หยุดกลางทาง: ไม่ปิด Chrome จนกว่าจะกด Enter

PAGE_TIMEOUT = 20

# Product detail readiness (seconds); listing timeout is unchanged.
PRODUCT_MIN_WAIT = 3.0
# เว้นช่วงแบบสุ่มก่อนเปิดสินค้าตัวถัดไป ให้จังหวะคล้ายคนกดดูเอง (ลดโอกาสโดน Access Blocked)
PRODUCT_GAP_SECONDS = (8, 15)
PRODUCT_READY_TIMEOUT = 60.0
PRODUCT_POLL_INTERVAL = 1.5
PRODUCT_STABLE_CHECKS = 2
SCROLL_PAUSE = 2
BOTTOM_CHECKS = 5
MAX_SCROLLS_PER_PAGE = 300
SAVE_INTERVAL_SECONDS = 45 * 60  # เซฟไฟล์ Excel ทุก 45 นาที (checkpoint JSON ยังเซฟทุกสินค้า)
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

GENERIC_TITLES = {"shopee", "shopee thailand", "shopee thailand | ช้อปปี้"}

REQUIRED_FIELDS = (
    "name",
    "category"
)

CORE_FIELDS = REQUIRED_FIELDS
FIELD_SOURCES = {
    "category": "category_source",
}

LISTING_CATEGORY_SOURCE = "หมวดหลักที่เลือก (หน้ารายการ)"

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

PRICE_PATTERN = re.compile(
    r"฿\s*[\d,]+(?:\.\d+)?"
    r"(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?"
)



class StopCollection(Exception):
    pass


# ==========================================================
# 2. DATE AND TIME
# ==========================================================

def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ==========================================================
# 3. CLEAN TEXT
# ==========================================================

def clean_text(value):

    if value is None:
        return ""

    if isinstance(value, dict):
        return clean_text(value.get("name", ""))

    if isinstance(value, list):
        return " > ".join(
            text
            for item in value
            if (text := clean_text(item))
        )

    return " ".join(str(value).split())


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
        match = re.fullmatch(r"/product/(\d+)/(\d+)", path)
        if match is None:
            match = re.search(r"(?:-i\.|/i\.)(\d+)\.(\d+)$", path)
        return match.groups() if match else None

    except (ValueError, TypeError):
        return None


# ==========================================================
# 5. PRODUCT NAME FROM LISTING CARD
# ==========================================================

NOISE_LINE = re.compile(
    r"฿|ขายแล้ว|ขายได้|\bsold\b|^-?\d+\s*%|ส่วนลด|โค้ด|ส่งฟรี|"
    r"^\d+(?:[.,]\d+)?\s*(?:พัน|หมื่น|แสน|ล้าน|k|m)?\+?$|^(?:mall|แนะนำ|ร้านแนะนำ|ad|โฆษณา)$",
    re.I,
)


def listing_name(item):
    """ชื่อสินค้าจากการ์ด: title -> alt ของรูป -> บรรทัดข้อความที่ยาวที่สุด"""
    for value in (item.get("title"), item.get("alt")):
        value = clean_text(value)
        if len(value) >= 4 and not value.lower().startswith(("http", "data:")):
            return value
    lines = [clean_text(line) for line in (item.get("text") or "").splitlines()]
    lines = [line for line in lines if len(line) >= 8 and not NOISE_LINE.search(line)]
    return max(lines, key=len) if lines else ""


# ==========================================================
# 6. CLASSIFY PRODUCT
# คัดกรองประเภทสินค้าเท่านั้น
# ไม่ตัดรายการซ้ำ
# ==========================================================

def classify_product(name, category=""):
    # The selected category, not a keyword, defines scope.
    # Missing names are retained for review.
    return "Category Product" if clean_text(name) else "Review"


# ==========================================================
# 6A. IMAGE URL / SOLD / STOCK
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


def sold_display(row):
    """ยอดขายที่แสดง: หน้าสินค้าก่อน ถ้าไม่มีใช้ข้อความจากหน้ารายการ"""
    return row.get("detail_sold_label") or row.get("sold_label") or ""


# ==========================================================
# 7. READ PAGE
# อ่านข้อมูลจากหน้ารายการสินค้า
# ==========================================================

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

        const root = document.scrollingElement || document.documentElement;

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
        ).some(e => e.getClientRects().length > 0);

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
            const img = a.querySelector('img[alt]');
            const images = [];
            for (const picture of a.querySelectorAll('img')) {
                for (const value of [picture.currentSrc, picture.getAttribute('src'),
                                     picture.getAttribute('data-src'), picture.getAttribute('data-original')]) {
                    if (value && !images.includes(value)) images.push(value);
                }
            }
            const prices = [...new Set((a.innerText || '').match(
                /฿\s*[\d,]+(?:\.\d+)?(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?/g) || [])];
            return {
                url: url || canonical,
                canonical: canonical,
                in_grid: Boolean(node.closest(gridSelector)),
                above_sort: Boolean(hasPosition && sortBox && box.bottom <= sortBox.bottom),
                title: node.getAttribute('title') || a.getAttribute('title') || '',
                alt: img ? (img.getAttribute('alt') || '') : '',
                text: a.innerText || '',
                price: prices.length === 1 ? prices[0] : '',
                images: images
            };
        });

        return JSON.stringify({
            url: location.href,
            title: document.title,
            error_headings: Array.from(document.querySelectorAll('h1, h2, [role="alert"]'))
                .filter(node => node.getClientRects().length)
                .map(node => (node.innerText || '').trim()).slice(0, 30),
            text: (document.body?.innerText || '').slice(0, 12000),
            captcha: captcha,
            bestseller_selected: selected,
            other_sort_selected: otherSelected,
            bestseller_control_found: Boolean(bestseller),
            active_page: active?.textContent.trim() || '',
            at_bottom: root.scrollTop + root.clientHeight >= root.scrollHeight - 5,
            links: productLinks
        });

    """)

    page = json.loads(result)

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

    page["product_links"] = []
    for item, url, key in recognized_links:
        sold_count, sold_label = parse_listing_sold(item.get("text") or "")
        page["product_links"].append({
            "url": url,
            "shop_id": key[0],
            "item_id": key[1],
            "listing_title": listing_name(item),
            "listing_price": item.get("price", ""),
            "listing_main_image_url": first_valid_image(item.get("images", []), page["url"]),
            "sold_count": sold_count,
            "sold_label": sold_label,
        })
    del page["links"]

    return page


# ==========================================================
# 8. CHECK ACCESS
# ==========================================================

def stop_reason(page):
    parsed = urlsplit(page["url"])
    routes = set(parsed.path.lower().split("/"))
    title = page["title"].casefold()
    body = (title + "\n" + page["text"]).casefold()

    if parsed.hostname not in SHOPEE_HOSTS:
        return "หน้าเว็บออกจาก Shopee"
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


PAUSE_HINTS = {
    "CAPTCHA": "กรุณายืนยันตัวตน (CAPTCHA) ด้วยตนเองใน Chrome",
    "LOGIN": "กรุณาเข้าสู่ระบบด้วยตนเองใน Chrome",
}
BLOCKED_HINT = ("Shopee ปฏิเสธการเข้าถึง — Chrome จะเปิดค้างไว้\n"
                "จะล็อกอิน/เปลี่ยนบัญชี หรือรอสักพักแล้วกดรีเฟรช (F5) เองก็ได้\n"
                "ถ้าเปิดหน้าได้ตามปกติแล้ว ระบบจะเก็บข้อมูลต่อเอง")
OFFSITE_HINT = "หน้าเว็บออกนอก Shopee (เช่น หน้าล็อกอิน Google) ทำต่อให้เสร็จใน Chrome แล้วกลับมาที่ Shopee"


def pause_hint(reason):
    if reason in PAUSE_HINTS:
        return PAUSE_HINTS[reason]
    if reason.startswith("Access Blocked"):
        return BLOCKED_HINT
    return OFFSITE_HINT


def ensure_access(driver, expected_url=None):
    """เจอ CAPTCHA / LOGIN / Access Blocked / หน้านอก Shopee: ไม่ปิด Chrome
    รอให้ผู้ใช้จัดการเองใน Chrome แล้วเก็บต่อจากจุดเดิม (Ctrl+C เพื่อจบและบันทึก)"""
    page = read_page(driver)
    reason = stop_reason(page)
    if reason is None:
        return page

    print("\n" + "=" * 60, flush=True)
    print(f"[PAUSE] พบ {reason} — พักการเก็บข้อมูลไว้ชั่วคราว", flush=True)
    print(pause_hint(reason), flush=True)
    if expected_url:
        print(f"เสร็จแล้ว หากไม่กลับหน้าที่กำลังทำงาน ให้เปิด URL นี้: {expected_url}", flush=True)
    print("ไม่ปิด Chrome และไม่ต้องเริ่มรันใหม่ (Ctrl+C เพื่อจบและบันทึก)", flush=True)
    print("ระบบตรวจสอบหน้าเว็บทุก 2 วินาที ไม่ต้องกด Enter", flush=True)

    last_reason = reason
    wrong_page_notified = False
    wrong_page_since = None
    auto_returns = 0
    while True:
        sleep(2)
        try:
            page = read_page(driver)
        except WebDriverException:
            # หน้ากำลังโหลด/เปลี่ยนหน้า (เช่น ระหว่างล็อกอิน) อ่านไม่ได้ชั่วคราว
            continue
        reason = stop_reason(page)
        if reason:
            wrong_page_since = None
            if reason != last_reason:
                print(f"[PAUSE] ตอนนี้: {reason} — {pause_hint(reason)}", flush=True)
                last_reason = reason
            continue
        if expected_url:
            expected_key = product_key(expected_url)
            same = (product_key(page["url"]) == expected_key if expected_key
                    else urlsplit(page["url"]).path == urlsplit(expected_url).path
                    and urlsplit(page["url"]).query == urlsplit(expected_url).query)
            if not same:
                # ล็อกอิน/CAPTCHA ผ่านแล้วแต่ Shopee พาไปหน้าอื่น (เช่น หน้าแรก):
                # รอ 5 วินาทีให้หน้าเปลี่ยนเสร็จ แล้วเปิดหน้าเดิมให้เอง (สูงสุด 3 ครั้ง)
                if wrong_page_since is None:
                    wrong_page_since = monotonic()
                if auto_returns < 3 and monotonic() - wrong_page_since >= 5:
                    auto_returns += 1
                    wrong_page_since = None
                    print(f"[AUTO RETURN] เปิดหน้าที่กำลังเก็บข้อมูลให้อัตโนมัติ "
                          f"(ครั้งที่ {auto_returns}/3)", flush=True)
                    try:
                        driver.get(expected_url)
                    except WebDriverException:
                        pass
                    continue
                if auto_returns >= 3 and not wrong_page_notified:
                    print("ยังไม่ได้กลับหน้าที่กำลังเก็บข้อมูล: " + expected_url, flush=True)
                    wrong_page_notified = True
                continue
            wrong_page_since = None
        print("[RESUME] ยืนยันสำเร็จ เก็บข้อมูลต่อจากจุดเดิม", flush=True)
        page["resumed"] = True
        return page


# ==========================================================
# 9. JSON-LD / META / PRODUCT NAME
# ==========================================================

def find_json_type(data, target_type):

    if isinstance(data, dict):
        types = data.get("@type", [])
        if isinstance(types, str):
            types = [types]
        if isinstance(types, list) and target_type in types:
            return data
        for value in data.values():
            result = find_json_type(value, target_type)
            if result:
                return result

    elif isinstance(data, list):
        for value in data:
            result = find_json_type(value, target_type)
            if result:
                return result

    return {}


def read_json_ld(soup):

    result = []
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            result.append(json.loads(script.string or script.get_text()))
        except (ValueError, TypeError):
            continue
    return result


def read_product_json(soup):

    for data in read_json_ld(soup):
        product = find_json_type(data, "Product")
        if product:
            return product
    return {}


def get_meta(soup, name):

    element = soup.find("meta", attrs={"property": name})
    if not element:
        element = soup.find("meta", attrs={"name": name})
    if element:
        return element.get("content", "").strip()
    return ""


def read_name(product, soup):

    name = clean_text(product.get("name"))
    if name:
        return name

    heading = soup.find("h1")
    if heading:
        name = heading.get_text(" ", strip=True)
        if name:
            return name

    return get_meta(soup, "og:title")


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


DESCRIPTION_HEADINGS = {"รายละเอียดสินค้า", "คำอธิบายสินค้า", "Product Description"}
DESCRIPTION_TIMEOUT = 10.0


def read_description(product, soup):
    """คำอธิบายใต้หัวข้อบนหน้าสินค้าก่อน ถ้าไม่มีใช้ JSON-LD"""
    for heading in soup.find_all(["h1", "h2", "h3", "h4"]):
        if heading.get_text(" ", strip=True) not in DESCRIPTION_HEADINGS:
            continue
        sibling = heading.find_next_sibling()
        description = sibling.get_text("\n", strip=True) if sibling else ""
        if description:
            return description
    return BeautifulSoup(str(product.get("description") or ""), "html.parser").get_text("\n", strip=True)


def wait_for_description(driver, product, soup):
    """คำอธิบายอาจโหลดช้ากว่าชื่อสินค้า จึงรอเพิ่มได้ไม่เกิน DESCRIPTION_TIMEOUT วินาที"""
    deadline = monotonic() + DESCRIPTION_TIMEOUT
    while True:
        description = read_description(product, soup)
        if description or monotonic() >= deadline:
            return description
        sleep(PRODUCT_POLL_INTERVAL)
        soup = BeautifulSoup(driver.page_source, "html.parser")
        product = read_product_json(soup)


# ==========================================================
# 10. READ CATEGORY
# ==========================================================

def read_category(driver, product, soup, product_name):

    category = clean_text(product.get("category"))
    category_source = "Product JSON-LD" if category else ""

    # 1. Meta Tag
    if not category:
        category = get_meta(soup, "product:category")
        if category:
            category_source = "Product Meta"

    # 2. HTML itemprop
    if not category:
        element = soup.select_one('[itemprop="category"]')
        if element:
            category = (element.get("content") or element.get_text(" ", strip=True)).strip()
            if category:
                category_source = "Product HTML"

    # 3. Product Specifications DOM
    if not category:
        value = driver.execute_script(r"""
            const labels = ['หมวดหมู่', 'หมวดหมู่สินค้า', 'category'];
            const normalize = text => (text || '').trim().replace(/[:：]+$/, '').trim().toLowerCase();
            const visible = element => Boolean(element && element.getClientRects().length);
            for (const element of document.querySelectorAll('label, span, div, dt, th')) {
                if (!visible(element)) continue;
                if (!labels.includes(normalize(element.innerText || element.textContent))) continue;
                const sibling = element.nextElementSibling;
                if (!sibling || !visible(sibling)) continue;
                const value = (sibling.innerText || '').trim();
                if (value && value.length <= 300) return value;
            }
            return '';
        """)
        category = clean_text((value or "").replace("\n", " > "))
        if category:
            category_source = "Product Specifications DOM"

    # 4. Breadcrumb JSON-LD
    if not category:
        for data in read_json_ld(soup):
            breadcrumb = find_json_type(data, "BreadcrumbList")
            if not breadcrumb:
                continue
            names = []
            for entry in breadcrumb.get("itemListElement", []):
                if not isinstance(entry, dict):
                    continue
                name = clean_text(entry.get("name"))
                if not name:
                    item = entry.get("item")
                    if isinstance(item, dict):
                        name = clean_text(item.get("name"))
                if not name or name.casefold() in {"shopee", "home", "หน้าแรก", "shopee thailand"}:
                    continue
                if product_name and name.casefold() == product_name.casefold():
                    continue
                item = entry.get("item", "")
                if isinstance(item, dict):
                    item = item.get("@id") or item.get("url") or ""
                if isinstance(item, str) and product_key(urljoin(driver.current_url, item)):
                    continue
                names.append(name)
            if names:
                category = " > ".join(names)
                category_source = "Breadcrumb JSON-LD"
                break

    # 5. Breadcrumb HTML
    if not category:
        for selector in ('[aria-label="breadcrumb" i]', 'nav[aria-label*="breadcrumb" i]',
                         '[class*="breadcrumb"]'):
            for container in soup.select(selector):
                names = []
                for anchor in container.select("a[href]"):
                    name = anchor.get_text(" ", strip=True)
                    if not name or name.casefold() in {"home", "shopee", "หน้าแรก"}:
                        continue
                    if product_key(urljoin(driver.current_url, anchor.get("href", ""))):
                        continue
                    if name == product_name or name in names:
                        continue
                    names.append(name)
                if names:
                    category = " > ".join(names)
                    category_source = "Breadcrumb HTML"
                    break
            if category:
                break

    return category, category_source or "Missing"


# ==========================================================
# 11. CREATE PRODUCT ROW / DATA STATUS / DEBUG
# ==========================================================

def create_row(item, source_url, page_number):

    shop_id = item["shop_id"]
    item_id = item["item_id"]

    return {
        "name": item.get("listing_title", ""),
        "listing_name": item.get("listing_title", ""),
        "url": f"https://shopee.co.th/product/{shop_id}/{item_id}",
        "original_url": item["url"],
        "shop_id": shop_id,
        "item_id": item_id,
        "category": "",
        "category_source": "",
        "price": item.get("listing_price", ""),
        "price_source": "Listing Page" if item.get("listing_price") else "",
        "listing_price": item.get("listing_price", ""),
        "main_image_url": item.get("listing_main_image_url", ""),
        "image_source": "Listing Page" if item.get("listing_main_image_url") else "",
        "listing_main_image_url": item.get("listing_main_image_url", ""),
        "sold_count": item.get("sold_count"),
        "sold_label": item.get("sold_label", ""),
        "main_category": CATEGORY_LABEL,
        "page": page_number,
        "source_url": source_url,
        "classification": "Review",
        "status": "Link collected",
        "datetime": now()
    }


def update_status(row):

    missing = [field for field in REQUIRED_FIELDS if not row.get(field)]
    row["status"] = "Missing: " + ", ".join(missing) if missing else "Complete"


def save_debug(driver, row):

    if all(row.get(field) for field in REQUIRED_FIELDS):
        return

    DEBUG_DIR.mkdir(parents=True, exist_ok=True)
    if len(list(DEBUG_DIR.glob("debug_product_*.html"))) >= MAX_DEBUG_FILES:
        return

    html_path = DEBUG_DIR / f"debug_product_{row['shop_id']}_{row['item_id']}_{uuid4().hex[:6]}.html"
    try:
        debug_soup = BeautifulSoup(driver.page_source, "html.parser")
        for element in debug_soup.select("script, input, textarea"):
            element.decompose()
        html_path.write_text(str(debug_soup), encoding="utf-8")
        print("DEBUG HTML:", html_path)
    except (OSError, WebDriverException) as error:
        print("[DEBUG WARNING]", error)


# ==========================================================
# 12. EXTRACT PRODUCT DETAILS (ชื่อ + หมวดหมู่)
# ==========================================================

def wait_for_product_details(driver, row, expected):
    """Wait for name and category, then read them."""
    started = monotonic()
    deadline = started + PRODUCT_READY_TIMEOUT
    last_signature = None
    stable_count = 0
    missing = ["name", "category"]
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
                if clean_text(name).casefold() in GENERIC_TITLES:
                    name = ""
                category, _ = read_category(driver, product, soup, name)
                fields = {"name": name, "category": category}
                missing = [k for k, value in fields.items() if not value]
                signature = (name, category)
                if not missing:
                    stable_count = stable_count + 1 if signature == last_signature else 1
                    last_signature = signature
                    if (stable_count >= PRODUCT_STABLE_CHECKS
                            and monotonic() - started >= PRODUCT_MIN_WAIT
                            and monotonic() <= deadline):
                        print("[READY] ข้อมูลพร้อมและคงที่ "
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
                  + ("ยังขาด: " + ", ".join(missing) if missing else "ข้อมูลยังไม่คงที่")
                  + " | อ่านข้อมูลที่มีและบันทึกสถานะตามจริง", flush=True)
            return False
        sleep(min(PRODUCT_POLL_INTERVAL, remaining))


def extract_details(driver, row):

    expected = (row["shop_id"], row["item_id"])

    wait_for_product_details(driver, row, expected)

    page = ensure_access(driver, row["original_url"])
    check_product_unavailable(page, expected)
    if product_key(page["url"]) != expected:
        raise ProductPageIssue("Review", "หน้าปลายทางไม่ตรงกับรหัสสินค้า")

    soup = BeautifulSoup(driver.page_source, "html.parser")
    product = read_product_json(soup)

    # Name
    name = read_name(product, soup)
    if not name or clean_text(name).casefold() in GENERIC_TITLES:
        raise ProductPageIssue("Review", "ยังยืนยันชื่อสินค้าจากหน้าเว็บไม่ได้")
    row["name"] = name

    # Category (ถ้าหน้าสินค้าไม่แสดง ใช้หมวดหลักที่เลือก)
    category, category_source = read_category(driver, product, soup, name)
    if not category:
        category, category_source = row.get("source_category") or CATEGORY_LABEL, LISTING_CATEGORY_SOURCE
    row["category"] = category
    row["category_source"] = category_source

    # Price
    price, price_source = read_price(driver, product, soup, row)
    if price:
        row["price"] = price
        row["price_source"] = price_source

    # Main Image URL
    main_image, image_source = read_main_image_url(driver, product, soup, row)
    if main_image:
        row["main_image_url"] = main_image
        row["image_source"] = image_source

    # Sold label shown in the product header
    row["detail_sold_label"] = read_detail_sold(driver, name)

    # Description, then rating (the header has had time to load by then)
    row["description"] = wait_for_description(driver, product, soup)
    try:
        row.update(read_rating(driver, product, name))
    except JavascriptException:
        row.update({"rating": "", "rating_count": "", "rating_source": "อ่านเรทติ้งไม่ได้"})

    # Stock: shown label first, then the quantity-box probe (99999), then per option.
    # Runs after price is read because the probe changes the quantity box.
    for key in STOCK_KEYS:
        row.pop(key, None)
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

    row["classification"] = classify_product(row["name"], row["category"])
    row["datetime"] = now()
    update_status(row)
    save_debug(driver, row)
    return row


def fill_from_listing(row):
    """READ_PRODUCT_PAGE = False: ใช้ชื่อจากการ์ด และหมวดหมู่ = หมวดหลักที่เลือก"""
    row["name"] = row.get("name") or row.get("listing_name", "")
    # Stock needs the product page, so it stays blank in this mode.
    row["price"] = row.get("price") or row.get("listing_price", "")
    row["main_image_url"] = row.get("main_image_url") or row.get("listing_main_image_url", "")
    row["category"] = row.get("source_category") or CATEGORY_LABEL
    row["category_source"] = LISTING_CATEGORY_SOURCE
    row["classification"] = classify_product(row["name"], row["category"])
    row["datetime"] = now()
    update_status(row)


# ==========================================================
# 13. AUTO SCROLL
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
                row = create_row(item, page["url"], page_number)
                row["source_category"] = source_category
                row["main_category"] = source_category
                row["sort_mode"] = "bestseller"
                raw_rows.append(row)
                rows_by_url.setdefault(url, []).append(row)
                added += 1
                changed = True

            else:
                existing = rows_by_url.get(url, [])
                if occurrence <= len(existing):
                    row = existing[occurrence - 1]
                    # เติมชื่อที่โหลดภายหลัง
                    if not row["listing_name"] and item.get("listing_title"):
                        row["listing_name"] = item["listing_title"]
                        if row["status"] == "Link collected":
                            row["name"] = item["listing_title"]
                        changed = True
                    # เติมราคา รูป และยอดขายที่โหลดภายหลัง
                    if row.get("sold_count") is None and item.get("sold_count") is not None:
                        row["sold_count"] = item["sold_count"]
                        row["sold_label"] = item["sold_label"]
                        changed = True
                    if not row.get("listing_price") and item.get("listing_price"):
                        row["listing_price"] = item["listing_price"]
                        if row["status"] == "Link collected":
                            row["price"] = item["listing_price"]
                            row["price_source"] = "Listing Page"
                        changed = True
                    if not row.get("listing_main_image_url") and item.get("listing_main_image_url"):
                        row["listing_main_image_url"] = item["listing_main_image_url"]
                        if row["status"] == "Link collected":
                            row["main_image_url"] = item["listing_main_image_url"]
                            row["image_source"] = "Listing Page"
                        changed = True

        observed_counts |= current_counts

        if changed:
            checkpoint()

        print(f"หน้า {page_number} | Scroll {scroll + 1} | เพิ่ม {added} | Raw {len(raw_rows)}", flush=True)

        if page["at_bottom"] and added == 0:
            bottom_checks += 1
        else:
            bottom_checks = 0

        if bottom_checks >= BOTTOM_CHECKS:
            return page, raw_rows[start_index:], True

        driver.execute_script("window.scrollBy(0, Math.floor(window.innerHeight * 0.85));")
        sleep(SCROLL_PAUSE)
        page = ensure_access(driver, listing_url)

    return page, raw_rows[start_index:], False


# ==========================================================
# 14. PROCESS PRODUCT DETAILS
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
            page = ensure_access(driver, url)
            check_product_unavailable(page, expected)
            raise ProductPageIssue("Review", "หน้าสินค้าโหลดเกินเวลา")
        extract_details(driver, candidate)
        page = ensure_access(driver, url)
        check_product_unavailable(page, expected)
        if product_key(page["url"]) != expected:
            raise ProductPageIssue("Review", "หน้าปลายทางไม่ตรงกับรหัสสินค้า")
    except ProductPageIssue as issue:
        row["classification"] = issue.status
        row["status"] = ("Unavailable: " if issue.status == "Unavailable" else "Link review: ") + str(issue)
        row["datetime"] = now()
        print(row["status"], flush=True)
        return

    if fill_only:
        fill_blank_fields(row, candidate)
        for key in ("price", "price_source", "main_image_url", "image_source", "detail_sold_label",
                    "description", *RATING_KEYS):
            if candidate.get(key):
                row[key] = candidate[key]
        for key in STOCK_KEYS:
            if key in candidate:
                row[key] = candidate[key]
            else:
                row.pop(key, None)
        row["classification"] = candidate["classification"]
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
    should_stop=None,
):

    listing_handle = driver.current_window_handle
    listing_url = driver.current_url
    checked = 0

    for row in page_rows:

        if should_stop is not None and should_stop():
            break

        key = (row["shop_id"], row["item_id"])
        if key in opened_products:
            continue

        checked += 1
        print("\n" + "-" * 60)
        print(f"กำลังอ่านสินค้าลำดับที่ {checked}", flush=True)
        print(row["url"])

        if not READ_PRODUCT_PAGE:
            fill_from_listing(row)
            opened_products.add(key)
            checkpoint()
        else:
            if checked > 1:
                gap = uniform(*PRODUCT_GAP_SECONDS)
                print(f"[GAP] เว้นช่วง {gap:.1f} วินาทีก่อนเปิดสินค้าถัดไป", flush=True)
                sleep(gap)
            ensure_access(driver, listing_url)
            detail_handle = None
            try:
                driver.switch_to.new_window("tab")
                detail_handle = driver.current_window_handle
                inspect_product(driver, row)
                opened_products.add(key)
                checkpoint()
            finally:
                if detail_handle and detail_handle in driver.window_handles:
                    driver.switch_to.window(detail_handle)
                    driver.close()
                if listing_handle in driver.window_handles:
                    driver.switch_to.window(listing_handle)

        print("ชื่อสินค้า:", row["name"] or "ไม่พบ")
        print("Category:", row["category"] or "ไม่พบ")
        print("Category Source:", row["category_source"] or "ไม่พบ")
        print("ราคา:", row.get("price") or "ไม่พบ")
        print("ยอดขาย:", sold_display(row) or "ไม่พบ")
        stock_count = row.get("stock_count")
        print("สต็อก:", stock_count if stock_count is not None else row.get("stock_status", "ไม่แสดง"))
        print("ลิงก์รูปภาพ:", row.get("main_image_url") or "ไม่พบ")
        print("Status:", row["status"])

        if on_product_finished is not None:
            on_product_finished(row)


# ==========================================================
# 15. NEXT PAGE (ผ่าน URL ?page=N&sortBy=sales)
# ==========================================================

def wait_for_next_page(driver, previous, manual_sort=False):

    previous_links = [item["url"] for item in previous["product_links"]]

    def changed(browser):
        current = ensure_access(browser)
        if not bestseller_sort_valid(current, previous["url"], manual_sort):
            return False
        current_links = [item["url"] for item in current["product_links"]]
        navigation_changed = (
            current["url"] != previous["url"]
            or current["active_page"] != previous["active_page"]
        )
        if not current_links:
            return False
        if navigation_changed and current_links != previous_links:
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
# 16. CHECKPOINT / EXCEL
# ==========================================================

def save_checkpoint(rows, path):

    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)


def safe_text(value):

    if value is None:
        return ""
    if not isinstance(value, str):
        return value
    value = ILLEGAL_CHARACTERS_RE.sub("", value)[:32766]
    if value.startswith(("=", "+", "-", "@")):
        value = "'" + value
    return value


MAIN_HEADERS = ["ชื่อสินค้า", "ลิงก์สินค้า", "รหัสสินค้า", "หมวดหมู่",
                "ราคา (บาท)", "ยอดขาย", "ยอดขาย (ตัวเลข)", "สต็อก", "สต็อกแยกตามตัวเลือก", "ลิงก์รูปภาพ"]
# คอลัมน์ของชีตหลัก "สินค้าขายดีทั้งหมด" ห้ามสลับลำดับ
PRODUCT_HEADERS = ["No.", "category id", "Item ID", "Shop ID", "Product Name", "Product URL", "Category",
                   "Price (THB)", "Product Page Sold Label", "เรทติ้งของสินค้า", "Stock Count (displayed)",
                   "Main Image URL", "Product Description"]
DETAIL_HEADERS = ["ลำดับขายดี", "Shop ID", "หมวดหลัก", "Category Source", "Price Source", "Image Source",
                  "ยอดขาย (หน้ารายการ)", "ยอดขายตัวเลขเต็ม", "สถานะสต็อก", "หลักฐานสต็อก", "วิธีอ่านสต็อก",
                  "จำนวนสูงสุดในช่อง (probe)", "Page", "Source Page URL",
                  "Classification", "Data Status", "DateTime"]


def write_sheet(sheet, rows, *, details=False):
    """ชีตหลัก: PRODUCT_HEADERS เรียงตามลำดับขายดี / ชีตตรวจสอบ: MAIN_HEADERS + DETAIL_HEADERS"""

    sheet.append(MAIN_HEADERS + DETAIL_HEADERS if details else PRODUCT_HEADERS)

    for number, row in enumerate(rows, start=1):
        if details:
            values = [
                row.get("name", ""),
                row.get("url", ""),
                row.get("item_id", ""),
                row.get("category", ""),
                row.get("price", ""),
                sold_display(row),
                row.get("sold_count"),
                row.get("stock_count"),
                row.get("stock_by_option", ""),
                row.get("main_image_url", ""),
            ]
            values += [
                row.get("bestseller_rank", ""),
                row.get("shop_id", ""),
                row.get("main_category", ""),
                row.get("category_source", ""),
                row.get("price_source", ""),
                row.get("image_source", ""),
                row.get("sold_label", ""),
                exact_sold_fields(row)[0],
                row.get("stock_status", ""),
                row.get("stock_label", ""),
                row.get("stock_method", ""),
                row.get("stock_max_quantity"),
                row.get("page", ""),
                row.get("source_url", ""),
                row.get("classification", ""),
                row.get("status", ""),
                row.get("datetime", ""),
            ]
        else:
            values = [
                number,
                CATEGORY_IDS_BY_LABEL.get(row.get("source_category") or CATEGORY_LABEL, ""),
                row.get("item_id", ""),
                row.get("shop_id", ""),
                row.get("name", ""),
                row.get("url", ""),
                row.get("category", ""),
                row.get("price", ""),
                row.get("detail_sold_label", ""),
                row.get("rating", ""),
                row.get("stock_count"),
                row.get("main_image_url", ""),
                row.get("description", ""),
            ]
        sheet.append([safe_text(value) for value in values])

        excel_row = sheet.max_row
        for column, field in (((2, "url"), (10, "main_image_url")) if details
                              else ((6, "url"), (12, "main_image_url"))):
            if row.get(field):
                link_cell = sheet.cell(row=excel_row, column=column)
                link_cell.hyperlink = row[field]
                link_cell.style = "Hyperlink"
        for cell in sheet[excel_row]:
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column in ({1, 4} if details else {5, 7}))

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="305496")

    widths = ([70, 50, 18, 60, 20, 30, 16, 12, 60, 60,
               12, 16, 28, 30, 20, 20, 30, 18, 14, 34, 22, 20, 8, 75, 20, 22, 22] if details
              else [6, 14, 18, 16, 70, 50, 60, 20, 30, 18, 24, 60, 80])
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    sheet.freeze_panes = "B2"
    sheet.auto_filter.ref = sheet.dimensions


def safe_save(book, path):

    temp = path.with_suffix(".tmp.xlsx")
    temp_saved = False
    try:
        book.save(temp)
        temp_saved = True
        temp.replace(path)
        return path
    except PermissionError:
        print("[WARNING] กรุณาปิดไฟล์ Excel:", path.name)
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
# 17. SAVE RAW / FILTERED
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
    if merged.get("classification") == "Category Product":
        update_status(merged)
    return primary, merged


def ranked_category_keys(rows):
    """Keep each listing's first position in Shopee's displayed order."""
    categories = {}
    for row in rows:
        label = row.get("source_category") or CATEGORY_LABEL
        key = (str(row["shop_id"]), str(row["item_id"]))
        categories.setdefault(label, {}).setdefault(key, None)
    return categories


def ranked_detail_candidates(raw_rows):
    """สินค้าที่ยังไม่ได้อ่าน เรียงตามลำดับขายดี (ไม่จำกัด Top 50)"""
    grouped = group_products(raw_rows)
    primary_rows = {key: merge_product_group(group)[0] for key, group in grouped.items()}
    for label, keys in ranked_category_keys(raw_rows).items():
        print(f"ตรวจรายการสินค้าขายดีในหมวด {label} จาก {len(keys)} รายการ")
        for key in keys:
            row = primary_rows[key]
            if row["classification"] not in {"Category Product", "Unavailable"}:
                yield row


def build_ranked_rows(raw_rows, unique_rows):
    """สินค้าขายดีทั้งหมด เรียงตามลำดับที่ Shopee แสดงครั้งแรก (ไม่รวม Unavailable)"""
    products = {(str(row["shop_id"]), str(row["item_id"])): row for row in unique_rows}
    ranked = {}
    for label, keys in ranked_category_keys(raw_rows).items():
        rows = [
            dict(products[key], source_category=label, bestseller_rank=rank)
            for rank, key in enumerate(keys, start=1)
            if products[key].get("classification") != "Unavailable"
        ]
        ranked[label] = rows[:MAX_PRODUCTS] if MAX_PRODUCTS else rows
    return ranked


def save_results(raw_rows, run_id, reason):
    unique_rows = []
    duplicates = []
    for group in group_products(raw_rows).values():
        primary, merged = merge_product_group(group)
        unique_rows.append(merged)
        duplicates.extend(row for row in group if row is not primary)

    ranked_by_category = build_ranked_rows(raw_rows, unique_rows)
    category_rows = [row for rows in ranked_by_category.values() for row in rows]
    pending_rows = [row for row in category_rows if row.get("status") == "Link collected"]
    review_rows = [row for row in unique_rows if row["classification"] == "Review"
                   and row.get("status") != "Link collected"]
    unavailable_rows = [row for row in unique_rows if row["classification"] == "Unavailable"]

    filtered_path = OUTPUT_DIR / f"beauty_bestsellers_all_{run_id}.xlsx"
    book = Workbook()

    products = book.active
    products.title = "สินค้าขายดีทั้งหมด"
    write_sheet(products, category_rows)

    write_sheet(book.create_sheet("Pending"), pending_rows, details=True)
    write_sheet(book.create_sheet("Review"), review_rows, details=True)
    write_sheet(book.create_sheet("Unavailable"), unavailable_rows, details=True)
    write_sheet(book.create_sheet("Duplicates"), duplicates, details=True)
    write_sheet(book.create_sheet("Raw Products"), raw_rows, details=True)

    # SUMMARY
    summary = book.create_sheet("Summary")
    summary.append(["รายการ", "จำนวน", "ความครบถ้วน (%)"])
    total = len(category_rows)
    for line in (
        ["หมวดหลัก", " + ".join(f"{label} ({CATEGORY_IDS_BY_LABEL.get(label, '')})"
                                for label in ranked_by_category)],
        ["สินค้าขายดีทั้งหมด (ไม่ซ้ำ)", total],
        ["ยังไม่ได้อ่านหน้าสินค้า (Pending)", len(pending_rows)],
        ["Review (อ่านหน้าสินค้าไม่สำเร็จ)", len(review_rows)],
        ["Unavailable", len(unavailable_rows)],
        ["แถวในชีต Raw Products (รวมรายการซ้ำ)", len(raw_rows)],
        ["รายการซ้ำส่วนเกินใน Raw", len(duplicates)],
    ):
        summary.append(line)
    for label, field in (("ชื่อสินค้า", "name"), ("ลิงก์สินค้า", "url"),
                         ("รหัสสินค้า", "item_id"), ("หมวดหมู่", "category"),
                         ("ราคา", "price"), ("ลิงก์รูปภาพ", "main_image_url"),
                         ("ยอดขาย", "sold"), ("สต็อก (ตัวเลข)", "stock_count")):
        if field == "sold":
            count = sum(bool(sold_display(row)) for row in category_rows)
        elif field == "stock_count":
            count = sum(row.get("stock_count") is not None for row in category_rows)
        else:
            count = sum(bool(row.get(field)) for row in category_rows)
        summary.append([label, count, count / total if total else 0])
        summary.cell(row=summary.max_row, column=3).number_format = "0.00%"
    summary.append(["หมวดหมู่จากหน้าสินค้า",
                    sum(row.get("category_source", "") not in {"", "Missing", LISTING_CATEGORY_SOURCE}
                        for row in category_rows)])
    summary.append(["อ่านหน้าสินค้า (READ_PRODUCT_PAGE)", "เปิด" if READ_PRODUCT_PAGE else "ปิด"])
    summary.append(["ตัดสินค้าซ้ำ", "Shop ID + Item ID (ชีต Raw Products เก็บทุกรายการ)"])
    summary.append(["สถานะ", reason])
    summary.append(["บันทึกเมื่อ", now()])

    for cell in summary[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="305496")
    summary.column_dimensions["A"].width = 45
    summary.column_dimensions["B"].width = 65
    summary.column_dimensions["C"].width = 25

    filtered_saved = safe_save(book, filtered_path)
    return filtered_saved or filtered_path, bool(filtered_saved)


# ==========================================================
# 18. MAIN PROGRAM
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


def sales_sorted_url(url, page_index=0):
    """URL หน้าหมวดแบบเรียงตามยอดขาย (หน้าแรก = page=0)"""
    parsed = urlsplit(url)
    return urlunsplit((parsed.scheme, parsed.netloc, parsed.path,
                       f"page={page_index}&sortBy=sales", ""))


def is_sales_sorted(url):
    return parse_qs(urlsplit(url).query).get("sortBy") == ["sales"]


def bestseller_sort_valid(page, expected_url, manual_sort):
    if category_ids(page["url"]) != category_ids(expected_url) or page.get("other_sort_selected"):
        return False
    if page["bestseller_selected"] or is_sales_sorted(page["url"]):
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
        if page["bestseller_selected"] or is_sales_sorted(page["url"]):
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

    # รอ 2 รอบ: ถ้ารอบแรกหมดเวลาไปกับการพักรอ LOGIN/CAPTCHA
    # หน้าเพจอาจยังโหลดการ์ดสินค้าไม่ทัน จึงให้รออีกรอบก่อนถามผู้ใช้
    for attempt in range(2):
        try:
            WebDriverWait(driver, PAGE_TIMEOUT).until(bestseller_ready)
            return False
        except TimeoutException:
            if attempt == 0:
                print("[WAIT] หน้าเพจยังโหลดไม่ครบ รอต่ออีกรอบ...", flush=True)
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


MAX_BROWSER_RESTARTS = 5   # Chrome ปิดเองกลางทาง: เปิดใหม่แล้วเก็บต่อได้สูงสุดกี่ครั้ง


def browser_gone(error):
    """True เมื่อหน้าต่าง Chrome ถูกปิด/หลุดการเชื่อมต่อ (ไม่ใช่ error ทั่วไปของหน้าเว็บ)"""
    if isinstance(error, (InvalidSessionIdException, NoSuchWindowException)):
        return True
    message = str(error).lower()
    return any(text in message for text in (
        "invalid session id", "not connected to devtools", "chrome not reachable",
        "disconnected", "no such window", "target window already closed",
    ))


def save_stop_evidence(driver, reason):
    """หยุดกลางทาง: แสดง URL / ภาพหน้าจอ แล้วเปิด Chrome ค้างไว้ให้ดูก่อนปิด"""
    print("\n" + "=" * 60, flush=True)
    print("[STOP] เหตุผลที่หยุด:", reason, flush=True)
    try:
        print("[STOP] URL ล่าสุด:", driver.current_url, flush=True)
        print("[STOP] หัวข้อหน้า:", driver.title, flush=True)
        DEBUG_DIR.mkdir(parents=True, exist_ok=True)
        shot = DEBUG_DIR / f"stop_{datetime.now().strftime('%H%M%S')}.png"
        if driver.save_screenshot(str(shot)):
            print("[STOP] ภาพหน้าจอ:", shot, flush=True)
    except (WebDriverException, HTTPError, OSError):
        print("[STOP] Chrome ถูกปิดไปแล้ว อ่าน URL หรือถ่ายภาพหน้าจอไม่ได้", flush=True)
        return
    if KEEP_BROWSER_OPEN_ON_STOP:
        try:
            input("ดูหน้าใน Chrome ได้เลย เสร็จแล้วกด Enter เพื่อปิด Chrome: ")
        except (EOFError, KeyboardInterrupt):
            pass


def prepare_chrome_profile():
    driver = open_collector_browser()
    try:
        driver.get(sales_sorted_url(CATEGORY_URL, 0))
        print(f"เข้าสู่ระบบหรือเปลี่ยนบัญชี Shopee ใน Chrome หน้าต่างนี้ได้เลย แล้วกลับมาที่หมวด{CATEGORY_LABEL}")
        input("เมื่อเห็นหน้าหมวดแล้วกด Enter เพื่อปิด Chrome และบันทึกโปรไฟล์: ")
        page = read_page(driver)
        if stop_reason(page) or category_ids(page["url"]) != (CATEGORY_ID,):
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
    product_count: int
    reason: str
    category_label: str = ""
    file_path: str = ""

    @property
    def exit_code(self):
        return 0 if self.finished and self.files_saved and self.product_count > 0 else 1


class CollectionProgress:
    """นับสินค้าที่อ่านแล้วของแต่ละหมวด และเซฟ Excel ตามเวลา"""

    def __init__(self):
        self.count = 0
        self.kept = 0   # ไม่นับ Unavailable เพราะไม่อยู่ในชีตหลัก
        self.save_callback = None
        self.last_save = monotonic()

    def start_category(self):
        """เริ่มนับ Top ใหม่ทุกหมวด"""
        self.kept = 0

    def after_product(self, row):
        self.count += 1
        if row.get("classification") != "Unavailable":
            self.kept += 1
        if monotonic() - self.last_save >= SAVE_INTERVAL_SECONDS:
            self.last_save = monotonic()
            print(f"\n[AUTO SAVE] ครบ {SAVE_INTERVAL_SECONDS // 60} นาที เซฟไฟล์ Excel", flush=True)
            if self.save_callback is not None:
                self.save_callback(f"เซฟอัตโนมัติทุก {SAVE_INTERVAL_SECONDS // 60} นาที "
                                   f"(เก็บแล้ว {self.count} รายการ)")

    def limit_reached(self):
        return bool(MAX_PRODUCTS) and self.kept >= MAX_PRODUCTS


def run_collection():
    if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
        return None
    progress = CollectionProgress()
    statuses = []
    finished = True
    saved_files = []
    files_ok = True
    total = 0
    all_rows = []

    for category_id, label, url in CATEGORY_TARGETS:
        category_rows = []
        progress.start_category()
        try:
            result = main(category_id, label, url, raw_rows=category_rows, progress=progress,
                          run_id=f"{RUN_ID}_{category_id}")
        except Exception:
            traceback.print_exc()
            result = CollectionResult(False, False, 0, "บันทึกผลหมวดไม่สำเร็จ", label)
        all_rows.extend(category_rows)
        if result.file_path:
            saved_files.append(result.file_path)
        files_ok = files_ok and result.files_saved
        total += result.product_count
        statuses.append(f"{label} {result.product_count} รายการ • {result.reason}")
        if not result.finished or not result.files_saved:
            finished = False
            break

    if len(statuses) > 1:
        # รวมทุกหมวดไว้ในไฟล์เดียว (ไฟล์แยกหมวดยังอยู่)
        try:
            path, saved = save_results(all_rows, f"{RUN_ID}_combined", " | ".join(statuses))
        except Exception:
            traceback.print_exc()
            path, saved = "", False
        files_ok = files_ok and saved
        if saved:
            saved_files.insert(0, str(path))

    print(f"ผลรวม {total} รายการ", flush=True)
    for path in saved_files:
        print(f"ไฟล์ Excel: {path}", flush=True)
    return CollectionResult(finished, files_ok, total, " | ".join(statuses), ALL_CATEGORY_LABELS,
                            saved_files[0] if saved_files else "")


def main(category_id, category_label, category_url, *, raw_rows, progress, run_id):

    print("=" * 60)
    print(f"Shopee Bestsellers — {category_label} (หมวดหลัก)")
    print("Python + Semi-Automated Selenium")
    print("ชื่อสินค้า / ลิงก์สินค้า / รหัสสินค้า / หมวดหมู่ / ราคา / ยอดขาย / สต็อก / ลิงก์รูปภาพ")
    print("เก็บสินค้าขายดีทุกรายการ" if not MAX_PRODUCTS else f"เก็บสูงสุด {MAX_PRODUCTS} รายการ")
    print("อ่านชื่อและหมวดหมู่จากหน้าสินค้า" if READ_PRODUCT_PAGE else "อ่านจากหน้ารายการเท่านั้น")
    print("=" * 60)

    opened_products = set()
    driver = None
    page_number = 1
    reason = "จบการทำงาน"
    collection_finished = False
    filtered_path, filtered_saved = None, False

    checkpoint_path = OUTPUT_DIR / f"beauty_bestsellers_checkpoint_{run_id}.json"

    def checkpoint():
        save_checkpoint(raw_rows, checkpoint_path)

    def save_excel_callback(reason="กำลังเก็บข้อมูล"):
        checkpoint()
        save_results(raw_rows, run_id, reason)

    progress.save_callback = save_excel_callback

    try:
        print("\nกำลังเปิด Chrome...", flush=True)
        driver = open_collector_browser()

        start_url = sales_sorted_url(category_url, 0)
        driver.get(start_url)
        main_page = ensure_access(driver, start_url)
        root_url = clean_category_url(main_page["url"])
        expected_ids = (category_id,)
        if category_ids(root_url) != expected_ids:
            # Shopee can return to its home page after a manual sign-in.
            driver.get(start_url)
            root_url = clean_category_url(ensure_access(driver, start_url)["url"])
            if category_ids(root_url) != expected_ids:
                raise StopCollection(f"ยังยืนยันหน้าหมวด {category_label} ไม่ได้: {category_url}")
        source_url = root_url
        source_category = category_label
        print(f"\n===== หมวด: {source_category} ({category_id}) =====", flush=True)

        current_url = driver.current_url
        if (clean_category_url(current_url) != source_url
                or parse_qs(urlsplit(current_url).query).get("page", ["0"]) != ["0"]):
            driver.get(sales_sorted_url(source_url, 0))
        ensure_access(driver, sales_sorted_url(source_url, 0))
        manual_sort = select_bestseller_sort(driver, source_url)

        completed_pages = set()
        page_number = 1
        restarts = 0
        while True:
            signature = None
            try:
                page = ensure_access(driver)
                signature = (page["url"], page["active_page"])
                if signature in completed_pages:
                    reason = "พบหน้าผลการค้นหาเดิมซ้ำ"
                    break
                completed_pages.add(signature)

                print("\n" + "=" * 60)
                print(f"กำลังรวบรวมลิงก์หน้า {page_number}", flush=True)
                print("=" * 60)

                page, page_rows, reached_bottom = collect_page_links(
                    driver, raw_rows, page_number, checkpoint, source_category, manual_sort
                )

                if not page_rows:
                    reason = f"ไม่พบสินค้าในหน้า {page_number}"
                    break

                print("\nจำนวนสินค้าในหน้านี้:", len(page_rows))
                checkpoint()
                print(f"\nเก็บลิงก์หน้า {page_number} เรียบร้อย")
                print("จำนวนข้อมูลทั้งหมด:", len(raw_rows))

                process_products(
                    driver, ranked_detail_candidates(raw_rows),
                    checkpoint, save_excel_callback, opened_products,
                    on_product_finished=progress.after_product,
                    should_stop=progress.limit_reached,
                )
                if progress.limit_reached():
                    reason = f"เก็บครบ {MAX_PRODUCTS} รายการตามที่ตั้งไว้"
                    break

                if not reached_bottom:
                    reason = "เลื่อนถึงขีดจำกัดก่อนท้ายหน้า"
                    break

                # หน้าถัดไปผ่าน URL (?page=N&sortBy=sales) ไม่ต้องหาปุ่ม
                previous = ensure_access(driver)
                print(f"กำลังเปิดหน้า {page_number + 1}...", flush=True)
                driver.get(sales_sorted_url(source_url, page_number))
                next_page = wait_for_next_page(driver, previous, manual_sort)
                if next_page is None:
                    reason = "ถึงหน้าสุดท้าย (ไม่พบสินค้าในหน้าถัดไป)"
                    break

                page_number += 1

            except WebDriverException as error:
                if not browser_gone(error) or restarts >= MAX_BROWSER_RESTARTS:
                    raise
                # Chrome ปิดเองกลางทาง: เปิดใหม่แล้วเก็บต่อจากหน้าเดิม
                # (สินค้าที่อ่านแล้วอยู่ใน opened_products จะไม่อ่านซ้ำ)
                restarts += 1
                print(f"\n[RESTART] Chrome ถูกปิดกลางทาง เปิดใหม่ครั้งที่ "
                      f"{restarts}/{MAX_BROWSER_RESTARTS} แล้วเก็บต่อจากหน้า {page_number}", flush=True)
                checkpoint()
                try:
                    driver.quit()
                except WebDriverException:
                    pass
                driver = None
                sleep(5)
                driver = open_collector_browser()
                resume_url = sales_sorted_url(source_url, page_number - 1)
                driver.get(resume_url)
                ensure_access(driver, resume_url)
                if signature is not None:
                    completed_pages.discard(signature)

        collection_finished = True
        reason = f"จบการเก็บหมวด {category_label}: {reason}"

    except StopCollection as error:
        reason = str(error)
        print("\nหยุดการทำงาน:", reason)

    except KeyboardInterrupt:
        reason = "ผู้ใช้กด Ctrl+C"
        print("\nกำลังบันทึกข้อมูล...")

    except TimeoutException:
        reason = "เว็บไซต์โหลดเกินเวลาที่กำหนด"

    except WebDriverException as error:
        reason = "Selenium หรือ Chrome ไม่ตอบสนอง"
        print(error)
        traceback.print_exc()

    except Exception as error:
        reason = f"เกิดข้อผิดพลาด: {error}"
        traceback.print_exc()

    finally:
        try:
            checkpoint()
            filtered_path, filtered_saved = save_results(raw_rows, run_id, reason)

            unique_rows = [merge_product_group(group)[1] for group in group_products(raw_rows).values()]
            print("\n" + "=" * 60)
            print("ผลการเก็บข้อมูล")
            print("=" * 60)
            print("Raw:", len(raw_rows))
            print("สินค้าขายดี (ไม่ซ้ำ):", len(unique_rows))
            for label, field in (("มีชื่อสินค้า", "name"), ("มี Category", "category")):
                count = sum(bool(row.get(field)) for row in unique_rows)
                print(f"{label}: {count}/{len(unique_rows)}")
            print("ยังไม่ได้อ่านหน้าสินค้า:",
                  sum(row.get("status") == "Link collected" for row in unique_rows))
            print("สถานะ:", reason)
            print("\nEXCEL FILE:")
            print(filtered_path if filtered_saved else "บันทึกไม่สำเร็จ")
            print("\nCHECKPOINT:")
            print(checkpoint_path)
            if DEBUG_DIR.exists():
                print("\nDEBUG FOLDER:")
                print(DEBUG_DIR)
        finally:
            if driver is not None:
                if not collection_finished:
                    save_stop_evidence(driver, reason)
                try:
                    driver.quit()
                except WebDriverException:
                    pass
        print("\nจบการทำงานของโปรแกรม")

    unique_rows = [merge_product_group(group)[1] for group in group_products(raw_rows).values()]
    product_count = sum(map(len, build_ranked_rows(raw_rows, unique_rows).values()))
    return CollectionResult(collection_finished, filtered_saved, product_count, reason, category_label,
                            str(filtered_path) if filtered_saved else "")


# ==========================================================
# 19. RUN PROGRAM / RECOVERY MENU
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
    print("3. เติมเฉพาะชื่อ/หมวดหมู่ที่ว่างจาก Checkpoint")
    print("4. แปลง Checkpoint เป็น Excel แบบออฟไลน์")
    print("0. ออก")
    choice = input("เลือกเมนู: ").strip()
    if choice == "1":
        try:
            result = run_collection()
            if result is not None:
                send_collection_result(result)
        except (StopCollection, WebDriverException, OSError) as error:
            print("หยุดก่อนเริ่มเก็บข้อมูล:", error)
        return
    if choice not in {"2", "3", "4"}:
        return

    paths = sorted(
        OUTPUT_DIR.glob("beauty_bestsellers_checkpoint*.json"),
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
    target = OUTPUT_DIR / f"beauty_bestsellers_checkpoint_{recovery_id}.json"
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

        print(f"รายการที่ต้องอ่าน {len(pending)} รายการ")
        if not pending:
            reason = "ไม่มีรายการที่ตรงเงื่อนไข"
            return
        if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
            reason = "ยกเลิกการเก็บข้อมูล"
            return

        driver = open_collector_browser()
        driver.get(sales_sorted_url(CATEGORY_URL, 0))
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
            filtered, filtered_ok = save_results(rows, recovery_id, reason)
            print("EXCEL:", filtered if filtered_ok else "บันทึกไม่สำเร็จ")
            print("CHECKPOINT:", target)
        finally:
            if driver is not None:
                try:
                    driver.quit()
                except WebDriverException:
                    pass


# ==========================================================
# 20. TELEGRAM
# ==========================================================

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
            "text": "เชื่อมต่อ Telegram กับงานเก็บสินค้าขายดีของ Shopee แล้ว",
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
        elif not result.files_saved:
            status = "รอบนี้มีปัญหาขณะบันทึกไฟล์"
        elif result.finished:
            status = "เก็บข้อมูลเสร็จแล้ว"
        else:
            status = "รอบนี้หยุดก่อนเก็บครบ"
        scope = f" • {result.category_label}" if result.category_label else ""
        message = (f"Shopee สินค้าขายดี{scope}\n{status}\n"
                   f"เวลา {now()} • เก็บได้ {result.product_count} รายการ")
        telegram_request(config["token"], "sendMessage", {"chat_id": config["chat_id"], "text": message})
        print("[Telegram] ส่งแจ้งเตือนแล้ว")
    except TelegramError as error:
        print(f"[Telegram] {error}")
    except Exception:
        print("[Telegram] อ่านการตั้งค่าหรือส่งการแจ้งเตือนไม่สำเร็จ")


def run_cli():
    parser = argparse.ArgumentParser(description="Shopee Beauty & Personal Care Bestsellers — Manual Start")
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--menu", action="store_true", help="Open the recovery menu")
    modes.add_argument("--prepare-profile", action="store_true", help="Open the dedicated Chrome profile for sign-in")
    modes.add_argument("--setup-telegram", action="store_true", help="Pair a private Telegram chat on this Windows account")
    modes.add_argument("--setup-telegram-clipboard", action="store_true", help="Pair using a Bot Token copied to the Windows clipboard")
    args = parser.parse_args()
    if args.setup_telegram or args.setup_telegram_clipboard:
        return setup_telegram(use_clipboard=args.setup_telegram_clipboard)
    if args.prepare_profile:
        return prepare_chrome_profile()
    if args.menu:
        recovery_menu()
        return 0

    try:
        result = run_collection()
    except StopCollection as error:
        print(f"หยุดก่อนเริ่มเก็บข้อมูล: {error}", flush=True)
        result = CollectionResult(False, False, 0, str(error), ALL_CATEGORY_LABELS)
    except KeyboardInterrupt:
        print("\nยกเลิกการเก็บข้อมูล")
        return 130
    except Exception:
        traceback.print_exc()
        result = CollectionResult(False, False, 0, "เริ่มงานไม่สำเร็จ", ALL_CATEGORY_LABELS)
    if result is None:
        return 0
    send_collection_result(result)
    return result.exit_code


if __name__ == "__main__":
    raise SystemExit(run_cli())
