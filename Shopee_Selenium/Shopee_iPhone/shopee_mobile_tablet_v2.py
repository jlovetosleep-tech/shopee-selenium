
# ==========================================================
# SHOPEE MOBILE & TABLET CATEGORY COLLECTOR
# Python + Semi-Automated Selenium
#
# Product Name
# Product URL
# Price
# Product Description
# Main Image URL
# All Image URLs
# Brand + Brand Inference
# Category
#
# Auto Scroll
# Auto Pagination
# Auto Save
#
# NO PRODUCT DEDUPLICATION
# NO IMAGE DOWNLOAD
# NEW FILE EVERY RUN
# ==========================================================

import re
import json
import traceback

from collections import Counter
from datetime import datetime
from pathlib import Path
from time import sleep, monotonic
from urllib.parse import urlsplit, unquote, urljoin, urlunsplit
from uuid import uuid4

from bs4 import BeautifulSoup

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait

from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException,
    StaleElementReferenceException,
    ElementClickInterceptedException
)


# ==========================================================
# 1. CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

OUTPUT_DIR = BASE_DIR / "shopee_output"

OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

RUN_ID = (
    datetime.now().strftime("%Y%m%d_%H%M%S")
    + "_"
    + uuid4().hex[:6]
)

DEBUG_DIR = OUTPUT_DIR / "debug" / RUN_ID

PAGE_TIMEOUT = 20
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
    "image_urls",
    "brand",
    "category"
)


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
                r"-i\.(\d+)\.(\d+)$",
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

        if path.endswith(".svg"):

            return False

        return True

    except (ValueError, TypeError):

        return False


def normalize_images(values, page_url):

    images = []

    def add(value):

        if isinstance(value, list):

            for item in value:

                add(item)

        elif isinstance(value, dict):

            add(
                value.get("contentUrl")
                or value.get("url")
            )

        elif isinstance(value, str):

            value = value.strip()

            if not value:

                return

            url = urljoin(page_url, value)

            if allowed_image_url(url):

                if url not in images:

                    images.append(url)

    add(values)

    return images


# ==========================================================
# 9. READ PAGE
# อ่านข้อมูลจากหน้าผลการค้นหา
# ==========================================================

def read_page(driver):

    result = driver.execute_script(r"""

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

        const links = Array.from(
            document.querySelectorAll('a[href]')
        ).map(a => {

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

                url: a.href,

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

            text: (
                document.body?.innerText || ''
            ).slice(0, 12000),

            captcha: captcha,

            active_page:
                active?.textContent.trim() || '',

            at_bottom:
                root.scrollTop + root.clientHeight
                >= root.scrollHeight - 5,

            links: links

        });

    """)

    page = json.loads(result)

    product_links = []

    for item in page["links"]:

        key = product_key(
            item.get("url", "")
        )

        if not key:

            continue

        product_links.append({

            "url": item["url"],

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

            "listing_images": normalize_images(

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
# 18. READ IMAGE URLS
# ไม่ดาวน์โหลดรูปภาพ
# ==========================================================

def read_image_urls(driver, product, soup, row):

    page_url = driver.current_url

    images = []

    sources = []

    def add_images(values, source):

        normalized = normalize_images(
            values,
            page_url
        )

        added = False

        for url in normalized:

            if url not in images:

                images.append(url)

                added = True

        if added and source not in sources:

            sources.append(source)

    # JSON-LD

    add_images(

        product.get("image"),

        "Product JSON-LD"

    )

    # Meta Tag

    add_images(

        get_meta(soup, "og:image"),

        "Product Meta"

    )

    add_images(

        get_meta(soup, "twitter:image"),

        "Product Meta"

    )

    # HTML Gallery

    for selector in IMAGE_SELECTORS:

        for element in soup.select(selector):

            for attribute in (

                "src",

                "data-src",

                "data-original",

                "content",

                "href"

            ):

                add_images(

                    element.get(attribute),

                    "Product HTML"

                )

            srcset = element.get("srcset", "")

            for value in srcset.split(","):

                parts = value.strip().split()

                if parts:

                    add_images(

                        parts[0],

                        "Product HTML"

                    )

    # Visible DOM

    visible_images = driver.execute_script("""

        const selectors = [

            '[itemprop="image"]',

            '[data-testid="product-image"] img',

            '[class*="product-image"] img',

            '[class*="product-gallery"] img',

            '[class*="product-carousel"] img'

        ];

        const result = [];

        for (const selector of selectors) {

            for (const img of document.querySelectorAll(selector)) {

                for (const value of [

                    img.currentSrc,

                    img.getAttribute('src'),

                    img.getAttribute('data-src'),

                    img.getAttribute('data-original')

                ]) {

                    if (value && !result.includes(value)) {

                        result.push(value);

                    }

                }

            }

        }

        return result;

    """)

    add_images(

        visible_images,

        "Product Visible DOM"

    )

    # Listing Page Fallback

    if not images:

        add_images(

            row.get("listing_images", []),

            "Listing Page"

        )

    return images, " / ".join(sources)


# ==========================================================
# 19. CREATE PRODUCT ROW
# ==========================================================

def create_row(item, source_url, page_number):

    shop_id = item["shop_id"]

    item_id = item["item_id"]

    listing_price = item.get(
        "listing_price", ""
    )

    listing_images = item.get(
        "listing_images", []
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

        "image_urls": listing_images,

        "image_source": (
            "Listing Page"
            if listing_images else ""
        ),

        "listing_price": listing_price,

        "listing_images": listing_images,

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

def extract_details(driver, row):

    expected = (

        row["shop_id"],

        row["item_id"]

    )

    def page_ready(browser):

        page = ensure_access(browser, row["original_url"])

        if product_key(page["url"]) != expected:

            return False

        return browser.execute_script("""

            return Boolean(

                document.querySelector('h1')

                ||

                document.querySelector(
                    'script[type="application/ld+json"]'
                )

            );

        """)

    try:

        WebDriverWait(
            driver,
            PAGE_TIMEOUT
        ).until(page_ready)

    except TimeoutException:

        ensure_access(driver, row["original_url"])

    page = ensure_access(driver, row["original_url"])

    if product_key(page["url"]) != expected:

        raise StopCollection(
            "หน้าสินค้าไม่ตรงกับ URL"
        )

    soup = BeautifulSoup(

        driver.page_source,

        "html.parser"

    )

    product = read_product_json(soup)

    # Name

    name = read_name(product, soup)

    if name:

        row["name"] = name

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

    # Image URLs

    images, image_source = read_image_urls(

        driver,

        product,

        soup,

        row

    )

    if images:

        row["image_urls"] = images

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

    if brand:
        row["brand"] = brand
        row["brand_source"] = brand_source
    if category:
        row["category"] = category
        row["category_source"] = category_source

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
    source_category
):

    page = ensure_access(driver)
    listing_url = page["url"]

    start_index = len(raw_rows)

    observed_counts = Counter()

    rows_by_url = {}

    bottom_checks = 0

    for scroll in range(MAX_SCROLLS_PER_PAGE):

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

                        not row["listing_images"]

                        and item.get("listing_images")

                    ):

                        row["listing_images"] = (
                            item["listing_images"]
                        )

                        row["image_urls"] = (
                            item["listing_images"]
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

def process_products(
    driver,
    page_rows,
    checkpoint,
    save_excel_callback
):

    listing_handle = driver.current_window_handle
    listing_url = driver.current_url

    total = len(page_rows)

    for number, row in enumerate(
        page_rows,
        start=1
    ):

        ensure_access(driver, listing_url)

        print("\n" + "-" * 60)

        print(
            f"กำลังอ่านสินค้า {number}/{total}",
            flush=True
        )

        print(row["url"])

        detail_handle = None

        try:

            driver.switch_to.new_window("tab")

            detail_handle = (
                driver.current_window_handle
            )

            driver.get(
                row["original_url"]
            )

            ensure_access(driver, row["original_url"])

            extract_details(driver, row)

            if stop_reason(read_page(driver)):
                ensure_access(driver, row["original_url"])
                extract_details(driver, row)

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

            print(

                "จำนวนลิงก์รูปภาพ:",

                len(row["image_urls"])

            )

            if row["image_urls"]:

                print(

                    "Main Image URL:",

                    row["image_urls"][0]

                )

            print(

                "Classification:",

                row["classification"]

            )

            print(

                "Status:",

                row["status"]

            )

            if number % SAVE_EVERY == 0:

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

def wait_for_next_page(driver, previous):

    previous_links = [

        item["url"]

        for item in previous["product_links"]

    ]

    def changed(browser):

        current = ensure_access(browser)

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

    headers = [

        "No.",

        "Product Name",

        "Product URL",

        "Price (THB)",

        "Product Description",

        "Main Image URL",

        "All Image URLs",

        "Shop ID",

        "Item ID",

        "Brand",

        "Category",

        "Page",

        "Original URL",

        "Source Page URL",

        "Price Source",

        "Image Source",

        "Brand Source",

        "Category Source",

        "Classification",

        "Data Status",

        "DateTime",
        "Source Category"

    ]

    sheet.append(headers)

    for number, row in enumerate(
        rows,
        start=1
    ):

        images = row.get(
            "image_urls", []
        )

        main_image = (
            images[0]
            if images else ""
        )

        values = [

            number,

            row.get("name", ""),

            row.get("url", ""),

            row.get("price", ""),

            row.get("description", ""),

            main_image,

            "\n".join(images),

            row.get("shop_id", ""),

            row.get("item_id", ""),

            row.get("brand", ""),

            row.get("category", ""),

            row.get("page", ""),

            row.get("original_url", ""),

            row.get("source_url", ""),

            row.get("price_source", ""),

            row.get("image_source", ""),

            row.get("brand_source", ""),

            row.get("category_source", ""),

            row.get("classification", ""),

            row.get("status", ""),

            row.get("datetime", ""),
            row.get("source_category", "")

        ]

        sheet.append([

            safe_text(value)

            for value in values

        ])

        excel_row = sheet.max_row

        if row.get("url"):

            product_cell = sheet.cell(

                row=excel_row,

                column=3

            )

            product_cell.hyperlink = row["url"]

            product_cell.style = "Hyperlink"

        if main_image:

            image_cell = sheet.cell(

                row=excel_row,

                column=6

            )

            image_cell.hyperlink = main_image

            image_cell.style = "Hyperlink"

        for cell in sheet[excel_row]:

            cell.alignment = Alignment(

                vertical="top",

                wrap_text=cell.column in {

                    2, 5, 7, 11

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

        8, 55, 65, 20, 90,

        75, 90, 20, 20, 20,

        50, 10, 75, 75, 30,

        30, 35, 40, 25, 55,

        25, 45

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

    try:

        book.save(temp)

        temp.replace(path)

        return True

    except PermissionError:

        print(

            "[WARNING] กรุณาปิดไฟล์ Excel:",

            path.name

        )

        if temp.exists():
            fallback = path.with_name(path.stem + "_backup_" + uuid4().hex[:6] + ".xlsx")
            try:
                temp.replace(fallback)
                print("[BACKUP SAVED]", fallback)
                return fallback
            except OSError as error:
                print("[BACKUP ERROR]", error)
        return False

    except OSError as error:

        print("[SAVE ERROR]", error)

        return False

    finally:

        book.close()


# ==========================================================
# 31. SAVE RAW / FILTERED
# ==========================================================

def save_results(raw_rows, run_id, reason):

    category_rows = [

        row for row in raw_rows

        if row["classification"] == "Category Product"

    ]

    review_rows = [

        row for row in raw_rows

        if row["classification"] == "Review"

    ]

    excluded_rows = [

        row for row in raw_rows

        if row["classification"] == "Excluded"

    ]

    raw_path = OUTPUT_DIR / (

        f"mobile_tablet_raw_no_dedup_{run_id}.xlsx"

    )

    filtered_path = OUTPUT_DIR / (

        f"mobile_tablet_filtered_no_dedup_{run_id}.xlsx"

    )

    # RAW WORKBOOK

    raw_book = Workbook()

    raw_sheet = raw_book.active

    raw_sheet.title = "Raw Products"

    write_sheet(raw_sheet, raw_rows)

    # FILTERED WORKBOOK

    filtered_book = Workbook()

    products = filtered_book.active

    products.title = "Category Products"

    write_sheet(products, category_rows)

    review_sheet = filtered_book.create_sheet(
        "Review"
    )

    write_sheet(review_sheet, review_rows)

    excluded_sheet = filtered_book.create_sheet(
        "Excluded"
    )

    write_sheet(excluded_sheet, excluded_rows)

    # Group by actual product category; fall back to source category.
    groups = {}
    for row in raw_rows:
        label = row.get("category") or row.get("source_category") or "Unknown"
        groups.setdefault(label, []).append(row)
    for number, (label, rows) in enumerate(groups.items(), 1):
        leaf = re.split(r"\s*[>›»]\s*", label)[-1]
        leaf = re.sub(r'[\\/*?:\[\]]', "_", leaf).strip().strip("'") or "Unknown"
        title = f"{number:03d} {leaf}"[:31]
        write_sheet(filtered_book.create_sheet(title), rows)

    # SUMMARY

    for book in (raw_book, filtered_book):

        summary = book.create_sheet("Summary")

        summary.append([

            "รายการ",

            "จำนวน",

            "ความครบถ้วน (%)"

        ])

        total = len(raw_rows)

        summary.append([
            "ข้อมูลทั้งหมด",
            total
        ])

        fields = {

            "ชื่อสินค้า": "name",

            "ลิงก์สินค้า": "url",

            "ราคาสินค้า": "price",

            "คำอธิบายสินค้า": "description",

            "ลิงก์รูปภาพ": "image_urls",

            "Brand": "brand",

            "Category": "category"

        }

        for label, field in fields.items():

            count = sum(

                bool(row.get(field))

                for row in raw_rows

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

            row["status"] == "Complete"

            for row in raw_rows

        )

        summary.append([

            "ข้อมูลครบทุกช่อง",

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

            for row in raw_rows

        )

        category_brand_count = sum(

            row.get("brand_source")

            == "Category (inferred)"

            for row in raw_rows

        )

        name_brand_count = sum(

            row.get("brand_source")

            == "Product Name (inferred)"

            for row in raw_rows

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

            "สินค้าทุกแบรนด์รวมรายการซ้ำ",

            len(category_rows)

        ])

        summary.append([

            "Review",

            len(review_rows)

        ])

        summary.append([

            "Excluded",

            len(excluded_rows)

        ])

        summary.append([
            "ตัดสินค้าซ้ำ",
            "ไม่ตัด"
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

        raw_saved if isinstance(raw_saved, Path) else raw_path,

        filtered_saved if isinstance(filtered_saved, Path) else filtered_path,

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


def discover_subcategories(driver, root_ids):
    if not root_ids:
        return []
    links = driver.execute_script("""
        return Array.from(document.querySelectorAll('a[href]'))
          .filter(a => a.getClientRects().length > 0)
          .map(a => ({url:a.href, name:(a.innerText || a.getAttribute('title') || '').trim()}));
    """)
    result = []
    seen = set()
    for link in links:
        ids = category_ids(link["url"])
        if len(ids) <= len(root_ids) or ids[:len(root_ids)] != root_ids or ids in seen:
            continue
        seen.add(ids)
        result.append((clean_category_url(link["url"]), clean_text(link["name"]) or ".".join(ids)))
    return result


def main():

    print("=" * 60)

    print("Shopee Mobile & Tablet Category Collector")

    print("Python + Semi-Automated Selenium")

    print("Product Details + Image URLs")

    print("Brand Inference + Category")

    print("NO PRODUCT DEDUPLICATION")

    print("NO IMAGE DOWNLOAD")

    print("=" * 60)

    raw_rows = []

    completed_pages = set()

    driver = None

    page_number = 1

    reason = "จบการทำงาน"

    checkpoint_path = OUTPUT_DIR / (

        f"checkpoint_no_dedup_{RUN_ID}.json"

    )

    def checkpoint():

        save_checkpoint(

            raw_rows,

            checkpoint_path

        )

    def save_excel_callback():

        checkpoint()

        save_results(

            raw_rows,

            RUN_ID,

            "กำลังเก็บข้อมูล"

        )

    try:

        print(

            "\nกำลังเปิด Chrome...",

            flush=True

        )

        options = webdriver.ChromeOptions()

        options.page_load_strategy = "eager"

        driver = webdriver.Chrome(
            options=options
        )

        driver.set_page_load_timeout(45)

        driver.set_script_timeout(20)

        driver.maximize_window()

        driver.get(
            "https://shopee.co.th/"
        )

        print("\n1. เข้าสู่ระบบ Shopee ด้วยตนเอง")
        print("2. เปิดหมวดหลัก มือถือและแท็บเล็ต (ไม่ต้องค้นหา iPhone)")
        print("3. อย่าเลือกตัวกรองแบรนด์ เพื่อเก็บสินค้าทุกยี่ห้อ")
        print("4. รอให้สินค้าและเมนูหมวดย่อยแสดงผล")
        input("พร้อมแล้วกด Enter...")

        permission = input(

            "ยืนยันว่าได้รับอนุญาต"
            "ให้เก็บข้อมูล (y/n): "

        ).strip().lower()

        if permission != "y":

            reason = "ยกเลิกการทำงาน"

            return

        main_page = ensure_access(driver)
        root_url = clean_category_url(main_page["url"])
        root_ids = category_ids(root_url)
        if len(root_ids) != 1:
            raise StopCollection("กรุณาเปิดหน้าหมวดหลักโดยตรง ไม่ใช่หน้าค้นหาหรือหมวดย่อย (-cat.ID)")
        queue = [(root_url, "มือถือและแท็บเล็ต (หมวดหลัก)")]
        queued = {root_ids}
        for url, name in discover_subcategories(driver, root_ids):
            ids = category_ids(url)
            if ids not in queued:
                queue.append((url, name))
                queued.add(ids)
        print(f"พบหมวดย่อยจากลิงก์ที่แสดงบนเว็บ {len(queue)-1} หมวด")
        print("เพิ่ม URL หมวดย่อยที่อยู่ในหมวดหลักได้ (คั่นด้วยช่องว่าง) หรือกด Enter เพื่อใช้รายการที่พบ")
        for url in input("URL หมวดย่อยเพิ่มเติม: ").split():
            ids = category_ids(url)
            if len(ids) > len(root_ids) and ids[:len(root_ids)] == root_ids and ids not in queued:
                queue.append((clean_category_url(url), unquote(urlsplit(url).path).split("-cat.")[0].strip("/")))
                queued.add(ids)
            else:
                print("ข้าม URL ที่ไม่ใช่หมวดย่อยในหมวดหลักหรือมีอยู่แล้ว:", url)

        for source_url, source_category in queue:
            print(f"\n===== หมวด: {source_category} =====", flush=True)
            if clean_category_url(driver.current_url) != source_url:
                driver.get(source_url)
            ensure_access(driver, source_url)
            for url, name in discover_subcategories(driver, root_ids):
                ids = category_ids(url)
                if ids not in queued:
                    queue.append((url, name))
                    queued.add(ids)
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
                        source_category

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

                        bool(row["listing_images"])

                        for row in page_rows

                    )

                )

                save_excel_callback()

                process_products(

                    driver,

                    page_rows,

                    checkpoint,

                    save_excel_callback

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

                    previous

                )

                if next_page is None:

                    reason = (

                        "ไม่พบผลการค้นหาหน้าใหม่"

                    )

                    break

                page_number += 1

        reason = "จบการวนหมวดที่พบ (ตรวจสอบจำนวนข้อมูลและสถานะ): " + reason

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

                RUN_ID,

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

                ("มีลิงก์รูปภาพ", "image_urls"),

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

                try:

                    driver.quit()

                except WebDriverException:

                    pass

        print("\nจบการทำงานของโปรแกรม")


# ==========================================================
# 33. RUN PROGRAM
# ==========================================================

def recovery_menu():
    print("\n1. เริ่มเก็บข้อมูลใหม่")
    print("2. ทำงานต่อ: อ่านรายการ Link collected จาก Checkpoint")
    print("3. เติมข้อมูลที่ขาดจาก Checkpoint")
    print("4. แปลง Checkpoint เป็น Excel (ไม่เปิด Chrome)")
    print("0. ออก")
    choice = input("เลือกเมนู: ").strip()
    if choice == "1":
        main()
        return
    if choice not in {"2", "3", "4"}:
        return
    paths = sorted(OUTPUT_DIR.glob("checkpoint_no_dedup_*.json"), key=lambda p: p.stat().st_mtime, reverse=True)
    if not paths:
        print("ไม่พบ Checkpoint ใน", OUTPUT_DIR)
        return
    for i, path in enumerate(paths, 1):
        print(f"{i}. {path.name}")
    try:
        index = int(input("เลือกไฟล์ Checkpoint: ")) - 1
        if not 0 <= index < len(paths):
            raise ValueError("หมายเลขไม่ถูกต้อง")
        source = paths[index]
        rows = json.loads(source.read_text(encoding="utf-8-sig"))
        if not isinstance(rows, list) or not rows or not all(isinstance(r, dict) and r.get("url") and r.get("original_url") and r.get("classification") for r in rows):
            raise ValueError("Checkpoint ไม่ใช่รายการสินค้าที่รองรับ")
    except (ValueError, OSError) as error:
        print("โหลด Checkpoint ไม่สำเร็จ:", error)
        return
    print("โหลดแล้ว:", len(rows), "รายการ (ไม่ตัดซ้ำ)")
    recovery_id = RUN_ID + "_recovery"
    target = OUTPUT_DIR / f"checkpoint_no_dedup_{recovery_id}.json"
    def checkpoint():
        save_checkpoint(rows, target)
    def export(reason="กำลังกู้ข้อมูล"):
        checkpoint()
        raw, filtered, a, b = save_results(rows, recovery_id, reason)
        print("RAW:", raw if a else "บันทึกไม่สำเร็จ")
        print("FILTERED:", filtered if b else "บันทึกไม่สำเร็จ")
        print("CHECKPOINT:", target)
    driver = None
    reason = "กู้ข้อมูลจาก Checkpoint"
    try:
        checkpoint()
        if choice == "4":
            return
        pending = [r for r in rows if (r.get("status") == "Link collected" if choice == "2" else any(not r.get(k) for k in REQUIRED_FIELDS))]
        print("รายการที่ต้องอ่าน:", len(pending))
        if not pending:
            return
        if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
            return
        options = webdriver.ChromeOptions()
        options.page_load_strategy = "eager"
        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(45)
        driver.set_script_timeout(20)
        driver.maximize_window()
        driver.get("https://shopee.co.th/")
        input("เข้าสู่ระบบด้วยตนเองหากจำเป็น แล้วกด Enter: ")
        ensure_access(driver)
        for number, row in enumerate(pending, 1):
            print(f"\nกำลังอ่านสินค้า {number}/{len(pending)}: {row['url']}", flush=True)
            # Work on a copy: failed navigation/extraction cannot overwrite saved data.
            candidate = dict(row)
            driver.get(row["original_url"])
            ensure_access(driver, row["original_url"])
            extract_details(driver, candidate)
            ensure_access(driver, row["original_url"])
            if product_key(driver.current_url) != product_key(row["url"]):
                raise StopCollection("หน้าสินค้าไม่ตรงกับ URL")
            # Preserve nonempty fields and their provenance from the old checkpoint.
            for field in REQUIRED_FIELDS:
                if not row.get(field) and candidate.get(field):
                    row[field] = candidate[field]
                    source_field = {"price":"price_source", "image_urls":"image_source", "brand":"brand_source", "category":"category_source"}.get(field)
                    if source_field:
                        row[source_field] = candidate.get(source_field, "")
            row["classification"] = classify_product(row.get("name", ""), row.get("brand", ""), row.get("category", ""))
            row["datetime"] = now()
            update_status(row)
            checkpoint()
            print(row["status"])
            if number % SAVE_EVERY == 0:
                export()
        reason = "อ่านรายการที่เลือกเสร็จแล้ว"
    except (TimeoutException, WebDriverException) as error:
        reason = "หยุดเนื่องจากการเชื่อมต่อหรือ Chrome ผิดพลาด"
        print(reason, str(error).splitlines()[0])
    except StopCollection as error:
        reason = str(error)
        print(reason)
    except KeyboardInterrupt:
        reason = "ผู้ใช้หยุดโปรแกรม"
    finally:
        try:
            export(reason)
        finally:
            if driver is not None:
                try:
                    driver.quit()
                except WebDriverException:
                    pass


if __name__ == "__main__":

    recovery_menu()
