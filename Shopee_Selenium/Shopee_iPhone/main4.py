
# ==========================================================
# SHOPEE COMPUTERS & LAPTOPS PRODUCT COLLECTOR
# Python + Semi-Automated Selenium
#
# Main Category + Subcategories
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
# Excel Sheets by Subcategory
#
# NO PRODUCT DEDUPLICATION
# NO IMAGE DOWNLOAD
# NEW FILE EVERY RUN
# ==========================================================

import re
import json
import traceback

from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from time import sleep
from urllib.parse import urlsplit, unquote, urljoin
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

MAIN_CATEGORY = "คอมพิวเตอร์และแล็ปท็อป"

PAGE_TIMEOUT = 25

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
    "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม",
    "ขออภัย คุณไม่สามารถเข้าถึง",
    "การเข้าถึงถูกจำกัด"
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

PRICE_PATTERN = re.compile(
    r"฿\s*[\d,]+(?:\.\d+)?"
    r"(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?"
)

REQUIRED_FIELDS = (
    "name",
    "url",
    "price",
    "description",
    "image_urls",
    "brand",
    "category"
)


# ==========================================================
# 2. BRAND DATABASE
# ตัวอย่างแบรนด์ในหมวดคอมพิวเตอร์
# ใช้สำหรับวิเคราะห์ชื่อสินค้าเท่านั้น
# ==========================================================

BRAND_ALIASES = {

    "ASUS": ["ASUS", "เอซุส", "อัสซุส", "ROG"],

    "Acer": ["Acer", "เอเซอร์", "เอเซ่อร์"],

    "Lenovo": ["Lenovo", "เลอโนโว", "ThinkPad"],

    "HP": ["HP", "Hewlett Packard"],

    "Dell": ["Dell", "เดลล์", "Alienware"],

    "MSI": ["MSI"],

    "Apple": ["Apple", "MacBook", "แอปเปิล", "แอปเปิ้ล"],

    "Samsung": ["Samsung", "ซัมซุง"],

    "LG": ["LG"],

    "Huawei": ["Huawei", "หัวเว่ย"],

    "Microsoft": ["Microsoft"],

    "Gigabyte": ["Gigabyte", "AORUS"],

    "ASRock": ["ASRock"],

    "Intel": ["Intel", "อินเทล"],

    "AMD": ["AMD"],

    "NVIDIA": ["NVIDIA"],

    "Kingston": ["Kingston", "คิงส์ตัน"],

    "HyperX": ["HyperX"],

    "Corsair": ["Corsair"],

    "G.SKILL": ["G.SKILL", "G Skill"],

    "Crucial": ["Crucial"],

    "ADATA": ["ADATA"],

    "TEAMGROUP": ["TEAMGROUP", "Team Group"],

    "Western Digital": ["Western Digital", "WD"],

    "Seagate": ["Seagate"],

    "SanDisk": ["SanDisk"],

    "Toshiba": ["Toshiba"],

    "Transcend": ["Transcend"],

    "Lexar": ["Lexar"],

    "Logitech": ["Logitech", "โลจิเทค", "Logi"],

    "Razer": ["Razer"],

    "SteelSeries": ["SteelSeries"],

    "Redragon": ["Redragon"],

    "Fantech": ["Fantech"],

    "Rapoo": ["Rapoo"],

    "Keychron": ["Keychron"],

    "Ajazz": ["Ajazz"],

    "Akko": ["Akko"],

    "Dareu": ["Dareu"],

    "Royal Kludge": ["Royal Kludge"],

    "Nubwo": ["Nubwo"],

    "Epson": ["Epson", "เอปสัน"],

    "Canon": ["Canon", "แคนนอน"],

    "Brother": ["Brother", "บราเดอร์"],

    "Pantum": ["Pantum"],

    "TP-Link": ["TP-Link", "TP Link", "TPLINK"],

    "D-Link": ["D-Link", "D Link"],

    "Tenda": ["Tenda"],

    "Mercusys": ["Mercusys"],

    "Ubiquiti": ["Ubiquiti", "UniFi"],

    "MikroTik": ["MikroTik"],

    "Cisco": ["Cisco"],

    "Netgear": ["Netgear"],

    "Zyxel": ["Zyxel"],

    "BenQ": ["BenQ"],

    "AOC": ["AOC"],

    "ViewSonic": ["ViewSonic"],

    "Philips": ["Philips"],

    "Cooler Master": ["Cooler Master"],

    "Thermaltake": ["Thermaltake"],

    "DeepCool": ["DeepCool"],

    "NZXT": ["NZXT"],

    "Lian Li": ["Lian Li"],

    "Seasonic": ["Seasonic"],

    "FSP": ["FSP"],

    "Antec": ["Antec"],

    "SilverStone": ["SilverStone"],

    "ZOTAC": ["ZOTAC"],

    "GALAX": ["GALAX"],

    "Palit": ["Palit"],

    "Sapphire": ["Sapphire"],

    "PowerColor": ["PowerColor"],

    "Inno3D": ["Inno3D"],

    "UGREEN": ["UGREEN"],

    "Baseus": ["Baseus"],

    "Anker": ["Anker"],

    "Orico": ["Orico"],

    "Vention": ["Vention"],

    "Hikvision": ["Hikvision"],

    "APC": ["APC"],

    "CyberPower": ["CyberPower"]

}


class StopCollection(Exception):
    pass


# ==========================================================
# 3. GENERAL FUNCTIONS
# ==========================================================

def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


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

    return str(value).strip()


def is_shopee_url(url):

    try:
        parsed = urlsplit(url)

        return (
            parsed.scheme in {"http", "https"}
            and parsed.hostname in SHOPEE_HOSTS
        )

    except (ValueError, TypeError):
        return False


# ==========================================================
# 4. PRODUCT URL PARSER
# ใช้แยก ID เท่านั้น ไม่ตัดสินค้าซ้ำ
# ==========================================================

def product_key(url):

    if not is_shopee_url(url):
        return None

    path = unquote(
        urlsplit(url).path
    ).rstrip("/")

    match = re.fullmatch(
        r"/product/(\d+)/(\d+)",
        path
    )

    if not match:

        match = re.search(
            r"-i\.(\d+)\.(\d+)$",
            path
        )

    return match.groups() if match else None


# ==========================================================
# 5. CATEGORY URL PARSER
#
# รองรับ URL ลักษณะ
# /Computers-Laptops-cat.123456
# /Laptop-cat.123456.234567
#
# ไม่กำหนด Category ID แบบสุ่ม
# อ่านจาก URL จริงที่ผู้ใช้เปิด
# ==========================================================

def category_key(url):

    if not is_shopee_url(url):
        return None

    path = unquote(
        urlsplit(url).path
    ).rstrip("/")

    match = re.search(
        r"(?:^|[-/])cat\.(\d+(?:\.\d+)*)$",
        path,
        re.IGNORECASE
    )

    if not match:
        return None

    return tuple(
        match.group(1).split(".")
    )


# ==========================================================
# 6. NORMALIZE BRAND
# ==========================================================

def normalize_brand(brand):

    brand = clean_text(brand)

    if not brand:
        return ""

    normalized = re.sub(
        r"\s+",
        " ",
        brand
    ).strip().casefold()

    for standard, aliases in BRAND_ALIASES.items():

        for alias in [standard] + aliases:

            if normalized == alias.casefold():
                return standard

            # เช่น ASUS(เอซุส), APPLE(แอปเปิล)

            if normalized.startswith(
                alias.casefold() + "("
            ):

                return standard

            if normalized.startswith(
                alias.casefold() + " ("
            ):

                return standard

    # เก็บแบรนด์ที่เว็บไซต์ระบุจริง
    # แม้ไม่มีอยู่ใน BRAND_ALIASES

    return brand


# ==========================================================
# 7. BRAND INFERENCE
# ==========================================================

def infer_brand(product_name, category):

    product_name = clean_text(product_name)

    category = clean_text(category)

    if not product_name:
        return "", "Missing"

    # ไม่อนุมานจากชื่อสินค้าที่เป็นอุปกรณ์
    # สำหรับแบรนด์อื่นโดยไม่มีข้อมูลชัดเจน

    if re.search(
        r"สำหรับ|ใช้กับ|\bcompatible\b|\bfor\b",
        product_name,
        re.IGNORECASE
    ):

        return "", "Missing"

    # ------------------------------------------------------
    # 1. ตรวจสอบจาก Category
    # ------------------------------------------------------

    category_parts = re.split(
        r"\s*[>›»]\s*",
        category
    )

    if category_parts:

        last_part = normalize_brand(
            category_parts[-1]
        )

        if last_part in BRAND_ALIASES:

            return (
                last_part,
                "Category (inferred)"
            )

    # ------------------------------------------------------
    # 2. ตรวจสอบจากชื่อสินค้า
    # ------------------------------------------------------

    matches = []

    for standard, aliases in BRAND_ALIASES.items():

        for alias in aliases:

            pattern = (
                r"(?<![A-Za-z0-9])"
                + re.escape(alias)
                + r"(?![A-Za-z0-9])"
            )

            match = re.search(
                pattern,
                product_name,
                re.IGNORECASE
            )

            if match:

                matches.append({
                    "brand": standard,
                    "position": match.start(),
                    "length": len(alias)
                })

    if not matches:
        return "", "Missing"

    matches.sort(
        key=lambda item: (
            item["position"],
            -item["length"]
        )
    )

    brands = {
        item["brand"]
        for item in matches
    }

    # พบเพียงแบรนด์เดียว

    if len(brands) == 1:

        return (
            matches[0]["brand"],
            "Product Name (inferred)"
        )

    # พบหลายแบรนด์ เช่น ASUS + Intel + NVIDIA
    # ไม่สุ่มเลือกแบรนด์ผู้ผลิต
    # หากไม่ชัดเจนให้ตรวจสอบภายหลัง

    return "", "Multiple brands - Review"


# ==========================================================
# 8. IMAGE URL VALIDATION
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

        if any(word in path for word in excluded_words):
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

            if not value.strip():
                return

            url = urljoin(
                page_url,
                value.strip()
            )

            if allowed_image_url(url):

                if url not in images:
                    images.append(url)

    add(values)

    return images


# ==========================================================
# 9. READ PAGE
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
                'iframe[src*="hcaptcha"], ' +
                'iframe[src*="challenge"]'
            )
        ).some(
            e => e.getClientRects().length > 0
        );

        const links = Array.from(
            document.querySelectorAll('a[href]')
        ).filter(
            a => a.getClientRects().length > 0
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

            "listing_title": item.get("title", ""),

            "listing_text": item.get("text", ""),

            "listing_price": item.get("price", ""),

            "listing_images": normalize_images(
                item.get("images", []),
                page["url"]
            )

        })

    page["product_links"] = product_links

    return page


# ==========================================================
# 10. CHECK ACCESS
# หยุดเมื่อพบข้อจำกัดการเข้าถึง
# ==========================================================

def stop_reason(page):

    parsed = urlsplit(page["url"])

    routes = set(
        parsed.path.lower().split("/")
    )

    title = page["title"].casefold()

    text = (
        title + "\n" + page["text"]
    ).casefold()

    if parsed.hostname not in SHOPEE_HOSTS:

        return "หน้าเว็บออกจาก Shopee"

    if "login" in routes:

        return "พบหน้าเข้าสู่ระบบ"

    if (

        routes.intersection({
            "verify",
            "captcha",
            "challenge",
            "verification"
        })

        or page.get("captcha")

        or "captcha" in title

        or any(
            word in text
            for word in BLOCK_MESSAGES
        )

    ):

        return "พบ CAPTCHA หรือ Access Blocked"

    return None


def ensure_access(driver):

    page = read_page(driver)

    reason = stop_reason(page)

    if reason:

        raise StopCollection(reason)

    return page


# ==========================================================
# 11. DISCOVER SUBCATEGORIES
#
# อ่านลิงก์หมวดย่อยที่ปรากฏจริง
# ตรวจสอบว่าอยู่ภายใต้หมวดหลักเดียวกัน
# ==========================================================

def discover_subcategories(driver, main_key):

    print(
        "\nกำลังค้นหาหมวดย่อย...",
        flush=True
    )

    page = ensure_access(driver)

    categories = {}

    for item in page["links"]:

        url = item.get("url", "")

        key = category_key(url)

        if not key:
            continue

        # ต้องอยู่ภายใต้หมวดหลัก

        if key[:len(main_key)] != main_key:
            continue

        # ไม่เอาหมวดหลักมาเป็นหมวดย่อย

        if len(key) <= len(main_key):
            continue

        name = (
            item.get("text", "").strip()
            or item.get("title", "").strip()
        )

        if not name:
            continue

        name = " ".join(name.split())

        if len(name) > 120:
            continue

        # ตัดซ้ำเฉพาะ URL หมวดหมู่
        # ไม่เกี่ยวข้องกับการตัดสินค้าซ้ำ

        if key not in categories:

            categories[key] = {

                "name": name,

                "url": url,

                "key": key

            }

    return list(categories.values())


# ==========================================================
# 12. JSON-LD
# ==========================================================

def find_json_type(data, target_type):

    if isinstance(data, dict):

        types = data.get("@type", [])

        if isinstance(types, str):
            types = [types]

        if isinstance(types, list):

            if target_type in types:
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
# 13. META TAG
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
# 14. PRODUCT NAME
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

    return get_meta(soup, "og:title")


# ==========================================================
# 15. STRUCTURED PRICE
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
# 16. READ PRICE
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

    for selector in PRICE_SELECTORS:

        candidates = []

        for element in soup.select(selector):

            if element.find_parent(["del", "s"]):
                continue

            text = (

                element.get("content")

                or element.get_text(
                    " ", strip=True
                )

            ).strip()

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

    # อ่านจาก Visible DOM บริเวณหัวข้อสินค้า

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

            for (const e of root.querySelectorAll('div, span')) {

                if (e.children.length > 0) {
                    continue;
                }

                if (!e.getClientRects().length) {
                    continue;
                }

                const style = getComputedStyle(e);

                if (

                    style.visibility === 'hidden'

                    || style.display === 'none'

                    || style.textDecorationLine.includes('line-through')

                    || e.closest('del, s')

                ) {
                    continue;
                }

                const text = (
                    e.innerText || ''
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

    # ใช้ราคาจากหน้ารายการสินค้าเป็นข้อมูลสำรอง

    if row.get("listing_price"):

        return (
            row["listing_price"],
            "Listing Page"
        )

    return "", "Missing"


# ==========================================================
# 17. PRODUCT DESCRIPTION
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

    description = product.get(
        "description"
    ) or ""

    if description:

        return BeautifulSoup(
            str(description),
            "html.parser"
        ).get_text(
            "\n", strip=True
        )

    return ""


# ==========================================================
# 18. READ BRAND AND CATEGORY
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

            const normalize = text => (
                text || ''
            ).trim()
             .replace(/[:：]+$/, '')
             .trim()
             .toLowerCase();

            for (
                const element
                of document.querySelectorAll(
                    'label, span, div, dt, th'
                )
            ) {

                if (!element.getClientRects().length) {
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

                const sibling =
                    element.nextElementSibling;

                if (!sibling) {
                    continue;
                }

                if (!sibling.getClientRects().length) {
                    continue;
                }

                const value = (
                    sibling.innerText || ''
                ).trim();

                if (!value) {
                    continue;
                }

                if (

                    isBrand

                    && !output.brand

                    && value.length <= 80

                ) {

                    output.brand = value;

                }

                if (

                    isCategory

                    && !output.category

                    && value.length <= 300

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

            item = entry.get("item", "")

            if not name and isinstance(item, dict):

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

            if name.casefold() == product_name.casefold():
                continue

            if isinstance(item, dict):

                item = (

                    item.get("@id")

                    or item.get("url")

                    or ""

                )

            if isinstance(item, str) and item:

                full_url = urljoin(
                    driver.current_url,
                    item
                )

                if product_key(full_url):
                    continue

            names.append(name)

        if names:

            category = " > ".join(names)

            category_source = "Breadcrumb JSON-LD"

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

                    if not name:
                        continue

                    if name.casefold() in {
                        "home", "shopee", "หน้าแรก"
                    }:

                        continue

                    if name.casefold() == product_name.casefold():
                        continue

                    href = urljoin(
                        driver.current_url,
                        anchor.get("href", "")
                    )

                    if product_key(href):
                        continue

                    if name not in names:
                        names.append(name)

                if names:

                    category = " > ".join(names)

                    category_source = "Breadcrumb HTML"

                    break

            if category:
                break

    # ------------------------------------------------------
    # 6. Brand Inference
    # ------------------------------------------------------

    if not brand:

        brand, brand_source = infer_brand(
            product_name,
            category
        )

    brand = normalize_brand(brand)

    return (

        brand,

        category,

        brand_source or "Missing",

        category_source or "Missing"

    )


# ==========================================================
# 19. READ IMAGE URLS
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

    add_images(
        product.get("image"),
        "Product JSON-LD"
    )

    add_images(
        get_meta(soup, "og:image"),
        "Product Meta"
    )

    add_images(
        get_meta(soup, "twitter:image"),
        "Product Meta"
    )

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

            srcset = element.get(
                "srcset", ""
            )

            for value in srcset.split(","):

                parts = value.strip().split()

                if parts:

                    add_images(
                        parts[0],
                        "Product HTML"
                    )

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

    if not images:

        add_images(

            row.get("listing_images", []),

            "Listing Page"

        )

    return images, " / ".join(sources)


# ==========================================================
# 20. CLASSIFY CATEGORY
#
# ไม่คัดกรองเฉพาะ iPhone อีกต่อไป
# ตรวจสอบหมวดจากข้อมูลสินค้าจริง
# ==========================================================

def category_is_computer(category):

    category = clean_text(category)

    if not category:
        return False

    parts = re.split(
        r"\s*[>›»]\s*",
        category
    )

    roots = {

        "คอมพิวเตอร์และแล็ปท็อป",

        "คอมพิวเตอร์และแล็ปท็อปส์",

        "คอมพิวเตอร์และโน้ตบุ๊ก",

        "computers&laptops",

        "computersandlaptops",

        "computerslaptops"

    }

    for part in parts:

        normalized = re.sub(
            r"\s+",
            "",
            part.casefold()
        )

        if normalized in roots:
            return True

    return False


def classify_product(row):

    category = row.get("category", "")

    if category_is_computer(category):

        return "Computer Category"

    if not category:

        return "Review"

    # ไม่มีหลักฐานชัดเจนว่าอยู่ในหมวดหลัก
    # เก็บไว้ใน Review ไม่ลบข้อมูลทิ้ง

    return "Review"


# ==========================================================
# 21. CREATE PRODUCT ROW
# ==========================================================

def create_row(
    item,
    source_url,
    page_number,
    subcategory
):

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

        "image_urls": listing_images.copy(),

        "image_source": (
            "Listing Page"
            if listing_images else ""
        ),

        "listing_price": listing_price,

        "listing_images": listing_images.copy(),

        "shop_id": shop_id,

        "item_id": item_id,

        "brand": "",

        "brand_source": "",

        "category": "",

        "category_source": "",

        "main_category": MAIN_CATEGORY,

        "subcategory": subcategory,

        "page": page_number,

        "source_url": source_url,

        "classification": "Review",

        "status": "Link collected",

        "datetime": now()

    }


# ==========================================================
# 22. DATA STATUS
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
# 23. SAVE DEBUG
# เก็บเฉพาะข้อมูลตรวจสอบที่เกี่ยวกับสินค้า
# ==========================================================

def save_debug(row):

    if row["status"] == "Complete":
        return

    DEBUG_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    existing = list(
        DEBUG_DIR.glob("debug_product_*.json")
    )

    if len(existing) >= MAX_DEBUG_FILES:
        return

    path = DEBUG_DIR / (

        f"debug_product_"

        f"{row['shop_id']}_"

        f"{row['item_id']}_"

        f"{uuid4().hex[:6]}.json"

    )

    debug_data = {

        "name": row["name"],

        "url": row["url"],

        "price": row["price"],

        "price_source": row["price_source"],

        "image_urls": row["image_urls"],

        "image_source": row["image_source"],

        "brand": row["brand"],

        "brand_source": row["brand_source"],

        "category": row["category"],

        "category_source": row["category_source"],

        "status": row["status"]

    }

    try:

        path.write_text(

            json.dumps(
                debug_data,
                ensure_ascii=False,
                indent=2
            ),

            encoding="utf-8"

        )

    except OSError as error:

        print("[DEBUG WARNING]", error)


# ==========================================================
# 24. EXTRACT PRODUCT DETAILS
# ==========================================================

def extract_details(driver, row):

    expected = (

        row["shop_id"],

        row["item_id"]

    )

    def page_ready(browser):

        page = ensure_access(browser)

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

        ensure_access(driver)

    page = ensure_access(driver)

    if product_key(page["url"]) != expected:

        raise StopCollection(
            "หน้าสินค้าไม่ตรงกับ URL"
        )

    soup = BeautifulSoup(

        driver.page_source,

        "html.parser"

    )

    product = read_product_json(soup)

    # Product Name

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

    row["brand"] = brand

    row["category"] = category

    row["brand_source"] = brand_source

    row["category_source"] = category_source

    # Classification

    row["classification"] = classify_product(row)

    row["datetime"] = now()

    update_status(row)

    save_debug(row)

    return row


# ==========================================================
# 25. AUTO SCROLL
# ไม่ตัดสินค้าซ้ำ
# ==========================================================

def collect_page_links(

    driver,

    raw_rows,

    page_number,

    subcategory,

    checkpoint

):

    page = ensure_access(driver)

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

            # ป้องกันการนับ DOM เดิมทุกครั้งที่เลื่อน
            # ไม่ตัดซ้ำด้วย Shop ID + Item ID

            if occurrence > observed_counts[url]:

                row = create_row(

                    item,

                    page["url"],

                    page_number,

                    subcategory

                )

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

                    if (

                        not row["listing_images"]

                        and item.get("listing_images")

                    ):

                        row["listing_images"] = (
                            item["listing_images"].copy()
                        )

                        row["image_urls"] = (
                            item["listing_images"].copy()
                        )

                        row["image_source"] = (
                            "Listing Page"
                        )

                        changed = True

        observed_counts |= current_counts

        if changed:
            checkpoint()

        print(

            f"{subcategory} | "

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

        page = ensure_access(driver)

    return (

        page,

        raw_rows[start_index:],

        False

    )


# ==========================================================
# 26. PROCESS PRODUCT DETAILS
# ==========================================================

def process_products(

    driver,

    page_rows,

    checkpoint,

    save_excel_callback

):

    listing_handle = driver.current_window_handle

    total = len(page_rows)

    for number, row in enumerate(
        page_rows,
        start=1
    ):

        ensure_access(driver)

        print("\n" + "-" * 60)

        print(

            f"กำลังอ่านสินค้า {number}/{total}",

            flush=True

        )

        print(
            "Subcategory:",
            row["subcategory"]
        )

        print(row["url"])

        detail_handle = None

        try:

            driver.switch_to.new_window("tab")

            detail_handle = (
                driver.current_window_handle
            )

            driver.get(row["original_url"])

            ensure_access(driver)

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

                "จำนวนลิงก์รูปภาพ:",

                len(row["image_urls"])

            )

            if row["image_urls"]:

                print(

                    "Main Image URL:",

                    row["image_urls"][0]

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
# 27. AUTO PAGINATION
# ==========================================================

def click_next_page(driver):

    ensure_access(driver)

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

                continue

    return False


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

        if (

            navigation_changed

            and current_links

            and current_links != previous_links

        ):

            return current

        return False

    try:

        return WebDriverWait(

            driver,

            PAGE_TIMEOUT

        ).until(changed)

    except TimeoutException:

        return None


# ==========================================================
# 28. COLLECT CATEGORY
# วนเก็บข้อมูลทุกหน้าของหมวดย่อย
# ==========================================================

def collect_category(

    driver,

    category,

    raw_rows,

    checkpoint,

    save_excel_callback

):

    subcategory = category["name"]

    category_url = category["url"]

    print("\n" + "=" * 60)

    print("กำลังเก็บหมวด:", subcategory)

    print(category_url)

    print("=" * 60)

    before_count = len(raw_rows)

    if driver.current_url != category_url:

        driver.get(category_url)

    ensure_access(driver)

    page_number = 1

    completed_pages = set()

    reason = "จบหมวด"

    while True:

        page = ensure_access(driver)

        # ตรวจสอบหน้าที่กำลังเก็บ

        signature = (

            page["url"],

            page["active_page"]

        )

        if signature in completed_pages:

            reason = "พบหน้าผลการค้นหาเดิมซ้ำ"

            break

        completed_pages.add(signature)

        print(

            f"\n{subcategory} | "

            f"กำลังเก็บหน้า {page_number}",

            flush=True

        )

        page, page_rows, reached_bottom = (

            collect_page_links(

                driver,

                raw_rows,

                page_number,

                subcategory,

                checkpoint

            )

        )

        if not page_rows:

            reason = "ไม่พบลิงก์สินค้า"

            break

        print(

            "จำนวนรายการในหน้านี้:",

            len(page_rows)

        )

        save_excel_callback()

        process_products(

            driver,

            page_rows,

            checkpoint,

            save_excel_callback

        )

        save_excel_callback()

        if not reached_bottom:

            reason = "ถึงขีดจำกัดการเลื่อนหน้า"

            break

        previous = ensure_access(driver)

        if not click_next_page(driver):

            reason = (

                "ถึงหน้าสุดท้ายหรือไม่พบปุ่มหน้าถัดไป"

            )

            break

        next_page = wait_for_next_page(

            driver,

            previous

        )

        if next_page is None:

            reason = "ไม่พบผลการค้นหาหน้าใหม่"

            break

        page_number += 1

    collected = len(raw_rows) - before_count

    print("\n" + "=" * 60)

    print("จบหมวด:", subcategory)

    print("เก็บได้:", collected, "รายการ")

    print("สถานะ:", reason)

    print("ข้อมูลรวม:", len(raw_rows))

    print("=" * 60)

    return collected, reason


# ==========================================================
# 29. JSON CHECKPOINT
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
# 30. SAFE EXCEL TEXT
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
# 31. SAFE SHEET NAME
# Excel จำกัดชื่อ Sheet ไม่เกิน 31 ตัวอักษร
# ==========================================================

def safe_sheet_name(name, workbook):

    name = re.sub(
        r'[:\\/?*\[\]]',
        "_",
        name
    )

    name = name.strip("' ").strip()

    name = name[:31] or "Unknown"

    original = name

    number = 1

    existing = {
        title.casefold()
        for title in workbook.sheetnames
    }

    while name.casefold() in existing:

        suffix = f"_{number}"

        name = (
            original[:31 - len(suffix)]
            + suffix
        )

        number += 1

    return name


# ==========================================================
# 32. WRITE EXCEL SHEET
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

        "Main Category",

        "Subcategory",

        "Page",

        "Original URL",

        "Source Page URL",

        "Price Source",

        "Image Source",

        "Brand Source",

        "Category Source",

        "Classification",

        "Data Status",

        "DateTime"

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
            images[0] if images else ""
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

            row.get("main_category", ""),

            row.get("subcategory", ""),

            row.get("page", ""),

            row.get("original_url", ""),

            row.get("source_url", ""),

            row.get("price_source", ""),

            row.get("image_source", ""),

            row.get("brand_source", ""),

            row.get("category_source", ""),

            row.get("classification", ""),

            row.get("status", ""),

            row.get("datetime", "")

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

                    2, 5, 7, 11, 12, 13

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

        60, 40, 40, 10, 75,

        75, 30, 30, 35, 40,

        25, 55, 25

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
# 33. SAFE SAVE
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

        return False

    except OSError as error:

        print("[SAVE ERROR]", error)

        return False

    finally:

        book.close()


# ==========================================================
# 34. SUMMARY SHEET
# ==========================================================

def write_summary(
    workbook,
    raw_rows,
    category_results,
    reason
):

    summary = workbook.create_sheet("Summary")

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

        row.get("status") == "Complete"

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

    summary.append([

        "อยู่ในหมวดคอมพิวเตอร์",

        sum(

            row.get("classification")
            == "Computer Category"

            for row in raw_rows

        )

    ])

    summary.append([

        "ต้องตรวจสอบเพิ่มเติม",

        sum(

            row.get("classification")
            == "Review"

            for row in raw_rows

        )

    ])

    summary.append([
        "ตัดสินค้าซ้ำ",
        "ไม่ตัด"
    ])

    summary.append([
        "สถานะ",
        reason
    ])

    summary.append([])

    summary.append([

        "หมวดย่อย",

        "จำนวนรายการ",

        "สถานะ"

    ])

    counts = Counter(

        row["subcategory"]

        for row in raw_rows

    )

    for name, count in counts.items():

        summary.append([

            safe_text(name),

            count,

            "รวมรายการซ้ำ"

        ])

    summary.append([])

    summary.append([

        "ผลการทำงานแต่ละหมวด",

        "จำนวน",

        "สถานะ"

    ])

    for item in category_results:

        summary.append([

            safe_text(item["name"]),

            item["count"],

            safe_text(item["status"])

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

    summary.column_dimensions["B"].width = 45

    summary.column_dimensions["C"].width = 65


# ==========================================================
# 35. SAVE RAW / FILTERED
#
# Raw = สินค้าทั้งหมด
# Filtered = แยกตามหมวด + Review
# ไม่มีการตัดสินค้าซ้ำ
# ==========================================================

def save_results(
    raw_rows,
    run_id,
    reason,
    category_results
):

    raw_path = OUTPUT_DIR / (

        f"computers_raw_no_dedup_{run_id}.xlsx"

    )

    filtered_path = OUTPUT_DIR / (

        f"computers_filtered_no_dedup_{run_id}.xlsx"

    )

    # ------------------------------------------------------
    # RAW WORKBOOK
    # ------------------------------------------------------

    raw_book = Workbook()

    raw_sheet = raw_book.active

    raw_sheet.title = "Raw Products"

    write_sheet(
        raw_sheet,
        raw_rows
    )

    write_summary(

        raw_book,

        raw_rows,

        category_results,

        reason

    )

    # ------------------------------------------------------
    # FILTERED WORKBOOK
    # ------------------------------------------------------

    filtered_book = Workbook()

    all_sheet = filtered_book.active

    all_sheet.title = "All Products"

    computer_rows = [

        row

        for row in raw_rows

        if row["classification"]
        == "Computer Category"

    ]

    review_rows = [

        row

        for row in raw_rows

        if row["classification"] == "Review"

    ]

    write_sheet(
        all_sheet,
        computer_rows
    )

    # ------------------------------------------------------
    # แยกหมวดย่อยเป็น Sheet
    # ------------------------------------------------------

    grouped = defaultdict(list)

    for row in computer_rows:

        subcategory = row.get(

            "subcategory",

            "Unknown"

        )

        grouped[subcategory].append(row)

    for subcategory, rows in grouped.items():

        sheet_name = safe_sheet_name(

            subcategory,

            filtered_book

        )

        sheet = filtered_book.create_sheet(
            sheet_name
        )

        write_sheet(sheet, rows)

    # สินค้าที่ต้องตรวจสอบเพิ่มเติม

    review_sheet = filtered_book.create_sheet(
        "Review"
    )

    write_sheet(
        review_sheet,
        review_rows
    )

    write_summary(

        filtered_book,

        raw_rows,

        category_results,

        reason

    )

    # ------------------------------------------------------
    # SAVE FILES
    # ------------------------------------------------------

    raw_saved = safe_save(
        raw_book,
        raw_path
    )

    filtered_saved = safe_save(
        filtered_book,
        filtered_path
    )

    return (

        raw_path,

        filtered_path,

        raw_saved,

        filtered_saved

    )


# ==========================================================
# 36. MAIN PROGRAM
# ==========================================================

def main():

    print("=" * 65)

    print("Shopee Computers & Laptops Collector")

    print("Python + Semi-Automated Selenium")

    print("Auto Category Discovery")

    print("Auto Scroll + Auto Pagination")

    print("All Brands")

    print("NO PRODUCT DEDUPLICATION")

    print("NO IMAGE DOWNLOAD")

    print("=" * 65)

    raw_rows = []

    category_results = []

    driver = None

    reason = "จบการทำงาน"

    checkpoint_path = OUTPUT_DIR / (

        f"computers_checkpoint_{RUN_ID}.json"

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

            "กำลังเก็บข้อมูล",

            category_results

        )

    try:

        # --------------------------------------------------
        # เปิด Chrome
        # --------------------------------------------------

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

        driver.set_script_timeout(25)

        driver.maximize_window()

        driver.get(
            "https://shopee.co.th/"
        )

        # --------------------------------------------------
        # USER LOGIN
        # --------------------------------------------------

        print("\n" + "=" * 65)

        print("1. เข้าสู่ระบบ Shopee ด้วยตนเอง")

        print("2. เปิดหมวดคอมพิวเตอร์และแล็ปท็อป")

        print("3. เปิดหน้าหมวดหลัก ไม่ใช่หน้าสินค้า")

        print("4. รอให้รายการหมวดย่อยแสดงผล")

        print("5. กลับมาที่ Terminal")

        print("=" * 65)

        input(

            "\nพร้อมแล้วกด Enter..."

        )

        permission = input(

            "ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): "

        ).strip().lower()

        if permission != "y":

            reason = "ยกเลิกการทำงาน"

            return

        # --------------------------------------------------
        # MAIN CATEGORY
        # --------------------------------------------------

        page = ensure_access(driver)

        main_url = page["url"]

        main_key = category_key(main_url)

        if not main_key:

            raise StopCollection(

                "ไม่พบ Category ID "
                "กรุณาเปิดหน้าหมวดหลักของ Shopee"

            )

        if len(main_key) != 1:

            raise StopCollection(

                "กรุณาเปิดหมวดหลัก "
                "ไม่ใช่หมวดย่อย"

            )

        print("\nMain Category:", MAIN_CATEGORY)

        print("Category URL:", main_url)

        print("Category ID:", ".".join(main_key))

        # --------------------------------------------------
        # ตรวจสอบหมวดหลักที่ผู้ใช้เลือก
        # --------------------------------------------------

        confirmation = input(

            "หน้านี้คือหมวดคอมพิวเตอร์และแล็ปท็อปใช่หรือไม่ (y/n): "

        ).strip().lower()

        if confirmation != "y":

            reason = "เลือกหมวดหลักไม่ถูกต้อง"

            return

        # --------------------------------------------------
        # DISCOVER SUBCATEGORIES
        # --------------------------------------------------

        categories = discover_subcategories(

            driver,

            main_key

        )

        if not categories:

            print(

                "\nไม่พบลิงก์หมวดย่อยใน DOM"

            )

            print(

                "สามารถเก็บจากหน้าหมวดหลักได้ "
                "แต่ไม่รับประกันว่าจะครอบคลุมทุกหมวดย่อย"

            )

            categories = [{

                "name": "หมวดหลัก",

                "url": main_url,

                "key": main_key

            }]

        print("\n" + "=" * 65)

        print("หมวดที่ตรวจพบ")

        print("=" * 65)

        for index, category in enumerate(

            categories,

            start=1

        ):

            print(

                f"{index}. {category['name']}"

            )

            print(

                f"   URL: {category['url']}"

            )

        print(

            "\nจำนวนหมวดที่พบ:",

            len(categories)

        )

        command = input(

            "Enter = เริ่มเก็บทุกหมวดที่แสดง | q = ยกเลิก: "

        ).strip().lower()

        if command == "q":

            reason = "ผู้ใช้ยกเลิก"

            return

        # --------------------------------------------------
        # CATEGORY QUEUE
        #
        # ตรวจหมวดย่อยเพิ่มเติมจากแต่ละหน้าหมวด
        # ไม่เพิ่มหมวดเดิมซ้ำในคิว
        # ไม่เกี่ยวข้องกับการตัดสินค้าซ้ำ
        # --------------------------------------------------

        queue = categories.copy()

        queued_keys = {

            category["key"]

            for category in queue

        }

        index = 0

        while index < len(queue):

            category = queue[index]

            print("\n" + "=" * 65)

            print(

                f"หมวดที่ {index + 1}/{len(queue)}"

            )

            print(

                category["name"]

            )

            print("=" * 65)

            # เปิดหมวดที่อยู่ในคิว

            driver.get(category["url"])

            ensure_access(driver)

            # ค้นหาหมวดย่อยระดับถัดไป

            discovered = discover_subcategories(

                driver,

                main_key

            )

            for child in discovered:

                child_key = child["key"]

                current_key = category["key"]

                # รับเฉพาะหมวดลูกของหมวดปัจจุบัน

                if (

                    child_key[:len(current_key)]
                    != current_key

                ):

                    continue

                if len(child_key) <= len(current_key):
                    continue

                if child_key in queued_keys:
                    continue

                queue.append(child)

                queued_keys.add(child_key)

                print(

                    "พบหมวดย่อยเพิ่มเติม:",

                    child["name"]

                )

            # ------------------------------------------------
            # เริ่มเก็บสินค้าของหมวดปัจจุบัน
            # ------------------------------------------------

            before_count = len(raw_rows)

            try:

                count, category_status = collect_category(

                    driver,

                    category,

                    raw_rows,

                    checkpoint,

                    save_excel_callback

                )

                category_results.append({

                    "name": category["name"],

                    "count": count,

                    "status": category_status

                })

            except StopCollection as error:

                category_results.append({

                    "name": category["name"],

                    "count": len(raw_rows) - before_count,

                    "status": str(error)

                })

                raise

            save_excel_callback()

            index += 1

        reason = "ประมวลผลครบทุกหมวดที่ตรวจพบ"

    # ------------------------------------------------------
    # ERROR HANDLING
    # ------------------------------------------------------

    except StopCollection as error:

        reason = str(error)

        print(

            "\nหยุดการเก็บข้อมูล:",

            reason

        )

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

    # ------------------------------------------------------
    # FINAL SAVE
    # ------------------------------------------------------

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

                reason,

                category_results

            )

            print("\n" + "=" * 65)

            print("ผลการเก็บข้อมูล")

            print("=" * 65)

            print(

                "สินค้าทั้งหมด:",

                len(raw_rows)

            )

            print(

                "จำนวนหมวดที่ประมวลผล:",

                len(category_results)

            )

            for label, field in (

                ("มีชื่อสินค้า", "name"),

                ("มีลิงก์สินค้า", "url"),

                ("มีราคา", "price"),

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

                "ข้อมูลครบทุกช่อง:",

                sum(

                    row["status"] == "Complete"

                    for row in raw_rows

                )

            )

            print("\nจำนวนสินค้าแยกตามหมวด")

            counts = Counter(

                row["subcategory"]

                for row in raw_rows

            )

            for name, count in counts.items():

                print(f"{name}: {count}")

            print("\nสถานะ:", reason)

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
# 37. RUN PROGRAM
# ==========================================================

if __name__ == "__main__":

    main()
