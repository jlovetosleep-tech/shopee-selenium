
# ==========================================================
# MAIN5.PY V2
# SHOPEE MOBILE & TABLET PRODUCT COLLECTOR
#
# Python + Semi-Automated Selenium
#
# - All Brands
# - Auto Category Discovery
# - Auto Scroll
# - Auto Pagination
# - Auto Save
# - Checkpoint JSON
# - Improved Product Card Detection
# - Improved Brand Extraction
# - Improved Image URL Extraction
# - Pagination / Product / Image Debug
# - Manual CAPTCHA Pause & Resume
#
# NO PRODUCT QUOTA
# NO GLOBAL PRODUCT DEDUPLICATION
# NO IMAGE DOWNLOAD
# NEW FILE EVERY RUN
# ==========================================================

import re
import json
import traceback
import unicodedata

from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from time import sleep, monotonic
from urllib.parse import (
    urlsplit,
    urljoin,
    unquote,
    parse_qs
)
from uuid import uuid4

from bs4 import BeautifulSoup

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.common.by import By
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

OUTPUT_DIR.mkdir(
    parents=True,
    exist_ok=True
)

RUN_ID = (
    datetime.now().strftime("%Y%m%d_%H%M%S")
    + "_"
    + uuid4().hex[:6]
)

DEBUG_DIR = OUTPUT_DIR / "debug" / RUN_ID

MAIN_CATEGORY = "มือถือและแท็บเล็ต"

MAIN_CATEGORY_ID = "11044951"

MAIN_CATEGORY_URL = (
    "https://shopee.co.th/"
    "มือถือ-และ-แท็บเล็ต-cat.11044951"
)

PAGE_TIMEOUT = 40

DETAIL_TIMEOUT = 40

DETAIL_PAUSE = 2

SCROLL_PAUSE = 2

BOTTOM_CHECKS = 5

MAX_SCROLLS_PER_PAGE = 300

SAVE_EVERY = 10

MAX_DEBUG_PER_TYPE = 30

PAUSE_SAVE_CALLBACK = None

SHOPEE_HOSTS = {
    "shopee.co.th",
    "www.shopee.co.th"
}

BLOCK_MESSAGES = (
    "access blocked",
    "access denied",
    "too many requests",
    "การเข้าถึงถูกจำกัด",
    "ขออภัย คุณไม่สามารถเข้าถึง",
    "ถูกจำกัดการเข้าถึง"
)

CAPTCHA_MESSAGES = (
    "verify you are human",
    "verify that you are human",
    "ยืนยันว่าคุณไม่ใช่หุ่นยนต์",
    "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ"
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

NEXT_SELECTORS = (
    ".shopee-page-controller .shopee-icon-button--right",
    ".shopee-mini-page-controller__next-btn",
    'button[aria-label="Next page" i]',
    'button[aria-label="หน้าถัดไป"]',
    'a[rel="next"]',
    '[class*="pagination"] button[aria-label*="next" i]',
    '[class*="pagination"] button[class*="next"]'
)

IMAGE_SELECTORS = (
    '[itemprop="image"]',
    '[class*="product-image"]',
    '[class*="product-gallery"]',
    '[class*="product-carousel"]',
    '[data-testid="product-image"]',
    '[data-testid*="gallery"]',
    '[class*="product-briefing"]'
)

PRICE_SELECTORS = (
    '[itemprop="price"]',
    '[data-testid="product-price"]',
    '[class*="product-price"]',
    '[class*="current-price"]',
    '[class*="sale-price"]',
    '[class*="price-main"]'
)

PRICE_PATTERN = re.compile(
    r"฿\s*[\d,]+(?:\.\d+)?"
    r"(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?"
)


# ==========================================================
# 2. BRAND DATABASE
# ==========================================================

BRAND_ALIASES = {

    "Apple": [
        "Apple", "iPhone", "iPad",
        "แอปเปิล", "แอปเปิ้ล",
        "ไอโฟน", "ไอแพด"
    ],

    "Samsung": [
        "Samsung", "Galaxy", "ซัมซุง"
    ],

    "Xiaomi": ["Xiaomi", "เสี่ยวหมี่"],

    "Redmi": ["Redmi"],

    "POCO": ["POCO"],

    "OPPO": ["OPPO"],

    "vivo": ["vivo"],

    "realme": [
        "realme", "Real Me", "เรียลมี"
    ],

    "HONOR": ["HONOR"],

    "Huawei": [
        "Huawei", "หัวเว่ย", "หัวเหว่ย"
    ],

    "OnePlus": ["OnePlus", "One Plus"],

    "Motorola": ["Motorola"],

    "Nokia": ["Nokia"],

    "Nothing": ["Nothing Phone", "Nothing"],

    "CMF": ["CMF"],

    "Infinix": ["Infinix"],

    "TECNO": ["TECNO"],

    "itel": ["itel"],

    "Google": ["Google Pixel"],

    "ASUS": ["ASUS", "ROG Phone", "Zenfone"],

    "Lenovo": ["Lenovo"],

    "TCL": ["TCL"],

    "ZTE": ["ZTE"],

    "nubia": ["nubia", "REDMAGIC"],

    "Blackview": ["Blackview"],

    "DOOGEE": ["DOOGEE"],

    "Ulefone": ["Ulefone"],

    "Oukitel": ["Oukitel"],

    "UMIDIGI": ["UMIDIGI"],

    "AGM": ["AGM"],

    "Teclast": ["Teclast"],

    "Alldocube": ["Alldocube"],

    "CHUWI": ["CHUWI"],

    "Microsoft": ["Microsoft", "Surface"],

    "Sony": ["Sony", "Xperia", "โซนี่"],

    "LG": ["LG"],

    "Sharp": ["Sharp"],

    "HTC": ["HTC"],

    "Meizu": ["Meizu"],

    "SISK": ["SISK"],

    "Digma": ["Digma"],

    "Oscal": ["Oscal"],

    "BMAX": ["BMAX"],

    "Anker": ["Anker"],

    "UGREEN": ["UGREEN"],

    "Baseus": ["Baseus"],

    "Belkin": ["Belkin"],

    "Aukey": ["Aukey"],

    "Essager": ["Essager"],

    "Hoco": ["Hoco"],

    "Remax": ["Remax"],

    "Orico": ["Orico"],

    "Vention": ["Vention"],

    "McDodo": ["McDodo"],

    "Joyroom": ["Joyroom"],

    "MOMAX": ["MOMAX"],

    "Eloop": ["Eloop"],

    "ZMI": ["ZMI"],

    "Yoobao": ["Yoobao"],

    "Spigen": ["Spigen"],

    "ESR": ["ESR"],

    "Ringke": ["Ringke"],

    "Nillkin": ["Nillkin"],

    "UAG": ["UAG"],

    "GOOJODOQ": ["GOOJODOQ"],

    "Focus": ["Focus"],

    "Hi-Shield": ["Hi-Shield", "Hishield"],

    "RhinoShield": ["RhinoShield"],

    "OtterBox": ["OtterBox"],

    "CASETiFY": ["CASETiFY"],

    "SanDisk": ["SanDisk"],

    "Kingston": ["Kingston"],

    "JBL": ["JBL"],

    "Bose": ["Bose"],

    "Soundcore": ["Soundcore"],

    "QCY": ["QCY"],

    "Edifier": ["Edifier"],

    "Garmin": ["Garmin"],

    "Amazfit": ["Amazfit"]

}


class StopCollection(Exception):
    pass


# ==========================================================
# 3. GENERAL FUNCTIONS
# ==========================================================

def now():

    return datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )


def clean_text(value):

    if value is None:
        return ""

    if isinstance(value, dict):

        return clean_text(
            value.get("name")
        )

    if isinstance(value, list):

        return " > ".join(
            text
            for item in value
            if (text := clean_text(item))
        )

    text = unicodedata.normalize(
        "NFKC",
        str(value)
    )

    text = re.sub(
        r"[\u200b\u200c\u200d\ufeff]",
        "",
        text
    )

    return text.strip()


def unique_values(values):

    return list(
        dict.fromkeys(values)
    )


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
# 4. PRODUCT AND CATEGORY URL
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


def url_page_number(url):

    query = parse_qs(
        urlsplit(url).query
    )

    for key in ("page", "pageNumber"):

        if key in query:

            return query[key][0]

    return ""


# ==========================================================
# 5. DEBUG SYSTEM
# ==========================================================

def save_debug(kind, data):

    try:

        DEBUG_DIR.mkdir(
            parents=True,
            exist_ok=True
        )

        existing = list(
            DEBUG_DIR.glob(f"{kind}_*.json")
        )

        if len(existing) >= MAX_DEBUG_PER_TYPE:
            return

        path = DEBUG_DIR / (
            f"{kind}_"
            f"{datetime.now().strftime('%H%M%S')}_"
            f"{uuid4().hex[:6]}.json"
        )

        data["datetime"] = now()

        path.write_text(
            json.dumps(
                data,
                ensure_ascii=False,
                indent=2,
                default=str
            ),
            encoding="utf-8"
        )

        print("[DEBUG]", path.name)

    except OSError as error:

        print("[DEBUG ERROR]", error)


# ==========================================================
# 6. ACCESS STATE
# ==========================================================

def access_state(driver):

    page = driver.execute_script(r"""

        const text = (
            document.body?.innerText || ''
        ).toLowerCase();

        const captcha = Array.from(

            document.querySelectorAll(

                'iframe[src*="captcha"],' +
                'iframe[src*="hcaptcha"],' +
                'iframe[src*="challenge"]'

            )

        ).some(

            e => e.getClientRects().length > 0

        );

        return {

            url: location.href,

            title: document.title.toLowerCase(),

            text: text.slice(0, 15000),

            captcha: captcha

        };

    """)

    parsed = urlsplit(page["url"])

    path = parsed.path.lower()

    routes = set(path.split("/"))

    text = (
        page["title"] + "\n" + page["text"]
    ).casefold()

    if parsed.hostname not in SHOPEE_HOSTS:

        return "INVALID", page

    if (
        "/verify/traffic/error" in path

        or any(
            message in text
            for message in BLOCK_MESSAGES
        )
    ):

        return "BLOCKED", page

    if (
        "captcha" in routes

        or page["captcha"]

        or "captcha" in page["title"]

        or any(
            message in text
            for message in CAPTCHA_MESSAGES
        )
    ):

        return "CAPTCHA", page

    if routes.intersection({
        "verify",
        "challenge",
        "verification"
    }):

        return "RESTRICTED", page

    if "login" in routes:

        return "LOGIN", page

    return "NORMAL", page


# ==========================================================
# 7. MANUAL CAPTCHA PAUSE & RESUME
# ==========================================================

def ensure_access(driver, expected_url=None):

    state, page = access_state(driver)

    if state == "CAPTCHA":

        print("\n" + "=" * 65)

        print("[WARNING] พบ CAPTCHA")

        print("[PAUSE] หยุดเก็บข้อมูลชั่วคราว")

        if callable(PAUSE_SAVE_CALLBACK):

            PAUSE_SAVE_CALLBACK()

        print("=" * 65)

        print("กรุณายืนยันตัวตนบน Chrome ด้วยตนเอง")

        print("ไม่ต้องปิด Chrome หรือ Terminal")

        command = input(
            "Enter = ตรวจสอบสถานะ | "
            "q = บันทึกและจบโปรแกรม: "
        ).strip().lower()

        if command != "":

            raise StopCollection(
                "ผู้ใช้เลือกจบโปรแกรม"
            )

        # ตรวจสอบ DOM ปัจจุบัน
        # ไม่ Refresh และไม่ส่งคำขอซ้ำอัตโนมัติ

        state, page = access_state(driver)

        if state != "NORMAL":

            raise StopCollection(
                f"เว็บไซต์ยังไม่อนุญาต: {state}"
            )

        if not expected_url:

            raise StopCollection(
                "ไม่สามารถยืนยันหน้าเดิมได้"
            )

        expected_product = product_key(
            expected_url
        )

        if expected_product:

            if product_key(page["url"]) != expected_product:

                raise StopCollection(
                    "หน้าสินค้าเปลี่ยนหลังยืนยันตัวตน"
                )

        elif page["url"] != expected_url:

            raise StopCollection(
                "หน้าหมวดหรือเลขหน้าเปลี่ยนหลังยืนยันตัวตน"
            )

        print("[RESUME] กลับมาหน้าเดิมแล้ว")

        print("ดำเนินการเก็บข้อมูลต่อ")

    if state != "NORMAL":

        messages = {

            "BLOCKED":
                "พบ Access Blocked",

            "RESTRICTED":
                "พบข้อจำกัดการเข้าถึง",

            "LOGIN":
                "พบหน้าเข้าสู่ระบบ",

            "INVALID":
                "หน้าเว็บออกจาก Shopee"

        }

        save_debug(
            "access",
            {
                "state": state,
                "url": page["url"],
                "title": page["title"]
            }
        )

        raise StopCollection(
            messages.get(state, state)
        )

    if expected_url:

        expected_product = product_key(
            expected_url
        )

        expected_category = category_key(
            expected_url
        )

        if expected_product:

            if product_key(page["url"]) != expected_product:

                raise StopCollection(
                    "หน้าสินค้าไม่ตรงกับ URL"
                )

        elif expected_category:

            if category_key(page["url"]) != expected_category:

                raise StopCollection(
                    "หน้าหมวดไม่ตรงกับ URL"
                )

    return page


# ==========================================================
# 8. BRAND NORMALIZATION
# ==========================================================

def normalize_brand(brand):

    brand = clean_text(brand)

    normalized = brand.casefold()

    if normalized in {
        "",
        "n/a",
        "none",
        "unknown",
        "-"
    }:

        return ""

    if normalized in {
        "no brand",
        "no brand(ไม่มีแบรนด์)",
        "ไม่มีแบรนด์",
        "ไม่มียี่ห้อ"
    }:

        return "No Brand"

    # ตัดคำแปลในวงเล็บเพื่อเทียบชื่อแบรนด์

    base_name = re.split(
        r"\(",
        normalized,
        maxsplit=1
    )[0].strip()

    for standard, aliases in BRAND_ALIASES.items():

        for alias in [standard] + aliases:

            alias = clean_text(alias).casefold()

            if base_name == alias:

                return standard

    return brand


# ==========================================================
# 9. IMPROVED BRAND INFERENCE
# ==========================================================

def infer_brand(product_name, category):

    name = clean_text(product_name)

    category = clean_text(category)

    if not name:

        return "", "Missing"

    parts = re.split(
        r"\s*[>›»]\s*",
        category
    )

    leaf = parts[-1] if parts else ""

    # ตัดข้อความส่วนของของแถม
    # และอุปกรณ์ที่รองรับออกจากการอนุมาน

    primary_name = re.split(

        r"แถมฟรี|ของแถม|พร้อมของแถม|"
        r"ฟรีคีย์บอร์ด|ฟรีเคส|"
        r"\bfree keyboard\b|"
        r"\bfree case\b|"
        r"ใช้กับ|เข้ากันได้กับ|"
        r"\bcompatible with\b",

        name,

        maxsplit=1,

        flags=re.IGNORECASE

    )[0]

    category_brand = normalize_brand(leaf)

    matches = set()

    for brand, aliases in BRAND_ALIASES.items():

        for alias in aliases:

            pattern = (

                r"(?<![A-Za-z0-9])"

                + re.escape(alias)

                + r"(?![A-Za-z0-9])"

            )

            if re.search(
                pattern,
                primary_name,
                re.IGNORECASE
            ):

                matches.add(brand)

    # กรณีระบุ Xiaomi Redmi หรือ Xiaomi POCO

    if matches == {"Xiaomi", "Redmi"}:

        matches = {"Redmi"}

    elif matches == {"Xiaomi", "POCO"}:

        matches = {"POCO"}

    # ใช้หมวดและลักษณะชื่อสินค้า
    # แทนการตรวจคำว่าแบตเตอรี่ทุกตำแหน่ง

    accessory_category = bool(

        re.search(

            r"เคส|ฟิล์ม|สายชาร์จ|หัวชาร์จ|"
            r"อะไหล่|อุปกรณ์เสริม|"
            r"\baccessories\b|\bcharger\b|"
            r"\bcase\b|\bbattery\b",

            category,

            re.IGNORECASE

        )

    )

    accessory_name = bool(

        re.search(

            r"^\s*(?:เคส|ฟิล์ม|สายชาร์จ|"
            r"หัวชาร์จ|แบตเตอรี่สำหรับ|"
            r"อะไหล่|case\b|charger\b)",

            primary_name,

            re.IGNORECASE

        )

    )

    if accessory_category or accessory_name:

        # ไม่อนุมานแบรนด์โทรศัพท์
        # จากชื่ออุปกรณ์ที่ใช้ร่วมกัน

        matches -= {

            "Apple", "Samsung", "Xiaomi",
            "Redmi", "POCO", "OPPO", "vivo",
            "Huawei", "realme", "HONOR",
            "Sony", "OnePlus", "Google",
            "Motorola", "Nokia", "Infinix",
            "TECNO", "ASUS", "Lenovo"

        }

    if category_brand in BRAND_ALIASES:

        if not matches or category_brand in matches:

            return (
                category_brand,
                "Category (inferred)"
            )

    if len(matches) == 1:

        return (
            next(iter(matches)),
            "Product Name (inferred)"
        )

    if len(matches) > 1:

        return "", "Multiple brands - Review"

    return "", "Missing"


# ==========================================================
# 10. IMAGE URL VALIDATION
# ==========================================================

def allowed_image_url(url):

    try:

        parsed = urlsplit(url)

        host = (
            parsed.hostname or ""
        ).lower()

        path = parsed.path.lower()

        if parsed.scheme not in {"http", "https"}:

            return False

        domains = (

            "susercontent.com",

            "shopeemobile.com",

            "shopee.co.th"

        )

        allowed_host = any(

            host == domain

            or host.endswith("." + domain)

            for domain in domains

        )

        if not allowed_host:

            return False

        excluded = (

            "placeholder",

            "favicon",

            "sprite",

            "loading",

            "shop-logo",

            "payment-logo",

            "avatar",

            "icon-"

        )

        if any(
            word in path
            for word in excluded
        ):

            return False

        if path.endswith(".svg"):

            return False

        if not path.strip("/"):

            return False

        return bool(

            "/file/" in path

            or "/image/" in path

            or "/images/" in path

            or "/img/" in path

            or "img." in host

            or re.search(

                r"\.(jpg|jpeg|png|webp|avif|gif)$",

                path,

                re.IGNORECASE

            )

        )

    except (ValueError, TypeError):

        return False


def flatten_images(values):

    result = []

    if isinstance(values, str):

        if values.strip():

            result.append(
                values.strip()
            )

    elif isinstance(values, (list, tuple, set)):

        for item in values:

            result.extend(
                flatten_images(item)
            )

    elif isinstance(values, dict):

        for field in (

            "url",

            "contentUrl",

            "thumbnailUrl",

            "src",

            "@id"

        ):

            result.extend(
                flatten_images(
                    values.get(field)
                )
            )

    return result


def normalize_images(values, page_url):

    result = []

    for value in flatten_images(values):

        if value.startswith((
            "data:",
            "blob:",
            "javascript:"
        )):

            continue

        url = urljoin(
            page_url,
            value
        )

        if allowed_image_url(url):

            if url not in result:

                result.append(url)

    return result


# ==========================================================
# 11. JAVASCRIPT IMAGE EXTRACTION
# ==========================================================

IMAGE_JS = r"""

function getImages(root) {

    const result = new Set();

    if (!root) return [];

    function add(value) {

        if (!value) return;

        try {

            const url = new URL(
                String(value).trim(),
                location.href
            );

            if (

                url.protocol === 'http:' ||

                url.protocol === 'https:'

            ) {

                result.add(url.href);

            }

        } catch {}

    }

    function addSrcset(value) {

        if (!value) return;

        for (const part of value.split(',')) {

            add(
                part.trim().split(/\s+/)[0]
            );

        }

    }

    const elements = [

        root,

        ...root.querySelectorAll(
            'img, picture, source, div, span, a'
        )

    ];

    for (const e of elements) {

        if (

            e.matches('img') &&

            e.naturalWidth > 0 &&

            e.naturalWidth < 40

        ) continue;

        add(e.currentSrc);

        for (const attr of [

            'src',

            'data-src',

            'data-original',

            'data-lazy-src',

            'data-image',

            'data-image-url',

            'data-original-src',

            'data-lazy',

            'data-img'

        ]) {

            add(
                e.getAttribute(attr)
            );

        }

        for (const attr of [

            'srcset',

            'data-srcset',

            'data-lazy-srcset'

        ]) {

            addSrcset(
                e.getAttribute(attr)
            );

        }

        if (
            e.getAttribute('itemprop') === 'image'
        ) {

            add(e.getAttribute('content'));

            add(e.getAttribute('href'));

        }

        const background =

            getComputedStyle(e).backgroundImage;

        for (const match of background.matchAll(

            /url\(["']?(.*?)["']?\)/g

        )) {

            add(match[1]);

        }

    }

    return Array.from(result);

}

"""


# ==========================================================
# 12. JAVASCRIPT PRICE EXTRACTION
# ==========================================================

PRICE_JS = r"""

function getPrices(root) {

    const result = new Set();

    for (const e of [

        root,

        ...root.querySelectorAll('div, span')

    ]) {

        if (!e.getClientRects().length) continue;

        let crossed = false;

        for (

            let p = e;

            p && root.contains(p);

            p = p.parentElement

        ) {

            if (

                p.matches('del, s')

                ||

                getComputedStyle(p)

                    .textDecorationLine

                    .includes('line-through')

            ) {

                crossed = true;

                break;

            }

            if (p === root) break;

        }

        if (crossed) continue;

        const text = (

            e.innerText || ''

        ).trim();

        if (

            /^฿\s*[\d,]+(?:\.\d+)?(?:\s*[-–]\s*฿?\s*[\d,]+(?:\.\d+)?)?$/.test(text)

        ) {

            result.add(
                text.replace(/\s+/g, ' ')
            );

        }

    }

    return Array.from(result);

}

"""


# ==========================================================
# 13. IMPROVED PRODUCT CARD DETECTION
# ==========================================================

CARD_JS = r"""

function productID(url) {

    try {

        const u = new URL(
            url,
            location.href
        );

        if (

            u.hostname !== 'shopee.co.th'

            &&

            u.hostname !== 'www.shopee.co.th'

        ) return '';

        const path = decodeURIComponent(
            u.pathname
        ).replace(/\/$/, '');

        const match =

            path.match(
                /\/product\/(\d+)\/(\d+)$/
            )

            ||

            path.match(
                /-i\.(\d+)\.(\d+)$/
            );

        return match

            ? match[1] + ':' + match[2]

            : '';

    } catch {

        return '';

    }

}


function linksIn(root) {

    const result = [];

    if (
        root.matches('a[href]')
        && productID(root.href)
    ) {

        result.push(root);

    }

    for (const a of root.querySelectorAll('a[href]')) {

        if (productID(a.href)) {

            result.push(a);

        }

    }

    return result;

}


function findCard(anchor, id) {

    const selectors = [

        '.shopee-search-item-result__item',

        '[data-sqe="item"]',

        '[data-testid="product-card"]',

        '[class*="product-card"]',

        'li[class*="item"]'

    ].join(',');

    const known = anchor.closest(selectors);

    if (known) {

        const ids = new Set(

            linksIn(known).map(

                a => productID(a.href)

            )

        );

        if (
            ids.size === 1
            && ids.has(id)
        ) {

            return known;

        }

    }

    let candidate = anchor;

    // รวม Anchor รูปภาพและข้อความสินค้า
    // ภายใน Container ของสินค้าเดียวกัน

    for (let depth = 0; depth < 8; depth++) {

        const parent = candidate.parentElement;

        if (!parent) break;

        if (

            parent.matches(
                'body, html, main, section, ul, ol'
            )

        ) break;

        const links = linksIn(parent);

        const ids = new Set(

            links.map(
                a => productID(a.href)
            )

        );

        if (

            ids.size !== 1

            || !ids.has(id)

        ) break;

        // ไม่รวม Container ที่มีการ์ดชัดเจนหลายใบ

        if (

            parent.querySelectorAll(selectors).length > 1

        ) break;

        candidate = parent;

    }

    return candidate;

}

"""


def read_page(driver, expected_url):

    ensure_access(
        driver,
        expected_url
    )

    script = (
        IMAGE_JS
        + PRICE_JS
        + CARD_JS
        + r"""

        const anchors = Array.from(

            document.querySelectorAll('a[href]')

        ).filter(

            a =>

                a.getClientRects().length > 0

                && productID(a.href)

        );

        const cardMap = new Map();

        for (const anchor of anchors) {

            const id = productID(anchor.href);

            const card = findCard(anchor, id);

            if (!cardMap.has(card)) {

                cardMap.set(card, {

                    id: id,

                    url: anchor.href

                });

            }

        }

        const occurrences = new Map();

        const rows = [];

        for (const [card, item] of cardMap) {

            const count =

                (occurrences.get(item.id) || 0) + 1;

            occurrences.set(item.id, count);

            const titles = [];

            for (const link of linksIn(card)) {

                const title = (

                    link.getAttribute('title') || ''

                ).trim();

                if (title) titles.push(title);

            }

            for (const e of card.querySelectorAll(

                '[title], img[alt], h2, h3, h4'

            )) {

                const title = (

                    e.getAttribute('title')

                    || e.getAttribute('alt')

                    || e.innerText

                    || ''

                ).trim();

                if (title) titles.push(title);

            }

            const lines = (

                card.innerText || ''

            ).split('\n').map(

                x => x.trim()

            ).filter(

                x =>

                    x.length >= 8

                    && !x.startsWith('฿')

                    && !/^[\d,.]+$/.test(x)

            );

            const title =

                titles.sort(

                    (a,b) => b.length - a.length

                )[0]

                ||

                lines.sort(

                    (a,b) => b.length - a.length

                )[0]

                ||

                '';

            const prices = getPrices(card);

            rows.push({

                url: item.url,

                card_id: item.id + ':' + count,

                title: title,

                price: prices.length === 1

                    ? prices[0]

                    : '',

                images: getImages(card)

            });

        }

        const active = document.querySelector(

            '.shopee-page-controller [aria-current="page"],' +

            '.shopee-page-controller .shopee-button-solid--primary,' +

            '.shopee-mini-page-controller__current,' +

            '[class*="pagination"] [aria-current="page"]'

        );

        const root =

            document.scrollingElement

            || document.documentElement;

        return {

            url: location.href,

            active_page:
                active?.textContent.trim() || '',

            anchor_count: anchors.length,

            card_count: rows.length,

            at_bottom:

                root.scrollTop + root.clientHeight

                >= root.scrollHeight - 8,

            product_links: rows

        };

    """
    )

    page = driver.execute_script(script)

    result = []

    for item in page["product_links"]:

        key = product_key(item["url"])

        if not key:
            continue

        result.append({

            "url": item["url"],

            "card_id": item["card_id"],

            "shop_id": key[0],

            "item_id": key[1],

            "listing_title": item["title"],

            "listing_price": item["price"],

            "listing_images": normalize_images(

                item["images"],

                page["url"]

            ),

            "raw_listing_images": item["images"]

        })

    page["product_links"] = result

    return page


# ==========================================================
# 14. AUTO CATEGORY DISCOVERY
# ==========================================================

def discover_subcategories(
    driver,
    parent_key,
    expected_url
):

    ensure_access(
        driver,
        expected_url
    )

    links = driver.execute_script(r"""

        return Array.from(

            document.querySelectorAll('a[href]')

        ).filter(

            a => a.getClientRects().length > 0

        ).map(a => ({

            url: a.href,

            name:

                (a.innerText || '').trim()

                || a.getAttribute('title')

                || a.querySelector('img')?.alt

                || ''

        }));

    """)

    categories = {}

    for item in links:

        key = category_key(
            item["url"]
        )

        if not key:
            continue

        if key[0] != MAIN_CATEGORY_ID:
            continue

        if key[:len(parent_key)] != parent_key:
            continue

        if len(key) <= len(parent_key):
            continue

        name = clean_text(
            item["name"]
        )

        name = " ".join(name.split())

        if not name or len(name) > 120:
            continue

        if key not in categories:

            categories[key] = {

                "name": name,

                "url": item["url"],

                "key": key

            }

    return list(
        categories.values()
    )


# ==========================================================
# 15. JSON-LD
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

            found = find_json_type(
                value,
                target_type
            )

            if found:
                return found

    elif isinstance(data, list):

        for value in data:

            found = find_json_type(
                value,
                target_type
            )

            if found:
                return found

    return {}


def read_json_ld(soup):

    result = []

    for script in soup.find_all(

        "script",

        type="application/ld+json"

    ):

        try:

            result.append(

                json.loads(

                    script.string

                    or script.get_text()

                )

            )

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
# 16. META TAG / ITEMPROP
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

    return (

        clean_text(
            element.get("content")
        )

        if element else ""

    )


def get_itemprop(soup, name):

    element = soup.select_one(

        f'[itemprop="{name}"]'

    )

    if not element:

        return ""

    return clean_text(

        element.get("content")

        or element.get_text(
            " ",
            strip=True
        )

    )


# ==========================================================
# 17. PRODUCT NAME
# ==========================================================

def valid_product_name(name):

    name = clean_text(name)

    if len(name) < 3:
        return False

    invalid = (

        "shopee thailand",

        "ซื้อขายผ่านมือถือ",

        "access blocked",

        "access denied",

        "page not found",

        "ไม่พบหน้าที่คุณต้องการ",

        "เข้าสู่ระบบ shopee",

        "สินค้าหมด",

        "สินค้าที่คล้ายกัน"

    )

    if any(
        word in name.casefold()
        for word in invalid
    ):

        return False

    if name.casefold() in {

        "shopee",

        "รายละเอียดสินค้า",

        "product description",

        "มือถือและแท็บเล็ต"

    }:

        return False

    return True


def read_name(product, soup):

    candidates = [

        clean_text(
            product.get("name")
        )

    ]

    heading = soup.find("h1")

    if heading:

        candidates.append(

            heading.get_text(
                " ",
                strip=True
            )

        )

    candidates.append(
        get_itemprop(soup, "name")
    )

    candidates.append(
        get_meta(soup, "og:title")
    )

    for name in candidates:

        if valid_product_name(name):

            return clean_text(name)

    return ""


# ==========================================================
# 18. STRUCTURED PRICE
# ==========================================================

def structured_price(product):

    offers = product.get("offers") or {}

    if isinstance(offers, dict):

        currency = clean_text(
            offers.get("priceCurrency")
        )

        if currency and currency.upper() != "THB":

            return ""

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

            if not isinstance(offer, dict):
                continue

            currency = clean_text(
                offer.get("priceCurrency")
            )

            if currency and currency.upper() != "THB":

                continue

            price = offer.get("price")

            if price is not None:

                prices.append(str(price))

        if prices:

            return " / ".join(
                unique_values(prices)
            )

    return ""


# ==========================================================
# 19. READ PRICE
# ==========================================================

def read_price(driver, product, soup, row):

    price = structured_price(product)

    if price:

        return price, "Product JSON-LD"

    price = get_meta(
        soup,
        "product:price:amount"
    )

    currency = get_meta(
        soup,
        "product:price:currency"
    )

    if price and (

        not currency

        or currency.upper() == "THB"

    ):

        return price, "Product Meta"

    for selector in PRICE_SELECTORS:

        candidates = []

        for element in soup.select(selector):

            if element.name in {"del", "s"}:

                continue

            if element.find_parent(["del", "s"]):

                continue

            value = clean_text(

                element.get("content")

                or element.get_text(
                    " ",
                    strip=True
                )

            )

            if PRICE_PATTERN.fullmatch(value):

                candidates.append(value)

            elif re.fullmatch(

                r"[\d,]+(?:\.\d+)?",

                value

            ):

                candidates.append(value)

        candidates = unique_values(
            candidates
        )

        if len(candidates) == 1:

            return candidates[0], "Product HTML"

    prices = driver.execute_script(

        PRICE_JS + r"""

        const h = document.querySelector('h1');

        if (!h) return [];

        let root = h.parentElement;

        for (

            let level = 0;

            level < 5 && root;

            level++

        ) {

            if (

                root.matches('body, html')

            ) break;

            const prices = getPrices(root);

            if (prices.length) return prices;

            root = root.parentElement;

        }

        return [];

        """

    )

    if len(prices) == 1:

        return prices[0], "Product Visible DOM"

    if row.get("listing_price"):

        return (
            row["listing_price"],
            "Listing Page"
        )

    return "", "Missing"


# ==========================================================
# 20. IMPROVED PRODUCT DESCRIPTION
# ==========================================================

def read_description(driver, product, soup):

    headings = {

        "รายละเอียดสินค้า",

        "คำอธิบายสินค้า",

        "product description"

    }

    for element in soup.find_all(

        ["h1", "h2", "h3", "h4", "h5", "span", "div"]

    ):

        if len(element.find_all(
            recursive=False
        )) > 1:

            continue

        title = clean_text(

            element.get_text(
                " ",
                strip=True
            )

        ).casefold()

        if title not in headings:

            continue

        sibling = element.find_next_sibling()

        if not sibling and element.parent:

            sibling = element.parent.find_next_sibling()

        if sibling:

            description = clean_text(

                sibling.get_text(
                    "\n",
                    strip=True
                )

            )

            if description:

                return (
                    description,
                    "Product Description HTML"
                )

    description = driver.execute_script(r"""

        const labels = [

            'รายละเอียดสินค้า',

            'คำอธิบายสินค้า',

            'product description'

        ];

        for (const e of document.querySelectorAll(

            'h1,h2,h3,h4,h5,div,span'

        )) {

            if (!e.getClientRects().length) continue;

            const text = (

                e.innerText || ''

            ).trim().toLowerCase();

            if (!labels.includes(text)) continue;

            const candidates = [

                e.nextElementSibling,

                e.parentElement?.nextElementSibling

            ];

            for (const candidate of candidates) {

                if (!candidate) continue;

                const value = (

                    candidate.innerText || ''

                ).trim();

                if (

                    value

                    && !labels.includes(
                        value.toLowerCase()
                    )

                ) {

                    return value;

                }

            }

        }

        return '';

    """)

    if description:

        return (
            clean_text(description),
            "Product Description DOM"
        )

    description = product.get("description")

    if description:

        return (

            BeautifulSoup(

                str(description),

                "html.parser"

            ).get_text(
                "\n",
                strip=True
            ),

            "Product JSON-LD"

        )

    return "", "Missing"


# ==========================================================
# 21. PRODUCT SPECIFICATIONS
# ==========================================================

def read_specifications(driver):

    return driver.execute_script(r"""

        const result = {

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

        const normalize = value =>

            (value || '')

            .trim()

            .replace(/[:：]+$/, '')

            .trim()

            .toLowerCase();

        for (const e of document.querySelectorAll(

            'label,span,div,dt,th'

        )) {

            if (!e.getClientRects().length) continue;

            const label = normalize(e.innerText);

            const isBrand = brandLabels.includes(label);

            const isCategory =
                categoryLabels.includes(label);

            if (!isBrand && !isCategory) continue;

            let sibling = e.nextElementSibling;

            if (

                !sibling

                && e.parentElement

                && normalize(
                    e.parentElement.innerText
                ) === label

            ) {

                sibling =
                    e.parentElement.nextElementSibling;

            }

            if (!sibling) continue;

            if (!sibling.getClientRects().length) continue;

            const value = (

                sibling.innerText || ''

            ).trim();

            if (!value) continue;

            if (

                isBrand

                && !result.brand

                && value.length <= 80

                && !brandLabels.includes(
                    normalize(value)
                )

            ) {

                result.brand = value;

            }

            if (

                isCategory

                && !result.category

                && value.length <= 300

            ) {

                result.category = value;

            }

        }

        return result;

    """)


# ==========================================================
# 22. CATEGORY BREADCRUMB
# ==========================================================

def read_breadcrumb(driver, soup, product_name):

    for data in read_json_ld(soup):

        breadcrumb = find_json_type(
            data,
            "BreadcrumbList"
        )

        if not breadcrumb:
            continue

        names = []

        category_ids = []

        for entry in breadcrumb.get(
            "itemListElement",
            []
        ):

            if not isinstance(entry, dict):
                continue

            item = entry.get("item", "")

            name = clean_text(
                entry.get("name")
            )

            if isinstance(item, dict):

                if not name:

                    name = clean_text(
                        item.get("name")
                    )

                item = (

                    item.get("@id")

                    or item.get("url")

                    or ""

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

            if isinstance(item, str) and item:

                href = urljoin(
                    driver.current_url,
                    item
                )

                if product_key(href):

                    continue

                key = category_key(href)

                if key:

                    category_ids.append(
                        ".".join(key)
                    )

            names.append(name)

        if names:

            return (

                " > ".join(names),

                "Breadcrumb JSON-LD",

                category_ids

            )

    for selector in (

        '[aria-label="breadcrumb" i]',

        '[class*="breadcrumb"]'

    ):

        for container in soup.select(selector):

            names = []

            category_ids = []

            for anchor in container.select("a[href]"):

                href = urljoin(

                    driver.current_url,

                    anchor.get("href", "")

                )

                key = category_key(href)

                if not key:
                    continue

                name = clean_text(

                    anchor.get_text(
                        " ",
                        strip=True
                    )

                )

                if name:

                    names.append(name)

                    category_ids.append(
                        ".".join(key)
                    )

            if names:

                return (

                    " > ".join(names),

                    "Breadcrumb HTML",

                    category_ids

                )

    return "", "Missing", []


# ==========================================================
# 23. READ BRAND AND CATEGORY
# ==========================================================

def read_brand_category(
    driver,
    product,
    soup,
    product_name
):

    brand = normalize_brand(
        product.get("brand")
    )

    category = clean_text(
        product.get("category")
    )

    category_ids = []

    brand_source = (

        "Product JSON-LD"

        if brand else "Missing"

    )

    category_source = (

        "Product JSON-LD"

        if category else "Missing"

    )

    if not brand:

        brand = normalize_brand(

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

    if not brand:

        brand = normalize_brand(
            get_itemprop(soup, "brand")
        )

        if brand:

            brand_source = "Product HTML"

    if not category:

        category = get_itemprop(
            soup,
            "category"
        )

        if category:

            category_source = "Product HTML"

    if not brand or not category:

        specs = read_specifications(driver)

        if not brand:

            brand = normalize_brand(
                specs.get("brand")
            )

            if brand:

                brand_source = "Specifications DOM"

        if not category:

            category = clean_text(
                specs.get("category")
            )

            if category:

                category_source = "Specifications DOM"

    breadcrumb, source, ids = read_breadcrumb(

        driver,

        soup,

        product_name

    )

    if breadcrumb:

        category = breadcrumb

        category_source = source

        category_ids = ids

    if not brand:

        brand, brand_source = infer_brand(

            product_name,

            category

        )

    return (

        brand,

        category,

        brand_source,

        category_source,

        category_ids

    )


# ==========================================================
# 24. PRODUCT IMAGE URL EXTRACTION
# ==========================================================

def read_image_urls(driver, product, soup, row):

    ensure_access(
        driver,
        row["original_url"]
    )

    images = []

    sources = []

    raw_candidates = []

    def add(values, source):

        raw_candidates.extend(
            flatten_images(values)
        )

        normalized = normalize_images(

            values,

            driver.current_url

        )

        added = False

        for url in normalized:

            if url not in images:

                images.append(url)

                added = True

        if added and source not in sources:

            sources.append(source)

    # JSON-LD Product Images

    add(

        product.get("image"),

        "Product JSON-LD"

    )

    # Meta Images

    for meta in soup.select(

        'meta[property="og:image"],'

        'meta[property="og:image:url"],'

        'meta[property="og:image:secure_url"],'

        'meta[name="twitter:image"],'

        'meta[name="twitter:image:src"]'

    ):

        add(

            meta.get("content"),

            "Product Meta"

        )

    # HTML Gallery

    for selector in IMAGE_SELECTORS:

        for root in soup.select(selector):

            for element in [

                root,

                *root.select("img, source")

            ]:

                for attr in (

                    "src",

                    "data-src",

                    "data-original",

                    "data-lazy-src",

                    "data-image",

                    "data-image-url",

                    "content"

                ):

                    add(

                        element.get(attr),

                        "Product HTML"

                    )

                for attr in (

                    "srcset",

                    "data-srcset",

                    "data-lazy-srcset"

                ):

                    srcset = element.get(
                        attr,
                        ""
                    )

                    for part in srcset.split(","):

                        fields = part.strip().split()

                        if fields:

                            add(

                                fields[0],

                                "Product HTML Srcset"

                            )

    # Visible Gallery / CSS Background

    gallery_images = driver.execute_script(

        IMAGE_JS + r"""

        const selectors = [

            '[itemprop="image"]',

            '[class*="product-image"]',

            '[class*="product-gallery"]',

            '[class*="product-carousel"]',

            '[data-testid="product-image"]',

            '[data-testid*="gallery"]',

            '[class*="product-briefing"]'

        ];

        const urls = new Set();

        for (const selector of selectors) {

            for (const root of

                document.querySelectorAll(selector)

            ) {

                for (const url of getImages(root)) {

                    urls.add(url);

                }

            }

        }

        return Array.from(urls);

        """

    )

    add(

        gallery_images,

        "Product Gallery DOM"

    )

    # รูปที่มี alt ตรงกับชื่อสินค้า

    if valid_product_name(
        row.get("name", "")
    ):

        matched = driver.execute_script(

            IMAGE_JS + r"""

            const name = arguments[0]

                .trim().toLowerCase();

            const urls = new Set();

            for (const image of document.images) {

                const alt = (

                    image.getAttribute('alt') || ''

                ).trim().toLowerCase();

                if (alt !== name) continue;

                for (const url of getImages(image)) {

                    urls.add(url);

                }

            }

            return Array.from(urls);

            """,

            row["name"]

        )

        add(
            matched,
            "Product Name Matched Image"
        )

    # รูปจากการ์ดสินค้ารายการเดียวกัน

    raw_candidates.extend(

        row.get("raw_listing_images", [])

    )

    if not images:

        add(

            row.get("listing_images", []),

            "Listing Page"

        )

    # Debug เมื่อได้รูปน้อยหรือไม่มีรูป

    if len(images) <= 1:

        diagnostic = driver.execute_script(

            IMAGE_JS + r"""

            const result = [];

            for (const image of document.images) {

                result.push({

                    alt: image.alt || '',

                    width: image.naturalWidth,

                    height: image.naturalHeight,

                    urls: getImages(image)

                });

            }

            return result.slice(0, 150);

            """

        )

        candidates = unique_values(
            raw_candidates
        )

        rejected = [

            url

            for url in candidates

            if not allowed_image_url(

                urljoin(
                    driver.current_url,
                    url
                )

            )

        ]

        save_debug(

            "image",

            {

                "product_name": row["name"],

                "product_url": row["url"],

                "accepted_count": len(images),

                "accepted_urls": images,

                "rejected_urls": rejected,

                "page_images_for_review": diagnostic

            }

        )

    print(

        "[IMAGE] จำนวน URL รูปสินค้า:",

        len(images)

    )

    return (

        images,

        " / ".join(sources)

        if sources else "Missing"

    )


# ==========================================================
# 25. CATEGORY CLASSIFICATION
# ==========================================================

def category_is_mobile(category):

    roots = {

        "มือถือและแท็บเล็ต",

        "มือถือและแทบเล็ต",

        "โทรศัพท์มือถือและแท็บเล็ต",

        "โทรศัพท์มือถือและแทบเล็ต",

        "mobile&tablets",

        "mobiles&tablets",

        "mobileandtablets",

        "mobilesandtablets",

        "mobilephones&tablets",

        "mobilephonesandtablets"

    }

    parts = re.split(

        r"\s*[>›»]\s*",

        clean_text(category)

    )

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

    # ใช้ Category ID จาก Breadcrumb ก่อน

    for category_id in row.get(
        "category_ids",
        []
    ):

        if category_id.split(".")[0] == MAIN_CATEGORY_ID:

            return "Mobile Category"

    if row.get("category_ids"):

        return "Review"

    if category_is_mobile(
        row.get("category", "")
    ):

        return "Mobile Category"

    return "Review"


# ==========================================================
# 26. CREATE PRODUCT ROW
# ==========================================================

def create_row(
    item,
    source_url,
    page_number,
    subcategory
):

    name = item.get("listing_title", "")

    if not valid_product_name(name):

        name = ""

    price = item.get(
        "listing_price",
        ""
    )

    images = item.get(
        "listing_images",
        []
    )

    shop_id = item["shop_id"]

    item_id = item["item_id"]

    return {

        "name": name,

        "name_source":

            "Listing Page"

            if name else "Missing",

        "url": (

            "https://shopee.co.th/product/"

            f"{shop_id}/{item_id}"

        ),

        "original_url": item["url"],

        "price": price,

        "price_source":

            "Listing Page"

            if price else "Missing",

        "description": "",

        "description_source": "Missing",

        "image_urls": images.copy(),

        "image_source":

            "Listing Page"

            if images else "Missing",

        "listing_price": price,

        "listing_images": images.copy(),

        "raw_listing_images":

            item.get(
                "raw_listing_images",
                []
            ).copy(),

        "shop_id": shop_id,

        "item_id": item_id,

        "brand": "",

        "brand_source": "Missing",

        "category": "",

        "category_source": "Missing",

        "category_ids": [],

        "main_category": MAIN_CATEGORY,

        "subcategory": subcategory,

        "page": page_number,

        "source_url": source_url,

        "classification": "Review",

        "status": "Link collected",

        "datetime": now()

    }


# ==========================================================
# 27. UPDATE STATUS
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
# 28. IMPROVED PRODUCT PAGE READY
# ==========================================================

def wait_product_ready(driver, row):

    deadline = monotonic() + DETAIL_TIMEOUT

    expected_url = row["original_url"]

    last_title = ""

    while monotonic() < deadline:

        ensure_access(
            driver,
            expected_url
        )

        soup = BeautifulSoup(

            driver.page_source,

            "html.parser"

        )

        product = read_product_json(soup)

        name = read_name(
            product,
            soup
        )

        last_title = driver.title

        if valid_product_name(name):

            return True

        sleep(1)

    save_debug(

        "product_not_ready",

        {

            "product_url": row["url"],

            "current_url": driver.current_url,

            "title": last_title,

            "listing_name": row["name"],

            "listing_price": row["listing_price"]

        }

    )

    return False


# ==========================================================
# 29. EXTRACT PRODUCT DETAILS
# ==========================================================

def extract_details(driver, row):

    expected_url = row["original_url"]

    if not wait_product_ready(driver, row):

        row["status"] = "Product page not ready"

        return row

    sleep(DETAIL_PAUSE)

    ensure_access(
        driver,
        expected_url
    )

    soup = BeautifulSoup(

        driver.page_source,

        "html.parser"

    )

    product = read_product_json(soup)

    # ใช้สำเนาเพื่อไม่ให้บันทึกข้อมูล
    # ที่ยังตรวจสอบหน้าเว็บไม่เสร็จ

    updated = row.copy()

    name = read_name(
        product,
        soup
    )

    if name:

        updated["name"] = name

        updated["name_source"] = (

            "Product JSON-LD"

            if clean_text(product.get("name")) == name

            else "Product HTML / Meta"

        )

    price, source = read_price(

        driver,

        product,

        soup,

        updated

    )

    if price:

        updated["price"] = price

        updated["price_source"] = source

    description, source = read_description(

        driver,

        product,

        soup

    )

    if description:

        updated["description"] = description

        updated["description_source"] = source

    images, source = read_image_urls(

        driver,

        product,

        soup,

        updated

    )

    if images:

        updated["image_urls"] = images

        updated["image_source"] = source

    (

        brand,

        category,

        brand_source,

        category_source,

        category_ids

    ) = read_brand_category(

        driver,

        product,

        soup,

        updated["name"]

    )

    updated["brand"] = brand

    updated["category"] = category

    updated["brand_source"] = brand_source

    updated["category_source"] = category_source

    updated["category_ids"] = category_ids

    updated["classification"] = classify_product(

        updated

    )

    updated["datetime"] = now()

    ensure_access(
        driver,
        expected_url
    )

    update_status(updated)

    row.update(updated)

    if row["status"] != "Complete":

        save_debug(

            "missing_fields",

            {

                "product_url": row["url"],

                "product_name": row["name"],

                "status": row["status"],

                "brand_source": row["brand_source"],

                "price_source": row["price_source"],

                "description_source":
                    row["description_source"],

                "image_source": row["image_source"]

            }

        )

    return row


# ==========================================================
# 30. AUTO SCROLL
# ==========================================================

def collect_page_links(
    driver,
    category,
    raw_rows,
    page_number,
    checkpoint
):

    expected_url = driver.current_url

    start_index = len(raw_rows)

    observed_cards = {}

    bottom_checks = 0

    for scroll in range(MAX_SCROLLS_PER_PAGE):

        page = read_page(
            driver,
            expected_url
        )

        if url_page_number(page["url"]) != url_page_number(
            expected_url
        ):

            raise StopCollection(
                "เลขหน้าเปลี่ยนระหว่างเก็บการ์ด"
            )

        added = 0

        changed = False

        for item in page["product_links"]:

            card_id = item["card_id"]

            # Card ID = Shop ID + Item ID + Occurrence
            # ภายในหน้าเดียวกันเท่านั้น

            if card_id not in observed_cards:

                row = create_row(

                    item,

                    page["url"],

                    page_number,

                    category["name"]

                )

                raw_rows.append(row)

                observed_cards[card_id] = row

                added += 1

                changed = True

            else:

                row = observed_cards[card_id]

                if (

                    not row["name"]

                    and valid_product_name(
                        item["listing_title"]
                    )

                ):

                    row["name"] = item["listing_title"]

                    row["name_source"] = "Listing Page"

                    changed = True

                if (

                    not row["listing_price"]

                    and item["listing_price"]

                ):

                    row["listing_price"] = (

                        item["listing_price"]

                    )

                    row["price"] = item["listing_price"]

                    row["price_source"] = "Listing Page"

                    changed = True

                for image in item["listing_images"]:

                    if image not in row["listing_images"]:

                        row["listing_images"].append(
                            image
                        )

                        changed = True

                for image in item["raw_listing_images"]:

                    if image not in row["raw_listing_images"]:

                        row["raw_listing_images"].append(
                            image
                        )

                        changed = True

                if row["listing_images"]:

                    row["image_urls"] = (

                        row["listing_images"].copy()

                    )

                    row["image_source"] = "Listing Page"

        if changed:

            checkpoint()

        print(

            f"{category['name']} | "

            f"หน้า {page_number} | "

            f"Scroll {scroll + 1} | "

            f"Anchors {page['anchor_count']} | "

            f"Cards {page['card_count']} | "

            f"เพิ่ม {added} | "

            f"Raw {len(raw_rows)}",

            flush=True

        )

        if page["at_bottom"] and not changed:

            bottom_checks += 1

        else:

            bottom_checks = 0

        if bottom_checks >= BOTTOM_CHECKS:

            return (

                raw_rows[start_index:],

                True

            )

        driver.execute_script(r"""

            window.scrollBy(

                0,

                Math.floor(
                    window.innerHeight * 0.85
                )

            );

        """)

        sleep(SCROLL_PAUSE)

    save_debug(

        "scroll_limit",

        {

            "url": driver.current_url,

            "subcategory": category["name"],

            "page": page_number

        }

    )

    return (

        raw_rows[start_index:],

        False

    )


# ==========================================================
# 31. PROCESS PRODUCT DETAILS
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

        ensure_access(
            driver,
            listing_url
        )

        print("\n" + "-" * 60)

        print(
            f"กำลังอ่านสินค้า {number}/{total}"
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

            driver.get(
                row["original_url"]
            )

            ensure_access(

                driver,

                row["original_url"]

            )

            extract_details(
                driver,
                row
            )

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
                row["price_source"]
            )

            print(
                "คำอธิบาย:",
                len(row["description"]),
                "ตัวอักษร"
            )

            print(
                "Description Source:",
                row["description_source"]
            )

            print(
                "Brand:",
                row["brand"] or "ไม่พบ"
            )

            print(
                "Brand Source:",
                row["brand_source"]
            )

            print(
                "Category:",
                row["category"] or "ไม่พบ"
            )

            print(
                "จำนวนลิงก์รูปภาพ:",
                len(row["image_urls"])
            )

            print(
                "Image Source:",
                row["image_source"]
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

        except StopCollection:

            checkpoint()

            raise

        except TimeoutException:

            ensure_access(

                driver,

                row["original_url"]

            )

            row["status"] = "Product loading timeout"

            save_debug(

                "product_timeout",

                {

                    "url": row["url"],

                    "current_url": driver.current_url

                }

            )

            checkpoint()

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
# 32. PAGINATION DEBUG
# ==========================================================

def pagination_snapshot(driver):

    return driver.execute_script(r"""

        const selectors = [

            '.shopee-page-controller',

            '.shopee-mini-page-controller',

            '[class*="pagination"]',

            '[aria-label*="pagination" i]'

        ];

        const result = [];

        for (const selector of selectors) {

            for (const root of

                document.querySelectorAll(selector)

            ) {

                result.push({

                    class_name: root.className,

                    text: (

                        root.innerText || ''

                    ).slice(0, 500),

                    buttons: Array.from(

                        root.querySelectorAll(

                            'button,a,[role="button"]'

                        )

                    ).map(e => ({

                        text: e.innerText || '',

                        aria_label:

                            e.getAttribute('aria-label'),

                        aria_current:

                            e.getAttribute('aria-current'),

                        disabled:

                            e.disabled

                            || e.getAttribute(

                                'aria-disabled'

                            ) === 'true',

                        class_name: e.className,

                        href: e.getAttribute('href')

                    }))

                });

            }

        }

        return result;

    """)


# ==========================================================
# 33. IMPROVED CLICK NEXT PAGE
# ==========================================================

def click_next_page(driver, expected_url):

    ensure_access(
        driver,
        expected_url
    )

    found = False

    for selector in NEXT_SELECTORS:

        buttons = driver.find_elements(

            By.CSS_SELECTOR,

            selector

        )

        for button in buttons:

            try:

                if not button.is_displayed():

                    continue

                found = True

                classes = (

                    button.get_attribute("class")

                    or ""

                ).lower()

                if (

                    not button.is_enabled()

                    or button.get_attribute(

                        "aria-disabled"

                    ) == "true"

                    or "disabled" in classes

                ):

                    continue

                href = button.get_attribute(
                    "href"
                )

                if href:

                    target = urljoin(

                        driver.current_url,

                        href

                    )

                    if category_key(target) != category_key(
                        expected_url
                    ):

                        continue

                print(

                    "[PAGINATION] Selector:",

                    selector

                )

                button.click()

                return "CLICKED"

            except (

                StaleElementReferenceException,

                ElementClickInterceptedException

            ) as error:

                save_debug(

                    "pagination_click",

                    {

                        "url": driver.current_url,

                        "selector": selector,

                        "error": str(error)

                    }

                )

                # ไม่คลิกซ้ำโดยไม่ทราบสถานะ

                return "CLICK_FAILED"

    if found:

        # ยังต้องตรวจสอบสถานะปุ่มจริง

        return "NO_ENABLED_NEXT"

    return "NEXT_NOT_FOUND"


# ==========================================================
# 34. PAGE SIGNATURE
# ==========================================================

def page_signature(page):

    return tuple(sorted(

        (

            item["shop_id"],

            item["item_id"]

        )

        for item in page["product_links"]

    ))


def page_identity(page):

    return (

        category_key(page["url"]),

        url_page_number(page["url"]),

        page.get("active_page", ""),

        page_signature(page)

    )


# ==========================================================
# 35. IMPROVED WAIT FOR NEXT PAGE
# ==========================================================

def wait_for_next_page(
    driver,
    previous,
    category_url
):

    deadline = monotonic() + PAGE_TIMEOUT

    previous_signature = page_signature(
        previous
    )

    previous_ids = set(
        previous_signature
    )

    previous_url_page = url_page_number(
        previous["url"]
    )

    previous_active = previous.get(
        "active_page",
        ""
    )

    last_signature = None

    stable_checks = 0

    current = None

    while monotonic() < deadline:

        current = read_page(

            driver,

            category_url

        )

        signature = page_signature(current)

        current_url_page = url_page_number(
            current["url"]
        )

        current_active = current.get(
            "active_page",
            ""
        )

        url_page_changed = bool(

            current_url_page

            and current_url_page != previous_url_page

        )

        active_page_changed = bool(

            current_active

            and current_active != previous_active

        )

        products_changed = bool(

            signature

            and signature != previous_signature

            and set(signature) - previous_ids

        )

        navigation_changed = (

            url_page_changed

            or active_page_changed

        )

        if navigation_changed and products_changed:

            signature_key = (

                current_url_page,

                current_active,

                signature

            )

            if signature_key == last_signature:

                stable_checks += 1

            else:

                last_signature = signature_key

                stable_checks = 1

            if stable_checks >= 2:

                print(

                    "[PAGINATION] ยืนยันหน้าถัดไปสำเร็จ"

                )

                print(

                    "URL Page:",

                    previous_url_page,

                    "->",

                    current_url_page

                )

                print(

                    "Active Page:",

                    previous_active,

                    "->",

                    current_active

                )

                return current

        else:

            stable_checks = 0

            last_signature = None

        sleep(1)

    # ไม่สร้าง URL หน้าถัดไปขึ้นเอง
    # หากยืนยันไม่ได้ให้บันทึก Debug และจบหมวด

    ensure_access(

        driver,

        category_url

    )

    save_debug(

        "pagination_failed",

        {

            "category_url": category_url,

            "previous_url": previous["url"],

            "current_url": driver.current_url,

            "previous_active_page": previous_active,

            "current_active_page":

                current.get("active_page", "")

                if current else "",

            "previous_product_ids":

                list(previous_signature),

            "current_product_ids":

                list(page_signature(current))

                if current else [],

            "pagination_controls":

                pagination_snapshot(driver)

        }

    )

    return None


# ==========================================================
# 36. WAIT FOR LISTING PRODUCTS
# ==========================================================

def wait_listing(driver, category_url):

    deadline = monotonic() + PAGE_TIMEOUT

    while monotonic() < deadline:

        page = read_page(

            driver,

            category_url

        )

        if page["product_links"]:

            return page

        sleep(1)

    save_debug(

        "listing_not_ready",

        {

            "category_url": category_url,

            "current_url": driver.current_url,

            "title": driver.title

        }

    )

    return None


# ==========================================================
# 37. COLLECT CATEGORY
# ==========================================================

def collect_category(
    driver,
    category,
    raw_rows,
    checkpoint,
    save_excel_callback
):

    before_count = len(raw_rows)

    category_url = category["url"]

    page_number = 1

    completed_pages = set()

    reason = "Unknown"

    complete = False

    while True:

        page = wait_listing(

            driver,

            category_url

        )

        if not page:

            reason = "ไม่พบการ์ดสินค้า"

            break

        identity = page_identity(page)

        if identity in completed_pages:

            reason = "พบหน้าที่ประมวลผลแล้ว"

            break

        completed_pages.add(identity)

        print("\n" + "=" * 65)

        print(

            f"{category['name']} | หน้า {page_number}"

        )

        print("=" * 65)

        driver.execute_script(

            "window.scrollTo(0, 0);"

        )

        sleep(1)

        page_rows, reached_bottom = (

            collect_page_links(

                driver,

                category,

                raw_rows,

                page_number,

                checkpoint

            )

        )

        if not page_rows:

            reason = "ไม่พบลิงก์สินค้า"

            break

        print(

            "จำนวนการ์ดที่เก็บได้:",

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

            reason = "ถึงขีดจำกัด Auto Scroll"

            break

        previous = read_page(

            driver,

            category_url

        )

        # บันทึกปุ่ม Pagination ก่อนเปลี่ยนหน้า

        controls = pagination_snapshot(driver)

        next_status = click_next_page(

            driver,

            category_url

        )

        if next_status != "CLICKED":

            reason = next_status

            # ยืนยันหน้าสุดท้ายเมื่อเห็นเลข X/Y
            # และไม่มีปุ่ม Next ที่ใช้งานได้

            for control in controls:

                text = control.get("text", "")

                match = re.search(

                    r"(\d+)\s*/\s*(\d+)",

                    text

                )

                if match:

                    current_page = int(

                        match.group(1)

                    )

                    total_pages = int(

                        match.group(2)

                    )

                    if (

                        current_page == total_pages

                        and next_status == "NO_ENABLED_NEXT"

                    ):

                        complete = True

                        reason = "ถึงหน้าสุดท้ายที่ยืนยันได้"

                        break

            if not complete:

                save_debug(

                    "pagination_end_unconfirmed",

                    {

                        "url": driver.current_url,

                        "page": page_number,

                        "status": next_status,

                        "controls": controls

                    }

                )

            break

        print(

            f"กำลังตรวจสอบหน้า {page_number + 1}..."

        )

        next_page = wait_for_next_page(

            driver,

            previous,

            category_url

        )

        if next_page is None:

            reason = "ไม่สามารถยืนยันหน้าถัดไป"

            break

        page_number += 1

    collected = len(raw_rows) - before_count

    print("\nจบหมวด:", category["name"])

    print("เก็บได้:", collected)

    print("สถานะ:", reason)

    return {

        "name": category["name"],

        "count": collected,

        "last_page": page_number,

        "status": reason,

        "complete": complete

    }


# ==========================================================
# 38. JSON CHECKPOINT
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
# 39. EXCEL SAFE TEXT
# ==========================================================

def safe_text(value):

    if value is None:

        return ""

    if not isinstance(value, str):

        return value

    value = ILLEGAL_CHARACTERS_RE.sub(

        "",

        value

    )

    value = value[:32766]

    if value.startswith(

        ("=", "+", "-", "@")

    ):

        value = "'" + value

    return value


# ==========================================================
# 40. SAFE SHEET NAME
# ==========================================================

def safe_sheet_name(name, workbook):

    name = re.sub(

        r'[:\\/?*\[\]]',

        "_",

        name

    ).strip("' ")

    name = name[:31] or "Unknown"

    original = name

    existing = {

        title.casefold()

        for title in workbook.sheetnames

    }

    existing.update({

        "summary",

        "review",

        "all products"

    })

    number = 1

    while name.casefold() in existing:

        suffix = f"_{number}"

        name = (

            original[:31 - len(suffix)]

            + suffix

        )

        number += 1

    return name


# ==========================================================
# 41. WRITE EXCEL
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

        "DateTime",

        "Name Source",

        "Description Source",

        "Image Count",

        "Category IDs"

    ]

    sheet.append(headers)

    for number, row in enumerate(

        rows,

        start=1

    ):

        images = row.get(

            "image_urls",

            []

        )

        main_image = images[0] if images else ""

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

            row.get("datetime", ""),

            row.get("name_source", ""),

            row.get("description_source", ""),

            len(images),

            " > ".join(

                row.get("category_ids", [])

            )

        ]

        sheet.append([

            safe_text(value)

            for value in values

        ])

        index = sheet.max_row

        if row.get("url"):

            cell = sheet.cell(

                row=index,

                column=3

            )

            cell.hyperlink = row["url"]

            cell.style = "Hyperlink"

        if main_image:

            cell = sheet.cell(

                row=index,

                column=6

            )

            cell.hyperlink = main_image

            cell.style = "Hyperlink"

        for cell in sheet[index]:

            cell.alignment = Alignment(

                vertical="top",

                wrap_text=cell.column in {

                    2, 5, 7, 11, 13, 22

                }

            )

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

        60, 35, 35, 10, 75,

        75, 30, 30, 35, 35,

        25, 55, 25, 30, 35,

        15, 40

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
# 42. SAFE EXCEL SAVE
# ==========================================================

def safe_save(book, path):

    temp = path.with_suffix(".tmp.xlsx")

    try:

        book.save(temp)

        temp.replace(path)

        return True

    except PermissionError:

        print(

            "[SAVE WARNING] กรุณาปิด Excel:",

            path.name

        )

        return False

    except OSError as error:

        print("[SAVE ERROR]", error)

        return False

    finally:

        book.close()


# ==========================================================
# 43. SUMMARY SHEET
# ==========================================================

def write_summary(
    workbook,
    raw_rows,
    category_results,
    reason
):

    sheet = workbook.create_sheet("Summary")

    total = len(raw_rows)

    unique_products = {

        (

            row["shop_id"],

            row["item_id"]

        )

        for row in raw_rows

    }

    sheet.append([

        "รายการ",

        "จำนวน",

        "ความครบถ้วน"

    ])

    sheet.append([

        "หมวดหลัก",

        MAIN_CATEGORY

    ])

    sheet.append([

        "จำนวนแถวทั้งหมด",

        total

    ])

    sheet.append([

        "จำนวน Product ID ที่แตกต่างกัน",

        len(unique_products)

    ])

    sheet.append([

        "จำนวนแถวที่มี Product ID ซ้ำ",

        total - len(unique_products)

    ])

    fields = {

        "ชื่อสินค้า": "name",

        "ลิงก์สินค้า": "url",

        "ราคา": "price",

        "คำอธิบาย": "description",

        "ลิงก์รูปภาพ": "image_urls",

        "Brand": "brand",

        "Category": "category"

    }

    for label, field in fields.items():

        count = sum(

            bool(row.get(field))

            for row in raw_rows

        )

        sheet.append([

            label,

            count,

            count / total if total else 0

        ])

        sheet.cell(

            row=sheet.max_row,

            column=3

        ).number_format = "0.00%"

    complete = sum(

        row.get("status") == "Complete"

        for row in raw_rows

    )

    sheet.append([

        "ข้อมูลครบทุกช่อง",

        complete,

        complete / total if total else 0

    ])

    sheet.cell(

        row=sheet.max_row,

        column=3

    ).number_format = "0.00%"

    sheet.append([

        "จำนวน URL รูปภาพ",

        sum(

            len(row.get("image_urls", []))

            for row in raw_rows

        )

    ])

    sheet.append([

        "Brand ที่อนุมาน",

        sum(

            "inferred" in row.get(

                "brand_source",

                ""

            )

            for row in raw_rows

        )

    ])

    sheet.append([

        "สินค้าที่ตรงหมวด",

        sum(

            row.get("classification")

            == "Mobile Category"

            for row in raw_rows

        )

    ])

    sheet.append([

        "Review",

        sum(

            row.get("classification")

            != "Mobile Category"

            for row in raw_rows

        )

    ])

    sheet.append([

        "สถานะการทำงาน",

        safe_text(reason)

    ])

    sheet.append([

        "ตัด Product ID ซ้ำทั้งหมด",

        "ไม่ตัด"

    ])

    sheet.append([])

    sheet.append([

        "หมวดย่อย",

        "จำนวนแถว",

        "หน้าล่าสุด",

        "สถานะ",

        "ยืนยันครบทุกหน้า"

    ])

    for item in category_results:

        sheet.append([

            safe_text(item["name"]),

            item["count"],

            item.get("last_page", ""),

            safe_text(item["status"]),

            "Yes"

            if item.get("complete")

            else "No"

        ])

    for cell in sheet[1]:

        cell.font = Font(

            bold=True,

            color="FFFFFF"

        )

        cell.fill = PatternFill(

            fill_type="solid",

            fgColor="305496"

        )

    for column, width in {

        "A": 45,

        "B": 25,

        "C": 25,

        "D": 60,

        "E": 25

    }.items():

        sheet.column_dimensions[

            column

        ].width = width


# ==========================================================
# 44. SAVE RESULTS
# ==========================================================

def save_results(
    raw_rows,
    reason,
    category_results
):

    raw_path = OUTPUT_DIR / (

        f"mobile_raw_v2_{RUN_ID}.xlsx"

    )

    filtered_path = OUTPUT_DIR / (

        f"mobile_filtered_v2_{RUN_ID}.xlsx"

    )

    # RAW FILE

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

    # FILTERED FILE

    filtered_book = Workbook()

    all_sheet = filtered_book.active

    all_sheet.title = "All Products"

    mobile_rows = [

        row

        for row in raw_rows

        if row.get("classification")

        == "Mobile Category"

    ]

    review_rows = [

        row

        for row in raw_rows

        if row.get("classification")

        != "Mobile Category"

    ]

    write_sheet(

        all_sheet,

        mobile_rows

    )

    grouped = defaultdict(list)

    for row in mobile_rows:

        grouped[

            row.get("subcategory", "Unknown")

        ].append(row)

    for name, rows in grouped.items():

        sheet = filtered_book.create_sheet(

            safe_sheet_name(

                name,

                filtered_book

            )

        )

        write_sheet(

            sheet,

            rows

        )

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
# 45. MAIN PROGRAM
# ==========================================================

def main():

    global PAUSE_SAVE_CALLBACK

    raw_rows = []

    category_results = []

    driver = None

    reason = "จบการทำงาน"

    checkpoint_path = OUTPUT_DIR / (

        f"mobile_checkpoint_v2_{RUN_ID}.json"

    )

    def checkpoint():

        save_checkpoint(

            raw_rows,

            checkpoint_path

        )

    def save_excel_callback():

        checkpoint()

        result = save_results(

            raw_rows,

            "กำลังเก็บข้อมูล / บันทึกระหว่างทำงาน",

            category_results

        )

        if result[2] and result[3]:

            print(

                "[SAVE] Raw / Filtered / Checkpoint"

            )

        else:

            print(

                "[SAVE WARNING] Excel บันทึกไม่ครบ "

                "แต่มี Checkpoint JSON"

            )

    PAUSE_SAVE_CALLBACK = save_excel_callback

    print("=" * 65)

    print("SHOPEE MOBILE & TABLET COLLECTOR V2")

    print("Main Category:", MAIN_CATEGORY)

    print("Category ID:", MAIN_CATEGORY_ID)

    print("All Brands")

    print("Auto Category Discovery")

    print("Improved Product Card Detection")

    print("Auto Scroll + Auto Pagination")

    print("Image URL Extraction")

    print("Brand Inference")

    print("Auto Save + Checkpoint")

    print("Manual CAPTCHA Pause & Resume")

    print("No Global Product Deduplication")

    print("No Image Download")

    print("=" * 65)

    try:

        # --------------------------------------------------
        # OPEN CHROME
        # --------------------------------------------------

        options = webdriver.ChromeOptions()

        options.page_load_strategy = "eager"

        driver = webdriver.Chrome(

            options=options

        )

        driver.set_page_load_timeout(60)

        driver.set_script_timeout(30)

        driver.maximize_window()

        driver.get(

            "https://shopee.co.th/"

        )

        # --------------------------------------------------
        # LOGIN AND SELECT CATEGORY
        # --------------------------------------------------

        print("\n1. เข้าสู่ระบบ Shopee ด้วยตนเอง")

        print("2. เปิดหมวดมือถือและแท็บเล็ต")

        print("3. รอให้หมวดย่อยแสดงผล")

        print("4. กลับมาที่ Terminal")

        print("\nCategory URL:")

        print(MAIN_CATEGORY_URL)

        input("\nพร้อมแล้วกด Enter...")

        permission = input(

            "ยืนยันว่าได้รับอนุญาต"

            "ให้เก็บข้อมูล (y/n): "

        ).strip().lower()

        if permission != "y":

            reason = "ผู้ใช้ยกเลิก"

            return

        # --------------------------------------------------
        # VERIFY CATEGORY
        # --------------------------------------------------

        main_url = driver.current_url

        ensure_access(

            driver,

            main_url

        )

        main_key = category_key(main_url)

        if main_key != (MAIN_CATEGORY_ID,):

            raise StopCollection(

                "กรุณาเปิดหมวดหลักมือถือและแท็บเล็ต "

                f"Category ID {MAIN_CATEGORY_ID}"

            )

        print("\nMain Category:", MAIN_CATEGORY)

        print("Category URL:", main_url)

        print("Category ID:", MAIN_CATEGORY_ID)

        # --------------------------------------------------
        # DISCOVER SUBCATEGORIES
        # --------------------------------------------------

        print("\nกำลังค้นหาหมวดย่อย...")

        discovered = {}

        deadline = monotonic() + PAGE_TIMEOUT

        stable_checks = 0

        while monotonic() < deadline:

            old_count = len(discovered)

            found = discover_subcategories(

                driver,

                main_key,

                main_url

            )

            for category in found:

                discovered[category["key"]] = category

            if discovered and len(discovered) == old_count:

                stable_checks += 1

            else:

                stable_checks = 0

            if stable_checks >= 3:

                break

            sleep(1)

        categories = list(

            discovered.values()

        )

        if not categories:

            print("ไม่พบหมวดย่อย")

            command = input(

                "เก็บจากหมวดหลักแทนหรือไม่ (y/n): "

            ).strip().lower()

            if command != "y":

                reason = "ไม่พบหมวดย่อย"

                return

            categories = [{

                "name": "หมวดหลัก",

                "url": main_url,

                "key": main_key

            }]

        print("\n" + "=" * 65)

        print("หมวดย่อยที่ตรวจพบ")

        print("=" * 65)

        for index, category in enumerate(

            categories,

            start=1

        ):

            print(

                f"{index}. {category['name']}"

            )

            print(

                category["url"]

            )

        print(

            "\nจำนวนหมวด:",

            len(categories)

        )

        command = input(

            "Enter = เริ่มเก็บทุกหมวด | "

            "q = ยกเลิก: "

        ).strip().lower()

        if command != "":

            reason = "ผู้ใช้ยกเลิก"

            return

        # --------------------------------------------------
        # CATEGORY QUEUE
        # --------------------------------------------------

        queue = categories.copy()

        queued_keys = {

            category["key"]

            for category in queue

        }

        index = 0

        while index < len(queue):

            category = queue[index]

            before_count = len(raw_rows)

            print("\n" + "=" * 65)

            print(

                f"หมวดที่ {index + 1}/{len(queue)}"

            )

            print(category["name"])

            print("=" * 65)

            try:

                ensure_access(

                    driver,

                    driver.current_url

                )

                driver.get(

                    category["url"]

                )

                ensure_access(

                    driver,

                    category["url"]

                )

                # ค้นหาหมวดย่อยเพิ่มเติม

                found_children = discover_subcategories(

                    driver,

                    category["key"],

                    category["url"]

                )

                for child in found_children:

                    if child["key"] in queued_keys:

                        continue

                    queue.append(child)

                    queued_keys.add(

                        child["key"]

                    )

                    print(

                        "พบหมวดย่อยเพิ่มเติม:",

                        child["name"]

                    )

                # รอให้หน้าสินค้าโหลด

                ready_page = wait_listing(

                    driver,

                    category["url"]

                )

                if not ready_page:

                    category_results.append({

                        "name": category["name"],

                        "count": 0,

                        "last_page": 0,

                        "status": "ไม่พบการ์ดสินค้า",

                        "complete": False

                    })

                    save_excel_callback()

                    index += 1

                    continue

                # ค้นหาหมวดย่อยอีกครั้ง
                # หลังรายการสินค้าพร้อม

                for child in discover_subcategories(

                    driver,

                    category["key"],

                    category["url"]

                ):

                    if child["key"] not in queued_keys:

                        queue.append(child)

                        queued_keys.add(

                            child["key"]

                        )

                # เก็บสินค้าทุกหน้าที่ตรวจสอบได้

                result = collect_category(

                    driver,

                    category,

                    raw_rows,

                    checkpoint,

                    save_excel_callback

                )

                category_results.append(result)

            except StopCollection as error:

                category_results.append({

                    "name": category["name"],

                    "count":

                        len(raw_rows) - before_count,

                    "last_page":

                        max(

                            (

                                row["page"]

                                for row in raw_rows[before_count:]

                            ),

                            default=0

                        ),

                    "status": str(error),

                    "complete": False

                })

                raise

            save_excel_callback()

            index += 1

        # --------------------------------------------------
        # FINAL CATEGORY STATUS
        # --------------------------------------------------

        if category_results and all(

            item.get("complete")

            for item in category_results

        ):

            reason = (

                "เก็บครบหน้าที่ตรวจสอบได้ "

                "ทุกหมวดที่ค้นพบ"

            )

        else:

            reason = (

                "จบการประมวลผลหมวดที่ค้นพบ "

                "แต่ยังยืนยันไม่ได้ว่าเก็บครบทุกหน้า"

            )

    # ------------------------------------------------------
    # ERROR HANDLING
    # ------------------------------------------------------

    except StopCollection as error:

        reason = str(error)

        print(

            "\n[STOP]",

            reason

        )

    except KeyboardInterrupt:

        reason = "ผู้ใช้กด Ctrl+C"

        print("\nกำลังบันทึกข้อมูล")

    except TimeoutException:

        reason = "เว็บไซต์โหลดเกินเวลาที่กำหนด"

        print(reason)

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

                reason,

                category_results

            )

            unique_products = {

                (

                    row["shop_id"],

                    row["item_id"]

                )

                for row in raw_rows

            }

            total = len(raw_rows)

            print("\n" + "=" * 65)

            print("ผลการเก็บข้อมูล MAIN5 V2")

            print("=" * 65)

            print(

                "หมวดหลัก:",

                MAIN_CATEGORY

            )

            print(

                "จำนวนแถวทั้งหมด:",

                total

            )

            print(

                "จำนวน Product ID ที่แตกต่างกัน:",

                len(unique_products)

            )

            print(

                "จำนวนหมวดที่ประมวลผล:",

                len(category_results)

            )

            fields = [

                ("มีชื่อสินค้า", "name"),

                ("มีลิงก์สินค้า", "url"),

                ("มีราคา", "price"),

                ("มีคำอธิบาย", "description"),

                ("มีลิงก์รูปภาพ", "image_urls"),

                ("มี Brand", "brand"),

                ("มี Category", "category")

            ]

            for label, field in fields:

                count = sum(

                    bool(row.get(field))

                    for row in raw_rows

                )

                percent = (

                    count / total * 100

                    if total else 0

                )

                print(

                    f"{label}: "

                    f"{count}/{total} "

                    f"({percent:.2f}%)"

                )

            print(

                "จำนวน URL รูปภาพ:",

                sum(

                    len(row.get("image_urls", []))

                    for row in raw_rows

                )

            )

            print(

                "ข้อมูลครบทุกช่อง:",

                sum(

                    row.get("status") == "Complete"

                    for row in raw_rows

                )

            )

            print("\nผลแยกตามหมวด")

            for item in category_results:

                print("-" * 50)

                print(

                    "หมวด:",

                    item["name"]

                )

                print(

                    "จำนวนแถว:",

                    item["count"]

                )

                print(

                    "หน้าล่าสุด:",

                    item.get("last_page", "")

                )

                print(

                    "สถานะ:",

                    item["status"]

                )

                print(

                    "ยืนยันครบทุกหน้า:",

                    "Yes"

                    if item.get("complete")

                    else "No"

                )

            print("\nสถานะสุดท้าย:", reason)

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

            PAUSE_SAVE_CALLBACK = None

            if driver is not None:

                try:

                    driver.quit()

                except WebDriverException:

                    pass

        print("\nจบการทำงานของโปรแกรม")


# ==========================================================
# 46. RUN PROGRAM
# ==========================================================

if __name__ == "__main__":

    main()
