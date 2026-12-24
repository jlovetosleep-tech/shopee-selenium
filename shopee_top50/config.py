"""Settings: paths, main categories, timeouts, selectors and shared patterns."""

import re

from datetime import datetime
from pathlib import Path
from uuid import uuid4


# ==========================================================
# 1. CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent.parent

OUTPUT_DIR = BASE_DIR / "shopee_main_bestsellers_output"
SAVED_PAGES_DIR = BASE_DIR / "shopee_saved_pages"
CHROME_PROFILE = BASE_DIR / "shopee_schedule_chrome_profile"
TELEGRAM_SERVICE = "Shopee Top 50 Telegram"
TELEGRAM_ACCOUNT = "collector"

TOP_PER_CATEGORY = 50
PRODUCTS_PER_BATCH = 20
BATCH_PAUSE_SECONDS = 3 * 60
DETAIL_REUSE_DAYS = 7  # --details does not reopen a product read within this period.

COMPUTERS_CATEGORY_ID = "11044958"
# หมวดหลักของ Shopee ตามลำดับที่เก็บ
MAIN_CATEGORIES = (
    ("11044959", "ความงามและของใช้ส่วนตัว", "https://shopee.co.th/ความงามและของใช้ส่วนตัว-cat.11044959"),
    ("11044942", "กลุ่มผลิตภัณฑ์เพื่อสุขภาพ", "https://shopee.co.th/กลุ่มผลิตภัณฑ์เพื่อสุขภาพ-cat.11044942"),
    ("11044945", "เสื้อผ้าแฟชั่นผู้ชาย", "https://shopee.co.th/เสื้อผ้าแฟชั่นผู้ชาย-cat.11044945"),
    ("11044944", "เสื้อผ้าแฟชั่นผู้หญิง", "https://shopee.co.th/เสื้อผ้าแฟชั่นผู้หญิง-cat.11044944"),
    ("11044964", "กระเป๋า", "https://shopee.co.th/กระเป๋า-cat.11044964"),
    ("11044949", "รองเท้าผู้ชาย", "https://shopee.co.th/รองเท้าผู้ชาย-cat.11044949"),
    ("11044948", "รองเท้าผู้หญิง", "https://shopee.co.th/รองเท้าผู้หญิง-cat.11044948"),
    ("11044954", "เครื่องประดับ", "https://shopee.co.th/เครื่องประดับ-cat.11044954"),
    ("11044952", "นาฬิกาและแว่นตา", "https://shopee.co.th/นาฬิกาและแว่นตา-cat.11044952"),
    ("11044956", "เครื่องใช้ในบ้าน", "https://shopee.co.th/เครื่องใช้ในบ้าน-cat.11044956"),
    ("11044946", "อุปกรณ์อิเล็กทรอนิกส์", "https://shopee.co.th/Electronics-Accessories-cat.11044946"),
    ("11044951", "มือถือและแท็บเล็ต", "https://shopee.co.th/มือถือ-และ-แท็บเล็ต-cat.11044951"),
    ("11044955", "เครื่องใช้ไฟฟ้าภายในบ้าน", "https://shopee.co.th/เครื่องใช้ไฟฟ้าภายในบ้าน-cat.11044955"),
    ("11044958", "คอมพิวเตอร์และแล็ปท็อป", "https://shopee.co.th/คอมพิวเตอร์และแล็ปท็อป-cat.11044958"),
    ("11044963", "กล้องและอุปกรณ์ถ่ายภาพ", "https://shopee.co.th/กล้องและอุปกรณ์ถ่ายภาพ-cat.11044963"),
    ("11044943", "อาหารและเครื่องดื่ม", "https://shopee.co.th/อาหารและเครื่องดื่ม-cat.11044943"),
    ("11044960", "ของเล่น สินค้าแม่และเด็ก", "https://shopee.co.th/ของเล่น-สินค้าแม่และเด็ก-cat.11044960"),
    ("11044962", "กีฬาและกิจกรรมกลางแจ้ง", "https://shopee.co.th/กีฬาและกิจกรรมกลางแจ้ง-cat.11044962"),
    ("11044947", "สัตว์เลี้ยง", "https://shopee.co.th/สัตว์เลี้ยง-cat.11044947"),
    ("11044961", "เกมและอุปกรณ์เสริม", "https://shopee.co.th/เกมและอุปกรณ์เสริม-cat.11044961"),
    ("11044950", "ยานยนต์", "https://shopee.co.th/ยานยนต์-cat.11044950"),
    ("11044957", "เครื่องเขียน หนังสือ และงานอดิเรก", "https://shopee.co.th/เครื่องเขียน-หนังสือ-และงานอดิเรก-cat.11044957"),
    ("11044953", "ตั๋วและบัตรกำนัล", "https://shopee.co.th/ตั๋วและบัตรกำนัล-cat.11044953"),
    ("11080708", "ช้อปปี้เพย์ใกล้ตัว", "https://shopee.co.th/ช้อปปี้เพย์ใกล้ตัว-cat.11080708"),
)
COMPUTERS_CATEGORY_URL = next(url for key, _, url in MAIN_CATEGORIES if key == COMPUTERS_CATEGORY_ID)


def output_name(category_id, label):
    """File name base for one category, e.g. 11044959_ความงามและของใช้ส่วนตัว.

    Each run of a category overwrites the files with this name:
    <name>.xlsx (Top 50), <name>_raw.xlsx and <name>_checkpoint.json.
    """
    label = re.sub(r'[\\/:*?"<>|]+', "_", str(label)).strip(" .") or "Unknown"
    return f"{category_id}_{label}"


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

# Clicking product options for stock (seconds).
OPTION_CLICK_WAIT = 1.0
OPTION_READ_TIMEOUT = 5.0
MAX_OPTION_COMBINATIONS = 100
PRODUCT_RETRY_WAIT = 10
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
