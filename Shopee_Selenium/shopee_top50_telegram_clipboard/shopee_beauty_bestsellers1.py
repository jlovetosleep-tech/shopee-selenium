
# ==========================================================
# SHOPEE BEAUTY & PERSONAL CARE BESTSELLERS COLLECTOR
# Python + Semi-Automated Selenium
#
# หมวดหลักเท่านั้น: ความงามและของใช้ส่วนตัว (cat.11044959)
# เก็บสินค้าขายดีทุกรายการที่ Shopee แสดง (ไม่จำกัด Top N)
#
# Product Name
# Product URL
# Item ID
# Category (หมวดหลัก)
#
# Auto Scroll
# Auto Pagination (?page=N&sortBy=sales)
# Auto Save
#
# เก็บชุดละ 30 รายการ พัก 5 นาที
# RAW retains occurrences; FILTERED uses Shop ID + Item ID
# อ่านจากหน้ารายการสินค้า ไม่เปิดหน้าสินค้าทีละตัว
# NEW FILE EVERY RUN
# ==========================================================

import argparse
import re
import json
import os
import subprocess
import traceback
import warnings

from dataclasses import dataclass
from datetime import datetime
from getpass import GetPassWarning, getpass
from secrets import token_hex
from pathlib import Path
from time import sleep, monotonic
from urllib.parse import urlsplit, unquote, urlunsplit, parse_qs
from urllib.request import Request, urlopen
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter

from selenium import webdriver
from selenium.webdriver.support.ui import WebDriverWait

from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException,
    StaleElementReferenceException,
    ElementClickInterceptedException,
)


# ==========================================================
# 1. CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

OUTPUT_DIR = BASE_DIR / "shopee_beauty_bestsellers_output"
CHROME_PROFILE = BASE_DIR / "shopee_beauty_chrome_profile"

# ใช้ชื่อเดียวกับไฟล์เดิม เพื่อใช้ Telegram ที่จับคู่ไว้แล้วได้ทันที
TELEGRAM_SERVICE = "Shopee Top 50 Telegram"
TELEGRAM_ACCOUNT = "collector"

MAX_PRODUCTS = 0                 # 0 = เก็บสินค้าขายดีทุกรายการที่ Shopee แสดง
MAX_PAGES = 0                    # 0 = ไม่จำกัดจำนวนหน้า
PRODUCTS_PER_BATCH = 30          # เก็บชุดละ 30 รายการ
BATCH_PAUSE_SECONDS = 5 * 60     # พัก 5 นาทีระหว่างชุด

# หมวดหลักเท่านั้น (ไม่มีหมวดย่อย)
CATEGORY_ID = "11044959"
CATEGORY_LABEL = "ความงามและของใช้ส่วนตัว"
CATEGORY_URL = "https://shopee.co.th/ความงามและของใช้ส่วนตัว-cat.11044959"


OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

RUN_ID = (
    datetime.now().strftime("%Y%m%d_%H%M%S")
    + "_"
    + uuid4().hex[:6]
)

PAGE_TIMEOUT = 20
SCROLL_PAUSE = 2
BOTTOM_CHECKS = 5
MAX_SCROLLS_PER_PAGE = 300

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
    return " ".join(str(value).split())


# ==========================================================
# 4. PRODUCT URL PARSER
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
# 5. CATEGORY URL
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


# ==========================================================
# 6. PRODUCT NAME FROM LISTING CARD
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

READ_PAGE_JS = FIND_BESTSELLER_CONTROL_JS + r"""
    const root = document.scrollingElement || document.documentElement;
    const active = document.querySelector(
        '.shopee-page-controller [aria-current="page"], ' +
        '.shopee-page-controller .shopee-button-solid--primary, ' +
        '.shopee-mini-page-controller__current'
    );
    const captcha = Array.from(document.querySelectorAll(
        'iframe[src*="captcha"], iframe[src*="challenge"], ' +
        '[id*="captcha"] canvas, [class*="captcha"] canvas, ' +
        '[id*="captcha"] [role="slider"], [class*="captcha"] [role="slider"]'
    )).some(e => e.getClientRects().length > 0);

    const controls = sortControls();
    const bestseller = controls.find(node => bestsellerLabel.test(sortText(node)));
    const sortBox = bestseller?.getBoundingClientRect();
    const activeControls = controls.filter(node => {
        if (sortBox && Math.abs(node.getBoundingClientRect().top - sortBox.top) > 12) return false;
        return selectedControl(node);
    });
    const otherSelected = activeControls.some(node => !bestsellerLabel.test(sortText(node)));
    const selected = !otherSelected && activeControls.some(node => bestsellerLabel.test(sortText(node)));

    const cardSelector = '.shopee-search-item-result__item, [data-sqe="item"], ' +
        '[data-itemid][data-shopid], [data-item-id][data-shop-id]';
    const gridSelector = '.shopee-search-item-result__items, ' + cardSelector;

    const links = Array.from(document.querySelectorAll(
        'a[href], [data-href], [data-itemid][data-shopid], [data-item-id][data-shop-id]'
    )).map(node => {
        const card = node.closest(cardSelector) || node;
        const itemId = node.dataset?.itemid || node.dataset?.itemId || '';
        const shopId = node.dataset?.shopid || node.dataset?.shopId || '';
        const realLink = node.getAttribute('href') || node.getAttribute('data-href');
        let url = '';
        try {
            if (realLink) url = new URL(realLink, location.href).href;
        } catch {
            // An invalid link can still have explicit product IDs on its card.
        }
        const box = node.getBoundingClientRect();
        const img = card.querySelector('img[alt]');
        return {
            url: url,
            canonical: /^[0-9]+$/.test(shopId) && /^[0-9]+$/.test(itemId)
                ? location.origin + '/product/' + shopId + '/' + itemId : '',
            in_grid: Boolean(node.closest(gridSelector)),
            above_sort: Boolean(box.width > 0 && box.height > 0 && sortBox && box.bottom <= sortBox.bottom),
            title: node.getAttribute('title') || card.getAttribute('title') || '',
            alt: img ? (img.getAttribute('alt') || '') : '',
            text: card.innerText || ''
        };
    });

    return JSON.stringify({
        url: location.href,
        title: document.title,
        text: (document.body?.innerText || '').slice(0, 12000),
        captcha: captcha,
        bestseller_selected: selected,
        other_sort_selected: otherSelected,
        bestseller_control_found: Boolean(bestseller),
        active_page: active?.textContent.trim() || '',
        at_bottom: root.scrollTop + root.clientHeight >= root.scrollHeight - 5,
        links: links
    });
"""


def read_page(driver):
    page = json.loads(driver.execute_script(READ_PAGE_JS))

    page["anchor_count"] = len(page["links"])
    recognized = []
    for item in page["links"]:
        url = item["url"]
        key = product_key(url)
        if not key:
            url = item.get("canonical", "")
            key = product_key(url)
        if key:
            recognized.append((item, url, key))
    page["recognized_link_count"] = len(recognized)

    # ตัดการ์ดโฆษณา/แบนเนอร์ที่อยู่เหนือแถบเรียงลำดับ
    if category_ids(page["url"]):
        recognized = [entry for entry in recognized
                      if entry[0]["in_grid"] or not entry[0]["above_sort"]]

    page["product_links"] = [
        {
            "url": url,
            "shop_id": key[0],
            "item_id": key[1],
            "name": listing_name(item),
        }
        for item, url, key in recognized
    ]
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
# 9. BESTSELLER SORT
# ==========================================================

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


# ==========================================================
# 10. WAIT FOR NEXT PAGE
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
        if current_links and navigation_changed and current_links != previous_links:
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
# 11. CREATE PRODUCT ROW
# ==========================================================

def update_status(row):
    row["status"] = "Complete" if row.get("name") else "Missing: name"


def create_row(item, source_url, page_number, *, duplicate=False):
    row = {
        "name": item.get("name", ""),
        "url": f"https://shopee.co.th/product/{item['shop_id']}/{item['item_id']}",
        "original_url": item["url"],
        "shop_id": item["shop_id"],
        "item_id": item["item_id"],
        "category": CATEGORY_LABEL,
        "category_id": CATEGORY_ID,
        "page": page_number,
        "source_url": source_url,
        "sort_mode": "bestseller",
        "occurrence": "Duplicate" if duplicate else "First",
        "datetime": now(),
    }
    update_status(row)
    return row


# ==========================================================
# 12. CHECKPOINT
# ==========================================================

def save_checkpoint(rows, path):
    temp = path.with_suffix(".tmp")
    temp.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    temp.replace(path)


# ==========================================================
# 13. SAFE EXCEL TEXT
# ==========================================================

def safe_text(value):
    if value is None:
        return ""
    if not isinstance(value, str):
        return value
    value = ILLEGAL_CHARACTERS_RE.sub("", value)[:32766]
    if value.startswith(("=", "+", "-", "@")):
        value = "'" + value
    return value


# ==========================================================
# 14. WRITE EXCEL SHEET
# ==========================================================

MAIN_HEADERS = ("ลำดับขายดี", "ชื่อสินค้า", "ลิงก์สินค้า", "รหัสสินค้า", "หมวดหมู่")
DETAIL_HEADERS = ("หน้า", "Shop ID", "Source Page URL", "Occurrence", "Data Status", "DateTime")


def write_sheet(sheet, rows, *, details=False):
    headers = list(MAIN_HEADERS) + (list(DETAIL_HEADERS) if details else [])
    sheet.append(headers)

    for number, row in enumerate(rows, start=1):
        values = [
            row.get("bestseller_rank", number),
            row.get("name", ""),
            row.get("url", ""),
            row.get("item_id", ""),
            row.get("category", ""),
        ]
        if details:
            values += [
                row.get("page", ""),
                row.get("shop_id", ""),
                row.get("source_url", ""),
                row.get("occurrence", ""),
                row.get("status", ""),
                row.get("datetime", ""),
            ]
        sheet.append([safe_text(value) for value in values])

        excel_row = sheet.max_row
        if row.get("url"):
            cell = sheet.cell(row=excel_row, column=3)
            cell.hyperlink = row["url"]
            cell.style = "Hyperlink"
        for cell in sheet[excel_row]:
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column == 2)

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="305496")

    widths = [12, 70, 50, 18, 28] + ([8, 16, 70, 14, 18, 22] if details else [])
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    sheet.freeze_panes = "C2"
    sheet.auto_filter.ref = sheet.dimensions


# ==========================================================
# 15. SAFE SAVE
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
        return None
    finally:
        book.close()


# ==========================================================
# 16. SAVE RAW / FILTERED
# ==========================================================

def unique_products(raw_rows):
    """รายการไม่ซ้ำ (Shop ID + Item ID) เรียงตามลำดับที่ Shopee แสดงครั้งแรก"""
    products = {}
    for row in raw_rows:
        key = (str(row["shop_id"]), str(row["item_id"]))
        if key not in products:
            products[key] = dict(row)
        elif not products[key].get("name") and row.get("name"):
            products[key]["name"] = row["name"]
    result = []
    for rank, row in enumerate(products.values(), start=1):
        row["bestseller_rank"] = rank
        update_status(row)
        result.append(row)
    return result


def save_results(raw_rows, run_id, reason):
    unique_rows = unique_products(raw_rows)
    duplicates = [row for row in raw_rows if row.get("occurrence") == "Duplicate"]
    missing_name = [row for row in unique_rows if not row.get("name")]

    path = OUTPUT_DIR / f"beauty_bestsellers_all_{run_id}.xlsx"
    book = Workbook()

    products = book.active
    products.title = "สินค้าขายดีทั้งหมด"
    write_sheet(products, unique_rows)

    write_sheet(book.create_sheet("Missing name"), missing_name, details=True)
    write_sheet(book.create_sheet("Duplicates"), duplicates, details=True)
    write_sheet(book.create_sheet("Raw Products"), raw_rows, details=True)

    summary = book.create_sheet("Summary")
    summary.append(["รายการ", "ค่า"])
    summary.append(["หมวดหลัก", f"{CATEGORY_LABEL} ({CATEGORY_ID})"])
    summary.append(["สินค้าขายดี (ไม่ซ้ำ)", len(unique_rows)])
    summary.append(["แถวในชีต Raw Products (รวมรายการซ้ำ)", len(raw_rows)])
    summary.append(["รายการซ้ำส่วนเกินใน Raw", len(duplicates)])
    summary.append(["ไม่มีชื่อสินค้า (ใช้เมนู --menu ข้อ 2 เติมได้)", len(missing_name)])
    summary.append(["จำนวนหน้าที่เก็บ", len({row.get("page") for row in raw_rows})])
    summary.append(["เก็บชุดละ / พัก", f"{PRODUCTS_PER_BATCH} รายการ / {BATCH_PAUSE_SECONDS // 60} นาที"])
    summary.append(["ตัดสินค้าซ้ำ", "Shop ID + Item ID (ชีต Raw Products เก็บทุกรายการ)"])
    summary.append(["สถานะ", reason])
    summary.append(["บันทึกเมื่อ", now()])
    for cell in summary[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="305496")
    summary.column_dimensions["A"].width = 45
    summary.column_dimensions["B"].width = 65

    saved = safe_save(book, path)
    return (saved or path), bool(saved)


# ==========================================================
# 17. MAIN PROGRAM
# ==========================================================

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
        driver.get(sales_sorted_url(CATEGORY_URL, 0))
        print(f"เข้าสู่ระบบ Shopee ใน Chrome หน้าต่างนี้หากระบบขอ แล้วกลับมาที่หมวด{CATEGORY_LABEL}")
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


class BatchProgress:
    """นับสินค้าใหม่ และพักก่อนเริ่มสินค้าตัวแรกของชุดถัดไป
    (ไม่พักหลังชุดสุดท้าย ถ้าไม่มีสินค้าเหลือแล้ว)"""

    def __init__(self, save_callback):
        self.count = 0
        self.pause_due = False
        self.save_callback = save_callback

    def before_new_product(self):
        if not self.pause_due:
            return
        self.pause_due = False
        minutes = BATCH_PAUSE_SECONDS // 60
        message = f"เก็บสินค้าขายดีแล้ว {self.count} รายการ พัก {minutes} นาที"
        self.save_callback(message)
        print(f"\n[BATCH PAUSE] {message}", flush=True)
        sleep(BATCH_PAUSE_SECONDS)
        print("[BATCH RESUME] เริ่มเก็บชุดถัดไป", flush=True)

    def after_new_product(self):
        self.count += 1
        if self.count % PRODUCTS_PER_BATCH == 0:
            self.pause_due = True

    @property
    def limit_reached(self):
        return bool(MAX_PRODUCTS) and self.count >= MAX_PRODUCTS


def main(*, raw_rows, run_id):

    print("=" * 60)
    print("Shopee Bestsellers — ความงามและของใช้ส่วนตัว (หมวดหลัก)")
    print("Python + Semi-Automated Selenium")
    print("ชื่อสินค้า / ลิงก์สินค้า / รหัสสินค้า / หมวดหมู่")
    print("เก็บสินค้าขายดีทุกรายการ" if not MAX_PRODUCTS else f"เก็บสูงสุด {MAX_PRODUCTS} รายการ")
    print(f"เก็บชุดละ {PRODUCTS_PER_BATCH} รายการ พัก {BATCH_PAUSE_SECONDS // 60} นาทีระหว่างชุด")
    print("=" * 60)

    seen = set()
    driver = None
    page_number = 1
    reason = "จบการทำงาน"
    collection_finished = False
    filtered_path, filtered_saved = None, False

    checkpoint_path = OUTPUT_DIR / f"beauty_bestsellers_checkpoint_{run_id}.json"

    def checkpoint():
        save_checkpoint(raw_rows, checkpoint_path)

    def save_excel_callback(status="กำลังเก็บข้อมูล"):
        checkpoint()
        save_results(raw_rows, run_id, status)

    batch = BatchProgress(save_excel_callback)

    try:
        print("\nกำลังเปิด Chrome...", flush=True)
        driver = open_collector_browser()

        start_url = sales_sorted_url(CATEGORY_URL, 0)
        driver.get(start_url)
        page = ensure_access(driver, start_url)
        if category_ids(page["url"]) != (CATEGORY_ID,):
            # Shopee can return to its home page after a manual sign-in.
            driver.get(start_url)
            page = ensure_access(driver, start_url)
            if category_ids(page["url"]) != (CATEGORY_ID,):
                raise StopCollection(f"ยังยืนยันหน้าหมวด {CATEGORY_LABEL} ไม่ได้: {CATEGORY_URL}")

        source_url = clean_category_url(page["url"])
        print(f"\n===== หมวดหลัก: {CATEGORY_LABEL} ({CATEGORY_ID}) =====", flush=True)
        manual_sort = select_bestseller_sort(driver, source_url)

        completed_pages = set()

        while True:

            if MAX_PAGES and page_number > MAX_PAGES:
                reason = f"เก็บครบ {MAX_PAGES} หน้าตามที่ตั้งไว้"
                break

            page = ensure_access(driver)
            signature = (page["url"], page["active_page"])
            if signature in completed_pages:
                reason = "พบหน้าผลการค้นหาเดิมซ้ำ"
                break
            completed_pages.add(signature)

            print("\n" + "=" * 60)
            print(f"กำลังรวบรวมสินค้าหน้า {page_number}", flush=True)
            print("=" * 60)

            listing_url = page["url"]
            page_rows = {}           # สินค้าที่เจอในหน้านี้ (ป้องกันนับ DOM เดิมซ้ำ)
            bottom_checks = 0
            reached_bottom = False

            for scroll in range(MAX_SCROLLS_PER_PAGE):
                if not bestseller_sort_valid(page, listing_url, manual_sort):
                    raise StopCollection(f"หลุดจากแท็บสินค้าขายดีของหมวด {CATEGORY_LABEL}")

                added = 0
                changed = False

                for item in page["product_links"]:
                    key = (item["shop_id"], item["item_id"])

                    if key in page_rows:
                        # เติมชื่อที่โหลดภายหลัง
                        row = page_rows[key]
                        if not row["name"] and item["name"]:
                            row["name"] = item["name"]
                            update_status(row)
                            changed = True
                        continue

                    if key in seen:
                        # สินค้าที่เคยเจอในหน้าก่อน: เก็บไว้ใน Raw แต่ไม่นับซ้ำ
                        row = create_row(item, listing_url, page_number, duplicate=True)
                        raw_rows.append(row)
                        page_rows[key] = row
                        changed = True
                        continue

                    batch.before_new_product()
                    row = create_row(item, listing_url, page_number)
                    raw_rows.append(row)
                    page_rows[key] = row
                    seen.add(key)
                    batch.after_new_product()
                    added += 1
                    changed = True

                    if batch.limit_reached:
                        break

                if changed:
                    checkpoint()

                print(f"หน้า {page_number} | Scroll {scroll + 1} | เพิ่ม {added} | "
                      f"สินค้าขายดีรวม {batch.count}", flush=True)

                if batch.limit_reached:
                    break

                if page["at_bottom"] and added == 0:
                    bottom_checks += 1
                else:
                    bottom_checks = 0
                if bottom_checks >= BOTTOM_CHECKS:
                    reached_bottom = True
                    break

                driver.execute_script("window.scrollBy(0, Math.floor(window.innerHeight * 0.85));")
                sleep(SCROLL_PAUSE)
                page = ensure_access(driver, listing_url)

            if batch.limit_reached:
                reason = f"เก็บครบ {MAX_PRODUCTS} รายการตามที่ตั้งไว้"
                break

            if not page_rows:
                reason = f"ไม่พบสินค้าในหน้า {page_number}"
                break

            save_excel_callback()
            print(f"\nเก็บข้อมูลหน้า {page_number} เรียบร้อย | สินค้าขายดีรวม {batch.count}")

            if not reached_bottom:
                reason = "เลื่อนถึงขีดจำกัดก่อนท้ายหน้า"
                break

            # หน้าถัดไปผ่าน URL (?page=N&sortBy=sales) ไม่ต้องหาปุ่ม
            previous = ensure_access(driver)
            next_url = sales_sorted_url(source_url, page_number)
            print(f"กำลังเปิดหน้า {page_number + 1}...", flush=True)
            driver.get(next_url)
            if wait_for_next_page(driver, previous, manual_sort) is None:
                reason = "ถึงหน้าสุดท้าย (ไม่พบสินค้าในหน้าถัดไป)"
                break

            page_number += 1

        collection_finished = True
        reason = f"จบการเก็บหมวด {CATEGORY_LABEL}: {reason}"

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

            unique_rows = unique_products(raw_rows)
            print("\n" + "=" * 60)
            print("ผลการเก็บข้อมูล")
            print("=" * 60)
            print("Raw:", len(raw_rows))
            print("สินค้าขายดี (ไม่ซ้ำ):", len(unique_rows))
            print(f"มีชื่อสินค้า: {sum(bool(r.get('name')) for r in unique_rows)}/{len(unique_rows)}")
            print("จำนวนหน้า:", page_number)
            print("สถานะ:", reason)
            print("\nEXCEL FILE:")
            print(filtered_path if filtered_saved else "บันทึกไม่สำเร็จ")
            print("\nCHECKPOINT:")
            print(checkpoint_path)
        finally:
            if driver is not None:
                try:
                    driver.quit()
                except WebDriverException:
                    pass
        print("\nจบการทำงานของโปรแกรม")

    return CollectionResult(collection_finished, filtered_saved, len(seen), reason, CATEGORY_LABEL,
                            str(filtered_path) if filtered_saved else "")


def run_collection():
    if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
        return None
    raw_rows = []
    try:
        result = main(raw_rows=raw_rows, run_id=RUN_ID)
    except Exception:
        traceback.print_exc()
        result = CollectionResult(False, False, 0, "บันทึกผลไม่สำเร็จ", CATEGORY_LABEL)
    print(f"ผลรวม {result.product_count} รายการ", flush=True)
    if result.file_path:
        print(f"ไฟล์ Excel: {result.file_path}", flush=True)
    return result


# ==========================================================
# 18. RECOVERY MENU
# ==========================================================

def load_recovery_rows(path):
    rows = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(rows, list) or not rows:
        raise ValueError("Checkpoint ต้องมีรายการสินค้าอย่างน้อย 1 รายการ")
    for number, row in enumerate(rows, 1):
        if not isinstance(row, dict):
            raise ValueError(f"รายการ {number} มีรูปแบบไม่ถูกต้อง")
        key = (str(row.get("shop_id", "")), str(row.get("item_id", "")))
        url = row.get("url")
        if not isinstance(url, str) or product_key(url) != key:
            raise ValueError(f"URL หรือรหัสสินค้าไม่ตรงกันในรายการ {number}")
        if row.get("sort_mode") != "bestseller":
            raise ValueError("กรุณาใช้ Checkpoint จากโหมดเก็บสินค้าขายดี")
    return rows


READ_TITLE_JS = r"""
    const heading = Array.from(document.querySelectorAll('h1'))
        .find(node => node.getClientRects().length && (node.innerText || '').trim());
    if (heading) return heading.innerText.trim();
    const meta = document.querySelector('meta[property="og:title"]');
    return meta ? (meta.content || '').trim() : '';
"""


def read_product_title(driver, url, expected_key):
    """เปิดหน้าสินค้าเพื่ออ่านชื่อ (ใช้เฉพาะเมนูเติมชื่อที่ว่าง)"""
    try:
        driver.get(url)
    except TimeoutException:
        pass
    deadline = monotonic() + PAGE_TIMEOUT
    while monotonic() < deadline:
        started = monotonic()
        page = ensure_access(driver, url)
        if product_key(page["url"]) == expected_key:
            title = clean_text(driver.execute_script(READ_TITLE_JS))
            title = re.sub(r"\s*\|\s*Shopee.*$", "", title, flags=re.I).strip()
            if title and title.casefold() not in GENERIC_TITLES:
                return title
        elapsed = monotonic() - started
        if elapsed > 2:
            deadline += elapsed
        sleep(1.5)
    return ""


def recovery_menu():
    print("\n1. เริ่มเก็บข้อมูลใหม่")
    print("2. เติมชื่อสินค้าที่ว่างจาก Checkpoint (เปิดหน้าสินค้า)")
    print("3. แปลง Checkpoint เป็น Excel แบบออฟไลน์")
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
    if choice not in {"2", "3"}:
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
        if choice == "3":
            return

        pending = [row for row in unique_products(rows) if not row.get("name")]
        print(f"สินค้าที่ยังไม่มีชื่อ {len(pending)} รายการ")
        if not pending:
            reason = "ไม่มีรายการที่ต้องเติมชื่อ"
            return
        if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
            reason = "ยกเลิกการเก็บข้อมูล"
            return

        driver = open_collector_browser()
        driver.get(sales_sorted_url(CATEGORY_URL, 0))
        input("เข้าสู่ระบบด้วยตนเองหากจำเป็น แล้วกด Enter: ")
        ensure_access(driver)

        for number, product in enumerate(pending, 1):
            if number > 1 and (number - 1) % PRODUCTS_PER_BATCH == 0:
                save_checkpoint(rows, target)
                print(f"[BATCH PAUSE] เปิดหน้าสินค้าแล้ว {number - 1} รายการ "
                      f"พัก {BATCH_PAUSE_SECONDS // 60} นาที", flush=True)
                sleep(BATCH_PAUSE_SECONDS)
            print(f"\nกำลังอ่านชื่อสินค้า {number}/{len(pending)}: {product['url']}", flush=True)
            key = (str(product["shop_id"]), str(product["item_id"]))
            name = read_product_title(driver, product["url"], key)
            print("ชื่อสินค้า:", name or "ไม่พบ")
            for row in rows:
                if (str(row["shop_id"]), str(row["item_id"])) == key and name:
                    row["name"] = name
                    update_status(row)
            save_checkpoint(rows, target)
        reason = "เติมชื่อสินค้าที่ว่างเสร็จแล้ว"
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
# 19. TELEGRAM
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


# ==========================================================
# 20. RUN PROGRAM
# ==========================================================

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
        result = CollectionResult(False, False, 0, str(error), CATEGORY_LABEL)
    except KeyboardInterrupt:
        print("\nยกเลิกการเก็บข้อมูล")
        return 130
    except Exception:
        traceback.print_exc()
        result = CollectionResult(False, False, 0, "เริ่มงานไม่สำเร็จ", CATEGORY_LABEL)
    if result is None:
        return 0
    send_collection_result(result)
    return result.exit_code


if __name__ == "__main__":
    raise SystemExit(run_cli())
