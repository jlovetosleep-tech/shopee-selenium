# =====================================================
# Shopee Product Collector
# Python + Playwright + Bright Data Browser API
# =====================================================

import os
import re

from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit, unquote
from uuid import uuid4

from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import sync_playwright


# =====================================================
# 1. CONFIG
# =====================================================

BASE_DIR = Path(__file__).resolve().parent

OUTPUT_DIR = BASE_DIR / "output"

OUTPUT_DIR.mkdir(exist_ok=True)

load_dotenv(BASE_DIR / ".env", override=True)

ENDPOINT = os.getenv("BROWSER_WS")

DEFAULT_CATEGORY = "กล้องและอุปกรณ์ถ่ายภาพ"

DEFAULT_URL = (
    "https://shopee.co.th/"
    "กล้องและอุปกรณ์ถ่ายภาพ-cat.11044963"
)

SHOPEE_HOSTS = {
    "shopee.co.th",
    "www.shopee.co.th"
}

BLOCK_ROUTES = {
    "verify",
    "captcha",
    "challenge",
    "verification",
    "login"
}

BLOCK_WORDS = (
    "access denied",
    "access blocked",
    "too many requests",
    "verify you are human",
    "verify that you are human",
    "ยืนยันว่าคุณไม่ใช่หุ่นยนต์",
    "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ"
)


# =====================================================
# 2. แยก Shop ID และ Item ID
# =====================================================

def product_key(url):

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


# =====================================================
# 3. ตรวจสอบการจำกัดการเข้าถึง
# =====================================================

def stop_reason(page, response):

    if response is None:

        return "ไม่ได้รับ HTTP Response"

    if response.status >= 400:

        return f"HTTP Error: {response.status}"

    parsed = urlsplit(page.url)

    if parsed.hostname not in SHOPEE_HOSTS:

        return "เว็บไซต์เปลี่ยนออกจาก Shopee"

    routes = set(
        parsed.path.lower().split("/")
    )

    if routes.intersection(BLOCK_ROUTES):

        return "พบหน้าตรวจสอบหรือเข้าสู่ระบบ"

    if page.locator(
        "iframe[src*='captcha'], "
        "iframe[src*='hcaptcha.com'], "
        "iframe[src*='challenges.cloudflare.com']"
    ).count():

        return "พบ CAPTCHA"

    text = page.locator("body").inner_text(
        timeout=10000
    ).casefold()

    if any(word in text for word in BLOCK_WORDS):

        return "พบการจำกัดการเข้าถึง"

    if "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม" in text:

        return "เว็บไซต์กำหนดให้เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม"

    return None


# =====================================================
# 4. อ่านข้อมูลสินค้าจาก DOM
# =====================================================

def read_products(page):

    elements = page.locator(
        "a[href]"
    ).evaluate_all(
        """
        elements => elements.map(a => ({
            url: a.href,
            text: a.innerText || "",
            title: a.getAttribute("title") || "",
            aria: a.getAttribute("aria-label") || ""
        }))
        """
    )

    products = []

    for element in elements:

        original_url = element["url"]

        key = product_key(original_url)

        if not key:
            continue

        shop_id, item_id = key

        product_url = (
            f"https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        )

        raw_text = element["text"].strip()

        name = (
            element["title"]
            or element["aria"]
            or ""
        ).strip()

        price_match = re.search(
            r"฿\s*([\d,]+(?:\.\d+)?)",
            raw_text
        )

        price = (
            price_match.group(1)
            if price_match
            else ""
        )

        products.append({
            "name": name,
            "price": price,
            "raw_text": raw_text,
            "original_url": original_url,
            "product_url": product_url,
            "shop_id": shop_id,
            "item_id": item_id
        })

    return products


# =====================================================
# 5. จัดรูปแบบ Excel
# =====================================================

def format_excel(sheet):

    sheet.freeze_panes = "A2"

    sheet.auto_filter.ref = sheet.dimensions

    for cell in sheet[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="4472C4"
        )

    widths = {
        "A": 8,
        "B": 45,
        "C": 15,
        "D": 70,
        "E": 85,
        "F": 20,
        "G": 20,
        "H": 30,
        "I": 22,
        "J": 85,
        "K": 75
    }

    for column, width in widths.items():

        sheet.column_dimensions[column].width = width


# =====================================================
# 6. ป้องกันข้อความจากเว็บถูกอ่านเป็นสูตร Excel
# =====================================================

def safe_text(value):

    if isinstance(value, str):

        if value.startswith(
            ("=", "+", "-", "@")
        ):

            return "'" + value

    return value


# =====================================================
# 7. สร้าง Sheet ข้อมูลสินค้า
# =====================================================

def create_product_sheet(
    workbook,
    sheet_name,
    products,
    category,
    collected_at,
    source_url
):

    sheet = workbook.active

    sheet.title = sheet_name

    sheet.append([
        "No.",
        "Product Name (DOM Attribute)",
        "Price (Displayed)",
        "Product URL",
        "Original URL",
        "Shop ID",
        "Item ID",
        "Category",
        "DateTime",
        "Source URL",
        "Raw Product Text"
    ])

    for number, product in enumerate(
        products,
        start=1
    ):

        sheet.append([
            number,
            safe_text(product["name"]),
            product["price"],
            product["product_url"],
            product["original_url"],
            product["shop_id"],
            product["item_id"],
            category,
            collected_at,
            source_url,
            safe_text(product["raw_text"])
        ])

        cell = sheet.cell(
            row=sheet.max_row,
            column=4
        )

        cell.hyperlink = product["product_url"]

        cell.style = "Hyperlink"

    format_excel(sheet)


# =====================================================
# 8. สร้าง Summary
# =====================================================

def add_summary(
    workbook,
    category,
    target,
    raw_count,
    unique_count,
    filtered_count,
    reason,
    collected_at
):

    sheet = workbook.create_sheet("Summary")

    sheet.append(["รายการ", "ผลลัพธ์"])

    sheet.append(["หมวดหมู่", category])

    sheet.append(["เป้าหมาย", target])

    sheet.append(["ลิงก์ดิบทั้งหมด", raw_count])

    sheet.append(["สินค้าไม่ซ้ำทั้งหมด", unique_count])

    sheet.append([
        "ลิงก์ซ้ำ",
        raw_count - unique_count
    ])

    sheet.append([
        "จำนวนสินค้าที่บันทึก",
        filtered_count
    ])

    sheet.append([
        "จำนวนสินค้าที่ยังขาด",
        max(0, target - filtered_count)
    ])

    sheet.append(["สถานะ", reason])

    sheet.append(["DateTime", collected_at])

    sheet.column_dimensions["A"].width = 40

    sheet.column_dimensions["B"].width = 85

    for cell in sheet[1]:

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="4472C4"
        )


# =====================================================
# 9. บันทึก Raw และ Filtered
# =====================================================

def save_results(
    raw_products,
    unique_products,
    category,
    target,
    reason,
    source_url
):

    collected_at = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    stamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    run_id = f"{stamp}_{uuid4().hex[:6]}"

    raw_path = OUTPUT_DIR / (
        f"shopee_raw_{run_id}.xlsx"
    )

    filtered_path = OUTPUT_DIR / (
        f"shopee_filtered_{run_id}.xlsx"
    )

    filtered_products = list(
        unique_products.values()
    )[:target]

    # RAW EXCEL

    raw_book = Workbook()

    create_product_sheet(
        raw_book,
        "Raw Product Links",
        raw_products,
        category,
        collected_at,
        source_url
    )

    # FILTERED EXCEL

    filtered_book = Workbook()

    create_product_sheet(
        filtered_book,
        "Product Links",
        filtered_products,
        category,
        collected_at,
        source_url
    )

    # SUMMARY

    for book in (raw_book, filtered_book):

        add_summary(
            book,
            category,
            target,
            len(raw_products),
            len(unique_products),
            len(filtered_products),
            reason,
            collected_at
        )

    raw_book.save(raw_path)

    filtered_book.save(filtered_path)

    print("\n" + "=" * 55)

    print("บันทึกข้อมูลเรียบร้อย")

    print("=" * 55)

    print("Raw:", len(raw_products))

    print("Unique:", len(unique_products))

    print(
        f"Filtered: {len(filtered_products)}/{target}"
    )

    print("สถานะ:", reason)

    print("\nไฟล์ Raw:")
    print(raw_path)

    print("\nไฟล์ Filtered:")
    print(filtered_path)


# =====================================================
# 10. โปรแกรมหลัก
# =====================================================

def main():

    if not ENDPOINT:

        print("ไม่พบ BROWSER_WS ใน .env")

        return

    print("=" * 55)

    print("Shopee Product Collector")

    print("Python + Playwright + Bright Data")

    print("=" * 55)

    category = input(
        "ชื่อหมวดหมู่ [Enter = กล้องและอุปกรณ์ถ่ายภาพ]: "
    ).strip() or DEFAULT_CATEGORY

    url = input(
        "URL หมวดหมู่ [Enter = URL หมวดกล้อง]: "
    ).strip() or DEFAULT_URL

    try:

        target = int(
            input(
                "จำนวนสินค้า [100]: "
            ).strip() or "100"
        )

        if target <= 0:
            raise ValueError

    except ValueError:

        print("จำนวนสินค้าต้องเป็นจำนวนเต็มมากกว่า 0")

        return

    parsed = urlsplit(url)

    if (
        parsed.scheme != "https"
        or parsed.hostname not in SHOPEE_HOSTS
    ):

        print("URL ไม่ถูกต้อง")

        return

    permission = input(
        "ได้รับอนุญาตให้เก็บข้อมูลจากหน้านี้หรือไม่ (y/n): "
    ).strip().lower()

    if permission != "y":

        print("ยกเลิกการทำงาน")

        return

    raw_products = []

    unique_products = {}

    reason = "ดำเนินการเสร็จสิ้น"

    source_url = url

    try:

        with sync_playwright() as p:

            print("\nกำลังเชื่อมต่อ Bright Data...")

            browser = p.chromium.connect_over_cdp(
                ENDPOINT,
                timeout=120000
            )

            print("เชื่อมต่อสำเร็จ")

            try:

                page = browser.new_page()

                print("กำลังเปิดหมวดหมู่:", category)

                response = page.goto(
                    url,
                    wait_until="domcontentloaded",
                    timeout=120000
                )

                print(
                    "HTTP Status:",
                    response.status if response else None
                )

                print("Page Title:", page.title())

                print("Current URL:", page.url)

                source_url = page.url

                restricted = stop_reason(
                    page,
                    response
                )

                if restricted:

                    reason = restricted

                    print("หยุดการทำงาน:", reason)

                    page.screenshot(
                        path=str(
                            OUTPUT_DIR / "blocked_page.png"
                        )
                    )

                else:

                    products = read_products(page)

                    for product in products:

                        raw_products.append(product)

                        key = (
                            product["shop_id"],
                            product["item_id"]
                        )

                        if key not in unique_products:

                            unique_products[key] = product

                    if len(unique_products) >= target:

                        reason = "ครบจำนวนที่ต้องการ"

                    elif not raw_products:

                        reason = "ไม่พบลิงก์สินค้าใน DOM"

                    else:

                        reason = (
                            "อ่านข้อมูลหน้าปัจจุบันสำเร็จ "
                            "แต่ยังไม่ครบเป้าหมาย"
                        )

                    print("\nRaw:", len(raw_products))

                    print(
                        "Unique:",
                        len(unique_products)
                    )

                    page.screenshot(
                        path=str(
                            OUTPUT_DIR / "product_page.png"
                        )
                    )

            finally:

                browser.close()

                print("ปิด Browser เรียบร้อย")

    except KeyboardInterrupt:

        reason = "ผู้ใช้หยุดโปรแกรม"

    except Exception as error:

        reason = (
            f"โปรแกรมหยุด: {type(error).__name__}"
        )

        print(reason)

    finally:

        save_results(
            raw_products,
            unique_products,
            category,
            target,
            reason,
            source_url
        )


if __name__ == "__main__":
    main()