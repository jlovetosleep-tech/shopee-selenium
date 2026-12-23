import re
import json
from pathlib import Path
from datetime import datetime
from urllib.parse import urlsplit, unquote
from uuid import uuid4

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException

from bs4 import BeautifulSoup

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE


# ==================================================
# 1. CONFIG
# ==================================================

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

DATABASE_FILE = OUTPUT_DIR / "iphone_database.json"

SEARCH_URL = "https://shopee.co.th/search?keyword=iphone"

PAGE_TIMEOUT = 30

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
    "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ",
    "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม"
)


# ==================================================
# 2. คำที่ใช้คัดกรองสินค้า
# ==================================================

IPHONE_PATTERN = re.compile(
    r"iphone|ไอโฟน|ไอโฟ|ไอ โฟน",
    re.IGNORECASE
)

ACCESSORY_PATTERN = re.compile(
    r"เคส|case\b|ฟิล์ม|film\b|"
    r"กระจกกันรอย|tempered glass|"
    r"สายชาร์จ|หัวชาร์จ|charger\b|"
    r"อะไหล่|แบตเตอรี่|battery\b|"
    r"กล่องเปล่า|dummy|เครื่องจำลอง|"
    r"หน้าจอทดแทน|จอแท้ถอด|"
    r"เมนบอร์ด|mainboard|"
    r"บอร์ดเปล่า|เลนส์กันรอย|"
    r"รับซ่อม|ค่ามัดจำ|เงินดาวน์",
    re.IGNORECASE
)


# ==================================================
# 3. วันและเวลา
# ==================================================

def now():

    return datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )


# ==================================================
# 4. แยก Shop ID และ Item ID
# ==================================================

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

    if not match:

        match = re.search(
            r"-i\.(\d+)\.(\d+)$",
            path
        )

    return match.groups() if match else None


def database_key(shop_id, item_id):

    return f"{shop_id}_{item_id}"


# ==================================================
# 5. โหลดข้อมูลเดิม
# ==================================================

def load_database():

    if not DATABASE_FILE.exists():
        return {}

    try:

        data = json.loads(
            DATABASE_FILE.read_text(
                encoding="utf-8"
            )
        )

        if not isinstance(data, dict):
            raise ValueError("รูปแบบฐานข้อมูลไม่ถูกต้อง")

        print("พบข้อมูลเดิม:", len(data), "รายการ")

        return data

    except (ValueError, OSError):

        raise RuntimeError(
            "อ่านฐานข้อมูลเดิมไม่ได้ "
            "หยุดเพื่อป้องกันข้อมูลสูญหาย"
        )


# ==================================================
# 6. บันทึกฐานข้อมูล
# ==================================================

def save_database(database):

    temp_file = DATABASE_FILE.with_suffix(".tmp")

    temp_file.write_text(
        json.dumps(
            database,
            ensure_ascii=False,
            indent=2
        ),
        encoding="utf-8"
    )

    temp_file.replace(DATABASE_FILE)


# ==================================================
# 7. ตรวจสอบการจำกัดการเข้าถึง
# ==================================================

def check_access(driver):

    parsed = urlsplit(driver.current_url)

    if parsed.hostname not in SHOPEE_HOSTS:

        return "อยู่นอกเว็บไซต์ Shopee"

    routes = set(
        parsed.path.lower().split("/")
    )

    if routes.intersection(BLOCK_ROUTES):

        return "พบหน้าเข้าสู่ระบบหรือหน้าตรวจสอบ"

    if "captcha" in driver.title.casefold():

        return "พบ CAPTCHA"

    bodies = driver.find_elements(
        By.TAG_NAME, "body"
    )

    text = (
        bodies[0].text.casefold()
        if bodies else ""
    )

    if any(word in text for word in BLOCK_WORDS):

        return "พบข้อจำกัดการเข้าถึง"

    frames = driver.find_elements(
        By.CSS_SELECTOR,
        "iframe[src*='captcha'], "
        "iframe[src*='hcaptcha'], "
        "iframe[src*='challenge']"
    )

    if frames:

        return "พบ CAPTCHA หรือ Challenge"

    return None


# ==================================================
# 8. รอหน้าเว็บพร้อม
# ==================================================

def wait_page(driver):

    print("กำลังตรวจสอบหน้าเว็บ...", flush=True)

    try:

        WebDriverWait(driver, PAGE_TIMEOUT).until(
            lambda d: d.execute_script(
                "return document.readyState"
            ) in ("interactive", "complete")
        )

    except TimeoutException:

        return "หน้าเว็บไซต์โหลดไม่สำเร็จ"

    return check_access(driver)


# ==================================================
# 9. คัดกรองชื่อสินค้า
# ==================================================

def classify_product(name):

    if not name:

        return "Review"

    if not IPHONE_PATTERN.search(name):

        return "Not iPhone"

    if ACCESSORY_PATTERN.search(name):

        return "Review"

    # ตรวจสอบชื่อรุ่นของ iPhone

    model = re.search(
        r"(?:iphone|ไอโฟน)\s*"
        r"(?:\d{1,2}|x(?:s|r)?|se|air)",
        name,
        re.IGNORECASE
    )

    if model:

        return "iPhone Candidate"

    return "Review"


# ==================================================
# 10. อ่านลิงก์จากหน้าค้นหา
# ==================================================

def collect_links(driver):

    print("กำลังอ่านลิงก์สินค้า...", flush=True)

    elements = driver.execute_script(
        """
        return Array.from(
            document.querySelectorAll('a[href]')
        ).map(a => ({
            url: a.href,
            text: a.innerText || '',
            title: a.getAttribute('title') || ''
        }));
        """
    )

    rows = []

    for element in elements:

        url = element.get("url", "")

        key = product_key(url)

        if not key:
            continue

        shop_id, item_id = key

        rows.append({
            "name": element.get("title", ""),
            "url": (
                "https://shopee.co.th/product/"
                f"{shop_id}/{item_id}"
            ),
            "original_url": url,
            "price": "",
            "description": "",
            "shop_id": shop_id,
            "item_id": item_id,
            "brand": "Apple (unverified)",
            "category": "โทรศัพท์มือถือ (unverified)",
            "listing_text": element.get("text", ""),
            "source_url": driver.current_url,
            "datetime": now(),
            "classification": "Review",
            "status": "Link collected"
        })

    return rows


# ==================================================
# 11. ค้นหา Product Structured Data
# ==================================================

def find_product(data):

    if isinstance(data, dict):

        types = data.get("@type", [])

        if isinstance(types, str):

            types = [types]

        if isinstance(types, list):

            if "Product" in types:

                return data

        for value in data.values():

            result = find_product(value)

            if result:

                return result

    elif isinstance(data, list):

        for item in data:

            result = find_product(item)

            if result:

                return result

    return None


def read_structured_data(soup):

    scripts = soup.find_all(
        "script",
        type="application/ld+json"
    )

    for script in scripts:

        try:

            data = json.loads(
                script.string or script.get_text()
            )

            result = find_product(data)

            if result:

                return result

        except (ValueError, TypeError):

            continue

    return {}


# ==================================================
# 12. อ่าน Meta Tag
# ==================================================

def get_meta(soup, property_name):

    element = soup.find(
        "meta",
        attrs={"property": property_name}
    )

    if not element:

        element = soup.find(
            "meta",
            attrs={"name": property_name}
        )

    if element:

        return element.get(
            "content", ""
        ).strip()

    return ""


# ==================================================
# 13. อ่านชื่อสินค้า
# ==================================================

def read_name(product, soup):

    name = product.get("name")

    if name:

        return str(name).strip()

    heading = soup.find("h1")

    if heading:

        return heading.get_text(
            " ", strip=True
        )

    return get_meta(soup, "og:title")


# ==================================================
# 14. อ่านราคา
# ==================================================

def read_price(product, soup):

    offers = product.get("offers", {})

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

    if isinstance(offers, list):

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

    meta_price = get_meta(
        soup,
        "product:price:amount"
    )

    return meta_price or ""


# ==================================================
# 15. อ่านคำอธิบายสินค้า
# ==================================================

def read_description(product, soup):

    description = product.get("description")

    if description:

        return BeautifulSoup(
            str(description),
            "html.parser"
        ).get_text("\n", strip=True)

    headings = {
        "รายละเอียดสินค้า",
        "คำอธิบายสินค้า",
        "Product Description"
    }

    for element in soup.find_all(
        ["h1", "h2", "h3", "h4"]
    ):

        text = element.get_text(
            " ", strip=True
        )

        if text not in headings:

            continue

        sibling = element.find_next_sibling()

        if sibling:

            description = sibling.get_text(
                "\n", strip=True
            )

            if description:

                return description

    return ""


# ==================================================
# 16. อ่านรายละเอียดสินค้าทั้งหมด
# ==================================================

def extract_details(driver, row):

    current_key = product_key(
        driver.current_url
    )

    expected_key = (
        row["shop_id"],
        row["item_id"]
    )

    if current_key != expected_key:

        row["status"] = "Product URL mismatch"

        return row

    soup = BeautifulSoup(
        driver.page_source,
        "html.parser"
    )

    product = read_structured_data(soup)

    name = read_name(product, soup)
    price = read_price(product, soup)
    description = read_description(product, soup)

    if name:
        row["name"] = name

    if price:
        row["price"] = price

    if description:
        row["description"] = description

    row["classification"] = classify_product(name)

    brand = product.get("brand")

    if isinstance(brand, dict):

        brand = brand.get("name")

    if isinstance(brand, str) and brand:

        row["brand"] = brand

        if brand.casefold() not in {
            "apple", "แอปเปิล"
        }:

            row["classification"] = "Review"

    missing = []

    for field in (
        "name",
        "price",
        "description"
    ):

        if not row[field]:

            missing.append(field)

    row["status"] = (
        "Missing: " + ", ".join(missing)
        if missing
        else "Complete"
    )

    row["datetime"] = now()

    return row


# ==================================================
# 17. เติมข้อมูลที่ยังขาด
# ==================================================

def update_database(database, row):

    key = database_key(
        row["shop_id"],
        row["item_id"]
    )

    if key not in database:

        database[key] = row.copy()

        return

    old = database[key]

    for field in (
        "name",
        "price",
        "description",
        "brand"
    ):

        if row.get(field):

            old[field] = row[field]

    for field in (
        "classification",
        "status",
        "datetime",
        "original_url",
        "source_url"
    ):

        old[field] = row.get(field, "")

    missing = [
        field
        for field in ("name", "price", "description")
        if not old.get(field)
    ]

    old["status"] = (
        "Missing: " + ", ".join(missing)
        if missing
        else "Complete"
    )


# ==================================================
# 18. เตรียมข้อความสำหรับ Excel
# ==================================================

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


# ==================================================
# 19. สร้าง Sheet
# ==================================================

def write_sheet(sheet, rows):

    sheet.append([
        "No.",
        "Product Name",
        "Product URL",
        "Price",
        "Product Description",
        "Shop ID",
        "Item ID",
        "Brand",
        "Category",
        "Original URL",
        "Source URL",
        "DateTime",
        "Classification",
        "Data Status"
    ])

    for number, row in enumerate(rows, start=1):

        values = [
            number,
            row.get("name", ""),
            row.get("url", ""),
            row.get("price", ""),
            row.get("description", ""),
            row.get("shop_id", ""),
            row.get("item_id", ""),
            row.get("brand", ""),
            row.get("category", ""),
            row.get("original_url", ""),
            row.get("source_url", ""),
            row.get("datetime", ""),
            row.get("classification", ""),
            row.get("status", "")
        ]

        sheet.append([
            safe_text(value)
            for value in values
        ])

        cell = sheet.cell(
            row=sheet.max_row,
            column=3
        )

        cell.hyperlink = row.get("url", "")
        cell.style = "Hyperlink"

        sheet.cell(
            row=sheet.max_row,
            column=5
        ).alignment = Alignment(
            wrap_text=True,
            vertical="top"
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

    widths = {
        "A": 8,
        "B": 55,
        "C": 65,
        "D": 20,
        "E": 90,
        "F": 20,
        "G": 20,
        "H": 20,
        "I": 25,
        "J": 75,
        "K": 75,
        "L": 25,
        "M": 25,
        "N": 35
    }

    for column, width in widths.items():

        sheet.column_dimensions[
            column
        ].width = width

    sheet.freeze_panes = "A2"

    sheet.auto_filter.ref = sheet.dimensions


# ==================================================
# 20. บันทึก Excel
# ==================================================

def save_excel(raw_rows, database, run_id, reason):

    all_rows = list(database.values())

    iphone_rows = [
        row for row in all_rows
        if row.get("classification")
        == "iPhone Candidate"
    ]

    review_rows = [
        row for row in all_rows
        if row.get("classification")
        == "Review"
    ]

    excluded_rows = [
        row for row in all_rows
        if row.get("classification")
        == "Not iPhone"
    ]

    raw_path = OUTPUT_DIR / (
        f"iphone_raw_{run_id}.xlsx"
    )

    filtered_path = OUTPUT_DIR / (
        f"iphone_filtered_{run_id}.xlsx"
    )

    # ------------------------------
    # RAW
    # ------------------------------

    raw_book = Workbook()

    raw_sheet = raw_book.active
    raw_sheet.title = "Raw Products"

    write_sheet(raw_sheet, raw_rows)

    raw_book.save(raw_path)

    # ------------------------------
    # FILTERED
    # ------------------------------

    filtered_book = Workbook()

    sheet = filtered_book.active
    sheet.title = "iPhone Products"

    write_sheet(sheet, iphone_rows)

    review_sheet = filtered_book.create_sheet(
        "Review"
    )

    write_sheet(review_sheet, review_rows)

    excluded_sheet = filtered_book.create_sheet(
        "Excluded"
    )

    write_sheet(excluded_sheet, excluded_rows)

    summary = filtered_book.create_sheet(
        "Summary"
    )

    complete = sum(
        row.get("status") == "Complete"
        for row in iphone_rows
    )

    summary.append(["รายการ", "จำนวน"])

    summary.append([
        "ลิงก์ดิบรอบปัจจุบัน",
        len(raw_rows)
    ])

    summary.append([
        "ข้อมูลไม่ซ้ำสะสมทั้งหมด",
        len(database)
    ])

    summary.append([
        "คาดว่าเป็นโทรศัพท์ iPhone",
        len(iphone_rows)
    ])

    summary.append([
        "ข้อมูลครบถ้วน",
        complete
    ])

    summary.append([
        "ต้องตรวจสอบเพิ่มเติม",
        len(review_rows)
    ])

    summary.append([
        "ไม่ใช่ iPhone",
        len(excluded_rows)
    ])

    summary.append(["สถานะ", reason])

    summary.column_dimensions["A"].width = 40
    summary.column_dimensions["B"].width = 70

    filtered_book.save(filtered_path)

    return raw_path, filtered_path


# ==================================================
# 21. โปรแกรมหลัก
# ==================================================

def main():

    print("=" * 60)

    print("Shopee iPhone Product Collector")

    print("Python + Semi-Automated Selenium")

    print("=" * 60)

    database = load_database()

    raw_rows = []

    processed_this_run = set()

    run_id = (
        datetime.now().strftime("%Y%m%d_%H%M%S")
        + "_"
        + uuid4().hex[:6]
    )

    driver = None

    reason = "ผู้ใช้จบการทำงาน"

    try:

        options = webdriver.ChromeOptions()

        options.page_load_strategy = "eager"

        driver = webdriver.Chrome(
            options=options
        )

        driver.maximize_window()

        driver.set_page_load_timeout(
            PAGE_TIMEOUT
        )

        driver.get("https://shopee.co.th/")

        print("\nเข้าสู่ระบบ Shopee ด้วยตนเอง")

        print("เลือกหมวดโทรศัพท์มือถือ")

        print("ค้นหาคำว่า iPhone")

        print("รอให้รายการสินค้าแสดงผล")

        input("\nพร้อมแล้วกด Enter: ")

        permission = input(
            "ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): "
        ).strip().lower()

        if permission != "y":

            reason = "ยกเลิกการทำงาน"

            return

        while True:

            restricted = wait_page(driver)

            if restricted:

                reason = restricted

                print("หยุด:", restricted)

                break

            listing_handle = (
                driver.current_window_handle
            )

            current_rows = collect_links(driver)

            raw_rows.extend(current_rows)

            print(
                "ลิงก์ที่พบ:",
                len(current_rows)
            )

            jobs = {}

            for row in current_rows:

                key = database_key(
                    row["shop_id"],
                    row["item_id"]
                )

                if key in processed_this_run:

                    continue

                old = database.get(key)

                if old:

                    if old.get("status") == "Complete":

                        continue

                jobs.setdefault(key, row.copy())

            print(
                "รายการใหม่หรือข้อมูลยังไม่ครบ:",
                len(jobs)
            )

            blocked = False

            for number, (key, row) in enumerate(
                jobs.items(), start=1
            ):

                restricted = check_access(driver)

                if restricted:

                    reason = restricted

                    blocked = True

                    break

                print(
                    f"\nกำลังอ่านสินค้า "
                    f"{number}/{len(jobs)}",
                    flush=True
                )

                print(row["url"])

                detail_handle = None

                try:

                    driver.switch_to.new_window("tab")

                    detail_handle = (
                        driver.current_window_handle
                    )

                    driver.get(row["original_url"])

                    restricted = wait_page(driver)

                    if restricted:

                        reason = restricted

                        blocked = True

                        break

                    row = extract_details(driver, row)

                    if row["status"] == "Product URL mismatch":

                        reason = row["status"]

                        blocked = True

                        break

                    update_database(database, row)

                    processed_this_run.add(key)

                    # บันทึกข้อมูลทุกสินค้า

                    save_database(database)

                    for raw in current_rows:

                        raw_key = database_key(
                            raw["shop_id"],
                            raw["item_id"]
                        )

                        if raw_key == key:

                            for field in (
                                "name",
                                "price",
                                "description",
                                "classification",
                                "status",
                                "datetime"
                            ):

                                raw[field] = row[field]

                    print(
                        "ชื่อ:",
                        row["name"] or "ไม่พบ"
                    )

                    print(
                        "ราคา:",
                        row["price"] or "ไม่พบ"
                    )

                    print(
                        "คำอธิบาย:",
                        len(row["description"]),
                        "ตัวอักษร"
                    )

                    print(
                        "สถานะ:",
                        row["classification"]
                    )

                    iphone_count = sum(
                        item.get("classification")
                        == "iPhone Candidate"
                        for item in database.values()
                    )

                    print(
                        "iPhone สะสม:",
                        iphone_count
                    )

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

            if blocked:

                print("หยุดการทำงาน:", reason)

                break

            save_database(database)

            raw_path, filtered_path = save_excel(
                raw_rows,
                database,
                run_id,
                "กำลังทำงาน"
            )

            print("\n" + "=" * 60)

            print("เก็บข้อมูลหน้าปัจจุบันเรียบร้อย")

            print("ข้อมูลสะสม:", len(database))

            print("=" * 60)

            print(
                "หากยังมีหน้าผลการค้นหาที่ได้รับอนุญาต "
                "ให้เลือกหน้าถัดไปใน Chrome"
            )

            command = input(
                "Enter = เก็บหน้าปัจจุบัน "
                "| q = จบ: "
            ).strip().lower()

            if command == "q":

                reason = "ผู้ใช้จบการทำงาน"

                break

    except KeyboardInterrupt:

        reason = "ผู้ใช้กด Ctrl+C"

    except TimeoutException:

        reason = "หน้าเว็บไซต์โหลดเกินเวลาที่กำหนด"

    except Exception as error:

        reason = (
            f"โปรแกรมหยุด: "
            f"{type(error).__name__}"
        )

        print(reason)

    finally:

        try:

            save_database(database)

            raw_path, filtered_path = save_excel(
                raw_rows,
                database,
                run_id,
                reason
            )

            iphone_rows = [
                row
                for row in database.values()
                if row.get("classification")
                == "iPhone Candidate"
            ]

            print("\n" + "=" * 60)

            print("บันทึกข้อมูลเรียบร้อย")

            print("=" * 60)

            print("Raw:", len(raw_rows))

            print("Unique:", len(database))

            print(
                "iPhone Candidates:",
                len(iphone_rows)
            )

            print("สถานะ:", reason)

            print("\nRAW FILE:")
            print(raw_path)

            print("\nFILTERED FILE:")
            print(filtered_path)

            print("\nDATABASE:")
            print(DATABASE_FILE)

        finally:

            if driver:

                driver.quit()

                print("ปิด Browser เรียบร้อย")


if __name__ == "__main__":

    main()