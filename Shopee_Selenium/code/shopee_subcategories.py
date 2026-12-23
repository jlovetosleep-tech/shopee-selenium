# ==================================================
# SHOPEE AUTOMATIC CATEGORY COLLECTOR V4
# ==================================================

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from urllib.parse import urlparse
from pathlib import Path
from datetime import datetime

import re
import time


# ==================================================
# 1. กำหนดหมวดหมู่หลัก
# ==================================================

CATEGORIES = {
    1: "ความงามและของใช้ส่วนตัว",
    2: "เสื้อผ้าแฟชั่นผู้ชาย",
    3: "กระเป๋า",
    4: "รองเท้าผู้หญิง",
    5: "นาฬิกาและแว่นตา",
    6: "อุปกรณ์อิเล็กทรอนิกส์",
    7: "เครื่องใช้ไฟฟ้าภายในบ้าน",
    8: "กล้องและอุปกรณ์ถ่ายภาพ",
    9: "ของเล่น สินค้าแม่และเด็ก",
    10: "สัตว์เลี้ยง",
    11: "กลุ่มผลิตภัณฑ์เพื่อสุขภาพ",
    12: "เสื้อผ้าแฟชั่นผู้หญิง",
    13: "รองเท้าผู้ชาย",
    14: "เครื่องประดับ",
    15: "เครื่องใช้ในบ้าน",
    16: "มือถือและแท็บเล็ต",
    17: "คอมพิวเตอร์และแล็ปท็อป",
    18: "อาหารและเครื่องดื่ม",
    19: "กีฬาและกิจกรรมกลางแจ้ง",
    20: "เกมและอุปกรณ์เสริม"
}


# ==================================================
# 2. ตั้งค่าโปรแกรม
# ==================================================

HOME_URL = "https://shopee.co.th/"

OUTPUT_FOLDER = Path(__file__).resolve().parent / "Output"

OUTPUT_FOLDER.mkdir(exist_ok=True)

LOAD_DELAY = 5
SCROLL_DELAY = 3

MAX_SCROLL_ROUNDS = 30
MAX_PAGES_PER_CATEGORY = 20

SHOPEE_HOSTS = {
    "shopee.co.th",
    "www.shopee.co.th"
}

all_links = []
raw_products = []
products = {}
rejected_products = []
subcategories = []
subcategory_summary = []

observed_links = set()


# ==================================================
# 3. เลือกหมวดหลัก
# ==================================================

def select_category():

    print("\n========== หมวดหมู่สินค้า ==========")

    for number, name in CATEGORIES.items():
        print(f"{number:02d}. {name}")

    while True:

        try:

            number = int(input(
                "\nเลือกหมวดหลัก (1-20): "
            ))

            if number in CATEGORIES:
                return CATEGORIES[number]

        except ValueError:
            pass

        print("กรุณากรอกหมายเลข 1-20")


# ==================================================
# 4. กำหนดจำนวนสินค้า
# ==================================================

def select_target():

    while True:

        try:

            target = int(input(
                "จำนวนสินค้าที่ต้องการ: "
            ))

            if target > 0:
                return target

        except ValueError:
            pass

        print("กรุณากรอกจำนวนเต็มมากกว่า 0")


# ==================================================
# 5. ตรวจสอบเว็บไซต์ Shopee
# ==================================================

def is_shopee(url):

    parsed = urlparse(url)

    return (
        parsed.scheme in ("http", "https")
        and parsed.hostname in SHOPEE_HOSTS
    )


# ==================================================
# 6. ตรวจสอบความปลอดภัย
# ==================================================

class AccessBlocked(Exception):
    pass


def check_access(driver, allow_login=False):

    current_url = driver.current_url

    parsed = urlparse(current_url)

    path = parsed.path.lower()

    # ตรวจสอบว่าอยู่ในเว็บไซต์ Shopee
    if not is_shopee(current_url):

        raise AccessBlocked(
            "ออกนอกเว็บไซต์ Shopee"
        )

    # ตรวจสอบหน้าความปลอดภัย
    if any(word in path for word in (
        "/verify",
        "/captcha"
    )):

        raise AccessBlocked(
            "เว็บไซต์ต้องการตรวจสอบความปลอดภัย"
        )

    # ตรวจสอบข้อความที่แสดงบนหน้าเว็บไซต์
    text = driver.execute_script("""
        return document.body
            ? document.body.innerText
            : '';
    """)

    text = (text or "").lower()

    blocked_words = [
        "access denied",
        "too many requests",
        "verify you are human",
        "captcha",
        "การเข้าถึงถูกปฏิเสธ",
        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์"
    ]

    for word in blocked_words:

        if word in text:

            raise AccessBlocked(
                f"ตรวจพบข้อความ: {word}"
            )

    # ตรวจสอบ CAPTCHA
    captcha_elements = driver.find_elements(
        By.CSS_SELECTOR,
        "iframe[src*='captcha'], "
        "iframe[title*='captcha' i]"
    )

    if any(
        element.is_displayed()
        for element in captcha_elements
    ):

        raise AccessBlocked(
            "ตรวจพบ CAPTCHA"
        )

    # ตรวจสอบหน้าเข้าสู่ระบบ
    if "/login" in path:

        if allow_login:
            return "Login Required"

        raise AccessBlocked(
            "เว็บไซต์ต้องการเข้าสู่ระบบ"
        )

    return "Allowed"


# ==================================================
# 7. แสดงข้อมูลเมื่อเกิดปัญหาความปลอดภัย
# ==================================================

def show_security_debug(driver, error):

    print("\n======================================")
    print("           SECURITY CHECK")
    print("======================================")

    print(f"สาเหตุ: {error}")

    print(f"URL ปัจจุบัน: {driver.current_url}")

    print(f"ชื่อหน้าเว็บ: {driver.title}")

    print("\nโปรแกรมหยุดรวบรวมข้อมูลแล้ว")

    print("กรุณาสลับไปตรวจสอบหน้าต่าง Chrome")

    # บันทึกภาพหน้าจอสำหรับตรวจสอบปัญหา
    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    screenshot = OUTPUT_FOLDER / (
        f"security_debug_{timestamp}.png"
    )

    try:

        if driver.save_screenshot(str(screenshot)):
            print(f"บันทึกภาพหน้าจอ: {screenshot}")
        else:
            print("ไม่สามารถบันทึกภาพหน้าจอได้")

    except Exception as e:

        print(f"บันทึกภาพไม่สำเร็จ: {e}")

    # เปิด Chrome ค้างไว้เพื่อดูปัญหา
    # ไม่ดำเนินการรวบรวมข้อมูลต่อ
    input(
        "\nตรวจสอบหน้า Chrome แล้ว "
        "กด Enter เพื่อจบการทำงาน: "
    )


# ==================================================
# 8. รอหน้าเว็บไซต์โหลด
# ==================================================

def wait_page(driver):

    WebDriverWait(driver, 30).until(
        lambda d: d.execute_script(
            "return document.readyState"
        ) == "complete"
    )

    time.sleep(LOAD_DELAY)

    check_access(driver)


# ==================================================
# 9. เตรียมเข้าสู่ระบบ
# ==================================================

def prepare_login(driver):

    print("\n======================================")
    print("        เตรียมเข้าสู่ระบบ Shopee")
    print("======================================")

    time.sleep(LOAD_DELAY)

    status = check_access(
        driver,
        allow_login=True
    )

    if status == "Login Required":

        print("กรุณาเข้าสู่ระบบใน Chrome ตามปกติ")

        print("เมื่อเข้าสู่ระบบสำเร็จให้กลับหน้าแรก")

        command = input(
            "Enter เริ่มทำงาน / q ออก: "
        ).strip().lower()

        if command == "q":
            raise KeyboardInterrupt

    check_access(driver)

    print("ตรวจสอบการเข้าถึงเรียบร้อย")


# ==================================================
# 10. แยก Category ID
# ==================================================

def extract_category_id(url):

    if not is_shopee(url):
        return None

    path = urlparse(url).path

    match = re.search(
        r"-cat\.(\d+(?:\.\d+)*)/?$",
        path
    )

    if match:
        return match.group(1)

    return None


# ==================================================
# 11. แยก Shop ID และ Item ID
# ==================================================

def extract_product_id(url):

    if not is_shopee(url):
        return None

    path = urlparse(url).path

    match = re.search(
        r"-i\.(\d+)\.(\d+)/?$",
        path
    )

    if match:
        return match.groups()

    match = re.fullmatch(
        r"/product/(\d+)/(\d+)/?",
        path
    )

    if match:
        return match.groups()

    return None


# ==================================================
# 12. อ่านลิงก์จากหน้าเว็บไซต์
# ==================================================

def read_links(driver):

    return driver.execute_script("""

        return Array.from(
            document.querySelectorAll('a[href]')
        ).map(a => {

            const rect =
                a.getBoundingClientRect();

            const style =
                window.getComputedStyle(a);

            return {

                name: (
                    a.innerText ||
                    a.getAttribute('aria-label') ||
                    a.getAttribute('title') ||
                    a.querySelector('img')?.alt ||
                    ''
                ).trim(),

                url: a.href || '',

                visible: (
                    rect.width > 0 &&
                    rect.height > 0 &&
                    style.visibility !== 'hidden' &&
                    style.display !== 'none'
                )

            };

        });

    """)


# ==================================================
# 13. จัดรูปแบบชื่อหมวดหมู่
# ==================================================

def normalize_name(text):

    return re.sub(
        r"\s+",
        "",
        text
    ).casefold()


# ==================================================
# 14. ค้นหาหมวดหลักอัตโนมัติ
# ==================================================

def find_main_category(driver, category):

    expected = normalize_name(category)

    for _ in range(12):

        check_access(driver)

        for item in read_links(driver):

            category_id = extract_category_id(
                item["url"]
            )

            if not category_id:
                continue

            if "." in category_id:
                continue

            if not item["visible"]:
                continue

            if normalize_name(item["name"]) == expected:

                return item["url"]

        driver.execute_script("""
            window.scrollBy(
                0,
                Math.floor(window.innerHeight * 0.8)
            );
        """)

        time.sleep(SCROLL_DELAY)

    return None


# ==================================================
# 15. ค้นหาหมวดย่อยอัตโนมัติ
# ==================================================

def find_subcategories(driver, parent_url):

    parent_id = extract_category_id(parent_url)

    if not parent_id:
        return []

    found = {}

    for _ in range(5):

        check_access(driver)

        for item in read_links(driver):

            name = item["name"]
            url = item["url"]

            category_id = extract_category_id(url)

            if not name or not category_id:
                continue

            if not category_id.startswith(
                parent_id + "."
            ):
                continue

            # เลือกหมวดย่อยระดับถัดไป
            if len(category_id.split(".")) != (
                len(parent_id.split(".")) + 1
            ):
                continue

            if category_id not in found:

                found[category_id] = {
                    "name": name,
                    "url": url,
                    "category_id": category_id
                }

        driver.execute_script(
            "window.scrollBy(0, 600);"
        )

        time.sleep(SCROLL_DELAY)

    return list(found.values())


# ==================================================
# 16. จำแนกประเภทลิงก์
# ==================================================

def classify_link(url):

    if extract_product_id(url):
        return "Product"

    if extract_category_id(url):
        return "Category"

    path = urlparse(url).path

    if path == "/search":
        return "Search"

    if path == "/find_similar_products":
        return "Similar Products"

    if path == "/cart":
        return "Cart"

    return "Other"


# ==================================================
# 17. นับสินค้าของหมวดย่อย
# ==================================================

def count_subcategory(category_id):

    return sum(
        p["subcategory_id"] == category_id
        for p in products.values()
    )


# ==================================================
# 18. รวบรวมลิงก์สินค้า
# ==================================================

def collect_links(
    driver,
    category,
    subcategory,
    category_id,
    quota,
    target
):

    check_access(driver)

    active_id = extract_category_id(
        driver.current_url
    )

    # ตรวจสอบหมวดย่อยปัจจุบัน
    if not (
        active_id == category_id
        or (
            active_id
            and active_id.startswith(
                category_id + "."
            )
        )
    ):

        raise RuntimeError(
            "ไม่สามารถยืนยันหน้าหมวดหมู่ปัจจุบันได้"
        )

    source_url = driver.current_url

    date = datetime.now()

    current_count = count_subcategory(
        category_id
    )

    new_count = 0

    for item in read_links(driver):

        url = item["url"].strip()

        if not url:
            continue

        observation = (
            category_id,
            source_url,
            url,
            item["visible"]
        )

        # ป้องกันการนับข้อมูลเดิมทุกครั้งที่เลื่อน
        if observation in observed_links:
            continue

        observed_links.add(observation)

        all_links.append([
            category,
            subcategory,
            classify_link(url),
            url,
            source_url,
            date
        ])

        # Regex Filter
        ids = extract_product_id(url)

        if not ids:
            continue

        shop_id, item_id = ids

        # Composite Key Filter
        unique_key = (shop_id, item_id)

        product_url = (
            "https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        )

        product = {
            "category": category,
            "subcategory": subcategory,
            "subcategory_id": category_id,
            "original_url": url,
            "product_url": product_url,
            "shop_id": shop_id,
            "item_id": item_id,
            "source_url": source_url,
            "date": date
        }

        # เก็บข้อมูลก่อนกรอง
        raw_products.append(product.copy())

        # คัดลิงก์ที่ไม่ได้แสดง
        if not item["visible"]:

            rejected_products.append({
                **product,
                "reason": "Hidden Link"
            })

            continue

        # คัดสินค้าซ้ำ
        if unique_key in products:

            rejected_products.append({
                **product,
                "reason": "Duplicate"
            })

            continue

        # จำกัดจำนวนสินค้าตามเป้าหมาย
        if (
            current_count >= quota
            or len(products) >= target
        ):

            rejected_products.append({
                **product,
                "reason": "Target Reached"
            })

            continue

        # บันทึกสินค้าที่ผ่านการกรอง
        products[unique_key] = product

        current_count += 1
        new_count += 1

    return new_count


# ==================================================
# 19. เลื่อนหน้าอัตโนมัติ
# ==================================================

def auto_scroll(
    driver,
    category,
    subcategory,
    category_id,
    quota,
    target
):

    driver.execute_script(
        "window.scrollTo(0, 0);"
    )

    time.sleep(SCROLL_DELAY)

    bottom_count = 0

    for round_number in range(
        1,
        MAX_SCROLL_ROUNDS + 1
    ):

        new_count = collect_links(
            driver,
            category,
            subcategory,
            category_id,
            quota,
            target
        )

        current = count_subcategory(
            category_id
        )

        print(
            f"เลื่อนรอบ {round_number}: "
            f"สินค้าใหม่ {new_count} | "
            f"หมวดย่อย {current}/{quota} | "
            f"สะสม {len(products)}/{target}",
            flush=True
        )

        if current >= quota:
            return

        if len(products) >= target:
            return

        before = driver.execute_script("""
            return [
                window.scrollY,
                document.documentElement.scrollHeight
            ];
        """)

        # เลื่อนหน้าลง
        driver.execute_script("""
            window.scrollBy(
                0,
                Math.floor(window.innerHeight * 0.8)
            );
        """)

        time.sleep(SCROLL_DELAY)

        check_access(driver)

        after = driver.execute_script("""
            return [
                window.scrollY,
                document.documentElement.scrollHeight
            ];
        """)

        if before == after:

            bottom_count += 1

        else:

            bottom_count = 0

        if bottom_count >= 2:

            print("ถึงด้านล่างของหน้า")

            break

    # เก็บข้อมูลที่โหลดหลังการเลื่อนครั้งสุดท้าย
    collect_links(
        driver,
        category,
        subcategory,
        category_id,
        quota,
        target
    )


# ==================================================
# 20. ตรวจสอบชุดสินค้าในหน้า
# ==================================================

def page_signature(driver):

    return frozenset(

        ids

        for item in read_links(driver)

        if item["visible"]

        if (
            ids := extract_product_id(
                item["url"]
            )
        )

    )


# ==================================================
# 21. เปลี่ยนหน้าสินค้าอัตโนมัติ
# ==================================================

def next_page(driver):

    check_access(driver)

    old_signature = page_signature(driver)

    old_category = extract_category_id(
        driver.current_url
    )

    selectors = [

        ".shopee-mini-page-controller__next-btn",

        ".shopee-page-controller "
        ".shopee-icon-button--right",

        "a[rel='next']",

        "button[aria-label='Next page']",

        "button[aria-label='หน้าถัดไป']"

    ]

    for selector in selectors:

        buttons = driver.find_elements(
            By.CSS_SELECTOR,
            selector
        )

        for button in buttons:

            if not button.is_displayed():
                continue

            if not button.is_enabled():
                continue

            if button.get_attribute(
                "aria-disabled"
            ) == "true":
                continue

            classes = (
                button.get_attribute("class") or ""
            ).lower()

            if "disabled" in classes:
                continue

            driver.execute_script("""
                arguments[0].scrollIntoView({
                    block: 'center'
                });
            """, button)

            time.sleep(SCROLL_DELAY)

            check_access(driver)

            print("กำลังเปิดหน้าถัดไป...")

            button.click()

            time.sleep(LOAD_DELAY)

            check_access(driver)

            def page_changed(d):

                check_access(d)

                active_category = extract_category_id(
                    d.current_url
                )

                if active_category != old_category:
                    return False

                signature = page_signature(d)

                return bool(
                    signature
                    and signature != old_signature
                )

            try:

                WebDriverWait(
                    driver,
                    20,
                    poll_frequency=2
                ).until(page_changed)

                return True

            except TimeoutException:

                print(
                    "ไม่สามารถยืนยันหน้าถัดไปได้"
                )

                return False

    print("ไม่พบปุ่มหน้าถัดไป")

    return False


# ==================================================
# 22. รวบรวมสินค้าทีละหมวดย่อย
# ==================================================

def collect_subcategory(
    driver,
    category,
    item,
    quota,
    target
):

    name = item["name"]

    category_id = item["category_id"]

    print("\n================================")
    print(f"หมวดย่อย: {name}")
    print(f"เป้าหมาย: {quota} รายการ")
    print("================================")

    report = {
        "name": name,
        "category_id": category_id,
        "target": quota,
        "status": "Incomplete"
    }

    subcategory_summary.append(report)

    driver.get(item["url"])

    wait_page(driver)

    visited = set()

    report["status"] = "Page Limit"

    for page in range(
        1,
        MAX_PAGES_PER_CATEGORY + 1
    ):

        check_access(driver)

        print(f"\nกำลังเก็บข้อมูลหน้า {page}")

        auto_scroll(
            driver,
            category,
            name,
            category_id,
            quota,
            target
        )

        current = count_subcategory(
            category_id
        )

        if current >= quota:

            report["status"] = "Completed"

            break

        if len(products) >= target:

            report["status"] = "Completed"

            break

        signature = page_signature(driver)

        if signature in visited:

            report["status"] = "Repeated Page"

            break

        visited.add(signature)

        if page < MAX_PAGES_PER_CATEGORY:

            if not next_page(driver):

                report["status"] = "No Next Page"

                break

    print(
        f"จบหมวดย่อย: {name} "
        f"เก็บได้ {count_subcategory(category_id)}"
        f"/{quota}"
    )


# ==================================================
# 23. สร้างโฟลเดอร์ผลลัพธ์
# ==================================================

def create_output_folder(category):

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    safe_name = re.sub(
        r'[<>:"/\\|?*]',
        "_",
        category
    )

    folder = OUTPUT_FOLDER / (
        f"{safe_name}_{timestamp}"
    )

    folder.mkdir(exist_ok=False)

    return folder


# ==================================================
# 24. บันทึก TXT
# ==================================================

def save_txt(folder):

    files = {

        "all_links.txt": [
            p[3] for p in all_links
        ],

        "raw_products.txt": [
            p["original_url"]
            for p in raw_products
        ],

        "product_links.txt": [
            p["product_url"]
            for p in products.values()
        ],

        "rejected_products.txt": [
            f"{p['original_url']}\t{p['reason']}"
            for p in rejected_products
        ],

        "subcategories.txt": [
            f"{p['name']}\t{p['url']}"
            for p in subcategories
        ]

    }

    for filename, lines in files.items():

        (folder / filename).write_text(
            "\n".join(lines),
            encoding="utf-8"
        )

    print("บันทึก TXT สำเร็จ")


# ==================================================
# 25. จัดรูปแบบ Excel
# ==================================================

def format_sheet(ws):

    for cell in ws[1]:

        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

    ws.freeze_panes = "A2"

    ws.auto_filter.ref = ws.dimensions

    for column in ws.columns:

        letter = column[0].column_letter

        width = max(
            len(str(cell.value or ""))
            for cell in column
        )

        ws.column_dimensions[letter].width = min(
            max(width + 3, 12),
            65
        )


def append_row(ws, values):

    ws.append(values)

    for cell in ws[ws.max_row]:

        if isinstance(cell.value, str):

            cell.data_type = "s"

            if cell.value.startswith(
                ("https://", "http://")
            ):

                cell.hyperlink = cell.value
                cell.style = "Hyperlink"

        if isinstance(cell.value, datetime):

            cell.number_format = (
                "yyyy-mm-dd hh:mm:ss"
            )


# ==================================================
# 26. แปลงข้อมูลสินค้า
# ==================================================

def product_row(index, p):

    return [

        index,

        p["category"],

        p["subcategory"],

        p["subcategory_id"],

        p["original_url"],

        p["product_url"],

        p["shop_id"],

        p["item_id"],

        p["source_url"],

        p["date"]

    ]


# ==================================================
# 27. บันทึก Excel
# ==================================================

def save_excel(
    folder,
    category,
    target,
    run_status
):

    wb = Workbook()

    wb.remove(wb.active)

    headers = [
        "No.",
        "Category",
        "Subcategory",
        "Subcategory ID",
        "Original URL",
        "Product URL",
        "Shop ID",
        "Item ID",
        "Source URL",
        "Collected Date"
    ]

    # Sheet 1: สินค้าหลังกรอง
    ws = wb.create_sheet("Product Links")

    ws.append(headers)

    for index, p in enumerate(
        products.values(), 1
    ):

        append_row(
            ws,
            product_row(index, p)
        )

    # Sheet 2: สินค้าก่อนกรอง
    ws_raw = wb.create_sheet("Raw Products")

    ws_raw.append(headers)

    for index, p in enumerate(raw_products, 1):

        append_row(
            ws_raw,
            product_row(index, p)
        )

    # Sheet 3: ลิงก์ทั้งหมด
    ws_all = wb.create_sheet("All Links")

    ws_all.append([
        "No.",
        "Category",
        "Subcategory",
        "Link Type",
        "Original URL",
        "Source URL",
        "Collected Date"
    ])

    for index, p in enumerate(all_links, 1):

        append_row(ws_all, [index] + p)

    # Sheet 4: สินค้าที่ถูกคัดออก
    ws_reject = wb.create_sheet(
        "Rejected Products"
    )

    ws_reject.append(headers + ["Reason"])

    for index, p in enumerate(
        rejected_products, 1
    ):

        append_row(
            ws_reject,
            product_row(index, p)
            + [p["reason"]]
        )

    # Sheet 5: รายชื่อหมวดย่อย
    ws_sub = wb.create_sheet("Subcategories")

    ws_sub.append([
        "No.",
        "Subcategory",
        "Category ID",
        "Category URL"
    ])

    for index, p in enumerate(
        subcategories, 1
    ):

        append_row(ws_sub, [
            index,
            p["name"],
            p["category_id"],
            p["url"]
        ])

    # Sheet 6: สรุปผล
    ws_summary = wb.create_sheet("Summary")

    ws_summary.append(["รายการ", "จำนวน / ข้อมูล"])

    duplicate_count = sum(
        p["reason"] == "Duplicate"
        for p in rejected_products
    )

    summary = [

        ["หมวดหลัก", category],

        ["เป้าหมาย", target],

        ["หมวดย่อยที่พบ", len(subcategories)],

        ["ลิงก์ทั้งหมด", len(all_links)],

        ["สินค้าก่อนกรอง", len(raw_products)],

        ["สินค้าซ้ำ", duplicate_count],

        ["สินค้าหลังกรอง", len(products)],

        [
            "จำนวนที่ยังขาด",
            max(target - len(products), 0)
        ],

        ["สถานะ", run_status],

        ["เกณฑ์กรองซ้ำ", "Shop ID + Item ID"]

    ]

    for row in summary:

        append_row(ws_summary, row)

    # Sheet 7: สรุปหมวดย่อย
    ws_report = wb.create_sheet(
        "Subcategory Summary"
    )

    ws_report.append([
        "Subcategory",
        "Target",
        "Collected",
        "Status"
    ])

    reports = {
        p["category_id"]: p
        for p in subcategory_summary
    }

    for p in subcategories:

        report = reports.get(
            p["category_id"], {}
        )

        append_row(ws_report, [
            p["name"],
            p.get("quota", 0),
            count_subcategory(p["category_id"]),
            report.get("status", "Not Started")
        ])

    # จัดรูปแบบทุก Sheet
    for sheet in wb.worksheets:

        format_sheet(sheet)

    wb.save(folder / "products.xlsx")

    wb.close()

    print("บันทึก Excel สำเร็จ")


# ==================================================
# 28. โปรแกรมหลัก
# ==================================================

def main():

    print("======================================")
    print(" SHOPEE AUTOMATIC COLLECTOR V4")
    print("======================================")

    category = select_category()

    target = select_target()

    print(f"\nหมวดหลัก: {category}")
    print(f"เป้าหมาย: {target:,} รายการ")

    driver = None

    run_status = "Incomplete"

    try:

        # เปิด Chrome
        driver = webdriver.Chrome()

        driver.maximize_window()

        driver.set_page_load_timeout(30)
        driver.set_script_timeout(20)

        driver.get(HOME_URL)

        # เตรียมเข้าสู่ระบบ
        prepare_login(driver)

        # ค้นหาหมวดหลัก
        print("\nกำลังค้นหาหมวดหลัก...")

        parent_url = find_main_category(
            driver,
            category
        )

        if not parent_url:

            run_status = "Main Category Not Found"

            print("ไม่พบหมวดหลัก")

            return

        print(f"พบหมวดหลัก: {parent_url}")

        driver.get(parent_url)

        wait_page(driver)

        if extract_category_id(
            driver.current_url
        ) != extract_category_id(parent_url):

            run_status = "Category Mismatch"

            return

        # ค้นหาหมวดย่อย
        print("\nกำลังค้นหาหมวดย่อย...")

        subcategories.extend(
            find_subcategories(
                driver,
                parent_url
            )
        )

        if not subcategories:

            run_status = "Subcategories Not Found"

            print("ไม่พบหมวดย่อย")

            return

        print(
            f"พบหมวดย่อยทั้งหมด "
            f"{len(subcategories)} หมวด"
        )

        # แบ่งจำนวนสินค้า
        base, remainder = divmod(
            target,
            len(subcategories)
        )

        for index, item in enumerate(
            subcategories
        ):

            item["quota"] = base + (
                1 if index < remainder else 0
            )

        # รวบรวมสินค้าทีละหมวดย่อย
        for index, item in enumerate(
            subcategories, 1
        ):

            if len(products) >= target:
                break

            quota = item["quota"]

            if quota <= 0:
                continue

            print(
                f"\nหมวดย่อย "
                f"{index}/{len(subcategories)}"
            )

            collect_subcategory(
                driver,
                category,
                item,
                quota,
                target
            )

        if len(products) >= target:

            run_status = "Completed"

        else:

            run_status = "Incomplete Target"

    # ==============================================
    # ตรวจสอบปัญหาความปลอดภัย
    # ==============================================

    except AccessBlocked as e:

        run_status = f"Access Blocked: {e}"

        print(f"\nหยุดการทำงาน: {e}")

        # เปิด Chrome ค้างไว้
        if driver is not None:

            try:

                show_security_debug(driver, e)

            except KeyboardInterrupt:
                pass

            except Exception as debug_error:

                print(
                    f"ตรวจสอบหน้าเว็บไม่สำเร็จ: "
                    f"{debug_error}"
                )

    except KeyboardInterrupt:

        run_status = "Stopped by User"

        print("\nผู้ใช้สั่งหยุดโปรแกรม")

    except Exception as e:

        run_status = f"Error: {type(e).__name__}"

        print(f"\nเกิดข้อผิดพลาด: {e}")

    # ==============================================
    # บันทึกผลลัพธ์
    # ==============================================

    finally:

        try:

            folder = create_output_folder(
                category
            )

            save_txt(folder)

            save_excel(
                folder,
                category,
                target,
                run_status
            )

            print("\n================================")
            print("        สรุปผลการทำงาน")
            print("================================")

            print(f"หมวดหลัก: {category}")

            print(f"หมวดย่อย: {len(subcategories)}")

            print(f"เป้าหมาย: {target:,} รายการ")

            print(f"เก็บได้: {len(products):,} รายการ")

            print(f"สถานะ: {run_status}")

            print(f"\nไฟล์ผลลัพธ์:\n{folder}")

        except Exception as e:

            print(f"บันทึกไฟล์ไม่สำเร็จ: {e}")

        finally:

            if driver is not None:

                driver.quit()

        print("\nจบการทำงาน")


# ==================================================
# 29. เรียกใช้งานโปรแกรม
# ==================================================

if __name__ == "__main__":

    main()