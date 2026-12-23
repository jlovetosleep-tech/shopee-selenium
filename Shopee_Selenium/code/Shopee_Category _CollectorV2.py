
# ==================================================
# Shopee Category Collector V2 - JSON
# Python + Selenium + Category Mapping
#
# - เลือกหมวดหลักและหมวดย่อย
# - กำหนดจำนวนสินค้าเป้าหมาย
# - กรองสินค้าซ้ำภายในรอบและข้ามรอบ
# - ตรวจสอบ Login / CAPTCHA / Access Denied
# - บันทึก JSON แยกตามหมวดหมู่
# - ไม่บันทึกไฟล์เปล่า
# ==================================================


# ==================================================
# ส่วนที่ 1 : นำเข้าไลบรารี
# ==================================================

from selenium import webdriver

from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException
)

from urllib.parse import urlparse
from pathlib import Path
from datetime import datetime
from collections import Counter

import json
import re


# ==================================================
# ส่วนที่ 2 : ตั้งค่าตำแหน่งไฟล์
# ==================================================

SCRIPT_DIR = Path(__file__).resolve().parent

# ป้องกันการสร้าง Output/Output
if SCRIPT_DIR.name.lower() == "output":

    BASE_DIR = SCRIPT_DIR.parent

else:

    BASE_DIR = SCRIPT_DIR


CATEGORY_FILE = BASE_DIR / "categories.json"

# รองรับกรณีไฟล์ categories.json
# ยังอยู่ในตำแหน่งเดียวกับไฟล์ Python
if not CATEGORY_FILE.exists():

    CATEGORY_FILE = SCRIPT_DIR / "categories.json"


OUTPUT_FOLDER = BASE_DIR / "Output"

OUTPUT_FOLDER.mkdir(exist_ok=True)


# ==================================================
# ส่วนที่ 3 : อ่านไฟล์ Category Mapping
# ==================================================

def load_categories():

    if not CATEGORY_FILE.exists():

        raise FileNotFoundError(
            f"ไม่พบไฟล์ categories.json: {CATEGORY_FILE}"
        )

    with open(
        CATEGORY_FILE,
        "r",
        encoding="utf-8-sig"
    ) as file:

        categories = json.load(file)

    if not isinstance(categories, dict) or not categories:

        raise ValueError(
            "ไฟล์ categories.json ไม่มีข้อมูลหมวดหมู่"
        )

    return categories


# ==================================================
# ส่วนที่ 4 : อ่านข้อมูลสินค้าเก่า
# สำหรับกรองซ้ำข้ามการรัน
# ==================================================

def load_existing_products():

    existing_ids = set()

    files = list(
        OUTPUT_FOLDER.rglob("*.json")
    )

    print("\nกำลังตรวจสอบข้อมูลสินค้าเก่า...")

    for file in files:

        try:

            with open(
                file,
                "r",
                encoding="utf-8-sig"
            ) as f:

                data = json.load(f)

        except (OSError, ValueError) as error:

            # หยุดหากอ่านข้อมูลเก่าไม่ได้
            # เพื่อป้องกันการบันทึกสินค้าซ้ำ
            raise RuntimeError(
                f"ไม่สามารถอ่านไฟล์เก่า {file}: {error}"
            ) from error

        if not isinstance(data, dict):

            continue

        for product in data.get("product_links", []):

            if not isinstance(product, dict):

                continue

            shop_id = product.get("shop_id")

            item_id = product.get("item_id")

            if shop_id and item_id:

                existing_ids.add((
                    str(shop_id),
                    str(item_id)
                ))

    print(f"จำนวนไฟล์ JSON เก่า: {len(files)}")

    print(
        f"จำนวนสินค้าเดิมในระบบ: "
        f"{len(existing_ids)} รายการ"
    )

    return existing_ids


# ==================================================
# ส่วนที่ 5 : แสดงเมนูให้ผู้ใช้เลือก
# ==================================================

def select_menu(title, items):

    if not items:

        raise ValueError("ไม่พบรายการหมวดหมู่")

    print("\n" + "=" * 50)
    print(title)
    print("=" * 50)

    for index, name in enumerate(
        items,
        start=1
    ):

        print(f"{index}. {name}")

    while True:

        try:

            choice = int(
                input("\nเลือกหมายเลข: ")
            )

            if 1 <= choice <= len(items):

                return items[choice - 1]

        except ValueError:

            pass

        print("กรุณาเลือกหมายเลขให้ถูกต้อง")


# ==================================================
# ส่วนที่ 6 : ตรวจสอบสถานะเว็บไซต์
# ==================================================

def check_access(driver):

    parsed = urlparse(
        driver.current_url
    )

    path = parsed.path.lower()

    title = driver.title or ""

    print("\n========== Access Check ==========")

    # ไม่แสดง Query Parameter
    # เพื่อหลีกเลี่ยงการแสดงข้อมูลเซสชัน
    print("Host:", parsed.hostname)
    print("Path:", path)
    print("Title:", title)

    # ตรวจสอบเว็บไซต์ที่เปิดอยู่
    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):

        print("ไม่ได้อยู่ในเว็บไซต์ Shopee")

        return "INVALID_DOMAIN"

    # ตรวจสอบหน้า CAPTCHA จาก URL
    if "/verify" in path or "/captcha" in path:

        print("พบหน้าตรวจสอบความปลอดภัย")

        return "CAPTCHA"

    # อ่านข้อความที่แสดงบนหน้าเว็บไซต์
    body = driver.execute_script(
        "return document.body ? "
        "document.body.innerText : '';"
    )

    body = body or ""

    # แยกข้อความเป็นบรรทัด
    # ลดโอกาสตรวจพบคำจากชื่อสินค้าหรือข้อความทั่วไป
    lines = [
        line.strip().lower()
        for line in body.splitlines()
        if line.strip()
    ]

    lines.append(title.strip().lower())

    blocked_messages = {

        "access denied":
            "ACCESS_DENIED",

        "too many requests":
            "RATE_LIMIT",

        "verify you are human":
            "CAPTCHA",

        "security verification":
            "CAPTCHA",

        "การเข้าถึงถูกปฏิเสธ":
            "ACCESS_DENIED",

        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์":
            "CAPTCHA",

        "คำขอมากเกินไป":
            "RATE_LIMIT",

        "ตรวจสอบความปลอดภัย":
            "CAPTCHA"

    }

    for message, status in blocked_messages.items():

        if any(
            line == message
            or line.startswith(message + " ")
            or line.startswith(message + ":")
            or line.startswith(message + ".")
            for line in lines
        ):

            print("ข้อความที่ตรวจพบ:", message)

            return status

    # หน้า Login ไม่ถือเป็นการถูกบล็อก
    if "/login" in path:

        print("เว็บไซต์ต้องการเข้าสู่ระบบ")

        return "LOGIN_REQUIRED"

    print("ไม่พบเงื่อนไขปฏิเสธการเข้าถึงที่กำหนด")

    return "NORMAL"


# ==================================================
# ส่วนที่ 7 : แสดงสาเหตุเมื่อเข้าถึงไม่ได้
# ==================================================

def show_access_error(status):

    messages = {

        "CAPTCHA":
            "เว็บไซต์ต้องการตรวจสอบความปลอดภัย",

        "ACCESS_DENIED":
            "เว็บไซต์ปฏิเสธการเข้าถึง",

        "RATE_LIMIT":
            "เว็บไซต์จำกัดจำนวนคำขอ",

        "LOGIN_REQUIRED":
            "ยังไม่ได้เข้าสู่ระบบ",

        "INVALID_DOMAIN":
            "ไม่ได้อยู่ในเว็บไซต์ Shopee"

    }

    print("\n======================================")

    print("สถานะ:", status)

    print(
        "สาเหตุ:",
        messages.get(status, status)
    )

    print("หยุดรวบรวมข้อมูล")

    print("สามารถตรวจสอบหน้า Chrome ได้")

    # เปิด Chrome ค้างไว้เพื่อดูสาเหตุ
    # ไม่รวบรวมข้อมูลต่อเมื่อพบการปฏิเสธ
    input("\nกด Enter เพื่อปิด Chrome: ")


# ==================================================
# ส่วนที่ 8 : แยก Shop ID และ Item ID
# ==================================================

def extract_product_id(url):

    parsed = urlparse(url)

    # ตรวจสอบ Domain
    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):

        return None

    if parsed.scheme not in (
        "http",
        "https"
    ):

        return None

    # รูปแบบที่ 1
    # ชื่อสินค้า-i.ShopID.ItemID
    match = re.search(
        r"-i\.(\d+)\.(\d+)/?$",
        parsed.path
    )

    if match:

        return match.groups()

    # รูปแบบที่ 2
    # /product/ShopID/ItemID
    match = re.fullmatch(
        r"/product/(\d+)/(\d+)/?",
        parsed.path
    )

    if match:

        return match.groups()

    return None


# ==================================================
# ส่วนที่ 9 : แยก Category ID
# ==================================================

def extract_category_id(url):

    parsed = urlparse(url)

    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):

        return None

    match = re.search(
        r"-cat\.(\d+(?:\.\d+)*)/?$",
        parsed.path
    )

    if match:

        return match.group(1)

    return None


# ==================================================
# ส่วนที่ 10 : จำแนกประเภทลิงก์
# ==================================================

def classify_link(url):

    if extract_product_id(url):

        return "Product"

    parsed = urlparse(url)

    if "/find_similar_products" in parsed.path:

        return "Similar Products"

    if extract_category_id(url):

        return "Category"

    if parsed.path == "/search":

        return "Search"

    if parsed.path == "/search_user":

        return "Search Shop"

    if parsed.path == "/cart":

        return "Cart"

    if (
        parsed.hostname == "shopee.co.th"
        and parsed.path in ("", "/")
    ):

        return "Homepage"

    return "Other"


# ==================================================
# ส่วนที่ 11 : อ่านข้อมูลจากหน้าเว็บไซต์แบบ Batch
# ==================================================

def collect_batch(driver):

    print(
        "\nกำลังอ่านข้อมูลจากหน้าเว็บไซต์...",
        flush=True
    )

    data = driver.execute_script("""

        return Array.from(
            document.querySelectorAll('a[href]')
        ).map(a => {

            return {

                url: a.href || '',

                text: a.innerText || ''

            };

        });

    """)

    print(
        f"พบองค์ประกอบลิงก์: {len(data)}",
        flush=True
    )

    return data


# ==================================================
# ส่วนที่ 12 : แยกชื่อสินค้า
# ==================================================

def extract_name(text):

    excluded = {

        "ส่งฟรี",
        "โฆษณา",
        "ส่วนลด",
        "flash sale",
        "shopee mall",
        "mall",
        "preferred",
        "ad"

    }

    for line in text.splitlines():

        line = line.strip()

        if len(line) < 5:

            continue

        if "฿" in line:

            continue

        if "ขายแล้ว" in line:

            continue

        if line.lower() in excluded:

            continue

        if "%" in line and len(line) < 15:

            continue

        if re.fullmatch(
            r"[\d.,+\s]+",
            line
        ):

            continue

        return line

    return None


# ==================================================
# ส่วนที่ 13 : แยกราคาสินค้า
# ==================================================

def extract_price(text):

    prices = re.findall(
        r"฿\s*([\d,]+(?:\.\d+)?)",
        text
    )

    prices = list(
        dict.fromkeys(prices)
    )

    if not prices:

        return None

    # หากพบหลายราคา
    # เก็บทุกค่าโดยไม่เดาว่าค่าใดเป็นราคาจริง
    if len(prices) > 1:

        return " / ".join(prices)

    try:

        return float(
            prices[0].replace(",", "")
        )

    except ValueError:

        return prices[0]


# ==================================================
# ส่วนที่ 14 : แยกยอดขาย
# ==================================================

def extract_sold(text):

    number = (
        r"\d[\d,.]*\s*"
        r"(?:หมื่น|พัน|ล้าน|[kKmM])?\s*\+?"
    )

    patterns = [

        rf"ขายแล้ว\s*({number})",

        rf"({number})\s*(?:ชิ้น\s*)?ขายแล้ว",

        rf"({number})\s*sold"

    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            text,
            re.IGNORECASE
        )

        if match:

            return match.group(1).strip()

    return None


# ==================================================
# ส่วนที่ 15 : ตั้งชื่อไฟล์ให้ Windows รองรับ
# ==================================================

def safe_name(name):

    name = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        name
    )

    return name[:80].strip(" .") or "products"


# ==================================================
# ส่วนที่ 16 : บันทึกข้อมูลเป็น JSON
# ==================================================

def save_json(
    category,
    subcategory,
    category_url,
    target,
    products,
    all_links,
    duplicate_current,
    duplicate_previous,
    existing_count,
    status
):

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    # สร้างโฟลเดอร์แยกตามหมวดหลัก
    folder = (
        OUTPUT_FOLDER / safe_name(category)
    )

    folder.mkdir(
        parents=True,
        exist_ok=True
    )

    output_file = folder / (
        f"{safe_name(subcategory)}"
        f"_{timestamp}.json"
    )

    # จำกัดจำนวนสินค้าตามเป้าหมาย
    selected_products = list(
        products.values()
    )[:target]

    filtered_products = [

        {
            "no": index,
            **product
        }

        for index, product in enumerate(
            selected_products,
            start=1
        )

    ]

    raw_product_count = sum(

        link["link_type"] == "Product"

        for link in all_links

    )

    # สร้างข้อมูลสำหรับบันทึก
    output = {

        "category": category,

        "subcategory": subcategory,

        "category_id": extract_category_id(
            category_url
        ),

        "category_url": category_url,

        "product_links": filtered_products,

        "all_links": all_links,

        "summary": {

            "target": target,

            "existing_products":
                existing_count,

            "total_links":
                len(all_links),

            "raw_product_count":
                raw_product_count,

            "non_product_links": (
                len(all_links)
                - raw_product_count
            ),

            "duplicate_current_run":
                duplicate_current,

            "duplicate_previous_runs":
                duplicate_previous,

            "duplicate_total": (
                duplicate_current
                + duplicate_previous
            ),

            "unique_new_products_found":
                len(products),

            "new_products_saved":
                len(filtered_products),

            "excluded_by_target": max(
                0,
                len(products) - target
            ),

            "target_reached":
                len(products) >= target,

            "products_with_name": sum(
                p["product_name"] is not None
                for p in filtered_products
            ),

            "products_with_price": sum(
                p["price"] is not None
                for p in filtered_products
            ),

            "products_with_sold": sum(
                p["sold"] is not None
                for p in filtered_products
            ),

            "link_types": dict(
                Counter(
                    link["link_type"]
                    for link in all_links
                )
            ),

            "category_source":
                "Source category page",

            "status": status,

            "deduplication_key":
                "Shop ID + Item ID",

            "saved_date":
                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )

        }

    }

    # สร้างไฟล์ใหม่เท่านั้น
    # ไม่อนุญาตให้บันทึกทับไฟล์เก่า
    counter = 1

    while True:

        try:

            with open(
                output_file,
                "x",
                encoding="utf-8"
            ) as file:

                json.dump(
                    output,
                    file,
                    ensure_ascii=False,
                    indent=4,
                    allow_nan=False
                )

            break

        except FileExistsError:

            output_file = folder / (
                f"{safe_name(subcategory)}"
                f"_{timestamp}_{counter}.json"
            )

            counter += 1

    return output_file


# ==================================================
# ส่วนที่ 17 : โปรแกรมหลัก
# ==================================================

def main():

    print("=" * 50)

    print("Shopee Category Collector V2")

    print("=" * 50)

    print("Output:", OUTPUT_FOLDER)

    # อ่าน Category Mapping
    categories = load_categories()

    # อ่านสินค้าเก่าทุกหมวดหมู่
    existing_ids = load_existing_products()

    # เลือกหมวดหลัก
    category = select_menu(
        "เลือกหมวดหลัก",
        list(categories.keys())
    )

    # เลือกหมวดย่อย
    subcategory = select_menu(
        "เลือกหมวดย่อย",
        list(categories[category].keys())
    )

    # อ่าน URL หมวดหมู่
    category_url = categories[
        category
    ][subcategory]

    category_id = extract_category_id(
        category_url
    )

    if not category_id:

        print("Category URL ไม่ถูกต้อง")

        return

    # กำหนดจำนวนสินค้าเป้าหมาย
    while True:

        try:

            target = int(
                input(
                    "\nจำนวนสินค้าใหม่ที่ต้องการ: "
                )
            )

            if target > 0:

                break

        except ValueError:

            pass

        print("กรุณากรอกจำนวนมากกว่า 0")

    print("\n======================================")

    print("หมวดหลัก:", category)

    print("หมวดย่อย:", subcategory)

    print("Category ID:", category_id)

    print("เป้าหมาย:", target)

    print("URL:", category_url)

    print("======================================")

    # ตัวแปรเก็บข้อมูลรอบปัจจุบัน
    products = {}

    all_links = []

    duplicate_current = 0

    duplicate_previous = 0

    driver = None

    status = "Incomplete"

    try:

        # ==========================================
        # เปิด Chrome
        # ==========================================

        print("\nกำลังเปิด Google Chrome...")

        driver = webdriver.Chrome()

        driver.set_page_load_timeout(30)

        driver.set_script_timeout(20)

        # เปิดหน้าหมวดหมู่ที่เลือก
        driver.get(category_url)


        # ==========================================
        # ตรวจสอบการเข้าถึงเว็บไซต์
        # ==========================================

        access_status = check_access(driver)

        # กรณีเป็นหน้า Login ตามปกติ
        if access_status == "LOGIN_REQUIRED":

            print("\nกรุณาเข้าสู่ระบบ Shopee")

            print("เข้าสู่ระบบด้วยตัวเองใน Chrome")

            input(
                "เมื่อเข้าสู่ระบบเรียบร้อย "
                "กด Enter: "
            )

            access_status = check_access(driver)

        # หยุดหากเว็บไซต์ปฏิเสธการเข้าถึง
        if access_status != "NORMAL":

            status = access_status

            show_access_error(status)

            return

        print("\nเปิดเว็บไซต์เรียบร้อย")

        print(
            "กรุณาตรวจสอบว่าอยู่ในหมวด:",
            subcategory
        )

        print(
            "สามารถเลื่อนหน้าเพื่อโหลดสินค้าเพิ่มเติม"
        )


        # ==========================================
        # เริ่มรวบรวมข้อมูล
        # ==========================================

        while len(products) < target:

            command = input(
                "\nกด Enter เพื่อเก็บข้อมูล "
                "หรือพิมพ์ q เพื่อจบ: "
            ).strip().lower()

            if command == "q":

                status = "Stopped by User"

                break


            # ======================================
            # ตรวจสอบสถานะก่อนอ่านข้อมูลทุกครั้ง
            # ======================================

            access_status = check_access(driver)

            if access_status != "NORMAL":

                status = access_status

                show_access_error(status)

                break


            # ======================================
            # ตรวจสอบหมวดหมู่ปัจจุบัน
            # ======================================

            source_url = driver.current_url

            current_category_id = (
                extract_category_id(source_url)
            )

            if current_category_id != category_id:

                print(
                    "\nหน้าปัจจุบันไม่ตรงกับหมวดที่เลือก"
                )

                print(
                    "กรุณากลับไปยังหน้าหมวดเดิม"
                )

                print("URL หมวด:", category_url)

                continue


            # ======================================
            # อ่านข้อมูลจากหน้าเว็บไซต์
            # ======================================

            collected_date = datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )

            data = collect_batch(driver)

            before = len(products)


            # ======================================
            # กรองลิงก์สินค้า
            # ======================================

            for item in data:

                original_url = item.get(
                    "url", ""
                ).strip()

                details = item.get(
                    "text", ""
                )

                if not original_url:

                    continue

                # เก็บลิงก์ก่อนกรองทั้งหมด
                all_links.append({

                    "no": len(all_links) + 1,

                    "link_type":
                        classify_link(original_url),

                    "original_url":
                        original_url,

                    "source_url":
                        source_url

                })

                # ตรวจสอบว่าเป็นลิงก์สินค้าหรือไม่
                ids = extract_product_id(
                    original_url
                )

                if not ids:

                    continue

                shop_id, item_id = ids

                # Composite Key
                key = (
                    str(shop_id),
                    str(item_id)
                )


                # ==================================
                # กรองสินค้าซ้ำกับไฟล์เก่า
                # ==================================

                if key in existing_ids:

                    duplicate_previous += 1

                    continue


                # ==================================
                # แยกรายละเอียดสินค้า
                # ==================================

                name = extract_name(details)

                price = extract_price(details)

                sold = extract_sold(details)


                # ==================================
                # กรองซ้ำภายในรอบปัจจุบัน
                # ==================================

                if key in products:

                    duplicate_current += 1

                    existing = products[key]

                    # เติมข้อมูลในช่องที่ว่าง
                    for field, value in (

                        ("product_name", name),

                        ("price", price),

                        ("sold", sold)

                    ):

                        if existing[field] is None:

                            existing[field] = value

                    continue


                # ==================================
                # บันทึกเฉพาะสินค้าใหม่
                # ==================================

                products[key] = {

                    "product_name":
                        name,

                    "original_url":
                        original_url,

                    "product_url": (
                        "https://shopee.co.th/product/"
                        f"{shop_id}/{item_id}"
                    ),

                    "shop_id":
                        shop_id,

                    "item_id":
                        item_id,

                    "category":
                        category,

                    "subcategory":
                        subcategory,

                    "category_id":
                        category_id,

                    "source_url":
                        source_url,

                    "collected_date":
                        collected_date,

                    "price":
                        price,

                    "sold":
                        sold

                }


            # ======================================
            # แสดงความคืบหน้า
            # ======================================

            print("\n======================================")

            print(
                "สินค้าใหม่จากการอ่านครั้งนี้:",
                len(products) - before
            )

            print(
                "ซ้ำกับไฟล์เก่า:",
                duplicate_previous
            )

            print(
                "ซ้ำภายในรอบ:",
                duplicate_current
            )

            print(
                f"สินค้าใหม่ทั้งหมด: "
                f"{len(products)}/{target}"
            )

            print("======================================")


            # ======================================
            # ตรวจสอบจำนวนเป้าหมาย
            # ======================================

            if len(products) >= target:

                status = "Completed"

                print("\nครบจำนวนเป้าหมายแล้ว")

                break

            if len(products) == before:

                print("\nไม่พบสินค้าใหม่เพิ่มเติม")

            print(
                "\nหากต้องการเก็บเพิ่ม "
                "ให้เลื่อนหน้าหรือกดหน้าถัดไป"
            )

            print(
                "จากนั้นกลับมากด Enter"
            )


    # ==============================================
    # ส่วนที่ 18 : จัดการข้อผิดพลาด
    # ==============================================

    except KeyboardInterrupt:

        status = "Stopped by User"

        print("\nผู้ใช้สั่งหยุดโปรแกรม")

    except TimeoutException:

        status = "Timeout"

        print("\nเว็บไซต์ใช้เวลาโหลดเกินกำหนด")

    except WebDriverException as error:

        status = "WebDriver Error"

        print("\nเกิดข้อผิดพลาดจาก Selenium")

        print("รายละเอียด:", error)

    except Exception as error:

        status = "Error"

        print("\nเกิดข้อผิดพลาด")

        print("ประเภท:", type(error).__name__)

        print("รายละเอียด:", error)


    # ==============================================
    # ส่วนที่ 19 : สรุปผลและบันทึก JSON
    # ==============================================

    finally:

        print("\n======================================")

        print("สรุปผลการทำงาน")

        print("======================================")

        print("หมวดหลัก:", category)

        print("หมวดย่อย:", subcategory)

        print("สถานะ:", status)

        print("เป้าหมาย:", target)

        print(
            "ลิงก์ทั้งหมด:",
            len(all_links)
        )

        print(
            "สินค้าเดิมในระบบ:",
            len(existing_ids)
        )

        print(
            "สินค้าซ้ำกับไฟล์เก่า:",
            duplicate_previous
        )

        print(
            "สินค้าซ้ำภายในรอบ:",
            duplicate_current
        )

        print(
            "สินค้าใหม่ที่พบ:",
            len(products)
        )

        try:

            # บันทึกเฉพาะเมื่อมีสินค้าใหม่
            if products:

                output_file = save_json(

                    category,

                    subcategory,

                    category_url,

                    target,

                    products,

                    all_links,

                    duplicate_current,

                    duplicate_previous,

                    len(existing_ids),

                    status

                )

                print(
                    "\nบันทึกสินค้าใหม่:",
                    min(len(products), target)
                )

                print(
                    "บันทึก JSON สำเร็จ:",
                    output_file
                )

            else:

                print(
                    "\nไม่มีสินค้าใหม่ "
                    "ไม่สร้างไฟล์ JSON"
                )

        except Exception as error:

            print("\nบันทึกไฟล์ไม่สำเร็จ")

            print("รายละเอียด:", error)

        finally:

            # ปิด Chrome เมื่อจบการทำงาน
            if driver is not None:

                try:

                    driver.quit()

                except WebDriverException:

                    print(
                        "ไม่สามารถปิด Chrome ผ่าน Selenium ได้"
                    )

            print("\nจบการทำงาน")


# ==================================================
# ส่วนที่ 20 : เริ่มต้นโปรแกรม
# ==================================================

if __name__ == "__main__":

    try:

        main()

    except KeyboardInterrupt:

        print("\nผู้ใช้สั่งหยุดโปรแกรม")

    except Exception as error:

        print("\nไม่สามารถเริ่มโปรแกรมได้")

        print("รายละเอียด:", error)
