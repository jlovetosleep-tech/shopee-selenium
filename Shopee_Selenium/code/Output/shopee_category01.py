
# ==================================================
# Shopee Category Collector - JSON Version
# Python + Selenium + Category Mapping
# ==================================================

from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from urllib.parse import urlparse
from pathlib import Path
from datetime import datetime
from collections import Counter

import json
import re


# ==================================================
# 1. ตั้งค่าตำแหน่งไฟล์
# ==================================================

BASE_DIR = Path(__file__).resolve().parent

CATEGORY_FILE = BASE_DIR / "categories.json"

OUTPUT_FOLDER = BASE_DIR / "Output"

OUTPUT_FOLDER.mkdir(exist_ok=True)


# ==================================================
# 2. อ่านไฟล์ Category Mapping
# ==================================================

def load_categories():

    with open(
        CATEGORY_FILE,
        "r",
        encoding="utf-8"
    ) as file:

        return json.load(file)


# ==================================================
# 3. ฟังก์ชันแสดงเมนูให้ผู้ใช้เลือก
# ==================================================

def select_menu(title, items):

    print("\n" + "=" * 50)
    print(title)
    print("=" * 50)

    for index, name in enumerate(items, start=1):

        print(f"{index}. {name}")

    while True:

        try:

            choice = int(input("\nเลือกหมายเลข: "))

            if 1 <= choice <= len(items):

                return items[choice - 1]

        except ValueError:

            pass

        print("กรุณาเลือกหมายเลขให้ถูกต้อง")


# ==================================================
# 4. ตรวจสอบการเข้าถึง Shopee
# ==================================================

def access_blocked(driver):

    parsed = urlparse(driver.current_url)

    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):

        return True

    path = parsed.path.lower()

    if any(word in path for word in (
        "/verify",
        "/captcha",
        "/login"
    )):

        return True

    body = driver.execute_script(
        "return document.body ? "
        "document.body.innerText : '';"
    )

    blocked_words = [
        "access denied",
        "too many requests",
        "verify you are human",
        "captcha",
        "การเข้าถึงถูกปฏิเสธ",
        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์"
    ]

    return any(
        word in (body or "").lower()
        for word in blocked_words
    )


# ==================================================
# 5. แยก Shop ID และ Item ID
# ==================================================

def extract_product_id(url):

    parsed = urlparse(url)

    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):

        return None

    if parsed.scheme not in ("http", "https"):

        return None

    # รูปแบบ URL ที่มีชื่อสินค้า

    match = re.search(
        r"-i\.(\d+)\.(\d+)/?$",
        parsed.path
    )

    if match:

        return match.groups()

    # รูปแบบ URL มาตรฐาน

    match = re.fullmatch(
        r"/product/(\d+)/(\d+)/?",
        parsed.path
    )

    if match:

        return match.groups()

    return None


# ==================================================
# 6. ตรวจสอบ Category ID
# ==================================================

def extract_category_id(url):

    parsed = urlparse(url)

    match = re.search(
        r"-cat\.(\d+(?:\.\d+)*)/?$",
        parsed.path
    )

    if match:

        return match.group(1)

    return None


# ==================================================
# 7. อ่านข้อมูลจากหน้าเว็บไซต์
# ==================================================

def collect_batch(driver):

    return driver.execute_script("""

        return Array.from(
            document.querySelectorAll('a[href]')
        ).map(a => ({

            url: a.href || '',

            text: a.innerText || ''

        }));

    """)


# ==================================================
# 8. แยกชื่อสินค้า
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

        if "฿" in line or "ขายแล้ว" in line:

            continue

        if line.lower() in excluded:

            continue

        if "%" in line and len(line) < 15:

            continue

        if re.fullmatch(r"[\d.,+\s]+", line):

            continue

        return line

    return None


# ==================================================
# 9. แยกราคาสินค้า
# ==================================================

def extract_price(text):

    prices = re.findall(
        r"฿\s*([\d,]+(?:\.\d+)?)",
        text
    )

    prices = list(dict.fromkeys(prices))

    if not prices:

        return None

    if len(prices) > 1:

        return " / ".join(prices)

    try:

        return float(
            prices[0].replace(",", "")
        )

    except ValueError:

        return prices[0]


# ==================================================
# 10. แยกยอดขาย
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
# 11. จำแนกประเภทลิงก์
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
# 12. ตั้งชื่อไฟล์ให้ Windows รองรับ
# ==================================================

def safe_name(name):

    name = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        name
    )

    return name.strip(" .")[:80] or "products"


# ==================================================
# 13. บันทึก JSON
# ==================================================

def save_json(
    category,
    subcategory,
    category_url,
    target,
    products,
    all_links,
    status
):

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    folder = OUTPUT_FOLDER / safe_name(category)

    folder.mkdir(exist_ok=True)

    output_file = folder / (
        f"{safe_name(subcategory)}_{timestamp}.json"
    )

    # จำกัดจำนวนสินค้าสุทธิตามเป้าหมาย

    selected_products = list(
        products.values()
    )[:target]

    filtered_products = [

        {"no": index, **product}

        for index, product in enumerate(
            selected_products,
            start=1
        )

    ]

    raw_product_count = sum(
        link["link_type"] == "Product"
        for link in all_links
    )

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

            "total_links": len(all_links),

            "raw_product_count": raw_product_count,

            "non_product_links": (
                len(all_links) - raw_product_count
            ),

            "duplicate_count": (
                raw_product_count - len(products)
            ),

            "unique_products_found": len(products),

            "unique_product_count": len(
                filtered_products
            ),

            "excluded_by_target": max(
                0, len(products) - target
            ),

            "target_reached": (
                len(products) >= target
            ),

            "link_types": dict(Counter(
                link["link_type"]
                for link in all_links
            )),

            "status": status,

            "deduplication_key": "Shop ID + Item ID"

        }

    }

    # โหมด x ป้องกันการบันทึกทับไฟล์เดิม

    with open(
        output_file,
        "x",
        encoding="utf-8"
    ) as file:

        json.dump(
            output,
            file,
            ensure_ascii=False,
            indent=4
        )

    return output_file


# ==================================================
# 14. โปรแกรมหลัก
# ==================================================

def main():

    categories = load_categories()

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

    # อ่าน URL จาก Category Mapping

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

            target = int(input(
                "\nจำนวนสินค้าที่ต้องการ: "
            ))

            if target > 0:

                break

        except ValueError:

            pass

        print("กรุณากรอกจำนวนมากกว่า 0")

    print("\nหมวดหลัก:", category)
    print("หมวดย่อย:", subcategory)
    print("Category ID:", category_id)
    print("เป้าหมาย:", target)
    print("URL:", category_url)

    products = {}
    all_links = []

    driver = None

    status = "Incomplete"

    try:

        # เปิด Chrome และเข้าหมวดที่เลือก

        driver = webdriver.Chrome()

        driver.set_page_load_timeout(30)

        driver.get(category_url)

        if access_blocked(driver):

            status = "Access Blocked"

            print("เว็บไซต์ปฏิเสธการเข้าถึง")

            return

        print("\nเปิดหมวดหมู่เรียบร้อย")

        # อ่านข้อมูลจนกว่าจะครบเป้าหมาย
        # ผู้ใช้เป็นผู้เปลี่ยนหน้าเว็บไซต์

        while len(products) < target:

            command = input(
                "\nเมื่อสินค้าโหลดเสร็จ กด Enter "
                "เพื่อเก็บข้อมูล หรือพิมพ์ q เพื่อจบ: "
            ).strip().lower()

            if command == "q":

                status = "Stopped by User"

                break

            # หยุดหากเว็บไซต์ปฏิเสธการเข้าถึง

            if access_blocked(driver):

                status = "Access Blocked"

                print("หยุดการเข้าถึงเว็บไซต์")

                break

            source_url = driver.current_url

            # ตรวจสอบว่าหน้าปัจจุบัน
            # ยังอยู่ในหมวดที่เลือก

            if (
                extract_category_id(source_url)
                != category_id
            ):

                print(
                    "หน้าปัจจุบันไม่ตรงกับหมวดที่เลือก"
                )

                print(
                    "กรุณากลับไปยังหน้าหมวดเดิม"
                )

                continue

            collected_date = datetime.now().strftime(
                "%Y-%m-%d %H:%M:%S"
            )

            data = collect_batch(driver)

            before = len(products)

            for item in data:

                url = item.get(
                    "url", ""
                ).strip()

                if not url:

                    continue

                text = item.get("text", "")

                # เก็บลิงก์ทั้งหมดก่อนกรอง

                all_links.append({

                    "no": len(all_links) + 1,

                    "link_type": classify_link(url),

                    "original_url": url,

                    "source_url": source_url

                })

                ids = extract_product_id(url)

                if not ids:

                    continue

                shop_id, item_id = ids

                key = (shop_id, item_id)

                # แยกรายละเอียดสินค้า

                name = extract_name(text)

                price = extract_price(text)

                sold = extract_sold(text)

                # กรองข้อมูลซ้ำ

                if key in products:

                    existing = products[key]

                    for field, value in (

                        ("product_name", name),
                        ("price", price),
                        ("sold", sold)

                    ):

                        if existing[field] is None:

                            existing[field] = value

                    continue

                # เก็บสินค้าที่ไม่ซ้ำ

                products[key] = {

                    "product_name": name,

                    "original_url": url,

                    "product_url": (
                        "https://shopee.co.th/product/"
                        f"{shop_id}/{item_id}"
                    ),

                    "shop_id": shop_id,

                    "item_id": item_id,

                    "category": category,

                    "subcategory": subcategory,

                    "category_id": category_id,

                    "source_url": source_url,

                    "collected_date": collected_date,

                    "price": price,

                    "sold": sold

                }

            print("\nพบลิงก์:", len(data))

            print(
                "สินค้าใหม่:",
                len(products) - before
            )

            print(
                f"สินค้าสุทธิ: "
                f"{len(products)}/{target}"
            )

            if len(products) >= target:

                status = "Completed"

                print("\nครบจำนวนเป้าหมายแล้ว")

                break

            print(
                "\nเลื่อนหน้าหรือกดหน้าถัดไป "
                "ในหมวดเดิม แล้วกลับมากด Enter"
            )

    except KeyboardInterrupt:

        status = "Stopped by User"

        print("\nผู้ใช้หยุดโปรแกรม")

    except WebDriverException as error:

        status = "WebDriver Error"

        print("\nเกิดข้อผิดพลาด:", error)

    finally:

        # บันทึกข้อมูลที่รวบรวมได้
        # แม้จะยังไม่ครบจำนวนเป้าหมาย

        try:

            output_file = save_json(

                category,

                subcategory,

                category_url,

                target,

                products,

                all_links,

                status

            )

            print("\nสถานะ:", status)

            print(
                "บันทึกสินค้าทั้งหมด:",
                min(len(products), target)
            )

            print(
                "บันทึกไฟล์ JSON:",
                output_file
            )

        finally:

            if driver is not None:

                driver.quit()

            print("\nจบการทำงาน")


# ==================================================
# 15. เริ่มต้นโปรแกรม
# ==================================================

if __name__ == "__main__":

    main()
