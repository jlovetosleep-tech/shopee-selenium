
# ==================================================
# Shopee Product Collector - JSON Version
# Python + Selenium
#
# - ดึงข้อมูลสินค้าจาก Shopee
# - กรองซ้ำด้วย Shop ID และ Item ID
# - บันทึกข้อมูลก่อนและหลังกรอง
# - บันทึกเป็น JSON
# - สร้างไฟล์ใหม่ทุกครั้ง ไม่เซฟทับ
# ==================================================


# ==================================================
# ส่วนที่ 1 : นำเข้าไลบรารี
# ==================================================

from selenium import webdriver

from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException
)

from urllib.parse import urlparse, parse_qs
from pathlib import Path
from datetime import datetime

import re
import json


# ==================================================
# ส่วนที่ 2 : ตั้งค่าโปรแกรม
# ==================================================

OUTPUT_FOLDER = (
    Path(__file__).resolve().parent / "Output"
)

OUTPUT_FOLDER.mkdir(exist_ok=True)

# เก็บลิงก์ทั้งหมดก่อนกรอง
all_links = []

# เก็บสินค้าที่ไม่ซ้ำกัน
product_links = {}

# จำนวนสินค้าก่อนกรอง
raw_product_count = 0

# จำนวนสินค้าซ้ำ
duplicate_count = 0


# ==================================================
# ส่วนที่ 3 : ตรวจสอบการเข้าถึงเว็บไซต์
# ==================================================

def access_blocked(driver, allow_login=False):

    # ตรวจสอบ URL ของหน้าปัจจุบัน
    parsed = urlparse(driver.current_url)

    path = parsed.path.lower()

    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):
        print("ไม่ได้อยู่ในเว็บไซต์ Shopee")
        return True

    if "/verify" in path or "/captcha" in path:

        print("เว็บไซต์ต้องการตรวจสอบความปลอดภัย")
        return True

    if "/login" in path and not allow_login:

        print("เว็บไซต์ต้องการเข้าสู่ระบบ")
        return True

    # อ่านข้อความจากหน้าเว็บไซต์
    body_text = driver.execute_script(
        "return document.body ? "
        "document.body.innerText : '';"
    )

    body_text = (body_text or "").lower()

    blocked_words = [
        "access denied",
        "too many requests",
        "verify you are human",
        "captcha",
        "การเข้าถึงถูกปฏิเสธ",
        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์"
    ]

    detected = [
        word for word in blocked_words
        if word in body_text
    ]

    if detected:

        print(f"ข้อความที่ตรวจพบ: {detected}")

        return True

    return False


# ==================================================
# ส่วนที่ 4 : แยก Shop ID และ Item ID
# ==================================================

def extract_product_id(url):

    parsed = urlparse(url)

    # Domain Filter
    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):
        return None

    if parsed.scheme not in ("http", "https"):
        return None

    # Regex Filter
    # รูปแบบที่ 1 : ชื่อสินค้า-i.ShopID.ItemID
    match = re.search(
        r"-i\.(\d+)\.(\d+)/?$",
        parsed.path
    )

    if match:
        return match.groups()

    # รูปแบบที่ 2 : /product/ShopID/ItemID
    match = re.fullmatch(
        r"/product/(\d+)/(\d+)/?",
        parsed.path
    )

    if match:
        return match.groups()

    return None


# ==================================================
# ส่วนที่ 5 : จำแนกประเภทลิงก์
# ==================================================

def classify_link(url):

    parsed = urlparse(url)

    if extract_product_id(url):
        return "Product"

    if "/find_similar_products" in parsed.path:
        return "Similar Products"

    if parsed.path == "/search":
        return "Search"

    if parsed.path == "/search_user":
        return "Search Shop"

    if parsed.path == "/cart":
        return "Cart"

    if "-cat." in parsed.path:
        return "Category"

    if parsed.path in ("", "/"):

        if parsed.hostname == "shopee.co.th":
            return "Homepage"

    return "Other"


# ==================================================
# ส่วนที่ 6 : ดึงคำค้นหาจาก URL
# ==================================================

def extract_keyword(url):

    parsed = urlparse(url)

    params = parse_qs(parsed.query)

    keyword = params.get(
        "keyword", [""]
    )[0]

    return keyword.strip()


# ==================================================
# ส่วนที่ 7 : แยกชื่อสินค้า
# ==================================================

def extract_name(text):

    lines = [
        line.strip()
        for line in text.splitlines()
        if line.strip()
    ]

    excluded = [
        "ขายแล้ว",
        "ส่งฟรี",
        "โฆษณา",
        "ส่วนลด",
        "flash sale",
        "shopee mall",
        "mall",
        "preferred",
        "ad"
    ]

    for line in lines:

        # ข้ามข้อความเกี่ยวกับราคา
        if "฿" in line:
            continue

        # ข้ามข้อความส่วนลด
        if "%" in line and len(line) < 15:
            continue

        # ข้ามป้ายกำกับสินค้า
        if line.lower() in excluded:
            continue

        # ข้ามข้อความยอดขาย
        if "ขายแล้ว" in line:
            continue

        # ข้ามข้อความที่เป็นตัวเลขอย่างเดียว
        if re.fullmatch(r"[\d.,+\s]+", line):
            continue

        # ข้ามข้อความสั้นเกินไป
        if len(line) < 5:
            continue

        return line

    # หากไม่พบชื่อ ให้บันทึกเป็น null ใน JSON
    return None


# ==================================================
# ส่วนที่ 8 : แยกราคาสินค้า
# ==================================================

def extract_price(text):

    prices = re.findall(
        r"฿\s*([\d,]+(?:\.\d+)?)",
        text
    )

    # หากไม่พบราคา
    if not prices:
        return None

    # กรองราคาที่ซ้ำกัน
    prices = list(dict.fromkeys(prices))

    # หากพบหลายราคา
    # เก็บราคาที่พบทั้งหมดโดยไม่เดาราคาจริง
    if len(prices) > 1:
        return " / ".join(prices)

    # แปลงราคาที่พบเป็นตัวเลข
    try:

        return float(
            prices[0].replace(",", "")
        )

    except ValueError:

        return prices[0]


# ==================================================
# ส่วนที่ 9 : แยกยอดขายสินค้า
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

    # หากไม่พบยอดขาย
    return None


# ==================================================
# ส่วนที่ 10 : อ่านข้อมูลแบบ Batch
# ==================================================

def collect_batch(driver):

    print(
        "\nกำลังอ่านข้อมูลจากหน้าเว็บไซต์...",
        flush=True
    )

    # ใช้ JavaScript อ่านองค์ประกอบลิงก์
    # จาก DOM ของหน้าปัจจุบันในครั้งเดียว

    data = driver.execute_script("""

        return Array.from(
            document.querySelectorAll('a[href]')
        ).map(a => {

            const rect = a.getBoundingClientRect();

            const style = window.getComputedStyle(a);

            return {

                url: a.href || '',

                text: a.innerText || '',

                visible: (
                    rect.width > 0 &&
                    rect.height > 0 &&
                    style.visibility !== 'hidden' &&
                    style.display !== 'none'
                )

            };

        });

    """)

    print(
        f"พบลิงก์ทั้งหมด: {len(data)}",
        flush=True
    )

    return data


# ==================================================
# ส่วนที่ 11 : บันทึกข้อมูลเป็น JSON
# ==================================================

def save_json(keyword, collected_date):

    # ตัดอักขระที่ Windows ไม่อนุญาต
    # ให้ใช้ในชื่อไฟล์

    safe_keyword = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        keyword
    ).strip(" .")

    safe_keyword = safe_keyword[:60]

    if not safe_keyword:
        safe_keyword = "products"

    # ใช้วันและเวลาตั้งชื่อไฟล์
    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    output_file = OUTPUT_FOLDER / (
        f"Shopee_{safe_keyword}_{timestamp}.json"
    )

    # ----------------------------------------------
    # ส่วนที่ 1 : Product Links
    # ข้อมูลสินค้าหลังกรองซ้ำ
    # ----------------------------------------------

    filtered_products = []

    for index, product in enumerate(
        product_links.values(),
        start=1
    ):

        filtered_products.append({

            "no": index,

            "product_name": product["name"],

            "original_url": product["original_url"],

            "product_url": product["product_url"],

            "shop_id": product["shop_id"],

            "item_id": product["item_id"],

            "keyword": product["keyword"],

            "collected_date": product["date"],

            "price": product["price"],

            "sold": product["sold"]

        })

    # ----------------------------------------------
    # ส่วนที่ 2 : All Links
    # ลิงก์ทั้งหมดก่อนคัดกรอง
    # ----------------------------------------------

    raw_links = []

    for index, link in enumerate(
        all_links,
        start=1
    ):

        raw_links.append({

            "no": index,

            "link_type": classify_link(link),

            "original_url": link

        })

    # ----------------------------------------------
    # ส่วนที่ 3 : Summary
    # สรุปผลการดึงข้อมูล
    # ----------------------------------------------

    summary = {

        "keyword": keyword,

        "collected_date": collected_date,

        "total_links": len(all_links),

        "unique_raw_urls": len(set(all_links)),

        "raw_product_count": raw_product_count,

        "non_product_links": (
            len(all_links) - raw_product_count
        ),

        "duplicate_count": duplicate_count,

        "unique_product_count": len(product_links),

        "products_with_name": sum(
            p["name"] is not None
            for p in product_links.values()
        ),

        "products_with_price": sum(
            p["price"] is not None
            for p in product_links.values()
        ),

        "products_with_sold": sum(
            p["sold"] is not None
            for p in product_links.values()
        ),

        "deduplication_key": "Shop ID + Item ID"

    }

    # ----------------------------------------------
    # รวมข้อมูลทั้งหมดไว้ใน JSON เดียว
    # ----------------------------------------------

    output_data = {

        "product_links": filtered_products,

        "all_links": raw_links,

        "summary": summary

    }

    # ----------------------------------------------
    # บันทึกไฟล์ JSON
    # ----------------------------------------------

    counter = 1

    while True:

        try:

            # ใช้โหมด x เพื่อสร้างไฟล์ใหม่เท่านั้น
            # ป้องกันการเขียนทับไฟล์เดิม

            with open(
                output_file,
                "x",
                encoding="utf-8"
            ) as file:

                json.dump(
                    output_data,
                    file,
                    ensure_ascii=False,
                    indent=4,
                    allow_nan=False
                )

            break

        except FileExistsError:

            output_file = OUTPUT_FOLDER / (
                f"Shopee_{safe_keyword}_{timestamp}"
                f"_{counter}.json"
            )

            counter += 1

    return output_file


# ==================================================
# ส่วนที่ 12 : เริ่มต้นโปรแกรม
# ==================================================

print("======================================")
print("    Shopee Product Collector JSON")
print("======================================")

print("\nกำลังเปิด Google Chrome...")

driver = None

try:

    # เปิด Chrome ผ่าน Selenium
    driver = webdriver.Chrome()

    driver.set_page_load_timeout(30)

    driver.set_script_timeout(20)

    # เปิดเว็บไซต์ Shopee
    driver.get("https://shopee.co.th/")

    # ตรวจสอบการเข้าถึงก่อนเริ่มค้นหา
    # อนุญาตให้ผู้ใช้เข้าสู่ระบบตามปกติได้
    # แต่หยุดหากพบ CAPTCHA หรือการปฏิเสธ

    if access_blocked(driver, allow_login=True):

        print("หยุดการทำงานเนื่องจากข้อจำกัดการเข้าถึง")

        raise SystemExit

    print("\nเปิด Shopee เรียบร้อย")

    print("กรุณาค้นหาสินค้าใน Chrome")

    print("ตัวอย่าง: iphone, ครีมกันแดด, น้ำหอม")

    print("สามารถเลื่อนหน้าเพื่อโหลดสินค้าเพิ่มเติม")

    # รอผู้ใช้ค้นหาสินค้า
    input(
        "\nเมื่อรายการสินค้าโหลดเสร็จ "
        "ให้กด Enter: "
    )


    # ==============================================
    # ส่วนที่ 13 : ตรวจสอบการเข้าถึง
    # ==============================================

    print("\nกำลังตรวจสอบหน้าเว็บไซต์...")

    if access_blocked(driver):

        print("หยุดการรวบรวมข้อมูล")

        raise SystemExit

    print("ไม่พบข้อความปฏิเสธการเข้าถึงที่กำหนด")


    # ==============================================
    # ส่วนที่ 14 : อ่านคำค้นหา
    # ==============================================

    current_url = driver.current_url

    keyword = extract_keyword(current_url)

    # หาก URL ไม่มีคำค้นหา
    # ให้ผู้ใช้กำหนดชื่อหมวดหมู่เอง

    if not keyword:

        keyword = input(
            "กรอกชื่อคำค้นหาหรือหมวดสินค้า: "
        ).strip()

    if not keyword:

        keyword = "products"

    # JSON ไม่รองรับ datetime โดยตรง
    # จึงแปลงเป็นข้อความก่อนบันทึก

    collected_date = datetime.now().strftime(
        "%Y-%m-%d %H:%M:%S"
    )

    print(f"\nคำค้นหา: {keyword}")

    print(f"URL ปัจจุบัน: {current_url}")


    # ==============================================
    # ส่วนที่ 15 : ดึงข้อมูลแบบ Batch
    # ==============================================

    data = collect_batch(driver)

    print("\nกำลังกรองข้อมูลสินค้า...")


    # ==============================================
    # ส่วนที่ 16 : คัดกรองข้อมูลสินค้า
    # ==============================================

    for item in data:

        original_url = item.get(
            "url", ""
        ).strip()

        details = item.get("text", "")

        # หากไม่มี URL ให้ข้าม
        if not original_url:
            continue

        # เก็บลิงก์ทั้งหมดก่อนกรอง
        all_links.append(original_url)

        # ตรวจสอบว่าเป็น URL สินค้าหรือไม่
        ids = extract_product_id(original_url)

        if not ids:
            continue

        raw_product_count += 1

        # แยกรหัสร้านค้าและรหัสสินค้า
        shop_id, item_id = ids

        # สร้าง Composite Key
        unique_key = (shop_id, item_id)

        # URL Normalization
        product_url = (
            f"https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        )

        # แยกรายละเอียดสินค้า
        name = extract_name(details)

        price = extract_price(details)

        sold = extract_sold(details)


        # ------------------------------------------
        # ตรวจสอบข้อมูลซ้ำ
        # ------------------------------------------

        if unique_key in product_links:

            duplicate_count += 1

            existing = product_links[unique_key]

            # หากข้อมูลเดิมไม่มีชื่อสินค้า
            # ให้เติมข้อมูลใหม่ที่อ่านได้

            if existing["name"] is None and name:

                existing["name"] = name

            # เติมราคาในช่องที่ไม่มีข้อมูล

            if (
                existing["price"] is None
                and price is not None
            ):

                existing["price"] = price

            # เติมยอดขายในช่องที่ไม่มีข้อมูล

            if existing["sold"] is None and sold:

                existing["sold"] = sold

            # ไม่บันทึกสินค้าซ้ำเป็นรายการใหม่
            continue


        # ------------------------------------------
        # เก็บสินค้าที่ไม่ซ้ำ
        # ------------------------------------------

        product_links[unique_key] = {

            "name": name,

            "original_url": original_url,

            "product_url": product_url,

            "shop_id": shop_id,

            "item_id": item_id,

            "keyword": keyword,

            "date": collected_date,

            "price": price,

            "sold": sold

        }

        # แสดงความคืบหน้าทุก 10 รายการ
        if len(product_links) % 10 == 0:

            print(
                f"พบสินค้าแล้ว: "
                f"{len(product_links)} รายการ",
                flush=True
            )


    # ==============================================
    # ส่วนที่ 17 : แสดงผลการดึงข้อมูล
    # ==============================================

    print("\n======================================")
    print("           สรุปผลการดึงข้อมูล")
    print("======================================")

    print(f"คำค้นหา: {keyword}")

    print(f"ลิงก์ทั้งหมด: {len(all_links)}")

    print(
        f"ลิงก์สินค้าก่อนกรอง: "
        f"{raw_product_count}"
    )

    print(f"ลิงก์สินค้าซ้ำ: {duplicate_count}")

    print(
        f"ลิงก์สินค้าสุทธิ: "
        f"{len(product_links)}"
    )

    print("======================================")


    # ==============================================
    # ส่วนที่ 18 : บันทึก JSON
    # ==============================================

    print("\nกำลังสร้างไฟล์ JSON...")

    if not product_links:

        print("ไม่พบลิงก์สินค้าในหน้าปัจจุบัน")

    output_file = save_json(
        keyword,
        collected_date
    )

    print("\nบันทึกไฟล์ JSON สำเร็จ")

    print(f"ตำแหน่งไฟล์: {output_file}")

    print("\nภายในไฟล์มีข้อมูล 3 ส่วน")

    print("1. product_links")
    print("2. all_links")
    print("3. summary")

    input("\nกด Enter เพื่อปิด Chrome")


# ==================================================
# ส่วนที่ 19 : จัดการข้อผิดพลาด
# ==================================================

except KeyboardInterrupt:

    print("\nผู้ใช้งานสั่งหยุดโปรแกรม")

except TimeoutException:

    print("\nเว็บไซต์ใช้เวลาโหลดเกินกำหนด")

except PermissionError:

    print("\nไม่สามารถบันทึกไฟล์ได้")

    print("กรุณาตรวจสอบโฟลเดอร์ Output")

except WebDriverException as e:

    print("\nเกิดข้อผิดพลาดจาก Selenium")

    print(f"รายละเอียด: {e}")

except Exception as e:

    print("\nเกิดข้อผิดพลาด")

    print(f"ประเภท: {type(e).__name__}")

    print(f"รายละเอียด: {e}")


# ==================================================
# ส่วนที่ 20 : ปิดโปรแกรม
# ==================================================

finally:

    print("\nกำลังปิด Google Chrome...")

    if driver is not None:

        driver.quit()

    print("จบการทำงาน")
