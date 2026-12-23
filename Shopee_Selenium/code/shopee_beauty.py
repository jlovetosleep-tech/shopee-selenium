
# ==================================================
# Shopee Beauty Product Collector
# โปรแกรมรวบรวมลิงก์สินค้าหมวดความงามจาก Shopee
# ด้วย Python + Selenium สูงสุด 1,000 รายการ
# ==================================================


# ==================================================
# ส่วนที่ 1 : นำเข้าไลบรารีที่จำเป็น (Import Library)
# ==================================================

# ใช้ควบคุมเว็บเบราว์เซอร์ Google Chrome
from selenium import webdriver

# ใช้ค้นหาองค์ประกอบต่าง ๆ บนหน้าเว็บไซต์
from selenium.webdriver.common.by import By

# ใช้จัดการกรณีองค์ประกอบหน้าเว็บเปลี่ยนแปลง
# ระหว่างที่โปรแกรมกำลังอ่านข้อมูล
from selenium.common.exceptions import StaleElementReferenceException

# Workbook ใช้สร้างไฟล์ Excel
# load_workbook ใช้เปิดไฟล์ Excel เดิม
from openpyxl import Workbook, load_workbook

# quote ใช้แปลงคำค้นภาษาไทยให้ใช้กับ URL ได้
# urlparse ใช้แยกส่วนประกอบของ URL
from urllib.parse import quote, urlparse

# ใช้จัดการตำแหน่งและชื่อไฟล์
from pathlib import Path

# ใช้บันทึกวันที่และเวลาที่ดึงข้อมูล
from datetime import datetime

# ใช้นับจำนวนสินค้าของแต่ละหมวด
from collections import Counter

# ใช้ตรวจสอบรูปแบบ URL และแยกรหัสสินค้า
import re

# ใช้กำหนดระยะเวลารอให้เว็บไซต์โหลดข้อมูล
import time


# ==================================================
# ส่วนที่ 2 : ตั้งค่าโปรแกรม (Configuration)
# ==================================================

# จำนวนสินค้าสูงสุดที่ต้องการรวบรวม
TARGET = 1000

# จำนวนครั้งที่เลื่อนหน้าจอต่อหนึ่งหน้า
SCROLL_ROUNDS = 12

# ระยะเวลารอหลังเลื่อนหน้าจอ หน่วยเป็นวินาที
DELAY = 3

# กำหนดชื่อและตำแหน่งไฟล์ Excel
# ให้บันทึกไว้ในโฟลเดอร์เดียวกับไฟล์ Python
OUTPUT = (
    Path(__file__).resolve().parent
    / "shopee_beauty_1000.xlsx"
)

# Dictionary สำหรับจัดเก็บข้อมูลสินค้า
# ใช้ URL เป็น Key เพื่อป้องกันข้อมูลซ้ำ
products = {}


# ==================================================
# ส่วนที่ 3 : รับคำค้นหาหลายหมวดจากผู้ใช้งาน
# ==================================================

# รับชื่อหมวดย่อยจากผู้ใช้งาน
category_input = input(
    "กรอกหมวดย่อย คั่นด้วยเครื่องหมาย , : "
)

# split(",") ใช้แยกข้อความตามเครื่องหมายจุลภาค
# strip() ใช้ลบช่องว่างด้านหน้าและด้านหลัง
# dict.fromkeys() ใช้ลบชื่อหมวดที่ซ้ำกัน
categories = list(dict.fromkeys(
    c.strip()
    for c in category_input.split(",")
    if c.strip()
))

# ตรวจสอบว่าผู้ใช้งานกรอกอย่างน้อย 1 หมวด
if not categories:
    print("กรุณากรอกหมวดย่อยอย่างน้อย 1 หมวด")
    raise SystemExit


# ==================================================
# ส่วนที่ 4 : คำนวณจำนวนสินค้าต่อหมวด
# ==================================================

# divmod() ใช้หารและหาเศษพร้อมกัน
# เช่น 1000 รายการ / 10 หมวด
# base = 100 และ remainder = 0
base, remainder = divmod(
    TARGET, len(categories)
)

# สร้าง Dictionary เก็บจำนวนเป้าหมายแต่ละหมวด
# หากหารไม่ลงตัว จะกระจายเศษให้หมวดแรก ๆ
quotas = {
    category: base + (i < remainder)
    for i, category in enumerate(categories)
}


# ==================================================
# ส่วนที่ 5 : โหลดข้อมูลจากไฟล์ Excel เดิม
# ==================================================

# ตรวจสอบว่ามีไฟล์ Excel จากการทำงานครั้งก่อนหรือไม่
if OUTPUT.exists():

    # เปิดไฟล์ Excel เดิม
    wb = load_workbook(OUTPUT)

    # เลือก Sheet หลัก
    ws = wb.active

    # อ่านข้อมูลตั้งแต่แถวที่ 2
    # เนื่องจากแถวที่ 1 เป็นหัวตาราง
    for row in ws.iter_rows(
        min_row=2,
        values_only=True
    ):

        # ตรวจสอบว่าข้อมูลมีครบ 8 คอลัมน์
        # และมี URL อยู่ในคอลัมน์ที่ 5
        if len(row) >= 8 and row[4]:

            # นำข้อมูลเดิมกลับมาเก็บใน Dictionary
            products[row[4]] = list(row[1:8])

    # ปิดไฟล์ Excel หลังอ่านข้อมูลเสร็จ
    wb.close()

# แสดงจำนวนข้อมูลเดิมและเป้าหมาย
print(f"\nข้อมูลเดิม: {len(products)} รายการ")
print(f"เป้าหมาย: {TARGET} รายการ")

# แสดงจำนวนสินค้าที่ต้องการในแต่ละหมวด
for category in categories:
    print(f"- {category}: {quotas[category]} รายการ")


# ==================================================
# ส่วนที่ 6 : ฟังก์ชันนับสินค้าแต่ละหมวด
# ==================================================

def category_count(category):

    # นับจำนวนสินค้าที่มีชื่อหมวดย่อยตรงกัน
    return sum(
        1 for data in products.values()
        if data[1] == category
    )


# ==================================================
# ส่วนที่ 7 : ฟังก์ชันบันทึกข้อมูลลง Excel
# ==================================================

def save_excel():

    # สร้างไฟล์ Excel ใหม่จากข้อมูลที่สะสมไว้
    wb = Workbook()

    # เลือก Sheet หลัก
    ws = wb.active

    # ตั้งชื่อ Sheet
    ws.title = "Beauty Products"

    # สร้างหัวตารางทั้งหมด 8 คอลัมน์
    ws.append([
        "No.",                 # ลำดับสินค้า
        "Category",            # หมวดหลัก
        "Subcategory",         # หมวดย่อย
        "Product Details",     # รายละเอียดสินค้า
        "Product URL",         # ลิงก์สินค้า
        "Shop ID",             # รหัสร้านค้า
        "Item ID",             # รหัสสินค้า
        "Collected Date"       # วันที่ดึงข้อมูล
    ])

    # วนลูปนำข้อมูลสินค้าทั้งหมดมาใส่ Excel
    # enumerate ใช้สร้างลำดับ เริ่มจาก 1
    for index, data in enumerate(
        products.values(), start=1
    ):

        # เพิ่มข้อมูลลงในแต่ละแถว
        ws.append([index] + data)

        # เลือกเซลล์ที่เก็บ URL
        cell = ws.cell(index + 1, 5)

        # ทำให้ URL สามารถกดเปิดเว็บไซต์ได้
        cell.hyperlink = data[3]

        # กำหนดรูปแบบข้อความเป็น Hyperlink
        cell.style = "Hyperlink"

    # กำหนดความกว้างของแต่ละคอลัมน์
    widths = [
        8, 20, 30, 65,
        65, 20, 20, 24
    ]

    for i, width in enumerate(
        widths, start=1
    ):

        # chr(64+i) ใช้แปลงตัวเลขเป็น A, B, C...
        ws.column_dimensions[
            chr(64 + i)
        ].width = width

    # ล็อกหัวตารางเมื่อเลื่อนลง
    ws.freeze_panes = "A2"

    # เปิดตัวกรองข้อมูลใน Excel
    ws.auto_filter.ref = ws.dimensions

    # ----------------------------------------------
    # สร้าง Sheet สรุปจำนวนสินค้าแต่ละหมวด
    # ----------------------------------------------

    summary = wb.create_sheet("Summary")

    # สร้างหัวตารางหน้าสรุป
    summary.append([
        "Subcategory",
        "Collected",
        "Target"
    ])

    # นับจำนวนสินค้าในแต่ละหมวด
    counts = Counter(
        data[1]
        for data in products.values()
    )

    # เพิ่มจำนวนสินค้าที่เก็บได้และเป้าหมาย
    for category in dict.fromkeys(
        categories + list(counts)
    ):
        summary.append([
            category,
            counts[category],
            quotas.get(category)
        ])

    # เพิ่มแถวสรุปจำนวนสินค้าทั้งหมด
    summary.append([
        "Total",
        len(products),
        TARGET
    ])

    # กำหนดความกว้างคอลัมน์หน้าสรุป
    summary.column_dimensions["A"].width = 35
    summary.column_dimensions["B"].width = 20
    summary.column_dimensions["C"].width = 20

    # บันทึกไฟล์ Excel
    wb.save(OUTPUT)

    # ปิดไฟล์หลังบันทึกเสร็จ
    wb.close()


# ==================================================
# ส่วนที่ 8 : ตรวจสอบการปฏิเสธการเข้าถึง
# ==================================================

def access_blocked(driver):

    # อ่านข้อความทั้งหมดที่แสดงบนหน้าเว็บไซต์
    # lower() ใช้แปลงตัวอักษรอังกฤษเป็นตัวพิมพ์เล็ก
    text = driver.find_element(
        By.TAG_NAME, "body"
    ).text.lower()

    # ข้อความที่อาจบ่งบอกว่าถูกจำกัดการเข้าถึง
    blocked_words = [
        "access denied",
        "too many requests",
        "verify you are human",
        "captcha",
        "การเข้าถึงถูกปฏิเสธ",
        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์"
    ]

    # หากพบข้อความอย่างน้อยหนึ่งคำ
    # จะคืนค่า True เพื่อแจ้งให้โปรแกรมหยุดทำงาน
    return any(
        word in text
        for word in blocked_words
    )


# ==================================================
# ส่วนที่ 9 : ฟังก์ชันรวบรวมลิงก์สินค้า
# ==================================================

def collect_products(driver, category):

    # ค้นหาองค์ประกอบ HTML ที่เป็นลิงก์ทั้งหมด
    # a หมายถึง HTML Anchor Tag
    # href คือที่อยู่ URL ของลิงก์
    elements = driver.find_elements(
        By.CSS_SELECTOR, "a[href]"
    )

    # วนตรวจสอบลิงก์ทีละรายการ
    for element in elements:

        # หยุดเมื่อเก็บสินค้าครบ 1000 รายการ
        if len(products) >= TARGET:
            break

        # หยุดเมื่อครบจำนวนเป้าหมายของหมวดนี้
        if category_count(category) >= quotas[category]:
            break

        try:

            # อ่าน URL จาก HTML Attribute ชื่อ href
            link = element.get_attribute("href")

            # หากไม่มี URL ให้ข้ามรายการนี้
            if not link:
                continue

            # เก็บเฉพาะองค์ประกอบที่แสดงบนหน้าเว็บ
            if not element.is_displayed():
                continue

            # แยกส่วนประกอบของ URL
            parsed = urlparse(link)

            # ตรวจสอบว่าเป็นเว็บไซต์ Shopee ประเทศไทย
            if parsed.hostname not in (
                "shopee.co.th",
                "www.shopee.co.th"
            ):
                continue

            # ตรวจสอบรูปแบบ URL ของสินค้า
            # และดึง Shop ID กับ Item ID ออกมา
            match = re.search(
                r"(?:-i\.|/product/)(\d+)[./](\d+)(?:/|$)",
                parsed.path
            )

            # หากไม่ตรงกับรูปแบบ URL สินค้า ให้ข้าม
            if not match:
                continue

            # แยกรหัสร้านค้าและรหัสสินค้า
            shop_id, item_id = match.groups()

            # สร้างลิงก์สินค้าในรูปแบบมาตรฐาน
            # ตัดพารามิเตอร์เพิ่มเติมออกจาก URL
            product_url = (
                f"https://shopee.co.th/product/"
                f"{shop_id}/{item_id}"
            )

            # ตรวจสอบว่าลิงก์นี้เคยบันทึกแล้วหรือยัง
            # หากมีอยู่แล้วจะไม่นำมาบันทึกซ้ำ
            if product_url in products:
                continue

            # บันทึกข้อมูลสินค้าใหม่ลง Dictionary
            products[product_url] = [
                "ความงาม",              # หมวดหลัก
                category,               # หมวดย่อย
                element.text.strip(),   # ข้อความสินค้า
                product_url,            # ลิงก์สินค้า
                shop_id,                # รหัสร้านค้า
                item_id,                # รหัสสินค้า

                # บันทึกวันและเวลาปัจจุบัน
                datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )
            ]

        # หากองค์ประกอบหน้าเว็บเปลี่ยนระหว่างอ่านข้อมูล
        # ให้ข้ามรายการนั้นโดยไม่หยุดทั้งโปรแกรม
        except StaleElementReferenceException:
            continue


# ==================================================
# ส่วนที่ 10 : ตรวจสอบก่อนเริ่มทำงาน
# ==================================================

# หากไฟล์เดิมมีสินค้าครบตามเป้าหมายแล้ว
# ไม่จำเป็นต้องเปิดเบราว์เซอร์อีก
if len(products) >= TARGET:
    print("ข้อมูลครบตามเป้าหมายแล้ว")
    raise SystemExit

# เปิด Google Chrome ด้วย Selenium
driver = webdriver.Chrome()

# ตัวแปรควบคุมการหยุดโปรแกรม
# False หมายถึงยังสามารถทำงานต่อได้
stop_program = False


# ==================================================
# ส่วนที่ 11 : การทำงานหลัก (Main Program)
# ==================================================

try:

    # วนลูปค้นหาสินค้าตามหมวดที่ผู้ใช้กรอก
    for category in categories:

        # ตรวจสอบว่ามีคำสั่งหยุดโปรแกรมหรือไม่
        if stop_program:
            break

        # ตรวจสอบจำนวนสินค้ารวม
        if len(products) >= TARGET:
            break

        # อ่านจำนวนเป้าหมายของหมวดปัจจุบัน
        quota = quotas[category]

        # หากหมวดนี้ครบแล้ว ให้ข้ามไปหมวดถัดไป
        if category_count(category) >= quota:
            print(f"หมวด {category} ครบแล้ว")
            continue

        # แสดงข้อมูลหมวดที่กำลังทำงาน
        print("\n==========================")
        print(f"หมวดสินค้า: {category}")
        print(f"เป้าหมาย: {quota} รายการ")
        print("==========================")

        # สร้าง URL สำหรับค้นหาสินค้าบน Shopee
        # quote() ช่วยแปลงคำค้นภาษาไทย
        url = (
            "https://shopee.co.th/search?keyword="
            + quote(category)
        )

        # เปิดหน้าค้นหาสินค้าใน Google Chrome
        driver.get(url)

        # ทำงานซ้ำจนกว่าจะครบจำนวนของหมวด
        while category_count(category) < quota:

            # ตรวจสอบจำนวนสินค้ารวม
            if len(products) >= TARGET:
                break

            # รับคำสั่งจากผู้ใช้งาน
            command = input(
                "\nเมื่อสินค้าโหลดเสร็จ กด Enter\n"
                "พิมพ์ n เพื่อไปหมวดถัดไป\n"
                "พิมพ์ q เพื่อหยุดโปรแกรม\n"
                "คำสั่ง: "
            ).strip().lower()

            # q หมายถึงหยุดการทำงานทั้งหมด
            if command == "q":
                stop_program = True
                break

            # n หมายถึงข้ามไปหมวดถัดไป
            if command == "n":
                break

            # เก็บจำนวนสินค้าก่อนเริ่มดึงข้อมูล
            # เพื่อใช้คำนวณจำนวนสินค้าใหม่
            before = len(products)

            # --------------------------------------
            # เลื่อนหน้าจอและรวบรวมสินค้า
            # --------------------------------------

            for step in range(SCROLL_ROUNDS):

                # ตรวจสอบการปฏิเสธการเข้าถึง
                if access_blocked(driver):
                    print("เว็บไซต์ปฏิเสธการเข้าถึง")
                    stop_program = True
                    break

                # เรียกฟังก์ชันรวบรวมลิงก์สินค้า
                collect_products(
                    driver, category
                )

                # นับจำนวนสินค้าในหมวดปัจจุบัน
                current = category_count(category)

                # แสดงความคืบหน้าใน Terminal
                print(
                    f"[{category}] "
                    f"{current}/{quota} | "
                    f"รวม {len(products)}/{TARGET}"
                )

                # หยุดเมื่อครบเป้าหมายรวม
                if len(products) >= TARGET:
                    break

                # หยุดเมื่อครบเป้าหมายหมวดปัจจุบัน
                if current >= quota:
                    break

                # ใช้ JavaScript เลื่อนหน้าเว็บลง
                # ครั้งละ 800 พิกเซล
                driver.execute_script(
                    "window.scrollBy(0, 800);"
                )

                # รอให้ข้อมูลสินค้าเพิ่มเติมโหลด
                time.sleep(DELAY)

            # ตรวจสอบและเก็บข้อมูลรอบสุดท้าย
            if not stop_program:

                if access_blocked(driver):
                    stop_program = True
                else:
                    collect_products(
                        driver, category
                    )

            # บันทึก Excel หลังจบการเก็บข้อมูลแต่ละหน้า
            save_excel()

            # แสดงผลการรวบรวมข้อมูล
            print("\n--------------------------")

            # จำนวนสินค้าใหม่ = จำนวนปัจจุบัน - จำนวนเดิม
            print(f"สินค้าใหม่: {len(products) - before}")

            print(
                f"หมวดนี้: "
                f"{category_count(category)}/{quota}"
            )

            print(
                f"สะสมทั้งหมด: "
                f"{len(products)}/{TARGET}"
            )

            print("บันทึก Excel สำเร็จ")
            print("--------------------------")

            # ตรวจสอบคำสั่งหยุด
            if stop_program:
                break

            # ตรวจสอบจำนวนสินค้ารวม
            if len(products) >= TARGET:
                break

            # หากครบจำนวนหมวดนี้ ให้ไปหมวดถัดไป
            if category_count(category) >= quota:
                print(f"หมวด {category} ครบแล้ว")
                break

            # แจ้งเตือนหากไม่พบสินค้าใหม่
            if len(products) == before:
                print("ไม่พบสินค้าใหม่ในหน้านี้")

            # ให้ผู้ใช้เปลี่ยนหน้าด้วยตนเอง
            print("เลือกหน้าถัดไปใน Chrome")
            print("แล้วกลับมากด Enter")
            print("หากไม่มีหน้าถัดไป ให้พิมพ์ n")
            print("หากถูกบล็อก ให้พิมพ์ q")


# ==================================================
# ส่วนที่ 12 : จัดการเมื่อผู้ใช้งานหยุดโปรแกรม
# ==================================================

# ทำงานเมื่อผู้ใช้กด Ctrl+C
except KeyboardInterrupt:
    print("\nหยุดโปรแกรม")


# ==================================================
# ส่วนที่ 13 : บันทึกผลและปิดโปรแกรม
# ==================================================

# finally จะทำงานเมื่อออกจากส่วน try
# ไม่ว่าจะทำงานเสร็จหรือเกิดข้อผิดพลาด
finally:

    try:

        # พยายามบันทึกข้อมูลทั้งหมดก่อนปิดโปรแกรม
        save_excel()

        # แสดงสรุปผลการทำงาน
        print("\n==========================")
        print("สรุปผลการดึงข้อมูล")

        # แสดงจำนวนสินค้าที่เก็บได้ในแต่ละหมวด
        for category in categories:
            print(
                f"{category}: "
                f"{category_count(category)} รายการ"
            )

        # แสดงจำนวนสินค้ารวม
        print(f"รวม: {len(products)}/{TARGET}")

        # แสดงตำแหน่งไฟล์ Excel
        print(f"ไฟล์ Excel: {OUTPUT}")

        print("==========================")

    finally:

        # ปิด Google Chrome
        # แม้การบันทึก Excel จะเกิดข้อผิดพลาด
        driver.quit()
