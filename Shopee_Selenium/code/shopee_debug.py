
# ==================================================
# Shopee Product Collector - Excel Version
# โปรแกรมดึงข้อมูลสินค้าจากเว็บไซต์ Shopee
# ด้วย Python + Selenium
#
# - กรองข้อมูลซ้ำด้วย Shop ID และ Item ID
# - บันทึก Excel จำนวน 3 Sheet
# - สร้างไฟล์ใหม่ทุกครั้ง ไม่บันทึกทับไฟล์เดิม
# ==================================================


# ==================================================
# ส่วนที่ 1 : นำเข้าไลบรารี
# ==================================================

# ใช้ควบคุม Google Chrome
from selenium import webdriver

# ใช้จัดการข้อผิดพลาดจาก Selenium
from selenium.common.exceptions import (
    TimeoutException,
    WebDriverException
)

# ใช้สร้างไฟล์ Excel
from openpyxl import Workbook

# ใช้ตกแต่งตาราง Excel
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment
)

# ใช้แยกส่วนประกอบของ URL
from urllib.parse import (
    urlparse,
    parse_qs
)

# ใช้จัดการไฟล์และโฟลเดอร์
from pathlib import Path

# ใช้บันทึกวันที่และเวลา
from datetime import datetime

# ใช้ตรวจสอบรูปแบบข้อความและ URL
import re


# ==================================================
# ส่วนที่ 2 : ตั้งค่าโปรแกรม
# ==================================================

# สร้างโฟลเดอร์ Output
# อยู่ในตำแหน่งเดียวกับไฟล์ Python
OUTPUT_FOLDER = (
    Path(__file__).resolve().parent / "Output"
)

OUTPUT_FOLDER.mkdir(exist_ok=True)

# สร้าง List สำหรับเก็บลิงก์ทั้งหมด
all_links = []

# สร้าง Dictionary สำหรับเก็บสินค้าที่ไม่ซ้ำ
product_links = {}

# ตัวแปรนับจำนวนลิงก์สินค้าก่อนกรอง
raw_product_count = 0

# ตัวแปรนับจำนวนลิงก์สินค้าซ้ำ
duplicate_count = 0


# ==================================================
# ส่วนที่ 3 : ฟังก์ชันตรวจสอบการเข้าถึงเว็บไซต์
# ==================================================

def access_blocked(driver):

    # อ่านข้อความที่แสดงบนหน้าเว็บไซต์
    # ผ่าน JavaScript เพื่อลดการเรียก Selenium
    body_text = driver.execute_script(
        "return document.body ? document.body.innerText : '';"
    )

    body_text = (body_text or "").lower()

    # ข้อความที่อาจแสดงว่าเว็บไซต์ปฏิเสธการเข้าถึง
    blocked_words = [
        "access denied",
        "too many requests",
        "verify you are human",
        "captcha",
        "การเข้าถึงถูกปฏิเสธ",
        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์"
    ]

    # ตรวจสอบว่าพบข้อความใดบ้าง
    detected = [
        word for word in blocked_words
        if word in body_text
    ]

    if detected:
        print(f"ข้อความที่ตรวจพบ: {detected}")
        return True

    return False


# ==================================================
# ส่วนที่ 4 : ฟังก์ชันแยกรหัสสินค้า
# ==================================================

def extract_product_id(url):

    # แยกส่วนประกอบของ URL
    parsed = urlparse(url)

    # ตรวจสอบว่าเป็น Shopee ประเทศไทย
    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):
        return None

    # Regex สำหรับ URL สินค้า
    # รองรับ 2 รูปแบบ
    #
    # 1. ชื่อสินค้า-i.ShopID.ItemID
    # 2. /product/ShopID/ItemID

    match = re.search(
        r"(?:-i\.|/product/)(\d+)[./](\d+)(?:/|$)",
        parsed.path
    )

    if match:

        # แยกรหัสร้านค้าและรหัสสินค้า
        shop_id, item_id = match.groups()

        return shop_id, item_id

    return None


# ==================================================
# ส่วนที่ 5 : ฟังก์ชันจำแนกประเภทลิงก์
# ==================================================

def classify_link(url):

    parsed = urlparse(url)

    # ตรวจสอบว่าเป็นลิงก์สินค้าโดยตรงหรือไม่
    if extract_product_id(url):
        return "Product"

    # ตรวจสอบลิงก์แนะนำสินค้าที่คล้ายกัน
    if "/find_similar_products" in parsed.path:
        return "Similar Products"

    # ตรวจสอบลิงก์ค้นหาสินค้า
    if parsed.path == "/search":
        return "Search"

    # ตรวจสอบลิงก์ค้นหาร้านค้า
    if parsed.path == "/search_user":
        return "Search Shop"

    # ตรวจสอบลิงก์ตะกร้าสินค้า
    if parsed.path == "/cart":
        return "Cart"

    # ตรวจสอบหน้าหลัก
    if parsed.path == "/":
        if parsed.hostname == "shopee.co.th":
            return "Homepage"

    # ลิงก์ประเภทอื่น
    return "Other"


# ==================================================
# ส่วนที่ 6 : ฟังก์ชันดึงคำค้นหาจาก URL
# ==================================================

def extract_keyword(url):

    # แยกข้อมูล Query Parameter จาก URL
    parsed = urlparse(url)

    params = parse_qs(parsed.query)

    # ตัวอย่าง URL
    # shopee.co.th/search?keyword=iphone

    keyword = params.get(
        "keyword", [""]
    )[0]

    return keyword.strip()


# ==================================================
# ส่วนที่ 7 : ฟังก์ชันแยกชื่อสินค้า
# ==================================================

def extract_name(text):

    # แบ่งข้อความออกเป็นแต่ละบรรทัด
    lines = [
        line.strip()
        for line in text.splitlines()
        if line.strip()
    ]

    # ข้อความที่ไม่ใช่ชื่อสินค้า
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

        # ข้ามบรรทัดที่มีสัญลักษณ์ราคา
        if "฿" in line:
            continue

        # ข้ามบรรทัดส่วนลด
        if "%" in line and len(line) < 15:
            continue

        # ข้ามข้อความที่เป็นป้ายกำกับ
        if line.lower() in excluded:
            continue

        # ข้ามบรรทัดเกี่ยวกับยอดขาย
        if "ขายแล้ว" in line:
            continue

        # ข้ามบรรทัดที่เป็นตัวเลขอย่างเดียว
        if re.fullmatch(r"[\d.,+\s]+", line):
            continue

        # ข้ามข้อความสั้นเกินไป
        if len(line) < 5:
            continue

        # ใช้ข้อความบรรทัดแรกที่ผ่านเงื่อนไข
        return line

    # หากไม่พบชื่อสินค้า ให้คืนค่าว่าง
    return ""


# ==================================================
# ส่วนที่ 8 : ฟังก์ชันแยกราคาสินค้า
# ==================================================

def extract_price(text):

    # รองรับตัวอย่างราคา
    # ฿199
    # ฿1,299
    # ฿199.50

    prices = re.findall(
        r"฿\s*([\d,]+(?:\.\d+)?)",
        text
    )

    # หากไม่มีราคาที่ตรวจพบ ให้เว้นว่าง
    if not prices:
        return ""

    # หากพบมากกว่าหนึ่งราคา
    # เก็บราคาที่พบทั้งหมด เพื่อไม่เดาว่าราคาใด
    # เป็นราคาเดิมหรือราคาปัจจุบัน
    prices = list(dict.fromkeys(prices))

    if len(prices) > 1:
        return " / ".join(prices)

    # แปลงราคาเดี่ยวให้เป็นตัวเลข
    try:

        return float(
            prices[0].replace(",", "")
        )

    except ValueError:

        return prices[0]


# ==================================================
# ส่วนที่ 9 : ฟังก์ชันแยกยอดขาย
# ==================================================

def extract_sold(text):

    # รองรับรูปแบบข้อความยอดขาย เช่น
    # ขายแล้ว 100 ชิ้น
    # ขายแล้ว 1พัน+ ชิ้น
    # 1.2k sold
    # 500 ขายแล้ว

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

    # หากไม่พบยอดขาย ให้เว้นว่าง
    return ""


# ==================================================
# ส่วนที่ 10 : ฟังก์ชันดึงข้อมูลแบบ Batch
# ==================================================

def collect_batch(driver):

    print(
        "\nกำลังอ่านลิงก์จากหน้าเว็บไซต์...",
        flush=True
    )

    # JavaScript อ่าน URL และข้อความจากลิงก์
    # ทั้งหมดในครั้งเดียว
    #
    # ต่างจากโค้ดเดิมที่ใช้ Selenium
    # อ่านทีละองค์ประกอบหลายครั้ง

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
        f"พบองค์ประกอบลิงก์ทั้งหมด: {len(data)}",
        flush=True
    )

    return data


# ==================================================
# ส่วนที่ 11 : ฟังก์ชันจัดรูปแบบ Excel
# ==================================================

def format_sheet(ws, widths):

    # สีพื้นหลังหัวตาราง
    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    # สีตัวอักษรหัวตาราง
    header_font = Font(
        color="FFFFFF",
        bold=True
    )

    # ตกแต่งหัวตารางทุกคอลัมน์
    for cell in ws[1]:

        cell.fill = header_fill
        cell.font = header_font

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    # กำหนดความสูงหัวตาราง
    ws.row_dimensions[1].height = 25

    # กำหนดความกว้างแต่ละคอลัมน์
    for column, width in widths.items():

        ws.column_dimensions[column].width = width

    # ล็อกหัวตาราง
    ws.freeze_panes = "A2"

    # เปิดตัวกรองข้อมูล
    ws.auto_filter.ref = ws.dimensions


# ==================================================
# ส่วนที่ 12 : ฟังก์ชันบันทึกไฟล์ Excel
# ==================================================

def save_excel(keyword, collected_date):

    # สร้างชื่อไฟล์ที่ Windows รองรับ
    # ตัดอักขระที่ไม่สามารถใช้ตั้งชื่อไฟล์ได้
    safe_keyword = re.sub(
        r'[<>:"/\\|?*\x00-\x1f]',
        "_",
        keyword
    ).strip(" .")

    # จำกัดความยาวของคำค้นหาในชื่อไฟล์
    safe_keyword = safe_keyword[:60]

    if not safe_keyword:
        safe_keyword = "products"

    # ใช้วัน เวลา และไมโครวินาที
    # เพื่อให้ชื่อไฟล์แต่ละครั้งแตกต่างกัน
    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    # กำหนดชื่อไฟล์ Excel
    output_file = OUTPUT_FOLDER / (
        f"Shopee_{safe_keyword}_{timestamp}.xlsx"
    )

    # ตรวจสอบเพิ่มเติมว่าชื่อไฟล์ไม่ซ้ำ
    counter = 1

    while output_file.exists():

        output_file = OUTPUT_FOLDER / (
            f"Shopee_{safe_keyword}_{timestamp}"
            f"_{counter}.xlsx"
        )

        counter += 1

    # สร้าง Workbook ใหม่
    wb = Workbook()


    # ----------------------------------------------
    # Sheet 1 : Product Links
    # เก็บเฉพาะสินค้าที่ไม่ซ้ำกัน
    # ----------------------------------------------

    ws = wb.active

    ws.title = "Product Links"

    # สร้างหัวตาราง 10 คอลัมน์
    ws.append([
        "No.",
        "Product Name",
        "Original URL",
        "Product URL",
        "Shop ID",
        "Item ID",
        "Keyword",
        "Collected Date",
        "Price (THB)",
        "Sold"
    ])

    # เพิ่มข้อมูลสินค้าแต่ละรายการ
    for index, product in enumerate(
        product_links.values(),
        start=1
    ):

        ws.append([
            index,
            product["name"],
            product["original_url"],
            product["product_url"],
            product["shop_id"],
            product["item_id"],
            product["keyword"],
            product["date"],
            product["price"],
            product["sold"]
        ])

        row = index + 1

        # เก็บรหัสร้านค้าและสินค้าเป็นข้อความ
        ws.cell(row, 5).number_format = "@"
        ws.cell(row, 6).number_format = "@"

        # ตั้งวันที่และเวลา
        ws.cell(row, 8).number_format = (
            "yyyy-mm-dd hh:mm:ss"
        )

        # ตั้งรูปแบบราคาหากเป็นตัวเลข
        if isinstance(product["price"], (int, float)):

            ws.cell(row, 9).number_format = "#,##0.00"

        # กำหนดข้อมูลข้อความให้เป็นข้อความจริง
        # ป้องกันข้อความจากเว็บถูกตีความเป็นสูตร Excel
        for column in (2, 3, 4, 5, 6, 7, 10):

            ws.cell(row, column).data_type = "s"

        if isinstance(product["price"], str):
            ws.cell(row, 9).data_type = "s"

        # ทำให้ Original URL สามารถกดเปิดได้
        ws.cell(row, 3).hyperlink = (
            product["original_url"]
        )

        ws.cell(row, 3).style = "Hyperlink"

        # ทำให้ Product URL สามารถกดเปิดได้
        ws.cell(row, 4).hyperlink = (
            product["product_url"]
        )

        ws.cell(row, 4).style = "Hyperlink"

    # จัดรูปแบบตารางสินค้า
    format_sheet(ws, {
        "A": 8,
        "B": 65,
        "C": 80,
        "D": 60,
        "E": 18,
        "F": 18,
        "G": 25,
        "H": 24,
        "I": 22,
        "J": 18
    })


    # ----------------------------------------------
    # Sheet 2 : All Links
    # เก็บลิงก์ทั้งหมดก่อนกรอง
    # ----------------------------------------------

    ws_all = wb.create_sheet("All Links")

    ws_all.append([
        "No.",
        "Link Type",
        "Original URL"
    ])

    for index, link in enumerate(
        all_links,
        start=1
    ):

        ws_all.append([
            index,
            classify_link(link),
            link
        ])

        # กำหนด URL เป็นข้อความ
        cell = ws_all.cell(index + 1, 3)
        cell.data_type = "s"

        # สร้าง Hyperlink เฉพาะ HTTP และ HTTPS
        if urlparse(link).scheme in ("http", "https"):

            cell.hyperlink = link
            cell.style = "Hyperlink"

    # จัดรูปแบบตารางลิงก์ทั้งหมด
    format_sheet(ws_all, {
        "A": 8,
        "B": 25,
        "C": 110
    })


    # ----------------------------------------------
    # Sheet 3 : Summary
    # สรุปผลการดึงข้อมูล
    # ----------------------------------------------

    ws_summary = wb.create_sheet("Summary")

    # สร้างหัวตารางสรุป
    ws_summary.append([
        "รายการ",
        "ข้อมูล / จำนวน"
    ])

    # ข้อมูลสรุปการทำงาน
    summary_data = [
        ["คำค้นหา", keyword],
        ["วันที่และเวลาเก็บข้อมูล", collected_date],
        ["ลิงก์ทั้งหมด", len(all_links)],
        ["URL ไม่ซ้ำแบบตรงตัว", len(set(all_links))],
        ["ลิงก์สินค้าก่อนกรองซ้ำ", raw_product_count],
        [
            "ลิงก์ที่ไม่ใช่สินค้า",
            len(all_links) - raw_product_count
        ],
        ["ลิงก์สินค้าซ้ำ", duplicate_count],
        ["ลิงก์สินค้าสุทธิ", len(product_links)],

        # นับจำนวนสินค้าที่สามารถอ่านราคาได้
        [
            "สินค้าที่มีข้อมูลราคา",
            sum(
                p["price"] != ""
                for p in product_links.values()
            )
        ],

        # นับจำนวนสินค้าที่สามารถอ่านยอดขายได้
        [
            "สินค้าที่มีข้อมูลยอดขาย",
            sum(
                p["sold"] != ""
                for p in product_links.values()
            )
        ],

        [
            "สินค้าที่มีข้อมูลชื่อสินค้า",
            sum(
                p["name"] != ""
                for p in product_links.values()
            )
        ],

        ["เกณฑ์กรองข้อมูลซ้ำ", "Shop ID + Item ID"]
    ]

    # เพิ่มข้อมูลลงใน Sheet Summary
    for item in summary_data:
        ws_summary.append(item)

    # กำหนดคำค้นหาเป็นข้อความ ไม่ใช่สูตร
    ws_summary["B2"].data_type = "s"

    # จัดรูปแบบวันที่
    ws_summary["B3"].number_format = (
        "yyyy-mm-dd hh:mm:ss"
    )

    # จัดรูปแบบตารางสรุป
    format_sheet(ws_summary, {
        "A": 40,
        "B": 35
    })

    # เน้นแถวจำนวนสินค้าสุทธิ
    for row in ws_summary.iter_rows(min_row=2):

        if row[0].value == "ลิงก์สินค้าสุทธิ":

            for cell in row:

                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="D9EAD3"
                )

                cell.font = Font(bold=True)


    # ----------------------------------------------
    # บันทึกไฟล์ Excel
    # ----------------------------------------------

    wb.save(output_file)

    wb.close()

    return output_file


# ==================================================
# ส่วนที่ 13 : เริ่มการทำงานของโปรแกรม
# ==================================================

print("======================================")
print("     Shopee Product Collector")
print("======================================")

print("\nกำลังเปิด Google Chrome...", flush=True)

# เปิด Chrome ผ่าน Selenium
driver = webdriver.Chrome()

# กำหนดเวลาโหลดหน้าเว็บสูงสุด
driver.set_page_load_timeout(30)


try:

    # เปิดเว็บไซต์ Shopee
    driver.get("https://shopee.co.th/")

    print("\nเปิด Shopee เรียบร้อย")
    print("กรุณาค้นหาสินค้าใน Chrome")
    print("ตัวอย่าง: iphone, ครีมกันแดด")
    print("สามารถเลื่อนหน้าเพื่อโหลดสินค้าเพิ่มเติม")
    print("หากเว็บไซต์ปฏิเสธการเข้าถึง ให้กด Ctrl+C")

    # รอให้ผู้ใช้ค้นหาสินค้า
    input(
        "\nเมื่อรายการสินค้าโหลดเสร็จ "
        "ให้กด Enter: "
    )


    # ----------------------------------------------
    # ตรวจสอบเว็บไซต์ก่อนเริ่มอ่านข้อมูล
    # ----------------------------------------------

    print("\nกำลังตรวจสอบหน้าเว็บไซต์...")

    if access_blocked(driver):

        print("เว็บไซต์อาจปฏิเสธการเข้าถึง")
        raise SystemExit

    print("ไม่พบข้อความปฏิเสธการเข้าถึงที่กำหนด")


    # ----------------------------------------------
    # อ่าน URL และคำค้นหา
    # ----------------------------------------------

    current_url = driver.current_url

    keyword = extract_keyword(current_url)

    # หาก URL ไม่มีคำค้นหา
    # ให้ผู้ใช้ระบุชื่อสินค้าหรือหมวดหมู่เอง
    if not keyword:

        keyword = input(
            "กรอกชื่อคำค้นหาหรือหมวดสินค้า: "
        ).strip()

    if not keyword:
        keyword = "products"

    # บันทึกวันและเวลาที่เก็บข้อมูล
    collected_date = datetime.now()

    print(f"\nคำค้นหา: {keyword}")
    print(f"URL ปัจจุบัน: {current_url}")


    # ----------------------------------------------
    # ดึงข้อมูลทั้งหมดแบบ Batch
    # ----------------------------------------------

    data = collect_batch(driver)

    print("\nกำลังกรองข้อมูลสินค้า...")


    # ----------------------------------------------
    # ตรวจสอบลิงก์ทีละรายการด้วย Python
    # ----------------------------------------------

    for item in data:

        # อ่าน URL ต้นฉบับ
        original_url = item.get("url", "").strip()

        # อ่านข้อความรายละเอียดสินค้า
        details = item.get("text", "")

        # หากไม่มี URL ให้ข้าม
        if not original_url:
            continue

        # เก็บ URL ทั้งหมดใน All Links
        all_links.append(original_url)

        # ตรวจสอบว่าเป็นลิงก์สินค้าหรือไม่
        ids = extract_product_id(original_url)

        if not ids:
            continue

        # นับลิงก์สินค้าก่อนกรองซ้ำ
        raw_product_count += 1

        # แยก Shop ID และ Item ID
        shop_id, item_id = ids

        # สร้าง Composite Key
        # ใช้รหัสร้านค้าและรหัสสินค้าร่วมกัน
        unique_key = (shop_id, item_id)

        # สร้าง URL สินค้าในรูปแบบมาตรฐาน
        product_url = (
            f"https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        )

        # แยกชื่อสินค้า ราคา และยอดขาย
        name = extract_name(details)
        price = extract_price(details)
        sold = extract_sold(details)


        # ------------------------------------------
        # ตรวจสอบข้อมูลซ้ำ
        # ------------------------------------------

        if unique_key in product_links:

            # นับจำนวนข้อมูลซ้ำ
            duplicate_count += 1

            # หากข้อมูลเดิมมีบางช่องว่าง
            # ให้เติมข้อมูลที่อ่านได้จากลิงก์ซ้ำ
            existing = product_links[unique_key]

            if not existing["name"] and name:
                existing["name"] = name

            if existing["price"] == "" and price != "":
                existing["price"] = price

            if not existing["sold"] and sold:
                existing["sold"] = sold

            # ไม่เพิ่มสินค้าเป็นแถวใหม่
            continue


        # ------------------------------------------
        # บันทึกสินค้าที่ไม่ซ้ำกัน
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


    # ==================================================
    # ส่วนที่ 14 : แสดงผลการดึงข้อมูล
    # ==================================================

    print("\n======================================")
    print("           สรุปผลการดึงข้อมูล")
    print("======================================")

    print(f"คำค้นหา: {keyword}")

    print(
        f"ลิงก์ทั้งหมด: "
        f"{len(all_links)}"
    )

    print(
        f"ลิงก์สินค้าก่อนกรอง: "
        f"{raw_product_count}"
    )

    print(
        f"ลิงก์สินค้าซ้ำ: "
        f"{duplicate_count}"
    )

    print(
        f"ลิงก์สินค้าสุทธิ: "
        f"{len(product_links)}"
    )

    print("======================================")


    # ==================================================
    # ส่วนที่ 15 : บันทึก Excel
    # ==================================================

    if not product_links:

        print("\nไม่พบลิงก์สินค้า")
        print("ไฟล์ Excel จะเก็บข้อมูลสำหรับตรวจสอบ")

    print("\nกำลังสร้างไฟล์ Excel...")

    output_file = save_excel(
        keyword,
        collected_date
    )

    print("\nบันทึกไฟล์ Excel สำเร็จ")
    print(f"ตำแหน่งไฟล์: {output_file}")

    print("\nภายในไฟล์มี 3 Sheet")
    print("1. Product Links")
    print("2. All Links")
    print("3. Summary")

    # รอให้ผู้ใช้ตรวจสอบผลก่อนปิด Chrome
    input("\nกด Enter เพื่อปิด Chrome")


# ==================================================
# ส่วนที่ 16 : จัดการข้อผิดพลาด
# ==================================================

except KeyboardInterrupt:

    print("\nผู้ใช้งานสั่งหยุดโปรแกรม")

except TimeoutException:

    print("\nเว็บไซต์ใช้เวลาโหลดเกินกำหนด")

except PermissionError:

    print("\nไม่สามารถบันทึกไฟล์ได้")
    print("กรุณาตรวจสอบสิทธิ์ของโฟลเดอร์ Output")

except WebDriverException as e:

    print("\nเกิดข้อผิดพลาดจาก Selenium")
    print(f"รายละเอียด: {e}")

except Exception as e:

    print("\nเกิดข้อผิดพลาด")
    print(f"ประเภท: {type(e).__name__}")
    print(f"รายละเอียด: {e}")


# ==================================================
# ส่วนที่ 17 : ปิดโปรแกรม
# ==================================================

finally:

    print("\nกำลังปิด Google Chrome...")

    driver.quit()

    print("จบการทำงาน")
