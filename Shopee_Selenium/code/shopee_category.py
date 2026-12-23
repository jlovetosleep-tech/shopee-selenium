
# ==================================================
# SHOPEE CATEGORY COLLECTOR
# ดึงลิงก์สินค้าแยกตามหมวดหมู่
# Python + Selenium + Openpyxl
# ==================================================

from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from urllib.parse import urlparse
from pathlib import Path
from datetime import datetime
import re


# ==================================================
# 1. กำหนดหมวดหมู่สินค้าจากภาพ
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
# 2. ตั้งค่าโฟลเดอร์และตัวแปร
# ==================================================

OUTPUT_FOLDER = (
    Path(__file__).resolve().parent / "Output"
)

OUTPUT_FOLDER.mkdir(exist_ok=True)

# เก็บลิงก์ทั้งหมดก่อนกรอง
all_links = []

# เก็บเฉพาะสินค้าก่อนกรองซ้ำ
raw_products = []

# เก็บสินค้าที่ผ่านการกรองแล้ว
products = {}

# เก็บสินค้าที่ถูกคัดออก
rejected_products = []

# เก็บจำนวนสินค้าของแต่ละหมวด
category_counts = {}


# ==================================================
# 3. ฟังก์ชันเลือกหมวดหมู่
# ==================================================

def select_categories():

    print("\n========== หมวดหมู่สินค้า ==========")

    for number, name in CATEGORIES.items():
        print(f"{number:02d}. {name}")

    print("\nเลือกได้มากกว่า 1 หมวด")
    print("ตัวอย่าง: 1,6,16")
    print("พิมพ์ all เพื่อเลือกทั้งหมด")

    while True:

        value = input("เลือกหมวดหมู่: ").strip()

        if value.lower() == "all":
            return list(CATEGORIES.values())

        try:

            numbers = list(dict.fromkeys(
                int(x.strip())
                for x in value.split(",")
            ))

            if numbers and all(
                n in CATEGORIES for n in numbers
            ):
                return [
                    CATEGORIES[n]
                    for n in numbers
                ]

        except ValueError:
            pass

        print("กรุณาเลือกหมายเลข 1-20 ให้ถูกต้อง")


# ==================================================
# 4. กำหนดจำนวนสินค้าที่ต้องการ
# ==================================================

def select_target():

    while True:

        try:

            target = int(input(
                "จำนวนสินค้าที่ต้องการต่อหมวด: "
            ))

            if target > 0:
                return target

        except ValueError:
            pass

        print("กรุณากรอกจำนวนเต็มมากกว่า 0")


# ==================================================
# 5. ตรวจสอบข้อความปฏิเสธการเข้าถึง
# ==================================================

def access_blocked(driver):

    text = driver.execute_script(
        "return document.body ? "
        "document.body.innerText : '';"
    )

    text = (text or "").lower()

    blocked_words = [
        "access denied",
        "too many requests",
        "verify you are human",
        "captcha",
        "การเข้าถึงถูกปฏิเสธ",
        "ยืนยันว่าคุณไม่ใช่หุ่นยนต์"
    ]

    return any(
        word in text
        for word in blocked_words
    )


# ==================================================
# 6. แยก Shop ID และ Item ID
# ==================================================

def extract_product_id(url):

    parsed = urlparse(url)

    # รับเฉพาะ URL ของ Shopee ประเทศไทย
    if parsed.hostname not in (
        "shopee.co.th",
        "www.shopee.co.th"
    ):
        return None

    # รองรับลิงก์สินค้า 2 รูปแบบ
    match = re.search(
        r"(?:-i\.|/product/)"
        r"(\d+)[./](\d+)(?:/|$)",
        parsed.path
    )

    if match:
        return match.groups()

    return None


# ==================================================
# 7. ตรวจสอบประเภทของลิงก์
# ==================================================

def classify_link(url):

    parsed = urlparse(url)

    if extract_product_id(url):
        return "Product"

    if "/find_similar_products" in parsed.path:
        return "Similar Products"

    if parsed.path == "/search":
        return "Search"

    if parsed.path == "/cart":
        return "Cart"

    if "-cat." in parsed.path:
        return "Category"

    return "Other"


# ==================================================
# 8. ดึงชื่อสินค้าจากข้อความบนหน้าเว็บ
# ==================================================

def extract_name(text):

    lines = [
        line.strip()
        for line in text.splitlines()
        if line.strip()
    ]

    excluded = [
        "ส่งฟรี",
        "โฆษณา",
        "shopee mall",
        "mall",
        "preferred",
        "ad",
        "flash sale"
    ]

    for line in lines:

        if line.lower() in excluded:
            continue

        if "฿" in line:
            continue

        if "ขายแล้ว" in line:
            continue

        if "%" in line and len(line) < 15:
            continue

        if re.fullmatch(r"[\d.,+\s]+", line):
            continue

        if len(line) >= 5:
            return line

    return ""


# ==================================================
# 9. ดึงราคาสินค้า
# ==================================================

def extract_price(text):

    prices = re.findall(
        r"฿\s*([\d,]+(?:\.\d+)?)",
        text
    )

    prices = list(dict.fromkeys(prices))

    if not prices:
        return ""

    # พบราคาหลายค่า เก็บตามที่ตรวจพบ
    if len(prices) > 1:
        return " / ".join(prices)

    try:
        return float(prices[0].replace(",", ""))
    except ValueError:
        return prices[0]


# ==================================================
# 10. ดึงยอดขายสินค้า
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

    return ""


# ==================================================
# 11. อ่านข้อมูลจากหน้าเว็บไซต์แบบ Batch
# ==================================================

def read_page(driver):

    return driver.execute_script("""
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


# ==================================================
# 12. ดึงข้อมูลสินค้าจากหน้าที่เปิดอยู่
# ==================================================

def collect_page(driver, category, target):

    data = read_page(driver)

    source_url = driver.current_url

    collected_date = datetime.now()

    new_count = 0

    print(f"\nพบลิงก์ทั้งหมด {len(data)} รายการ")

    for item in data:

        original_url = item.get("url", "").strip()

        text = item.get("text", "")

        if not original_url:
            continue

        ids = extract_product_id(original_url)

        # เก็บข้อมูลดิบทุกลิงก์
        all_links.append([
            category,
            classify_link(original_url),
            original_url,
            source_url,
            collected_date
        ])

        # ตัด URL ที่ไม่ใช่สินค้า
        if not ids:
            continue

        shop_id, item_id = ids

        # สร้างรหัสสำหรับตรวจสอบข้อมูลซ้ำ
        unique_key = (shop_id, item_id)

        # สร้าง URL มาตรฐาน
        product_url = (
            "https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        )

        # สร้างข้อมูลสินค้า
        product = [
            category,
            extract_name(text),
            original_url,
            product_url,
            shop_id,
            item_id,
            collected_date,
            extract_price(text),
            extract_sold(text),
            source_url
        ]

        # เก็บสินค้าก่อนกรองทั้งหมด
        raw_products.append(product)

        # ไม่เก็บลิงก์ที่ไม่ได้แสดงบนหน้าเว็บ
        if not item.get("visible", False):

            rejected_products.append(
                product + ["Hidden Link"]
            )

            continue

        # ตรวจสอบข้อมูลซ้ำทุกหมวดหมู่
        if unique_key in products:

            rejected_products.append(
                product + ["Duplicate Shop ID + Item ID"]
            )

            continue

        # ตรวจสอบจำนวนสินค้าตามเป้าหมาย
        if category_counts[category] >= target:

            rejected_products.append(
                product + ["Target Reached"]
            )

            continue

        # บันทึกสินค้าที่ผ่านการกรอง
        products[unique_key] = product

        category_counts[category] += 1

        new_count += 1

    print(f"สินค้าใหม่: {new_count} รายการ")

    print(
        f"หมวด {category}: "
        f"{category_counts[category]}/{target}"
    )

    print(f"สินค้าสะสมทั้งหมด: {len(products)}")

    return new_count


# ==================================================
# 13. จัดรูปแบบ Excel
# ==================================================

def format_sheet(ws):

    fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    for cell in ws[1]:

        cell.fill = fill

        cell.font = Font(
            color="FFFFFF",
            bold=True
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    ws.row_dimensions[1].height = 25

    ws.freeze_panes = "A2"

    ws.auto_filter.ref = ws.dimensions

    for column in ws.columns:

        letter = column[0].column_letter

        max_length = max(
            len(str(cell.value or ""))
            for cell in column
        )

        ws.column_dimensions[letter].width = min(
            max(max_length + 3, 12),
            65
        )


# ==================================================
# 14. เพิ่มข้อมูลใน Excel
# ==================================================

def append_safe(ws, values):

    # เก็บข้อความจากเว็บไซต์เป็นข้อความจริง
    # ป้องกันการถูกตีความเป็นสูตร Excel
    ws.append(values)

    for cell in ws[ws.max_row]:

        if isinstance(cell.value, str):

            cell.data_type = "s"

            # ทำให้ URL สามารถกดเปิดได้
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
# 15. บันทึกผลลัพธ์เป็น Excel
# ==================================================

def save_excel(target):

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )

    filename = OUTPUT_FOLDER / (
        f"Shopee_Category_{timestamp}.xlsx"
    )

    wb = Workbook()

    headers = [
        "No.",
        "Category",
        "Product Name",
        "Original URL",
        "Product URL",
        "Shop ID",
        "Item ID",
        "Collected Date",
        "Price (THB)",
        "Sold",
        "Source URL"
    ]

    # ----------------------------------------------
    # Sheet 1: Product Links
    # สินค้าหลังกรอง
    # ----------------------------------------------

    ws = wb.active
    ws.title = "Product Links"

    ws.append(headers)

    for index, product in enumerate(
        products.values(), 1
    ):

        append_safe(
            ws, [index] + product
        )

    format_sheet(ws)

    # ----------------------------------------------
    # Sheet 2: All Links
    # ลิงก์ทั้งหมดก่อนกรอง
    # ----------------------------------------------

    ws_all = wb.create_sheet("All Links")

    ws_all.append([
        "No.",
        "Category",
        "Link Type",
        "Original URL",
        "Source URL",
        "Collected Date"
    ])

    for index, link in enumerate(all_links, 1):

        append_safe(
            ws_all, [index] + link
        )

    format_sheet(ws_all)

    # ----------------------------------------------
    # Sheet 3: Raw Products
    # สินค้าก่อนลบรายการซ้ำ
    # ----------------------------------------------

    ws_raw = wb.create_sheet("Raw Products")

    ws_raw.append(headers)

    for index, product in enumerate(
        raw_products, 1
    ):

        append_safe(
            ws_raw, [index] + product
        )

    format_sheet(ws_raw)

    # ----------------------------------------------
    # Sheet 4: Rejected Products
    # สินค้าที่ถูกคัดออกพร้อมเหตุผล
    # ----------------------------------------------

    ws_reject = wb.create_sheet(
        "Rejected Products"
    )

    ws_reject.append(
        headers + ["Rejected Reason"]
    )

    for index, product in enumerate(
        rejected_products, 1
    ):

        append_safe(
            ws_reject, [index] + product
        )

    format_sheet(ws_reject)

    # ----------------------------------------------
    # Sheet 5: Summary
    # สรุปจำนวนสินค้าแต่ละหมวด
    # ----------------------------------------------

    ws_summary = wb.create_sheet("Summary")

    ws_summary.append([
        "Category",
        "Collected",
        "Target",
        "Remaining",
        "Progress"
    ])

    for category, count in category_counts.items():

        append_safe(ws_summary, [
            category,
            count,
            target,
            max(target - count, 0),
            count / target
        ])

        ws_summary.cell(
            ws_summary.max_row, 5
        ).number_format = "0.0%"

    total_target = (
        target * len(category_counts)
    )

    append_safe(ws_summary, [
        "รวมทั้งหมด",
        len(products),
        total_target,
        max(total_target - len(products), 0),
        len(products) / total_target
    ])

    ws_summary.cell(
        ws_summary.max_row, 5
    ).number_format = "0.0%"

    format_sheet(ws_summary)

    # บันทึก Excel
    wb.save(filename)
    wb.close()

    print(f"\nบันทึกไฟล์สำเร็จ: {filename}")

    return filename


# ==================================================
# 16. โปรแกรมหลัก
# ==================================================

def main():

    print("====================================")
    print("     SHOPEE CATEGORY COLLECTOR")
    print("====================================")

    # เลือกหมวดหมู่
    selected = select_categories()

    # กำหนดจำนวนสินค้าต่อหมวด
    target = select_target()

    # กำหนดจำนวนเริ่มต้น
    for category in selected:

        category_counts[category] = 0

    print("\nหมวดหมู่ที่เลือก:")

    for category in selected:
        print(f"- {category}")

    print(
        f"\nเป้าหมายทั้งหมด: "
        f"{target * len(selected)} รายการ"
    )

    driver = None

    try:

        # เปิด Google Chrome
        driver = webdriver.Chrome()

        driver.set_page_load_timeout(30)
        driver.set_script_timeout(20)

        driver.get("https://shopee.co.th/")

        # วนทำงานตามหมวดหมู่ที่เลือก
        for category in selected:

            print("\n================================")

            print(f"หมวดหมู่: {category}")

            print("================================")

            print("ให้คลิกหมวดหมู่นี้ใน Shopee")
            print("เลือกหมวดย่อยได้ตามต้องการ")
            print("รอจนรายการสินค้าโหลดเสร็จ")

            # รอผู้ใช้เปิดหมวดหมู่
            command = input(
                "กด Enter เมื่อพร้อม / "
                "n ข้ามหมวด / q จบ: "
            ).strip().lower()

            if command == "q":
                return

            if command == "n":
                continue

            # รวบรวมสินค้าทีละหน้า
            while category_counts[category] < target:

                # ตรวจสอบการปฏิเสธการเข้าถึง
                if access_blocked(driver):

                    print("พบข้อความปฏิเสธการเข้าถึง")
                    print("หยุดการรวบรวมข้อมูล")

                    return

                current_url = driver.current_url

                parsed = urlparse(current_url)

                # ตรวจสอบว่าอยู่ใน Shopee
                if parsed.hostname not in (
                    "shopee.co.th",
                    "www.shopee.co.th"
                ):

                    print("ไม่ได้อยู่ในเว็บไซต์ Shopee")
                    return

                print(f"\nหน้าปัจจุบัน: {current_url}")

                # ให้ผู้ใช้ยืนยันว่าเปิดหมวดถูกต้อง
                confirmed = input(
                    "อยู่ในหมวดที่เลือกหรือไม่? "
                    "(y/n/q): "
                ).strip().lower()

                if confirmed == "q":
                    return

                if confirmed != "y":

                    print("กรุณาเปิดหมวดที่ถูกต้อง")
                    continue

                # อ่านข้อมูลหน้าปัจจุบัน
                collect_page(
                    driver,
                    category,
                    target
                )

                # ครบจำนวนที่กำหนดแล้ว
                if category_counts[category] >= target:

                    print("ครบเป้าหมายของหมวดนี้แล้ว")
                    break

                print("\nให้เลื่อนหรือเปิดหน้าถัดไป")
                print("เมื่อโหลดเสร็จให้กลับมากด Enter")

                command = input(
                    "Enter เก็บเพิ่ม / "
                    "n หมวดถัดไป / q จบ: "
                ).strip().lower()

                if command == "q":
                    return

                if command == "n":
                    break

        print("\nรวบรวมข้อมูลเสร็จสิ้น")

    except KeyboardInterrupt:

        print("\nผู้ใช้สั่งหยุดโปรแกรม")

    except WebDriverException as e:

        print(f"\nเกิดข้อผิดพลาด Selenium: {e}")

    except Exception as e:

        print(f"\nเกิดข้อผิดพลาด: {e}")

    finally:

        # บันทึกข้อมูลแม้ผู้ใช้สั่งหยุดก่อนครบ
        try:

            if all_links:
                save_excel(target)

            else:
                print("ยังไม่มีข้อมูลสำหรับบันทึก")

        except Exception as e:

            print(f"บันทึกไฟล์ไม่สำเร็จ: {e}")

        finally:

            if driver is not None:
                driver.quit()


# ==================================================
# 17. เรียกใช้งานโปรแกรม
# ==================================================

if __name__ == "__main__":
    main()
