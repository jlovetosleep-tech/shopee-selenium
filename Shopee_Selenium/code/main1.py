
import re
import json
import traceback

from datetime import datetime
from pathlib import Path
from time import sleep
from urllib.parse import unquote, urlsplit
from uuid import uuid4

from openpyxl import Workbook

from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait


# ==================================================
# CONFIGURATION
# ==================================================

OUTPUT_DIR = Path(__file__).resolve().parent / "shopee_output"

SHOPEE_HOSTS = {
    "shopee.co.th",
    "www.shopee.co.th"
}

SCROLL_PAUSE = 2
BOTTOM_CHECKS = 5
MAX_SCROLLS_PER_PAGE = 300
PAGE_TIMEOUT = 20

MAX_RETRIES = 3
RETRY_DELAY = 3

BLOCKED = "พบหน้าตรวจสอบหรือ Access Blocked"
LEFT_SHOPEE = "หน้าเว็บออกจาก Shopee"
LOGIN_REQUIRED = "พบหน้าเข้าสู่ระบบ"

BLOCK_MESSAGES = (
    "access blocked",
    "access denied",
    "too many requests",
    "verify you are human",
    "verify that you are human",
    "ยืนยันว่าคุณไม่ใช่หุ่นยนต์",
    "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ",
)

NEXT_SELECTORS = (
    ".shopee-page-controller .shopee-icon-button--right",
    ".shopee-mini-page-controller__next-btn",
    'button[aria-label="หน้าถัดไป"]',
    'button[aria-label="Next page" i]',
    'a[rel="next"]',
)


# ==================================================
# INPUT
# ==================================================

def ask_subcategory_count():

    while True:

        raw = input(
            "จำนวนหมวดย่อย [2]: "
        ).strip() or "2"

        try:
            count = int(raw)

            if count > 0:
                return count

        except ValueError:
            pass

        print("กรุณาใส่จำนวนเต็มมากกว่า 0")


# ==================================================
# PRODUCT URL PARSER
# ==================================================

def product_key(url):
    """แยก Shop ID และ Item ID จาก URL"""

    try:
        parsed = urlsplit(url)

        if parsed.scheme not in {"http", "https"}:
            return None

        if parsed.hostname not in SHOPEE_HOSTS:
            return None

        path = unquote(parsed.path).rstrip("/")

        match = re.fullmatch(
            r"/product/([0-9]+)/([0-9]+)",
            path
        )

        if match is None:

            match = re.search(
                r"-i\.([0-9]+)\.([0-9]+)$",
                path
            )

        return match.groups() if match else None

    except (ValueError, TypeError):
        return None


# ==================================================
# READ PAGE WITH JSON + RETRY
# ==================================================

def read_page(driver):

    for attempt in range(1, MAX_RETRIES + 1):

        try:

            result = driver.execute_script("""
                const root =
                    document.scrollingElement ||
                    document.documentElement;

                const active = document.querySelector(
                    '.shopee-page-controller [aria-current="page"], ' +
                    '.shopee-page-controller .shopee-button-solid--primary, ' +
                    '.shopee-mini-page-controller__current'
                );

                return JSON.stringify({

                    url: location.href,

                    title: document.title,

                    text: (
                        document.body?.innerText || ''
                    ).slice(0, 5000),

                    active_page:
                        active?.textContent.trim() || '',

                    at_bottom:
                        root.scrollTop + root.clientHeight
                        >= root.scrollHeight - 5,

                    links: Array.from(
                        document.querySelectorAll('a[href]'),
                        a => a.href
                    )

                });
            """)

            if not isinstance(result, str):
                raise ValueError(
                    "JavaScript ไม่ได้ส่ง JSON String กลับมา"
                )

            page = json.loads(result)

            raw_links = {}

            for url in page.pop("links"):

                key = product_key(url)

                if key is not None:
                    raw_links[url] = key

            page["raw_links"] = raw_links

            page["product_keys"] = set(
                raw_links.values()
            )

            return page

        except (
            WebDriverException,
            ValueError
        ) as error:

            message = str(error).lower()

            retryable = (
                isinstance(error, ValueError)
                or "cannot deserialize" in message
            )

            if not retryable:
                raise

            print(
                f"\n[WARNING] อ่านหน้าเว็บไม่สำเร็จ "
                f"ครั้งที่ {attempt}/{MAX_RETRIES}"
            )

            print(f"รายละเอียด: {error}")

            if attempt >= MAX_RETRIES:

                print("อ่านข้อมูลไม่สำเร็จครบจำนวนครั้ง")
                raise

            print(
                f"ลองอ่านข้อมูลใหม่ใน {RETRY_DELAY} วินาที"
            )

            sleep(RETRY_DELAY)


# ==================================================
# CHECK ACCESS / BLOCK / LOGIN
# ==================================================

def stop_reason(page):

    parsed = urlsplit(page["url"])

    route = set(
        parsed.path.lower().strip("/").split("/")
    )

    title = page["title"].casefold()

    text = (
        f'{title}\n{page["text"]}'
    ).casefold()

    if parsed.hostname not in SHOPEE_HOSTS:
        return LEFT_SHOPEE

    if (
        route.intersection({
            "verify",
            "captcha",
            "challenge",
            "verification"
        })

        or "captcha" in title

        or any(
            message in text
            for message in BLOCK_MESSAGES
        )
    ):
        return BLOCKED

    if "login" in route:
        return LOGIN_REQUIRED

    return None


# ==================================================
# NEXT PAGE
# ==================================================

def click_next_page(driver):

    for selector in NEXT_SELECTORS:

        buttons = driver.find_elements(
            By.CSS_SELECTOR,
            selector
        )

        for button in buttons:

            try:

                if not button.is_displayed():
                    continue

                if not button.is_enabled():
                    continue

                classes = (
                    button.get_attribute("class") or ""
                ).lower()

                aria_disabled = button.get_attribute(
                    "aria-disabled"
                )

                if (
                    aria_disabled == "true"
                    or "disabled" in classes
                ):
                    continue

                button.click()

                return True

            except (
                StaleElementReferenceException,
                ElementClickInterceptedException
            ):
                continue

    return False


# ==================================================
# WAIT FOR NEXT PAGE
# ==================================================

def wait_for_next_page(
    driver,
    previous,
    keys_on_page
):

    def page_changed(browser):

        current = read_page(browser)

        if stop_reason(current):
            return current

        keys = current["product_keys"]

        if not keys:
            return False

        navigation_changed = (
            current["url"] != previous["url"]

            or current["active_page"]
            != previous["active_page"]
        )

        if (
            keys - keys_on_page

            or (
                navigation_changed

                and keys
                != previous["product_keys"]
            )
        ):
            return current

        return False

    try:

        return WebDriverWait(
            driver,
            PAGE_TIMEOUT
        ).until(page_changed)

    except TimeoutException:

        return None


# ==================================================
# COLLECT CATEGORY
# ==================================================

def collect_category(
    driver,
    filtered,
    raw_rows,
    category,
    checkpoint
):

    page = read_page(driver)

    page_number = 1

    scrolls = 0

    bottom_checks = 0

    urls_on_page = set()

    keys_on_page = set()

    completed_pages = set()

    while True:

        reason = stop_reason(page)

        if reason:
            return reason

        previous_count = len(urls_on_page)

        # ==========================================
        # COLLECT PRODUCT LINKS
        # ==========================================

        for original_url, key in page["raw_links"].items():

            if original_url in urls_on_page:
                continue

            urls_on_page.add(original_url)

            keys_on_page.add(key)

            shop_id, item_id = key

            # เก็บข้อมูล Raw
            raw_rows.append((
                category["name"],
                page_number,
                page["url"],
                original_url,
                shop_id,
                item_id,
            ))

            category["raw_count"] += 1

            # ตัดสินค้าซ้ำด้วย Shop ID + Item ID
            if key not in filtered:

                filtered[key] = (
                    category["name"],
                    page_number,
                    original_url
                )

                category["filtered_count"] += 1

        # ==========================================
        # AUTO SAVE
        # ==========================================

        if len(urls_on_page) > previous_count:

            checkpoint()

        print(
            f'{category["name"]} '
            f'| หน้า {page_number} '
            f'| ลิงก์ดิบ {category["raw_count"]} '
            f'| สินค้าไม่ซ้ำรวม {len(filtered)}'
        )

        # ==========================================
        # CHECK BOTTOM
        # ==========================================

        if (
            page["at_bottom"]

            and len(urls_on_page) == previous_count
        ):

            bottom_checks += 1

        else:

            bottom_checks = 0

        # ==========================================
        # FINISH CURRENT PAGE
        # ==========================================

        if bottom_checks >= BOTTOM_CHECKS:

            if not keys_on_page:

                return (
                    f"ไม่พบลิงก์สินค้าในหน้า "
                    f"{page_number}"
                )

            signature = (
                page["url"],
                page["active_page"],
                frozenset(keys_on_page)
            )

            if signature in completed_pages:

                return "พบหน้าเดิมซ้ำหลังเปลี่ยนหน้า"

            completed_pages.add(signature)

            category["pages_completed"] = len(
                completed_pages
            )

            checkpoint()

            # ======================================
            # CLICK NEXT PAGE
            # ======================================

            if not click_next_page(driver):

                return (
                    "ถึงท้ายหน้าและไม่พบปุ่ม"
                    "หน้าถัดไปที่กดได้"
                )

            print(
                f"\nกำลังเปิดหน้า {page_number + 1}..."
            )

            next_page = wait_for_next_page(
                driver,
                page,
                keys_on_page
            )

            if next_page is None:

                return (
                    "กดหน้าถัดไปแล้ว "
                    "แต่ตรวจไม่พบผลลัพธ์หน้าใหม่"
                )

            page = next_page

            page_number += 1

            scrolls = 0

            bottom_checks = 0

            urls_on_page.clear()

            keys_on_page.clear()

            continue

        # ==========================================
        # SCROLL PAGE
        # ==========================================

        if scrolls >= MAX_SCROLLS_PER_PAGE:

            return (
                f"หน้า {page_number} "
                "เลื่อนถึงขีดจำกัดก่อนถึงท้ายหน้า"
            )

        driver.execute_script(
            """
            window.scrollBy(
                0,
                Math.floor(window.innerHeight * 0.85)
            );
            """
        )

        scrolls += 1

        sleep(SCROLL_PAUSE)

        page = read_page(driver)


# ==================================================
# EXCEL FORMAT
# ==================================================

def format_table(sheet, widths):

    sheet.freeze_panes = "A2"

    sheet.auto_filter.ref = sheet.dimensions

    for column, width in widths.items():

        sheet.column_dimensions[column].width = width


# ==================================================
# EXCEL SUMMARY
# ==================================================

def add_summary(
    book,
    main_category,
    categories,
    raw_count,
    filtered_count,
    run_reason
):

    summary = book.create_sheet("Summary")

    summary.append([
        "หมวดหลัก",
        main_category
    ])

    summary.append([
        "ลิงก์ดิบทั้งหมด",
        raw_count
    ])

    summary.append([
        "สินค้าไม่ซ้ำในรอบนี้",
        filtered_count
    ])

    summary.append([
        "สถานะรอบนี้",
        run_reason
    ])

    summary.append([])

    summary.append([
        "หมวดย่อย",
        "หน้าที่อ่านจนจบ",
        "ลิงก์ดิบ",
        "สินค้าไม่ซ้ำที่เก็บในหมวด",
        "เหตุผลที่จบหมวด",
        "หน้าเริ่มต้น",
    ])

    for category in categories:

        summary.append([
            category["name"],
            category["pages_completed"],
            category["raw_count"],
            category["filtered_count"],
            category["reason"],
            category["source_url"],
        ])

    widths = {
        "A": 27,
        "B": 32,
        "C": 18,
        "D": 30,
        "E": 65,
        "F": 75,
    }

    for column, width in widths.items():

        summary.column_dimensions[column].width = width


# ==================================================
# SAFE FILE SAVE
# ==================================================

def safe_save(book, output):

    temp = output.with_suffix(".tmp.xlsx")

    try:

        book.save(temp)

        temp.replace(output)

        return True

    except PermissionError:

        print(
            f"\n[WARNING] ไม่สามารถบันทึกไฟล์ {output.name}"
        )

        print(
            "กรุณาปิดไฟล์ Excel ที่กำลังเปิดอยู่"
        )

        print(
            "ไฟล์ที่บันทึกสำเร็จก่อนหน้ายังคงอยู่"
        )

        return False

    except OSError as error:

        print(f"\n[ERROR] บันทึกไฟล์ไม่สำเร็จ: {error}")

        return False

    finally:

        book.close()


# ==================================================
# SAVE RAW AND FILTERED EXCEL
# ==================================================

def save_results(
    main_category,
    categories,
    filtered,
    raw_rows,
    run_reason,
    run_id,
    show_path=False
):

    filtered_output = (
        OUTPUT_DIR /
        f"shopee_filtered_{run_id}.xlsx"
    )

    raw_output = (
        OUTPUT_DIR /
        f"shopee_raw_{run_id}.xlsx"
    )

    # ==============================================
    # FILTERED WORKBOOK
    # ==============================================

    filtered_book = Workbook()

    products = filtered_book.active

    products.title = "Product Links"

    products.append([
        "No.",
        "Product URL",
        "Shop ID",
        "Item ID",
        "Category",
        "Subcategory",
        "Page",
        "Original URL",
    ])

    for number, (key, row) in enumerate(
        filtered.items(),
        start=1
    ):

        shop_id, item_id = key

        subcategory, page_number, original_url = row

        product_url = (
            f"https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        )

        products.append([
            number,
            product_url,
            shop_id,
            item_id,
            main_category,
            subcategory,
            page_number,
            original_url,
        ])

        cell = products.cell(
            row=products.max_row,
            column=2
        )

        cell.hyperlink = product_url

        cell.style = "Hyperlink"

    format_table(products, {
        "A": 10,
        "B": 64,
        "C": 17,
        "D": 18,
        "E": 27,
        "F": 27,
        "G": 10,
        "H": 75,
    })

    # ==============================================
    # RAW WORKBOOK
    # ==============================================

    raw_book = Workbook()

    raw_sheet = raw_book.active

    raw_sheet.title = "Raw Product Links"

    raw_sheet.append([
        "No.",
        "Category",
        "Subcategory",
        "Page",
        "Source Page URL",
        "Original URL",
        "Shop ID",
        "Item ID",
    ])

    for number, row in enumerate(
        raw_rows,
        start=1
    ):

        raw_sheet.append([
            number,
            main_category,
            *row
        ])

    format_table(raw_sheet, {
        "A": 10,
        "B": 27,
        "C": 27,
        "D": 10,
        "E": 55,
        "F": 85,
        "G": 18,
        "H": 18,
    })

    # ==============================================
    # ADD SUMMARY
    # ==============================================

    for book in (filtered_book, raw_book):

        add_summary(
            book,
            main_category,
            categories,
            len(raw_rows),
            len(filtered),
            run_reason
        )

    # ==============================================
    # SAVE FILES
    # ==============================================

    raw_saved = safe_save(
        raw_book,
        raw_output
    )

    filtered_saved = safe_save(
        filtered_book,
        filtered_output
    )

    if show_path:

        print("\n" + "=" * 60)

        print("ผลการบันทึกข้อมูล")

        print("=" * 60)

        print(f"ลิงก์ดิบทั้งหมด: {len(raw_rows)}")

        print(f"สินค้าไม่ซ้ำ: {len(filtered)}")

        print(
            f"จำนวนแถวที่ถูกตัดซ้ำ: "
            f"{len(raw_rows) - len(filtered)}"
        )

        print(f"\nสถานะ: {run_reason}")

        if raw_saved:

            print(f"\nRAW FILE:\n{raw_output}")

        else:

            print("\nRAW FILE: บันทึกล่าสุดไม่สำเร็จ")

        if filtered_saved:

            print(
                f"\nFILTERED FILE:\n{filtered_output}"
            )

        else:

            print(
                "\nFILTERED FILE: บันทึกล่าสุดไม่สำเร็จ"
            )

        print("=" * 60)

    return raw_saved and filtered_saved


# ==================================================
# MAIN PROGRAM
# ==================================================

def main():

    print("=" * 60)

    print("Shopee Product Collector")

    print("Python + Semi-Automated Selenium")

    print("Auto Save + JSON Retry")

    print("=" * 60)

    main_category = (

        input(
            "ชื่อหมวดหลัก [มือถือและแท็บเล็ต]: "
        ).strip()

        or "มือถือและแท็บเล็ต"
    )

    count = ask_subcategory_count()

    OUTPUT_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    # ==============================================
    # NEW RUN ID
    # สร้างชื่อไฟล์ใหม่เพียงครั้งเดียวต่อรอบ
    # ==============================================

    stamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    run_id = f"{stamp}_{uuid4().hex[:6]}"

    # เริ่มข้อมูลใหม่ทุกรอบ
    filtered = {}

    raw_rows = []

    categories = []

    current_category = None

    driver = None

    run_reason = "จบหมวดย่อยที่กำหนด"

    # ==============================================
    # CHECKPOINT
    # ==============================================

    def checkpoint():

        saved = save_results(
            main_category,
            categories,
            filtered,
            raw_rows,
            "กำลังเก็บข้อมูล",
            run_id,
            show_path=False
        )

        if not saved:

            print(
                "[WARNING] Auto Save ไม่สมบูรณ์ "
                "ข้อมูลในหน่วยความจำยังอยู่"
            )

    # ==============================================
    # START SELENIUM
    # ==============================================

    try:

        print("\nกำลังเปิด Chrome...")

        driver = webdriver.Chrome()

        driver.set_page_load_timeout(45)

        print(
            "Chrome:",
            driver.capabilities.get(
                "browserVersion"
            )
        )

        print(
            "ChromeDriver:",
            driver.capabilities.get(
                "chrome", {}
            ).get("chromedriverVersion")
        )

        driver.get("https://shopee.co.th/")

        # ==========================================
        # LOOP SUBCATEGORIES
        # ==========================================

        for number in range(1, count + 1):

            print("\n" + "=" * 60)

            print(
                f"หมวดย่อย {number}/{count}"
            )

            name = input(
                "ชื่อหมวดย่อย: "
            ).strip()

            while not name:

                name = input(
                    "กรุณาระบุชื่อหมวดย่อย: "
                ).strip()

            input(
                f"\nเปิดหน้าแรกของหมวด '{name}' "
                "ในแท็บ Chrome เดิม\n"
                "รอให้สินค้าแสดง "
                "แล้วกลับมากด Enter..."
            )

            current_category = {
                "name": name,
                "source_url": "",
                "pages_completed": 0,
                "raw_count": 0,
                "filtered_count": 0,
                "reason": "กำลังเก็บข้อมูล",
            }

            categories.append(
                current_category
            )

            # อ่าน URL ผ่านฟังก์ชันที่มี Retry
            first_page = read_page(driver)

            current_category["source_url"] = (
                first_page["url"]
            )

            reason = stop_reason(first_page)

            if reason:

                current_category["reason"] = reason

                run_reason = reason

                break

            print(
                f"\nกำลังเก็บข้อมูลหมวด: {name}"
            )

            reason = collect_category(
                driver,
                filtered,
                raw_rows,
                current_category,
                checkpoint
            )

            current_category["reason"] = reason

            print(
                f"\n{name} | {reason}"
            )

            print(
                f'Raw: {current_category["raw_count"]}'
            )

            print(
                f'Filtered: '
                f'{current_category["filtered_count"]}'
            )

            checkpoint()

            current_category = None

            if reason in {
                BLOCKED,
                LEFT_SHOPEE,
                LOGIN_REQUIRED
            }:

                run_reason = reason

                break

    # ==============================================
    # ERROR HANDLING
    # ==============================================

    except KeyboardInterrupt:

        run_reason = "ผู้ใช้กด Ctrl+C"

        print(
            "\nผู้ใช้หยุดโปรแกรม"
        )

    except WebDriverException as error:

        run_reason = (
            "Selenium เปิดหรืออ่านหน้า Chrome ต่อไม่ได้"
        )

        print("\n[SELENIUM ERROR]")

        print(error)

        traceback.print_exc()

    except Exception as error:

        run_reason = (
            f"เกิดข้อผิดพลาด: {error}"
        )

        print("\n[ERROR]")

        print(error)

        traceback.print_exc()

    # ==============================================
    # FINAL SAVE
    # ==============================================

    finally:

        if current_category is not None:

            current_category["reason"] = run_reason

        try:

            if categories:

                print(
                    "\nกำลังบันทึกผลลัพธ์สุดท้าย..."
                )

                save_results(
                    main_category,
                    categories,
                    filtered,
                    raw_rows,
                    run_reason,
                    run_id,
                    show_path=True
                )

            else:

                print(
                    "\nยังไม่มีหมวดย่อยที่เริ่มเก็บข้อมูล"
                )

        finally:

            if driver is not None:

                try:

                    driver.quit()

                except WebDriverException:

                    pass

        print("\nจบการทำงานของโปรแกรม")


# ==================================================
# RUN PROGRAM
# ==================================================

if __name__ == "__main__":

    main()
