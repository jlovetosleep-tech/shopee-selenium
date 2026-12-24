"""Collect one main category end to end, and loop over the selected categories."""

import traceback

from dataclasses import dataclass
from time import sleep
from urllib.parse import parse_qs, urlsplit

from selenium.common.exceptions import TimeoutException, WebDriverException

from .browser import open_collector_browser
from .checkpoint import load_recent_details, reuse_details, save_checkpoint
from .config import (
    BATCH_PAUSE_SECONDS, DEBUG_DIR, MAIN_CATEGORIES, OUTPUT_DIR,
    PRODUCTS_PER_BATCH, TOP_PER_CATEGORY, output_name,
)
from .errors import AccessBlocked, StopCollection
from .excel_export import save_results, save_stock_workbook
from .listing import click_next_page, collect_page_links, select_bestseller_sort, wait_for_next_page
from .page_access import ensure_access, wait_before_closing
from .product_detail import process_products
from .rows import build_top_rows, group_products, merge_product_group, top_listing_rows
from .telegram_notify import send_collection_result
from .urls import category_ids, clean_category_url


@dataclass
class CollectionResult:
    finished: bool
    files_saved: bool
    top_count: int
    reason: str
    category_label: str = ""
    # Set only when Shopee blocked access; the caller closes this browser.
    open_driver: object = None

    @property
    def exit_code(self):
        return 0 if self.finished and self.files_saved and self.top_count > 0 else 1


def run_collection(category_ids_to_run=tuple(entry[0] for entry in MAIN_CATEGORIES), details=False,
                   limit=TOP_PER_CATEGORY):
    """Collect each main category into its own files; return True if all finished."""
    if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
        return None
    targets = [entry for entry in MAIN_CATEGORIES if entry[0] in category_ids_to_run]
    success = True
    for number, (category_id, label, url) in enumerate(targets, 1):
        print(f"\n##### หมวดที่ {number}/{len(targets)}: {label} ({category_id}) #####", flush=True)
        try:
            result = collect_category(category_id, label, url, output_name(category_id, label), details, limit)
        except Exception:
            traceback.print_exc()
            result = CollectionResult(False, False, 0, "บันทึกผลไม่สำเร็จ", label)
        send_collection_result(result)
        if result.open_driver is not None:
            wait_before_closing(result.open_driver)
        success = success and result.exit_code == 0
        # A block, a crash or Ctrl+C ends the whole run instead of trying the next category.
        if not result.finished or not result.files_saved:
            if len(targets) > 1:
                print(f"\nหยุดที่หมวด {label}: {result.reason}", flush=True)
                print(f"เก็บต่อจากหมวดนี้ด้วย: --start-from {category_id}", flush=True)
            return False
    return success


def collect_category(category_id, category_label, category_url, name, details=False, limit=TOP_PER_CATEGORY):

    print("=" * 60)

    print("Shopee Bestsellers Top 50 — Main Category")

    print("Python + Semi-Automated Selenium")

    print("Product Details + Main Image URL")

    print("Brand Inference + Category")

    print(f"TOP 50: แท็บสินค้าขายดีของหมวด {category_label}")
    if details:
        print(f"เปิดหน้าสินค้าไม่เกิน {limit} รายการ คลิกทุกตัวเลือกเพื่ออ่านสต็อก พัก {BATCH_PAUSE_SECONDS // 60} นาทีทุก {PRODUCTS_PER_BATCH} รายการ")
    else:
        print("เก็บจากหน้ารายการเท่านั้น ไม่เปิดหน้าสินค้า (ยังไม่ยืนยันว่าเป็นสินค้ามือ 1)")

    print("NO IMAGE DOWNLOAD")

    print("=" * 60)

    raw_rows = []
    detail_rows = []
    stock_path = None
    opened_products = set()
    opened_count = 0
    detail_total = 0

    completed_pages = set()

    driver = None

    page_number = 1

    reason = "จบการทำงาน"
    collection_finished = False
    access_blocked = False

    checkpoint_path = OUTPUT_DIR / f"{name}_checkpoint.json"

    # Read earlier product pages now: this run overwrites the category's checkpoint.
    known = load_recent_details(OUTPUT_DIR) if details else {}

    def checkpoint():

        save_checkpoint(

            raw_rows,

            checkpoint_path

        )

    def save_excel_callback(reason="กำลังเก็บข้อมูล"):
        checkpoint()
        save_results(raw_rows, name, reason)
        if detail_rows:
            save_stock_workbook(detail_rows, name)

    def after_product(row):
        nonlocal opened_count
        opened_count += 1
        if opened_count < detail_total and opened_count % PRODUCTS_PER_BATCH == 0:
            minutes = BATCH_PAUSE_SECONDS // 60
            message = f"เปิดหน้าสินค้าแล้ว {opened_count}/{detail_total} รายการ พัก {minutes} นาที"
            save_excel_callback(message)
            print(f"[BATCH PAUSE] {message}", flush=True)
            sleep(BATCH_PAUSE_SECONDS)
            print("[BATCH RESUME] เริ่มเก็บรายการถัดไป", flush=True)

    try:

        print(

            "\nกำลังเปิด Chrome...",

            flush=True

        )

        driver = open_collector_browser()
        driver.get(category_url)

        main_page = ensure_access(driver)
        root_url = clean_category_url(main_page["url"])
        expected_ids = (category_id,)
        if category_ids(root_url) != expected_ids:
            # Shopee can return to its home page after a manual sign-in.
            driver.get(category_url)
            root_url = clean_category_url(ensure_access(driver)["url"])
            if category_ids(root_url) != expected_ids:
                raise StopCollection(f"ยังยืนยันหน้าหมวด {category_label} ไม่ได้: {category_url}")
        source_url = root_url
        source_category = category_label
        print(f"\n===== หมวด: {source_category} =====", flush=True)
        current_url = driver.current_url
        current_page = parse_qs(urlsplit(current_url).query).get("page", ["0"])
        if clean_category_url(current_url) != source_url or current_page != ["0"]:
            driver.get(source_url)
        ensure_access(driver, source_url)
        manual_sort = select_bestseller_sort(driver, source_url)
        completed_pages = set()
        page_number = 1
        while True:

            page = ensure_access(driver)

            signature = (

                page["url"],

                page["active_page"]

            )

            if signature in completed_pages:

                reason = (
                    "พบหน้าผลการค้นหาเดิมซ้ำ"
                )

                break

            completed_pages.add(signature)

            print("\n" + "=" * 60)

            print(

                f"กำลังรวบรวมลิงก์หน้า "
                f"{page_number}",

                flush=True

            )

            print("=" * 60)

            page, page_rows, reached_bottom = (

                collect_page_links(

                    driver,

                    raw_rows,

                    page_number,

                    checkpoint,
                    source_category,
                    manual_sort

                )

            )

            if not page_rows:

                reason = (

                    f"ไม่พบสินค้าในหน้า "
                    f"{page_number}"

                )

                break

            print(

                "\nจำนวนสินค้าในหน้านี้:",

                len(page_rows)

            )

            print(

                "มีราคาจากหน้าค้นหา:",

                sum(

                    bool(row["listing_price"])

                    for row in page_rows

                )

            )

            print(

                "มีลิงก์รูปจากหน้าค้นหา:",

                sum(

                    bool(row["listing_main_image_url"])

                    for row in page_rows

                )

            )

            save_excel_callback()

            print(

                f"\nเก็บข้อมูลหน้า "
                f"{page_number} เรียบร้อย"

            )

            print(

                "จำนวนข้อมูลทั้งหมด:",

                len(raw_rows)

            )

            if len(top_listing_rows(raw_rows)) >= TOP_PER_CATEGORY:
                reason = f"เก็บสินค้าขายดีครบ {TOP_PER_CATEGORY} รายการในหมวด {category_label}"
                break

            if not reached_bottom:

                reason = (

                    "เลื่อนถึงขีดจำกัดก่อนท้ายหน้า"

                )

                break

            previous = ensure_access(driver)

            if not click_next_page(driver):

                reason = (

                    "ถึงหน้าสุดท้ายหรือ"
                    "ไม่พบปุ่มหน้าถัดไป"

                )

                break

            print(

                f"กำลังเปิดหน้า "
                f"{page_number + 1}...",

                flush=True

            )

            next_page = wait_for_next_page(

                driver,

                previous,
                manual_sort

            )

            if next_page is None:

                reason = (

                    "ไม่พบผลการค้นหาหน้าใหม่"

                )

                break

            page_number += 1

        if details:
            detail_rows = top_listing_rows(raw_rows)[:limit]
            targets = [row for row in detail_rows if not reuse_details(row, known)]
            detail_total = len(targets)
            print(f"\nต้องเปิดหน้าสินค้า {detail_total} รายการ (ที่เหลือใช้ข้อมูลจากรอบก่อน)", flush=True)
            process_products(
                driver, targets,
                checkpoint, save_excel_callback, opened_products,
                on_product_finished=after_product,
            )

        collection_finished = True
        reason = f"จบการเก็บหมวด {category_label}: {reason}"

    except StopCollection as error:

        reason = str(error)
        access_blocked = isinstance(error, AccessBlocked)

        print(

            "\nหยุดการทำงาน:",

            reason

        )

    except KeyboardInterrupt:

        reason = "ผู้ใช้กด Ctrl+C"

        print("\nกำลังบันทึกข้อมูล...")

    except TimeoutException:

        reason = (

            "เว็บไซต์โหลดเกินเวลาที่กำหนด"

        )

    except WebDriverException as error:

        reason = (

            "Selenium หรือ Chrome ไม่ตอบสนอง"

        )

        print(error)

        traceback.print_exc()

    except Exception as error:

        reason = f"เกิดข้อผิดพลาด: {error}"

        traceback.print_exc()

    finally:

        try:

            checkpoint()

            (

                raw_path,

                filtered_path,

                raw_saved,

                filtered_saved

            ) = save_results(

                raw_rows,

                name,

                reason

            )

            if detail_rows:
                stock_path = save_stock_workbook(detail_rows, name)

            print("\n" + "=" * 60)

            print("ผลการเก็บข้อมูล")

            print("=" * 60)

            print(

                "Raw:",

                len(raw_rows)

            )

            for label, field in (

                ("มีชื่อสินค้า", "name"),

                ("มีราคาสินค้า", "price"),

                ("มีคำอธิบาย", "description"),

                ("มี Main Image URL", "main_image_url"),

                ("มี Brand", "brand"),

                ("มี Category", "category")

            ):

                count = sum(

                    bool(row.get(field))

                    for row in raw_rows

                )

                print(

                    f"{label}: "

                    f"{count}/{len(raw_rows)}"

                )

            print(

                "Brand จาก Category:",

                sum(

                    row.get("brand_source")

                    == "Category (inferred)"

                    for row in raw_rows

                )

            )

            print(

                "Brand จาก Product Name:",

                sum(

                    row.get("brand_source")

                    == "Product Name (inferred)"

                    for row in raw_rows

                )

            )

            print(

                "ข้อมูลครบทุกช่อง:",

                sum(

                    row["status"] == "Complete"

                    for row in raw_rows

                )

            )

            print(

                "สินค้าทุกแบรนด์รวมรายการซ้ำ:",

                sum(

                    row["classification"]

                    == "Category Product"

                    for row in raw_rows

                )

            )

            print(

                "สถานะ:",

                reason

            )

            print("\nRAW FILE:")

            print(

                raw_path

                if raw_saved

                else "บันทึกไม่สำเร็จ"

            )

            print("\nFILTERED FILE:")

            print(

                filtered_path

                if filtered_saved

                else "บันทึกไม่สำเร็จ"

            )

            if detail_rows:
                read_count = sum(row.get("stock_count") is not None for row in detail_rows)
                print(f"\nSTOCK FILE: (มีสต็อกครบ {read_count}/{len(detail_rows)} สินค้า)")
                print(stock_path or "บันทึกไม่สำเร็จ")

            print("\nCHECKPOINT:")

            print(checkpoint_path)

            if DEBUG_DIR.exists():

                print("\nDEBUG FOLDER:")

                print(DEBUG_DIR)

        finally:

            if driver is not None and not access_blocked:

                try:

                    driver.quit()

                except WebDriverException:

                    pass

        print("\nจบการทำงานของโปรแกรม")

    unique_rows = [merge_product_group(group)[1] for group in group_products(raw_rows).values()]
    top_count = sum(map(len, build_top_rows(raw_rows, unique_rows).values()))
    return CollectionResult(collection_finished, raw_saved and filtered_saved, top_count, reason, category_label,
                            open_driver=driver if access_blocked else None)
