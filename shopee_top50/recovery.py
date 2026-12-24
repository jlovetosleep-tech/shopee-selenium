"""Menu: start a new run, or resume / fill / export from a checkpoint."""

from pathlib import Path

from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException

from .checkpoint import checkpoint_files, load_recovery_rows, save_checkpoint
from .collector import run_collection
from .config import COMPUTERS_CATEGORY_ID, CORE_FIELDS, MAIN_CATEGORIES, OUTPUT_DIR, output_name
from .errors import AccessBlocked, StopCollection
from .excel_export import save_results
from .page_access import ensure_access, wait_before_closing
from .product_detail import inspect_product
from .rows import group_products, merge_product_group
from .urls import category_ids


def checkpoint_category(rows):
    """Return the (id, label, URL) of the main category the checkpoint came from, or None."""
    for row in rows:
        ids = category_ids(row.get("source_url") or "")
        for entry in MAIN_CATEGORIES:
            if ids and ids[0] == entry[0]:
                return entry
    return None


def recovery_start_page(rows):
    """Return the (label, URL) of the main category the checkpoint came from."""
    entry = checkpoint_category(rows) or next(e for e in MAIN_CATEGORIES if e[0] == COMPUTERS_CATEGORY_ID)
    return entry[1], entry[2]


def recovery_name(rows, source):
    """Write back to the category's own files; an unknown checkpoint keeps its own name."""
    entry = checkpoint_category(rows)
    if entry:
        return output_name(entry[0], entry[1])
    stem = source.stem.removesuffix("_checkpoint")
    return stem.removeprefix("main_bestsellers_checkpoint_") or stem


def recovery_menu():
    print("\n1. เริ่มเก็บข้อมูลใหม่")
    print("2. อ่านรายละเอียดจากลิงก์ที่ค้างใน Checkpoint")
    print("3. เติมเฉพาะข้อมูลหลักที่ว่างจาก Checkpoint")
    print("4. แปลง Checkpoint เป็น Excel แบบออฟไลน์")
    print("0. ออก")
    choice = input("เลือกเมนู: ").strip()
    if choice == "1":
        try:
            run_collection()
        except (StopCollection, WebDriverException) as error:
            print("หยุดก่อนเลือกหมวด:", error)
        return
    if choice not in {"2", "3", "4"}:
        return

    paths = checkpoint_files(OUTPUT_DIR)
    for number, path in enumerate(paths, 1):
        print(f"{number}. {path.name}")
    selection = input("พิมพ์หมายเลขหรือพาธไฟล์ Checkpoint: ").strip().strip('"')
    try:
        if selection.isdecimal():
            index = int(selection) - 1
            if not 0 <= index < len(paths):
                raise ValueError("หมายเลขไม่ถูกต้อง")
            source = paths[index]
        else:
            source = Path(selection).expanduser()
        rows = load_recovery_rows(source)
    except (ValueError, OSError) as error:
        print("โหลด Checkpoint ไม่สำเร็จ:", error)
        return

    name = recovery_name(rows, source)
    target = OUTPUT_DIR / f"{name}_checkpoint.json"
    reason = "ส่งออกข้อมูลที่มีใน Checkpoint"
    driver = None
    access_blocked = False
    try:
        if choice == "4":
            return

        pending = []
        for group in group_products(rows).values():
            primary, merged = merge_product_group(group)
            if merged["classification"] == "Unavailable":
                continue
            if choice == "2":
                selected = all(row["status"] == "Link collected" for row in group)
            else:
                selected = any(not merged.get(field) for field in CORE_FIELDS)
            if selected:
                pending.append((primary, merged))

        print(f"รายการขายที่ต้องอ่าน {len(pending)} รายการ")
        if not pending:
            reason = "ไม่มีรายการที่ตรงเงื่อนไข"
            return
        if input("ยืนยันว่าได้รับอนุญาตให้เก็บข้อมูล (y/n): ").strip().lower() != "y":
            reason = "ยกเลิกการเก็บข้อมูล"
            return

        options = webdriver.ChromeOptions()
        options.page_load_strategy = "eager"
        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(45)
        driver.set_script_timeout(20)
        driver.maximize_window()
        start_label, start_url = recovery_start_page([primary for primary, _ in pending])
        print(f"เปิดหน้าหมวดของ Checkpoint: {start_label}", flush=True)
        driver.get(start_url)
        input("เข้าสู่ระบบด้วยตนเองหากจำเป็น แล้วกด Enter: ")
        ensure_access(driver)

        for number, (primary, merged) in enumerate(pending, 1):
            print(f"\nกำลังอ่านสินค้า {number}/{len(pending)}: {merged['url']}", flush=True)
            inspect_product(driver, merged, fill_only=True)
            primary.update(merged)
            save_checkpoint(rows, target)
        reason = "อ่านรายการที่เลือกเสร็จแล้ว"
    except StopCollection as error:
        reason = str(error)
        access_blocked = isinstance(error, AccessBlocked)
        print(reason)
    except (TimeoutException, WebDriverException) as error:
        reason = f"หยุดเนื่องจาก Chrome หรือการเชื่อมต่อ: {type(error).__name__}"
        print(reason)
    except KeyboardInterrupt:
        reason = "ผู้ใช้หยุดโปรแกรม"
    finally:
        try:
            save_checkpoint(rows, target)
            raw, filtered, raw_ok, filtered_ok = save_results(rows, name, reason)
            print("RAW:", raw if raw_ok else "บันทึกไม่สำเร็จ")
            print("FILTERED:", filtered if filtered_ok else "บันทึกไม่สำเร็จ")
            print("CHECKPOINT:", target)
        finally:
            if driver is not None and access_blocked:
                wait_before_closing(driver)
            elif driver is not None:
                try:
                    driver.quit()
                except WebDriverException:
                    pass
