"""Open each product in a new tab, wait for it to load, and fill in its row."""

from time import monotonic, sleep
from uuid import uuid4

from bs4 import BeautifulSoup
from selenium.common.exceptions import (
    JavascriptException,
    TimeoutException,
    WebDriverException,
)

from .brand import classify_product
from .condition import read_structured_conditions
from .config import (
    DEBUG_DIR, MAX_DEBUG_FILES, PRODUCT_BRAND_WAIT, PRODUCT_MIN_WAIT,
    PRODUCT_POLL_INTERVAL, PRODUCT_READY_TIMEOUT, PRODUCT_RETRY_WAIT,
    PRODUCT_STABLE_CHECKS, REQUIRED_FIELDS, SAVE_EVERY,
)
from .errors import AccessBlocked, ProductPageIssue
from .page_access import check_product_unavailable, ensure_access
from .product_parse import (
    read_brand_category, read_description, read_main_image_url,
    read_name, read_price, read_product_json,
)
from .rating import RATING_KEYS, read_rating
from .rows import fill_blank_fields, update_status
from .sold import read_detail_sold
from .stock import STOCK_KEYS
from .text_utils import clean_text, now
from .urls import product_key
from .variants import option_price_range, read_variant_stock


# ==========================================================
# 21. DEBUG
# ==========================================================

def save_debug(driver, row):

    if row.get("stock_count") is not None and all(
        row.get(field)
        for field in REQUIRED_FIELDS
    ):

        return

    DEBUG_DIR.mkdir(
        parents=True,
        exist_ok=True
    )

    existing = list(
        DEBUG_DIR.glob("debug_product_*.html")
    )

    if len(existing) >= MAX_DEBUG_FILES:

        return

    filename = (

        f"debug_product_"

        f"{row['shop_id']}_"

        f"{row['item_id']}_"

        f"{uuid4().hex[:6]}.html"

    )

    html_path = DEBUG_DIR / filename

    try:

        debug_soup = BeautifulSoup(

            driver.page_source,

            "html.parser"

        )

        for element in debug_soup.select(
            "script, input, textarea"
        ):

            element.decompose()

        html_path.write_text(

            str(debug_soup),

            encoding="utf-8"

        )

        print(
            "DEBUG HTML:",
            html_path
        )

    except (OSError, WebDriverException) as error:

        print(
            "[DEBUG WARNING]",
            error
        )


# ==========================================================
# 22. EXTRACT PRODUCT DETAILS
# ==========================================================

def wait_for_product_details(driver, row, expected):
    """Wait for core fields, giving Brand a short grace period."""
    started = monotonic()
    deadline = started + PRODUCT_READY_TIMEOUT
    last_signature = None
    stable_count = 0
    missing = ["name", "price", "description", "main_image_url", "category"]
    print("[WAIT] รอหน้าสินค้าโหลดข้อมูล...", flush=True)

    while True:
        page = ensure_access(driver, row["original_url"])
        if page.get("resumed"):
            started = monotonic()
            deadline = started + PRODUCT_READY_TIMEOUT
            last_signature = None
            stable_count = 0

        check_product_unavailable(page, expected)
        if product_key(page["url"]) == expected:
            state = driver.execute_script("return document.readyState")
            if state in {"interactive", "complete"}:
                soup = BeautifulSoup(driver.page_source, "html.parser")
                product = read_product_json(soup)
                name = read_name(product, soup)
                price, _ = read_price(driver, product, soup, {})
                description = read_description(product, soup)
                main_image, _ = read_main_image_url(driver, product, soup, {})
                brand, category, _, _ = read_brand_category(
                    driver, product, soup, name
                )
                if clean_text(name).casefold() in {
                    "shopee", "shopee thailand", "shopee thailand | ช้อปปี้"
                }:
                    name = ""
                fields = {
                    "name": name, "price": price, "description": description,
                    "main_image_url": main_image, "category": category,
                }
                missing = [k for k, value in fields.items() if not value]
                signature = (name, price, description, main_image, category)
                if not missing:
                    stable_count = stable_count + 1 if signature == last_signature else 1
                    last_signature = signature
                    if (stable_count >= PRODUCT_STABLE_CHECKS
                            and monotonic() - started >= PRODUCT_MIN_WAIT
                            and (brand or monotonic() - started >= PRODUCT_BRAND_WAIT)
                            and monotonic() <= deadline):
                        print("[READY] ข้อมูลหลักพร้อมและคงที่ "
                              f"({monotonic() - started:.1f} วินาที)", flush=True)
                        if not brand:
                            print("[INFO] ไม่พบ Brand ภายในเวลารอที่กำหนด — บันทึกข้อมูลหลักตามที่พบจริง", flush=True)
                        return True
                else:
                    last_signature = None
                    stable_count = 0
            else:
                stable_count = 0
                last_signature = None
                missing = ["document ยังโหลดอยู่"]
        else:
            stable_count = 0
            last_signature = None
            missing = ["หน้าสินค้าไม่ตรงกับ URL"]

        remaining = deadline - monotonic()
        if remaining <= 0:
            print("[WAIT TIMEOUT] รอครบกำหนดแล้ว — "
                  + ("ยังขาด: " + ", ".join(missing) if missing
                     else "ข้อมูลยังไม่คงที่")
                  + " | อ่านข้อมูลที่มีและบันทึกสถานะตามจริง", flush=True)
            return False
        sleep(min(PRODUCT_POLL_INTERVAL, remaining))


def extract_details(driver, row):

    expected = (

        row["shop_id"],

        row["item_id"]

    )

    wait_for_product_details(driver, row, expected)

    page = ensure_access(driver, row["original_url"])

    check_product_unavailable(page, expected)
    if product_key(page["url"]) != expected:
        raise ProductPageIssue("Review", "หน้าปลายทางไม่ตรงกับรหัสสินค้า")

    soup = BeautifulSoup(

        driver.page_source,

        "html.parser"

    )

    product = read_product_json(soup)
    row["declared_conditions"] = read_structured_conditions(product)

    # Name

    name = read_name(product, soup)

    if not name or clean_text(name).casefold() in {
        "shopee", "shopee thailand", "shopee thailand | ช้อปปี้"
    }:
        raise ProductPageIssue("Review", "ยังยืนยันชื่อสินค้าจากหน้าเว็บไม่ได้")
    row["name"] = name
    row["name_source"] = "Product Page"
    row["detail_sold_label"] = read_detail_sold(driver, name)
    try:
        row.update(read_rating(driver, product, name))
    except JavascriptException:
        row.update({"rating": "", "rating_count": "", "rating_source": "อ่านเรทติ้งไม่ได้"})
    for key in STOCK_KEYS:
        row.pop(key, None)

    # Price

    price, price_source = read_price(

        driver,

        product,

        soup,

        row

    )

    if price:

        row["price"] = price

        row["price_source"] = price_source

    # Description

    description = read_description(

        product,

        soup

    )

    if description:

        row["description"] = description

    # Main Image URL

    main_image, image_source = read_main_image_url(

        driver,

        product,

        soup,

        row

    )

    if main_image:

        row["main_image_url"] = main_image

        row["image_source"] = image_source

    # Brand and Category

    (

        brand,

        category,

        brand_source,

        category_source

    ) = read_brand_category(

        driver,

        product,

        soup,

        row["name"]

    )

    row["brand"] = brand

    row["category"] = category

    row["brand_source"] = brand_source

    row["category_source"] = category_source

    try:
        row.update(read_variant_stock(
            driver, check_access=lambda: ensure_access(driver, row["original_url"])))
        price_range = option_price_range(row["stock_by_option"])
        if price_range:
            row["price"], row["price_source"] = price_range, "Product options"
    except JavascriptException:
        row["stock_status"] = "อ่านสต็อกไม่ได้"

    # Classification

    row["classification"] = classify_product(

        row["name"],

        row["brand"],

        row["category"]

    )

    row["datetime"] = now()

    update_status(row)

    save_debug(driver, row)

    return row


# ==========================================================
# 24. PROCESS PRODUCT DETAILS
# ==========================================================

def inspect_product(driver, row, *, fill_only=False):
    """Read one product while preserving previous values on page errors."""
    url = row["original_url"]
    expected = (row["shop_id"], row["item_id"])
    candidate = dict(row)
    try:
        try:
            driver.get(url)
        except TimeoutException:
            # If the browser landed on an access denial, stop the whole run.
            page = ensure_access(driver, url)
            check_product_unavailable(page, expected)
            raise ProductPageIssue("Review", "หน้าสินค้าโหลดเกินเวลา")
        extract_details(driver, candidate)
        page = ensure_access(driver, url)
        check_product_unavailable(page, expected)
        if product_key(page["url"]) != expected:
            raise ProductPageIssue("Review", "หน้าปลายทางไม่ตรงกับรหัสสินค้า")
        # Do not treat listing fallback or a generic site title as verification.
        if not candidate.get("name") or clean_text(candidate["name"]).casefold() in {
            "shopee", "shopee thailand", "shopee thailand | ช้อปปี้"
        }:
            raise ProductPageIssue("Review", "ยังยืนยันชื่อสินค้าจากหน้าเว็บไม่ได้")
    except ProductPageIssue as issue:
        row["classification"] = issue.status
        row["status"] = ("Unavailable: " if issue.status == "Unavailable" else "Link review: ") + str(issue)
        row["datetime"] = now()
        print(row["status"], flush=True)
        return

    if fill_only:
        if row.get("name_source") == "URL":
            row["name"], row["name_source"] = candidate["name"], candidate["name_source"]
        fill_blank_fields(row, candidate)
        row["classification"] = candidate["classification"]
        row["declared_conditions"] = candidate.get("declared_conditions", [])
        if candidate.get("detail_sold_label"):
            row["detail_sold_label"] = candidate["detail_sold_label"]
        if candidate.get("rating") or not row.get("rating"):
            for key in RATING_KEYS:
                row[key] = candidate.get(key, "")
        for key in STOCK_KEYS:
            if key in candidate:
                row[key] = candidate[key]
            else:
                row.pop(key, None)
        row["datetime"] = candidate["datetime"]
        update_status(row)
    else:
        row.update(candidate)


def inspect_with_retry(driver, row):
    """Open the product again once when its page could not be read."""
    inspect_product(driver, row)
    if row["status"].startswith(("Unavailable:", "Link review:")):
        print(f"[RETRY] ลองเปิดอีกครั้งใน {PRODUCT_RETRY_WAIT} วินาที", flush=True)
        sleep(PRODUCT_RETRY_WAIT)
        inspect_product(driver, row)


def process_products(
    driver,
    page_rows,
    checkpoint,
    save_excel_callback,
    opened_products,
    *,
    on_product_finished=None,
):

    listing_handle = driver.current_window_handle
    listing_url = driver.current_url

    checked = 0

    for row in page_rows:

        key = (row["shop_id"], row["item_id"])
        if key in opened_products:
            continue

        ensure_access(driver, listing_url)
        checked += 1

        print("\n" + "-" * 60)

        print(
            f"กำลังอ่านสินค้าลำดับที่ {checked}",
            flush=True
        )

        print(row["url"])

        detail_handle = None

        try:

            driver.switch_to.new_window("tab")

            detail_handle = (
                driver.current_window_handle
            )

            inspect_with_retry(driver, row)

            opened_products.add(key)
            checkpoint()

            print(

                "ชื่อสินค้า:",

                row["name"] or "ไม่พบ"

            )

            print(

                "ราคา:",

                row["price"] or "ไม่พบ"

            )

            print(

                "Price Source:",

                row["price_source"] or "ไม่พบ"

            )

            print(

                "คำอธิบาย:",

                len(row["description"]),

                "ตัวอักษร"

            )

            print(

                "Brand:",

                row["brand"] or "ไม่พบ"

            )

            print(

                "Brand Source:",

                row["brand_source"] or "ไม่พบ"

            )

            print(

                "Category:",

                row["category"] or "ไม่พบ"

            )

            print(

                "Category Source:",

                row["category_source"] or "ไม่พบ"

            )

            print("Rating:", row.get("rating") or "ไม่พบ", "|", row.get("rating_source", ""))
            stock_count = row.get("stock_count")
            print("Stock Count:", stock_count if stock_count is not None else "ไม่แสดง")
            print("Main Image URL:", row["main_image_url"] or "ไม่พบ")
            print("Image Source:", row["image_source"] or "ไม่พบ")

            print(

                "Classification:",

                row["classification"]

            )

            print(

                "Status:",

                row["status"]

            )

            if checked % SAVE_EVERY == 0:

                save_excel_callback()

        except AccessBlocked:

            # Leave the blocked product tab open.
            detail_handle = None
            raise

        finally:

            if detail_handle:

                if detail_handle in driver.window_handles:

                    driver.switch_to.window(
                        detail_handle
                    )

                    driver.close()

            if listing_handle in driver.window_handles:

                driver.switch_to.window(
                    listing_handle
                )

        if on_product_finished is not None:
            on_product_finished(row)
