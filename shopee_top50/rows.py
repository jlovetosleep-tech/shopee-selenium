"""Product rows: create, status, merge duplicates, and rank the Top 50 per category."""

from .condition import is_confirmed_new, product_condition
from .config import CORE_FIELDS, FIELD_SOURCES, REQUIRED_FIELDS, TOP_PER_CATEGORY
from .text_utils import now
from .urls import name_from_url


# ==========================================================
# 19. CREATE PRODUCT ROW
# ==========================================================

def create_row(item, source_url, page_number):

    shop_id = item["shop_id"]

    item_id = item["item_id"]

    listing_price = item.get(
        "listing_price", ""
    )

    listing_main_image = item.get(
        "listing_main_image_url", ""
    )

    return {

        "name": item.get("listing_title") or name_from_url(item["url"]),
        "name_source": "Listing Page" if item.get("listing_title") else "URL",
        "collect_mode": "listing",
        # Kept so a missing price can be diagnosed offline.
        "listing_text": (item.get("listing_text") or "")[:500],

        "url": (
            "https://shopee.co.th/product/"
            f"{shop_id}/{item_id}"
        ),

        "original_url": item["url"],

        "price": listing_price,

        "price_source": (
            "Listing Page"
            if listing_price else ""
        ),

        "description": "",

        "main_image_url": listing_main_image,

        "image_source": (
            "Listing Page"
            if listing_main_image else ""
        ),

        "sold_count": item.get("sold_count"),
        "sold_label": item.get("sold_label", ""),

        "listing_price": listing_price,

        "listing_main_image_url": listing_main_image,

        "shop_id": shop_id,

        "item_id": item_id,

        "brand": "",

        "category": "",

        "brand_source": "",

        "category_source": "",

        "page": page_number,

        "source_url": source_url,

        "classification": "Review",

        "status": "Link collected",

        "datetime": now()

    }


# ==========================================================
# 20. DATA STATUS
# ==========================================================

def update_status(row):

    missing = [

        field

        for field in REQUIRED_FIELDS

        if not row.get(field)

    ]

    row["status"] = (

        "Missing: " + ", ".join(missing)

        if missing

        else "Complete"

    )


def fill_blank_fields(target, source):
    for field in REQUIRED_FIELDS:
        if not target.get(field) and source.get(field):
            target[field] = source[field]
            if field in FIELD_SOURCES:
                key = FIELD_SOURCES[field]
                target[key] = source.get(key, "")


def group_products(rows):
    grouped = {}
    for row in rows:
        key = (str(row["shop_id"]), str(row["item_id"]))
        grouped.setdefault(key, []).append(row)
    return grouped


def merge_product_group(group):
    # Prefer a detail row, then the row with the most core fields.
    ranked = sorted(
        group,
        key=lambda row: (
            row.get("classification") == "Unavailable",
            row.get("status") != "Link collected",
            row.get("classification") == "Category Product",
            sum(bool(row.get(field)) for field in CORE_FIELDS),
            row.get("datetime") or "",
        ),
        reverse=True,
    )
    primary = ranked[0]
    merged = dict(primary)
    for row in ranked[1:]:
        fill_blank_fields(merged, row)
    # When duplicate cards show different counts, retain the lowest observed value.
    observed = [row for row in group if row.get("sold_count") is not None]
    if observed:
        sold_row = min(observed, key=lambda row: row["sold_count"])
        merged["sold_count"] = sold_row["sold_count"]
        merged["sold_label"] = sold_row.get("sold_label", "")
    if merged.get("classification") == "Category Product":
        update_status(merged)
    return primary, merged


def is_unopened_listing(row):
    return row.get("collect_mode") == "listing" and row.get("status") == "Link collected"


def is_top_row(row):
    """Opened products must be confirmed new; listing-only rows must not look used."""
    if is_unopened_listing(row):
        ranked = row.get("in_grid") or row.get("sold_count") is not None
        return bool(ranked) and product_condition(row)[0] in {"มือ 1", "ไม่ระบุสภาพ"}
    return is_confirmed_new(row)


def bestseller_category_keys(rows):
    """Keep each listing's first position in Shopee's displayed order."""
    categories = {}
    for row in rows:
        # Cards without a sold label are ads or suggestions outside the ranked grid.
        if row.get("collect_mode") == "listing" and row.get("sold_count") is None and not row.get("in_grid"):
            continue
        label = row.get("source_category") or row.get("category") or "Unknown"
        key = (str(row["shop_id"]), str(row["item_id"]))
        categories.setdefault(label, {}).setdefault(key, None)
    return categories


def top_listing_rows(raw_rows):
    """Return the raw rows behind the current Top 50, in Shopee's order."""
    primary = {key: merge_product_group(group)[0] for key, group in group_products(raw_rows).items()}
    return [
        row
        for keys in bestseller_category_keys(raw_rows).values()
        for row in [primary[key] for key in keys if is_top_row(primary[key])][:TOP_PER_CATEGORY]
    ]


def build_top_rows(raw_rows, unique_rows):
    products = {
        (str(row["shop_id"]), str(row["item_id"])): row for row in unique_rows
    }
    top = {}
    for label, keys in bestseller_category_keys(raw_rows).items():
        top[label] = [
            dict(products[key], source_category=label, bestseller_rank=rank)
            for rank, key in enumerate(keys, start=1)
            if is_top_row(products[key])
        ][:TOP_PER_CATEGORY]
    return top
