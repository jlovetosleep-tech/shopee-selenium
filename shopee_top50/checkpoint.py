"""Save the JSON checkpoint and load it back for recovery."""

import json

from datetime import datetime, timedelta

from .config import DETAIL_REUSE_DAYS
from .rating import RATING_KEYS
from .stock import STOCK_KEYS
from .urls import product_key
from .variants import option_price_range


# ==========================================================
# 27. CHECKPOINT
# ==========================================================

def save_checkpoint(rows, path):

    temp = path.with_suffix(".tmp")

    temp.write_text(

        json.dumps(

            rows,

            ensure_ascii=False,

            indent=2

        ),

        encoding="utf-8"

    )

    temp.replace(path)


def checkpoint_files(folder):
    """Checkpoints in folder: <name>_checkpoint.json, plus files from older versions."""
    paths = {*folder.glob("*_checkpoint.json"), *folder.glob("main_bestsellers_checkpoint*.json")}
    return sorted(paths, key=lambda path: path.stat().st_mtime, reverse=True)


def load_recovery_rows(path):
    rows = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(rows, list) or not rows:
        raise ValueError("Checkpoint ต้องมีรายการสินค้าอย่างน้อย 1 รายการ")
    for number, row in enumerate(rows, 1):
        if not isinstance(row, dict):
            raise ValueError(f"รายการ {number} มีรูปแบบไม่ถูกต้อง")
        key = (str(row.get("shop_id", "")), str(row.get("item_id", "")))
        urls = (row.get("url"), row.get("original_url"))
        if any(not isinstance(url, str) or product_key(url) != key for url in urls):
            raise ValueError(f"URL หรือรหัสสินค้าไม่ตรงกันในรายการ {number}")
        if row.get("sort_mode") != "bestseller":
            raise ValueError("กรุณาใช้ Checkpoint จากโหมดเก็บสินค้าขายดี")
        if not row.get("classification") or not row.get("status"):
            raise ValueError(f"รายการ {number} ขาด classification หรือ status")
    return rows


DETAIL_KEYS = (
    "name", "name_source", "description", "brand", "brand_source", "category", "category_source",
    "declared_conditions", "detail_sold_label", "classification", "status", "datetime",
    *RATING_KEYS, *STOCK_KEYS,
)


def load_recent_details(folder, days=DETAIL_REUSE_DAYS):
    """Return the newest product-page data from earlier checkpoints, by product key."""
    oldest = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    known = {}
    for path in checkpoint_files(folder):
        try:
            rows = load_recovery_rows(path) if path.stat().st_size > 2 else []
        except (OSError, ValueError):
            continue
        for row in rows:
            if row["classification"] != "Category Product" or (row.get("datetime") or "") < oldest:
                continue
            key = (row["shop_id"], row["item_id"])
            if key not in known or known[key]["datetime"] < row["datetime"]:
                known[key] = row
    return known


def reuse_details(row, known):
    """Copy earlier product-page data; keep today's listing price, image and sales."""
    source = known.get((row["shop_id"], row["item_id"]))
    # Products read before option clicking existed, or whose stock was not read, are opened again.
    if source is None or not any(o["stock"] is not None for o in source.get("stock_by_option") or []):
        return False
    row.update({key: source[key] for key in DETAIL_KEYS if key in source})
    for field, origin in (("price", "price_source"), ("main_image_url", "image_source")):
        if not row.get(field) and source.get(field):
            row[field], row[origin] = source[field], "Previous run"
    price_range = option_price_range(row["stock_by_option"])
    if price_range:
        row["price"], row["price_source"] = price_range, "Product options"
    return True
