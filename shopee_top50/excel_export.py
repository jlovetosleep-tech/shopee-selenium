"""Write the RAW and Top 50 (FILTERED) Excel workbooks."""

import re

from uuid import uuid4

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .config import CORE_FIELDS, OUTPUT_DIR, TOP_PER_CATEGORY
from .rows import build_top_rows, group_products, is_top_row, is_unopened_listing, merge_product_group
from .sold import exact_sold_fields
from .urls import category_ids


# ==========================================================
# 28. SAFE EXCEL TEXT
# ==========================================================

def safe_text(value):

    if value is None:

        return ""

    if not isinstance(value, str):

        return value

    value = ILLEGAL_CHARACTERS_RE.sub(
        "", value
    )

    value = value[:32766]

    if value.startswith(
        ("=", "+", "-", "@")
    ):

        value = "'" + value

    return value


# ==========================================================
# 29. WRITE EXCEL SHEET
# ==========================================================

def write_sheet(sheet, rows):
    # ลำดับคอลัมน์ตายตัว ห้ามสลับ
    columns = (
        ("No.", 8),
        ("category id", 14),
        ("Item ID", 16),
        ("Shop ID", 14),
        ("Product Name", 55),
        ("Product URL", 65),
        ("Category", 40),
        ("Price (THB)", 14),
        ("Product Page Sold Label", 24),
        ("เรทติ้งของสินค้า", 16),
        ("Stock Count (displayed)", 24),
        ("Main Image URL", 75),
        ("Product Description", 90),
        ("Listing Sold Label", 28),
        ("Price Note", 45),
    )
    headers = [header for header, _ in columns]
    link_columns = [headers.index(name) + 1 for name in ("Product URL", "Main Image URL")]
    wrap_columns = {headers.index(name) + 1 for name in ("Product Name", "Category", "Product Description")}

    sheet.append(headers)

    for number, row in enumerate(rows, start=1):
        values = [
            number,
            (category_ids(row.get("source_url") or "") or ("",))[-1],
            # Text keeps Excel from showing long IDs in scientific notation.
            str(row.get("item_id") or ""),
            str(row.get("shop_id") or ""),
            row.get("name", ""),
            row.get("url", ""),
            row.get("category") or row.get("source_category", ""),
            row.get("price", ""),
            row.get("detail_sold_label", ""),
            row.get("rating", ""),
            row.get("stock_count"),
            row.get("main_image_url", ""),
            row.get("description", ""),
            row.get("sold_label", ""),
            row.get("price_note", ""),
        ]
        sheet.append([safe_text(value) for value in values])
        excel_row = sheet.max_row

        for column in link_columns:
            if values[column - 1]:
                cell = sheet.cell(row=excel_row, column=column)
                cell.hyperlink = values[column - 1]
                cell.style = "Hyperlink"

        for cell in sheet[excel_row]:
            cell.alignment = Alignment(vertical="top", wrap_text=cell.column in wrap_columns)

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", fgColor="305496")

    for index, (_, width) in enumerate(columns, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width

    sheet.freeze_panes = "F2"
    sheet.auto_filter.ref = sheet.dimensions


# ==========================================================
# 30. SAFE SAVE
# ==========================================================

def safe_save(book, path):

    temp = path.with_suffix(".tmp.xlsx")

    temp_saved = False
    try:

        book.save(temp)
        temp_saved = True

        temp.replace(path)

        return path

    except PermissionError:

        print(

            "[WARNING] กรุณาปิดไฟล์ Excel:",

            path.name

        )

        if temp_saved:
            backup = path.with_name(f"{path.stem}_backup_{uuid4().hex[:6]}.xlsx")
            try:
                temp.replace(backup)
                print("[BACKUP SAVED]", backup)
                return backup
            except OSError as error:
                print("[BACKUP ERROR]", error)
        return None

    except OSError as error:

        print("[SAVE ERROR]", error)

        return False

    finally:

        book.close()


def row_problem(row):
    """Say why a row has no stock total, or return an empty string."""
    status = row.get("status") or ""
    if status.startswith(("Unavailable:", "Link review:")):
        return status
    if status == "Link collected":
        return "ยังไม่ได้เปิดหน้าสินค้า"
    if row.get("stock_count") is None:
        return row.get("stock_status") or "ไม่แสดงสต็อก"
    return ""


def save_stock_workbook(rows, name):
    """Write <name>_stock.xlsx: every rank that was opened, plus one row per option."""
    book = Workbook()
    book.active.title = "Top 50"
    write_sheet(book.active, [
        dict(row, price_note="; ".join(filter(None, (row.get("price_note"), row_problem(row)))))
        for row in rows
    ])

    sheet = book.create_sheet("Stock ตามตัวเลือก")
    columns = (("No.", 8), ("Item ID", 16), ("Shop ID", 14), ("Product Name", 55),
               ("ตัวเลือก", 45), ("Price (THB)", 16), ("Stock", 12), ("สถานะ", 45))
    sheet.append([header for header, _ in columns])
    for number, row in enumerate(rows, 1):
        options = row.get("stock_by_option") or [{"status": row_problem(row)}]
        for option in options:
            sheet.append([safe_text(value) if value not in (None, "") else None for value in (
                number, str(row["item_id"]), str(row["shop_id"]), row.get("name"),
                option.get("label"), option.get("price"), option.get("stock"), option.get("status"),
            )])
    for index, (_, width) in enumerate(columns, 1):
        sheet.column_dimensions[get_column_letter(index)].width = width
        sheet.cell(row=1, column=index).font = Font(bold=True, color="FFFFFF")
        sheet.cell(row=1, column=index).fill = PatternFill(fill_type="solid", fgColor="305496")
    sheet.freeze_panes = "E2"
    sheet.auto_filter.ref = sheet.dimensions
    return safe_save(book, OUTPUT_DIR / f"{name}_stock.xlsx")


def save_results(raw_rows, name, reason):
    """Write <name>.xlsx (Top 50) and <name>_raw.xlsx, overwriting earlier runs."""
    unique_rows = []
    duplicates = []
    for group in group_products(raw_rows).values():
        primary, merged = merge_product_group(group)
        unique_rows.append(merged)
        duplicates.extend(row for row in group if row is not primary)
    unavailable_rows = [row for row in unique_rows if row["classification"] == "Unavailable"]

    top_by_category = build_top_rows(raw_rows, unique_rows)
    category_rows = [row for top_rows in top_by_category.values() for row in top_rows]
    unknown_rows = [
        row for row in unique_rows
        if row.get("sold_count") is None and row["classification"] != "Unavailable"
    ]

    review_rows = [

        row for row in unique_rows

        if row["classification"] == "Review" and not is_top_row(row)

    ]

    excluded_rows = [

        row for row in unique_rows

        if row["classification"] == "Excluded"

    ]

    raw_path = OUTPUT_DIR / f"{name}_raw.xlsx"

    filtered_path = OUTPUT_DIR / f"{name}.xlsx"

    # RAW WORKBOOK

    raw_book = Workbook()

    raw_sheet = raw_book.active

    raw_sheet.title = "Raw Products"

    write_sheet(raw_sheet, raw_rows)

    # FILTERED WORKBOOK

    filtered_book = Workbook()

    products = filtered_book.active

    products.title = "Top 50 All Categories"

    write_sheet(products, category_rows)
    write_sheet(filtered_book.create_sheet("Sold unknown"), unknown_rows)

    review_sheet = filtered_book.create_sheet(
        "Review"
    )

    write_sheet(review_sheet, review_rows)

    excluded_sheet = filtered_book.create_sheet(
        "Excluded"
    )

    write_sheet(excluded_sheet, excluded_rows)

    write_sheet(filtered_book.create_sheet("Duplicates"), duplicates)
    write_sheet(filtered_book.create_sheet("Unavailable"), unavailable_rows)

    for number, (label, rows) in enumerate(top_by_category.items(), 1):
        leaf = re.split(r"\s*[>›»]\s*", label)[-1]
        leaf = re.sub(r'[\\/*?:\[\]]', "_", leaf).strip().strip("'") or "Unknown"
        title = f"{number:03d} {leaf}"[:31]
        write_sheet(filtered_book.create_sheet(title), rows)

    # SUMMARY

    for book, summary_rows in ((raw_book, raw_rows), (filtered_book, unique_rows)):

        summary = book.create_sheet("Summary")

        summary.append([

            "รายการ",

            "จำนวน",

            "ความครบถ้วน (%)"

        ])

        total = len(summary_rows)

        summary.append([
            "ข้อมูลทั้งหมด",
            total
        ])

        summary.append(["รายการซ้ำส่วนเกินใน Raw", len(duplicates)])
        summary.append(["รายการขายไม่พบสินค้า", len(unavailable_rows)])
        summary.append(["จำนวนรายการสูงสุดต่อหมวด", TOP_PER_CATEGORY])
        summary.append(["แถวใน Top 50", len(category_rows)])
        summary.append(["แถว Top 50 ที่ยังไม่ยืนยันสภาพมือ 1 (จากหน้ารายการ)",
                        sum(map(is_unopened_listing, category_rows))])
        summary.append(["แถว Top 50 ที่หน้าเว็บแสดงยอดขายเป็นตัวเลขเต็ม",
                        sum(exact_sold_fields(row)[0] is not None for row in category_rows)])
        summary.append(["จำนวนรายการขายที่ไม่พบยอดขาย", len(unknown_rows)])
        for label, rows in top_by_category.items():
            summary.append([f"Top 50 สินค้าขายดี - {label}", len(rows)])

        fields = {

            "ชื่อสินค้า": "name",

            "ลิงก์สินค้า": "url",

            "ราคาสินค้า": "price",

            "คำอธิบายสินค้า": "description",

            "Main Image URL": "main_image_url",

            "Brand": "brand",

            "Category": "category"

        }

        for label, field in fields.items():

            count = sum(

                bool(row.get(field))

                for row in summary_rows

            )

            summary.append([

                label,

                count,

                count / total if total else 0

            ])

            summary.cell(

                row=summary.max_row,

                column=3

            ).number_format = "0.00%"

        complete = sum(

            all(row.get(field) for field in CORE_FIELDS)

            for row in summary_rows

        )

        summary.append([

            "ข้อมูลหลักครบ (ไม่นับ Brand)",

            complete,

            complete / total if total else 0

        ])

        summary.cell(

            row=summary.max_row,

            column=3

        ).number_format = "0.00%"

        # Brand Source Summary

        direct_brand_count = sum(

            bool(row.get("brand"))

            and "inferred" not in row.get(
                "brand_source", ""
            )

            for row in summary_rows

        )

        category_brand_count = sum(

            row.get("brand_source")

            == "Category (inferred)"

            for row in summary_rows

        )

        name_brand_count = sum(

            row.get("brand_source")

            == "Product Name (inferred)"

            for row in summary_rows

        )

        summary.append([

            "Brand จากข้อมูลสินค้าโดยตรง",

            direct_brand_count

        ])

        summary.append([

            "Brand จาก Category",

            category_brand_count

        ])

        summary.append([

            "Brand จาก Product Name",

            name_brand_count

        ])

        summary.append([

            "รายการสินค้าในหมวด",

            sum(row["classification"] == "Category Product" for row in summary_rows)

        ])

        summary.append([

            "Review",

            sum(row["classification"] == "Review" for row in summary_rows)

        ])

        summary.append([

            "Excluded",

            sum(row["classification"] == "Excluded" for row in summary_rows)

        ])

        summary.append([
            "ตัดสินค้าซ้ำ",
            "เก็บทุกรายการ" if book is raw_book else "Shop ID + Item ID"
        ])

        summary.append([
            "สถานะ",
            reason
        ])

        for cell in summary[1]:

            cell.font = Font(

                bold=True,

                color="FFFFFF"

            )

            cell.fill = PatternFill(

                fill_type="solid",

                fgColor="305496"

            )

        summary.column_dimensions["A"].width = 45

        summary.column_dimensions["B"].width = 65

        summary.column_dimensions["C"].width = 25

    raw_saved = safe_save(
        raw_book,
        raw_path
    )

    filtered_saved = safe_save(
        filtered_book,
        filtered_path
    )

    return (

        raw_saved or raw_path,

        filtered_saved or filtered_path,

        bool(raw_saved),

        bool(filtered_saved)

    )
