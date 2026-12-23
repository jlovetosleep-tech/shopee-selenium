# -*- coding: utf-8 -*-
"""สินค้า 50 รายการต่อหมวดต่อสัปดาห์ จากไฟล์ที่มีสิทธิ์ใช้หรือการ์ดในหน้าหมวดที่ได้รับอนุญาต

    py -m pip install openpyxl selenium pillow
    py shopee_category50.py
    py shopee_category50.py "รายการ.xlsx" --details "ข้อมูลเดิม.xlsx"
    py shopee_category50.py --selenium --details "ข้อมูลเดิม.json"
    py shopee_category50.py --export

โหมด 1 เลือกไฟล์รายการปัจจุบัน .xlsx หรือ .json
โหมด 2 ใช้เมื่อได้รับอนุญาตจาก Shopee แล้ว เปิดหน้าหมวดเองในแท็บที่โปรแกรมเปิด
เลือกแท็บและตัวกรองตามงาน กด Enter ที่หน้าต่างคำสั่งเพื่ออ่านเฉพาะการ์ดที่โหลดไว้
โปรแกรมไม่เปิดหน้าสินค้า ไม่เลื่อนหรือเปลี่ยนหน้าเอง ไม่ลองซ้ำเมื่อพบการปฏิเสธ
โหมด 3 เติมเฉพาะรายละเอียดที่ยังว่างจากไฟล์อ้างอิง โดยจับคู่ Shop ID และ Item ID
โหมด 4 ส่งออก Excel ใหม่จากข้อมูลในฐานข้อมูลของโปรแกรมนี้

ไฟล์ผลลัพธ์และฐานข้อมูลอยู่ใน shopee_category50 แยกจากโค้ดเดิม
เก็บตามลำดับแรกที่พบ นับจันทร์ถึงอาทิตย์ตามเวลาไทย แยกตามรหัสหมวด
ค่าขายแล้วอาจเป็นตัวเลขย่อหรือยอดสะสม ใช้ข้อความที่พบเท่านั้น
หากไม่มีรูปตัวอย่างที่เบราว์เซอร์อ่านได้ ให้ดูลิงก์รูปบนการ์ดเมื่อมีสิทธิ์
ตรวจวันที่และแหล่งที่มาของรายละเอียดก่อนนำไปใช้ เพราะข้อความเก่าอาจเปลี่ยนแล้ว
"""
from __future__ import annotations

import argparse
import io
import json
import os
import re
import sqlite3
import sys
import base64
from zipfile import BadZipFile
from contextlib import closing
from datetime import date, datetime, timezone, timedelta
from pathlib import Path
from urllib.parse import urlsplit, unquote
from uuid import uuid4

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

TH = timezone(timedelta(hours=7))
ROOT = Path(__file__).resolve().parent / "shopee_category50"
LIMIT = 50
HOSTS = {"shopee.co.th", "www.shopee.co.th", "m.shopee.co.th"}
FIELDS = ("name", "price", "image", "description", "sold")
LABELS = ("ชื่อสินค้า", "ราคา (บาท)", "Main Image URL", "รายละเอียดสินค้า", "ขายแล้วตามหน้าเว็บ")
SENSITIVE = ("captcha", "challenge", "verify", "verification")


class StopRun(Exception):
    """หยุดทั้งรอบทันทีเมื่อมีปัญหาสิทธิ์เข้าถึงหรือยืนยันหน้าไม่ได้"""


def now():
    return datetime.now(TH)


def week_of(day):
    year, week, _ = day.isocalendar()
    return f"{year}-W{week:02d}"


def text(value):
    if value is None:
        return ""
    return ILLEGAL_CHARACTERS_RE.sub("", str(value)).strip()


def digits(value):
    s = re.sub(r"\.0+$", "", text(value))
    return s if re.fullmatch(r"[0-9]{1,22}", s) else ""


def safe_url(value, *, shopee=False):
    s = text(value)
    if s.startswith("//"):
        s = "https:" + s
    try:
        u = urlsplit(s)
        if (u.scheme != "https" or not u.hostname or u.username or u.password
                or u.port not in (None, 443) or re.search(r"[\s\\]", s)):
            return ""
        if shopee and u.hostname not in HOSTS:
            return ""
    except ValueError:
        return ""
    return s


def key_from(url):
    url = safe_url(url, shopee=True)
    if not url:
        return None
    m = re.search(r"(?:/product/(\d+)/(\d+)|(?:-|/)i\.(\d+)\.(\d+))/?$",
                  unquote(urlsplit(url).path))
    return (m[1] or m[3], m[2] or m[4]) if m else None


def category_from(url):
    m = re.search(r"(?:-|/)cat\.([0-9.]+)/*$", unquote(urlsplit(text(url)).path))
    return digits(m[1].split(".")[-1]) if m else ""


def connect():
    ROOT.mkdir(exist_ok=True, parents=True)
    db = sqlite3.connect(ROOT / "weekly.sqlite3", timeout=10)
    db.row_factory = sqlite3.Row
    db.execute("""CREATE TABLE IF NOT EXISTS products (
        week TEXT, cat TEXT, shop TEXT, item TEXT, pos INTEGER, captured TEXT,
        name TEXT, price TEXT, image TEXT, description TEXT, sold TEXT, photo BLOB,
        desc_source TEXT, desc_date TEXT,
        PRIMARY KEY(week,cat,shop,item), UNIQUE(week,cat,pos), CHECK(pos BETWEEN 1 AND 50))""")
    return db


def rows_for(db, group):
    return db.execute("SELECT * FROM products WHERE week=? AND cat=? ORDER BY pos", group).fetchall()


def save(db, group, key, data, stamp, photo=None):
    """Transactions protect the cap across restarts. A repeat can only fill blanks."""
    values = {f: text(data.get(f)) for f in FIELDS}
    values["image"] = safe_url(values["image"])
    if not any(values.values()):
        return "empty"
    source = text(data.get("desc_source")) if values["description"] else ""
    desc_date = text(data.get("desc_date")) if values["description"] else ""
    with db:
        db.execute("BEGIN IMMEDIATE")
        old = db.execute("SELECT * FROM products WHERE week=? AND cat=? AND shop=? AND item=?",
                         (*group, *key)).fetchone()
        if old:
            filled = {f: old[f] or values[f] for f in FIELDS}
            thumb = old["photo"] or (photo if filled["image"] == values["image"] else None)
            if all(filled[f] == old[f] for f in FIELDS) and thumb == old["photo"]:
                return "duplicate"
            db.execute("""UPDATE products SET name=?,price=?,image=?,description=?,sold=?,photo=?,
                desc_source=?,desc_date=?
                WHERE week=? AND cat=? AND shop=? AND item=?""",
                       (*filled.values(), thumb, old["desc_source"] or source,
                        old["desc_date"] or desc_date, *group, *key))
            return "filled"
        n = db.execute("SELECT count(*) FROM products WHERE week=? AND cat=?", group).fetchone()[0]
        if n >= LIMIT:
            return "full"
        db.execute("INSERT INTO products VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                   (*group, *key, n + 1, stamp, *values.values(), photo, source, desc_date))
    return "added"


def missing(row):
    return [label for f, label in zip(FIELDS, LABELS) if not row[f]]


def excel_price(s):
    p = s.replace(",", "").strip().removeprefix("฿").strip()
    if re.fullmatch(r"\d{1,12}(?:\.\d{1,2})?", p):
        return float(p)
    return s


def export_group(db, group):
    week, cat = group
    rows = rows_for(db, group)
    if not rows:
        print(f"{week} | {cat} | ยังไม่ได้รับข้อมูลสินค้า")
        return None
    folder = ROOT / week
    folder.mkdir(exist_ok=True)
    path = folder / f"shopee_{cat}_{week}.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.title = "สินค้า"
    headers = ["ลำดับ", "ภาพตัวอย่าง", LABELS[0], LABELS[1], LABELS[4], LABELS[3], LABELS[2],
               "Product URL", "สถานะข้อมูล", "Shop ID", "Item ID", "Category ID", "วันที่เก็บ (ไทย)",
               "ที่มาของรายละเอียด", "วันที่ของรายละเอียด"]
    widths = (9, 15, 42, 19, 24, 60, 36, 38, 32, 18, 18, 16, 23, 44, 24)
    sheet.append(headers)
    for i, width in enumerate(widths, 1):
        sheet.column_dimensions[get_column_letter(i)].width = width
    for cell in sheet[1]:
        cell.fill = PatternFill("solid", fgColor="133959")
        cell.font = Font(name="Tahoma", size=11, color="FFFFFF", bold=True)
        cell.alignment = Alignment(vertical="center", horizontal="center")
    sheet.row_dimensions[1].height = 29
    sheet.sheet_view.showGridLines = False
    for i, r in enumerate(rows, 2):
        product = f"https://shopee.co.th/product/{r['shop']}/{r['item']}"
        problems = missing(r)
        if len(r["description"]) > 32767:
            problems.append("ข้อความยาวเกิน Excel ดูต้นฉบับในฐานข้อมูล")
        status = "ขาด " + ", ".join(problems) if problems else "ครบ"
        vals = [r["pos"], "เปิดรูป" if r["image"] else "", r["name"], excel_price(r["price"]),
                r["sold"], r["description"], r["image"], product, status,
                r["shop"], r["item"], cat, r["captured"], r["desc_source"], r["desc_date"]]
        sheet.row_dimensions[i].height = 72
        for j, val in enumerate(vals, 1):
            cell = sheet.cell(i, j, val)
            if isinstance(val, str):
                cell.data_type = "s"  # Do not evaluate seller text as an Excel formula.
            color = "EAF2F8" if i % 2 else "FFFFFF"
            if j in (6, 14, 15) and r["desc_source"].startswith("อ้างอิง"):
                color = "FFF2D6"
            if j == 9:
                color = "FFEDD5" if problems else "D1FAE5"
            cell.fill = PatternFill("solid", fgColor=color)
            link = r["image"] if j in (2, 7) else product if j == 8 else ""
            if link and len(link) <= 2048:
                cell.hyperlink = link
            cell.font = Font(name="Tahoma", size=10, color="1267B1" if link else "18364C",
                             underline="single" if link else None)
            cell.alignment = Alignment(horizontal="center" if j < 3 else None, vertical="center",
                                       wrap_text=j in (3, 5, 6, 9, 14, 15))
        sheet.cell(i, 4).number_format = '#,##0.00'
        if r["photo"]:
            from openpyxl.drawing.image import Image
            img = Image(io.BytesIO(r["photo"]))
            scale = min(88 / img.width, 88 / img.height)
            img.width, img.height = int(img.width * scale), int(img.height * scale)
            sheet.cell(i, 2).value = ""
            sheet.add_image(img, f"B{i}")
    sheet.freeze_panes = "C2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    total = sum(not missing(r) for r in rows)
    start = date.fromisocalendar(int(week[:4]), int(week[-2:]), 1)
    summary = book.create_sheet("สรุป")
    summary.column_dimensions["A"].width = 38
    summary.column_dimensions["B"].width = 76
    for a, b in [
        ("สัปดาห์ตามเวลาไทย", f"{start:%d/%m/%Y} – {start + timedelta(days=6):%d/%m/%Y}"),
        ("Category ID", cat), ("สินค้าไม่ซ้ำ", len(rows)), ("มีข้อมูล 5 ช่อง รวมรายละเอียดอ้างอิง", total),
        ("ยังขาดข้อมูลบางช่อง", len(rows)-total), ("เหลือก่อนครบ 50 รายการ", LIMIT-len(rows)),
        *[("ขาด " + label, sum(not r[f] for r in rows)) for f, label in zip(FIELDS, LABELS)],
        ("ยอดขาย", "ค่าที่แสดง ณ วันเก็บ อาจเป็นตัวเลขย่อหรือยอดรายเดือน"),
        ("รูปภาพ", "ใช้ URL รูปบนการ์ดหรือ URL จากไฟล์ อาจเป็นรูปย่อ ภาพตัวอย่างขึ้นกับสิทธิ์ของเบราว์เซอร์"),
        ("ใช้รายละเอียดอ้างอิง", sum(r["desc_source"].startswith("อ้างอิง") for r in rows)),
        ("สีเหลืองในช่องรายละเอียด", "เติมจากไฟล์ที่มี Shop ID และ Item ID ตรงกัน ข้อมูลอาจเปลี่ยนแล้ว ให้ตรวจวันที่ที่คอลัมน์ O"),
        ("ลำดับ", "ลำดับรับข้อมูลครั้งแรกของสัปดาห์ ไม่ยืนยันอันดับขายดีหรือยอดนิยม"),
        ("รายการซ้ำ", "ใช้ Shop ID และ Item ID ภายในหมวดเดียวกัน เติมเฉพาะช่องที่ว่าง")]:
        summary.append([a, b])
        for cell in summary[summary.max_row]:
            cell.font = Font(name="Tahoma", size=11, color="17364B", bold=cell.column == 1)
            cell.fill = PatternFill("solid", fgColor="DCEAF4" if cell.column == 1 else "F2F8FA")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        summary.row_dimensions[summary.max_row].height = 34
    temp = path.with_name(f".tmp_{uuid4().hex}.xlsx")
    try:
        book.save(temp)
        try:
            os.replace(temp, path)
        except PermissionError:
            path = path.with_name(f"{path.stem}_{now():%H%M%S}_{uuid4().hex[:5]}.xlsx")
            os.replace(temp, path)
            print("ไฟล์หลักเปิดอยู่ จึงบันทึกเป็นชื่อใหม่")
    finally:
        book.close()
        temp.unlink(missing_ok=True)
    print(f"{week} • หมวด {cat} • {len(rows)}/50 รายการ • มีข้อมูล 5 ช่อง {total} • ยังขาดรายละเอียด {sum(not r["description"] for r in rows)}\n{path}")
    return path


def source_rows(path):
    if path.suffix.lower() == ".json":
        obj = json.loads(path.read_text(encoding="utf-8-sig"))
        if isinstance(obj, dict):
            obj = obj.get("rows", obj.get("products", obj.get("raw_rows")))
        if not isinstance(obj, list) or not all(isinstance(x, dict) for x in obj):
            raise ValueError("ไฟล์ JSON ต้องเป็นรายการสินค้าจาก checkpoint")
        yield from obj
        return
    if path.suffix.lower() != ".xlsx":
        raise ValueError("รองรับ .xlsx และ .json")
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        preferred = ("Top 50 All Categories", "สินค้า", "Raw Products", "Products", "ทั้งหมด")
        sheet = next((book[t] for t in preferred if t in book.sheetnames), book.worksheets[0])
        print(f"อ่านชีต {sheet.title}")
        lines = sheet.iter_rows(values_only=True)
        headers = [text(x) for x in next(lines, ())]
        for line in lines:
            if any(x is not None for x in line):
                yield dict(zip(headers, line))
    finally:
        book.close()


def find_day(s):
    for y, m, d in re.findall(r"(?<!\d)(20\d{2})[-/]?(\d{2})[-/]?(\d{2})(?!\d)", text(s)):
        try:
            return date(int(y), int(m), int(d))
        except ValueError:
            continue
    return None



def fields_of(rec):
    values = {text(k).casefold(): text(v) for k, v in rec.items()}

    def get(*names):
        return next((values[n.casefold()] for n in names if values.get(n.casefold())), "")
    return get


def row_key(get):
    sid = digits(get("Shop ID", "shop_id", "shopid", "รหัสร้านค้า", "รหัสร้าน"))
    iid = digits(get("Item ID", "item_id", "itemid", "รหัสสินค้า"))
    link = key_from(get("Product URL", "url", "ลิงก์สินค้า", "original_url"))
    if link and ((sid and sid != link[0]) or (iid and iid != link[1])):
        return None
    if get("classification") == "Unavailable" or get("name", "Product Name", "ชื่อสินค้า") in {
            "ไม่พบสินค้า", "ไม่พบสินค้านี้", "สินค้านี้ถูกลบแล้ว"}:
        return None
    return (sid, iid) if sid and iid else link


def description_of(get):
    return get("Product Description", "description", "รายละเอียดสินค้า", "คำอธิบายสินค้า", "รายละเอียด")


def stamp_of(get):
    return get("datetime", "วันที่เก็บ (ไทย)", "captured_at", "Collected At", "วันที่เก็บ")


def fill_from_files(db, groups, paths):
    """Never add listings or import prices, sale numbers or photos from reference files."""
    targets = []
    for group in groups:
        targets.extend((group, r) for r in rows_for(db, group) if not r["description"])
    if not targets:
        print("ไม่มีแถวที่รอรายละเอียด")
        return
    keys = {(r["shop"], r["item"]) for _, r in targets}
    index = {}
    for path in paths:
        file_day = find_day(path.stem)
        for rec in source_rows(path):
            get = fields_of(rec)
            key = row_key(get)
            description = description_of(get)
            if key not in keys or not description or description in {"-", "ไม่พบสินค้า", "ไม่พบข้อมูล"}:
                continue
            src = get("ที่มาของรายละเอียด") or path.name
            day_label = get("วันที่ของรายละเอียด")
            day = find_day(day_label) if day_label else find_day(stamp_of(get)) or file_day
            index.setdefault(key, []).append((day, description, src))
    updated = ambiguous = 0
    with db:
        for group, r in targets:
            key = (r["shop"], r["item"])
            when = find_day(r["captured"])
            options = [e for e in index.get(key, ()) if not (when and e[0] and e[0] > when)]
            if not options:
                continue
            latest = max(e[0] or date.min for e in options)
            choices = [e for e in options if (e[0] or date.min) == latest]
            if len({e[1] for e in choices}) != 1:
                ambiguous += 1
                continue
            day, desc, src = choices[0]
            src = src.removeprefix("อ้างอิง • ").removeprefix("นำเข้า • ")
            count = db.execute("""UPDATE products SET description=?,desc_source=?,desc_date=?
                WHERE week=? AND cat=? AND shop=? AND item=? AND description=''""",
                (desc, "อ้างอิง • " + src, day.isoformat() if day else "ไม่ทราบวันที่",
                 *group, *key)).rowcount
            updated += count
    print(f"เติมรายละเอียด {updated} จาก {len(targets)} แถวที่ขาด • ข้อมูลขัดแย้งจึงเว้นว่าง {ambiguous} แถว")


def import_file(db, path, default_day=None, default_cat=None):
    fallback = default_day or find_day(path.stem)
    matches = re.findall(r"(?:^|_)(11\d{6})(?=_|$)", path.stem)
    fallback_cat = default_cat or (matches[0] if len(matches) == 1 else "")
    groups = set()
    counts = dict(added=0, filled=0, duplicate=0, full=0, empty=0, invalid=0)
    for rec in source_rows(path):
        get = fields_of(rec)
        key = row_key(get)
        if not key:
            counts["invalid"] += 1
            continue
        cat = digits(get("category id", "category_id", "catid", "รหัสหมวดหมู่"))
        cat = cat or category_from(get("source_url", "Source Page URL")) or fallback_cat
        if not cat:
            fallback_cat = cat = digits(input("ระบุ Category ID สำหรับรายการที่ไม่มีหมวดในไฟล์นี้ > "))
            if not cat:
                raise ValueError("กรุณาใช้เลข Category ID")
        stamp = stamp_of(get)
        day = find_day(stamp)
        if not day:
            if not fallback:
                fallback = date.fromisoformat(input("ไม่พบวันที่เก็บ ระบุวันเก็บจริง YYYY-MM-DD > ").strip())
            day = fallback
            stamp = day.isoformat()
        group = (week_of(day), cat)
        fields = {
            "name": get("Product Name", "ชื่อสินค้า", "name", "listing_title"),
            "price": get("Price (THB)", "Price", "ราคา", "ราคา (บาท)", "listing_price"),
            "image": get("Main Image URL", "main_image_url", "listing_main_image_url", "Image URL", "image_url", "ลิงก์รูปภาพ"),
            "description": description_of(get),
            "desc_source": get("ที่มาของรายละเอียด") or ("นำเข้า • " + path.name),
            "desc_date": get("วันที่ของรายละเอียด") or day.isoformat(),
            "sold": get("Product Page Sold Label", "detail_sold_label", "sold_label", "Sold (display)",
                        "ขายแล้วตามหน้าเว็บ", "ยอดขาย", "Sold", "ขายแล้ว"),
        }
        result = save(db, group, key, fields, stamp)
        counts[result] += 1
        if result != "empty":
            groups.add(group)
    print(f"เพิ่ม {counts['added']} | เติมช่องว่าง {counts['filled']} | ซ้ำ {counts['duplicate']} | "
          f"เกิน 50 จำนวน {counts['full']} | ใช้ไม่ได้ {counts['invalid']+counts['empty']}")
    if not groups:
        print("ไม่พบรายการที่ใช้ได้ ต้องมี Shop ID กับ Item ID หรือลิงก์สินค้า และข้อมูลสินค้า")
    return groups


# Read the visible category only. No product-page navigation or clicks.
PAGE_JS = r"""
const shown = n => n && n.getClientRects().length && getComputedStyle(n).visibility !== 'hidden';
const check = [...document.querySelectorAll(
    'iframe[src*="captcha"],iframe[src*="challenge"],[id*="captcha"] canvas,[class*="captcha"] canvas,[role="slider"][class*="captcha"]'
)].some(shown);
return {url:location.href, title:document.title, captcha:check,
        body:(document.body?.innerText || '').slice(0,12000),
        status:performance.getEntriesByType('navigation')[0]?.responseStatus || 0};
"""

NUMBER = r"\d[\d,]*(?:\.\d+)?\s*(?:พัน|หมื่น|แสน|ล้าน|[kKmM])?\s*\+?"
SOLD = re.compile(
    rf"(?:(?:ขายแล้ว|ขายได้|จำหน่ายแล้ว|sold)\s*[:：]?\s*{NUMBER}(?:\s*ชิ้น)?|"
    rf"{NUMBER}(?:\s*ชิ้น)?\s*(?:sold|ขายแล้ว|ขายได้|จำหน่ายแล้ว))"
    rf"(?:\s*(?:/\s*เดือน|ต่อเดือน|/\s*month|monthly|ในเดือนนี้|ใน\s*30\s*วัน))?", re.I)


def sold_label(labels):
    hits = {" ".join(s.split()) for s in labels if SOLD.fullmatch(" ".join(s.split()))}
    return next(iter(hits)) if len(hits) == 1 else ""


def guard(p):
    route = set(urlsplit(p["url"]).path.lower().split("/"))
    visible = (p["title"] + "\n" + p["body"]).casefold()
    status = p.get("status") or 0
    if status == 429 or "too many requests" in visible:
        raise StopRun("Too Many Requests • เว็บไซต์แจ้งว่ามีคำขอมากเกินไป")
    if {"traffic", "error"} <= route:
        raise StopRun("Traffic Error • Shopee แสดงหน้าตรวจสอบการเข้าถึง")
    if status == 403 or any(t in visible for t in ("access blocked", "access denied",
                                                  "ปฏิเสธการเข้าถึง", "จำกัดการเข้าถึง")):
        raise StopRun("Access Blocked • เว็บไซต์ปฏิเสธการเข้าถึง")
    if status == 401 or "login" in route or "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม" in visible:
        raise StopRun("Login • หน้าเว็บต้องการให้เข้าสู่ระบบ")
    if p["captcha"] or route.intersection(SENSITIVE) or any(t in visible for t in (
            "verify you are human", "verify that you are human", "ยืนยันว่าคุณไม่ใช่หุ่นยนต์",
            "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ", "captcha")):
        raise StopRun("Verification • พบหน้าตรวจสอบตัวตนหรือ CAPTCHA")
    if status >= 400:
        raise StopRun(f"เว็บไซต์แจ้ง HTTP {status}")
    if not safe_url(p["url"], shopee=True):
        raise StopRun("หน้าปัจจุบันไม่ใช่ Shopee ประเทศไทย")
    return p


def check(driver):
    return guard(driver.execute_script(PAGE_JS))



GRID_JS = r"""
const displayed = n => n && n.getClientRects().length && getComputedStyle(n).visibility !== 'hidden';
const clean = t => (t || '').replace(/\s+/g, ' ').trim();
const grid = '.shopee-search-item-result__items,[data-testid="product-list"]';
const sel = '.shopee-search-item-result__item,[data-sqe="item"],[data-itemid][data-shopid],'+
  '[data-item-id][data-shop-id],[data-testid="product-card"]';
const entries = [];
const seen = new Set();
const preview = img => {
  if(!img?.complete || !img.naturalWidth || !img.naturalHeight) return '';
  try {
    const c = document.createElement('canvas');
    c.width = c.height = 96;
    const scale = Math.min(96/img.naturalWidth, 96/img.naturalHeight);
    const w = img.naturalWidth * scale, h = img.naturalHeight * scale;
    c.getContext('2d').drawImage(img, (96-w)/2, (96-h)/2, w, h);
    return c.toDataURL('image/png').split(',')[1];
  } catch(e) { return ''; }  // Cross-origin images stay as links only.
};
for (const a of document.querySelectorAll('a[href]')) {
  const card = a.closest(sel) || (a.closest(grid) ? a : null) || a.querySelector(sel);
  if(!card || !displayed(card) || !displayed(a) || seen.has(card)) continue;
  if(!/(?:\/product\/\d+\/\d+|(?:-|\/)i\.\d+\.\d+)\/?$/.test(a.pathname)) continue;
  seen.add(card);
  const selfText = x => clean(x?.innerText);
  const first = s => [...card.querySelectorAll(s)].find(displayed);
  const largest = [...card.querySelectorAll('img')].filter(displayed).sort((a,b) =>
    (b.clientWidth*b.clientHeight)-(a.clientWidth*a.clientHeight))[0];
  const sources = [largest?.currentSrc,largest?.src,largest?.dataset.src,largest?.dataset.original];
  const src = sources.find(v=>v && /^(?:https:)?\/\//.test(v) &&
                               !/placeholder|transparent\.gif|spacer\.gif/i.test(v)) || '';
  const isTitle = t => t && t.length >= 2 && !/^(?:image|product|product image|shopee|รูปสินค้า|รูปภาพ|โฆษณา|ad|sponsored|mall|preferred|ร้านแนะนำ|ส่งฟรี|ลด\s*\d+%|ใหม่|คูปอง|ซื้อเลย)$/i.test(t) &&
                       !/^(?:฿|ขายแล้ว|ขายได้|จำหน่ายแล้ว|[-+]?\d+\s*%|\d[\d,.]*\s*(?:[kKmM]|พัน|ล้าน)?\+?\s*(?:sold|ขายแล้ว))/i.test(t);
  const raw = (card.innerText || '').split(/\r?\n/).map(clean).filter(Boolean);
  const heading = first('h1,h2,h3,h4,[data-testid="product-name"],[data-sqe="name"],[itemprop="name"],.line-clamp-2,[class*="line-clamp-2"]');
  const name = [selfText(heading), clean(a.title), clean(card.title), clean(largest?.alt),
    clean(a.getAttribute('aria-label')), ...raw.filter(x=>x.length>4 && !x.includes('฿') &&
    !/^[\d,.+\-%]+$|^ส่งจาก|^ลดเพิ่ม|^ผ่อน|^โค้ด|^จังหวัด/.test(x))].find(isTitle) || '';
  const current = el => !el.closest('s,del,strike') && !getComputedStyle(el).textDecorationLine.includes('line-through');
  const tagged = [...card.querySelectorAll('[data-testid="product-price"],[itemprop="price"],[data-sqe="price"],[data-testid="current-price"]')]
    .filter(el=>displayed(el) && current(el)).map(selfText);
  const small = [...card.querySelectorAll('span,div,p,small,button')].filter(el=>displayed(el) && current(el))
    .map(selfText).filter(t=>t && t.length<=90);
  const prices = small.filter(x=>/^฿/.test(x));
  if(!prices.length && !card.querySelector('s,del,strike,[class*="line-through"]'))
    prices.push(...raw.filter(x=>/^฿/.test(x)));
  const sold = [...new Set([...raw,...small].filter(t=>/ขายแล้ว|ขายได้|จำหน่ายแล้ว|\bsold\b/i.test(t)))];
  const thumb = src && (src === largest?.currentSrc || src === largest?.src) ? preview(largest) : '';
  entries.push({url:a.href, name, image:src, tagged, prices, sold, thumb});
}
return {url:location.href, entries};
"""

MONEY = r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d{1,2})?"
PRICE = re.compile(rf"฿?\s*({MONEY})(?:\s*[-–]\s*฿?\s*({MONEY}))?(?:\s*บาท)?")


def price_of(card):
    for source in ("tagged", "prices"):
        values = set()
        for part in card[source]:
            match = PRICE.fullmatch(text(part))
            if match:
                values.add(match[1] + (" – " + match[2] if match[2] else ""))
        if len(values) == 1:
            return values.pop()
        if len(values) > 1:
            return ""
    return ""


def read_cards(driver, db, groups, fixed_group=None):
    before = check(driver)
    cat = category_from(before["url"])
    if not cat:
        raise StopRun("กรุณาเปิดหน้าหมวดที่มีรหัส -cat. ใน URL โปรแกรมไม่อ่านหน้าสินค้า")
    at = now()
    group = (week_of(at), cat)
    if fixed_group and fixed_group != group:
        raise StopRun("รหัสหมวดหรือสัปดาห์เปลี่ยน จบรอบโดยเก็บข้อมูลที่บันทึกไว้แล้ว")
    groups.add(group)
    if len(rows_for(db, group)) >= LIMIT:
        print("ครบ 50 รายการสำหรับหมวดนี้ในสัปดาห์นี้แล้ว")
        return group, LIMIT
    snap = driver.execute_script(GRID_JS)
    after = check(driver)
    if not (before["url"] == snap["url"] == after["url"]):
        raise StopRun("หน้าหมวดเปลี่ยนระหว่างอ่าน จึงไม่บันทึกข้อมูลชุดนี้")
    if week_of(now()) != group[0]:
        raise StopRun("เริ่มสัปดาห์ใหม่ระหว่างอ่าน จึงไม่บันทึกข้อมูลชุดนี้")
    added = filled = 0
    for card in snap["entries"]:
        key = key_from(card["url"])
        if not key:
            continue
        item = dict(name=text(card["name"]), price=price_of(card),
                    sold=sold_label(card["sold"]), image=safe_url(card["image"]), description="")
        if not item["name"] and not item["price"] and not item["image"]:
            continue
        photo = None
        if item["image"] and card["thumb"]:
            try:
                png = base64.b64decode(card["thumb"], validate=True)
                if png.startswith(b"\x89PNG\r\n\x1a\n") and len(png) <= 65536:
                    photo = png
            except ValueError:
                pass
        status = save(db, group, key, item, at.strftime("%Y-%m-%d %H:%M:%S"), photo)
        added += status == "added"
        filled += status == "filled"
        if status == "full":
            break
    rows = rows_for(db, group)
    print(f"หมวด {cat} • เพิ่ม {added} • เติมข้อมูล {filled} • รวม {len(rows)}/{LIMIT}")
    if not snap["entries"]:
        print("ไม่พบการ์ดในหน้าหมวดที่แสดง จึงยังไม่มีรายการใหม่")
    if rows:
        print(" | ".join(f"ขาด {label} {sum(not r[f] for r in rows)}" for f, label in
                         zip(FIELDS, LABELS) if f != "description"))
    return group, len(rows)


def collect(driver, db, groups):
    print("เปิดหน้าหมวดเองในแท็บที่โปรแกรมเปิด แล้วเลือกการเรียงและตัวกรองที่ต้องการ")
    print("อ่านเฉพาะการ์ดที่โหลดแล้ว ไม่ต้องคลิกลิงก์สินค้า หยุดทันทีหากเว็บไซต์จำกัดสิทธิ์")
    group = None
    while True:
        command = input("Enter อ่านการ์ดที่แสดง  |  q จบและบันทึก Excel > ").strip().lower()
        if command == "q":
            return
        if command:
            continue
        group, total = read_cards(driver, db, groups, group)
        if total >= LIMIT:
            return
        print("หากมีการ์ดที่ยังไม่ได้อ่าน ให้เลื่อนดูในหน้าหมวดเดิมแล้วกด Enter หรือกด q เพื่อจบ")


def browser_mode(db, groups):
    print("โหมดเว็บใช้เมื่อได้รับอนุญาตเป็นลายลักษณ์อักษรจาก Shopee และเข้าใช้งานได้ตามปกติแล้วเท่านั้น")
    if input("ตรงตามเงื่อนไขข้างต้นหรือไม่ [y/N] > ").strip().lower() != "y":
        print("ยกเลิกการเปิดเว็บ เลือกโหมดไฟล์เดิมเพื่อทำงานแบบออฟไลน์ได้")
        return 0
    from selenium import webdriver
    from selenium.common.exceptions import WebDriverException
    from PIL import Image as _check_image_support  # noqa: F401
    options = webdriver.ChromeOptions()
    options.add_experimental_option("detach", True)
    driver = None
    keep = False
    try:
        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(45)
        collect(driver, db, groups)
        return 0
    except (StopRun, WebDriverException) as err:
        keep = True
        print("หยุดทั้งรอบ •", str(err).splitlines()[0][:250])
        print("ไม่มีการลองซ้ำอัตโนมัติ หากถูกจำกัดสิทธิ์ให้ติดต่อ Shopee ก่อนใช้งานต่อ")
        return 2
    finally:
        if driver is not None:
            try:
                if keep:
                    driver.service.stop()
                    print("เปิด Chrome ค้างไว้ให้ตรวจสอบ ปิดได้เองเมื่อเสร็จ")
                else:
                    driver.quit()
            except (OSError, WebDriverException):
                pass


def choose_files():
    try:
        import tkinter as tk
        from tkinter.filedialog import askopenfilenames
        win = tk.Tk()
        win.withdraw()
        try:
            return [Path(x) for x in askopenfilenames(
                title="เลือกไฟล์ .xlsx หรือ .json ตามที่โปรแกรมแจ้ง", filetypes=[("Excel / JSON", "*.xlsx *.json")])]
        finally:
            win.destroy()
    except (ImportError, RuntimeError, OSError):
        pass
    except Exception as error:
        if type(error).__name__ != "TclError":
            raise
    s = input("วางพาธไฟล์ .xlsx หรือ .json > ").strip().strip('"')
    return [Path(s)] if s else []



def main():
    parser = argparse.ArgumentParser(description="สรุปสินค้าโดยไม่เปิดหน้าสินค้า")
    parser.add_argument("files", nargs="*", type=Path, help="ไฟล์รายการหลัก .xlsx หรือ .json")
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--selenium", action="store_true", help="เปิด Chrome ให้อ่านการ์ดที่ได้รับอนุญาต")
    modes.add_argument("--export", action="store_true", help="เขียนรายงานจากฐานข้อมูลของเวอร์ชันนี้")
    parser.add_argument("--details", nargs="+", type=Path,
                        help="ไฟล์อ้างอิง ใช้เติมรายละเอียดสินค้าอย่างเดียว")
    parser.add_argument("--date", type=date.fromisoformat, help="วันเก็บรายการหลัก YYYY-MM-DD เมื่อไม่พบวันที่")
    parser.add_argument("--category-id", help="รหัสหมวดหากรายการหลักไม่มีรหัสหมวด")
    args = parser.parse_args()
    if args.files and (args.selenium or args.export):
        parser.error("กรุณาเลือกโหมดเดียว")
    if args.category_id is not None and not digits(args.category_id):
        parser.error("รหัสหมวดต้องเป็นตัวเลข")
    menu = not any((args.files, args.selenium, args.export, args.details))
    if menu:
        mode = input("1 อ่านรายการจาก Excel หรือ JSON แบบออฟไลน์\n"
                     "2 Selenium อ่านการ์ดหน้าหมวดที่ได้รับอนุญาตเท่านั้น\n"
                     "3 เติมรายละเอียดให้รายการเดิมจากไฟล์อ้างอิง โดยไม่เปิดเว็บ\n"
                     "4 สร้าง Excel ใหม่จากรายการที่เคยบันทึกด้วยโปรแกรมนี้\n"
                     "เลือก 1, 2, 3 หรือ 4 > ").strip()
        if mode == "1":
            print("เลือกไฟล์รายการหลักก่อน ยังไม่ต้องเลือกไฟล์อ้างอิง")
            args.files = choose_files()
            if not args.files:
                return 0
        elif mode == "2":
            args.selenium = True
        elif mode == "3":
            args.details = choose_files()
            if not args.details:
                return 0
        elif mode == "4":
            args.export = True
        else:
            return 0
    groups = set()
    result = 0
    with closing(connect()) as db:
        try:
            if args.selenium:
                result = browser_mode(db, groups)
            elif args.files:
                for file in args.files:
                    print("รายการหลัก", file.name)
                    groups.update(import_file(db, file, args.date, digits(args.category_id)))
            else:
                groups.update(tuple(r) for r in db.execute("SELECT DISTINCT week,cat FROM products"))
                if not groups:
                    print("ยังไม่มีรายการ ให้เลือกโหมด 1 หรือ 2 ก่อน")
            if groups and menu and not args.export and not args.details and result == 0:
                if any(not row["description"] for g in groups for row in rows_for(db, g)):
                    if input("เติมรายละเอียดจาก Excel หรือ JSON เดิมด้วยหรือไม่ [y/N] > ").strip().lower() == "y":
                        print("เลือกไฟล์อ้างอิง โปรแกรมจะใช้เฉพาะรายละเอียดที่จับคู่ได้")
                        args.details = choose_files()
            if args.details and groups:
                fill_from_files(db, groups, args.details)
        except (KeyboardInterrupt, EOFError):
            print("\nหยุดตามคำสั่ง ข้อมูลที่บันทึกแล้วอยู่ในฐานข้อมูล")
            result = 130
        finally:
            for group in sorted(groups):
                export_group(db, group)
    return result


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (OSError, ValueError, sqlite3.Error, ImportError, BadZipFile) as exc:
        print(f"ดำเนินการไม่สำเร็จ • {exc}", file=sys.stderr)
        print("ข้อมูลที่บันทึกแล้วสร้าง Excel ใหม่ได้ด้วย --export", file=sys.stderr)
        sys.exit(1)

