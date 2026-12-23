
from selenium import webdriver
from selenium.webdriver.common.by import By
from openpyxl import Workbook
from urllib.parse import quote, urlparse
from pathlib import Path
import re

keyword = input("กรอกชื่อสินค้าที่ต้องการค้นหา: ")

driver = webdriver.Chrome()

url = "https://shopee.co.th/search?keyword=" + quote(keyword)

products = {}

try:
    driver.get(url)

    input("เมื่อสินค้าโหลดเสร็จแล้ว กด Enter "
          "(หากถูกบล็อกให้หยุดโปรแกรม Ctrl+C): ")

    elements = driver.find_elements(
        By.CSS_SELECTOR, "a[href]"
    )

    for element in elements:
        link = element.get_attribute("href")

        if not link:
            continue

        parsed = urlparse(link)

        if parsed.hostname not in (
            "shopee.co.th", "www.shopee.co.th"
        ):
            continue

        path = parsed.path

        match = re.search(
            r"(?:-i\.|/product/)(\d+)[./](\d+)(?:/|$)",
            path
        )

        if match:
            shop_id, item_id = match.groups()

            product_url = (
                f"https://shopee.co.th/product/"
                f"{shop_id}/{item_id}"
            )

            name = element.text.strip()

            if product_url not in products:
                products[product_url] = name

    wb = Workbook()
    ws = wb.active
    ws.title = "Shopee Products"

    ws.append(["No.", "Product Name", "Product URL"])

    for i, (link, name) in enumerate(
        products.items(), start=1
    ):
        ws.append([i, name, link])
        ws.cell(i + 1, 3).hyperlink = link
        ws.cell(i + 1, 3).style = "Hyperlink"

    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 60
    ws.column_dimensions["C"].width = 65

    output = Path("shopee_products.xlsx").resolve()
    wb.save(output)

    print(f"พบสินค้า {len(products)} รายการ")
    print(f"บันทึกไฟล์ที่: {output}")

finally:
    driver.quit()
