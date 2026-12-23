import os
from pathlib import Path
from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

load_dotenv(Path(__file__).with_name(".env"))

BROWSER_WS = os.getenv("BROWSER_WS")

if not BROWSER_WS:
    raise RuntimeError("ไม่พบ BROWSER_WS ในไฟล์ .env")

with sync_playwright() as p:

    print("กำลังเชื่อมต่อ Bright Data Browser API...")

    browser = p.chromium.connect_over_cdp(
        BROWSER_WS,
        timeout=120000
    )

    try:
        print("เชื่อมต่อสำเร็จ")

        page = browser.new_page()

        response = page.goto(
            "https://example.com",
            wait_until="domcontentloaded",
            timeout=120000
        )

        print("Status:", response.status if response else None)
        print("Title:", page.title())
        print("URL:", page.url)

        page.screenshot(path="test_browser.png")

        print("บันทึกภาพ test_browser.png สำเร็จ")

    finally:
        browser.close()