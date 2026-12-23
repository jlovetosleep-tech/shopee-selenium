import os
from pathlib import Path
from urllib.parse import urlsplit

from dotenv import load_dotenv
from playwright.sync_api import sync_playwright

# ==================================================
# CONFIG
# ==================================================

BASE_DIR = Path(__file__).resolve().parent

load_dotenv(BASE_DIR / ".env", override=True)

ENDPOINT = os.getenv("BROWSER_WS")

DEFAULT_URL = (
    "https://shopee.co.th/"
    "มือถือ-และ-แท็บเล็ต-cat.11044951"
)

if not ENDPOINT:
    raise SystemExit("ไม่พบ BROWSER_WS ในไฟล์ .env")

BLOCK_ROUTES = {
    "verify", "captcha", "challenge",
    "verification", "login"
}

BLOCK_WORDS = (
    "access denied",
    "access blocked",
    "too many requests",
    "verify you are human",
    "ยืนยันว่าคุณไม่ใช่หุ่นยนต์",
    "กรุณายืนยันตัวตนเพื่อดำเนินการต่อ",
    "เข้าสู่ระบบเพื่อดูสินค้าเพิ่มเติม"
)

# ==================================================
# MAIN
# ==================================================

def main():

    url = input(
        "URL ที่ต้องการตรวจสอบ [Enter = หมวดมือถือ]: "
    ).strip() or DEFAULT_URL

    parsed = urlsplit(url)

    if (
        parsed.scheme != "https"
        or parsed.hostname not in {
            "shopee.co.th", "www.shopee.co.th"
        }
    ):
        print("URL ไม่ถูกต้อง")
        return

    print("กำลังเชื่อมต่อ Bright Data...")

    errors = []
    failed_requests = []
    restricted = []

    with sync_playwright() as p:

        browser = p.chromium.connect_over_cdp(
            ENDPOINT,
            timeout=120000
        )

        print("เชื่อมต่อสำเร็จ")

        try:

            page = browser.new_page()

            # ตรวจสอบ JavaScript Error

            page.on(
                "pageerror",
                lambda error: errors.append(str(error))
            )

            # ตรวจสอบ Request ที่ล้มเหลว

            page.on(
                "requestfailed",
                lambda request: failed_requests.append(
                    (
                        urlsplit(request.url).hostname,
                        request.failure
                    )
                )
            )

            # ตรวจสอบ HTTP Error

            def check_response(response):

                if response.status in (
                    401, 403, 407, 429
                ):
                    restricted.append(response.status)

            page.on("response", check_response)

            response = page.goto(
                url,
                wait_until="domcontentloaded",
                timeout=60000
            )

            print(
                "HTTP Status:",
                response.status if response else None
            )

            def check_access():

                if restricted:
                    return (
                        f"พบ HTTP {restricted[0]}"
                    )

                routes = set(
                    urlsplit(page.url)
                    .path.lower().split("/")
                )

                if routes.intersection(BLOCK_ROUTES):
                    return "พบหน้าจำกัดการเข้าถึง"

                if page.locator(
                    "iframe[src*='captcha'], "
                    "iframe[src*='hcaptcha.com'], "
                    "iframe[src*='challenge']"
                ).count():
                    return "พบ CAPTCHA"

                text = page.locator(
                    "body"
                ).inner_text(
                    timeout=3000
                ).casefold()

                if any(
                    word in text
                    for word in BLOCK_WORDS
                ):
                    return "พบข้อจำกัดการเข้าถึง"

                return None

            # ตรวจสอบการโหลดหน้าเว็บ
            # สูงสุด 20 วินาที โดยไม่เปิดหน้าใหม่

            reason = None

            if response is None:
                reason = "ไม่ได้รับ HTTP Response"

            elif response.status >= 400:
                reason = f"HTTP {response.status}"

            if not reason:

                for second in range(21):

                    reason = check_access()

                    if reason:
                        break

                    title = page.title()

                    links = page.locator(
                        "a[href]"
                    ).count()

                    print(
                        f"[{second}s] "
                        f"Title: {title!r} | "
                        f"Links: {links}"
                    )

                    if title and links > 0:
                        break

                    if second < 20:
                        page.wait_for_timeout(1000)

            if reason:

                print("หยุดการทำงาน:", reason)

            else:

                print(
                    "Final Title:",
                    page.title()
                )

                print(
                    "Current URL:",
                    page.url
                )

                print(
                    "จำนวนลิงก์ทั้งหมด:",
                    page.locator("a[href]").count()
                )

                print(
                    "ขนาด HTML:",
                    len(page.content())
                )

                print(
                    "JavaScript Errors:",
                    len(errors)
                )

                print(
                    "Failed Requests:",
                    len(failed_requests)
                )

            # บันทึกข้อมูลสำหรับตรวจสอบ

            page.screenshot(
                path=str(BASE_DIR / "debug_new.png")
            )

            if not reason:

                (BASE_DIR / "debug_new.html").write_text(
                    page.content(),
                    encoding="utf-8"
                )

            print("\nJavaScript Errors:")

            for error in errors:
                print(error)

            print("\nFailed Requests:")

            for request in failed_requests:
                print(request)

            print("\nบันทึกผลตรวจสอบเรียบร้อย")

        finally:

            browser.close()

            print("ปิด Browser เรียบร้อย")


if __name__ == "__main__":
    main()