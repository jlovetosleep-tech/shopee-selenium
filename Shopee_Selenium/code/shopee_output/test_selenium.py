
from selenium import webdriver

driver = webdriver.Chrome()

try:
    driver.get("https://example.com")

    print("Chrome:", driver.capabilities.get("browserVersion"))
    print("ChromeDriver:",
          driver.capabilities.get("chrome", {}).get("chromedriverVersion"))

    print("Page Title:", driver.title)

    result = driver.execute_script("return document.title;")
    print("JavaScript Result:", result)

    input("กด Enter เพื่อปิด Chrome...")

finally:
    driver.quit()
