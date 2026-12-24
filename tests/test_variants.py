"""Clicking product options: a local imitation page in headless Chrome, never Shopee itself."""

import json

import pytest
from openpyxl import load_workbook
from selenium import webdriver
from selenium.common.exceptions import WebDriverException

from shopee_top50 import collector, excel_export, product_detail, variants
from shopee_top50.checkpoint import reuse_details
from shopee_top50.errors import ProductPageIssue
from test_listing_mode import FakeDriver, listing_row, offline, read_row  # noqa: F401

# Clicking a selected option clears it, some combinations are disabled, and stock updates late.
PAGE = """<!doctype html><meta charset="utf-8"><body><h1>มือถือทดสอบ</h1>
<div id="panel"><section aria-live="polite"><div id="price" style="font-size:30px">฿100</div>
<div style="font-size:14px;text-decoration:line-through">฿999</div></section>
<div id="groups"></div>
<section><h2>จำนวน</h2><div><div class="shopee-input-quantity"><button>-</button>
<input value="1"><button>+</button></div><div id="stock"></div></div></section>
<button class="btn-solid-primary" onclick="bought++">เพิ่มไปยังรถเข็น</button>
<button class="btn-solid-primary" onclick="bought++">ซื้อสินค้า</button></div>
<script>
let bought = 0;
const groups = GROUPS, stock = STOCK, price = PRICE, chosen = groups.map(() => null);
const total = picks => Object.entries(stock).filter(([key]) =>
    picks.every((p, i) => p === null || key.split('|')[i] === p)).reduce((sum, [, n]) => sum + n, 0);
let show = () => {
    document.querySelector('#stock').textContent = 'มีสินค้าทั้งหมด ' + total(chosen).toLocaleString('en') + ' ชิ้น';
    document.querySelector('#price').textContent = '฿' + (price[chosen.join('|')] || 100).toLocaleString('en');
};
const draw = () => {
    document.querySelector('#groups').innerHTML = '';
    groups.forEach(([name, options], g) => {
        const box = document.createElement('section');
        box.innerHTML = '<h2>' + name + '</h2><div></div>';
        options.forEach(option => {
            const b = document.createElement('button');
            const off = total(chosen.map((p, i) => i === g ? option : p)) === 0;
            b.className = 'x ' + (chosen[g] === option ? 'selection-box-selected' : 'selection-box-unselected');
            b.setAttribute('aria-label', option);
            b.setAttribute('aria-disabled', String(off));
            b.textContent = option;
            b.onclick = () => { if (off) return; chosen[g] = chosen[g] === option ? null : option;
                                draw(); setTimeout(show, 300); };
            box.lastChild.append(b);
        });
        document.querySelector('#groups').append(box);
    });
};
draw(); show();
</script>"""


@pytest.fixture(scope="module")
def chrome():
    options = webdriver.ChromeOptions()
    options.add_argument("--headless=new")
    try:
        driver = webdriver.Chrome(options=options)
    except WebDriverException as error:
        pytest.skip(f"Chrome is not available: {error.msg}")
    yield driver
    driver.quit()


@pytest.fixture
def open_page(chrome, tmp_path):
    def load(groups, stock, price=None):
        path = tmp_path / "product.html"
        html = PAGE
        for key, value in (("GROUPS", groups), ("STOCK", stock), ("PRICE", price or {})):
            html = html.replace(key, json.dumps(value, ensure_ascii=False), 1)
        path.write_text(html, encoding="utf-8")
        chrome.get(path.as_uri())
        return chrome
    return load


def by_label(fields):
    return {option["label"]: (option["stock"], option["price"]) for option in fields["stock_by_option"]}


def test_every_combination_is_clicked_and_summed(open_page):
    driver = open_page(
        [["สี", ["ดำ", "ขาว"]], ["ความจุ", ["128GB", "256GB"]]],
        {"ดำ|128GB": 1163, "ดำ|256GB": 0, "ขาว|128GB": 0, "ขาว|256GB": 7},
        {"ดำ|128GB": 3099, "ขาว|256GB": 3599},
    )
    fields = variants.read_variant_stock(driver)
    assert by_label(fields) == {
        "สี: ดำ | ความจุ: 128GB": (1163, "฿3,099"), "สี: ดำ | ความจุ: 256GB": (0, ""),
        "สี: ขาว | ความจุ: 128GB": (0, ""), "สี: ขาว | ความจุ: 256GB": (7, "฿3,599"),
    }
    assert fields["stock_count"] == 1170
    assert variants.option_price_range(fields["stock_by_option"]) == "฿3,099 - ฿3,599"
    assert driver.execute_script("return bought") == 0


def test_preselected_option_is_not_toggled_off(open_page):
    driver = open_page([["สี", ["ดำ"]]], {"ดำ": 5})
    driver.execute_script("chosen[0] = 'ดำ'; draw(); show();")
    assert by_label(variants.read_variant_stock(driver)) == {"สี: ดำ": (5, "฿100")}


def test_product_without_options_keeps_the_page_stock(open_page):
    fields = variants.read_variant_stock(open_page([], {"": 12}))
    assert fields["stock_count"] == 12
    assert [option["stock"] for option in fields["stock_by_option"]] == [12]


def test_unread_option_leaves_the_total_blank(open_page):
    driver = open_page([["สี", ["ดำ", "ขาว"]]], {"ดำ": 5, "ขาว": 6})
    driver.execute_script("""const old = show; show = () => { old();
        if (chosen[0] === 'ขาว') document.querySelector('#stock').textContent = ''; };""")
    fields = variants.read_variant_stock(driver)
    assert fields.get("stock_count") is None
    assert by_label(fields)["สี: ดำ"][0] == 5 and by_label(fields)["สี: ขาว"][0] is None
    assert "1/2" in fields["stock_status"]


def test_too_many_combinations_leave_the_total_blank(open_page, monkeypatch):
    monkeypatch.setattr(variants, "MAX_OPTION_COMBINATIONS", 1)
    fields = variants.read_variant_stock(open_page([["สี", ["ดำ", "ขาว"]]], {"ดำ": 5, "ขาว": 6}))
    assert fields.get("stock_count") is None and len(fields["stock_by_option"]) == 1


def test_earlier_details_without_option_stock_are_read_again():
    known = read_row(1)
    del known["stock_by_option"]
    assert not reuse_details(listing_row(1), {("1", "1"): known})


@pytest.mark.parametrize("failures, status, visits", [(1, "Complete", 2), (5, "Link review: x", 2)])
def test_failed_page_is_retried_once(monkeypatch, failures, status, visits):
    calls = []

    def extract(driver, row):
        calls.append(1)
        if len(calls) <= failures:
            raise ProductPageIssue("Review", "x")
        row.update(name="ชื่อ", classification="Category Product", status="Complete")

    class Driver:
        def get(self, url):
            pass

    monkeypatch.setattr(product_detail, "extract_details", extract)
    monkeypatch.setattr(product_detail, "ensure_access", lambda *a: {"url": "https://shopee.co.th/product/1/1", "title": "", "text": ""})
    monkeypatch.setattr(product_detail, "sleep", lambda seconds: None)
    row = listing_row(1)
    product_detail.inspect_with_retry(Driver(), row)
    assert (row["status"], len(calls)) == (status, visits)


def test_stock_workbook_has_every_opened_rank_and_option(monkeypatch, tmp_path):
    monkeypatch.setattr(excel_export, "OUTPUT_DIR", tmp_path)
    good, failed = read_row(1), listing_row(2)
    good["declared_conditions"] = []  # Not confirmed new: the Top 50 file drops it, this one must not.
    good.update(stock_count=5, stock_by_option=[
        {"label": "สี: ดำ", "price": "฿9", "stock": 5, "status": "มีสินค้า"},
        {"label": "สี: ขาว", "price": "", "stock": 0, "status": "เลือกไม่ได้"}])
    failed["status"] = "Link review: เปิดหน้าไม่ได้"
    path = excel_export.save_stock_workbook([good, failed], "t")
    book = load_workbook(path)
    assert book.sheetnames == ["Top 50", "Stock ตามตัวเลือก"]
    main = list(book["Top 50"].values)
    assert len(main[0]) == 15 and [row[2] for row in main[1:]] == ["1", "2"]
    assert (main[1][10], main[2][10]) == (5, None)
    assert "เปิดหน้าไม่ได้" in main[2][14]
    options = list(book["Stock ตามตัวเลือก"].values)
    assert [row[4:] for row in options[1:3]] == [("สี: ดำ", "฿9", 5, "มีสินค้า"), ("สี: ขาว", None, 0, "เลือกไม่ได้")]
    assert "เปิดหน้าไม่ได้" in options[3][7]


def test_limit_opens_only_the_first_ranks(offline, tmp_path):  # noqa: F811
    collector.collect_category("11044959", "ความงาม", FakeDriver.current_url, "t", details=True, limit=3)
    assert [row["item_id"] for row in offline] == ["0", "1", "2"]
    assert (tmp_path / "t_stock.xlsx").exists()
