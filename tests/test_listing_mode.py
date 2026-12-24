"""Offline tests: nothing here opens Chrome or contacts Shopee."""

import json
from datetime import datetime, timedelta

import pytest

from shopee_top50 import collector, excel_export, product_detail, stock
from shopee_top50.checkpoint import load_recent_details, reuse_details
from shopee_top50.config import output_name
from shopee_top50.rows import build_top_rows, create_row, group_products, merge_product_group
from shopee_top50.urls import name_from_url

SOURCE = "https://shopee.co.th/x-cat.11044959?page=0&sortBy=sales"


def listing_row(item_id, slug="สินค้า-ทดสอบ", sold=1000):
    row = create_row({
        "shop_id": "1", "item_id": str(item_id), "url": f"https://shopee.co.th/{slug}-i.1.{item_id}",
        "sold_count": sold, "sold_label": "ขายได้ 1พัน+ ชิ้น" if sold else "",
    }, SOURCE, 1)
    row.update(source_category="ความงาม", sort_mode="bestseller")
    return row


def top_ids(rows):
    unique = [merge_product_group(group)[1] for group in group_products(rows).values()]
    return [row["item_id"] for top in build_top_rows(rows, unique).values() for row in top]


def read_row(item_id, when=None):
    row = listing_row(item_id)
    row.update(name="ชื่อจริง", description="รายละเอียด", brand="B", category="C", price="฿9",
               price_source="Product Page", classification="Category Product", status="Complete",
               declared_conditions=["NewCondition"], rating="4.9",
               stock_by_option=[{"label": "", "price": "", "stock": 1, "status": "มีสินค้า"}])
    row["datetime"] = (when or datetime.now()).strftime("%Y-%m-%d %H:%M:%S")
    return row


def test_name_from_url():
    assert name_from_url("https://shopee.co.th/%E0%B8%84%E0%B8%A3%E0%B8%B5%E0%B8%A1-SPF50-i.1.2?x=1") == "ครีม SPF50"
    assert name_from_url("https://shopee.co.th/product/1/2") == ""


def test_listing_rows_rank_without_opening_products():
    # Cards with no sold label are ads/suggestions outside the bestseller grid.
    rows = [listing_row(1, sold=None), listing_row(2), listing_row(3, "มือสอง-กล้อง"), listing_row(4)]
    assert top_ids(rows) == ["2", "4"]


def test_top_is_capped_at_50():
    assert len(top_ids([listing_row(n) for n in range(60)])) == 50


def test_opened_product_still_needs_confirmed_new_condition():
    unknown = read_row(1)
    unknown["declared_conditions"] = []
    assert top_ids([unknown, read_row(2)]) == ["2"]


def test_reuse_details_only_when_recent(tmp_path):
    old = datetime.now() - timedelta(days=30)
    (tmp_path / "main_bestsellers_checkpoint_a.json").write_text(
        json.dumps([read_row(1), read_row(2, old), listing_row(3)]), encoding="utf-8")
    (tmp_path / "main_bestsellers_checkpoint_bad.json").write_text("{", encoding="utf-8")
    known = load_recent_details(tmp_path)
    assert set(known) == {("1", "1")}
    row = listing_row(1)
    row["price"], row["price_source"] = "฿5", "Listing Page"
    assert reuse_details(row, known)
    assert (row["name"], row["price"], row["rating"]) == ("ชื่อจริง", "฿5", "4.9")
    assert not reuse_details(listing_row(3), known)


def test_stock_is_read_without_touching_the_page():
    class Driver:
        def execute_script(self, script, *args):
            assert "click" not in script and "focus" not in script
            return {"labels": ["มีสินค้าทั้งหมด 12 ชิ้น"], "options": []}
    assert stock.read_stock(Driver())["stock_count"] == 12
    assert not hasattr(stock, "probe_stock_by_quantity")
    assert not hasattr(stock, "read_variant_stocks")


class FakeDriver:
    current_url = SOURCE.split("?")[0]

    def get(self, url):
        pass

    def quit(self):
        pass


@pytest.fixture
def offline(monkeypatch, tmp_path):
    def collect(driver, raw_rows, *args):
        rows = [listing_row(n) for n in range(60)]
        raw_rows.extend(rows)
        return {}, rows, True

    monkeypatch.setattr(collector, "OUTPUT_DIR", tmp_path)
    monkeypatch.setattr(excel_export, "OUTPUT_DIR", tmp_path)
    monkeypatch.setattr(collector, "open_collector_browser", FakeDriver)
    monkeypatch.setattr(collector, "ensure_access", lambda *a: {"url": FakeDriver.current_url, "active_page": "1"})
    monkeypatch.setattr(collector, "select_bestseller_sort", lambda *a: False)
    monkeypatch.setattr(collector, "collect_page_links", collect)
    monkeypatch.setattr(collector, "sleep", lambda seconds: None)
    visited = []
    monkeypatch.setattr(collector, "process_products",
                        lambda driver, rows, *a, **k: visited.extend(rows))
    return visited


def test_default_run_opens_no_product_page(offline):
    result = collector.collect_category("11044959", "ความงาม", FakeDriver.current_url, "t")
    assert result.finished and result.files_saved and result.top_count == 50
    assert offline == []


def test_details_run_opens_at_most_50_products(offline):
    collector.collect_category("11044959", "ความงาม", FakeDriver.current_url, "t", details=True)
    assert len(offline) == 50


def test_files_are_named_by_category_and_overwritten(offline, tmp_path):
    name = output_name("11044959", "ความงาม")
    for _ in range(2):
        collector.collect_category("11044959", "ความงาม", FakeDriver.current_url, name)
    assert sorted(path.name for path in tmp_path.iterdir()) == [
        "11044959_ความงาม.xlsx", "11044959_ความงาม_checkpoint.json", "11044959_ความงาม_raw.xlsx",
    ]


def test_details_reuse_survives_overwriting_the_checkpoint(offline, tmp_path):
    name = output_name("11044959", "ความงาม")
    (tmp_path / f"{name}_checkpoint.json").write_text(
        json.dumps([read_row(n) for n in range(50)]), encoding="utf-8")
    collector.collect_category("11044959", "ความงาม", FakeDriver.current_url, name, details=True)
    assert offline == []


def test_output_name_is_safe_for_windows():
    assert output_name("1", 'a/b:c*?"<>|') == "1_a_b_c_"
    assert output_name("11044957", "เครื่องเขียน หนังสือ และงานอดิเรก") == "11044957_เครื่องเขียน หนังสือ และงานอดิเรก"


def test_block_stops_the_run(offline, monkeypatch):
    def blocked(*args):
        raise collector.AccessBlocked("Access Blocked: x")
    monkeypatch.setattr(collector, "collect_page_links", blocked)
    result = collector.collect_category("11044959", "ความงาม", FakeDriver.current_url, "t")
    assert not result.finished and result.open_driver is not None
