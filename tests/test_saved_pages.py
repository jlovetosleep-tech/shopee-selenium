"""Offline tests for pages saved by hand."""

import json
import os

import pytest

from shopee_top50 import excel_export, saved_pages

URL = "https://shopee.co.th/%E0%B8%84-cat.11044959?page={}&sortBy=sales"


def card(n, price="<span>฿</span><span>1,198</span>", sold="ขายได้ 10พัน+ ชิ้น/เดือน"):
    return (f'<li class="shopee-search-item-result__item"><a href="https://shopee.co.th/สินค้า-{n}-i.7.{n}?x=1">'
            f'<img src="./page_files/th-11134207-abc-xyz{n}_tn.webp"><div>{price}</div><div>4.9</div>'
            f"<div>{sold}</div></a></li>")


WIDGET = '<a href="https://shopee.co.th/ad-i.8.888">9. โฆษณา</a>'
SKELETON = '<li class="shopee-search-item-result__item"><div></div></li>'
REAL_CARD = """<li class="shopee-search-item-result__item"><a href="https://shopee.co.th/x-i.7.1">
<div class="line-clamp-2">ชื่อเต็ม 100% (ก)</div><span>฿</span><span>4</span>
<div class="line-through"><span>฿</span><span>500</span></div><div>-99%</div><div>ราคาพิเศษสำหรับลูกค้าใหม่</div>
<div><img alt="rating-star" src="./f/star.webp"><span>4.9</span></div></a></li>"""


def save(folder, name, cards, page=0, url=None):
    url = url or URL.format(page)
    path = folder / name
    path.write_text(f"<!DOCTYPE html>\n<!-- saved from url=({len(url):04}){url} -->\n<html><body>"
                    + "".join(cards) + "</body></html>", encoding="utf-8")
    return path


@pytest.fixture
def output(monkeypatch, tmp_path):
    out = tmp_path / "out"
    out.mkdir()
    monkeypatch.setattr(saved_pages, "OUTPUT_DIR", out)
    monkeypatch.setattr(excel_export, "OUTPUT_DIR", out)
    return out


def test_reads_card_fields(tmp_path):
    category, page, rows, unloaded = saved_pages.load_saved_page(save(tmp_path, "a.html", [card(1)]))
    row = rows[0]
    assert (category, page, len(rows), unloaded) == ("11044959", 1, 1, [])
    assert (row["name"], row["price"], row["sold_count"]) == ("สินค้า 1", "฿1,198", 10000)
    assert row["main_image_url"] == "https://down-th.img.susercontent.com/file/th-11134207-abc-xyz1"


def test_ambiguous_price_is_left_blank(tmp_path):
    _, _, rows, _ = saved_pages.load_saved_page(save(tmp_path, "a.html", [card(1, "<s>฿200</s><b>฿99</b>")]))
    assert rows[0]["price"] == "" and "฿99" in rows[0]["listing_text"]


@pytest.mark.parametrize("url", [
    "https://shopee.co.th/x-cat.11044959?page=0&sortBy=pop",
    "https://shopee.co.th/buyer/login",
    "https://example.com/x-cat.11044959?sortBy=sales",
])
def test_wrong_pages_are_rejected(tmp_path, url):
    with pytest.raises(ValueError):
        saved_pages.load_saved_page(save(tmp_path, "a.html", [card(1)], url=url))


def test_pages_are_ranked_in_order_and_newest_copy_wins(tmp_path, output):
    second = save(tmp_path, "a.html", [card(n) for n in range(100, 130)], page=1)
    old = save(tmp_path, "b.html", [card(999)], page=0)
    save(tmp_path, "c.html", [WIDGET] + [card(n, sold="") for n in range(30)], page=0)
    os.utime(old, (1, 1))
    assert saved_pages.import_saved_pages(tmp_path)
    rows = json.loads(next(output.glob("*.json")).read_text(encoding="utf-8"))
    top = [row["item_id"] for row in saved_pages.top_listing_rows(rows)]
    assert len(top) == 50 and top[0] == "0" and top[30] == "100" and "999" not in top
    assert second.exists() and len(list(output.glob("*.xlsx"))) == 2


def test_missing_first_page_is_reported(tmp_path, output):
    save(tmp_path, "a.html", [card(1)], page=1)
    assert not saved_pages.import_saved_pages(tmp_path)


def test_empty_folder(tmp_path):
    assert not saved_pages.import_saved_pages(tmp_path / "new")


def test_page_saved_without_its_url(tmp_path, output, capsys):
    """Chrome may store about:internet; the page itself still identifies the tab."""
    head = ('<link rel="canonical" href="https://shopee.co.th/x-cat.11044959">'
            '<button class="shopee-sort-by-options__option--selected">{}</button>'
            '<span class="shopee-mini-page-controller__current">2</span>')
    path = save(tmp_path, "a.html", [head.format("สินค้าขายดี"), REAL_CARD, SKELETON], url="about:internet")
    category, page, rows, unloaded = saved_pages.load_saved_page(path)
    row = rows[0]
    assert (category, page, unloaded) == ("11044959", 2, [2])
    assert (row["name"], row["price"], row["rating"]) == ("ชื่อเต็ม 100% (ก)", "฿4", "4.9")
    assert row["price_note"] == "ราคาพิเศษสำหรับลูกค้าใหม่; ราคาเต็ม ฿500"
    assert not saved_pages.import_saved_pages(tmp_path)
    assert "ยังไม่โหลด" in capsys.readouterr().out
    save(tmp_path, "a.html", [head.format("ยอดนิยม"), REAL_CARD], url="about:internet")
    with pytest.raises(ValueError):
        saved_pages.load_saved_page(path)
