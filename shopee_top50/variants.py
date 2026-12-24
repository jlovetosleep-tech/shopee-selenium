"""Stock per option: click each colour/capacity and read the stock the page then shows.

Only option buttons are ever clicked, never the cart, buy or quantity controls.
"""

import re

from itertools import product
from time import monotonic, sleep

from selenium.common.exceptions import (
    ElementClickInterceptedException,
    ElementNotInteractableException,
    StaleElementReferenceException,
)

from .config import MAX_OPTION_COMBINATIONS, OPTION_CLICK_WAIT, OPTION_READ_TIMEOUT
from .stock import read_stock


CLICK_ERRORS = (
    ElementClickInterceptedException, ElementNotInteractableException, StaleElementReferenceException,
)

FIND_OPTIONS_JS = r"""
    const clean = text => (text || '').replace(/\s+/g, ' ').trim();
    const visible = node => node.getClientRects().length > 0;
    const optionSelector = 'button[class*="selection-box"], button[class*="product-variation"], ' +
        '[role="button"][class*="product-variation"]';
    const isSelected = node => /selection-box-selected|product-variation--selected/.test(node.className) ||
        node.getAttribute('aria-pressed') === 'true' || node.getAttribute('aria-checked') === 'true';
    const isDisabled = node => node.disabled || node.getAttribute('aria-disabled') === 'true' ||
        /(selection-box|product-variation)-{1,2}disabled/.test(node.className);
    const groups = new Map();
    for (const node of document.querySelectorAll(optionSelector)) {
        if (!visible(node)) continue;
        let box = node.parentElement;
        for (let level = 0; level < 3 && box.tagName !== 'SECTION' && box.parentElement &&
             box.querySelectorAll(optionSelector).length < 2; level++) box = box.parentElement;
        if (!groups.has(box)) groups.set(box, []);
        groups.get(box).push(node);
    }
    const optionGroups = Array.from(groups.entries());
"""

READ_OPTIONS_JS = FIND_OPTIONS_JS + r"""
    const groupName = box => {
        const heading = box.closest('section')?.querySelector('h2, h3, label') || box.previousElementSibling;
        return clean(heading?.innerText).slice(0, 60);
    };
    // The current price is the largest price text near the quantity control.
    let price = '';
    let block = document.querySelector('.shopee-input-quantity, [data-testid="quantity-selector"], ' +
        'input[aria-label="Quantity"], input[aria-label="จำนวน"]');
    for (; block && block !== document.body && !price; block = block.parentElement) {
        let largest = 0;
        for (const node of block.querySelectorAll('div, span')) {
            const text = clean(node.innerText);
            if (!visible(node) || !/^฿\s*[\d,]+(\.\d+)?(\s*[-–]\s*฿?\s*[\d,]+(\.\d+)?)?$/.test(text)) continue;
            const style = getComputedStyle(node);
            if (style.textDecorationLine.includes('line-through') || node.closest('del, s')) continue;
            if (parseFloat(style.fontSize) > largest) {
                largest = parseFloat(style.fontSize);
                price = text.replace(/\s+/g, '');
            }
        }
    }
    return {price: price, groups: optionGroups.map(([box, nodes]) => ({
        name: groupName(box),
        options: nodes.map(node => ({
            label: clean(node.getAttribute('aria-label') || node.innerText),
            selected: isSelected(node), disabled: isDisabled(node),
        })),
    }))};
"""

GET_OPTION_JS = FIND_OPTIONS_JS + r"""
    const node = optionGroups[arguments[0]]?.[1][arguments[1]];
    if (node) node.scrollIntoView({block: 'center'});
    return node || null;
"""


def read_groups(driver):
    return driver.execute_script(READ_OPTIONS_JS)["groups"]


def selected_index(group):
    return next((i for i, option in enumerate(group["options"]) if option["selected"]), None)


def click_option(driver, group, option):
    """Click one option and wait until the page marks it as changed."""
    before = selected_index(read_groups(driver)[group])
    node = driver.execute_script(GET_OPTION_JS, group, option)
    if node is None:
        return False
    node.click()
    deadline = monotonic() + OPTION_READ_TIMEOUT
    while monotonic() < deadline:
        groups = read_groups(driver)
        if group < len(groups) and selected_index(groups[group]) != before:
            return True
        sleep(0.2)
    return False


def select_combination(driver, combination):
    """Return "selected", "disabled" or "failed" for one option per group."""
    groups = read_groups(driver)
    current = [selected_index(group) for group in groups]
    if len(current) != len(combination):
        return "failed"
    changed = next((i for i, target in enumerate(combination) if current[i] != target), None)
    if changed is None:
        return "selected"
    # A later choice can disable this one, so clear later choices that do not match.
    for index in range(changed + 1, len(combination)):
        if current[index] is not None and current[index] != combination[index]:
            if not click_option(driver, index, current[index]):
                return "failed"
    for index in range(changed, len(combination)):
        group = read_groups(driver)[index]
        if selected_index(group) == combination[index]:
            continue
        if group["options"][combination[index]]["disabled"]:
            return "disabled"
        if not click_option(driver, index, combination[index]):
            return "failed"
    final = [selected_index(group) for group in read_groups(driver)]
    return "selected" if final == list(combination) else "failed"


def read_settled(driver):
    """Read stock and price once two reads in a row agree."""
    sleep(OPTION_CLICK_WAIT)
    deadline = monotonic() + OPTION_READ_TIMEOUT
    previous = None
    while True:
        fields = read_stock(driver)
        current = (fields.get("stock_count"), fields.get("stock_status"),
                   driver.execute_script(READ_OPTIONS_JS)["price"])
        known = current[0] is not None or current[1] == "สินค้าหมด"
        if known and current == previous:
            return (0 if current[0] is None else current[0]), current[1], current[2]
        if monotonic() >= deadline:
            return None, "อ่านสต็อกไม่ได้", current[2]
        previous = current
        sleep(0.4)


def read_combination(driver, combination):
    try:
        state = select_combination(driver, combination)
        if state == "disabled":
            return 0, "เลือกไม่ได้", ""
        if state == "selected":
            return read_settled(driver)
    except CLICK_ERRORS:
        pass
    return None, "คลิกตัวเลือกไม่สำเร็จ", ""


def read_variant_stock(driver, check_access=lambda: None):
    """Return stock fields with one stock_by_option entry per combination.

    stock_count is the sum, and stays unset unless every combination was read.
    check_access runs before a failed combination is tried again (CAPTCHA, login).
    """
    groups = read_groups(driver)
    if not groups:
        fields = read_stock(driver)
        count = fields.get("stock_count")
        fields["stock_by_option"] = [{
            "label": "ไม่พบตัวเลือกบนหน้า", "price": driver.execute_script(READ_OPTIONS_JS)["price"],
            "stock": count, "status": fields["stock_status"],
        }]
        return fields

    combinations = list(product(*(range(len(group["options"])) for group in groups)))
    options = []
    for number, combination in enumerate(combinations[:MAX_OPTION_COMBINATIONS], 1):
        stock, status, price = read_combination(driver, combination)
        if stock is None:
            check_access()
            stock, status, price = read_combination(driver, combination)
        label = " | ".join(
            f"{group['name'] or f'ตัวเลือก {i}'}: {group['options'][index]['label']}"
            for i, (group, index) in enumerate(zip(groups, combination), 1)
        )
        options.append({"label": label, "price": price, "stock": stock, "status": status})
        print(f"[STOCK {number}/{len(combinations)}] {label} = {stock if stock is not None else status}", flush=True)

    fields = {"stock_by_option": options, "stock_method": "คลิกทุกตัวเลือก", "stock_scope": "ทุกตัวเลือก"}
    read_count = sum(option["stock"] is not None for option in options)
    if read_count == len(combinations):
        fields["stock_count"] = sum(option["stock"] for option in options)
        fields["stock_status"] = "มีสินค้า" if fields["stock_count"] else "สินค้าหมด"
    else:
        fields["stock_status"] = f"อ่านสต็อกได้ {read_count}/{len(combinations)} ตัวเลือก จึงไม่รวมยอด"
    return fields


def option_price_range(options):
    """Return "฿low - ฿high" when option prices differ, otherwise an empty string."""
    prices = [float(number.replace(",", ""))
              for option in options for number in re.findall(r"\d[\d,]*(?:\.\d+)?", option.get("price") or "")]
    if not prices or min(prices) == max(prices):
        return ""
    return " - ".join("฿" + f"{price:,.2f}".removesuffix(".00") for price in (min(prices), max(prices)))
