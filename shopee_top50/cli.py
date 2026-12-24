"""Command-line options."""

import argparse

from .browser import prepare_chrome_profile
from .collector import run_collection
from .config import MAIN_CATEGORIES, TOP_PER_CATEGORY
from .recovery import recovery_menu
from .saved_pages import import_saved_pages
from .telegram_notify import setup_telegram


def run_cli():
    parser = argparse.ArgumentParser(description="Shopee Bestsellers Top 50 Collector — Manual Start")
    modes = parser.add_mutually_exclusive_group()
    modes.add_argument("--menu", action="store_true", help="Open the collection and recovery menu")
    modes.add_argument("--prepare-profile", action="store_true", help="Open the dedicated Chrome profile for sign-in")
    modes.add_argument("--setup-telegram", action="store_true", help="Pair a private Telegram chat on this Windows account")
    modes.add_argument("--setup-telegram-clipboard", action="store_true", help="Pair using a Bot Token copied to the Windows clipboard")
    modes.add_argument("--all", action="store_true", help="Collect every main category (the default)")
    modes.add_argument("--from-saved", nargs="?", const="", metavar="FOLDER",
                       help="Offline: build Excel from bestseller pages you saved by hand")
    category_choices = [entry[0] for entry in MAIN_CATEGORIES]
    modes.add_argument("--category-id", choices=category_choices,
                       help="Collect only this main category")
    parser.add_argument("--start-from", choices=category_choices, help="Skip the categories before this one")
    parser.add_argument("--details", action="store_true",
                        help="Also open the Top 50 product pages and click every option for stock "
                             "(default: listing page only)")
    parser.add_argument("--limit", type=int, choices=range(1, TOP_PER_CATEGORY + 1), metavar="N",
                        default=TOP_PER_CATEGORY, help="With --details: open only the first N products (trial run)")
    args = parser.parse_args()
    if args.start_from and args.category_id:
        parser.error("--start-from ใช้คู่กับ --category-id ไม่ได้")
    if args.category_id:
        selected = [args.category_id]
    else:
        first = category_choices.index(args.start_from) if args.start_from else 0
        selected = category_choices[first:]
    if args.setup_telegram or args.setup_telegram_clipboard:
        return setup_telegram(use_clipboard=args.setup_telegram_clipboard)
    if args.from_saved is not None:
        return 0 if import_saved_pages(args.from_saved) else 1
    if args.prepare_profile:
        return prepare_chrome_profile()
    if args.menu:
        recovery_menu()
        return 0

    try:
        success = run_collection(selected, details=args.details, limit=args.limit)
    except KeyboardInterrupt:
        print("\nยกเลิกการเก็บข้อมูล")
        return 130
    return 0 if success is None or success else 1
