"""Скриншоты экранов сервиса для отчёта.

Запускается на хосте из каталога optimization:

    PLAYWRIGHT_BROWSERS_PATH=$PWD/.playwright-browsers \
      .venv/bin/python dz1/tools/screenshots.py --base http://localhost:30003
"""
from __future__ import annotations

import argparse
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "measurements"


def save(page, url: str, path: Path, wait: int = 450) -> None:
    page.goto(url, wait_until="load")
    page.wait_for_timeout(wait)
    page.screenshot(path=str(path), full_page=False)
    print(path.name, page.title())


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--base", default="http://localhost:30003")
    parser.add_argument("--service", type=int, default=15)
    args = parser.parse_args()
    OUT.mkdir(exist_ok=True)

    with sync_playwright() as pw:
        browser = pw.chromium.launch(headless=True)
        context = browser.new_context(
            viewport={"width": 1440, "height": 950},
            device_scale_factor=2,
            locale="ru-RU",
            timezone_id="Europe/Moscow",
        )
        page = context.new_page()

        save(page, args.base + "/login", OUT / "screen-login.png")

        page.fill("input[name=login]", "registrar")
        page.fill("input[name=password]", "portal")
        page.click("button[type=submit]")
        page.wait_for_load_state("load")

        # Первый переход после входа расходует flash-сообщение.
        page.goto(args.base + "/appointments", wait_until="load")
        page.wait_for_timeout(200)

        save(
            page,
            args.base + "/appointments?status=booked&page=1&size=20",
            OUT / "screen-list.png",
        )

        first = page.locator("table.ledger tbody tr td a.row-link").first
        href = first.get_attribute("href")
        save(page, args.base + href, OUT / "screen-card.png")

        save(
            page,
            args.base + f"/appointments/new?service_id={args.service}",
            OUT / "screen-form.png",
        )
        save(page, args.base + "/summary", OUT / "screen-summary.png")

        browser.close()


if __name__ == "__main__":
    main()
