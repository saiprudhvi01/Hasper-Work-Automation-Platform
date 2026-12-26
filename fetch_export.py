"""Log in to the fleet website and download the Live Fleet export.

Selectors are read from environment variables so they can be fixed without
changing code if the site layout changes. Fill them in after the first test run
(see README, step "Find the selectors").
"""
import os
import tempfile
from playwright.async_api import async_playwright

SITE_URL = os.environ.get("SITE_URL") or "https://gespl-hpleautos.com/"

SEL = {
    "email": os.environ.get("SEL_EMAIL") or 'input[type="email"], input[name="email"], input[name="username"]',
    "password": os.environ.get("SEL_PASSWORD") or 'input[type="password"]',
    "login_button": os.environ.get("SEL_LOGIN_BUTTON") or 'button[type="submit"], input[type="submit"]',
    "live_fleet": os.environ.get("SEL_LIVE_FLEET") or "text=Live Fleet",
    "export_button": os.environ.get("SEL_EXPORT") or "text=Export",
}


async def download_live_fleet():
    user = os.environ["SITE_USER"]
    password = os.environ["SITE_PASSWORD"]
    out_dir = tempfile.mkdtemp(prefix="fleet_")
    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
        )
        try:
            page = await browser.new_page(accept_downloads=True)
            page.set_default_timeout(60_000)
            await page.goto(SITE_URL, wait_until="domcontentloaded")
            await page.fill(SEL["email"], user)
            await page.fill(SEL["password"], password)
            await page.click(SEL["login_button"])
            await page.wait_for_load_state("networkidle")
            await page.click(SEL["live_fleet"])
            await page.wait_for_load_state("networkidle")
            async with page.expect_download() as dl_info:
                await page.click(SEL["export_button"])
            download = await dl_info.value
            path = os.path.join(out_dir, download.suggested_filename)
            await download.save_as(path)
        finally:
            await browser.close()
    return path
