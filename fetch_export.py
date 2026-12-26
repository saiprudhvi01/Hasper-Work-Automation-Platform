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
    "email": os.environ.get("SEL_EMAIL") or 'form input[autocomplete="username"]',
    "password": os.environ.get("SEL_PASSWORD") or 'form input[type="password"][autocomplete="current-password"]',
    "login_button": os.environ.get("SEL_LOGIN_BUTTON") or 'form button.signin__submit',
    "live_fleet": os.environ.get("SEL_LIVE_FLEET") or "text=Live Fleet",
    "export_button": os.environ.get("SEL_EXPORT") or "text=Export",
    "reports_menu": os.environ.get("SEL_REPORTS") or "",
    "daily_ops_report": os.environ.get("SEL_DAILY_OPS_REPORT") or "",
    "daily_ops_export": os.environ.get("SEL_DAILY_OPS_EXPORT") or "",
}


class ReportNotReadyError(RuntimeError):
    """Raised when the Daily Vehicle Operations report is not yet available."""


async def _describe_page_controls(page):
    """Collect visible headings and button/link labels for selector debugging."""
    try:
        info = await page.evaluate("""() => {
            const clean = s => (s || '').replace(/\\s+/g, ' ').trim();
            const headings = [...document.querySelectorAll('h1,h2,h3,h4')]
                .filter(el => el.offsetParent !== null)
                .map(el => clean(el.innerText))
                .filter(Boolean).slice(0, 12);
            const controls = [...document.querySelectorAll('button, a, [role="button"], [role="tab"]')]
                .filter(el => el.offsetParent !== null)
                .map(el => {
                    const txt = clean(el.innerText);
                    const aria = clean(el.getAttribute('aria-label'));
                    const title = clean(el.getAttribute('title'));
                    const tag = el.tagName.toLowerCase();
                    const dis = el.disabled ? ' [disabled]' : '';
                    const label = txt || aria || title;
                    return label ? `${tag}:${label.slice(0, 50)}${dis}` : null;
                })
                .filter(Boolean).slice(0, 35);
            return { url: location.href, headings, controls };
        }""")
        return f"URL: {info['url']}\nHeadings: {info['headings']}\nControls: {info['controls']}"
    except Exception as exc:
        return f"URL: {page.url} (could not inspect controls: {exc})"


async def _login(page, user, password):
    await page.goto(SITE_URL, wait_until="domcontentloaded")
    await page.fill(SEL["email"], user)
    await page.fill(SEL["password"], password)
    await page.click(SEL["login_button"])
    await page.wait_for_load_state("networkidle")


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
            await _login(page, user, password)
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


async def download_daily_operations_report():
    """Navigate to Reports and download Daily Vehicle Operations (Excel preferred, else PDF)."""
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
            page.set_default_timeout(30_000)
            await _login(page, user, password)
            if SEL["reports_menu"]:
                await page.locator(SEL["reports_menu"]).first.click()
            else:
                clicked_reports = False
                for loc in [
                    page.get_by_role("link", name="Reports", exact=True),
                    page.get_by_role("button", name="Reports", exact=True),
                    page.get_by_text("Reports", exact=True),
                    page.locator('a:has-text("Reports"), button:has-text("Reports")'),
                ]:
                    cand = loc.first
                    if await cand.count() > 0:
                        try:
                            if await cand.is_visible():
                                await cand.click()
                                clicked_reports = True
                                break
                        except Exception:
                            continue
                if not clicked_reports:
                    raise ReportNotReadyError("Could not find the 'Reports' menu item in the sidebar.")
            await page.wait_for_load_state("networkidle")
            await page.wait_for_timeout(1500)

            # Optional intermediate click to open the Daily Operations report section/tab
            if SEL["daily_ops_report"]:
                loc = page.locator(SEL["daily_ops_report"]).first
                if await loc.count() == 0:
                    raise ReportNotReadyError("Daily Vehicle Operations report section not found yet.")
                await loc.click()
                await page.wait_for_load_state("networkidle")
                await page.wait_for_timeout(1500)
            else:
                for candidate in [
                    'text=/Daily\\s*(Vehicle)?\\s*Operations/i',
                    'text=/Operations\\s*Report/i',
                ]:
                    loc = page.locator(candidate).first
                    if await loc.count() > 0:
                        try:
                            if await loc.is_visible():
                                await loc.click()
                                await page.wait_for_load_state("networkidle")
                                await page.wait_for_timeout(1500)
                                break
                        except Exception:
                            pass

            # Try explicit export selector first, else prefer Excel/XLSX/XLS/CSV, then PDF, then generic Download/Export
            export_candidates = [SEL["daily_ops_export"]] if SEL["daily_ops_export"] else [
                'button:has-text("Excel"), a:has-text("Excel"), button:has-text("XLSX"), a:has-text("XLSX"), button:has-text("XLS"), a:has-text("XLS")',
                'button:has-text("CSV"), a:has-text("CSV")',
                'button:has-text("PDF"), a:has-text("PDF")',
                'button:has-text("Download"), a:has-text("Download"), button:has-text("Export"), a:has-text("Export")',
            ]
            target_loc = None
            for sel in export_candidates:
                if not sel:
                    continue
                loc = page.locator(sel).first
                if await loc.count() > 0:
                    try:
                        if await loc.is_visible() and await loc.is_enabled():
                            target_loc = loc
                            break
                    except Exception:
                        continue

            if target_loc is None:
                diag = await _describe_page_controls(page)
                raise ReportNotReadyError(
                    f"Daily Vehicle Operations export button not available yet under Reports.\n{diag}"
                )

            try:
                async with page.expect_download(timeout=45_000) as dl_info:
                    await target_loc.click()
                download = await dl_info.value
                path = os.path.join(out_dir, download.suggested_filename)
                await download.save_as(path)
            except Exception as exc:
                raise ReportNotReadyError(f"Report download did not start yet: {exc}") from exc
        finally:
            await browser.close()
    return path
