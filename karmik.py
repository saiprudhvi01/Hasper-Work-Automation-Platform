"""Fetch daily check-ins from all Karmik regions and build Excel + PDF reports.

Report columns are intentionally limited to:
  - Employee Name
  - Check-in Time
with a concise summary showing total employees checked in (and region counts).

Credentials are read from environment variables (never hardcoded):
  KARMIK_URL      (optional, defaults to https://karmik.iverifi.io/attendance)
  KARMIK_USER     (required)
  KARMIK_PASSWORD (required)
"""
import datetime as dt
import os
import re
import tempfile
import urllib.parse
from zoneinfo import ZoneInfo

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from playwright.async_api import async_playwright
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from pdf_report import _NumberedCanvas

IST = ZoneInfo("Asia/Kolkata")
KARMIK_URL = os.environ.get("KARMIK_URL") or "https://karmik.iverifi.io/attendance"
TARGET_REGION = (os.environ.get("KARMIK_REGION") or "Guntur").strip()

# Guntur employees whose Karmik Position is blank ("-") but who are Supervisors.
# Match Shaik Yunus STRICTLY by Emp No (GTR_0001) so GTR_0021 (Driver) is never promoted.
GUNTUR_SUPERVISOR_CODES = {
    "gtr_0001",              # SHAIK YUNUS (NOT GTR_0021!)
    "gh_sac_gntr_####0156",  # SURESH SATTINAPALLI
    "gtr_0048",              # SHAIK IMRAN M
    "gtr_0034",              # NALLAPATI TIRUPATI NAIDU
    "gtr_0040",              # SHAIK SADIQ
}
GUNTUR_SUPERVISOR_NAMES = {
    "suresh sattinapalli",
    "shaik imran m",
    "nallapati tirupati naidu",
    "nallapati tirupathi naidu",
    "shaik sadiq",
    "shaiq sadiq",
}


def _apply_role_override(region_name, emp_code, emp_name, role_label):
    """Promote known blank-role Guntur supervisors to 'Supervisor'."""
    if str(region_name or "").strip().lower() != "guntur":
        return role_label
    if role_label != "-":
        return role_label
    code_norm = str(emp_code or "").strip().lower()
    name_norm = re.sub(r"\s+", " ", str(emp_name or "").strip().lower())
    if code_norm in GUNTUR_SUPERVISOR_CODES:
        return "Supervisor"
    if name_norm in GUNTUR_SUPERVISOR_NAMES:
        return "Supervisor"
    return role_label


def _role_sort_rank(role_label):
    key = str(role_label or "").strip().lower()
    if "supervisor" in key:
        return 0
    if "driver" in key:
        return 1
    return 2

# Styling matching existing Fleet Reports workbooks & PDFs
NAVY = "1F3A5F"
HDR_BLUE = "1F4E78"
SUB_BG = "E8EEF5"
SUMMARY_BG = "DDEBF7"
ZEBRA_BG = "F8FAFC"
BORDER_CLR = "CBD5E1"
GREEN_BG = "E7F8ED"
GREEN_FG = "166534"

# Soft, readable badge colors per region (bg, fg)
REGION_PALETTE = {
    "guntur": ("DBEAFE", "1E40AF"),      # soft blue
    "hidupur": ("FEF3C7", "92400E"),     # soft amber
    "hindupur": ("FEF3C7", "92400E"),    # soft amber (alias)
    "gudiwada": ("D1FAE5", "065F46"),    # soft emerald
    "vijayawada": ("EDE9FE", "5B21B6"),  # soft violet
    "office": ("CCFBF1", "115E59"),      # soft teal
    "delated": ("FFE4E6", "9F1239"),     # soft rose
}
_FALLBACK_REGION_COLORS = [
    ("E0F2FE", "075985"),
    ("FCE7F3", "9D174D"),
    ("FEF9C3", "854D0E"),
    ("DCFCE7", "166534"),
    ("F3E8FF", "6B21A8"),
    ("FFEDD5", "9A3412"),
]


def _region_colors(region_name):
    key = str(region_name or "").strip().lower()
    if key in REGION_PALETTE:
        return REGION_PALETTE[key]
    idx = sum(ord(ch) for ch in key) % len(_FALLBACK_REGION_COLORS)
    return _FALLBACK_REGION_COLORS[idx]


def _role_colors(role_str):
    """Colour badge for Role column (Supervisor, Driver, or other/blank)."""
    key = str(role_str or "").strip().lower()
    if "supervisor" in key:
        return ("EDE9FE", "5B21B6")  # soft purple
    if "driver" in key:
        return ("E0F2FE", "0369A1")  # soft sky blue
    if key in ("", "-"):
        return ("F1F5F9", "64748B")  # muted slate
    return ("FEF3C7", "92400E")      # soft amber for other roles


def _fmt_role(raw_role):
    s = str(raw_role or "").strip()
    if not s or s.lower() == "nan":
        return "-"
    return s.title()
def _time_colors(time_str):
    """Subtle check-in time tint: early/on-time green, morning blue, late rose."""
    sort_k = _time_sort_key(time_str)
    if sort_k[0] != 0:
        return ("FFFFFF", "0F172A")
    total_mins = sort_k[1] * 60 + sort_k[2]
    if total_mins < 6 * 60 + 30:       # before 06:30
        return ("ECFDF5", "065F46")
    if total_mins < 9 * 60:            # 06:30 - 08:59
        return ("F0F9FF", "075985")
    return ("FFF1F2", "9F1239")        # 09:00 onwards

THIN = Side(style="thin", color=BORDER_CLR)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _safe_filename(name):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", str(name or "region")).strip("_") or "region"


def _extract_date_from_filename(filename):
    m = re.search(r"(\d{4}-\d{2}-\d{2})", str(filename or ""))
    return m.group(1) if m else None


async def _describe_page(page):
    """Collect current URL, headings, and visible button/link text for debugging."""
    try:
        info = await page.evaluate("""() => {
            const clean = s => (s || '').replace(/\\s+/g, ' ').trim();
            const headings = [...document.querySelectorAll('h1,h2,h3,h4')]
                .filter(el => el.offsetParent !== null)
                .map(el => clean(el.innerText))
                .filter(Boolean).slice(0, 10);
            const controls = [...document.querySelectorAll('button, a, [role="button"]')]
                .filter(el => el.offsetParent !== null)
                .map(el => {
                    const label = clean(el.innerText) || clean(el.getAttribute('aria-label'));
                    return label ? `${el.tagName.toLowerCase()}:${label.slice(0, 45)}` : null;
                })
                .filter(Boolean).slice(0, 30);
            return { url: location.href, headings, controls };
        }""")
        return f"URL: {info['url']} | Headings: {info['headings']} | Controls: {info['controls']}"
    except Exception as exc:
        return f"URL: {page.url} (could not inspect page: {exc})"


def _col_opt(df_cols, *names):
    for n in names:
        for c in df_cols:
            if str(c).strip().lower() == n.lower():
                return c
    return None


def _time_sort_key(t):
    s = str(t or "").strip()
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*([AP]M))?$", s, re.I)
    if not m:
        return (1, 99, 99, 99, s)
    hh, mm_, ss = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
    ap = (m.group(4) or "").upper()
    if ap == "PM" and hh != 12:
        hh += 12
    elif ap == "AM" and hh == 12:
        hh = 0
    return (0, hh, mm_, ss, s)


async def download_all_checkins(out_dir=None):
    """Log in to Karmik, open Attendance -> Export Check-ins, and download every region.

    Returns: (files, report_date_iso, out_dir)
      where files is a list of (region_label, local_file_path).
    """
    karmik_url = (os.environ.get("KARMIK_URL") or KARMIK_URL).strip()
    user = (os.environ.get("KARMIK_USER") or "").strip()
    password = os.environ.get("KARMIK_PASSWORD") or ""
    if not user or not password:
        raise ValueError(
            "KARMIK_USER and KARMIK_PASSWORD environment variables must be set."
        )

    out_dir = out_dir or tempfile.mkdtemp(prefix="karmik_")
    os.makedirs(out_dir, exist_ok=True)
    files = []
    report_date_iso = None

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
        )
        try:
            ctx = await browser.new_context(
                accept_downloads=True,
                viewport={"width": 1440, "height": 900},
            )
            page = await ctx.new_page()
            page.set_default_timeout(45_000)

            await page.goto(karmik_url, wait_until="domcontentloaded")
            await page.wait_for_load_state("networkidle")
            await page.wait_for_timeout(800)

            # Fill login form if redirected to /login (or email/password inputs visible)
            email_loc = page.locator(
                '#email, input[type="email"], input[name*="email" i]'
            ).first
            pwd_loc = page.locator('#password, input[type="password"]').first
            if await email_loc.count() > 0 and await email_loc.is_visible():
                await email_loc.fill(user)
                await pwd_loc.fill(password)
                await page.locator(
                    'button[type="submit"], button:has-text("Sign in"), button:has-text("Log in")'
                ).first.click()
                # Explicitly wait for the SPA login redirect to leave /login (Render can be slow)
                try:
                    await page.wait_for_url(
                        lambda u: "/login" not in u.lower(), timeout=30_000
                    )
                except Exception:
                    diag = await _describe_page(page)
                    raise RuntimeError(
                        f"Karmik login did not redirect away from /login. "
                        f"Verify KARMIK_USER and KARMIK_PASSWORD. ({diag})"
                    )
                await page.wait_for_load_state("networkidle")
                await page.wait_for_timeout(1500)

            # Verify login succeeded
            if "/login" in page.url.lower():
                diag = await _describe_page(page)
                raise RuntimeError(
                    f"Karmik login failed. Verify KARMIK_USER and KARMIK_PASSWORD. ({diag})"
                )

            # Derive exact /attendance URL in case KARMIK_URL points to root or /login
            parsed = urllib.parse.urlsplit(karmik_url)
            attendance_url = f"{parsed.scheme}://{parsed.netloc}/attendance"

            # Navigate via left sidebar -> Attendance column (fallback to direct URL)
            att_nav = page.locator(
                'a[href="/attendance"], aside a:has-text("Attendance"), nav a:has-text("Attendance")'
            ).first
            if "/attendance" not in page.url.lower():
                try:
                    await att_nav.wait_for(state="visible", timeout=15_000)
                    await att_nav.click()
                    await page.wait_for_url(
                        lambda u: "/attendance" in u.lower(), timeout=15_000
                    )
                except Exception:
                    await page.goto(attendance_url, wait_until="domcontentloaded")
                await page.wait_for_load_state("networkidle")
                await page.wait_for_timeout(1500)

            # If still on /attendance? Wait for Export Check-ins; if missing, try one direct reload
            export_btn = page.locator('button:has-text("Export Check-ins")').first
            try:
                await export_btn.wait_for(state="visible", timeout=20_000)
            except Exception:
                if "/login" in page.url.lower():
                    diag = await _describe_page(page)
                    raise RuntimeError(f"Karmik redirected back to login before Attendance loaded. ({diag})")
                await page.goto(attendance_url, wait_until="domcontentloaded")
                await page.wait_for_load_state("networkidle")
                await page.wait_for_timeout(2000)
                try:
                    await export_btn.wait_for(state="visible", timeout=25_000)
                except Exception as exc:
                    diag = await _describe_page(page)
                    raise RuntimeError(
                        f"Could not find 'Export Check-ins' button on Karmik Attendance page. ({diag})"
                    ) from exc

            await export_btn.click()
            await page.wait_for_timeout(600)

            # Read all region options dynamically from the Export modal dropdown
            region_select = page.locator(
                'select:has(option:has-text("Choose a region"))'
            ).first
            await region_select.wait_for(state="visible", timeout=15_000)
            options = await region_select.evaluate(
                "el => [...el.options].map(o => ({v: o.value, t: (o.text || '').trim()}))"
            )
            regions = [o for o in options if o["v"]]
            if not regions:
                raise RuntimeError("No regions found in Karmik Export Check-ins dropdown.")

            target_reg = (os.environ.get("KARMIK_REGION") or TARGET_REGION).strip()
            if target_reg:
                matched = [o for o in regions if o["t"].strip().lower() == target_reg.lower()]
                if not matched:
                    avail = ", ".join(o["t"] for o in regions)
                    raise RuntimeError(
                        f"Region '{target_reg}' not found in Karmik dropdown. Available: {avail}"
                    )
                regions = matched

            for idx, reg in enumerate(regions):
                # Re-open modal if the previous download closed it
                if await region_select.count() == 0 or not await region_select.is_visible():
                    await export_btn.click()
                    await region_select.wait_for(state="visible", timeout=15_000)

                await region_select.select_option(reg["v"])
                await page.wait_for_timeout(250)

                dl_btn = page.locator('button:has-text("Download Excel")').first
                if not await dl_btn.is_enabled():
                    continue

                async with page.expect_download(timeout=30_000) as dl_info:
                    await dl_btn.click()
                download = await dl_info.value
                suggested = download.suggested_filename or f"{_safe_filename(reg['t'])}.csv"
                if not report_date_iso:
                    report_date_iso = _extract_date_from_filename(suggested)

                dest = os.path.join(
                    out_dir, f"{idx:02d}_{_safe_filename(reg['t'])}_{_safe_filename(suggested)}"
                )
                await download.save_as(dest)
                files.append((reg["t"], dest))
                await page.wait_for_timeout(300)
        finally:
            await browser.close()

    if not report_date_iso:
        report_date_iso = dt.datetime.now(IST).strftime("%Y-%m-%d")

    return files, report_date_iso, out_dir


def _read_table(path):
    if str(path).lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(path, dtype=str)
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig")


def load_checkins(files, only_region=None):
    """Combine downloaded region exports into clean check-in records.

    Defaults to Guntur region only (via `TARGET_REGION`), applies the Guntur
    supervisor role override for blank-role entries, and sorts:
      1. Supervisors (by check-in time, then name)
      2. Drivers (by check-in time, then name)
      3. Other / unspecified roles (by check-in time, then name)
    """
    filter_region = (TARGET_REGION if only_region is None else only_region).strip().lower()
    seen_keys = set()
    records = []
    region_counts = []

    for region_name, path in files:
        if filter_region and region_name.strip().lower() != filter_region:
            continue
        if not path or not os.path.exists(path):
            continue
        raw = _read_table(path)
        cols = list(raw.columns)
        name_col = _col_opt(cols, "Employee Name", "Emp Name", "Name")
        time_col = _col_opt(cols, "Check-in Time", "Check In Time", "Check-in", "Checkin Time")
        code_col = _col_opt(cols, "Employee Code", "Emp Code", "Emp No", "Code", "ID")
        role_col = _col_opt(cols, "Position", "Role", "Designation")
        if not name_col or not time_col:
            raise KeyError(
                f"Expected 'Employee Name' and 'Check-in Time' columns in {os.path.basename(path)}; found {cols}"
            )

        reg_count = 0
        for row in raw.itertuples(index=False):
            row_map = dict(zip(cols, row))
            emp_name = str(row_map.get(name_col) or "").strip()
            check_in = str(row_map.get(time_col) or "").strip()
            if emp_name.lower() == "nan":
                emp_name = ""
            if check_in.lower() == "nan":
                check_in = ""
            if not emp_name or not check_in:
                continue

            emp_code = str(row_map.get(code_col) or "").strip() if code_col else ""
            if emp_code.lower() == "nan":
                emp_code = ""
            emp_no = emp_code or "-"

            role_label = _fmt_role(row_map.get(role_col) if role_col else "")
            role_label = _apply_role_override(region_name, emp_code, emp_name, role_label)

            # Deduplicate exact duplicate exports while preserving distinct employees with the same name
            dedup_key = (region_name.lower(), emp_code.lower(), emp_name.lower(), check_in)
            if emp_code and dedup_key in seen_keys:
                continue
            seen_keys.add(dedup_key)

            records.append({
                "emp_no": emp_no,
                "name": emp_name,
                "role": role_label,
                "region": region_name,
                "time": check_in,
            })
            reg_count += 1

        region_counts.append({"region": region_name, "count": reg_count})

    # Supervisors first, then Drivers, then unspecified/other — each sorted by Check-in Time then Name
    records.sort(key=lambda r: (_role_sort_rank(r["role"]), _time_sort_key(r["time"]), r["name"].lower()))
    times_sorted = sorted((r["time"] for r in records if r["time"]), key=_time_sort_key)
    earliest = times_sorted[0] if times_sorted else "-"
    latest = times_sorted[-1] if times_sorted else "-"

    drivers = sum(1 for r in records if "driver" in r["role"].lower())
    supervisors = sum(1 for r in records if "supervisor" in r["role"].lower())
    other_roles = len(records) - drivers - supervisors

    return {
        "region_label": TARGET_REGION if filter_region else "All Regions",
        "total": len(records),
        "drivers": drivers,
        "supervisors": supervisors,
        "other_roles": other_roles,
        "regions": region_counts,
        "earliest": earliest,
        "latest": latest,
        "rows": records,
    }


def _active_region_summary(regions):
    active = [r for r in (regions or []) if r.get("count", 0) > 0]
    if not active:
        return "No check-ins recorded"
    return "  |  ".join(f"{r['region']}: {r['count']}" for r in active)


def build_karmik_excel(data, report_date_label, stamp, out_path):
    """Build a styled Excel workbook with Emp No, Employee Name, Role, Region, Check-in Time, and Summary."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Check-ins"
    ws.views.sheetView[0].showGridLines = True

    # Title banner (Row 1)
    region_title = data.get("region_label") or TARGET_REGION
    ws.merge_cells("A1:E1")
    t = ws["A1"]
    t.value = f"Karmik Daily Check-in Report — {region_title}"
    t.font = Font(name="Arial", size=14, bold=True, color="FFFFFF")
    t.fill = PatternFill("solid", start_color=NAVY, end_color=NAVY)
    t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    # Subtitle (Row 2)
    ws.merge_cells("A2:E2")
    sub = ws["A2"]
    sub.value = f"Date: {report_date_label}   |   Generated: {stamp} IST"
    sub.font = Font(name="Arial", size=9.5, italic=True, color="334155")
    sub.fill = PatternFill("solid", start_color=SUB_BG, end_color=SUB_BG)
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 19

    # Summary KPI row (Row 3)
    ws.merge_cells("A3:B3")
    ws["A3"].value = f"Total Employees Checked In:  {int(data['total'])}"
    ws["A3"].font = Font(name="Arial", size=11, bold=True, color=GREEN_FG)
    ws["A3"].fill = PatternFill("solid", start_color=GREEN_BG, end_color=GREEN_BG)
    ws["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws["A3"].border = BORDER
    ws["B3"].border = BORDER

    ws["C3"].value = f"Supervisors: {int(data.get('supervisors', 0))}"
    ws["C3"].font = Font(name="Arial", size=10, bold=True, color="5B21B6")
    ws["C3"].fill = PatternFill("solid", start_color="EDE9FE", end_color="EDE9FE")
    ws["C3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["C3"].border = BORDER

    ws["D3"].value = f"Drivers: {int(data.get('drivers', 0))}"
    ws["D3"].font = Font(name="Arial", size=10, bold=True, color="0369A1")
    ws["D3"].fill = PatternFill("solid", start_color="E0F2FE", end_color="E0F2FE")
    ws["D3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["D3"].border = BORDER

    ws["E3"].value = f"Other / Blank: {int(data.get('other_roles', 0))}"
    ws["E3"].font = Font(name="Arial", size=9.5, bold=True, color="475569")
    ws["E3"].fill = PatternFill("solid", start_color="F1F5F9", end_color="F1F5F9")
    ws["E3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["E3"].border = BORDER
    ws.row_dimensions[3].height = 24

    # Compact region breakdown summary (Row 4)
    ws.merge_cells("A4:E4")
    reg_cell = ws["A4"]
    reg_cell.value = (
        f"Regions: {_active_region_summary(data.get('regions'))}   "
        f"(Earliest: {data['earliest']}  |  Latest: {data['latest']})"
    )
    reg_cell.font = Font(name="Arial", size=9, color="334155")
    reg_cell.fill = PatternFill("solid", start_color=ZEBRA_BG, end_color=ZEBRA_BG)
    reg_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)
    for col_i in range(1, 6):
        ws.cell(4, col_i).border = BORDER
    ws.row_dimensions[4].height = 18

    # Colour legend row (Row 5)
    ws.merge_cells("A5:B5")
    ws["A5"].value = "Check-in Time Key:  Green = Before 06:30"
    ws["A5"].font = Font(name="Arial", size=8.5, bold=True, color="065F46")
    ws["A5"].fill = PatternFill("solid", start_color="ECFDF5", end_color="ECFDF5")
    ws["A5"].alignment = Alignment(horizontal="center", vertical="center")
    ws["A5"].border = BORDER
    ws["B5"].border = BORDER

    ws.merge_cells("C5:D5")
    ws["C5"].value = "Blue = 06:30 – 08:59"
    ws["C5"].font = Font(name="Arial", size=8.5, bold=True, color="075985")
    ws["C5"].fill = PatternFill("solid", start_color="F0F9FF", end_color="F0F9FF")
    ws["C5"].alignment = Alignment(horizontal="center", vertical="center")
    ws["C5"].border = BORDER
    ws["D5"].border = BORDER

    ws["E5"].value = "Red = 09:00+"
    ws["E5"].font = Font(name="Arial", size=8.5, bold=True, color="9F1239")
    ws["E5"].fill = PatternFill("solid", start_color="FFF1F2", end_color="FFF1F2")
    ws["E5"].alignment = Alignment(horizontal="center", vertical="center")
    ws["E5"].border = BORDER
    ws.row_dimensions[5].height = 17

    # Blank spacer (Row 6)
    ws.row_dimensions[6].height = 6

    # Table header (Row 7)
    hdr_row = 7
    headers = ["Emp No", "Employee Name", "Role", "Region", "Check-in Time"]
    hdr_fill = PatternFill("solid", start_color=HDR_BLUE, end_color=HDR_BLUE)
    hdr_font = Font(name="Arial", size=10.5, bold=True, color="FFFFFF")
    for col_idx, label in enumerate(headers, 1):
        c = ws.cell(hdr_row, col_idx, label)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = BORDER
        c.alignment = Alignment(
            horizontal="left" if col_idx == 2 else "center",
            vertical="center",
            indent=1 if col_idx == 2 else 0,
        )
    ws.row_dimensions[hdr_row].height = 22

    # Data rows
    body_font = Font(name="Arial", size=9.8, color="0F172A")
    code_font = Font(name="Arial", size=9.2, color="334155")
    zebra_fill = PatternFill("solid", start_color=ZEBRA_BG, end_color=ZEBRA_BG)
    white_fill = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")

    # Data rows grouped into sections: Supervisors -> Drivers -> Unspecified / Other
    start_row = hdr_row + 1
    rows = data.get("rows") or []
    groups = [
        ("SUPERVISORS", "EDE9FE", "5B21B6", [rec for rec in rows if _role_sort_rank(rec.get("role")) == 0]),
        ("DRIVERS", "E0F2FE", "0369A1", [rec for rec in rows if _role_sort_rank(rec.get("role")) == 1]),
        ("UNSPECIFIED / OTHER ROLE", "F1F5F9", "475569", [rec for rec in rows if _role_sort_rank(rec.get("role")) == 2]),
    ]

    cur_r = start_row
    for sec_title, sec_bg, sec_fg, sec_rows in groups:
        if not sec_rows:
            continue
        # Section banner row (merged A:E — col E stays None so COUNTA(E...) counts only employees!)
        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=5)
        sc = ws.cell(cur_r, 1, f"{sec_title}  ({len(sec_rows)})")
        sc.font = Font(name="Arial", size=9.8, bold=True, color=sec_fg)
        sc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for col_i in range(1, 6):
            cell = ws.cell(cur_r, col_i)
            cell.fill = PatternFill("solid", start_color=sec_bg, end_color=sec_bg)
            cell.border = BORDER
        ws.row_dimensions[cur_r].height = 20
        cur_r += 1

        for i, rec in enumerate(sec_rows):
            row_fill = zebra_fill if i % 2 == 1 else white_fill
            role_name = rec.get("role", "-")
            reg_name = rec.get("region", "-")
            role_bg, role_fg = _role_colors(role_name)
            reg_bg, reg_fg = _region_colors(reg_name)
            tm_bg, tm_fg = _time_colors(rec["time"])

            c1 = ws.cell(cur_r, 1, rec.get("emp_no", "-"))
            c2 = ws.cell(cur_r, 2, rec["name"])
            c3 = ws.cell(cur_r, 3, role_name)
            c4 = ws.cell(cur_r, 4, reg_name)
            c5 = ws.cell(cur_r, 5, rec["time"])

            c1.font = code_font
            c1.fill = row_fill
            c1.border = BORDER
            c1.alignment = Alignment(horizontal="center", vertical="center")

            c2.font = body_font
            c2.fill = row_fill
            c2.border = BORDER
            c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

            c3.font = Font(name="Arial", size=9.2, bold=True, color=role_fg)
            c3.fill = PatternFill("solid", start_color=role_bg, end_color=role_bg)
            c3.border = BORDER
            c3.alignment = Alignment(horizontal="center", vertical="center")

            c4.font = Font(name="Arial", size=9.5, bold=True, color=reg_fg)
            c4.fill = PatternFill("solid", start_color=reg_bg, end_color=reg_bg)
            c4.border = BORDER
            c4.alignment = Alignment(horizontal="center", vertical="center")

            c5.font = Font(name="Arial", size=9.5, bold=True, color=tm_fg)
            c5.fill = PatternFill("solid", start_color=tm_bg, end_color=tm_bg)
            c5.border = BORDER
            c5.alignment = Alignment(horizontal="center", vertical="center")

            ws.row_dimensions[cur_r].height = 19
            cur_r += 1

    # Total summary row at bottom
    end_data_row = max(start_row, cur_r - 1)
    tot_row = cur_r
    tot_fill = PatternFill("solid", start_color=SUMMARY_BG, end_color=SUMMARY_BG)
    tot_font = Font(name="Arial", size=10, bold=True, color=NAVY)
    ws.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=4)
    c_lbl = ws.cell(
        tot_row,
        1,
        f"Total Checked In  (Supervisors: {int(data.get('supervisors', 0))}  |  Drivers: {int(data.get('drivers', 0))}"
        + (f"  |  Unspecified: {int(data.get('other_roles', 0))}" if data.get("other_roles") else "")
        + ")",
    )
    c_val = ws.cell(
        tot_row,
        5,
        f"=COUNTA(E{start_row}:E{end_data_row})" if rows else 0,
    )
    for col_i in range(1, 6):
        c = ws.cell(tot_row, col_i)
        c.fill = tot_fill
        c.font = tot_font
        c.border = BORDER
    c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c_val.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[tot_row].height = 22

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 18
    ws.freeze_panes = f"A{start_row}"
    if rows:
        ws.auto_filter.ref = f"A{hdr_row}:E{end_data_row}"

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = f"1:{hdr_row}"

    wb.save(out_path)
    return out_path


def build_karmik_pdf(data, report_date_label, stamp, out_path):
    """Build a crisp, colour-coded landscape PDF with Emp No, Employee Name, Role, Region, Check-in Time."""
    doc = SimpleDocTemplate(
        out_path,
        pagesize=landscape(A4),
        leftMargin=12 * mm,
        rightMargin=12 * mm,
        topMargin=11 * mm,
        bottomMargin=14 * mm,
        title=f"Karmik Daily Check-in Report - {report_date_label}",
    )
    usable_w = doc.width

    st_title = ParagraphStyle(
        "KTitle", fontName="Helvetica-Bold", fontSize=15, leading=19, textColor=colors.white
    )
    st_sub = ParagraphStyle(
        "KSub", fontName="Helvetica", fontSize=8.5, leading=11, textColor=colors.HexColor("#CBD5E1")
    )
    st_kpi_lbl = ParagraphStyle(
        "KKpiLbl", fontName="Helvetica-Bold", fontSize=7, leading=8.8, textColor=colors.HexColor("#475569"), alignment=1
    )
    st_kpi_val = ParagraphStyle(
        "KKpiVal", fontName="Helvetica-Bold", fontSize=15, leading=18, textColor=colors.HexColor("#166534"), alignment=1
    )
    st_kpi_val_purp = ParagraphStyle(
        "KKpiValPurp", fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=colors.HexColor("#5B21B6"), alignment=1
    )
    st_kpi_val_sky = ParagraphStyle(
        "KKpiValSky", fontName="Helvetica-Bold", fontSize=13, leading=16, textColor=colors.HexColor("#0369A1"), alignment=1
    )
    st_kpi_val_blue = ParagraphStyle(
        "KKpiValBlue", fontName="Helvetica-Bold", fontSize=12.5, leading=15, textColor=colors.HexColor("#1E40AF"), alignment=1
    )
    st_kpi_val_amber = ParagraphStyle(
        "KKpiValAmber", fontName="Helvetica-Bold", fontSize=12, leading=15, textColor=colors.HexColor("#92400E"), alignment=1
    )
    st_kpi_val_teal = ParagraphStyle(
        "KKpiValTeal", fontName="Helvetica-Bold", fontSize=12, leading=15, textColor=colors.HexColor("#065F46"), alignment=1
    )
    st_reg = ParagraphStyle(
        "KReg", fontName="Helvetica", fontSize=8, leading=10.5, textColor=colors.HexColor("#334155")
    )
    st_key = ParagraphStyle(
        "KKey", fontName="Helvetica-Bold", fontSize=7.6, leading=9.5, alignment=1
    )
    st_hdr_l = ParagraphStyle(
        "KHdrL", fontName="Helvetica-Bold", fontSize=9.2, leading=11, textColor=colors.white, alignment=0
    )
    st_hdr_c = ParagraphStyle(
        "KHdrC", fontName="Helvetica-Bold", fontSize=9.2, leading=11, textColor=colors.white, alignment=1
    )
    st_code = ParagraphStyle(
        "KCode", fontName="Helvetica", fontSize=8, leading=10, textColor=colors.HexColor("#334155"), alignment=1
    )
    st_name = ParagraphStyle(
        "KName", fontName="Helvetica", fontSize=8.6, leading=10.6, textColor=colors.HexColor("#0F172A"), alignment=0
    )
    st_tot_l = ParagraphStyle(
        "KTotL", fontName="Helvetica-Bold", fontSize=9.2, leading=11, textColor=colors.HexColor("#1F3A5F"), alignment=0
    )
    st_tot_c = ParagraphStyle(
        "KTotC", fontName="Helvetica-Bold", fontSize=9.8, leading=11.5, textColor=colors.HexColor("#1F3A5F"), alignment=1
    )

    story = []

    # Hero banner
    region_title = data.get("region_label") or TARGET_REGION
    hero = Table(
        [
            [Paragraph(f"Karmik Daily Check-in Report — {region_title}", st_title)],
            [Paragraph(f"Date: {report_date_label}   |   Generated: {stamp} IST", st_sub)],
        ],
        colWidths=[usable_w],
    )
    hero.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(f"#{NAVY}")),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("RIGHTPADDING", (0, 0), (-1, -1), 12),
            ("TOPPADDING", (0, 0), (-1, 0), 9),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 2),
            ("TOPPADDING", (0, 1), (-1, 1), 0),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 9),
        ])
    )
    story.append(hero)
    story.append(Spacer(1, 3 * mm))

    # Colour-coded KPI Summary cards (6 cards across landscape width)
    active_regions = sum(1 for r in (data.get("regions") or []) if r.get("count", 0) > 0)
    kpi = Table(
        [
            [
                Paragraph("TOTAL CHECKED IN", st_kpi_lbl),
                Paragraph("SUPERVISORS", st_kpi_lbl),
                Paragraph("DRIVERS", st_kpi_lbl),
                Paragraph("ACTIVE REGIONS", st_kpi_lbl),
                Paragraph("EARLIEST CHECK-IN", st_kpi_lbl),
                Paragraph("LATEST CHECK-IN", st_kpi_lbl),
            ],
            [
                Paragraph(str(data["total"]), st_kpi_val),
                Paragraph(str(data.get("supervisors", 0)), st_kpi_val_purp),
                Paragraph(str(data.get("drivers", 0)), st_kpi_val_sky),
                Paragraph(str(active_regions), st_kpi_val_blue),
                Paragraph(str(data["earliest"]), st_kpi_val_teal),
                Paragraph(str(data["latest"]), st_kpi_val_amber),
            ],
        ],
        colWidths=[
            usable_w * 0.19, usable_w * 0.15, usable_w * 0.15,
            usable_w * 0.15, usable_w * 0.18, usable_w * 0.18,
        ],
    )
    kpi.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor(f"#{GREEN_BG}")),
            ("BACKGROUND", (1, 0), (1, -1), colors.HexColor("#EDE9FE")),
            ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#E0F2FE")),
            ("BACKGROUND", (3, 0), (3, -1), colors.HexColor("#DBEAFE")),
            ("BACKGROUND", (4, 0), (4, -1), colors.HexColor("#ECFDF5")),
            ("BACKGROUND", (5, 0), (5, -1), colors.HexColor("#FEF3C7")),
            ("BOX", (0, 0), (0, -1), 0.7, colors.HexColor("#86EFAC")),
            ("BOX", (1, 0), (1, -1), 0.7, colors.HexColor("#C4B5FD")),
            ("BOX", (2, 0), (2, -1), 0.7, colors.HexColor("#7DD3FC")),
            ("BOX", (3, 0), (3, -1), 0.7, colors.HexColor("#93C5FD")),
            ("BOX", (4, 0), (4, -1), 0.7, colors.HexColor("#6EE7B7")),
            ("BOX", (5, 0), (5, -1), 0.7, colors.HexColor("#FCD34D")),
            ("TOPPADDING", (0, 0), (-1, 0), 5.5),
            ("BOTTOMPADDING", (0, 0), (-1, 0), 1),
            ("TOPPADDING", (0, 1), (-1, 1), 1),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 5.5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ])
    )
    story.append(kpi)
    story.append(Spacer(1, 2 * mm))

    # Colour-coded region breakdown chips row
    active_regs = [r for r in (data.get("regions") or []) if r.get("count", 0) > 0]
    if active_regs:
        chip_cells = []
        chip_styles = [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, -1), 3.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]
        for ci, reg_item in enumerate(active_regs):
            r_bg, r_fg = _region_colors(reg_item["region"])
            r_safe = str(reg_item["region"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            st_chip = ParagraphStyle(
                f"KChip{ci}", fontName="Helvetica-Bold", fontSize=8, leading=10,
                textColor=colors.HexColor(f"#{r_fg}"), alignment=1,
            )
            chip_cells.append(Paragraph(f"{r_safe}: {reg_item['count']}", st_chip))
            chip_styles.append(("BACKGROUND", (ci, 0), (ci, 0), colors.HexColor(f"#{r_bg}")))
            chip_styles.append(("BOX", (ci, 0), (ci, 0), 0.5, colors.HexColor(f"#{r_fg}")))
        reg_tbl = Table([chip_cells], colWidths=[usable_w / len(chip_cells)] * len(chip_cells))
        reg_tbl.setStyle(TableStyle(chip_styles))
        story.append(reg_tbl)
        story.append(Spacer(1, 1.8 * mm))

    # Check-in time & role colour key bar
    other_cnt = int(data.get("other_roles", 0))
    other_lbl = f"Unspecified / Other Role: {other_cnt}" if other_cnt else "All Roles Specified"
    key_tbl = Table(
        [[
            Paragraph("<font color='#065F46'>Time: Before 06:30</font>", st_key),
            Paragraph("<font color='#075985'>Time: 06:30 – 08:59</font>", st_key),
            Paragraph("<font color='#9F1239'>Time: 09:00 onwards</font>", st_key),
            Paragraph(f"<font color='#475569'>{other_lbl}</font>", st_key),
        ]],
        colWidths=[usable_w * 0.24, usable_w * 0.24, usable_w * 0.24, usable_w * 0.28],
    )
    key_tbl.setStyle(
        TableStyle([
            ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#ECFDF5")),
            ("BACKGROUND", (1, 0), (1, 0), colors.HexColor("#F0F9FF")),
            ("BACKGROUND", (2, 0), (2, 0), colors.HexColor("#FFF1F2")),
            ("BACKGROUND", (3, 0), (3, 0), colors.HexColor("#F1F5F9")),
            ("BOX", (0, 0), (-1, -1), 0.4, colors.HexColor(f"#{BORDER_CLR}")),
            ("INNERGRID", (0, 0), (-1, -1), 0.4, colors.HexColor(f"#{BORDER_CLR}")),
            ("TOPPADDING", (0, 0), (-1, -1), 2.8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.8),
        ])
    )
    story.append(key_tbl)
    story.append(Spacer(1, 2.8 * mm))

    # Data table — Emp No | Employee Name | Role | Region | Check-in Time
    tbl_data = [[
        Paragraph("Emp No", st_hdr_c),
        Paragraph("Employee Name", st_hdr_l),
        Paragraph("Role", st_hdr_c),
        Paragraph("Region", st_hdr_c),
        Paragraph("Check-in Time", st_hdr_c),
    ]]
    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(f"#{HDR_BLUE}")),
        ("TOPPADDING", (0, 0), (-1, 0), 5.5),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 5.5),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 1), (-1, -1), 3.4),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 3.4),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor(f"#{BORDER_CLR}")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]

    role_styles = {}
    reg_styles = {}
    tm_styles = {}
    rows = data.get("rows") or []
    groups = [
        ("SUPERVISORS", "EDE9FE", "5B21B6", [rec for rec in rows if _role_sort_rank(rec.get("role")) == 0]),
        ("DRIVERS", "E0F2FE", "0369A1", [rec for rec in rows if _role_sort_rank(rec.get("role")) == 1]),
        ("UNSPECIFIED / OTHER ROLE", "F1F5F9", "475569", [rec for rec in rows if _role_sort_rank(rec.get("role")) == 2]),
    ]

    cur_idx = 1
    for sec_title, sec_bg, sec_fg, sec_rows in groups:
        if not sec_rows:
            continue
        st_sec = ParagraphStyle(
            f"KSec_{sec_fg}", fontName="Helvetica-Bold", fontSize=8.5, leading=10.5,
            textColor=colors.HexColor(f"#{sec_fg}"), alignment=0,
        )
        tbl_data.append([
            Paragraph(f"{sec_title}  ({len(sec_rows)})", st_sec),
            Paragraph("", st_sec),
            Paragraph("", st_sec),
            Paragraph("", st_sec),
            Paragraph("", st_sec),
        ])
        style_cmds.extend([
            ("SPAN", (0, cur_idx), (4, cur_idx)),
            ("BACKGROUND", (0, cur_idx), (4, cur_idx), colors.HexColor(f"#{sec_bg}")),
            ("TOPPADDING", (0, cur_idx), (4, cur_idx), 4.2),
            ("BOTTOMPADDING", (0, cur_idx), (4, cur_idx), 4.2),
        ])
        cur_idx += 1

        for local_i, rec in enumerate(sec_rows):
            emp_safe = str(rec.get("emp_no", "-")).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            name_safe = str(rec["name"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            role_raw = str(rec.get("role", "-"))
            role_safe = role_raw.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            reg_raw = str(rec.get("region", "-"))
            reg_safe = reg_raw.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            time_safe = str(rec["time"]).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

            role_bg, role_fg = _role_colors(role_raw)
            reg_bg, reg_fg = _region_colors(reg_raw)
            tm_bg, tm_fg = _time_colors(rec["time"])

            if role_fg not in role_styles:
                role_styles[role_fg] = ParagraphStyle(
                    f"KRole_{role_fg}", fontName="Helvetica-Bold", fontSize=7.8, leading=9.8,
                    textColor=colors.HexColor(f"#{role_fg}"), alignment=1,
                )
            if reg_fg not in reg_styles:
                reg_styles[reg_fg] = ParagraphStyle(
                    f"KReg_{reg_fg}", fontName="Helvetica-Bold", fontSize=8, leading=10,
                    textColor=colors.HexColor(f"#{reg_fg}"), alignment=1,
                )
            if tm_fg not in tm_styles:
                tm_styles[tm_fg] = ParagraphStyle(
                    f"KTm_{tm_fg}", fontName="Helvetica-Bold", fontSize=8.2, leading=10.2,
                    textColor=colors.HexColor(f"#{tm_fg}"), alignment=1,
                )

            tbl_data.append([
                Paragraph(emp_safe, st_code),
                Paragraph(name_safe, st_name),
                Paragraph(role_safe, role_styles[role_fg]),
                Paragraph(reg_safe, reg_styles[reg_fg]),
                Paragraph(time_safe, tm_styles[tm_fg]),
            ])
            if local_i % 2 == 1:
                style_cmds.append(("BACKGROUND", (0, cur_idx), (1, cur_idx), colors.HexColor(f"#{ZEBRA_BG}")))
            style_cmds.append(("BACKGROUND", (2, cur_idx), (2, cur_idx), colors.HexColor(f"#{role_bg}")))
            style_cmds.append(("BACKGROUND", (3, cur_idx), (3, cur_idx), colors.HexColor(f"#{reg_bg}")))
            style_cmds.append(("BACKGROUND", (4, cur_idx), (4, cur_idx), colors.HexColor(f"#{tm_bg}")))
            cur_idx += 1

    if not rows:
        tbl_data.append([
            Paragraph("-", st_code),
            Paragraph("No check-in records found for this date.", st_reg),
            Paragraph("-", st_code),
            Paragraph("-", st_code),
            Paragraph("-", st_code),
        ])

    tot_txt = (
        f"Total Checked In  (Supervisors: {int(data.get('supervisors', 0))}  |  "
        f"Drivers: {int(data.get('drivers', 0))}"
        + (f"  |  Unspecified: {int(data.get('other_roles', 0))}" if data.get("other_roles") else "")
        + ")"
    )
    tbl_data.append([
        Paragraph(tot_txt, st_tot_l),
        Paragraph("", st_tot_c),
        Paragraph("", st_tot_c),
        Paragraph("", st_tot_c),
        Paragraph(str(data["total"]), st_tot_c),
    ])
    last_r = len(tbl_data) - 1
    style_cmds.extend([
        ("SPAN", (0, last_r), (3, last_r)),
        ("BACKGROUND", (0, last_r), (-1, last_r), colors.HexColor(f"#{SUMMARY_BG}")),
        ("LINEABOVE", (0, last_r), (-1, last_r), 0.9, colors.HexColor(f"#{NAVY}")),
        ("TOPPADDING", (0, last_r), (-1, last_r), 5),
        ("BOTTOMPADDING", (0, last_r), (-1, last_r), 5),
    ])

    tbl = Table(
        tbl_data,
        colWidths=[
            usable_w * 0.21,  # Emp No
            usable_w * 0.36,  # Employee Name
            usable_w * 0.14,  # Role
            usable_w * 0.15,  # Region
            usable_w * 0.14,  # Check-in Time
        ],
        repeatRows=1,
    )
    tbl.setStyle(TableStyle(style_cmds))
    story.append(tbl)

    footer = f"Hasper Work Automation \u2013 Karmik Attendance   |   Generated {stamp} IST"
    doc.build(
        story,
        canvasmaker=lambda *args, **kwargs: _NumberedCanvas(*args, footer_text=footer, **kwargs),
    )
    return out_path


# ---------------------------------------------------------------------------
# Manual "Add Attendance" automation (single date or From -> To date range)
# ---------------------------------------------------------------------------

def _parse_iso_date(date_str, label="Date"):
    s = str(date_str or "").strip()
    try:
        return dt.date.fromisoformat(s)
    except ValueError as exc:
        raise ValueError(f"{label} must be in YYYY-MM-DD format (got '{s}').") from exc


def _validate_hhmm(time_str, label="Time"):
    s = str(time_str or "").strip()
    m = re.fullmatch(r"([01]\d|2[0-3]):([0-5]\d)", s)
    if not m:
        raise ValueError(f"{label} must be in 24-hour HH:MM format (got '{s}').")
    return s


def expand_date_range(from_date, to_date=None, max_days=31):
    """Expand an inclusive From -> To date range into sorted YYYY-MM-DD strings."""
    start = _parse_iso_date(from_date, "From date")
    end = _parse_iso_date(to_date, "To date") if str(to_date or "").strip() else start
    if end < start:
        raise ValueError(
            f"To date ({end.isoformat()}) cannot be earlier than From date ({start.isoformat()})."
        )
    span = (end - start).days + 1
    if span > max_days:
        raise ValueError(
            f"Date range spans {span} days; please submit at most {max_days} days at a time."
        )
    return [(start + dt.timedelta(days=i)).isoformat() for i in range(span)]


async def _login_and_open_attendance(page, karmik_url):
    """Log into Karmik using KARMIK_USER/KARMIK_PASSWORD and open /attendance."""
    user = (os.environ.get("KARMIK_USER") or "").strip()
    password = os.environ.get("KARMIK_PASSWORD") or ""
    if not user or not password:
        raise ValueError(
            "KARMIK_USER and KARMIK_PASSWORD environment variables must be set."
        )

    await page.goto(karmik_url, wait_until="domcontentloaded")
    await page.wait_for_load_state("networkidle")
    await page.wait_for_timeout(800)

    email_loc = page.locator(
        '#email, input[type="email"], input[name*="email" i]'
    ).first
    pwd_loc = page.locator('#password, input[type="password"]').first
    if await email_loc.count() > 0 and await email_loc.is_visible():
        await email_loc.fill(user)
        await pwd_loc.fill(password)
        await page.locator(
            'button[type="submit"], button:has-text("Sign in"), button:has-text("Log in")'
        ).first.click()
        try:
            await page.wait_for_url(
                lambda u: "/login" not in u.lower(), timeout=30_000
            )
        except Exception:
            diag = await _describe_page(page)
            raise RuntimeError(
                f"Karmik login did not redirect away from /login. "
                f"Verify KARMIK_USER and KARMIK_PASSWORD. ({diag})"
            )
        await page.wait_for_load_state("networkidle")
        await page.wait_for_timeout(1200)

    if "/login" in page.url.lower():
        diag = await _describe_page(page)
        raise RuntimeError(
            f"Karmik login failed. Verify KARMIK_USER and KARMIK_PASSWORD. ({diag})"
        )

    parsed = urllib.parse.urlsplit(karmik_url)
    attendance_url = f"{parsed.scheme}://{parsed.netloc}/attendance"
    att_nav = page.locator(
        'a[href="/attendance"], aside a:has-text("Attendance"), nav a:has-text("Attendance")'
    ).first
    if "/attendance" not in page.url.lower():
        try:
            await att_nav.wait_for(state="visible", timeout=15_000)
            await att_nav.click()
            await page.wait_for_url(
                lambda u: "/attendance" in u.lower(), timeout=15_000
            )
        except Exception:
            await page.goto(attendance_url, wait_until="domcontentloaded")
        await page.wait_for_load_state("networkidle")
        await page.wait_for_timeout(1200)

    add_btn = page.locator('button:has-text("Add Attendance")').first
    try:
        await add_btn.wait_for(state="visible", timeout=20_000)
    except Exception:
        if "/login" in page.url.lower():
            diag = await _describe_page(page)
            raise RuntimeError(
                f"Karmik redirected back to login before Attendance loaded. ({diag})"
            )
        await page.goto(attendance_url, wait_until="domcontentloaded")
        await page.wait_for_load_state("networkidle")
        await page.wait_for_timeout(1500)
        try:
            await add_btn.wait_for(state="visible", timeout=25_000)
        except Exception as exc:
            diag = await _describe_page(page)
            raise RuntimeError(
                f"Could not find 'Add Attendance' button on Karmik Attendance page. ({diag})"
            ) from exc
    return add_btn


async def _open_add_attendance_modal(page, add_btn):
    """Open the Add Attendance modal and return its locator."""
    await add_btn.click()
    modal = page.locator('div.max-w-md:has(h2:has-text("Add Attendance"))').first
    await modal.wait_for(state="visible", timeout=12_000)
    await page.wait_for_timeout(300)
    return modal


async def _search_employee_dropdown(modal, page, query):
    """Open the Employee dropdown inside the Add Attendance modal and search."""
    q = str(query or "").strip()
    if not q:
        raise ValueError("Employee search query is required.")

    dd_wrap = modal.locator("div.relative").first
    trigger = dd_wrap.locator('button[type="button"]').first
    await trigger.wait_for(state="visible", timeout=10_000)
    await trigger.click()

    search_inp = dd_wrap.locator('input[placeholder*="Search by name" i]').first
    await search_inp.wait_for(state="visible", timeout=10_000)
    await search_inp.fill(q)

    search_btn = dd_wrap.locator('button[type="button"]:has-text("Search")').first
    await search_btn.click()

    # Wait for network search request and DOM results to render
    try:
        await page.wait_for_load_state("networkidle", timeout=12_000)
    except Exception:
        pass
    await page.wait_for_timeout(1000)

    # Extract employee result buttons inside the scrollable list container
    items = await dd_wrap.evaluate("""(el) => {
        const clean = s => (s || '').replace(/\\s+/g, ' ').trim();
        const popover = el.querySelector('div.absolute');
        if (!popover) return [];
        const buttons = [...popover.querySelectorAll('button[type="button"]')];
        const out = [];
        buttons.forEach((btn, idx) => {
            const label = clean(btn.innerText);
            if (!label || label.toLowerCase() === 'search') return;
            const nameEl = btn.querySelector('.font-medium');
            const codeEl = btn.querySelector('.text-xs.truncate, .min-w-0 > div:nth-child(2)');
            const name = nameEl ? clean(nameEl.innerText) : label;
            const emp_code = codeEl ? clean(codeEl.innerText) : '';
            out.push({ idx, name, emp_code, raw: label });
        });
        return out;
    }""")
    return dd_wrap, items


async def search_karmik_employees(query):
    """Search employees via Karmik's Add Attendance dropdown (read-only)."""
    q = str(query or "").strip()
    if len(q) < 2:
        raise ValueError("Enter at least 2 characters to search (name, Aadhaar, mobile, or PAN).")
    karmik_url = (os.environ.get("KARMIK_URL") or KARMIK_URL).strip()

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
        )
        try:
            ctx = await browser.new_context(viewport={"width": 1440, "height": 900})
            page = await ctx.new_page()
            page.set_default_timeout(45_000)

            add_btn = await _login_and_open_attendance(page, karmik_url)
            modal = await _open_add_attendance_modal(page, add_btn)
            _, items = await _search_employee_dropdown(modal, page, q)
            return [{"name": it["name"], "emp_code": it["emp_code"]} for it in items]
        finally:
            await browser.close()


def _pick_matching_employee(items, query, emp_code=None):
    """Select an unambiguous employee match from dropdown search results."""
    if not items:
        raise ValueError(f"No employee found matching '{query}'.")

    target_code = str(emp_code or "").strip().lower()
    if target_code:
        exact_code = [
            it for it in items if str(it.get("emp_code") or "").strip().lower() == target_code
        ]
        if len(exact_code) == 1:
            return exact_code[0]
        if not exact_code:
            avail = ", ".join(
                f"{it['name']} ({it['emp_code']})" if it.get("emp_code") else it["name"]
                for it in items
            )
            raise ValueError(
                f"Employee code '{emp_code}' not found in search results for '{query}'. Found: {avail}"
            )
        return exact_code[0]

    if len(items) == 1:
        return items[0]

    q_norm = re.sub(r"\s+", " ", str(query or "").strip().lower())
    exact_name = [
        it for it in items
        if re.sub(r"\s+", " ", str(it.get("name") or "").strip().lower()) == q_norm
    ]
    if len(exact_name) == 1:
        return exact_name[0]

    choices = ", ".join(
        f"{it['name']} ({it['emp_code']})" if it.get("emp_code") else it["name"]
        for it in items[:10]
    )
    raise ValueError(
        f"Multiple employees matched '{query}'. Please search & select the exact employee: {choices}"
    )


def _hhmm_from_window(raw):
    """Extract 'HH:MM' from Karmik window values like '11:30:00' or '11:30'."""
    m = re.match(r"^(\d{2}:\d{2})", str(raw or "").strip())
    return m.group(1) if m else None


def _clamp_time_to_window(target_hhmm, win_start, win_end):
    """Keep target_hhmm inside [win_start, win_end]; adjust to nearest boundary if outside."""
    if win_start and target_hhmm < win_start:
        return win_start
    if win_end and target_hhmm > win_end:
        return win_end
    return target_hhmm


async def _fill_add_attendance_modal(
    modal, page, query, date_str, check_in_time, check_out_time, reason, emp_code=None
):
    """Fill the Add Attendance modal for one date and return the chosen employee dict.

    Automatically reads Karmik's `employee-window` API response so check-in and
    check-out times always satisfy the employee's project window.
    """
    dd_wrap, items = await _search_employee_dropdown(modal, page, query)
    chosen = _pick_matching_employee(items, query, emp_code=emp_code)

    # Capture project allowed window triggered when selecting the employee
    win_data = None
    popover_btns = dd_wrap.locator('div.absolute button[type="button"]')
    try:
        async with page.expect_response(
            lambda r: "employee-window" in r.url.lower() and r.status == 200,
            timeout=6_000,
        ) as win_info:
            await popover_btns.nth(chosen["idx"]).click()
        win_data = await (await win_info.value).json()
    except Exception:
        await page.wait_for_timeout(400)

    # Automatically adjust times into the employee's project window when known
    ci_final = check_in_time
    co_final = check_out_time
    if isinstance(win_data, dict):
        w = win_data.get("window") or {}
        ci_start = _hhmm_from_window(w.get("checkinStart"))
        ci_end = _hhmm_from_window(w.get("checkinEnd"))
        co_start = _hhmm_from_window(w.get("checkoutStart"))
        co_end = _hhmm_from_window(w.get("checkoutEnd"))
        ci_final = _clamp_time_to_window(ci_final, ci_start, ci_end)
        co_final = _clamp_time_to_window(co_final, co_start, co_end)

    # Check-in Date and Check-out Date MUST be the same date
    date_inputs = modal.locator('input[type="date"]')
    if await date_inputs.count() < 2:
        raise RuntimeError("Could not find both Check-in Date and Check-out Date fields in modal.")
    await date_inputs.nth(0).fill(date_str)
    await date_inputs.nth(1).fill(date_str)

    # Check-in Time and Check-out Time (auto-adjusted to project window)
    time_inputs = modal.locator('input[type="time"]')
    if await time_inputs.count() < 2:
        raise RuntimeError("Could not find both Check-in Time and Check-out Time fields in modal.")
    await time_inputs.nth(0).fill(ci_final)
    await time_inputs.nth(1).fill(co_final)

    # Reason (same reason applied to every date in the range)
    reason_box = modal.locator("textarea").first
    await reason_box.fill(reason)
    await page.wait_for_timeout(200)
    return {
        "name": chosen["name"],
        "emp_code": chosen["emp_code"],
        "check_in_time": ci_final,
        "check_out_time": co_final,
    }


def normalize_attendance_entries(entries, max_entries=31):
    """Validate per-row [{date, reason}] entries and return cleaned list."""
    if not isinstance(entries, list) or not entries:
        raise ValueError("Please add at least one Date + Reason entry.")
    if len(entries) > max_entries:
        raise ValueError(f"Please submit at most {max_entries} entries at a time.")
    cleaned = []
    seen = set()
    for i, item in enumerate(entries, 1):
        if not isinstance(item, dict):
            raise ValueError(f"Entry #{i} is invalid.")
        d = _parse_iso_date(item.get("date"), f"Entry #{i} date").isoformat()
        r = str(item.get("reason") or "").strip()
        if not r:
            raise ValueError(f"Reason is required for date {d}.")
        if d in seen:
            raise ValueError(f"Duplicate date '{d}' in the same submission.")
        seen.add(d)
        cleaned.append({"date": d, "reason": r})
    return cleaned


async def add_karmik_attendance(
    query,
    from_date=None,
    to_date=None,
    check_in_time="06:00",
    check_out_time="11:30",
    reason="",
    emp_code=None,
    dry_run=False,
    entries=None,
):
    """Add manual attendance in Karmik for either:
      - `entries`: list of {"date": "YYYY-MM-DD", "reason": "..."} (per-date reasons), OR
      - `from_date` / `to_date` / `reason`: inclusive date range with a shared reason.

    For every entry:
      - Check-in Date == Check-out Date == entry date
      - Check-in Time & Check-out Time auto-adjusted to employee's project window
        (default 06:00 check-in, 11:30 check-out for GUNTUR #601)
    """
    q = str(query or "").strip()
    if not q:
        raise ValueError("Employee name, Aadhaar, mobile, or PAN is required.")
    ci_time = _validate_hhmm(check_in_time, "Check-in time")
    co_time = _validate_hhmm(check_out_time, "Check-out time")
    if co_time <= ci_time:
        raise ValueError(
            f"Check-out time ({co_time}) must be later than Check-in time ({ci_time})."
        )
    if entries is not None:
        items = normalize_attendance_entries(entries)
    else:
        dates = expand_date_range(from_date, to_date)
        reason_clean = str(reason or "").strip()
        if not reason_clean:
            raise ValueError("Reason is required.")
        items = [{"date": d, "reason": reason_clean} for d in dates]

    karmik_url = (os.environ.get("KARMIK_URL") or KARMIK_URL).strip()
    chosen_emp = None
    actual_ci = ci_time
    actual_co = co_time
    results = []

    async with async_playwright() as p:
        browser = await p.chromium.launch(
            headless=True,
            args=["--no-sandbox", "--disable-dev-shm-usage", "--disable-gpu"],
        )
        try:
            ctx = await browser.new_context(viewport={"width": 1440, "height": 900})
            page = await ctx.new_page()
            page.set_default_timeout(45_000)

            add_btn = await _login_and_open_attendance(page, karmik_url)

            for idx, entry in enumerate(items):
                date_str = entry["date"]
                entry_reason = entry["reason"]
                modal = await _open_add_attendance_modal(page, add_btn)
                try:
                    emp = await _fill_add_attendance_modal(
                        modal,
                        page,
                        query=q,
                        date_str=date_str,
                        check_in_time=ci_time,
                        check_out_time=co_time,
                        reason=entry_reason,
                        emp_code=emp_code or (chosen_emp["emp_code"] if chosen_emp else None),
                    )
                    chosen_emp = chosen_emp or {"name": emp["name"], "emp_code": emp["emp_code"]}
                    ci_used = emp.get("check_in_time") or ci_time
                    co_used = emp.get("check_out_time") or co_time
                    actual_ci = ci_used
                    actual_co = co_used
                except Exception as exc:
                    # Close modal cleanly before failing or moving on
                    cancel_btn = modal.locator('button:has-text("Cancel")').first
                    if await cancel_btn.count() > 0 and await cancel_btn.is_visible():
                        await cancel_btn.click()
                    if idx == 0:
                        raise
                    results.append({"date": date_str, "reason": entry_reason, "status": "error", "message": str(exc)})
                    continue

                save_btn = modal.locator('button[type="submit"]:has-text("Save Attendance")').first
                if not await save_btn.is_enabled():
                    cancel_btn = modal.locator('button:has-text("Cancel")').first
                    if await cancel_btn.count() > 0 and await cancel_btn.is_visible():
                        await cancel_btn.click()
                    results.append({
                        "date": date_str,
                        "reason": entry_reason,
                        "status": "error",
                        "message": "Save Attendance button remained disabled after filling all fields.",
                    })
                    continue

                if dry_run:
                    vals = await modal.evaluate("""(el) => ({
                        dates: [...el.querySelectorAll('input[type="date"]')].map(i => i.value),
                        times: [...el.querySelectorAll('input[type="time"]')].map(i => i.value),
                        reason: (el.querySelector('textarea') || {}).value || '',
                    })""")
                    cancel_btn = modal.locator('button:has-text("Cancel")').first
                    if await cancel_btn.count() > 0 and await cancel_btn.is_visible():
                        await cancel_btn.click()
                    await modal.wait_for(state="hidden", timeout=5_000)
                    results.append({
                        "date": date_str,
                        "reason": entry_reason,
                        "status": "dry_run",
                        "message": f"Verified form: dates={vals['dates']}, times={vals['times']}, reason='{vals['reason']}'",
                    })
                    continue

                # Listen for the POST /dashboard/attendance API response so we report exact Karmik errors immediately
                save_resp = None
                try:
                    async with page.expect_response(
                        lambda r: r.request.method == "POST" and "/dashboard/attendance" in r.url.lower(),
                        timeout=15_000,
                    ) as resp_info:
                        await save_btn.click()
                    save_resp = await resp_info.value
                except Exception:
                    pass

                if save_resp is not None and 200 <= save_resp.status < 300:
                    try:
                        await modal.wait_for(state="hidden", timeout=10_000)
                    except Exception:
                        pass
                    await page.wait_for_timeout(300)
                    results.append({
                        "date": date_str,
                        "reason": entry_reason,
                        "status": "ok",
                        "message": f"Saved {date_str} ({ci_used}\u2013{co_used}).",
                    })
                    continue

                if save_resp is not None and save_resp.status >= 400:
                    api_msg = ""
                    try:
                        payload = await save_resp.json()
                        if isinstance(payload, dict):
                            api_msg = str(payload.get("message") or payload.get("error") or "").strip()
                    except Exception:
                        try:
                            api_msg = (await save_resp.text()).strip()[:300]
                        except Exception:
                            api_msg = ""
                    err_msg = api_msg or f"Karmik rejected request (HTTP {save_resp.status})."
                    cancel_btn = modal.locator('button:has-text("Cancel")').first
                    if await cancel_btn.count() > 0 and await cancel_btn.is_visible():
                        await cancel_btn.click()
                        try:
                            await modal.wait_for(state="hidden", timeout=5_000)
                        except Exception:
                            pass
                    results.append({
                        "date": date_str,
                        "reason": entry_reason,
                        "status": "error",
                        "message": err_msg,
                    })
                    # Stop early on project time-window validation errors (every remaining date would hit the same error)
                    if "outside the project window" in err_msg.lower():
                        for rem in items[idx + 1:]:
                            results.append({
                                "date": rem["date"],
                                "reason": rem["reason"],
                                "status": "skipped",
                                "message": "Skipped due to project time-window validation error above.",
                            })
                        break
                    continue

                try:
                    await modal.wait_for(state="hidden", timeout=10_000)
                    await page.wait_for_timeout(300)
                    results.append({
                        "date": date_str,
                        "reason": entry_reason,
                        "status": "ok",
                        "message": f"Saved {date_str} ({ci_used}\u2013{co_used}).",
                    })
                except Exception:
                    err_txt = await modal.evaluate("""(el) => {
                        const clean = s => (s || '').replace(/\\s+/g, ' ').trim();
                        const msgs = [...el.querySelectorAll('[role="alert"], form > div[style*="border"]')]
                            .map(n => clean(n.innerText))
                            .filter(t => t && !/^GUNTUR|^Employee/i.test(t));
                        if (msgs.length) return msgs[msgs.length - 1];
                        const ps = [...el.querySelectorAll('p')]
                            .map(n => clean(n.innerText))
                            .filter(t => t && !/^(manual entry|allowed:)/i.test(t));
                        return ps[ps.length - 1] || '';
                    }""")
                    cancel_btn = modal.locator('button:has-text("Cancel")').first
                    if await cancel_btn.count() > 0 and await cancel_btn.is_visible():
                        await cancel_btn.click()
                        try:
                            await modal.wait_for(state="hidden", timeout=5_000)
                        except Exception:
                            pass
                    results.append({
                        "date": date_str,
                        "reason": entry_reason,
                        "status": "error",
                        "message": err_txt or "Modal stayed open after clicking Save Attendance.",
                    })
        finally:
            await browser.close()

    unique_reasons = list(dict.fromkeys(it["reason"] for it in items))
    reason_summary = unique_reasons[0] if len(unique_reasons) == 1 else f"{len(unique_reasons)} different reasons"
    dates_list = [it["date"] for it in items]
    succeeded = sum(1 for r in results if r["status"] in ("ok", "dry_run"))
    failed = sum(1 for r in results if r["status"] == "error")
    return {
        "employee_name": chosen_emp["name"] if chosen_emp else q,
        "emp_code": chosen_emp["emp_code"] if chosen_emp else (emp_code or ""),
        "from_date": min(dates_list),
        "to_date": max(dates_list),
        "check_in_time": actual_ci,
        "check_out_time": actual_co,
        "reason": reason_summary,
        "mode": "individual" if entries is not None else "range",
        "dry_run": bool(dry_run),
        "total": len(results),
        "succeeded": succeeded,
        "failed": failed,
        "results": results,
    }
