"""Load the live fleet export and build the Excel reports.

Status rules (from the fleet export):
  Running   = Covering route + Started
  Finished  = Finished
  Remaining = Not dispatched + No signal today
  Pending (3 PM report) = Covering route
"""
import datetime as dt
import re
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.filters import AutoFilter

RUNNING = ["Covering route", "Started"]
FINISHED = ["Finished"]
REMAINING = ["Not dispatched", "No signal today"]
PENDING = ["Covering route"]

HDR_FILL = PatternFill("solid", start_color="1F4E78", end_color="1F4E78")
HDR_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=10)
SEC_FONT = Font(name="Arial", size=10, bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RED = dict(fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE"), font=Font(color="9C0006", bold=True))
GREEN = dict(fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"), font=Font(color="006100"))
ORANGE = dict(fill=PatternFill("solid", start_color="F8CBAD", end_color="F8CBAD"), font=Font(color="9C3D00", bold=True))
YELLOW = dict(fill=PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C"), font=Font(color="9C5700"))
TRIP_STYLES = {
    0: RED,
    1: ORANGE,
    2: YELLOW,
    3: dict(fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"), font=Font(color="006100", bold=True)),
}
SECTION_FILLS = {
    "Running": "DDEBF7", "Finished": "E2EFDA", "Remaining": "FFF2CC",
}


def _col(df_cols, *names):
    for n in names:
        for c in df_cols:
            if c.strip().lower() == n.lower():
                return c
    raise KeyError(f"Missing column; looked for {names}")


def load_fleet(path):
    """Read the live fleet export (CSV or XLSX) into a standard DataFrame."""
    if str(path).lower().endswith((".xlsx", ".xls")):
        raw = pd.read_excel(path, dtype=str)
    else:
        raw = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
    cols = list(raw.columns)
    out = pd.DataFrame({
        "ward": raw[_col(cols, "Ward")].fillna("").str.strip(),
        "vehicle": raw[_col(cols, "Vehicle")].fillna("").str.strip().map(_norm_vehicle),
        "driver": raw[_col(cols, "Driver")].fillna("").str.strip().replace("", "-"),
        "status": raw[_col(cols, "Status")].fillna("").str.strip(),
        "dist": pd.to_numeric(raw[_col(cols, "Distance today (km)", "Dist. today (km)")], errors="coerce").fillna(0).astype(int),
        "trips": pd.to_numeric(raw[_col(cols, "Dumpyard visits", "Dumpyard trips")], errors="coerce").fillna(0).astype(int),
        "charge": pd.to_numeric(raw[_col(cols, "Charge (%)", "Charge")], errors="coerce"),
    })
    out = out[out["vehicle"] != ""].reset_index(drop=True)
    return out


def _norm_vehicle(v):
    m = re.fullmatch(r"(?i)(?:HPL\s*)?(\d+)", v.strip())
    return f"HPL {int(m.group(1))}" if m else v.strip()


def _ward_key(w):
    return (0, int(w)) if str(w).isdigit() else (1, 0)


def _sort_ward(df):
    rows = sorted(df.itertuples(index=False), key=lambda x: _ward_key(x.ward))
    return pd.DataFrame(rows, columns=df.columns) if rows else df.iloc[0:0]


# ---------- low-level sheet helpers ----------

def _header(ws, row, labels):
    for i, lab in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=lab)
        c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _body(ws, row, values, center_from=1):
    for i, v in enumerate(values, 1):
        c = ws.cell(row=row, column=i, value=v)
        c.font, c.border = BODY_FONT, BORDER
        if i >= center_from:
            c.alignment = Alignment(horizontal="center")


def _section(ws, row, text, fill_hex, ncols):
    ws.cell(row=row, column=1, value=text)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1)
    c.font = SEC_FONT
    c.fill = PatternFill("solid", start_color=fill_hex, end_color=fill_hex)
    c.alignment = Alignment(horizontal="left", vertical="center")


def _widths(ws, widths):
    for k, w in widths.items():
        ws.column_dimensions[k].width = w


def _finished_cf(ws, last_row, dist_col="D", trips_col="E"):
    ws.conditional_formatting.add(f"{dist_col}2:{dist_col}{last_row}",
                                  CellIsRule(operator="greaterThan", formula=["45"], **RED))
    for tv, st in TRIP_STYLES.items():
        if tv >= 3:
            ws.conditional_formatting.add(f"{trips_col}2:{trips_col}{last_row}",
                                          CellIsRule(operator="greaterThanOrEqual", formula=[str(tv)], **st))
        else:
            ws.conditional_formatting.add(f"{trips_col}2:{trips_col}{last_row}",
                                          CellIsRule(operator="equal", formula=[str(tv)], **st))


# ---------- report builders ----------

def build_status_report(df, stamp, path):
    """9:40 report: Running, then Finished, then Remaining, with counts at top."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fleet Status"
    ws["A1"] = f"Fleet Status Report - {stamp}"
    ws["A1"].font = Font(name="Arial", size=12, bold=True)
    ws.merge_cells("A1:F1")

    running = df[df.status.isin(RUNNING)]
    finished = df[df.status.isin(FINISHED)]
    remaining = df[df.status.isin(REMAINING)]
    other = df[~df.status.isin(RUNNING + FINISHED + REMAINING)]

    _header(ws, 3, ["Summary", "Vehicles"])
    summary = [("Running (Covering route + Started)", len(running)),
               ("Finished", len(finished)),
               ("Remaining (Not dispatched + No signal today)", len(remaining)),
               ("Total vehicles", len(df))]
    r = 4
    for label, n in summary:
        _body(ws, r, [label, n], center_from=2)
        r += 1
    r += 1

    cols = ["Ward No.", "Vehicle", "Driver", "Status", "Dist. today (km)", "Dumpyard trips"]
    for title, sub, key in [
        (f"RUNNING  ({len(running)})", running, "Running"),
        (f"FINISHED  ({len(finished)})", finished, "Finished"),
        (f"REMAINING  ({len(remaining)})", remaining, "Remaining"),
    ]:
        _section(ws, r, title, SECTION_FILLS[key], len(cols))
        r += 1
        _header(ws, r, cols)
        r += 1
        for _, x in _sort_ward(sub).iterrows():
            _body(ws, r, [x.ward, x.vehicle, x.driver, x.status, int(x.dist), int(x.trips)], center_from=1)
            r += 1
        r += 1
    if len(other):
        _section(ws, r, f"OTHER STATUS  ({len(other)})", "EDEDED", len(cols))
        r += 1
        _header(ws, r, cols)
        r += 1
        for _, x in other.iterrows():
            _body(ws, r, [x.ward, x.vehicle, x.driver, x.status, int(x.dist), int(x.trips)])
            r += 1
    _widths(ws, {"A": 42, "B": 14, "C": 34, "D": 18, "E": 18, "F": 16})
    wb.save(path)
    return {"running": len(running), "finished": len(finished), "remaining": len(remaining), "total": len(df)}


def build_finished_report(df, stamp, path):
    """12:00 report: all Finished vehicles, sorted by distance (highest first)."""
    fin = df[df.status.isin(FINISHED)]
    fin = pd.DataFrame(sorted(fin.itertuples(index=False), key=lambda x: (-x.dist, _ward_key(x.ward))), columns=df.columns)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Finished Vehicles"
    headers = ["Ward No.", "Vehicle", "Driver", "Dist. today (km)", "Dumpyard visits"]
    _header(ws, 1, headers)
    r = 2
    for _, x in fin.iterrows():
        _body(ws, r, [x.ward, x.vehicle, x.driver, int(x.dist), int(x.trips)], center_from=4)
        r += 1
    last = r - 1
    if last >= 2:
        _body(ws, r, ["Total", None, None, f"=SUM(D2:D{last})", f"=SUM(E2:E{last})"], center_from=4)
        ws.cell(row=r, column=6, value=f'=COUNTA(B2:B{last})&" vehicles"')
        _finished_cf(ws, last)
        ws.auto_filter = AutoFilter(ref=f"A1:E{last}")
    else:
        _body(ws, r, ["Total", None, None, 0, 0], center_from=4)
        ws.cell(row=r, column=6, value="0 vehicles")
    for c in range(1, 6):
        ws.cell(row=r, column=c).font = SEC_FONT
    _widths(ws, {"A": 11, "B": 14, "C": 34, "D": 18, "E": 16, "F": 14})
    wb.save(path)
    return {"finished": len(fin), "total_dist": int(fin.dist.sum()), "total_trips": int(fin.trips.sum())}


def build_pending_report(df, stamp, path):
    """3 PM report: pending vehicles still under Covering route."""
    pending_norm = {s.lower() for s in PENDING}
    pen = df[df.status.str.strip().str.lower().isin(pending_norm)]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Pending Vehicles"
    ws["A1"] = f"Pending Vehicles - {stamp}"
    ws["A1"].font = Font(name="Arial", size=12, bold=True)
    ws.merge_cells("A1:F1")
    cols = ["Ward No.", "Vehicle", "Driver", "Status", "Dist. today (km)", "Dumpyard trips"]
    _header(ws, 3, cols)
    r = 4
    for _, x in _sort_ward(pen).iterrows():
        _body(ws, r, [x.ward, x.vehicle, x.driver, x.status, int(x.dist), int(x.trips)])
        r += 1
    ws.cell(row=r + 1, column=1, value=f"Total pending: {len(pen)}").font = SEC_FONT
    if r - 1 >= 4:
        ws.auto_filter = AutoFilter(ref=f"A3:F{r-1}")
    _widths(ws, {"A": 11, "B": 14, "C": 34, "D": 18, "E": 18, "F": 16})
    wb.save(path)
    return {"pending": len(pen)}


def build_distance_report(df, stamp, path):
    """3:30 PM report: all vehicles, sorted by trips (most to least), then distance."""
    d = df.sort_values(["trips", "dist"], ascending=[False, False], kind="stable")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Trips & Distance"
    ws["A1"] = f"Vehicles by Trips and Distance - {stamp}"
    ws["A1"].font = Font(name="Arial", size=12, bold=True)
    ws.merge_cells("A1:G1")
    cols = ["Rank", "Ward No.", "Vehicle", "Driver", "Status", "Dist. today (km)", "Dumpyard trips"]
    _header(ws, 3, cols)
    r = 4
    for i, (_, x) in enumerate(d.iterrows(), 1):
        _body(ws, r, [i, x.ward, x.vehicle, x.driver, x.status, int(x.dist), int(x.trips)])
        r += 1
    last = r - 1
    if last >= 4:
        ws.conditional_formatting.add(f"F4:F{last}", CellIsRule(operator="greaterThan", formula=["45"], **RED))
        ws.auto_filter = AutoFilter(ref=f"A3:G{last}")
    _widths(ws, {"A": 8, "B": 11, "C": 14, "D": 34, "E": 18, "F": 18, "G": 16})
    wb.save(path)
    return {"vehicles": len(d)}


def charge_alerts(df, threshold=35):
    """Vehicles with charge below threshold, lowest first. Empty if no data."""
    low = df[df.charge.notna() & (df.charge < threshold)]
    return low.sort_values("charge")[["ward", "vehicle", "driver", "status", "charge"]]


def build_charge_report(df, stamp, path, threshold=35):
    """Low Charge Alert report: vehicles below threshold, lowest charge first."""
    low = charge_alerts(df, threshold)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Low Charge Alert"
    ws["A1"] = f"Low Charge Alert (<{threshold}%) - {stamp}"
    ws["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    ws["A1"].fill = HDR_FILL
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A1:E1")
    for cc in range(1, 6):
        ws.cell(row=1, column=cc).fill = HDR_FILL
    ws.row_dimensions[1].height = 24

    cols = ["Ward No.", "Vehicle", "Driver", "Status", "Charge (%)"]
    _header(ws, 3, cols)
    r = 4
    for x in low.itertuples(index=False):
        pct = int(round(x.charge))
        _body(ws, r, [x.ward, x.vehicle, x.driver, x.status, pct], center_from=1)
        ws.cell(row=r, column=3).alignment = Alignment(horizontal="left")
        chg_cell = ws.cell(row=r, column=5)
        chg_cell.number_format = '0"%"'
        if pct < 20:
            chg_cell.fill, chg_cell.font = RED["fill"], RED["font"]
        elif pct < 30:
            chg_cell.fill, chg_cell.font = ORANGE["fill"], ORANGE["font"]
        else:
            chg_cell.fill, chg_cell.font = YELLOW["fill"], YELLOW["font"]
        r += 1
    last = r - 1
    if last >= 4:
        ws.auto_filter = AutoFilter(ref=f"A3:E{last}")
        ws.cell(row=r + 1, column=1, value=f"Total low-charge vehicles (<{threshold}%): {len(low)}").font = SEC_FONT
    else:
        ws.merge_cells("A4:E4")
        ws["A4"] = f"All vehicles are at or above {threshold}% charge."
        ws["A4"].font = Font(name="Arial", size=10, color="006100", bold=True)
        ws["A4"].fill = GREEN["fill"]
        ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
        ws["A4"].border = BORDER
    _widths(ws, {"A": 12, "B": 14, "C": 32, "D": 18, "E": 14})
    wb.save(path)
    return {
        "low_count": len(low),
        "threshold": threshold,
        "lowest": int(round(low.charge.min())) if not low.empty else None,
        "total_vehicles": len(df),
    }


# ---------- Daily Vehicle Operations Report (21 columns + Find Vehicle) ----------

DAILY_OPS_NAVY = "1F3A5F"
DAILY_OPS_SUB = "E8EEF5"
DAILY_OPS_SUMMARY = "F2F5F9"
# 0 trips = Red (none done), 1 = Orange/Peach, 2 = Yellow, 3 = Green (complete)
DAILY_OPS_TRIP_FILLS = {
    0: "FFC7CE",
    1: "F8CBAD",
    2: "FFEB9C",
    3: "C6EFCE",
}
DAILY_OPS_TRIP_FONTS = {
    0: ("9C0006", True),
    1: ("9C3D00", True),
    2: ("9C5700", False),
    3: ("006100", True),
}
DAILY_OPS_DIST_RED = "FFC7CE"

DAILY_OPS_HEADERS = [
    "S.No.",
    "Ward No.",
    "HPL No.",
    "Driver Name",
    "Dumpyard Trips",
    "Daily (km)",
    "Monthly (km)",
    "Start Time",
    "End Time",
    "Trip 1 Start",
    "Trip 2 Start",
    "Trip 3 Start",
    "Time On Route",
    "Points Assigned",
    "Points Covered",
    "Points Missed",
    "Points Covered (%)",
    "Route Length (km)",
    "Route Covered (km)",
    "Route Missed (km)",
    "Route Covered (%)",
]

_DAILY_OPS_ALIASES = {
    "ward": ("ward no.", "ward no", "ward"),
    "hpl": ("hpl no.", "hpl no", "hpl", "vehicle", "vehicle no.", "vehicle no"),
    "driver": ("driver name", "driver"),
    "trips": ("dumpyard trips", "dumpyard visits", "trips"),
    "daily_km": (
        "daily (km)", "daily km", "daily distance (km)", "daily distance",
        "daily dist (km)", "daily dist. (km)", "daily dist",
        "distance today (km)", "dist. today (km)", "dist today (km)",
        "distance today", "today (km)", "today km", "today distance (km)",
        "today distance", "today's distance (km)", "today's distance",
        "today dist (km)", "today dist. (km)", "day (km)", "day km",
        "day distance (km)", "distance (km)", "dist (km)", "dist. (km)",
    ),
    "monthly_km": (
        "monthly (km)", "monthly km", "monthly distance (km)", "monthly distance",
        "monthly dist (km)", "monthly dist. (km)", "monthly dist",
        "month (km)", "month km", "month distance (km)", "month distance",
        "month dist (km)", "month dist. (km)",
        "mtd (km)", "mtd km", "mtd distance (km)", "mtd distance",
        "cumulative (km)", "cumulative km", "total monthly (km)",
    ),
    "start_time": ("start time", "start"),
    "end_time": ("end time", "end"),
    "trip1": ("trip 1 start", "trip 1"),
    "trip2": ("trip 2 start", "trip 2"),
    "trip3": ("trip 3 start", "trip 3"),
    "time_on_route": ("time on route", "route time", "duration on route"),
    "pts_assigned": ("points assigned", "assigned points"),
    "pts_covered": ("points covered", "covered points"),
    "pts_missed": ("points missed", "missed points"),
    "pts_pct": ("points covered (%)", "points covered %", "points %"),
    "route_len": ("route length (km)", "route length"),
    "route_cov": ("route covered (km)", "route covered"),
    "route_miss": ("route missed (km)", "route missed"),
    "route_pct": ("route covered (%)", "route covered %", "route %"),
}


def _norm_header(h):
    return re.sub(r"\s+", " ", str(h or "").strip().lower())


def _norm_key(h):
    """Aggressive header key: lowercase, remove punctuation/extra spaces."""
    s = str(h or "").lower().replace("\n", " ").replace("\r", " ")
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _is_nd(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return False
    return str(val).strip().upper() == "ND"


def _is_blank(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return True
    s = str(val).strip()
    return s == "" or s.lower() == "nan" or s == "-"


def _parse_int_or_nd(val):
    if _is_nd(val):
        return "ND"
    if _is_blank(val):
        return None
    s = re.sub(r"(?i)\s*km\s*$", "", str(val).replace(",", "").strip())
    try:
        return int(round(float(s)))
    except ValueError:
        return s


def _parse_float_or_nd(val):
    if _is_nd(val):
        return "ND"
    if _is_blank(val):
        return None
    s = re.sub(r"(?i)\s*km\s*$", "", str(val).replace(",", "").replace("%", "").strip())
    try:
        return float(s)
    except ValueError:
        return s


def _parse_hpl(val):
    """Return numeric vehicle id when possible (formatted as 'HPL 0' in Excel)."""
    if _is_blank(val):
        return ""
    s = str(val).strip()
    m = re.fullmatch(r"(?i)(?:HPL\s*[-_]?\s*)?(\d+)(?:\.0+)?", s)
    if m:
        return int(m.group(1))
    return s


def _parse_ward(val):
    if _is_blank(val):
        return "Unassigned"
    s = str(val).strip()
    m = re.fullmatch(r"(\d+)(?:\.0+)?", s)
    if m:
        return int(m.group(1))
    return s


def _parse_time_or_nd(val):
    if _is_nd(val):
        return "ND"
    if _is_blank(val):
        return None
    if isinstance(val, dt.time):
        return dt.time(val.hour, val.minute)
    if isinstance(val, dt.datetime):
        return dt.time(val.hour, val.minute)
    s = str(val).strip()
    m = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if m:
        h, mi = int(m.group(1)), int(m.group(2))
        if 0 <= h <= 23 and 0 <= mi <= 59:
            return dt.time(h, mi)
    return s


def _parse_duration_or_nd(val):
    if _is_nd(val):
        return "ND"
    if _is_blank(val):
        return None
    if isinstance(val, dt.timedelta):
        return val
    s = str(val).strip()
    m = re.fullmatch(r"(\d+)\s*h\s*(\d+)\s*m", s, re.I)
    if m:
        return dt.timedelta(hours=int(m.group(1)), minutes=int(m.group(2)))
    m = re.fullmatch(r"(\d+)\s*:\s*(\d{2})(?::(\d{2}))?", s)
    if m:
        return dt.timedelta(hours=int(m.group(1)), minutes=int(m.group(2)), seconds=int(m.group(3) or 0))
    return s


def _find_header_row(rows):
    """Find the index of the header row containing HPL/Vehicle and Ward."""
    for idx, row in enumerate(rows[:15]):
        normed = {_norm_header(c) for c in row}
        has_hpl = any(a in normed for a in _DAILY_OPS_ALIASES["hpl"])
        has_ward = any(a in normed for a in _DAILY_OPS_ALIASES["ward"])
        if has_hpl and has_ward:
            return idx
    return None


def _extract_rows_from_file(path):
    p = str(path).lower()
    if p.endswith((".xlsx", ".xls")):
        if p.endswith(".xlsx"):
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb[wb.sheetnames[0]]
            return [[cell.value for cell in row] for row in ws.iter_rows()]
        df_raw = pd.read_excel(path, header=None, dtype=object)
        return [list(r) for r in df_raw.itertuples(index=False, name=None)]
    if p.endswith(".csv"):
        df_raw = pd.read_csv(path, header=None, dtype=str, encoding="utf-8-sig")
        return [list(r) for r in df_raw.itertuples(index=False, name=None)]
    if p.endswith(".pdf"):
        try:
            import pdfplumber
        except ImportError as exc:
            raise RuntimeError("pdfplumber is required to parse PDF reports") from exc
        extracted = []
        with pdfplumber.open(path) as pdf:
            for page in pdf.pages:
                for tbl in page.extract_tables() or []:
                    extracted.extend(tbl)
        return extracted
    raise ValueError(f"Unsupported Daily Operations file format: {path}")


_TOTAL_VEH_ALIASES = ("total vehicles", "total vehicle", "vehicles count", "vehicle count")


def _find_total_vehicles_col(headers, headers_key, used_indices):
    for alias in _TOTAL_VEH_ALIASES:
        if alias in headers:
            idx = headers.index(alias)
            if idx not in used_indices:
                return idx
    for alias in _TOTAL_VEH_ALIASES:
        ak = _norm_key(alias)
        if ak in headers_key:
            idx = headers_key.index(ak)
            if idx not in used_indices:
                return idx
    return None


def _parse_pos_int(val):
    if _is_blank(val) or _is_nd(val):
        return None
    try:
        n = int(round(float(str(val).replace(",", "").strip())))
        return n if n > 0 else None
    except ValueError:
        return None


def load_daily_operations(path):
    """Load the Daily Vehicle Operations export (XLSX, XLS, CSV, or PDF)."""
    rows = _extract_rows_from_file(path)
    hdr_idx = _find_header_row(rows)
    if hdr_idx is None:
        raise KeyError("Could not locate Daily Operations header row (expected Ward No. and HPL No. columns)")
    headers_raw = [str(c or "").replace("\n", " ").strip() for c in rows[hdr_idx]]
    headers = [_norm_header(c) for c in headers_raw]
    headers_key = [_norm_key(c) for c in headers_raw]
    col_map = {}
    used_indices = set()
    # Pass 1: exact normalized match
    for key, aliases in _DAILY_OPS_ALIASES.items():
        for alias in aliases:
            if alias in headers:
                idx = headers.index(alias)
                if idx not in used_indices:
                    col_map[key] = idx
                    used_indices.add(idx)
                    break
    # Pass 2: punctuation-insensitive match (handles "Daily(km)", "Daily\nDist. (km)", etc.)
    for key, aliases in _DAILY_OPS_ALIASES.items():
        if key in col_map:
            continue
        alias_keys = [_norm_key(a) for a in aliases]
        for ak in alias_keys:
            if ak in headers_key:
                idx = headers_key.index(ak)
                if idx not in used_indices:
                    col_map[key] = idx
                    used_indices.add(idx)
                    break
    # Pass 3: keyword fallback specifically for Daily / Monthly km columns
    def _fallback_find(key, must_any, prefer_any=("km", "dist")):
        if key in col_map:
            return
        candidates = []
        for idx, hk in enumerate(headers_key):
            if idx in used_indices or not hk:
                continue
            if any(bad in hk for bad in ("route", "point", "trip", "time", "start", "end", "pct")):
                continue
            if any(tok in hk for tok in must_any):
                score = 1 if any(p in hk for p in prefer_any) else 0
                candidates.append((score, idx))
        if candidates:
            candidates.sort(key=lambda t: (-t[0], t[1]))
            idx = candidates[0][1]
            col_map[key] = idx
            used_indices.add(idx)

    _fallback_find("daily_km", ("daily", "today", "day"))
    _fallback_find("monthly_km", ("month", "mtd", "cumul"))

    total_veh_idx = _find_total_vehicles_col(headers, headers_key, used_indices)

    print(f"[daily_ops] source headers: {headers_raw}")
    print(f"[daily_ops] matched columns: { {k: headers_raw[v] for k, v in col_map.items()} }")
    unmatched = [k for k in ("daily_km", "monthly_km") if k not in col_map]
    if unmatched:
        print(f"[daily_ops] WARNING unmatched columns: {unmatched}")
    if "hpl" not in col_map:
        raise KeyError("Missing required HPL No. / Vehicle column in Daily Operations export")

    def _get(row, key):
        idx = col_map.get(key)
        if idx is None or idx >= len(row):
            return None
        return row[idx]

    records = []
    last_ward = None
    ward_remaining = None
    for row in rows[hdr_idx + 1:]:
        raw_hpl = _get(row, "hpl")
        if _is_blank(raw_hpl):
            continue
        # Stop at summary / footer rows
        first_cell = str(row[0] or "").strip().lower() if row else ""
        if first_cell in ("fleet summary", "total vehicles", "colour key", "color key"):
            break
        hpl_str = str(raw_hpl).strip()
        if hpl_str.lower() in ("hpl no.", "hpl no", "vehicle"):
            continue
        raw_ward = _get(row, "ward")
        if not _is_blank(raw_ward):
            ward = _parse_ward(raw_ward)
            last_ward = ward
            if total_veh_idx is not None and total_veh_idx < len(row):
                group_size = _parse_pos_int(row[total_veh_idx])
                ward_remaining = (group_size - 1) if group_size is not None else None
            else:
                ward_remaining = None
        elif last_ward is not None and (ward_remaining is None or ward_remaining > 0):
            # Forward-fill merged/blank Ward No cells within the same ward group
            ward = last_ward
            if ward_remaining is not None:
                ward_remaining -= 1
        else:
            ward = "Unassigned"
        driver_raw = _get(row, "driver")
        driver = "-" if _is_blank(driver_raw) else str(driver_raw).strip()
        records.append({
            "ward": ward,
            "hpl": _parse_hpl(raw_hpl),
            "driver": driver,
            "trips": _parse_int_or_nd(_get(row, "trips")),
            "daily_km": _parse_int_or_nd(_get(row, "daily_km")),
            "monthly_km": _parse_int_or_nd(_get(row, "monthly_km")),
            "start_time": _parse_time_or_nd(_get(row, "start_time")),
            "end_time": _parse_time_or_nd(_get(row, "end_time")),
            "trip1": _parse_time_or_nd(_get(row, "trip1")),
            "trip2": _parse_time_or_nd(_get(row, "trip2")),
            "trip3": _parse_time_or_nd(_get(row, "trip3")),
            "time_on_route": _parse_duration_or_nd(_get(row, "time_on_route")),
            "pts_assigned": _parse_int_or_nd(_get(row, "pts_assigned")),
            "pts_covered": _parse_int_or_nd(_get(row, "pts_covered")),
            "pts_missed": _parse_int_or_nd(_get(row, "pts_missed")),
            "pts_pct": _parse_float_or_nd(_get(row, "pts_pct")),
            "route_len": _parse_float_or_nd(_get(row, "route_len")),
            "route_cov": _parse_float_or_nd(_get(row, "route_cov")),
            "route_miss": _parse_float_or_nd(_get(row, "route_miss")),
            "route_pct": _parse_float_or_nd(_get(row, "route_pct")),
        })

    cols = list(_DAILY_OPS_ALIASES.keys())
    out_df = pd.DataFrame(records, columns=cols)
    out_df.attrs["source_headers"] = headers_raw
    out_df.attrs["missing_keys"] = [k for k in ("daily_km", "monthly_km") if k not in col_map]
    return out_df


def _daily_ops_sort_key(rec):
    trips = rec.trips
    if isinstance(trips, (int, float)) and not isinstance(trips, bool):
        trip_key = (0, -int(trips))
    elif trips == "ND":
        trip_key = (2, 0)
    else:
        trip_key = (1, 0)
    ward = rec.ward
    ward_match = re.fullmatch(r"(?i)ward\s*(\d+)", str(ward).strip())
    if isinstance(ward, int):
        ward_key = (0, ward, "")
    elif ward_match:
        ward_key = (0, int(ward_match.group(1)), "")
    elif str(ward).lower() == "unassigned":
        ward_key = (2, 0, "")
    else:
        ward_key = (1, 0, str(ward).lower())
    hpl = rec.hpl
    hpl_key = (0, hpl, "") if isinstance(hpl, int) else (1, 0, str(hpl).lower())
    return (trip_key, ward_key, hpl_key)


def build_daily_operations_report(df, report_date_str, path):
    """Build the styled 21-column Daily Vehicle Operations Excel + Find Vehicle tab."""
    sorted_rows = sorted(df.itertuples(index=False), key=_daily_ops_sort_key)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Daily Operations"

    navy_fill = PatternFill("solid", start_color=DAILY_OPS_NAVY, end_color=DAILY_OPS_NAVY)
    sub_fill = PatternFill("solid", start_color=DAILY_OPS_SUB, end_color=DAILY_OPS_SUB)
    sum_fill = PatternFill("solid", start_color=DAILY_OPS_SUMMARY, end_color=DAILY_OPS_SUMMARY)

    # Row 1: Title banner
    ws.merge_cells("A1:D1")
    for c in range(1, 22):
        cell = ws.cell(row=1, column=c)
        cell.fill = navy_fill
    ws["A1"] = "Guntur Municipal Corporation \u2013 Daily Vehicle Operations Report"
    ws["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 24

    # Row 2: Subtitle bar
    ws.merge_cells("A2:D2")
    for c in range(1, 22):
        ws.cell(row=2, column=c).fill = sub_fill
    ws["A2"] = f"Report date: {report_date_str}   |   Solid Waste Management"
    ws["A2"].font = Font(name="Arial", size=10, color="1F3A5F")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[2].height = 18

    # Row 3: Header row
    for i, label in enumerate(DAILY_OPS_HEADERS, 1):
        c = ws.cell(row=3, column=i, value=label)
        c.fill = navy_fill
        c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[3].height = 30

    # Rows 4..last: Data rows
    r = 4
    num_fmt_int = "#,##0"
    num_fmt_dec = "0.0"
    for idx, x in enumerate(sorted_rows, 1):
        vals = [
            idx, x.ward, x.hpl, x.driver, x.trips,
            x.daily_km, x.monthly_km,
            x.start_time, x.end_time, x.trip1, x.trip2, x.trip3,
            x.time_on_route,
            x.pts_assigned, x.pts_covered, x.pts_missed, x.pts_pct,
            x.route_len, x.route_cov, x.route_miss, x.route_pct,
        ]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=ci, value=v)
            c.font = BODY_FONT
            c.border = BORDER
            c.alignment = Alignment(horizontal="left" if ci == 4 else "center", vertical="center")
            if ci == 2 and isinstance(v, int):
                c.number_format = "00"
            elif ci == 3 and isinstance(v, int):
                c.number_format = '"HPL "0'
            elif ci in (6, 7, 14, 15, 16) and isinstance(v, (int, float)):
                c.number_format = num_fmt_int
            elif ci in (17, 18, 19, 20, 21) and isinstance(v, (int, float)):
                c.number_format = num_fmt_dec
            elif ci in (8, 9, 10, 11, 12) and isinstance(v, dt.time):
                c.number_format = "H:MM"
            elif ci == 13 and isinstance(v, dt.timedelta):
                c.number_format = '[H]"h "MM"m"'
        r += 1

    last = r - 1
    if last >= 4:
        ws.auto_filter = AutoFilter(ref=f"A3:U{last}")
        # Conditional formatting: red daily distance > 45 km (ignore text like "ND")
        ws.conditional_formatting.add(
            f"F4:F{last}",
            FormulaRule(
                formula=["AND(ISNUMBER(F4),F4>45)"],
                fill=PatternFill("solid", start_color=DAILY_OPS_DIST_RED, end_color=DAILY_OPS_DIST_RED),
                font=Font(name="Arial", size=10, color="9C0006", bold=True),
            ),
        )
        # Conditional formatting: dumpyard trips (0=Red, 1=Peach, 2=Yellow, 3+=Green)
        for trip_val, hex_color in DAILY_OPS_TRIP_FILLS.items():
            fcolor, fbold = DAILY_OPS_TRIP_FONTS[trip_val]
            ws.conditional_formatting.add(
                f"E4:E{last}",
                CellIsRule(
                    operator="greaterThanOrEqual" if trip_val >= 3 else "equal",
                    formula=[str(trip_val)],
                    fill=PatternFill("solid", start_color=hex_color, end_color=hex_color),
                    font=Font(name="Arial", size=10, color=fcolor, bold=fbold),
                ),
            )

    # No freeze panes so mobile Excel / Sheets can scroll freely in both directions.

    # Fleet Summary block (3 blank rows after last data row)
    sum_row = max(last + 4, 8)
    ws.cell(row=sum_row, column=1, value="Fleet Summary").font = Font(name="Arial", size=11, bold=True, color=DAILY_OPS_NAVY)
    for c in range(1, 7):
        ws.cell(row=sum_row, column=c).fill = sum_fill
    ws.cell(row=sum_row, column=1).number_format = num_fmt_int

    hdr_row = sum_row + 1
    for col_i, label in [(1, "Total Vehicles"), (3, "Active Vehicles"), (5, "Total Dumpyard Trips"), (6, "Total Distance (km)")]:
        cell = ws.cell(row=hdr_row, column=col_i, value=label)
        cell.font = SEC_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER

    val_row = sum_row + 2
    if last >= 4:
        formulas = [
            (1, f"=SUBTOTAL(102,C4:C{last})"),
            (3, f"=SUMPRODUCT(SUBTOTAL(103,OFFSET(F4,ROW(F4:F{last})-ROW(F4),0))*(ISNUMBER(F4:F{last})*(F4:F{last}>0)))"),
            (5, f"=SUBTOTAL(109,E4:E{last})"),
            (6, f"=SUBTOTAL(109,F4:F{last})"),
        ]
    else:
        formulas = [(1, 0), (3, 0), (5, 0), (6, 0)]
    for col_i, val in formulas:
        cell = ws.cell(row=val_row, column=col_i, value=val)
        cell.font = Font(name="Arial", size=11, bold=True)
        cell.number_format = num_fmt_int
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER

    note_row = sum_row + 3
    ws.cell(row=note_row, column=1, value="Summary counts visible rows only. Red daily distance = more than 45 km.").font = Font(name="Arial", size=9, italic=True, color="595959")

    # Colour key block
    key_row = note_row + 2
    ws.cell(row=key_row, column=1, value="Colour key").font = SEC_FONT
    legend = [
        ("Daily distance above 45 km", DAILY_OPS_DIST_RED, "9C0006"),
        ("0 dumpyard trips (Red)", DAILY_OPS_TRIP_FILLS[0], "9C0006"),
        ("1 dumpyard trip (Peach)", DAILY_OPS_TRIP_FILLS[1], "9C3D00"),
        ("2 dumpyard trips (Yellow)", DAILY_OPS_TRIP_FILLS[2], "9C5700"),
        ("3+ dumpyard trips (Green)", DAILY_OPS_TRIP_FILLS[3], "006100"),
    ]
    for offset, (label, hex_color, font_color) in enumerate(legend, 1):
        rr = key_row + offset
        ws.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
        cell = ws.cell(row=rr, column=1, value=label)
        cell.fill = PatternFill("solid", start_color=hex_color, end_color=hex_color)
        cell.font = Font(name="Arial", size=10, color=font_color, bold=(hex_color == DAILY_OPS_DIST_RED))
        cell.alignment = Alignment(horizontal="left", vertical="center")
        for cc in range(1, 4):
            ws.cell(row=rr, column=cc).border = BORDER

    _widths(ws, {
        "A": 7, "B": 11, "C": 11, "D": 28, "E": 11, "F": 12, "G": 13,
        "H": 11, "I": 11, "J": 11, "K": 11, "L": 11, "M": 13,
        "N": 11, "O": 11, "P": 11, "Q": 13, "R": 12, "S": 13, "T": 12, "U": 13,
    })

    # Sheet 2: Find Vehicle interactive lookup sheet
    wf = wb.create_sheet("Find Vehicle")
    wf.merge_cells("A1:B1")
    wf["A1"] = "Find a Vehicle"
    wf["A1"].fill = navy_fill
    wf["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    wf["A1"].alignment = Alignment(horizontal="center", vertical="center")
    wf.cell(row=1, column=2).fill = navy_fill
    wf.row_dimensions[1].height = 24

    lookup_end = max(last, 4)
    wf["D1"] = f'=IFERROR(MATCH(IFERROR(VALUE(TRIM(SUBSTITUTE(UPPER($B$3),"HPL",""))),-1),\'Daily Operations\'!$C$4:$C${lookup_end},0),0)'
    wf["D1"].font = Font(name="Arial", size=9, color="FFFFFF")

    wf["A3"] = "Type vehicle number here"
    wf["A3"].font = SEC_FONT
    wf["B3"].fill = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
    wf["B3"].border = BORDER
    wf["B3"].font = Font(name="Arial", size=11, bold=True)
    wf["B3"].alignment = Alignment(horizontal="center")

    wf["A4"] = "Type 71 or HPL 71, then press Enter."
    wf["A4"].font = Font(name="Arial", size=9, italic=True, color="595959")

    wf["A5"] = '=IF($B$3="","Waiting for a number",IF($D$1=0,"Vehicle not found","Vehicle found"))'
    wf["A5"].font = SEC_FONT

    find_fields = [
        ("Ward No.", "B", "00"),
        ("HPL No.", "C", '"HPL "0'),
        ("Driver Name", "D", None),
        ("Dumpyard Trips", "E", None),
        ("Daily (km)", "F", "#,##0"),
        ("Monthly (km)", "G", "#,##0"),
        ("Start Time", "H", "H:MM"),
        ("End Time", "I", "H:MM"),
        ("Trip 1 Start", "J", "H:MM"),
        ("Trip 2 Start", "K", "H:MM"),
        ("Trip 3 Start", "L", "H:MM"),
        ("Time On Route", "M", '[H]"h "MM"m"'),
        ("Points Assigned", "N", "#,##0"),
        ("Points Covered", "O", "#,##0"),
        ("Points Missed", "P", "#,##0"),
        ("Points Covered (%)", "Q", "0.0"),
        ("Route Length (km)", "R", "0.0"),
        ("Route Covered (km)", "S", "0.0"),
        ("Route Missed (km)", "T", "0.0"),
        ("Route Covered (%)", "U", "0.0"),
    ]
    for offset, (label, col_letter, nfmt) in enumerate(find_fields, 6):
        lc = wf.cell(row=offset, column=1, value=label)
        lc.font = SEC_FONT
        lc.border = BORDER
        lc.fill = sum_fill
        vc = wf.cell(
            row=offset,
            column=2,
            value=f'=IF($D$1=0,"",IF(INDEX(\'Daily Operations\'!${col_letter}$4:${col_letter}${lookup_end},$D$1)="","-",INDEX(\'Daily Operations\'!${col_letter}$4:${col_letter}${lookup_end},$D$1)))',
        )
        vc.font = BODY_FONT
        vc.border = BORDER
        vc.alignment = Alignment(horizontal="center")
        if nfmt:
            vc.number_format = nfmt

    _widths(wf, {"A": 26, "B": 26, "C": 4, "D": 6})

    # Summary stats (numeric rows only)
    numeric_trips = sum(x.trips for x in sorted_rows if isinstance(x.trips, int))
    numeric_dist = sum(x.daily_km for x in sorted_rows if isinstance(x.daily_km, int))
    active = sum(1 for x in sorted_rows if isinstance(x.daily_km, int) and x.daily_km > 0)
    nd_count = sum(1 for x in sorted_rows if x.trips == "ND")

    wb.save(path)
    return {
        "total": len(sorted_rows),
        "active": active,
        "total_trips": numeric_trips,
        "total_dist": numeric_dist,
        "nd_count": nd_count,
    }
