"""Load the live fleet export and build the Excel reports.

Status rules (from the fleet export):
  Running   = Covering route + Started
  Finished  = Finished
  Remaining = Not dispatched + No signal today
  Pending (3 PM report) = Covering route
"""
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
YELLOW = dict(fill=PatternFill("solid", start_color="FFEB9C", end_color="FFEB9C"), font=Font(color="9C5700"))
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
    ws.conditional_formatting.add(f"{trips_col}2:{trips_col}{last_row}",
                                  CellIsRule(operator="equal", formula=["0"], **GREEN))
    ws.conditional_formatting.add(f"{trips_col}2:{trips_col}{last_row}",
                                  CellIsRule(operator="greaterThanOrEqual", formula=["1"], **YELLOW))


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
    ws.freeze_panes = "A2"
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
    ws.freeze_panes = "A4"
    _widths(ws, {"A": 8, "B": 11, "C": 14, "D": 34, "E": 18, "F": 18, "G": 16})
    wb.save(path)
    return {"vehicles": len(d)}


def charge_alerts(df, threshold=35):
    """Vehicles with charge below threshold, lowest first. Empty if no data."""
    low = df[df.charge.notna() & (df.charge < threshold)]
    return low.sort_values("charge")[["ward", "vehicle", "driver", "status", "charge"]]
