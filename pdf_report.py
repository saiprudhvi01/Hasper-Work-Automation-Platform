"""Generate executive-grade, colour-coded PDF reports alongside Excel files.

Uses ReportLab (pure Python, tiny memory footprint) for Render Free Tier.
Features:
  - Executive navy hero banner, KPI summary cards, and Colour Key pill bar
  - Exact colour coding for Status values, Dumpyard Trips (0=Red, 1=Peach,
    2=Yellow, 3=Green), >45 km distance, Low Charge (%), and ND
  - Tightly tuned column widths (no wasted space; crisp alignment)
  - Clean clickable Quick Jump Index (works on WhatsApp, Gmail, iOS, Android,
    and desktop — no JavaScript or AcroForm bloat)
"""
import datetime as dt
import re

import openpyxl
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    Flowable,
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# Palette matching the Excel workbooks + crisp UI accents
NAVY = "#1F3A5F"
ACCENT = "#0EA5E9"
HDR_BLUE = "#1F4E78"
SUB_BG = "#E8EEF5"
SUMMARY_BG = "#F2F5F9"
ZEBRA = "#F8FAFC"
BORDER_CLR = "#CBD5E1"
TEXT_DARK = "#0F172A"
TEXT_MUTED = "#475569"

RED_BG, RED_FG = "#FFC7CE", "#9C0006"
ORANGE_BG, ORANGE_FG = "#F8CBAD", "#9C3D00"
YELLOW_BG, YELLOW_FG = "#FFEB9C", "#9C5700"
GREEN_BG, GREEN_FG = "#C6EFCE", "#006100"
ND_BG, ND_FG = "#F1F5F9", "#64748B"

# 0 trips = Red (none done), 1 = Peach/Orange, 2 = Yellow, 3 = Green (complete)
TRIP_COLORS = {
    0: (RED_BG, RED_FG),
    1: (ORANGE_BG, ORANGE_FG),
    2: (YELLOW_BG, YELLOW_FG),
    3: (GREEN_BG, GREEN_FG),
}

STATUS_COLORS = {
    "covering route": ("#DBEAFE", "#1E40AF"),
    "started": ("#E0F2FE", "#0369A1"),
    "finished": ("#C6EFCE", "#006100"),
    "not dispatched": ("#FFEB9C", "#9C5700"),
    "no signal today": ("#FFC7CE", "#9C0006"),
}

SECTION_BG = {
    "RUNNING": ("#DDEBF7", "#1E3A8A"),
    "FINISHED": ("#E2EFDA", "#14532D"),
    "REMAINING": ("#FFF2CC", "#78350F"),
    "OTHER": ("#EDEDED", "#334155"),
}


class _BookmarkAnchor(Flowable):
    """Places a named PDF destination (for internal links) and optional outline entry."""

    def __init__(self, key, title=None, level=0):
        super().__init__()
        self.key = key
        self.title = title
        self.level = level
        self.width = 0
        self.height = 0

    def draw(self):
        self.canv.bookmarkPage(self.key)
        if self.title:
            self.canv.addOutlineEntry(self.title, self.key, level=self.level, closed=False)


class _NumberedCanvas(canvas.Canvas):
    def __init__(self, *args, footer_text="", **kwargs):
        super().__init__(*args, **kwargs)
        self._saved_page_states = []
        self._footer_text = footer_text

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self._draw_chrome(num_pages)
            super().showPage()
        super().save()

    def _draw_chrome(self, page_count):
        self.saveState()
        w, _ = self._pagesize
        # Thin subtle divider line above footer
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.4)
        self.line(9 * mm, 9.5 * mm, w - 9 * mm, 9.5 * mm)
        self.setFont("Helvetica", 7.2)
        self.setFillColor(colors.HexColor("#64748B"))
        self.drawString(9 * mm, 5.5 * mm, self._footer_text)
        self.drawRightString(w - 9 * mm, 5.5 * mm, f"Page {self._pageNumber} of {page_count}")
        self.restoreState()


def _esc(text):
    return str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _p(text, size=7.2, bold=False, color=TEXT_DARK, align=1, leading=None):
    style = ParagraphStyle(
        "cell",
        fontName="Helvetica-Bold" if bold else "Helvetica",
        fontSize=size,
        leading=leading or size * 1.18,
        textColor=colors.HexColor(color),
        alignment=align,
    )
    return Paragraph(_esc(text), style)


def _p_raw(markup, size=7.2, bold=False, color=TEXT_DARK, align=1, leading=None):
    style = ParagraphStyle(
        "raw",
        fontName="Helvetica-Bold" if bold else "Helvetica",
        fontSize=size,
        leading=leading or size * 1.2,
        textColor=colors.HexColor(color),
        alignment=align,
    )
    return Paragraph(markup, style)


def _fmt_cell(val, num_format=None):
    if val is None:
        return ""
    if isinstance(val, (dt.time, dt.datetime)):
        return f"{val.hour}:{val.minute:02d}"
    if isinstance(val, dt.timedelta):
        total_min = int(round(val.total_seconds() / 60))
        hrs, mins = divmod(total_min, 60)
        return f"{hrs}h {mins:02d}m"
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, (int, float)):
        nf = num_format or ""
        if nf == "00":
            return f"{int(val):02d}"
        if nf == '"HPL "0':
            return f"HPL {int(val)}"
        if nf == "0.0":
            return f"{float(val):.1f}"
        if nf == "#,##0" or float(val).is_integer():
            return f"{int(round(val)):,}"
        return f"{val:.1f}"
    s = str(val)
    return "" if s.startswith("=") else s


def _veh_anchor(veh_val):
    s = str(veh_val or "").strip()
    m = re.fullmatch(r"(?i)(?:HPL\s*)?(\d+)", s)
    if m:
        return f"veh_{int(m.group(1))}", f"HPL {int(m.group(1))}", int(m.group(1))
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", s).strip("_") or "item"
    return f"veh_{slug}", s, 999999


def _trip_style(val):
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        n = int(val)
        if n >= 3:
            return TRIP_COLORS[3]
        return TRIP_COLORS.get(n)
    if isinstance(val, str) and val.strip().upper() == "ND":
        return (ND_BG, ND_FG)
    return None


def _status_style(val):
    s = str(val or "").strip().lower()
    return STATUS_COLORS.get(s)


def _scale_widths(weights, avail_w):
    total = sum(weights) or 1.0
    return [(w / total) * avail_w for w in weights]


def _hero_banner(title, subtitle, badge_text, avail_w, has_index=False):
    right_html = _esc(badge_text)
    if has_index:
        right_html += '<br/><font color="#7DD3FC"><a href="#vehicle_index">&#187; Find Vehicle Index</a></font>'
    tbl = Table(
        [
            [
                _p(title, 13.5, bold=True, color="#FFFFFF", align=0),
                _p_raw(right_html, 8.0, bold=True, color="#E2E8F0", align=2, leading=11),
            ],
            [
                _p(subtitle, 8.5, color=NAVY, align=0),
                _p("Solid Waste Management", 7.8, bold=True, color="#475569", align=2),
            ],
        ],
        colWidths=[avail_w * 0.72, avail_w * 0.28],
    )
    tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (1, 0), colors.HexColor(NAVY)),
        ("LINEBELOW", (0, 0), (1, 0), 2.2, colors.HexColor(ACCENT)),
        ("BACKGROUND", (0, 1), (1, 1), colors.HexColor(SUB_BG)),
        ("VALIGN", (0, 0), (1, 1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (1, 1), 9),
        ("RIGHTPADDING", (0, 0), (1, 1), 9),
        ("TOPPADDING", (0, 0), (1, 0), 7),
        ("BOTTOMPADDING", (0, 0), (1, 0), 7),
        ("TOPPADDING", (0, 1), (1, 1), 4),
        ("BOTTOMPADDING", (0, 1), (1, 1), 4),
    ]))
    return tbl


def _kpi_strip(items, avail_w):
    """items = list of (label, value, accent_hex, bg_hex)."""
    n = len(items)
    gap = 3 * mm
    card_w = (avail_w - gap * (n - 1)) / n
    row_cells = []
    col_widths = []
    styles = [("VALIGN", (0, 0), (-1, -1), "MIDDLE")]
    for idx, (label, value, accent, bg) in enumerate(items):
        ci = idx * 2
        card = Table(
            [
                [_p(label.upper(), 6.3, bold=True, color="#475569", align=1)],
                [_p(str(value), 12.5, bold=True, color=accent, align=1)],
            ],
            colWidths=[card_w],
        )
        card.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, 1), colors.HexColor(bg)),
            ("LINEABOVE", (0, 0), (0, 0), 2.4, colors.HexColor(accent)),
            ("BOX", (0, 0), (0, 1), 0.4, colors.HexColor(BORDER_CLR)),
            ("TOPPADDING", (0, 0), (0, 0), 4),
            ("BOTTOMPADDING", (0, 0), (0, 0), 1),
            ("TOPPADDING", (0, 1), (0, 1), 0),
            ("BOTTOMPADDING", (0, 1), (0, 1), 4.5),
            ("LEFTPADDING", (0, 0), (0, 1), 4),
            ("RIGHTPADDING", (0, 0), (0, 1), 4),
        ]))
        row_cells.append(card)
        col_widths.append(card_w)
        if idx < n - 1:
            row_cells.append("")
            col_widths.append(gap)
    strip = Table([row_cells], colWidths=col_widths)
    styles.extend([
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ])
    strip.setStyle(TableStyle(styles))
    return strip


def _legend_bar(chips, avail_w):
    """chips = list of (label, bg_hex, fg_hex)."""
    row_cells = [_p("COLOUR KEY", 6.3, bold=True, color="#334155", align=0)]
    styles = [
        ("VALIGN", (0, 0), (-1, 0), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 2.5),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 2.5),
        ("LEFTPADDING", (0, 0), (-1, 0), 4),
        ("RIGHTPADDING", (0, 0), (-1, 0), 4),
    ]
    n = len(chips)
    key_w = 21 * mm
    chip_w = (avail_w - key_w) / max(n, 1)
    widths = [key_w] + [chip_w] * n
    for idx, (label, bg, fg) in enumerate(chips, 1):
        row_cells.append(_p(label, 6.5, bold=True, color=fg, align=1))
        styles.append(("BACKGROUND", (idx, 0), (idx, 0), colors.HexColor(bg)))
        styles.append(("BOX", (idx, 0), (idx, 0), 0.5, colors.HexColor("#94A3B8")))
    tbl = Table([row_cells], colWidths=widths)
    tbl.setStyle(TableStyle(styles))
    return tbl


def _vehicle_index_section(entries, avail_w, cols=10, **kwargs):
    """Lightweight clickable Quick Jump Index sorted numerically (no JS bloat)."""
    if not entries:
        return []
    seen = {}
    for anchor, label, num_key in entries:
        seen[anchor] = (anchor, label, num_key)
    ordered = sorted(seen.values(), key=lambda x: (x[2], x[1]))

    elems = [
        PageBreak(),
        _BookmarkAnchor("vehicle_index", title="Quick Vehicle Index", level=0),
    ]
    hdr = Table(
        [
            [_p("Quick Vehicle Index", 11.5, bold=True, color="#FFFFFF", align=0)],
            [_p(
                "Tap any vehicle number below to jump straight to its full row, or use your PDF viewer's Search (magnifying glass / Ctrl+F).",
                7.6, color=NAVY, align=0,
            )],
        ],
        colWidths=[avail_w],
    )
    hdr.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.HexColor(NAVY)),
        ("LINEBELOW", (0, 0), (0, 0), 2.0, colors.HexColor(ACCENT)),
        ("BACKGROUND", (0, 1), (0, 1), colors.HexColor(SUB_BG)),
        ("LEFTPADDING", (0, 0), (0, 1), 8),
        ("RIGHTPADDING", (0, 0), (0, 1), 8),
        ("TOPPADDING", (0, 0), (0, 0), 6),
        ("BOTTOMPADDING", (0, 0), (0, 0), 6),
        ("TOPPADDING", (0, 1), (0, 1), 4),
        ("BOTTOMPADDING", (0, 1), (0, 1), 4),
    ]))
    elems.append(hdr)
    elems.append(Spacer(1, 5))

    grid_rows = []
    cur = []
    for anchor, label, _ in ordered:
        cur.append(_p_raw(f'<a href="#{anchor}" color="#0F172A"><b>{_esc(label)}</b></a>', 7.2, align=1))
        if len(cur) == cols:
            grid_rows.append(cur)
            cur = []
    if cur:
        while len(cur) < cols:
            cur.append("")
        grid_rows.append(cur)

    col_w = avail_w / cols
    grid = Table(grid_rows, colWidths=[col_w] * cols)
    gstyle = [
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor(BORDER_CLR)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.0),
        ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor(ZEBRA)]),
    ]
    grid.setStyle(TableStyle(gstyle))
    elems.append(grid)
    elems.append(Spacer(1, 5))
    elems.append(_p_raw('<a href="#top_overview" color="#1D4ED8"><b>&#171; Back to Top / Summary</b></a>', 7.8, align=0))
    return elems


# ---------- Daily Vehicle Operations (A3 Landscape, 21 tightly tuned columns) ----------

def _render_daily_ops(ws, doc, footer_text, stats):
    avail_w = doc.width
    elems = [_BookmarkAnchor("top_overview", title="Summary & Daily Operations", level=0)]

    title = ws["A1"].value or "Guntur Municipal Corporation \u2013 Daily Vehicle Operations Report"
    subtitle = re.sub(r"\s*\|\s*Solid Waste Management\s*$", "", str(ws["A2"].value or "")).strip()
    date_badge = subtitle.replace("Report date:", "").split("|")[0].strip() or "Daily Report"
    elems.append(_hero_banner(title, subtitle, date_badge, avail_w, has_index=True))
    elems.append(Spacer(1, 5))

    # Extract data rows
    ncols = 21
    headers = [ws.cell(3, c).value or "" for c in range(1, ncols + 1)]
    raw_rows = []
    r = 4
    while r <= ws.max_row:
        s_no = ws.cell(r, 1).value
        hpl = ws.cell(r, 3).value
        if s_no is None and hpl is None:
            break
        if isinstance(s_no, str) and s_no.strip().lower().startswith("fleet summary"):
            break
        raw_rows.append([ws.cell(r, c) for c in range(1, ncols + 1)])
        r += 1

    # Compute KPIs directly from rows (guaranteed consistent with PDF content)
    total_v = len(raw_rows)
    active_v = sum(1 for row in raw_rows if isinstance(row[5].value, (int, float)) and not isinstance(row[5].value, bool) and row[5].value > 0)
    total_trips = sum(int(row[4].value) for row in raw_rows if isinstance(row[4].value, (int, float)) and not isinstance(row[4].value, bool))
    total_dist = sum(int(round(row[5].value)) for row in raw_rows if isinstance(row[5].value, (int, float)) and not isinstance(row[5].value, bool))
    over_45 = sum(1 for row in raw_rows if isinstance(row[5].value, (int, float)) and not isinstance(row[5].value, bool) and row[5].value > 45)
    nd_count = sum(1 for row in raw_rows if str(row[4].value or "").strip().upper() == "ND")

    elems.append(_kpi_strip([
        ("Total Vehicles", f"{total_v:,}", NAVY, SUMMARY_BG),
        ("Active (>0 km)", f"{active_v:,}", "#0369A1", "#E0F2FE"),
        ("Dumpyard Trips", f"{total_trips:,}", "#0F766E", "#CCFBF1"),
        ("Total Distance", f"{total_dist:,} km", "#1D4ED8", "#DBEAFE"),
        ("Above 45 km", f"{over_45:,}", RED_FG, RED_BG),
        ("No Data (ND)", f"{nd_count:,}", ND_FG, ND_BG),
    ], avail_w))
    elems.append(Spacer(1, 4))

    elems.append(_legend_bar([
        ("Distance > 45 km", RED_BG, RED_FG),
        ("0 Trips (Red)", TRIP_COLORS[0][0], TRIP_COLORS[0][1]),
        ("1 Trip (Peach)", TRIP_COLORS[1][0], TRIP_COLORS[1][1]),
        ("2 Trips (Yellow)", TRIP_COLORS[2][0], TRIP_COLORS[2][1]),
        ("3+ Trips (Green)", TRIP_COLORS[3][0], TRIP_COLORS[3][1]),
        ("No Data (ND)", ND_BG, ND_FG),
    ], avail_w))
    elems.append(Spacer(1, 5))

    # Tightly tuned column widths (mm proportions matching real data widths — no wasted space!)
    weights = [
        9,   # A S.No.
        11,  # B Ward No.
        14,  # C HPL No.
        48,  # D Driver Name (generous for long names)
        13,  # E Dumpyard Trips
        13,  # F Daily (km)
        15,  # G Monthly (km)
        13,  # H Start Time
        13,  # I End Time
        13,  # J Trip 1 Start
        13,  # K Trip 2 Start
        13,  # L Trip 3 Start
        17,  # M Time On Route
        14,  # N Points Assigned
        14,  # O Points Covered
        14,  # P Points Missed
        15,  # Q Points Covered (%)
        15,  # R Route Length (km)
        15,  # S Route Covered (km)
        15,  # T Route Missed (km)
        15,  # U Route Covered (%)
    ]
    widths = _scale_widths(weights, avail_w)

    table_data = [[_p(h, 6.4, bold=True, color="#FFFFFF", align=1, leading=7.4) for h in headers]]
    styles = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor(BORDER_CLR)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 4),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 4),
        ("TOPPADDING", (0, 1), (-1, -1), 2.1),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 2.1),
        ("LEFTPADDING", (0, 0), (-1, -1), 1.8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 1.8),
    ]

    index_entries = []
    lookup_map = {}
    lookup_labels = [str(h) for h in headers[1:]]  # 20 fields (Ward No. .. Route Covered (%))
    for out_r, row in enumerate(raw_rows, 1):
        base_bg = colors.white if out_r % 2 == 1 else colors.HexColor(ZEBRA)
        styles.append(("BACKGROUND", (0, out_r), (-1, out_r), base_bg))
        row_cells = []
        anchor, veh_label, veh_num = _veh_anchor(_fmt_cell(row[2].value, row[2].number_format))
        index_entries.append((anchor, veh_label, veh_num))
        key_token = str(veh_num) if veh_num != 999999 else re.sub(r"[^A-Z0-9]", "", veh_label.upper())
        if key_token:
            lookup_map[key_token] = [_fmt_cell(cell.value, cell.number_format) or "-" for cell in row[1:]]

        for c, cell in enumerate(row, 1):
            val = cell.value
            txt = _fmt_cell(val, cell.number_format)
            align = 0 if c == 4 else 1
            fg = TEXT_DARK
            bold = (c == 3)
            bg = None

            # HPL anchor so tapping vehicle in Quick Index jumps right to this row!
            if c == 3 and txt:
                row_cells.append(_p_raw(f'<a name="{anchor}"/><b>{_esc(txt)}</b>', 6.3, color=NAVY, align=1))
                continue

            # ND styling across any column
            if isinstance(val, str) and val.strip().upper() == "ND":
                bg, fg = ND_BG, ND_FG
            # Trips colour coding (col 5 = E)
            elif c == 5:
                ts = _trip_style(val)
                if ts:
                    bg, fg = ts
                    bold = True
            # Daily distance > 45 km red alert (col 6 = F)
            elif c == 6 and isinstance(val, (int, float)) and not isinstance(val, bool) and val > 45:
                bg, fg, bold = RED_BG, RED_FG, True

            if bg:
                styles.append(("BACKGROUND", (c - 1, out_r), (c - 1, out_r), colors.HexColor(bg)))
            row_cells.append(_p(txt, 6.2, bold=bold, color=fg, align=align, leading=7.2))
        table_data.append(row_cells)

    tbl = Table(table_data, colWidths=widths, repeatRows=1)
    tbl.setStyle(TableStyle(styles))
    elems.append(tbl)

    # Append interactive Find Vehicle form + clickable Quick Jump Index
    elems.extend(_vehicle_index_section(index_entries, avail_w, cols=10, field_labels=lookup_labels, lookup_map=lookup_map))

    doc.build(elems, canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw))


# ---------- Fleet Status / Finished / Pending / Trips & Distance (A4 Landscape) ----------

def _render_status(ws, doc, footer_text, stats):
    avail_w = doc.width
    elems = [_BookmarkAnchor("top_overview", title="Fleet Status Overview", level=0)]
    title_raw = str(ws["A1"].value or "Fleet Status Report")
    stamp_part = title_raw.split(" - ", 1)[1].strip() if " - " in title_raw else "Live Snapshot"
    elems.append(_hero_banner(
        "Guntur Municipal Corporation \u2013 Fleet Status Report",
        f"Snapshot: {stamp_part} IST   |   Running = Covering route + Started   |   Remaining = Not dispatched + No signal",
        stamp_part,
        avail_w,
        has_index=True,
    ))
    elems.append(Spacer(1, 5))

    # Parse actual section headers like "RUNNING  (115)", ignoring summary rows at top
    sections = []
    cur_sec = None
    sec_re = re.compile(r"^(RUNNING|FINISHED|REMAINING|OTHER STATUS)\s+\(\d+\)$", re.I)
    for r in range(1, ws.max_row + 1):
        a = ws.cell(r, 1).value
        if isinstance(a, str) and sec_re.fullmatch(a.strip()):
            cur_sec = {"title": a.strip(), "rows": []}
            sections.append(cur_sec)
            continue
        if cur_sec is not None:
            if a is None:
                continue
            if str(a).strip().lower().startswith("ward"):
                continue  # skip header row, we draw styled repeating headers
            cur_sec["rows"].append([ws.cell(r, c).value for c in range(1, 7)])

    counts = {"running": 0, "finished": 0, "remaining": 0, "total": 0}
    for sec in sections:
        tu = sec["title"].upper()
        n = len(sec["rows"])
        counts["total"] += n
        if tu.startswith("RUNNING"):
            counts["running"] = n
        elif tu.startswith("FINISHED"):
            counts["finished"] = n
        elif tu.startswith("REMAINING"):
            counts["remaining"] = n

    elems.append(_kpi_strip([
        ("Total Vehicles", counts["total"], NAVY, SUMMARY_BG),
        ("Running", counts["running"], "#1E40AF", "#DBEAFE"),
        ("Finished", counts["finished"], GREEN_FG, GREEN_BG),
        ("Remaining", counts["remaining"], YELLOW_FG, YELLOW_BG),
    ], avail_w))
    elems.append(Spacer(1, 4))
    elems.append(_legend_bar([
        ("Covering route", "#DBEAFE", "#1E40AF"),
        ("Started", "#E0F2FE", "#0369A1"),
        ("Finished", GREEN_BG, GREEN_FG),
        ("Not dispatched", YELLOW_BG, YELLOW_FG),
        ("No signal today", RED_BG, RED_FG),
        ("> 45 km", RED_BG, RED_FG),
    ], avail_w))
    elems.append(Spacer(1, 5))

    headers = ["Ward No.", "Vehicle", "Driver Name", "Status", "Dist. (km)", "Dumpyard Trips"]
    widths = _scale_widths([15, 22, 62, 34, 20, 22], avail_w)
    index_entries = []
    lookup_map = {}

    for sec in sections:
        if not sec["rows"]:
            continue
        sec_key = sec["title"].split()[0].upper()
        s_bg, s_fg = SECTION_BG.get(sec_key, SECTION_BG["OTHER"])
        table_data = [
            [_p(sec["title"], 8.5, bold=True, color=s_fg, align=0), "", "", "", "", ""],
            [_p(h, 7.6, bold=True, color="#FFFFFF", align=1) for h in headers],
        ]
        styles = [
            ("SPAN", (0, 0), (5, 0)),
            ("BACKGROUND", (0, 0), (5, 0), colors.HexColor(s_bg)),
            ("BACKGROUND", (0, 1), (5, 1), colors.HexColor(NAVY)),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor(BORDER_CLR)),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (5, 0), 6),
            ("TOPPADDING", (0, 0), (5, 1), 3.6),
            ("BOTTOMPADDING", (0, 0), (5, 1), 3.6),
            ("TOPPADDING", (0, 2), (-1, -1), 2.6),
            ("BOTTOMPADDING", (0, 2), (-1, -1), 2.6),
            ("LEFTPADDING", (0, 1), (-1, -1), 3),
            ("RIGHTPADDING", (0, 1), (-1, -1), 3),
        ]
        for idx, vals in enumerate(sec["rows"], 2):
            styles.append(("BACKGROUND", (0, idx), (5, idx), colors.white if idx % 2 == 0 else colors.HexColor(ZEBRA)))
            anchor, veh_label, veh_num = _veh_anchor(vals[1])
            index_entries.append((anchor, veh_label, veh_num))
            key_token = str(veh_num) if veh_num != 999999 else re.sub(r"[^A-Z0-9]", "", veh_label.upper())
            if key_token:
                lookup_map[key_token] = [_fmt_cell(v) or "-" for v in vals]
            row_cells = []
            for c, v in enumerate(vals):
                txt = _fmt_cell(v)
                fg, bold, bg = TEXT_DARK, (c == 1), None
                align = 0 if c == 2 else 1
                if c == 1 and txt:
                    row_cells.append(_p_raw(f'<a name="{anchor}"/><b>{_esc(txt)}</b>', 7.3, color=NAVY, align=1))
                    continue
                if c == 3:
                    st = _status_style(v)
                    if st:
                        bg, fg = st
                        bold = True
                elif c == 4 and isinstance(v, (int, float)) and not isinstance(v, bool) and v > 45:
                    bg, fg, bold = RED_BG, RED_FG, True
                elif c == 5:
                    ts = _trip_style(v)
                    if ts:
                        bg, fg = ts
                        bold = True
                if bg:
                    styles.append(("BACKGROUND", (c, idx), (c, idx), colors.HexColor(bg)))
                row_cells.append(_p(txt, 7.2, bold=bold, color=fg, align=align))
            table_data.append(row_cells)

        tbl = Table(table_data, colWidths=widths, repeatRows=2)
        tbl.setStyle(TableStyle(styles))
        elems.append(tbl)
        elems.append(Spacer(1, 7))

    elems.extend(_vehicle_index_section(index_entries, avail_w, cols=10, field_labels=headers, lookup_map=lookup_map))
    doc.build(elems, canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw))


def _render_simple_table(ws, doc, footer_text, report_kind, stats):
    """Styled A4 Landscape renderer for Finished, Pending, and Trips & Distance."""
    avail_w = doc.width
    elems = [_BookmarkAnchor("top_overview", title="Report Summary & Table", level=0)]

    if report_kind == "finished":
        title = "Guntur Municipal Corporation \u2013 Finished Vehicles Report"
        subtitle = "Sorted by distance today (highest first)"
        headers = ["Ward No.", "Vehicle", "Driver Name", "Dist. today (km)", "Dumpyard Visits"]
        weights = [18, 25, 76, 30, 28]
        start_r, ncols = 2, 5
        veh_col, driver_col, status_col, dist_col, trip_col = 1, 2, None, 3, 4
    elif report_kind == "pending":
        raw_title = str(ws["A1"].value or "Pending Vehicles")
        title = "Guntur Municipal Corporation \u2013 Pending Vehicles Report"
        subtitle = f"{raw_title}   |   Vehicles still under Covering route"
        headers = ["Ward No.", "Vehicle", "Driver Name", "Status", "Dist. today (km)", "Dumpyard Trips"]
        weights = [16, 22, 62, 34, 24, 22]
        start_r, ncols = 4, 6
        veh_col, driver_col, status_col, dist_col, trip_col = 1, 2, 3, 4, 5
    else:  # distance
        raw_title = str(ws["A1"].value or "Trips and Distance")
        title = "Guntur Municipal Corporation \u2013 Trips & Distance Report"
        subtitle = f"{raw_title}   |   Sorted by dumpyard trips (most to least), then distance"
        headers = ["Rank", "Ward No.", "Vehicle", "Driver Name", "Status", "Dist. today (km)", "Dumpyard Trips"]
        weights = [12, 16, 22, 58, 34, 24, 22]
        start_r, ncols = 4, 7
        veh_col, driver_col, status_col, dist_col, trip_col = 2, 3, 4, 5, 6

    rows = []
    for r in range(start_r, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ncols + 1)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        first_s = str(vals[0] or "").strip().lower()
        if first_s in ("total", "") or first_s.startswith("total pending"):
            continue
        rows.append(vals)

    total_v = len(rows)
    total_dist = sum(int(round(r[dist_col])) for r in rows if isinstance(r[dist_col], (int, float)) and not isinstance(r[dist_col], bool))
    total_trips = sum(int(r[trip_col]) for r in rows if isinstance(r[trip_col], (int, float)) and not isinstance(r[trip_col], bool))
    over_45 = sum(1 for r in rows if isinstance(r[dist_col], (int, float)) and not isinstance(r[dist_col], bool) and r[dist_col] > 45)

    elems.append(_hero_banner(title, subtitle, f"{total_v} Vehicles", avail_w, has_index=True))
    elems.append(Spacer(1, 5))

    elems.append(_kpi_strip([
        ("Total Vehicles", f"{total_v:,}", NAVY, SUMMARY_BG),
        ("Total Distance", f"{total_dist:,} km", "#1D4ED8", "#DBEAFE"),
        ("Dumpyard Trips", f"{total_trips:,}", "#0F766E", "#CCFBF1"),
        ("Above 45 km", f"{over_45:,}", RED_FG, RED_BG),
    ], avail_w))
    elems.append(Spacer(1, 4))

    chips = [("Distance > 45 km", RED_BG, RED_FG)]
    if report_kind == "finished":
        chips += [
            ("0 Trips", TRIP_COLORS[0][0], TRIP_COLORS[0][1]),
            ("1 Trip", TRIP_COLORS[1][0], TRIP_COLORS[1][1]),
            ("2 Trips", TRIP_COLORS[2][0], TRIP_COLORS[2][1]),
            ("3+ Trips", TRIP_COLORS[3][0], TRIP_COLORS[3][1]),
        ]
    else:
        chips += [
            ("Covering route", "#DBEAFE", "#1E40AF"),
            ("Finished", GREEN_BG, GREEN_FG),
            ("0 Trips", TRIP_COLORS[0][0], TRIP_COLORS[0][1]),
            ("1 Trip", TRIP_COLORS[1][0], TRIP_COLORS[1][1]),
            ("2 Trips", TRIP_COLORS[2][0], TRIP_COLORS[2][1]),
            ("3+ Trips", TRIP_COLORS[3][0], TRIP_COLORS[3][1]),
        ]
    elems.append(_legend_bar(chips, avail_w))
    elems.append(Spacer(1, 5))

    widths = _scale_widths(weights, avail_w)
    table_data = [[_p(h, 7.6, bold=True, color="#FFFFFF", align=1) for h in headers]]
    styles = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor(BORDER_CLR)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 4),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 4),
        ("TOPPADDING", (0, 1), (-1, -1), 2.7),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 2.7),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]

    index_entries = []
    lookup_map = {}
    for out_r, vals in enumerate(rows, 1):
        styles.append(("BACKGROUND", (0, out_r), (-1, out_r), colors.white if out_r % 2 == 1 else colors.HexColor(ZEBRA)))
        anchor, veh_label, veh_num = _veh_anchor(vals[veh_col])
        index_entries.append((anchor, veh_label, veh_num))
        key_token = str(veh_num) if veh_num != 999999 else re.sub(r"[^A-Z0-9]", "", veh_label.upper())
        if key_token:
            lookup_map[key_token] = [_fmt_cell(v) or "-" for v in vals]
        row_cells = []
        for c, v in enumerate(vals):
            txt = _fmt_cell(v)
            fg, bold, bg = TEXT_DARK, (c == veh_col), None
            align = 0 if c == driver_col else 1
            if c == veh_col and txt:
                row_cells.append(_p_raw(f'<a name="{anchor}"/><b>{_esc(txt)}</b>', 7.3, color=NAVY, align=1))
                continue
            if status_col is not None and c == status_col:
                st = _status_style(v)
                if st:
                    bg, fg = st
                    bold = True
            elif c == dist_col and isinstance(v, (int, float)) and not isinstance(v, bool) and v > 45:
                bg, fg, bold = RED_BG, RED_FG, True
            elif c == trip_col and isinstance(v, (int, float)) and not isinstance(v, bool):
                ts = _trip_style(v)
                if ts:
                    bg, fg = ts
                    bold = True
            if bg:
                styles.append(("BACKGROUND", (c, out_r), (c, out_r), colors.HexColor(bg)))
            row_cells.append(_p(txt, 7.2, bold=bold, color=fg, align=align))
        table_data.append(row_cells)

    # Computed totals row for Finished report
    if report_kind == "finished":
        tot_r = len(table_data)
        tot_row = ["Total", f"{total_v} vehicles", "", f"{total_dist:,}", f"{total_trips:,}"]
        table_data.append([_p(v, 7.6, bold=True, color=NAVY, align=0 if i == 0 else 1) for i, v in enumerate(tot_row)])
        styles.append(("BACKGROUND", (0, tot_r), (ncols - 1, tot_r), colors.HexColor(SUMMARY_BG)))
        styles.append(("LINEABOVE", (0, tot_r), (ncols - 1, tot_r), 1.0, colors.HexColor(NAVY)))

    tbl = Table(table_data, colWidths=widths, repeatRows=1)
    tbl.setStyle(TableStyle(styles))
    elems.append(tbl)

    elems.extend(_vehicle_index_section(index_entries, avail_w, cols=10, field_labels=headers, lookup_map=lookup_map))
    doc.build(elems, canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw))


def _render_charge(ws, doc, footer_text, stats):
    """Styled A4 Landscape PDF for Low Charge Alert report."""
    avail_w = doc.width
    threshold = stats.get("threshold", 35)
    raw_title = str(ws["A1"].value or f"Low Charge Alert (<{threshold}%)")
    rows = []
    for r in range(4, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 6)]
        if all(v is None or str(v).strip() == "" for v in vals):
            continue
        first_s = str(vals[0] or "").strip().lower()
        if first_s.startswith("total low-charge") or first_s.startswith("all vehicles are at or above"):
            continue
        rows.append(vals)

    lowest = stats.get("lowest")
    lowest_str = f"{lowest}%" if lowest is not None else "—"
    elems = [_BookmarkAnchor("top_overview", title="Low Charge Alert", level=0)]
    elems.append(_hero_banner(
        "Guntur Municipal Corporation \u2013 Low Charge Alert",
        f"{raw_title}   |   Vehicles below {threshold}% battery charge (lowest first)",
        f"{len(rows)} Low",
        avail_w,
        has_index=bool(rows),
    ))
    elems.append(Spacer(1, 5))

    elems.append(_kpi_strip([
        ("Low Charge Vehicles", f"{len(rows):,}", RED_FG if rows else GREEN_FG, RED_BG if rows else GREEN_BG),
        ("Threshold", f"<{threshold}%", NAVY, SUMMARY_BG),
        ("Lowest Charge", lowest_str, RED_FG if rows else GREEN_FG, RED_BG if rows else GREEN_BG),
        ("Total Checked", f"{stats.get('total_vehicles', len(rows)):,}", "#1D4ED8", "#DBEAFE"),
    ], avail_w))
    elems.append(Spacer(1, 4))
    elems.append(_legend_bar([
        ("Critical (<20%)", RED_BG, RED_FG),
        ("Low (20–29%)", ORANGE_BG, ORANGE_FG),
        (f"Warning (30–{threshold-1}%)", YELLOW_BG, YELLOW_FG),
        ("Finished", GREEN_BG, GREEN_FG),
        ("Covering route", "#DBEAFE", "#1E40AF"),
    ], avail_w))
    elems.append(Spacer(1, 5))

    if not rows:
        ok_box = Table(
            [[_p(f"All vehicles are at or above {threshold}% charge — no low-charge alerts.", 10, bold=True, color=GREEN_FG, align=1)]],
            colWidths=[avail_w],
        )
        ok_box.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, 0), colors.HexColor(GREEN_BG)),
            ("BOX", (0, 0), (0, 0), 0.8, colors.HexColor(GREEN_FG)),
            ("TOPPADDING", (0, 0), (0, 0), 14),
            ("BOTTOMPADDING", (0, 0), (0, 0), 14),
        ]))
        elems.append(ok_box)
        doc.build(elems, canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw))
        return

    headers = ["Ward No.", "Vehicle", "Driver Name", "Status", "Charge (%)"]
    widths = _scale_widths([18, 24, 72, 38, 24], avail_w)
    table_data = [[_p(h, 7.6, bold=True, color="#FFFFFF", align=1) for h in headers]]
    styles = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor(BORDER_CLR)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 4),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 4),
        ("TOPPADDING", (0, 1), (-1, -1), 2.8),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 2.8),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ]
    index_entries = []
    for out_r, vals in enumerate(rows, 1):
        styles.append(("BACKGROUND", (0, out_r), (-1, out_r), colors.white if out_r % 2 == 1 else colors.HexColor(ZEBRA)))
        anchor, veh_label, veh_num = _veh_anchor(vals[1])
        index_entries.append((anchor, veh_label, veh_num))
        row_cells = []
        for c, v in enumerate(vals):
            if c == 1 and v:
                row_cells.append(_p_raw(f'<a name="{anchor}"/><b>{_esc(_fmt_cell(v))}</b>', 7.3, color=NAVY, align=1))
                continue
            txt = f"{int(round(v))}%" if (c == 4 and isinstance(v, (int, float)) and not isinstance(v, bool)) else _fmt_cell(v)
            fg, bold, bg = TEXT_DARK, False, None
            align = 0 if c == 2 else 1
            if c == 3:
                st = _status_style(v)
                if st:
                    bg, fg = st
                    bold = True
            elif c == 4 and isinstance(v, (int, float)) and not isinstance(v, bool):
                if v < 20:
                    bg, fg, bold = RED_BG, RED_FG, True
                elif v < 30:
                    bg, fg, bold = ORANGE_BG, ORANGE_FG, True
                else:
                    bg, fg, bold = YELLOW_BG, YELLOW_FG, True
            if bg:
                styles.append(("BACKGROUND", (c, out_r), (c, out_r), colors.HexColor(bg)))
            row_cells.append(_p(txt, 7.2, bold=bold, color=fg, align=align))
        table_data.append(row_cells)

    tbl = Table(table_data, colWidths=widths, repeatRows=1)
    tbl.setStyle(TableStyle(styles))
    elems.append(tbl)
    elems.extend(_vehicle_index_section(index_entries, avail_w, cols=10))
    doc.build(elems, canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw))


def build_pdf_from_excel(xlsx_path, pdf_path, report_kind="generic", footer_text="Guntur Municipal Corporation \u2013 Fleet Reports", stats=None):
    """Build an executive-grade landscape PDF alongside an Excel report file."""
    stats = stats or {}
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws = wb[wb.sheetnames[0]]

    if report_kind == "daily_ops":
        pagesize = landscape(A3)
        margin = 8.5 * mm
    else:
        pagesize = landscape(A4)
        margin = 9.5 * mm

    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=pagesize,
        leftMargin=margin,
        rightMargin=margin,
        topMargin=margin,
        bottomMargin=12 * mm,
        title=ws.title,
    )
    if report_kind == "daily_ops":
        _render_daily_ops(ws, doc, footer_text, stats)
    elif report_kind == "status":
        _render_status(ws, doc, footer_text, stats)
    elif report_kind == "charge":
        _render_charge(ws, doc, footer_text, stats)
    else:
        _render_simple_table(ws, doc, footer_text, report_kind, stats)
    return pdf_path
