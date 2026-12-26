"""Generate clean, colour-coded PDF companions for the Excel fleet reports.

Uses ReportLab (pure Python, tiny memory footprint) so Render Free Tier never
needs a second Chromium instance to render PDFs.
"""
import datetime as dt

import openpyxl
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

NAVY = "#1F3A5F"
HDR_BLUE = "#1F4E78"
SUB_BG = "#E8EEF5"
SUMMARY_BG = "#F2F5F9"
RED_BG = "#FFC7CE"
RED_FG = "#9C0006"
GREEN_BG = "#C6EFCE"
GREEN_FG = "#006100"
YELLOW_BG = "#FFEB9C"
YELLOW_FG = "#9C5700"
TRIP_COLORS = {3: "#BDD7EE", 2: "#F8CBAD", 1: "#FFEB9C", 0: "#C6EFCE"}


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
            self._draw_footer(num_pages)
            super().showPage()
        super().save()

    def _draw_footer(self, page_count):
        self.saveState()
        self.setFont("Helvetica", 7.5)
        self.setFillColor(colors.HexColor("#64748B"))
        w, _ = self._pagesize
        self.drawString(10 * mm, 6 * mm, self._footer_text)
        self.drawRightString(w - 10 * mm, 6 * mm, f"Page {self._pageNumber} of {page_count}")
        self.restoreState()


def _hex(openpyxl_color, default=None):
    if openpyxl_color is None:
        return default
    rgb = getattr(openpyxl_color, "rgb", None)
    if not rgb or not isinstance(rgb, str) or len(rgb) < 6:
        return default
    val = rgb[-6:].upper()
    if val in ("000000", "FFFFFF") and getattr(openpyxl_color, "type", "") == "indexed":
        return default
    return f"#{val}"


def _fmt_cell(val, num_format=None):
    if val is None:
        return ""
    if isinstance(val, dt.time):
        return f"{val.hour}:{val.minute:02d}"
    if isinstance(val, dt.datetime):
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
    if s.startswith("="):
        return ""
    return s


def _col_widths(headers, avail_width, sheet_kind):
    weights = []
    for h in headers:
        hl = str(h or "").lower()
        if "driver" in hl:
            weights.append(2.7)
        elif "summary" in hl:
            weights.append(3.2)
        elif "status" in hl:
            weights.append(1.6)
        elif "s.no" in hl or hl == "rank":
            weights.append(0.6)
        elif "ward" in hl or "hpl" in hl or "vehicle" in hl:
            weights.append(0.9)
        elif "time on route" in hl:
            weights.append(1.05)
        elif "percent" in hl or "(%)" in hl:
            weights.append(0.95)
        elif "route" in hl or "point" in hl or "monthly" in hl or "daily" in hl:
            weights.append(0.95)
        else:
            weights.append(1.0)
    if sheet_kind == "daily_ops" and len(weights) == 21:
        weights[3] = 2.6  # Driver Name
    total = sum(weights) or 1.0
    return [(w / total) * avail_width for w in weights]


def _make_p(text, size, bold=False, color="#111827", align=1):
    style = ParagraphStyle(
        "c",
        fontName="Helvetica-Bold" if bold else "Helvetica",
        fontSize=size,
        leading=size * 1.18,
        textColor=colors.HexColor(color),
        alignment=align,  # 0=left, 1=center, 2=right
    )
    esc = str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return Paragraph(esc, style)


def _render_daily_ops(ws, doc, footer_text, stats):
    """Custom crisp A3-landscape PDF matching the 21-column Daily Vehicle Operations Excel."""
    avail_w = doc.width
    elems = []

    title = ws["A1"].value or "Guntur Municipal Corporation \u2013 Daily Vehicle Operations Report"
    subtitle = ws["A2"].value or ""
    banner = Table(
        [[_make_p(title, 13, bold=True, color="#FFFFFF", align=0)],
         [_make_p(subtitle, 9, bold=False, color=NAVY, align=0)]],
        colWidths=[avail_w],
    )
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.HexColor(NAVY)),
        ("BACKGROUND", (0, 1), (0, 1), colors.HexColor(SUB_BG)),
        ("TOPPADDING", (0, 0), (0, 0), 7),
        ("BOTTOMPADDING", (0, 0), (0, 0), 7),
        ("TOPPADDING", (0, 1), (0, 1), 4),
        ("BOTTOMPADDING", (0, 1), (0, 1), 4),
        ("LEFTPADDING", (0, 0), (0, 1), 8),
    ]))
    elems.append(banner)
    elems.append(Spacer(1, 5))

    # Locate data rows (row 4 until blank row before Fleet Summary)
    ncols = 21
    headers = [ws.cell(3, c).value or "" for c in range(1, ncols + 1)]
    widths = _col_widths(headers, avail_w, "daily_ops")

    table_data = [[_make_p(h, 6.8, bold=True, color="#FFFFFF", align=1) for h in headers]]
    styles = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#BFBFBF")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, 0), 4),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 4),
        ("TOPPADDING", (0, 1), (-1, -1), 2.1),
        ("BOTTOMPADDING", (0, 1), (-1, -1), 2.1),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]

    r = 4
    out_r = 1
    while r <= ws.max_row:
        s_no = ws.cell(r, 1).value
        hpl = ws.cell(r, 3).value
        if s_no is None and hpl is None:
            break
        if isinstance(s_no, str) and s_no.strip().lower().startswith("fleet summary"):
            break
        row_cells = []
        for c in range(1, ncols + 1):
            cell = ws.cell(r, c)
            txt = _fmt_cell(cell.value, cell.number_format)
            align = 0 if c == 4 else 1
            fg = "#111827"
            bold = False
            # Trip colour (col 5 = E)
            if c == 5 and isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                bg = TRIP_COLORS.get(int(cell.value))
                if bg:
                    styles.append(("BACKGROUND", (c - 1, out_r), (c - 1, out_r), colors.HexColor(bg)))
            # Daily distance > 45 km (col 6 = F)
            if c == 6 and isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool) and cell.value > 45:
                styles.append(("BACKGROUND", (c - 1, out_r), (c - 1, out_r), colors.HexColor(RED_BG)))
                fg = RED_FG
                bold = True
            row_cells.append(_make_p(txt, 6.5, bold=bold, color=fg, align=align))
        table_data.append(row_cells)
        r += 1
        out_r += 1

    tbl = Table(table_data, colWidths=widths, repeatRows=1)
    tbl.setStyle(TableStyle(styles))
    elems.append(tbl)
    elems.append(Spacer(1, 8))

    # Fleet Summary + Colour Key side-by-side
    sum_tbl = Table(
        [
            [_make_p("Fleet Summary", 8.5, bold=True, color=NAVY, align=0), "", "", ""],
            [_make_p("Total Vehicles", 7.5, bold=True),
             _make_p("Active Vehicles", 7.5, bold=True),
             _make_p("Total Dumpyard Trips", 7.5, bold=True),
             _make_p("Total Distance (km)", 7.5, bold=True)],
            [_make_p(f"{stats.get('total', 0):,}", 9, bold=True),
             _make_p(f"{stats.get('active', 0):,}", 9, bold=True),
             _make_p(f"{stats.get('total_trips', 0):,}", 9, bold=True),
             _make_p(f"{stats.get('total_dist', 0):,}", 9, bold=True)],
            [_make_p("Red daily distance = more than 45 km.", 6.8, color="#595959", align=0), "", "", ""],
        ],
        colWidths=[42 * mm, 42 * mm, 48 * mm, 48 * mm],
    )
    sum_tbl.setStyle(TableStyle([
        ("SPAN", (0, 0), (3, 0)),
        ("SPAN", (0, 3), (3, 3)),
        ("BACKGROUND", (0, 0), (3, 0), colors.HexColor(SUMMARY_BG)),
        ("GRID", (0, 1), (3, 2), 0.4, colors.HexColor("#BFBFBF")),
        ("TOPPADDING", (0, 0), (3, 3), 3.5),
        ("BOTTOMPADDING", (0, 0), (3, 3), 3.5),
        ("LEFTPADDING", (0, 0), (3, 3), 5),
    ]))

    key_tbl = Table(
        [
            [_make_p("Colour key", 8.0, bold=True, color=NAVY, align=0), ""],
            [_make_p("Daily distance above 45 km", 7.2, bold=True, color=RED_FG, align=0), ""],
            [_make_p("3 dumpyard trips", 7.2, align=0), ""],
            [_make_p("2 dumpyard trips", 7.2, align=0), ""],
            [_make_p("1 dumpyard trip", 7.2, align=0), ""],
            [_make_p("0 dumpyard trips", 7.2, align=0), ""],
        ],
        colWidths=[58 * mm, 12 * mm],
    )
    key_tbl.setStyle(TableStyle([
        ("SPAN", (0, 0), (1, 0)),
        ("SPAN", (0, 1), (1, 1)),
        ("SPAN", (0, 2), (1, 2)),
        ("SPAN", (0, 3), (1, 3)),
        ("SPAN", (0, 4), (1, 4)),
        ("SPAN", (0, 5), (1, 5)),
        ("BACKGROUND", (0, 1), (1, 1), colors.HexColor(RED_BG)),
        ("BACKGROUND", (0, 2), (1, 2), colors.HexColor(TRIP_COLORS[3])),
        ("BACKGROUND", (0, 3), (1, 3), colors.HexColor(TRIP_COLORS[2])),
        ("BACKGROUND", (0, 4), (1, 4), colors.HexColor(TRIP_COLORS[1])),
        ("BACKGROUND", (0, 5), (1, 5), colors.HexColor(TRIP_COLORS[0])),
        ("GRID", (0, 1), (1, 5), 0.35, colors.HexColor("#BFBFBF")),
        ("TOPPADDING", (0, 0), (1, 5), 2.5),
        ("BOTTOMPADDING", (0, 0), (1, 5), 2.5),
        ("LEFTPADDING", (0, 0), (1, 5), 5),
    ]))

    bottom = Table([[sum_tbl, Spacer(1, 1), key_tbl]], colWidths=[182 * mm, 14 * mm, 72 * mm])
    bottom.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    elems.append(bottom)

    doc.build(
        elems,
        canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw),
    )


def _render_generic_sheet(ws, doc, footer_text, report_kind, stats):
    """Render Fleet Status, Finished Vehicles, Pending Vehicles, or Trips & Distance."""
    avail_w = doc.width
    max_col = max(ws.max_column, 1)
    # Trim unused trailing blank columns
    while max_col > 1 and all(ws.cell(r, max_col).value is None for r in range(1, ws.max_row + 1)):
        max_col -= 1
    if report_kind == "finished":
        max_col = 5  # keep column F formula note in summary below instead of stretching table

    merged_map = {}
    for mr in ws.merged_cells.ranges:
        if mr.min_row == mr.max_row and mr.min_col <= max_col:
            merged_map[(mr.min_row, mr.min_col)] = min(mr.max_col, max_col)

    headers_sample = [ws.cell(3 if ws.max_row >= 3 else 1, c).value or "" for c in range(1, max_col + 1)]
    if report_kind == "finished":
        headers_sample = [ws.cell(1, c).value or "" for c in range(1, max_col + 1)]
    widths = _col_widths(headers_sample, avail_w, report_kind)

    table_data = []
    styles = [
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3.2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.2),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]

    out_r = 0
    for r in range(1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, max_col + 1)]
        if report_kind == "finished" and str(vals[0] or "").strip().lower() == "total":
            # Replace Excel formula row with computed totals
            vals = ["Total", "", "", f"{stats.get('total_dist', 0):,}", f"{stats.get('total_trips', 0):,}"]
            row_cells = [_make_p(v, 8.2, bold=True, color="#111827", align=0 if i == 0 else 1) for i, v in enumerate(vals)]
            table_data.append(row_cells)
            styles.append(("BACKGROUND", (0, out_r), (max_col - 1, out_r), colors.HexColor(SUMMARY_BG)))
            styles.append(("GRID", (0, out_r), (max_col - 1, out_r), 0.4, colors.HexColor("#BFBFBF")))
            out_r += 1
            continue
        if all(v is None or str(v).strip() == "" for v in vals):
            table_data.append([""] * max_col)
            styles.append(("TOPPADDING", (0, out_r), (-1, out_r), 1.5))
            styles.append(("BOTTOMPADDING", (0, out_r), (-1, out_r), 1.5))
            out_r += 1
            continue

        row_cells = []
        skip_until = 0
        for c in range(1, max_col + 1):
            if c <= skip_until:
                row_cells.append("")
                continue
            cell = ws.cell(r, c)
            raw = cell.value
            txt = _fmt_cell(raw, cell.number_format)
            bg = _hex(cell.fill.start_color) if cell.fill and cell.fill.fill_type == "solid" else None
            fg = "#111827"
            bold = bool(cell.font and cell.font.bold)
            size = 11 if (r == 1 and report_kind != "finished") else (8.2 if bold else 7.8)
            align = 0 if (c in (1, 3) and report_kind == "status" and not bold) or (c == 3 and report_kind != "status") else 1

            # Header / dark fill detection
            if bg in (HDR_BLUE, NAVY):
                fg = "#FFFFFF"
                bold = True
                align = 1
            elif (r, c) in merged_map and r == 1:
                align = 0
                size = 11.5
                bold = True
                fg = NAVY
            elif (r, c) in merged_map:
                align = 0
                bold = True

            # Conditional formatting parity for Finished and Distance reports
            if report_kind == "finished" and r >= 2 and isinstance(raw, (int, float)) and not isinstance(raw, bool):
                if c == 4 and raw > 45:
                    bg, fg, bold = RED_BG, RED_FG, True
                elif c == 5 and raw == 0:
                    bg, fg = GREEN_BG, GREEN_FG
                elif c == 5 and raw >= 1:
                    bg, fg = YELLOW_BG, YELLOW_FG
            elif report_kind == "distance" and r >= 4 and c == 6 and isinstance(raw, (int, float)) and not isinstance(raw, bool) and raw > 45:
                bg, fg, bold = RED_BG, RED_FG, True

            row_cells.append(_make_p(txt, size, bold=bold, color=fg, align=align))
            if (r, c) in merged_map:
                end_c = merged_map[(r, c)]
                styles.append(("SPAN", (c - 1, out_r), (end_c - 1, out_r)))
                if bg:
                    styles.append(("BACKGROUND", (c - 1, out_r), (end_c - 1, out_r), colors.HexColor(bg)))
                skip_until = end_c
            elif bg:
                styles.append(("BACKGROUND", (c - 1, out_r), (c - 1, out_r), colors.HexColor(bg)))

            if cell.border and cell.border.left and cell.border.left.style:
                styles.append(("BOX", (c - 1, out_r), (c - 1, out_r), 0.35, colors.HexColor("#BFBFBF")))

        table_data.append(row_cells)
        out_r += 1

    repeat = 1 if report_kind == "finished" else 0
    tbl = Table(table_data, colWidths=widths, repeatRows=repeat)
    tbl.setStyle(TableStyle(styles))
    elems = [tbl]
    if report_kind == "finished":
        elems.append(Spacer(1, 5))
        elems.append(_make_p(
            f"Total: {stats.get('finished', 0)} vehicles   |   Red distance = >45 km   |   Green trips = 0   |   Yellow trips = 1+",
            7.8, color="#595959", align=0,
        ))

    doc.build(
        elems,
        canvasmaker=lambda *a, **kw: _NumberedCanvas(*a, footer_text=footer_text, **kw),
    )


def build_pdf_from_excel(xlsx_path, pdf_path, report_kind="generic", footer_text="Guntur Municipal Corporation \u2013 Fleet Reports", stats=None):
    """Build a crisp landscape PDF alongside an Excel report file."""
    stats = stats or {}
    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    ws = wb[wb.sheetnames[0]]

    if report_kind == "daily_ops":
        pagesize = landscape(A3)
        margin = 9 * mm
    else:
        pagesize = landscape(A4)
        margin = 10 * mm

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
    else:
        _render_generic_sheet(ws, doc, footer_text, report_kind, stats)
    return pdf_path
