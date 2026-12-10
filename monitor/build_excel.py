"""Build the cumulative SCI Competitor Watch Excel tracker.

Usage: python3 monitor/build_excel.py [YYYY-MM-DD]   (report date, default today)
"""
import datetime as dt
import math
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import brand as B

HDR_ROW = 4
F = lambda **k: Font(name=B.FONT, **k)
FILL = lambda c: PatternFill("solid", start_color=c, end_color=c)
THIN = Side(style="thin", color=B.RULE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def title(ws, text, sub, width):
    ws["A1"] = text
    ws["A1"].font = F(bold=True, size=16, color=B.SLATE)
    ws["A2"] = sub
    ws["A2"].font = F(size=10, color=B.ORANGE, bold=True)
    for col in range(1, width + 1):
        ws.cell(row=2, column=col).border = Border(bottom=Side(style="medium", color=B.ORANGE))
    ws.row_dimensions[1].height = 24


def table(ws, headers, widths, rows, link_col=None, input_cells=()):
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=HDR_ROW, column=i, value=h)
        c.font = F(bold=True, color=B.WHITE, size=10)
        c.fill = FILL(B.SLATE)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        c.border = BOX
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[HDR_ROW].height = 30
    for r, row in enumerate(rows, start=HDR_ROW + 1):
        lines = 1
        for i, val in enumerate(row, start=1):
            c = ws.cell(row=r, column=i, value=val)
            c.font = F(size=10, color=B.SLATE)
            c.alignment = WRAP
            c.border = BOX
            if (r - HDR_ROW) % 2 == 0:
                c.fill = FILL(B.OFFWHITE)
            if isinstance(val, dt.date):
                c.number_format = "d mmm yyyy"
            if link_col == i and isinstance(val, str) and val.startswith("http"):
                c.hyperlink = val
                c.font = F(size=10, color="1D4ED8", underline="single")
            if (r, i) in input_cells:
                c.fill = FILL(B.YELLOW)
            lines = max(lines, math.ceil(len(str(val or "")) / max(widths[i - 1] * 1.1, 1)))
        ws.row_dimensions[r].height = min(15 * lines + 3, 160)
    last = HDR_ROW + max(len(rows), 1)
    ws.freeze_panes = ws.cell(row=HDR_ROW + 1, column=1)
    ws.auto_filter.ref = f"A{HDR_ROW}:{get_column_letter(len(headers))}{last}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = f"{HDR_ROW}:{HDR_ROW}"
    ws.oddFooter.left.text = "SCI Competitor Watch | Confidential"
    ws.oddFooter.right.text = "Page &P of &N"
    ws.sheet_view.showGridLines = False


def build(report_date):
    watch, seen = B.load()
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"

    # Competitor Moves
    ws = wb.create_sheet("Competitor Moves")
    moves = sorted([s for s in seen if s.get("type") == "competitor"],
                   key=lambda s: s["date_first_seen"], reverse=True)
    title(ws, "Competitor Moves", "Every change found on watchlist competitors, newest first", 7)
    table(ws, ["Date Logged", "Competitor", "Region", "What Changed", "So What for SCI", "Published", "Source"],
          [13, 26, 16, 60, 55, 16, 40],
          [[B.parse_date(m["date_first_seen"]), m["business"], m.get("region", ""), m["summary"],
            m.get("so_what", ""), m.get("published_date", ""), B.clean_url(m["url"])] for m in moves],
          link_col=7)

    # Price & Format
    ws = wb.create_sheet("Price & Format")
    title(ws, "Price and Format Comparison",
          "SCI Foundations against each competitor's closest offer. Yellow cells: SCI details still to confirm.", 8)
    rows = B.comparison_rows(watch)
    data = [[r["name"], r["program"], r["duration"], r["coaching"], r["credential"],
             r["delivery"], r["locations"], r["price"]] for r in rows]
    inputs = {(HDR_ROW + 1, i) for i, v in enumerate(data[0], start=1) if v == "To confirm"}
    table(ws, ["Provider", "Program", "Duration", "Coaching Component", "Credential",
               "Delivery", "Locations and Dates", "Public Price"],
          [30, 38, 26, 26, 32, 26, 32, 22], data, input_cells=inputs)
    for i in range(1, 9):
        ws.cell(row=HDR_ROW + 1, column=i).font = F(size=10, bold=True, color=B.SLATE)

    # Competitors
    ws = wb.create_sheet("Competitors")
    title(ws, "Competitor Watchlist", "Current offer as last checked by the monitor", 7)
    table(ws, ["Competitor", "Region", "Website", "Added By", "Current Offer (Baseline)", "Baseline Date", "Checking Note"],
          [30, 24, 40, 10, 90, 13, 45],
          [[c["name"], c["region"], c["website"], c["added_by"], c["baseline"],
            B.parse_date(c["baseline_date"]), c.get("fetch_note", "")] for c in watch["competitors"]],
          link_col=3)

    # Market Signals
    ws = wb.create_sheet("Market Signals")
    market = sorted([s for s in seen if s.get("type") == "market"],
                    key=lambda s: s["date_first_seen"], reverse=True)
    title(ws, "Market Signals", "New entrants, trends and events with a confirmed date", 6)
    rows = [[B.parse_date(m["date_first_seen"]), m["business"], m.get("region", ""), m["summary"],
             m.get("so_what", ""), B.clean_url(m["url"])] for m in market]
    if not rows:
        rows = [["", "No dated market signals logged yet", "", "", "", ""]]
    table(ws, ["Date Logged", "Business", "Region", "Signal", "So What for SCI", "Source"],
          [13, 30, 16, 60, 55, 40], rows, link_col=6)

    # Archive
    ws = wb.create_sheet("Archive")
    old = sorted([s for s in seen if "type" not in s], key=lambda s: s["date_first_seen"])
    title(ws, "Discovery Archive (Jul to Dec 2026)",
          "Items logged under the original open-discovery procedure, kept for reference", 4)
    table(ws, ["Date Logged", "Business", "Summary", "Source"], [13, 40, 90, 50],
          [[B.parse_date(o["date_first_seen"]), o["business"], o["summary"], o["url"]] for o in old],
          link_col=4)

    build_summary(summary, report_date, len(watch["competitors"]))
    out = B.REPORTS / B.XLSX_NAME
    B.REPORTS.mkdir(exist_ok=True)
    wb.save(out)
    return out


def build_summary(ws, report_date, n_comp):
    title(ws, "SCI Competitor Watch", "Safety Coach International | Competitor and market tracker", 3)
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 70
    ws["A4"], ws["B4"] = "Report date", report_date
    ws["B4"].number_format = "d mmm yyyy"
    ws["C4"] = "Date of the latest Monday run; 'this month' counts use it."
    rng = "'Competitor Moves'!$A$5:$A$2000"
    metrics = [
        ("Competitors tracked", "=COUNTA('Competitors'!$A$5:$A$200)", "From the watchlist."),
        ("Competitor moves logged (all time)", "=COUNTA('Competitor Moves'!$B$5:$B$2000)", ""),
        ("Competitor moves this month",
         f'=COUNTIFS({rng},">="&DATE(YEAR($B$4),MONTH($B$4),1),{rng},"<="&$B$4)', ""),
        ("Market signals logged (all time)", "=COUNTIF('Market Signals'!$A$5:$A$2000,\">0\")", ""),
        ("Archived discovery items", "=COUNTA('Archive'!$B$5:$B$2000)", "Original procedure, Jul to Dec 2026."),
    ]
    for r, (label, formula, note) in enumerate(metrics, start=6):
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=formula).number_format = "0"
        ws.cell(row=r, column=3, value=note)
    for row in ws.iter_rows(min_row=4, max_row=10, max_col=3):
        if row[0].row == 5:
            continue
        for c in row:
            c.font = F(size=10, color=B.SLATE, bold=(c.column == 2))
            c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws["A12"] = "How to Use"
    ws["A12"].font = F(bold=True, size=12, color=B.SLATE)
    guide = [
        "Competitor Moves: every change found on the watchlist, with a 'So What for SCI' note. Filter by competitor or region.",
        "Price & Format: SCI Foundations against each competitor's closest offer. Yellow cells are SCI details still to confirm; send them to Claude to add.",
        "Competitors: the watchlist and each competitor's current offer as last checked.",
        "Market Signals: new entrants, trends and events with a confirmed date.",
        "Archive: items from the original open-discovery procedure.",
        "The monitor rebuilds this file every Monday, so edits made here are overwritten. SCI's own details live in monitor/watchlist.json (sci_reference).",
    ]
    for r, g in enumerate(guide, start=13):
        c = ws.cell(row=r, column=1, value=g)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c.font = F(size=10, color=B.SLATE)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddFooter.left.text = "SCI Competitor Watch | Confidential"


if __name__ == "__main__":
    d = dt.date.fromisoformat(sys.argv[1]) if len(sys.argv) > 1 else dt.date.today()
    print(build(d))
