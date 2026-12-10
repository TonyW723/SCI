"""Build the monthly SCI Competitor Watch Word report.

Usage: python3 monitor/build_word.py YYYY-MM [YYYY-MM-DD]
Reads monitor/reports/narrative/YYYY-MM.json for the written sections.
"""
import datetime as dt
import json
import sys

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Twips

import brand as B

RGB = lambda h: RGBColor.from_string(h)
TC_ORDER = ["tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar",
            "textDirection", "tcFitText", "vAlign", "hideMark"]


def set_tc(cell, tag, el):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:" + tag))
    if old is not None:
        tcPr.remove(old)
    idx = TC_ORDER.index(tag)
    for i, child in enumerate(tcPr):
        name = child.tag.split("}")[1]
        if name in TC_ORDER and TC_ORDER.index(name) > idx:
            tcPr.insert(i, el)
            return
    tcPr.append(el)


def shade(cell, colour):
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), colour)
    set_tc(cell, "shd", shd)


def width(cell, twips):
    w = OxmlElement("w:tcW")
    w.set(qn("w:w"), str(twips))
    w.set(qn("w:type"), "dxa")
    set_tc(cell, "tcW", w)


def run(p, text, bold=False, size=10, colour=B.SLATE):
    r = p.add_run(text)
    r.font.name = B.FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = RGB(colour)
    rpr = r._element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(a), B.FONT)
    return r


def hyperlink(p, url, text, size=9):
    part = p.part
    rid = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                         is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), rid)
    r = run(p, text, size=size, colour="1D4ED8")
    r.font.underline = True
    h.append(r._element)
    p._p.append(h)


def bottom_rule(p, colour=B.ORANGE, size=18):
    pPr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("val", "single"), ("sz", str(size)), ("space", "4"), ("color", colour)):
        b.set(qn("w:" + k), v)
    bdr.append(b)
    pPr.append(bdr)


def field(p, code, size=8):
    for kind, text in (("begin", None), (None, code), ("separate", None), (None, "1"), ("end", None)):
        r = run(p, "", size=size, colour="6B7280")
        if kind:
            fc = OxmlElement("w:fldChar")
            fc.set(qn("w:fldCharType"), kind)
            r._element.append(fc)
        elif text == code:
            it = OxmlElement("w:instrText")
            it.set(qn("xml:space"), "preserve")
            it.text = f" {code} "
            r._element.append(it)
        else:
            r.text = text


def para(doc, text="", style=None, after=6, before=0, justify=True, **kw):
    p = doc.add_paragraph(style=style)
    pf = p.paragraph_format
    pf.space_after, pf.space_before = Pt(after), Pt(before)
    if justify:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if text:
        run(p, text, **kw)
    return p


def bullet(doc, text):
    p = para(doc, style="List Bullet", after=3)
    pf = p.paragraph_format
    pf.left_indent, pf.first_line_indent, pf.right_indent = Cm(0.63), Cm(-0.63), Cm(0.2)
    lead, sep, rest = text.partition(": ")
    if sep and len(lead) < 60:
        run(p, lead + ": ", bold=True)
        run(p, rest)
    else:
        run(p, text)
    return p


def heading(doc, number, text):
    p = doc.add_paragraph(style="Heading 1")
    pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.keep_with_next = Pt(14), Pt(6), True
    pf.tab_stops.add_tab_stop(Cm(0.9))
    run(p, f"{number}\t{text}", bold=True, size=14)
    return p


USABLE = 9638  # A4 width less 2 cm margins, in twips


def table(doc, headers, fracs, rows, sci_rows=(), link_col=None):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    tw = OxmlElement("w:tblW")
    tw.set(qn("w:w"), "5000")
    tw.set(qn("w:type"), "pct")
    for old in tblPr.findall(qn("w:tblW")):
        tblPr.remove(old)
    tblPr.append(tw)
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + side)
        for k, v in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", B.RULE)):
            e.set(qn("w:" + k), v)
        borders.append(e)
    tblPr.append(borders)
    cols = [int(USABLE * f) for f in fracs]
    for gc, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), cols):
        gc.set(qn("w:w"), str(w))
    hdr = t.rows[0]
    trPr = hdr._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader")
    trPr.append(th)
    for i, h in enumerate(headers):
        c = hdr.cells[i]
        width(c, cols[i])
        shade(c, B.SLATE)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        run(p, h, bold=True, size=9, colour=B.WHITE)
    for n, row in enumerate(rows):
        new = t.add_row()
        cant = OxmlElement("w:cantSplit")
        new._tr.get_or_add_trPr().append(cant)
        cells = new.cells
        for i, val in enumerate(row):
            c = cells[i]
            width(c, cols[i])
            if n in sci_rows:
                shade(c, B.YELLOW)
            elif n % 2:
                shade(c, B.OFFWHITE)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            if link_col == i and isinstance(val, tuple):
                hyperlink(p, val[1], val[0])
            else:
                run(p, str(val), size=9, bold=(n in sci_rows or i == 0))
    para(doc, after=0)  # single spacer between table and next paragraph
    return t


def setup(doc, month_label):
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for m in ("left_margin", "right_margin"):
        setattr(sec, m, Cm(2))
    sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(2)
    sec.header_distance, sec.footer_distance = Cm(0.9), Cm(0.9)
    for name in ("Normal", "List Bullet", "Heading 1"):
        st = doc.styles[name]
        st.font.name = B.FONT
        st.font.size = Pt(10)
        st.font.color.rgb = RGB(B.SLATE)
        rpr = st.element.get_or_add_rPr()
        f = rpr.find(qn("w:rFonts"))
        if f is None:
            f = OxmlElement("w:rFonts")
            rpr.insert(0, f)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            f.set(qn(a), B.FONT)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if f.get(qn(a)) is not None:
                del f.attrib[qn(a)]
    hp = sec.header.paragraphs[0]
    hp.add_run().add_picture(str(B.LOGO), width=Cm(5))
    fp = sec.footer.paragraphs[0]
    ts = fp.paragraph_format.tab_stops
    for pos in (4680, 9360):  # clear the Footer style's default centre/right tabs
        ts.add_tab_stop(Twips(pos), alignment=WD_TAB_ALIGNMENT.CLEAR)
    ts.add_tab_stop(Cm(17), alignment=WD_TAB_ALIGNMENT.RIGHT)
    run(fp, f"SCI Competitor Watch | {month_label} | Confidential", size=8, colour="6B7280")
    run(fp, "\tPage ", size=8, colour="6B7280")
    field(fp, "PAGE")
    run(fp, " of ", size=8, colour="6B7280")
    field(fp, "NUMPAGES")


PRICE_NAMES = ["Southpac International Group (incl. HOPLAB)", "ISCL - Institute for Safety Coaching and Leadership",
               "PSB Solutions", "Sentis", "Securus Health & Safety (Michael Emery)",
               "Performance Consultants", "BWC Safety", "Barclayss"]


def build(month, issued):
    watch, seen = B.load()
    nar = json.loads((B.REPORTS / "narrative" / f"{month}.json").read_text())
    y, m = map(int, month.split("-"))
    label = dt.date(y, m, 1).strftime("%B %Y")
    in_month = lambda s: s["date_first_seen"].startswith(month)
    doc = Document()
    setup(doc, label)

    p = para(doc, "Competitor Watch", justify=False, after=0, bold=True, size=26)
    p = para(doc, f"Monthly Report | {label}", justify=False, after=2, bold=True, size=12, colour=B.ORANGE)
    p = para(doc, f"Prepared for the SCI directors | Issued {issued.day} {issued:%B %Y} | {nar['covers']}",
             justify=False, after=10, size=9, colour="6B7280")
    bottom_rule(p)

    heading(doc, 1, "Headline")
    for t in nar["headline"]:
        para(doc, t)

    heading(doc, 2, "Competitor Moves")
    moves = sorted([s for s in seen if s.get("type") == "competitor" and in_month(s)],
                   key=lambda s: s["date_first_seen"])
    if moves:
        table(doc, ["Competitor", "What Changed", "So What for SCI"], [0.22, 0.42, 0.36],
              [[(m["business"].split(" (")[0], B.clean_url(m["url"])), m["summary"], m.get("so_what", "")]
               for m in moves], link_col=0)
    else:
        para(doc, "No competitor changes found this month.")

    heading(doc, 3, "Price and Format Snapshot")
    para(doc, nar.get("price_intro", "SCI Foundations against the closest comparable programs. "
                      "The full comparison of all competitors is in the Excel tracker."))
    rows = B.comparison_rows(watch, PRICE_NAMES)
    order = {n: i for i, n in enumerate(PRICE_NAMES)}
    rows = [rows[0]] + sorted(rows[1:], key=lambda r: order[r["name"]])
    table(doc, ["Provider", "Program", "Duration and Coaching", "Credential", "Public Price"],
          [0.20, 0.22, 0.24, 0.20, 0.14],
          [[r["name"].split(" (")[0].replace(" - Institute for Safety Coaching and Leadership", ""),
            r["program"], f'{r["duration"]}; {r["coaching"]}', r["credential"], r["price"]] for r in rows],
          sci_rows=(0,))

    heading(doc, 4, "Market Signals")
    market = [s for s in seen if s.get("type") == "market" and in_month(s)]
    if market:
        for s in market:
            bullet(doc, f'{s["business"]}: {s["summary"]} {s.get("so_what", "")}'.strip())
    else:
        para(doc, nar.get("market_none", "No dated market signals this month."))

    heading(doc, 5, "Suggested Actions")
    for a in nar["actions"]:
        bullet(doc, a)

    heading(doc, 6, "Watchlist and Coverage")
    for c in nar["coverage"]:
        bullet(doc, c)

    out = B.REPORTS / f"SCI Competitor Watch - {label}.docx"
    doc.save(out)
    return out


if __name__ == "__main__":
    month = sys.argv[1]
    issued = dt.date.fromisoformat(sys.argv[2]) if len(sys.argv) > 2 else dt.date.today()
    print(build(month, issued))
