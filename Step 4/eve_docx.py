"""EVE Step 4 — python-docx building blocks in the EVE house style."""
from __future__ import annotations

import re

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

NAVY = "1F3864"
BLUE = "2F5597"
PALE = "D9E1F2"
SIDEBAR = "F2F5FB"
ZEBRA = "F7F9FC"
GREY_TXT = "595959"
RED = "C00000"
GREEN = "2E7D32"
GOLD = "BF8F00"
FONT = "Arial"

RATING_COLOR = {"BUY": GREEN, "HOLD": GOLD, "SELL": RED}


def rgb(h):
    return RGBColor.from_string(h)


# ------------------------------------------------------------------ document
def new_document(header_left: str, header_right: str, footer_text: str):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    sec.left_margin = sec.right_margin = Inches(0.75)
    sec.top_margin, sec.bottom_margin = Inches(0.7), Inches(0.7)
    sec.header_distance = sec.footer_distance = Inches(0.35)
    sec.different_first_page_header_footer = True

    st = doc.styles
    normal = st["Normal"]
    normal.font.name = FONT
    normal.font.size = Pt(9.5)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    pf = normal.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(5), 1.12

    for name, size, color, before, after in [("Heading 1", 13, NAVY, 10, 5), ("Heading 2", 10.5, NAVY, 8, 3),
                                             ("Heading 3", 9.5, BLUE, 6, 2)]:
        s = st[name]
        s.font.name, s.font.size, s.font.bold = FONT, Pt(size), True
        s.font.color.rgb = rgb(color)
        s.font.italic = False
        rpr = s.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.append(rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), FONT)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            if rf.get(qn(a)) is not None:
                del rf.attrib[qn(a)]
        s.paragraph_format.space_before, s.paragraph_format.space_after = Pt(before), Pt(after)
        s.paragraph_format.keep_with_next = True
    _border_bottom(st["Heading 1"].element.get_or_add_pPr(), NAVY, 8)

    lb = st["List Bullet"]
    lb.font.name, lb.font.size = FONT, Pt(9.5)
    lb.paragraph_format.space_after = Pt(3)

    # running header / footer (pages 2+)
    hp = sec.header.paragraphs[0]
    _right_tab(hp, sec)
    _run(hp, header_left, 7.5, color=NAVY, bold=True)
    _run(hp, "\t" + header_right, 7.5, color=GREY_TXT)
    _border_bottom(hp._p.get_or_add_pPr(), PALE, 6)
    fp = sec.footer.paragraphs[0]
    _right_tab(fp, sec)
    _run(fp, footer_text, 6.5, color=GREY_TXT)
    _run(fp, "\tPage ", 7, color=GREY_TXT)
    _field(fp, "PAGE", 7)
    # first-page footer: disclaimer only
    ffp = sec.first_page_footer.paragraphs[0]
    _run(ffp, footer_text, 6.5, color=GREY_TXT)
    return doc


def _right_tab(p, sec):
    width = sec.page_width - sec.left_margin - sec.right_margin
    ts = p.paragraph_format.tab_stops
    for pos in (Inches(3.25), Inches(6.5)):  # clear the Header/Footer style's default tabs
        ts.add_tab_stop(pos, WD_TAB_ALIGNMENT.CLEAR)
    ts.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT)


def _run(p, text, size=None, color=None, bold=False, italic=False):
    r = p.add_run(text)
    r.font.name = FONT
    if size:
        r.font.size = Pt(size)
    if color:
        r.font.color.rgb = rgb(color)
    r.bold, r.italic = bold, italic
    return r


def _field(p, code, size):
    r = p.add_run()
    r.font.size = Pt(size)
    for tag, attr in [("w:fldChar", "begin"), ("w:instrText", code), ("w:fldChar", "end")]:
        el = OxmlElement(tag)
        if tag == "w:fldChar":
            el.set(qn("w:fldCharType"), attr)
        else:
            el.set(qn("xml:space"), "preserve")
            el.text = attr
        r._r.append(el)


def _border_bottom(ppr, color, size=6):
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in [("w:val", "single"), ("w:sz", str(size)), ("w:space", "1"), ("w:color", color)]:
        b.set(qn(k), v)
    pbdr.append(b)
    ppr.append(pbdr)


# ------------------------------------------------------------------ text
_BOLD = re.compile(r"(\*\*.+?\*\*)")


def para(container, text="", size=None, color=None, bold=False, italic=False, align=None, after=None,
         before=None, style=None, keep_next=False):
    p = container.add_paragraph(style=style) if style else container.add_paragraph()
    for part in _BOLD.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            _run(p, part[2:-2], size, color, True, italic)
        else:
            _run(p, part, size, color, bold, italic)
    if align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "justify":
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    if keep_next:
        p.paragraph_format.keep_with_next = True
    return p


def bullet(container, text, size=None):
    p = para(container, text, size=size, style="List Bullet")
    return p


def heading(doc, text, level=1):
    return doc.add_heading(text, level=level)


def source(container, text):
    return para(container, "Source: " + text, size=6.5, color=GREY_TXT, italic=True, after=6, before=2)


def page_break(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


# ------------------------------------------------------------------ tables
def shade(cell, hex_color):
    tcpr = cell._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hex_color)
    tcpr.append(sh)


def cell_margins(cell, top=30, bottom=30, left=70, right=70):
    tcpr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for k, v in [("top", top), ("bottom", bottom), ("start", left), ("end", right)]:
        e = OxmlElement(f"w:{k}")
        e.set(qn("w:w"), str(v))
        e.set(qn("w:type"), "dxa")
        mar.append(e)
    tcpr.append(mar)


def _table_borders(table, outer=NAVY, inner="D9D9D9", vertical=False):
    tblpr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        e = OxmlElement(f"w:{edge}")
        if edge in ("top", "bottom"):
            e.set(qn("w:val"), "single"), e.set(qn("w:sz"), "8"), e.set(qn("w:color"), outer)
        elif edge == "insideH":
            e.set(qn("w:val"), "single"), e.set(qn("w:sz"), "4"), e.set(qn("w:color"), inner)
        elif edge == "insideV" and vertical:
            e.set(qn("w:val"), "single"), e.set(qn("w:sz"), "4"), e.set(qn("w:color"), inner)
        else:
            e.set(qn("w:val"), "nil")
        b.append(e)
    tblpr.append(b)


def _fixed_layout(table, widths):
    tblpr = table._tbl.tblPr
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblpr.append(lay)
    grid = table._tbl.tblGrid
    for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
        gc.set(qn("w:w"), str(int(w * 1440)))
    for row in table.rows:
        for c, w in zip(row.cells, widths):
            c.width = Inches(w)


def _repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    e = OxmlElement("w:tblHeader")
    e.set(qn("w:val"), "true")
    trpr.append(e)


def _cant_split(row):
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))


def set_cell(cell, text, size=8, bold=False, color=None, align="left", italic=False, fill=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    for part in _BOLD.split(str(text)):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**"):
            _run(p, part[2:-2], size, color, True, italic)
        else:
            _run(p, part, size, color, bold, italic)
    p.alignment = {"left": WD_ALIGN_PARAGRAPH.LEFT, "right": WD_ALIGN_PARAGRAPH.RIGHT,
                   "center": WD_ALIGN_PARAGRAPH.CENTER}[align]
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    cell_margins(cell)
    if fill:
        shade(cell, fill)


def table(container, header, rows, widths, align=None, size=7.5, bold_rows=(), fills=None,
          header_fill=NAVY, zebra=True, first_bold=False, italic_rows=(), header_align=None,
          section_rows=()):
    """header: list[str] or None. rows: list[list]. fills: {(r, c): hex} for body cells.
    section_rows: body-row indices rendered as a shaded sub-heading spanning the table."""
    n = len(widths)
    align = align or (["left"] + ["right"] * (n - 1))
    header_align = header_align or align
    t = container.add_table(rows=(1 if header else 0) + len(rows), cols=n)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _table_borders(t)
    _fixed_layout(t, widths)
    off = 0
    if header:
        for j, h in enumerate(header):
            set_cell(t.rows[0].cells[j], h, size, True, "FFFFFF", header_align[j], fill=header_fill)
        _repeat_header(t.rows[0])
        off = 1
    fills = fills or {}
    for i, r in enumerate(rows):
        row = t.rows[i + off]
        _cant_split(row)
        if i in section_rows:
            c = row.cells[0].merge(row.cells[-1])
            set_cell(c, r[0], size, True, "1F3864", "left", fill=PALE)
            continue
        for j in range(n):
            v = r[j] if j < len(r) else ""
            fill = fills.get((i, j)) or (ZEBRA if zebra and i % 2 == 1 else None)
            set_cell(row.cells[j], v, size, bold=(i in bold_rows) or (first_bold and j == 0),
                     align=align[j], italic=i in italic_rows, fill=fill)
    return t


def image(container, path, width_in):
    p = container.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(path), width=Inches(width_in))
    return p


def layout_grid(container, widths, borders=False):
    """Invisible 1-row table used for side-by-side layout. Returns the cells."""
    t = container.add_table(rows=1, cols=len(widths))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblpr = t._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "nil")
        b.append(e)
    tblpr.append(b)
    _fixed_layout(t, widths)
    for c in t.rows[0].cells:
        cell_margins(c, 0, 0, 40, 40)
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    return t.rows[0].cells


def drop_leading_empty(cell):
    """A new cell starts with one empty paragraph; remove it once content is added."""
    p = cell.paragraphs[0]
    if not p.text and len(cell._tc.getchildren()) > 2 and not p._p.findall(qn("w:r")):
        p._p.getparent().remove(p._p)
