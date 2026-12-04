"""Write the report as a Word document with python-docx, then embed the Inter faces it uses."""
from __future__ import annotations

import datetime as dt
import io
import struct
import uuid
import zipfile
import zlib
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from lxml import etree

import rts_brand as B


def _q(tags):
    return [qn(t) for t in tags]


# Schema child order (ECMA-376) for the elements this module inserts by hand.
TBLPR = _q(["w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual", "w:tblStyleRowBandSize",
            "w:tblStyleColBandSize", "w:tblW", "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders",
            "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"])
TRPR = _q(["w:cnfStyle", "w:divId", "w:gridBefore", "w:gridAfter", "w:wBefore", "w:wAfter", "w:cantSplit",
           "w:trHeight", "w:tblHeader", "w:tblCellSpacing", "w:jc", "w:hidden"])
TCPR = _q(["w:cnfStyle", "w:tcW", "w:gridSpan", "w:hMerge", "w:vMerge", "w:tcBorders", "w:shd", "w:noWrap",
           "w:tcMar", "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark"])
SIDES = _q(["w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"])
RPR = _q(["w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike",
          "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid",
          "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs",
          "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs",
          "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath"])


def _insert(parent, child, order):
    """Insert child before the first sibling that must follow it; replaces an existing same tag."""
    old = parent.find(child.tag)
    if old is not None:
        parent.replace(old, child)
        return child
    later = set(order[order.index(child.tag) + 1:])
    for sibling in parent:
        if sibling.tag in later:
            sibling.addprevious(child)
            return child
    parent.append(child)
    return child


def _el(tag, **attrs):
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(k.replace("_", ":", 1)), str(v))
    return el


def _dxa(mm: float) -> int:
    return int(round(mm / 25.4 * 1440))


class ReportWriter:
    def __init__(self, fonts: dict):
        self.f = fonts
        self.doc = Document()
        self._page()
        self._styles()

    # ---- document setup ---------------------------------------------------------------------
    def _page(self):
        s = self.doc.sections[0]
        s.orientation = WD_ORIENT.PORTRAIT
        s.page_width, s.page_height = Mm(B.PAGE_W_MM), Mm(B.PAGE_H_MM)
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Mm(B.MARGIN_MM)
        s.header_distance, s.footer_distance = Mm(B.HEADER_DISTANCE_MM), Mm(B.FOOTER_DISTANCE_MM)
        zoom = self.doc.settings.element.find(qn("w:zoom"))  # template omits the required percent
        if zoom is not None and zoom.get(qn("w:percent")) is None:
            zoom.set(qn("w:percent"), "100")

    def _fonts(self, rpr, family):
        rf = rpr.get_or_add_rFonts()
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            rf.attrib.pop(qn(a), None)
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(a), family)
        rf.set(qn("w:eastAsia"), self.f["cjk"])

    @staticmethod
    def _color(rpr, hex_color):
        c = rpr.find(qn("w:color"))
        if c is None:
            c = _insert(rpr, _el("w:color", w_val=hex_color), RPR)
        for a in ("w:themeColor", "w:themeShade", "w:themeTint"):
            c.attrib.pop(qn(a), None)
        c.set(qn("w:val"), hex_color)

    def _style(self, style, *, size, color, bold=None):
        rpr = style.element.get_or_add_rPr()
        self._fonts(rpr, self.f["regular"])
        style.font.size = Pt(size)
        if bold is not None:
            style.font.bold = bold
            style.font.italic = False
        self._color(rpr, color)

    def _styles(self):
        st = self.doc.styles
        defaults = st.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
        self._fonts(defaults, self.f["regular"])
        _insert(defaults, _el("w:lang", w_val="en-GB", w_eastAsia="zh-CN", w_bidi="ar-SA"), RPR)

        normal = st["Normal"]
        self._style(normal, size=B.SIZE_BODY, color=B.TEXT)
        pf = normal.paragraph_format
        pf.space_before, pf.space_after = Pt(0), Pt(B.SPACE_PARA_AFTER)
        pf.line_spacing = B.LINE_SPACING
        pf.widow_control = True

        for name, size, before, after in (("Heading 1", B.SIZE_TITLE, 0, B.SPACE_H1_AFTER),
                                          ("Heading 2", B.SIZE_H2, B.SPACE_H2_BEFORE, B.SPACE_H2_AFTER),
                                          ("Heading 3", B.SIZE_BODY, B.SPACE_H3_BEFORE, B.SPACE_H3_AFTER)):
            h = st[name]
            self._style(h, size=size, color=B.INK, bold=True)
            pf = h.paragraph_format
            pf.space_before, pf.space_after = Pt(before), Pt(after)
            pf.line_spacing = 1.2
            pf.keep_with_next = True
            pf.keep_together = True

        ln = st["List Number"]
        ln.paragraph_format.space_after = Pt(3)

        # The template's Header / Footer styles carry centre/right tabs for Letter paper; use our own.
        for name in ("Header", "Footer"):
            if name not in [s.name for s in st]:
                continue
            ppr = st[name].element.pPr
            if ppr is not None and ppr.find(qn("w:tabs")) is not None:
                ppr.remove(ppr.find(qn("w:tabs")))

    # ---- small building blocks ----------------------------------------------------------------
    def run(self, p, text, *, size=None, bold=False, medium=False, color=None):
        r = p.add_run(text)
        if size:
            r.font.size = Pt(size)
        if bold:
            r.font.bold = True
        if medium:
            self._fonts(r._r.get_or_add_rPr(), self.f["medium"])
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        return r

    def _field(self, p, instr, placeholder, **fmt):
        def char(kind):
            r = self.run(p, "", **fmt)
            r._r.append(_el("w:fldChar", w_fldCharType=kind))

        char("begin")
        r = self.run(p, "", **fmt)
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = f" {instr} "
        r._r.append(it)
        char("separate")
        self.run(p, placeholder, **fmt)
        char("end")

    @staticmethod
    def _par_format(p, *, before=0, after=0, spacing=None, keep_next=False, keep_lines=False):
        pf = p.paragraph_format
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        if spacing:
            pf.line_spacing = spacing
        if keep_next:
            pf.keep_with_next = True
        if keep_lines:
            pf.keep_together = True

    @staticmethod
    def _next_par(cell):
        first = cell.paragraphs[0]
        if len(cell.paragraphs) == 1 and not first.runs:
            return first
        return cell.add_paragraph()

    def cell_text(self, cell, text, *, size=None, bold=False, medium=False, color=None, before=0, after=0,
                  spacing=None, keep_next=False):
        p = self._next_par(cell)
        self._par_format(p, before=before, after=after, spacing=spacing, keep_next=keep_next)
        if text:
            self.run(p, text, size=size, bold=bold, medium=medium, color=color)
        return p

    def table(self, widths_mm, *, pad_x=0.0, pad_y=0.0, container=None):
        if container is None:
            t = self.doc.add_table(rows=0, cols=len(widths_mm))
        else:
            t = container.add_table(0, len(widths_mm), Mm(sum(widths_mm)))
        t.autofit = False
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        tbl = t._tbl
        tblpr = tbl.tblPr
        cols = [_dxa(w) for w in widths_mm]
        _insert(tblpr, _el("w:tblW", w_w=sum(cols), w_type="dxa"), TBLPR)
        # Compatibility mode 14 measures the indent to the cell text, so indent by the padding to put
        # the table edge (and the header fill) exactly on the content area.
        _insert(tblpr, _el("w:tblInd", w_w=int(pad_x * 20), w_type="dxa"), TBLPR)
        borders = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            borders.append(_el(f"w:{side}", w_val="nil"))
        _insert(tblpr, borders, TBLPR)
        _insert(tblpr, _el("w:tblLayout", w_type="fixed"), TBLPR)
        mar = OxmlElement("w:tblCellMar")
        for side, v in (("top", pad_y), ("left", pad_x), ("bottom", pad_y), ("right", pad_x)):
            mar.append(_el(f"w:{side}", w_w=int(v * 20), w_type="dxa"))
        _insert(tblpr, mar, TBLPR)
        _insert(tblpr, _el("w:tblLook", w_val="0000", w_firstRow="0", w_lastRow="0", w_firstColumn="0",
                           w_lastColumn="0", w_noHBand="1", w_noVBand="1"), TBLPR)
        for gc, w in zip(tbl.tblGrid.findall(qn("w:gridCol")), cols):
            gc.set(qn("w:w"), str(w))
        t.widths_mm = widths_mm
        return t

    @staticmethod
    def add_row(t):
        row = t.add_row()
        for c, w in zip(row.cells, t.widths_mm):
            c.width = Mm(w)
        return row

    @staticmethod
    def row_props(row, *, cant_split=False, header=False, min_height_mm=None):
        trpr = row._tr.get_or_add_trPr()
        if cant_split:
            _insert(trpr, OxmlElement("w:cantSplit"), TRPR)
        if header:
            _insert(trpr, OxmlElement("w:tblHeader"), TRPR)
        if min_height_mm:
            row.height = Mm(min_height_mm)
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST

    @staticmethod
    def shade(cell, fill):
        _insert(cell._tc.get_or_add_tcPr(), _el("w:shd", w_val="clear", w_color="auto", w_fill=fill), TCPR)

    @staticmethod
    def border(cell, side, color, width_pt):
        tcpr = cell._tc.get_or_add_tcPr()
        b = tcpr.find(qn("w:tcBorders"))
        if b is None:
            b = _insert(tcpr, OxmlElement("w:tcBorders"), TCPR)
        _insert(b, _el(f"w:{side}", w_val="single", w_sz=int(width_pt * 8), w_space=0, w_color=color), SIDES)

    @staticmethod
    def pad(cell, *, top=None, bottom=None, left=None, right=None):
        tcpr = cell._tc.get_or_add_tcPr()
        mar = tcpr.find(qn("w:tcMar"))
        if mar is None:
            mar = _insert(tcpr, OxmlElement("w:tcMar"), TCPR)
        for side, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
            if v is not None:
                _insert(mar, _el(f"w:{side}", w_w=int(v * 20), w_type="dxa"), SIDES)

    def keep_row_with_next(self, row):
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = True

    # ---- report sections ------------------------------------------------------------------------
    def cover(self, cover: dict, logo_dark: Path):
        """Page 1: ink-blue full-bleed background, reversed logo, title, end-user, facts at the foot."""
        s = self.doc.sections[0]
        s.different_first_page_header_footer = True

        # Background lives in the first-page header so it sits behind the header, body and footer text.
        hp = s.first_page_header.paragraphs[0]
        self._par_format(hp, spacing=1.0)
        bg = hp.add_run().add_picture(io.BytesIO(_solid_png(B.COVER_BG)), width=Mm(B.PAGE_W_MM + 2),
                                      height=Mm(B.PAGE_H_MM + 2))
        _anchor_behind(bg._inline, x_mm=-1, y_mm=-1, name="Cover background", shape_id=900)

        p = self.doc.add_paragraph()
        self._par_format(p, spacing=1.0)
        p.paragraph_format.tab_stops.add_tab_stop(Mm(B.CONTENT_W_MM), WD_TAB_ALIGNMENT.RIGHT)
        logo = p.add_run().add_picture(str(logo_dark), width=Mm(B.COVER_LOGO_WIDTH_MM))
        for side in ("distT", "distB", "distL", "distR"):  # LibreOffice adds 3.2 mm otherwise
            logo._inline.set(side, "0")
        logo._inline.docPr.set("descr", "Nocoly")
        logo._inline.docPr.set("name", "Nocoly logo")
        # Marking on the logo line, right-aligned and sitting on the logo's baseline.
        self.run(p, "\t" + B.CONFIDENTIAL, medium=True, color=B.COVER_TEXT)

        h = self.doc.add_heading("", level=1)
        pf = h.paragraph_format
        pf.space_before, pf.space_after = Pt(B.COVER_TITLE_BEFORE_PT), Pt(0)
        pf.line_spacing, pf.line_spacing_rule = Pt(B.SIZE_COVER_TITLE * 1.2), WD_LINE_SPACING.EXACTLY
        for i, line in enumerate(cover["title_lines"]):
            r = self.run(h, line, size=B.SIZE_COVER_TITLE, color=B.COVER_TEXT)
            if i < len(cover["title_lines"]) - 1:
                r.add_break()
        sub = self.doc.add_paragraph()
        self._par_format(sub, before=18, after=0, spacing=1.3)
        self.run(sub, cover["subtitle"], size=B.SIZE_COVER_SUB, color=B.COVER_TEXT)

        # Facts sit in the first-page footer, so they stay on the bottom margin whatever their count.
        footer = s.first_page_footer
        t = self.table([40, B.CONTENT_W_MM - 40], container=footer)
        for label, value in cover["meta"]:
            row = self.add_row(t)
            self.cell_text(row.cells[0], label, color=B.COVER_LABEL, after=5, spacing=1.3)
            self.cell_text(row.cells[1], value, color=B.COVER_TEXT, after=5, spacing=1.3)
        spacer = footer.paragraphs[0]            # a footer must end with a paragraph:
        footer._element.remove(spacer._p)        # move the empty one below the table and use it to
        footer._element.append(spacer._p)        # lift the facts from the footer line to the margin
        pf = spacer.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing, pf.line_spacing_rule = Mm(B.MARGIN_MM - B.FOOTER_DISTANCE_MM), WD_LINE_SPACING.EXACTLY

    def heading(self, text, level=2, *, new_page=False, before=None):
        h = self.doc.add_heading(text, level=level)
        if new_page:
            h.paragraph_format.page_break_before = True
            h.paragraph_format.space_before = Pt(0)
        if before is not None:
            h.paragraph_format.space_before = Pt(before)
        return h

    def paragraph(self, text, *, size=None, color=None, after=B.SPACE_PARA_AFTER):
        p = self.doc.add_paragraph()
        self._par_format(p, after=after, spacing=B.LINE_SPACING)
        self.run(p, text, size=size, color=color)
        return p

    def summary(self, paragraphs, attendees):
        for para in paragraphs:
            self.paragraph(para)
        if attendees:
            label = self.paragraph("Attendees", size=B.SIZE_SMALL, color=B.SECONDARY, after=0)
            self._par_format(label, before=3 if paragraphs else 0, spacing=1.3, keep_next=True)
            self.paragraph(attendees, after=0)

    def figures(self, figures, caption):
        col = B.CONTENT_W_MM / 4
        t = self.table([col] * 4, pad_x=0, pad_y=0)
        row = self.add_row(t)
        self.row_props(row, cant_split=True)
        for cell, (label, value) in zip(row.cells, figures):
            self.pad(cell, right=9)
            self.cell_text(cell, label, size=B.SIZE_SMALL, color=B.SECONDARY, spacing=1.3, keep_next=True)
            self.cell_text(cell, value, size=B.SIZE_FIGURE, medium=True, color=B.INK, before=3, spacing=1.05,
                           keep_next=True)
        p = self.paragraph(caption, size=B.SIZE_SMALL, color=B.SECONDARY, after=0)
        self._par_format(p, before=9, spacing=1.4)

    def spacer(self, mm: float):
        """An empty paragraph of an exact height: the adjustable gaps that let page 2 fill the page."""
        p = self.doc.add_paragraph()
        pf = p.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing, pf.line_spacing_rule = Mm(max(mm, 0.5)), WD_LINE_SPACING.EXACTLY
        return p

    def usage_bar(self, usage):
        """A 100 % stacked bar of the purchased man-days (brand blue ramp), then a one-line legend."""
        colours = {"used": B.BAR_USED, "current": B.BAR_CURRENT, "remaining": B.BAR_REMAINING}
        total = float(usage["total"])
        parts = [(k, float(v)) for k, v, _ in usage["segments"] if v > 0]
        widths = [max(v / total * B.CONTENT_W_MM, 1.5) for _, v in parts]
        widths[-1] = B.CONTENT_W_MM - sum(widths[:-1])  # absorb rounding so the bar is exactly full width
        t = self.table(widths, pad_x=0, pad_y=0)
        row = self.add_row(t)
        self.row_props(row, cant_split=True)
        row.height, row.height_rule = Mm(4.2), WD_ROW_HEIGHT_RULE.EXACTLY
        for cell, (kind, _) in zip(row.cells, parts):
            self.shade(cell, colours[kind])
            p = self.cell_text(cell, "", spacing=1.0)
            p.paragraph_format.line_spacing, p.paragraph_format.line_spacing_rule = Pt(1), WD_LINE_SPACING.EXACTLY

        legend = self.doc.add_paragraph()
        self._par_format(legend, before=6, after=0, spacing=1.3)
        for i, (kind, _, label) in enumerate(usage["segments"]):
            if i:
                self.run(legend, "      ")
            if kind != "remaining" or not usage["overrun"]:
                self.run(legend, "■ ", size=B.SIZE_SMALL, color=colours[kind])
            self.run(legend, label, size=B.SIZE_SMALL, color=B.SECONDARY)

    def by_person_table(self, rows):
        """Session outcome per person: Person | Enquiries | Solved | Follow-ups."""
        t = self.table([102, 24, 24, 24], pad_x=B.CELL_PAD_X, pad_y=0)
        head = self.add_row(t)
        self.row_props(head, cant_split=True, header=True)
        for i, (cell, text) in enumerate(zip(head.cells, ("Person", "Enquiries", "Solved", "Follow-ups"))):
            self.shade(cell, B.CLOUD)
            self.pad(cell, top=B.CELL_PAD_Y, bottom=B.CELL_PAD_Y)
            p = self.cell_text(cell, text, size=B.SIZE_SMALL, bold=True, color=B.TEXT, spacing=1.3, keep_next=True)
            if i:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for r in rows:
            row = self.add_row(t)
            self.row_props(row, cant_split=True)
            for c in row.cells:
                self.pad(c, top=5, bottom=5)
                self.border(c, "bottom", B.RULE, 0.5)
            # Name and role on their own lines, so long roles never wrap mid-phrase.
            self.cell_text(row.cells[0], r["label"], bold=True, color=B.INK, spacing=1.3)
            if r["meta"]:
                self.cell_text(row.cells[0], r["meta"], color=B.SECONDARY, spacing=1.3)
            for cell, value in zip(row.cells[1:], (r["enquiries"], r["solved"], r["open"])):
                self.cell_text(cell, value, spacing=1.3).alignment = WD_ALIGN_PARAGRAPH.RIGHT

    def statement(self, rows):
        """Man-day statement: Date | Entry | Man-day | Balance; this report's row in Medium."""
        t = self.table([40, 86, 24, 24], pad_x=B.CELL_PAD_X, pad_y=0)
        head = self.add_row(t)
        self.row_props(head, cant_split=True, header=True)
        for i, (cell, text) in enumerate(zip(head.cells, ("Date", "Entry", "Man-day", "Balance"))):
            self.shade(cell, B.CLOUD)
            self.pad(cell, top=B.CELL_PAD_Y, bottom=B.CELL_PAD_Y)
            p = self.cell_text(cell, text, size=B.SIZE_SMALL, bold=True, color=B.TEXT, spacing=1.3, keep_next=True)
            if i >= 2:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for r in rows:
            row = self.add_row(t)
            self.row_props(row, cant_split=True)
            for i, (cell, text) in enumerate(zip(row.cells, (r["date"], r["entry"], r["change"], r["balance"]))):
                self.pad(cell, top=5, bottom=5)
                self.border(cell, "bottom", B.RULE, 0.5)
                p = self.cell_text(cell, text, medium=r["current"], spacing=1.3)
                if i >= 2:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    def _header_row(self, t, labels, cells=None):
        head = self.add_row(t)
        self.row_props(head, cant_split=True, header=True)
        cells = cells(head) if cells else head.cells
        for cell, text in zip(cells, labels):
            self.shade(cell, B.CLOUD)
            self.pad(cell, top=B.CELL_PAD_Y, bottom=B.CELL_PAD_Y)
            self.cell_text(cell, text, size=B.SIZE_SMALL, bold=True, color=B.TEXT, spacing=1.3, keep_next=True)

    def enquiry_table(self, persons):
        """One table for the session: header once, a row per person, then Question n / Answer n rows,
        numbered from 1 again for each person. 26 mm fits "Question 10" in bold plus padding."""
        t = self.table([26, 112, 36], pad_x=B.CELL_PAD_X, pad_y=0)
        self._header_row(t, ("Enquiry", "Status"), cells=lambda r: (r.cells[0].merge(r.cells[1]), r.cells[2]))
        for person in persons:
            g = self.add_row(t)
            self.row_props(g, cant_split=True)
            cell = g.cells[0].merge(g.cells[2])
            self.pad(cell, top=12, bottom=0)
            p = self.cell_text(cell, "", keep_next=True)
            self.run(p, f"Person {person['index']} · {person['name']}", bold=True, color=B.INK)
            if person["meta"]:
                self.run(p, f"   {person['meta']}", color=B.SECONDARY)
            for k, it in enumerate(person["items"]):
                a = self.add_row(t)
                self.row_props(a, cant_split=True)
                for c in a.cells:
                    self.pad(c, top=6 if k == 0 else 9, bottom=2)
                self.cell_text(a.cells[0], f"Question {it['n']}", bold=True, color=B.INK, keep_next=True)
                for j, para in enumerate(it["question"]):
                    self.cell_text(a.cells[1], para, medium=True, after=0 if j == len(it["question"]) - 1 else 4,
                                   keep_next=True)
                self.cell_text(a.cells[2], "", keep_next=True)

                b = self.add_row(t)
                self.row_props(b, cant_split=sum(len(x) for x in it["answer"]) <= 1500)
                for c in b.cells:
                    self.pad(c, top=3, bottom=9)
                    self.border(c, "bottom", B.RULE, 0.5)
                self.cell_text(b.cells[0], f"Answer {it['n']}", bold=True, color=B.INK)
                for j, para in enumerate(it["answer"]):
                    self.cell_text(b.cells[1], para, after=0 if j == len(it["answer"]) - 1 else 4)
                self.cell_text(b.cells[2], it["status"], medium=True)
                if it["ticket"]:
                    self.cell_text(b.cells[2], it["ticket"], size=B.SIZE_SMALL, color=B.SECONDARY, before=2)

    def follow_up_table(self, rows):
        # Ref fits "Question 10"; Due fits "30 September 2026" (33 mm in Inter 10 pt) on one line.
        t = self.table([26, 70, 40, 38], pad_x=B.CELL_PAD_X, pad_y=0)
        self._header_row(t, ("Ref.", "Action", "Owner", "Due"))
        for r in rows:
            row = self.add_row(t)
            self.row_props(row, cant_split=True)
            for c in row.cells:
                self.pad(c, top=9, bottom=9)
                self.border(c, "bottom", B.RULE, 0.5)
            self.cell_text(row.cells[0], f"Person {r['person']}", bold=True, color=B.INK)
            self.cell_text(row.cells[0], f"Question {r['q']}")
            self.cell_text(row.cells[1], r["action"])
            self.cell_text(row.cells[2], r["owner"])
            self.cell_text(row.cells[3], r["due"])

    def numbered(self, items):
        for i, text in enumerate(items):
            p = self.doc.add_paragraph(style="List Number")
            self._par_format(p, after=3, spacing=B.LINE_SPACING, keep_next=i < len(items) - 1)
            self.run(p, text)

    def sign_off(self, signers):
        gap = 6
        col = (B.CONTENT_W_MM - 2 * gap) / 3
        t = self.table([col, gap, col, gap, col], pad_x=0, pad_y=0)
        cols = (0, 2, 4)

        head = self.add_row(t)
        self.row_props(head, cant_split=True)
        for i, s in zip(cols, signers):
            self.cell_text(head.cells[i], s["role"], bold=True, color=B.INK, spacing=1.3)
            self.cell_text(head.cells[i], s["company"], spacing=1.3)

        sign = self.add_row(t)
        self.row_props(sign, cant_split=True, min_height_mm=20)
        for i in cols:
            self.border(sign.cells[i], "bottom", B.SIGN_LINE, 0.75)
            self.cell_text(sign.cells[i], "")

        for label, key in (("Name", "name"), ("Designation", "designation"), ("Date", None)):
            row = self.add_row(t)  # no rule under the fields: only the signature line is drawn
            self.row_props(row, cant_split=True, min_height_mm=8)
            for i, s in zip(cols, signers):
                cell = row.cells[i]
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.BOTTOM
                self.pad(cell, bottom=2)
                p = self.cell_text(cell, "", spacing=1.2)
                p.paragraph_format.tab_stops.add_tab_stop(Mm(20), WD_TAB_ALIGNMENT.LEFT)
                self.run(p, label, size=B.SIZE_SMALL, color=B.SECONDARY)
                value = s.get(key) if key else ""
                if value:
                    self.run(p, "\t" + value)
        rows = t.rows
        for r in rows[:-1]:
            self.keep_row_with_next(r)

    def marking_header(self, text):
        """Inner pages: the confidentiality marking at the top right, like on the cover."""
        p = self.doc.sections[0].header.paragraphs[0]
        self._par_format(p, spacing=1.2)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        self.run(p, text, size=B.SIZE_SMALL, medium=True, color=B.INK)

    def footer(self, text):
        p = self.doc.sections[0].footer.paragraphs[0]
        self._par_format(p, spacing=1.2)
        p.paragraph_format.tab_stops.add_tab_stop(Mm(B.CONTENT_W_MM), WD_TAB_ALIGNMENT.RIGHT)
        fmt = {"size": B.SIZE_SMALL, "color": B.SECONDARY}
        self.run(p, text + "\tPage ", **fmt)
        self._field(p, "PAGE", "1", **fmt)
        self.run(p, " of ", **fmt)
        self._field(p, "NUMPAGES", "1", **fmt)

    def properties(self, model):
        cp = self.doc.core_properties
        now = dt.datetime.now().replace(microsecond=0)
        cp.title = f"{model['title']} {model['report_no']}"
        cp.subject = "Remote technical support session"
        cp.author = cp.last_modified_by = "Nocoly Sdn. Bhd."
        cp.keywords = model["report_no"]
        cp.category = model["confidential"]
        cp.comments = ""
        cp.created = cp.modified = now
        cp.revision = 1

    def save(self, path: Path):
        self.doc.save(str(path))


def page2_gaps(extra_mm: float, present: set) -> dict:
    """Base gaps on page 2 plus a share of the free space measured on a first render; the shares are
    spread over the gaps this report actually has, so none of the free space is lost."""
    weight = sum(B.PAGE2_FILL_WEIGHTS[k] for k in present) or 1
    return {k: v + (extra_mm * B.PAGE2_FILL_WEIGHTS[k] / weight if k in present else 0)
            for k, v in B.PAGE2_GAPS_MM.items()}


def write_report(model: dict, fonts: dict, logo_dark: Path, path: Path, *, embed=True, page2_extra_mm=0.0,
                 compact=False) -> Path:
    """compact=True drops the by-person table and shortens the statement when page 2 would overflow."""
    w = ReportWriter(fonts)
    w.cover(model["cover"], logo_dark)

    # Page 2 (one full page): the man-day numbers with their statement, then the session outcome.
    by_person = model["by_person"] if not compact else []
    narrative = bool(model["summary"] or model["attendees"])
    present = {"statement", "session"} | ({"bar"} if model["usage"] else set()) | (
        {"narrative"} if by_person or narrative else set())
    gaps = page2_gaps(page2_extra_mm, present)
    w.heading("Man-day Summary", new_page=True)
    w.figures(model["figures"], model["caption"])
    if model["usage"]:
        w.spacer(gaps["bar"])
        w.usage_bar(model["usage"])
    w.spacer(gaps["statement"])
    w.heading("Man-day Statement", level=3)
    w.statement(model["statement_compact"] if compact else model["statement"])
    w.spacer(gaps["session"])
    w.heading("Session Summary")
    w.figures(model["outcomes"], model["outcome_caption"])
    if by_person:
        w.spacer(gaps["narrative"] / (2 if narrative else 1))
        w.by_person_table(by_person)
    if narrative:
        w.spacer(gaps["narrative"] / (2 if by_person else 1))
        w.summary(model["summary"], model["attendees"])

    # Page 3 onwards: the session record, then the sign-off.
    w.heading("Session Record", new_page=True)
    w.heading("Person Enquiries", level=3, before=0)
    w.enquiry_table(model["persons"])
    if model["follow_ups"]:
        w.heading("Follow-up Actions", level=3)
        w.follow_up_table(model["follow_ups"])
    if model["next_steps"]:
        w.heading("Next Steps", level=3)
        w.numbered(model["next_steps"])

    w.heading("Sign-off")
    w.sign_off(model["signers"])
    w.marking_header(model["confidential"])
    w.footer(model["footer"])
    w.properties(model)
    w.save(path)
    if embed:
        f = fonts["files"]
        embed_fonts(path, [(fonts["regular"], "Regular", f["regular"]), (fonts["regular"], "Bold", f["bold"]),
                           (fonts["medium"], "Regular", f["medium"])])
    return path


# ---- font embedding (ECMA-376 Part 1, 17.8.1 obfuscated TrueType) ---------------------------------
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
FONT_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
ODTTF = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
FONT_CHILDREN = ["altName", "panose1", "charset", "family", "notTrueType", "pitch", "sig", "embedRegular",
                 "embedBold", "embedItalic", "embedBoldItalic"]
SETTINGS_BEFORE = {"writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
                   "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
                   "printFractionalCharacterWidth", "printFormsData"}


def _w(tag):
    return f"{{{W_NS}}}{tag}"


def _solid_png(hex_color: str, size: int = 16) -> bytes:
    """A tiny opaque PNG of one colour, stretched over the cover page."""
    r, g, b = (int(hex_color[i:i + 2], 16) for i in (0, 2, 4))
    raw = b"".join(b"\x00" + bytes((r, g, b)) * size for _ in range(size))

    def chunk(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data) & 0xFFFFFFFF)

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def _anchor_behind(inline, *, x_mm: float, y_mm: float, name: str, shape_id: int) -> None:
    """Turn an inline picture into one anchored to the page, behind text, without text wrapping."""
    anchor = OxmlElement("wp:anchor")
    for k, v in (("distT", "0"), ("distB", "0"), ("distL", "0"), ("distR", "0"), ("simplePos", "0"),
                 ("relativeHeight", "0"), ("behindDoc", "1"), ("locked", "1"), ("layoutInCell", "1"),
                 ("allowOverlap", "1")):
        anchor.set(k, v)
    simple = OxmlElement("wp:simplePos")
    simple.set("x", "0")
    simple.set("y", "0")
    anchor.append(simple)
    for tag, offset in (("wp:positionH", x_mm), ("wp:positionV", y_mm)):
        pos = OxmlElement(tag)
        pos.set("relativeFrom", "page")
        off = OxmlElement("wp:posOffset")
        off.text = str(int(Mm(offset)))
        pos.append(off)
        anchor.append(pos)
    anchor.append(inline.find(qn("wp:extent")))
    effect = OxmlElement("wp:effectExtent")
    for side in ("l", "t", "r", "b"):
        effect.set(side, "0")
    anchor.append(effect)
    anchor.append(OxmlElement("wp:wrapNone"))
    doc_pr = inline.find(qn("wp:docPr"))
    doc_pr.set("id", str(shape_id))
    doc_pr.set("name", name)
    anchor.append(doc_pr)
    frame = inline.find(qn("wp:cNvGraphicFramePr"))
    anchor.append(frame if frame is not None else OxmlElement("wp:cNvGraphicFramePr"))
    anchor.append(inline.find(qn("a:graphic")))
    inline.getparent().replace(inline, anchor)


def _obfuscate(data: bytes, key: uuid.UUID) -> bytes:
    k = bytes.fromhex(key.hex)[::-1]
    return bytes(b ^ k[i % 16] for i, b in enumerate(data[:32])) + data[32:]


def _with_r_namespace(root):
    if R_NS in root.nsmap.values():
        return root
    nsmap = dict(root.nsmap)
    nsmap["r"] = R_NS
    new = etree.Element(root.tag, nsmap=nsmap, attrib=dict(root.attrib))
    new.extend(list(root))
    return new


def embed_fonts(docx_path: Path, faces: list[tuple[str, str, Path]]) -> None:
    """faces: (Word family name, 'Regular' | 'Bold', font file). Keeps the DOCX portable."""
    with zipfile.ZipFile(docx_path) as z:
        names = [i.filename for i in z.infolist() if not i.is_dir()]
        parts = {n: z.read(n) for n in names}

    ft = _with_r_namespace(etree.fromstring(parts["word/fontTable.xml"]))
    rels_name = "word/_rels/fontTable.xml.rels"
    rels = (etree.fromstring(parts[rels_name]) if rels_name in parts
            else etree.Element(f"{{{PKG_NS}}}Relationships", nsmap={None: PKG_NS}))
    for i, (family, slot, file) in enumerate(faces, 1):
        key = uuid.uuid4()
        target = f"fonts/font{i}.odttf"
        parts[f"word/{target}"] = _obfuscate(Path(file).read_bytes(), key)
        names.append(f"word/{target}")
        rid = f"rIdFont{i}"
        etree.SubElement(rels, f"{{{PKG_NS}}}Relationship", Id=rid, Type=FONT_REL, Target=target)
        font = next((f for f in ft.findall(_w("font")) if f.get(_w("name")) == family), None)
        if font is None:
            font = etree.SubElement(ft, _w("font"))
            font.set(_w("name"), family)
            for tag, val in (("charset", "00"), ("family", "swiss"), ("pitch", "variable")):
                etree.SubElement(font, _w(tag)).set(_w("val"), val)
        embed = etree.Element(_w(f"embed{slot}"))
        embed.set(f"{{{R_NS}}}id", rid)
        embed.set(_w("fontKey"), "{" + str(key).upper() + "}")
        later = set(FONT_CHILDREN[FONT_CHILDREN.index(f"embed{slot}") + 1:])
        anchor = next((c for c in font if etree.QName(c).localname in later), None)
        if anchor is not None:
            anchor.addprevious(embed)
        else:
            font.append(embed)
    parts["word/fontTable.xml"] = etree.tostring(ft, xml_declaration=True, encoding="UTF-8", standalone=True)
    if rels_name not in parts:
        names.append(rels_name)
    parts[rels_name] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)

    ct = etree.fromstring(parts["[Content_Types].xml"])
    if not any(d.get("Extension") == "odttf" for d in ct.findall(f"{{{CT_NS}}}Default")):
        d = etree.Element(f"{{{CT_NS}}}Default", Extension="odttf", ContentType=ODTTF)
        ct.insert(0, d)
    parts["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)

    st = etree.fromstring(parts["word/settings.xml"])
    if st.find(_w("embedTrueTypeFonts")) is None:
        anchor = next((c for c in st if etree.QName(c).localname not in SETTINGS_BEFORE), None)
        el = etree.Element(_w("embedTrueTypeFonts"))
        if anchor is not None:
            anchor.addprevious(el)
        else:
            st.append(el)
    parts["word/settings.xml"] = etree.tostring(st, xml_declaration=True, encoding="UTF-8", standalone=True)

    tmp = docx_path.with_name(docx_path.name + ".tmp")
    order = ["[Content_Types].xml"] + [n for n in names if n != "[Content_Types].xml"]
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in dict.fromkeys(order):
            z.writestr(n, parts[n])
    tmp.replace(docx_path)
