#!/usr/bin/env python3
"""Build a formal A4 Word report (Thai or English) from a JSON spec, laid out like one typed in Word.

Usage: python3 build_report.py spec.json [more.json ...] out.docx [--font "TH Sarabun New"]
Later spec files add their sections after the earlier ones and set any other field they carry.
Needs python-docx (pip install python-docx).
"""
import argparse
import json
import sys

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

INK = RGBColor(0, 0, 0)
HEADER_FILL = "E7E6E6"
RULE = "000000"
BODY = 16
SMALL = 14


def set_font(run_or_style, font, size=None, bold=None, color=None):
    target = run_or_style.font
    target.name = font
    if size:
        target.size = Pt(size)
    if bold is not None:
        target.bold = bold
    if color is not None:
        target.color.rgb = color
    element = run_or_style.element if hasattr(run_or_style, "element") else run_or_style._element
    rpr = element.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = OxmlElement("w:rFonts")
        rpr.append(fonts)
    for key in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(key), font)
    for key in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        fonts.attrib.pop(qn(key), None)
    if size:
        cs = rpr.find(qn("w:szCs"))
        if cs is None:
            cs = OxmlElement("w:szCs")
            rpr.append(cs)
        cs.set(qn("w:val"), str(int(size * 2)))
    if bold:
        if rpr.find(qn("w:bCs")) is None:
            rpr.append(OxmlElement("w:bCs"))


def shade(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def cell_margins(table, top=20, bottom=20, side=100):
    tblpr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for name, value in (("top", top), ("bottom", bottom), ("left", side), ("right", side)):
        node = OxmlElement(f"w:{name}")
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tblpr.append(mar)


def grid(table):
    """Thin black lines on every edge, like a table typed in Word."""
    tblpr = table._tbl.tblPr
    node = OxmlElement("w:tblBorders")
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:color"), RULE)
        node.append(el)
    tblpr.append(node)


def fix_widths(table, widths_cm):
    tblpr = table._tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblpr.append(layout)
    tblw = tblpr.find(qn("w:tblW"))
    if tblw is None:
        tblw = OxmlElement("w:tblW")
        tblpr.append(tblw)
    tblw.set(qn("w:type"), "dxa")
    tblw.set(qn("w:w"), str(int(sum(widths_cm) * 567)))
    for col, width in zip(table._tbl.tblGrid.findall(qn("w:gridCol")), widths_cm):
        col.set(qn("w:w"), str(int(width * 567)))
    for row in table.rows:
        for cell, width in zip(row.cells, widths_cm):
            cell.width = Cm(width)


def tight(p):
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0


def keep_row_together(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def repeat_header(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def paragraph(doc, text, font, size=BODY, bold=False, align=None, after=0, indent=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.0
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.25)
    if align is not None:
        p.alignment = align
    add_runs(p, text, font, size, bold)
    return p


def add_runs(p, text, font, size, bold=False):
    # **bold** spans inside text.
    for index, part in enumerate(str(text).split("**")):
        if part:
            set_font(p.add_run(part), font, size, bold or index % 2 == 1, INK)


def heading(doc, text, font):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    set_font(p.add_run(text), font, BODY, True, INK)


def is_number(text):
    t = str(text).strip().replace(",", "").replace("%", "").replace("x", "").replace("+", "")
    t = t.replace("−", "-").replace("(", "-").replace(")", "")
    try:
        float(t)
        return True
    except ValueError:
        return False


def table(doc, block, font, width_cm):
    columns = block["columns"]
    rows = block["rows"]
    count = len(columns)
    first = block.get("first_col_ratio", 0.42 if count > 2 else 0.6)
    widths = [width_cm * first] + [width_cm * (1 - first) / (count - 1)] * (count - 1)
    t = doc.add_table(rows=1, cols=count)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    grid(t)
    cell_margins(t)
    bold_rows = set(block.get("bold_rows", []))
    for i, name in enumerate(columns):
        cell = t.rows[0].cells[i]
        shade(cell, HEADER_FILL)
        p = cell.paragraphs[0]
        tight(p)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(p.add_run(str(name)), font, SMALL, True, INK)
    repeat_header(t.rows[0])
    for r, values in enumerate(rows):
        row = t.add_row()
        keep_row_together(row)
        for i, value in enumerate(values):
            p = row.cells[i].paragraphs[0]
            tight(p)
            if i == 0:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif is_number(value):
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            set_font(p.add_run(str(value)), font, SMALL, r in bold_rows, INK)
    fix_widths(t, widths)
    # A short table stays on one page with its heading.
    if len(rows) <= 15:
        for row in t.rows[:-1]:
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next = True
    if block.get("note"):
        note = block["note"]
        if not note.startswith("หมายเหตุ") and not note.lower().startswith("note"):
            note = "หมายเหตุ: " + note
        paragraph(doc, note, font, SMALL, after=6).paragraph_format.space_before = Pt(2)
    else:
        doc.add_paragraph().paragraph_format.space_after = Pt(0)


def kpis(doc, items, font, width_cm):
    """Key numbers as one plain table: labels on top, figures and change below."""
    block = {
        "columns": [item["label"] for item in items],
        "rows": [[f'{item["value"]} ({item["change"]})' if item.get("change") else item["value"] for item in items]],
        "first_col_ratio": 1 / len(items),
    }
    table(doc, block, font, width_cm)
    for cell in doc.tables[-1].rows[1].cells:
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER


def bullets(doc, items, font):
    for item in items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.75)
        p.paragraph_format.first_line_indent = Cm(-0.5)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        set_font(p.add_run("-\t"), font, BODY, False, INK)
        p.paragraph_format.tab_stops.add_tab_stop(Cm(1.75))
        add_runs(p, item, font, BODY)


def numbered(doc, items, font):
    for index, item in enumerate(items, 1):
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(1.85)
        p.paragraph_format.first_line_indent = Cm(-0.6)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.tab_stops.add_tab_stop(Cm(1.85))
        set_font(p.add_run(f"({index})\t"), font, BODY, False, INK)
        add_runs(p, item, font, BODY)


def page_number(section, font):
    """Page number at the top center as - 2 -, left off the first page."""
    section.different_first_page_header_footer = True
    p = section.header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run("- "), font, BODY, False, INK)
    run = p.add_run()
    set_font(run, font, BODY, False, INK)
    for kind, value in (("begin", None), (None, "PAGE"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = value
        run._r.append(el)
    set_font(p.add_run(" -"), font, BODY, False, INK)


def memo(doc, block, font):
    for label, key in (("เรื่อง", "subject"), ("เรียน", "to"), ("สิ่งที่ส่งมาด้วย", "attachments")):
        if block.get(key):
            p = paragraph(doc, "", font, after=3)
            set_font(p.add_run(label), font, BODY, True, INK)
            set_font(p.add_run("  " + block[key]), font, BODY, False, INK)


def signature(doc, block, font, width_cm):
    doc.add_paragraph()
    lines = ["(ลงชื่อ) ................................................"]
    if block.get("name"):
        lines.append(f'({block["name"]})')
    for key in ("position", "date"):
        if block.get(key):
            lines.append(block[key])
    for line in lines:
        p = paragraph(doc, line, font, align=WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.left_indent = Cm(width_cm / 2)
        p.paragraph_format.keep_with_next = True


def build(spec, out, font):
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin, section.right_margin = Cm(3), Cm(2)
    section.top_margin, section.bottom_margin = Cm(2.5), Cm(2)
    section.header_distance = Cm(1.2)
    width = 21 - 5
    normal = doc.styles["Normal"]
    set_font(normal, font, BODY, None, INK)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    doc.core_properties.title = spec.get("title", "")
    doc.core_properties.author = spec.get("author", "")

    center = WD_ALIGN_PARAGRAPH.CENTER
    paragraph(doc, spec["title"], font, 20, bold=True, align=center)
    if spec.get("eyebrow"):
        paragraph(doc, spec["eyebrow"], font, 18, bold=True, align=center)
    if spec.get("subtitle"):
        paragraph(doc, spec["subtitle"], font, align=center)
    if spec.get("meta"):
        paragraph(doc, spec["meta"], font, SMALL, align=center)
    doc.add_paragraph()
    if spec.get("memo"):
        memo(doc, spec["memo"], font)
    if spec.get("kpis"):
        kpis(doc, spec["kpis"], font, width)

    for block in spec.get("sections", []):
        if block.get("heading"):
            heading(doc, block["heading"], font)
        for part in block.get("content", []):
            kind = part.get("type")
            if kind == "text":
                paragraph(doc, part["text"], font, after=3, indent=True)
            elif kind == "bullets":
                bullets(doc, part["items"], font)
            elif kind == "numbered":
                numbered(doc, part["items"], font)
            elif kind == "table":
                table(doc, part, font, width)
            elif kind == "kpis":
                kpis(doc, part["items"], font, width)
            else:
                sys.exit(f"Unknown content type: {kind}")

    if spec.get("source"):
        source = spec["source"]
        if not source.startswith("ที่มา") and not source.lower().startswith("source"):
            source = "ที่มา: " + source
        paragraph(doc, source, font, SMALL).paragraph_format.space_before = Pt(12)
    if spec.get("signature"):
        signature(doc, spec["signature"], font, width)
    page_number(section, font)
    doc.save(out)


def load(paths):
    spec = {}
    sections = []
    for path in paths:
        with open(path, encoding="utf-8") as handle:
            part = json.load(handle)
        sections += part.pop("sections", [])
        spec.update(part)
    spec["sections"] = sections
    return spec


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("specs", nargs="+", metavar="spec")
    parser.add_argument("out")
    parser.add_argument("--font", default="TH Sarabun New")
    args = parser.parse_args()
    build(load(args.specs), args.out, args.font)
    print(args.out)


if __name__ == "__main__":
    main()
