#!/usr/bin/env python3
"""Build a clean A4 Word report (Thai or English) from a JSON spec.

Usage: python3 build_report.py spec.json out.docx [--font Tahoma]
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

INK = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x6B, 0x72, 0x80)
ACCENT = RGBColor(0x0F, 0x76, 0x6E)
GOOD = RGBColor(0x15, 0x80, 0x3D)
BAD = RGBColor(0xB9, 0x1C, 0x1C)
HEADER_FILL = "0F766E"
STRIPE_FILL = "F3F4F6"
KPI_FILL = "F0FDFA"
RULE = "D1D5DB"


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


def cell_margins(table, top=60, bottom=60, side=100):
    tblpr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for name, value in (("top", top), ("bottom", bottom), ("left", side), ("right", side)):
        node = OxmlElement(f"w:{name}")
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tblpr.append(mar)


def borders(table, color=RULE, inside=True):
    tblpr = table._tbl.tblPr
    node = OxmlElement("w:tblBorders")
    edges = ["top", "bottom"] + (["insideH"] if inside else [])
    for edge in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        el = OxmlElement(f"w:{edge}")
        if edge in edges:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:color"), color)
        else:
            el.set(qn("w:val"), "nil")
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
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))


def repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:tblHeader"))


def paragraph(doc, text, font, size=10.5, color=INK, bold=False, italic=False, align=None, after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.15
    if align:
        p.alignment = align
    add_runs(p, text, font, size, color, bold, italic)
    return p


def add_runs(p, text, font, size, color, bold=False, italic=False):
    # **bold** spans inside text.
    parts = str(text).split("**")
    for index, part in enumerate(parts):
        if not part:
            continue
        run = p.add_run(part)
        set_font(run, font, size, bold or index % 2 == 1, color)
        run.italic = italic


def heading(doc, text, font):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    set_font(run, font, 13, True, ACCENT)
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), HEADER_FILL)
    pbdr.append(bottom)
    p._p.get_or_add_pPr().append(pbdr)


def change_color(text):
    t = str(text).strip()
    if t.startswith("+"):
        return GOOD
    if t.startswith("-") or t.startswith("−"):
        return BAD
    return INK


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
    borders(t)
    cell_margins(t, 50, 50, 110)
    bold_rows = set(block.get("bold_rows", []))
    color_cols = set(block.get("change_cols", []))
    for i, name in enumerate(columns):
        cell = t.rows[0].cells[i]
        cell.width = Cm(widths[i])
        shade(cell, HEADER_FILL)
        p = cell.paragraphs[0]
        tight(p)
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if i == 0 else WD_ALIGN_PARAGRAPH.RIGHT
        set_font(p.add_run(str(name)), font, 9.5, True, RGBColor(0xFF, 0xFF, 0xFF))
    repeat_header(t.rows[0])
    for r, values in enumerate(rows):
        row = t.add_row()
        keep_row_together(row)
        for i, value in enumerate(values):
            cell = row.cells[i]
            cell.width = Cm(widths[i])
            if r % 2 == 1:
                shade(cell, STRIPE_FILL)
            p = cell.paragraphs[0]
            tight(p)
            numeric = i > 0 and is_number(value)
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if numeric or i > 0 else WD_ALIGN_PARAGRAPH.LEFT
            color = change_color(value) if i in color_cols else INK
            set_font(p.add_run(str(value)), font, 9.5, r in bold_rows, color)
    fix_widths(t, widths)
    # A short table stays on one page with its heading.
    if len(rows) <= 15:
        for row in t.rows[:-1]:
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next = True
    if block.get("note"):
        paragraph(doc, block["note"], font, 8.5, MUTED, italic=True, after=6).paragraph_format.space_before = Pt(3)
    else:
        doc.add_paragraph().paragraph_format.space_after = Pt(2)


def kpis(doc, items, font, width_cm):
    count = len(items)
    t = doc.add_table(rows=1, cols=count)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    borders(t, color="FFFFFF", inside=False)
    cell_margins(t, 120, 120, 140)
    fix_widths(t, [width_cm / count] * count)
    for i, item in enumerate(items):
        cell = t.rows[0].cells[i]
        cell.width = Cm(width_cm / count)
        shade(cell, KPI_FILL)
        p = cell.paragraphs[0]
        tight(p)
        set_font(p.add_run(item["label"]), font, 8.5, False, MUTED)
        p = cell.add_paragraph()
        tight(p)
        p.paragraph_format.space_before = Pt(2)
        set_font(p.add_run(item["value"]), font, 16, True, INK)
        if item.get("change"):
            p = cell.add_paragraph()
            tight(p)
            set_font(p.add_run(item["change"]), font, 8.5, True, change_color(item["change"]))
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def bullets(doc, items, font):
    for item in items:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.6)
        p.paragraph_format.first_line_indent = Cm(-0.4)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        set_font(p.add_run("•  "), font, 10.5, True, ACCENT)
        add_runs(p, item, font, 10.5, INK)


def footer(section, text, font):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(p.add_run(text + "   |   หน้า "), font, 8, False, MUTED)
    run = p.add_run()
    set_font(run, font, 8, False, MUTED)
    for kind, value in (("begin", None), (None, "PAGE"), ("end", None)):
        if kind:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        else:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = value
        run._r.append(el)


def build(spec, out, font):
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin"):
        setattr(section, side, Cm(2))
    section.top_margin, section.bottom_margin = Cm(1.8), Cm(1.8)
    width = 21 - 4
    normal = doc.styles["Normal"]
    set_font(normal, font, 10.5, None, INK)
    normal.paragraph_format.space_after = Pt(4)
    doc.core_properties.title = spec.get("title", "")

    if spec.get("eyebrow"):
        paragraph(doc, spec["eyebrow"].upper(), font, 9, ACCENT, bold=True, after=2)
    paragraph(doc, spec["title"], font, 22, INK, bold=True, after=2)
    if spec.get("subtitle"):
        paragraph(doc, spec["subtitle"], font, 12, MUTED, after=2)
    if spec.get("meta"):
        paragraph(doc, spec["meta"], font, 9, MUTED, after=10)
    if spec.get("kpis"):
        kpis(doc, spec["kpis"], font, width)

    for block in spec.get("sections", []):
        if block.get("heading"):
            heading(doc, block["heading"], font)
        for part in block.get("content", []):
            kind = part.get("type")
            if kind == "text":
                paragraph(doc, part["text"], font)
            elif kind == "bullets":
                bullets(doc, part["items"], font)
            elif kind == "table":
                table(doc, part, font, width)
            elif kind == "kpis":
                kpis(doc, part["items"], font, width)
            else:
                sys.exit(f"Unknown content type: {kind}")

    if spec.get("source"):
        p = paragraph(doc, spec["source"], font, 8.5, MUTED, italic=True)
        p.paragraph_format.space_before = Pt(12)
    footer(section, spec.get("footer", spec["title"]), font)
    doc.save(out)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("spec")
    parser.add_argument("out")
    parser.add_argument("--font", default="Tahoma")
    args = parser.parse_args()
    with open(args.spec, encoding="utf-8") as handle:
        spec = json.load(handle)
    build(spec, args.out, args.font)
    print(args.out)


if __name__ == "__main__":
    main()
