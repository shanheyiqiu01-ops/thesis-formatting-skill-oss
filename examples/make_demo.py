"""Create a purely synthetic DOCX for exercising the audit; not a publication template."""
from pathlib import Path
import argparse
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def node(tag, **attrs):
    element = OxmlElement(tag)
    for key, value in attrs.items():
        element.set(qn("w:" + key), str(value))
    return element


def field(p, instruction, display, *, bookmark=None, number=1):
    if bookmark:
        p._p.append(node("w:bookmarkStart", id=number, name=bookmark))
    f = node("w:fldSimple", instr=instruction)
    run = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = display
    run.append(t)
    f.append(run)
    p._p.append(f)
    if bookmark:
        p._p.append(node("w:bookmarkEnd", id=number))


def make_demo(destination: Path, *, broken=False):
    doc = Document()
    doc.add_heading("thesis-formatting-skill synthetic example", level=1)
    p = doc.add_paragraph("Editable example variable: ")
    m = OxmlElement("m:oMath")
    r = OxmlElement("m:r")
    t = OxmlElement("m:t")
    t.text = "x"
    r.append(t)
    m.append(r)
    p._p.append(m)
    caption = doc.add_paragraph("表1-")
    field(caption, "SEQ Table \\r 1", "1", bookmark="tab_1_1")
    table = doc.add_table(rows=2, cols=2)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
        borders.append(node("w:" + edge, val="single" if edge in ("top", "bottom") else "nil", sz=8))
    table._tbl.tblPr.append(borders)
    table.rows[0]._tr.get_or_add_trPr().append(node("w:tblHeader", val="true"))
    for i, label in enumerate(("Method", "Value")):
        c = table.cell(0, i)
        c.text = label
        b = OxmlElement("w:tcBorders")
        b.append(node("w:bottom", val="single", sz=4))
        c._tc.get_or_add_tcPr().append(b)
    table.cell(1, 0).text = "Synthetic"
    table.cell(1, 1).text = "1"
    p = doc.add_paragraph("See table ")
    field(p, "REF missing" if broken else "REF tab_1_1 \\h", "1")
    doc.save(destination)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output", type=Path)
    parser.add_argument("--broken", action="store_true")
    args = parser.parse_args()
    if args.output.exists():
        parser.error("output already exists")
    make_demo(args.output, broken=args.broken)
