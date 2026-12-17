"""Документ на фирменном бланке МОСГЛАВСБЫТ с печатью.
make(blank_docx, out_docx, build) — build(doc, anchor) добавляет содержимое перед строкой с печатью.
Шапка (абзац 0) и абзац с печатью/подписью (последний с картинкой) сохраняются, остальное удаляется."""
import copy
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

def make(blank, out, build):
    d = Document(blank)
    P = d.paragraphs
    stamp = [p for p in P if p._p.xpath('.//w:drawing|.//w:pict')][-1]
    for p in P[1:]:
        if p._p is not stamp._p:
            p._p.getparent().remove(p._p)
    build(d, stamp)
    d.save(out)

def para(d, anchor, text='', bold=False, size=11, align=None, space_after=4):
    p = anchor.insert_paragraph_before('')
    r = p.add_run(text); r.bold = bold; r.font.size = Pt(size); r.font.name = 'Times New Roman'
    p.paragraph_format.space_after = Pt(space_after)
    if align == 'c': p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if align == 'r': p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    if align == 'j': p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p

def table(d, anchor, header, rows, widths=None, size=9):
    t = d.add_table(rows=1, cols=len(header)); t.style = 'Table Grid'
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]; c.text = ''; r = c.paragraphs[0].add_run(h); r.bold = True; r.font.size = Pt(size)
    for row in rows:
        cs = t.add_row().cells
        for i, v in enumerate(row):
            cs[i].text = ''; r = cs[i].paragraphs[0].add_run(str(v)); r.font.size = Pt(size)
    if widths:
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        t.autofit = False
        tblPr = t._tbl.tblPr
        lay = OxmlElement('w:tblLayout'); lay.set(qn('w:type'), 'fixed'); tblPr.append(lay)
        grid = t._tbl.tblGrid
        for i, gc in enumerate(grid.findall(qn('w:gridCol'))): gc.set(qn('w:w'), str(int(widths[i] * 567)))
        for row in t.rows:
            for i, w in enumerate(widths): row.cells[i].width = Cm(w)
    anchor._p.addprevious(t._tbl)
    return t
