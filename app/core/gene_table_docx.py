"""The gene coverage table on its own, as a Word file.

Laid out as the lab's coverage statistics report (Reference/coverage_..._total_
coverage_statistics_report.docx): "Appendix 1: Gene Coverage" and "Indication
Based Analysis:" headings, then the table, Gene Name | % covered four pairs to a
row, filled row by row, gene names in italics, 8 pt Calibri, thin black borders.
Cells left over in the last row hold a white dash, as in that report. Coverage is
written as the reports write it (format_coverage).
"""
from __future__ import annotations

import io

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor, Twips

from .coverage import format_coverage

PAIRS = 4                       # Gene | % pairs per row, as in the report
_GENE_W, _COV_W = 1080, 1080    # column widths, twips (as the template's)
_HEAD = ("Gene Name", "Percentage of coding region covered")


def _cell(cell, text: str, width: int, *, italic: bool = False, white: bool = False) -> None:
    cell.width = Twips(width)
    para = cell.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_before = para.paragraph_format.space_after = Pt(0)
    run = para.add_run(text)
    run.font.name = "Calibri"
    run.font.size = Pt(8)
    run.italic = italic
    if white:                                   # filler dash: there, but not visible
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tcpr = cell._tc.get_or_add_tcPr()
    valign = OxmlElement("w:vAlign")
    valign.set(qn("w:val"), "center")
    tcpr.append(valign)


def _borders(table) -> None:
    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{side}")
        for k, v in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", "000000")):
            el.set(qn(f"w:{k}"), v)
        borders.append(el)
    tblpr.append(borders)


def build_gene_table_docx(genes: list[tuple[str, str]]) -> bytes:
    """A .docx holding just the gene coverage table, for `genes` = [(gene, coverage)]."""
    doc = Document()
    doc.add_heading("Appendix 1: Gene Coverage", level=1)
    doc.add_heading("Indication Based Analysis:", level=2)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    table = doc.add_table(rows=1, cols=2 * PAIRS)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _borders(table)
    for col in table._tbl.tblGrid.findall(qn("w:gridCol")):
        col.set(qn("w:w"), str(_GENE_W))

    for i, cell in enumerate(table.rows[0].cells):
        _cell(cell, _HEAD[i % 2], _GENE_W if i % 2 == 0 else _COV_W)
    # Repeat the header on every page.
    trpr = table.rows[0]._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:tblHeader"))

    for start in range(0, len(genes), PAIRS):
        chunk = genes[start:start + PAIRS]
        row = table.add_row()
        trpr = row._tr.get_or_add_trPr()
        trpr.append(OxmlElement("w:cantSplit"))
        for i in range(PAIRS):
            if i < len(chunk):
                gene, cov = chunk[i]
                _cell(row.cells[2 * i], gene, _GENE_W, italic=True)
                _cell(row.cells[2 * i + 1], format_coverage(cov) if cov else "", _COV_W)
            else:
                _cell(row.cells[2 * i], "–", _GENE_W, white=True)
                _cell(row.cells[2 * i + 1], "–", _COV_W, white=True)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()
