from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_typst import docx_to_typst, typst_to_docx


def _margins(parent, tag, **edges):
    margins = OxmlElement("w:" + tag)
    for edge, pt in edges.items():
        node = OxmlElement("w:" + edge)
        node.set(qn("w:w"), str(round(pt * 20)))
        node.set(qn("w:type"), "dxa")
        margins.append(node)
    old = parent.find(qn("w:" + tag))
    if old is not None:
        parent.remove(old)
    parent.append(margins)


def build_fixture(path: Path):
    d = Document()
    base = d.styles.add_style("Inset Parent", WD_STYLE_TYPE.TABLE)
    base.base_style = d.styles["Table Grid"]
    parent_props = OxmlElement("w:tblPr")
    base.element.append(parent_props)
    _margins(parent_props, "tblCellMar", top=8.25, bottom=9.35, left=6.15, right=6)
    child = d.styles.add_style("Inset Child", WD_STYLE_TYPE.TABLE)
    child.base_style = base
    child_props = OxmlElement("w:tblPr")
    child.element.append(child_props)
    _margins(child_props, "tblCellMar", right=7.85)
    table = d.add_table(rows=3, cols=2)
    table.style = child
    table.autofit = False
    _margins(table._tbl.tblPr, "tblCellMar", end=10.05)
    row = OxmlElement("w:tblPrEx")
    table.rows[2]._tr.insert(0, row)
    _margins(row, "tblCellMar", bottom=11.75)
    hdr = OxmlElement("w:tblHeader")
    table.rows[0]._tr.get_or_add_trPr().append(hdr)
    table.cell(0, 0).text = "HEADERLEFT"
    table.cell(0, 1).text = "HEADRIGHT"
    _margins(table.cell(0, 0)._tc.get_or_add_tcPr(), "tcMar", top=0, left=11.2)
    merged = table.cell(1, 0).merge(table.cell(1, 1))
    merged.text = "MERGED"
    _margins(merged._tc.get_or_add_tcPr(), "tcMar", left=16.35, right=19.2)
    table.cell(2, 0).text = "BODYLEFT"
    table.cell(2, 1).text = "BODYRIGHT"
    _margins(table.cell(2, 1)._tc.get_or_add_tcPr(), "tcMar", start=0, bottom=0)
    d.save(path)


def _read_edges(elements):
    return {node.tag.rsplit("}", 1)[-1]: int(node.get(qn("w:w"))) / 20 for node in elements}


def test_import_reconstructs_based_on_table_row_and_cell_insets(tmp_path):
    source = tmp_path / "source.docx"
    build_fixture(source)
    project = tmp_path / "project"
    docx_to_typst(source, project)
    main = project / "main.typ"
    text = main.read_text(encoding="utf-8")
    assert "inset: (top: 8.25pt, bottom: 9.35pt, left: 6.15pt, right: 10.05pt)" in text
    assert "header-rows: 1" in text
    assert "(1, 0, 1, 2)" in text
    output = tmp_path / "roundtrip.docx"
    typst_to_docx(main, output, strict=True)
    table = Document(output).tables[0]
    assert _read_edges(table._tbl.xpath("./w:tblPr/w:tblCellMar/*")) == dict(top=8.25, bottom=9.35, left=6.15, right=10.05)
    for (r, c), expected in {
        (0, 0): (0, 9.35, 11.2, 10.05),
        (1, 0): (8.25, 9.35, 16.35, 19.2),
        (2, 0): (8.25, 11.75, 6.15, 10.05),
        (2, 1): (8.25, 0, 0, 10.05),
    }.items():
        assert _read_edges(table.cell(r, c)._tc.xpath("./w:tcPr/w:tcMar/*")) == dict(zip(("top", "bottom", "left", "right"), expected))
    assert table.rows[0]._tr.xpath("./w:trPr/w:tblHeader")
    assert table.cell(1, 0)._tc.xpath("./w:tcPr/w:gridSpan")
    assert table.cell(1, 0).text == "MERGED"


def test_default_table_style_and_implicit_vmerge_are_not_dropped(tmp_path):
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    cell = table.cell(0, 0).merge(table.cell(1, 0))
    cell.text = "Tall cell"
    # python-docx serializes a continuation marker as <w:vMerge/> by default.
    assert table.rows[1]._tr.tc_lst[0].xpath("./w:tcPr/w:vMerge")
    source = tmp_path / "basic.docx"
    doc.save(source)
    project = tmp_path / "basic"
    docx_to_typst(source, project)
    text = (project / "main.typ").read_text(encoding="utf-8")
    assert "inset: (top: 0pt, bottom: 0pt, left: 5.4pt, right: 5.4pt)" in text
    assert "(0, 0, 2, 1)" in text


def test_unmapped_conditional_table_margin_reports_approximation(tmp_path):
    doc = Document()
    style = doc.styles.add_style("Conditional inset", WD_STYLE_TYPE.TABLE)
    rule = OxmlElement("w:tblStylePr")
    rule.set(qn("w:type"), "firstRow")
    rule_cell = OxmlElement("w:tcPr")
    _margins(rule_cell, "tcMar", right=8)
    rule.append(rule_cell)
    style.element.append(rule)
    doc.add_table(rows=1, cols=1).style = style
    source = tmp_path / "conditional.docx"
    doc.save(source)
    report = docx_to_typst(source, tmp_path / "conditional")
    assert any(d["issue"] == "conditional_table_padding" and d["outcome"] == "approximated"
               for d in report["diagnostics"])
