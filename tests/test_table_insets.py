from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

from docx_typst import typst_to_docx


def _margins(tc):
    return {child.tag.rsplit("}", 1)[-1]: int(child.get(qn("w:w"))) / 20
            for child in tc.find("./" + qn("w:tcPr") + "/" + qn("w:tcMar"))}


def _table_defaults(table):
    return {child.tag.rsplit("}", 1)[-1]: int(child.get(qn("w:w"))) / 20
            for child in table._tbl.xpath("./w:tblPr/w:tblCellMar/*")}


def _export(tmp_path: Path, source: str):
    entry = tmp_path / "table.typ"
    entry.write_text(source)
    output = tmp_path / "table.docx"
    typst_to_docx(entry, output, strict=True)
    return Document(output).tables[0]


def test_four_edges_survive_inheritance_header_merge_and_paragraph_spacing(tmp_path):
    table = _export(tmp_path, """#docx-table(
      columns: (100pt, 100pt), rows: 3, header-rows: 1,
      inset: (x: 6pt, y: 8pt, bottom: 9pt),
      merges: ((1, 0, 2, 1),),
      cell-insets: ((0, 0, (right: 14pt, top: 0pt)), (1, 0, (x: 13pt, rest: 4pt)),),
      cells: ([#docx-para(space-before: 2pt, line-spacing-pt: 20pt)[Header]], [B], [Merged], [D], [E]),
    )""")
    assert table.rows[0]._tr.xpath("./w:trPr/w:tblHeader")
    assert _margins(table.cell(0, 0)._tc) == dict(top=0, bottom=9, left=6, right=14)
    assert _table_defaults(table) == dict(top=8, bottom=9, left=6, right=6)
    assert table.cell(0, 0).paragraphs[0].paragraph_format.line_spacing.pt == 20
    assert _margins(table.cell(1, 0)._tc) == dict(top=4, bottom=4, left=13, right=13)
    continuation = table.rows[2]._tr.tc_lst[0]
    assert continuation.xpath("./w:tcPr/w:vMerge")
    assert _margins(continuation) == _margins(table.cell(1, 0)._tc)


def test_native_table_axis_shorthand(tmp_path):
    table = _export(tmp_path, "#table(columns: 2, inset: (x: 7pt, y: 9pt, right: 0pt), [A], [B])")
    assert _margins(table.cell(0, 0)._tc) == dict(top=9, bottom=9, left=7, right=0)


def test_computed_table_keeps_unmodified_edges(tmp_path):
    template = Path(__file__).parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    table = _export(tmp_path, '''#import "template.typ": *
#docx-eval("pad", table(columns: (100pt, 100pt), inset: (x: 6pt, y: 8pt, bottom: 9pt),
  table.header(table.cell(inset: (right: 14pt, top: 0pt))[A], [B]),
  table.cell(colspan: 2, inset: (bottom: 18pt,))[Total]))
''')
    assert table.rows[0]._tr.xpath("./w:trPr/w:tblHeader")
    assert _margins(table.cell(0, 0)._tc) == dict(top=0, bottom=9, left=6, right=14)
    assert _margins(table.cell(0, 1)._tc) == dict(top=8, bottom=9, left=6, right=6)
    assert _margins(table.cell(1, 0)._tc) == dict(top=8, bottom=18, left=6, right=6)
