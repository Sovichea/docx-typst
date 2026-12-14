from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
import typst

from docx_typst import docx_to_typst, typst_to_docx


def _margin(cell, **edges):
    margins = OxmlElement("w:tcMar")
    for key, value in edges.items():
        element = OxmlElement("w:" + key)
        element.set(qn("w:w"), str(value * 20))
        element.set(qn("w:type"), "dxa")
        margins.append(element)
    cell._tc.get_or_add_tcPr().append(margins)


def test_word_table_spacing_cascade_keeps_cell_edges_and_explicit_spacing(tmp_path, monkeypatch):
    from docx_typst import text_bounds
    monkeypatch.setattr(text_bounds, "word_table_line_metrics", lambda *args: (0.95, 0.22))
    doc = Document()
    doc.add_paragraph("Outside")
    style = doc.styles.add_style("Grid Child", WD_STYLE_TYPE.TABLE)
    style.base_style = doc.styles["Table Grid"]
    table = doc.add_table(rows=3, cols=2)
    table.style = style
    _margin(table.cell(0, 0), top=0)
    _margin(table.cell(0, 1), top=8, bottom=9)
    table.cell(0, 0).text = "Zero"
    override = table.cell(0, 1).paragraphs[0]
    override.text = "Direct\nMultiline"
    override.paragraph_format.space_after = Pt(10)
    override.paragraph_format.space_before = Pt(2)
    inherited = doc.styles.add_style("Table Note", WD_STYLE_TYPE.PARAGRAPH)
    inherited.base_style = doc.styles["Normal"]
    inherited.paragraph_format.space_after = Pt(6)
    middle = table.cell(1, 0).merge(table.cell(1, 1)).paragraphs[0]
    middle.style = inherited
    middle.text = "Merged"
    table.cell(2, 1).text = "Tail"
    source = tmp_path / "source.docx"
    doc.save(source)
    folder = tmp_path / "project"
    docx_to_typst(source, folder)
    entry = folder / "main.typ"
    contents = entry.read_text(encoding="utf8")
    assert "word-row-insets: true" in contents
    assert "word-cell-start: true" in contents
    zero = next(line for line in contents.splitlines() if "[Zero]" in line)
    assert 'after: 0pt, line-spacing-rule: "multiple", line-spacing: 1' in zero
    assert "before: 2pt, after: 10pt" in contents
    assert "after: 0pt" not in next(line for line in contents.splitlines() if "[Outside]" in line)
    assert typst.compile(entry).startswith(b"%PDF")
    result = tmp_path / "result.docx"
    typst_to_docx(entry, result, strict=True)
    converted = Document(result)
    outside = converted.paragraphs[0]
    assert (outside.paragraph_format.space_after or outside.style.paragraph_format.space_after).pt == 10
    t = converted.tables[0]
    assert t.cell(0, 0).paragraphs[0].paragraph_format.space_after.pt == 0
    assert t.cell(0, 1).paragraphs[0].paragraph_format.space_after.pt == 10
    assert t.cell(0, 1).paragraphs[0].paragraph_format.space_before.pt == 2
    assert t.cell(1, 0).paragraphs[0].style.paragraph_format.space_after.pt == 6
    assert t.cell(0, 0)._tc.xpath("./w:tcPr/w:tcMar/w:top")[0].get(qn("w:w")) == "0"
    assert t.cell(0, 1)._tc.xpath("./w:tcPr/w:tcMar/w:top")[0].get(qn("w:w")) == "160"


def test_preview_equalizes_row_insets_without_modifying_logical_margins(tmp_path):
    template = Path(__file__).parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    entry = tmp_path / "table.typ"
    entry.write_text("""#import "template.typ": *
#context {
  let row(word) = docx-table(columns: 2, rows: 1, widths: (100pt, 100pt),
    word-row-insets: word, inset: (top: 2pt, bottom: 8pt, x: 2pt),
    cell-insets: ((0, 0, (top: 12pt, bottom: 1pt)),),
    cells: ([Sample], [Sample]))
  metadata((measure(row(false)).height / 1pt, measure(row(true)).height / 1pt))
}
""")
    import json
    regular, shared = json.loads(typst.query(entry, "metadata", field="value", one=True))
    assert 7.4 < shared - regular < 7.6

def test_vertical_merge_roundtrip_retains_physical_continuation_insets(tmp_path):
    from docx.table import _Cell

    doc = Document()
    table = doc.add_table(rows=3, cols=2)
    table.style = "Table Grid"
    anchor = table.cell(0, 0).merge(table.cell(2, 0))
    anchor.text = "Merged"
    _margin(anchor, top=13, bottom=14)
    _margin(_Cell(table.rows[1]._tr.tc_lst[0], table), top=7, bottom=0)
    # The last piece has no direct margins and must not copy the anchor's.
    for i in range(3):
        table.cell(i, 1).text = f"Neighbor {i}"
    source = tmp_path / "original.docx"
    doc.save(source)
    project = tmp_path / "project"
    docx_to_typst(source, project)
    entry = project / "main.typ"
    contents = entry.read_text(encoding="utf8")
    assert "continuation-insets: ((1, 0, (top: 7pt, bottom: 0pt)), (2, 0, (:)),)," in contents
    assert "cell-insets: ((0, 0, (top: 13pt, bottom: 14pt)),)," in contents
    assert typst.compile(entry).startswith(b"%PDF")
    result = tmp_path / "roundtrip.docx"
    typst_to_docx(entry, result, strict=True)
    t = Document(result).tables[0]
    for row, expected in [(0, ["260", "280"]), (1, ["140", "0"]), (2, [])]:
        tc = t.rows[row]._tr.tc_lst[0]
        values = tc.xpath("./w:tcPr/w:tcMar/w:top | ./w:tcPr/w:tcMar/w:bottom")
        assert [v.get(qn("w:w")) for v in values] == expected
    assert t.cell(2, 0).text == "Merged"
    assert t.cell(2, 1).text == "Neighbor 2"


def test_word_preview_sizes_each_physical_part_of_a_vertical_merge(tmp_path):
    import json

    template = Path(__file__).parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    entry = tmp_path / "table.typ"
    entry.write_text("""#import "template.typ": *
#context {
  let merged(overlay) = docx-table(columns: 2, rows: 3, widths: (100pt, 100pt),
    word-row-insets: true, inset: (top: 2pt, bottom: 8pt, x: 2pt),
    merges: ((0, 0, 3, 1),),
    cell-insets: ((0, 0, (top: 12pt, bottom: 14pt)),),
    continuation-insets: overlay,
    cells: ([Merged], [Sample], [Sample], [Sample]))
  let entry(overrides) = measure(merged(overrides)).height / 1pt
  metadata((entry(()), entry(((1, 0, (top: 7pt, bottom: 0pt)),)),
            entry(((2, 0, (bottom: 11pt)),))))
}
""")
    inheriting, middle, last = json.loads(typst.query(entry, "metadata", field="value", one=True))
    assert abs(middle - inheriting - 5) < 0.01
    assert abs(last - inheriting - 3) < 0.01
