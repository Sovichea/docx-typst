from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_LINE_SPACING
from docx.shared import Pt

from docx_typst import docx_to_typst, typst_to_docx


def test_word_line_rules_keep_units_and_equal_value_overrides(tmp_path: Path):
    source = tmp_path / "source.docx"
    word = Document()
    named = word.styles.add_style("Exactly 16.35", WD_STYLE_TYPE.PARAGRAPH)
    named.base_style = word.styles["Normal"]
    named.paragraph_format.line_spacing = Pt(16.35)
    word.add_paragraph("Inherited exactly", style=named)
    minimum = word.add_paragraph("Direct minimum", style=named)
    minimum.paragraph_format.line_spacing = Pt(16.35)
    minimum.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    repeated = word.add_paragraph("Direct same rule and value", style=named)
    repeated.paragraph_format.line_spacing = Pt(16.35)
    word.add_paragraph("Multiple", style=named).paragraph_format.line_spacing = 1.175
    word.save(source)
    project = tmp_path / "project"
    docx_to_typst(source, project)
    entry = project / "main.typ"
    text = entry.read_text(encoding="utf-8")
    before, para = text.split("#docx-para(", 1)
    assert 'line-spacing-rule: "exact", line-spacing-pt: 16.35pt' in before
    assert "line-spacing-rule" not in para.splitlines()[0]
    assert 'line-spacing-rule: "at-least", line-spacing-pt: 16.35pt' in para
    assert 'line-spacing-rule: "multiple", line-spacing: 1.175' in para
    output = tmp_path / "export.docx"
    typst_to_docx(entry, output, strict=True)
    reopened = Document(output)
    inherited, at_least, explicit, multiple = reopened.paragraphs
    assert inherited.paragraph_format.line_spacing is None
    assert inherited.style.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
    assert inherited.style.paragraph_format.line_spacing.pt == 16.35
    assert at_least.paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST
    assert at_least.paragraph_format.line_spacing.pt == 16.35
    assert explicit.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
    assert multiple.paragraph_format.line_spacing_rule == WD_LINE_SPACING.MULTIPLE
    assert multiple.paragraph_format.line_spacing == 1.175


def test_rule_edit_invalidates_native_source_restoration(tmp_path: Path):
    source = tmp_path / "main.typ"
    source.write_text('#docx-para(line-spacing-rule: "exact", line-spacing-pt: 16.35pt)[Text]')
    output = tmp_path / "export.docx"
    typst_to_docx(source, output, strict=True, embed_source=True)
    untouched = tmp_path / "untouched"
    assert docx_to_typst(output, untouched)["source_restoration"] == "exact"
    assert (untouched / "main.typ").read_bytes() == source.read_bytes()
    word = Document(output)
    word.paragraphs[0].paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    word.save(output)
    changed = tmp_path / "changed"
    assert docx_to_typst(output, changed)["source_restoration"] == "reconstructed"
    assert 'line-spacing-rule: "at-least", line-spacing-pt: 16.35pt' in (changed / "main.typ").read_text(encoding="utf-8")

def test_at_least_cell_edges_are_preview_only(tmp_path: Path, monkeypatch):
    from PIL import Image
    from zipfile import ZipFile
    from docx_typst import text_bounds
    from lxml import etree

    monkeypatch.setattr(text_bounds, "word_table_line_metrics", lambda name, *_: {
        "Calibri": (0.95, 0.27), "DaunPenh": (0.68, 0.66),
    }.get(name))
    source = tmp_path / "source.docx"
    image = tmp_path / "image.png"
    Image.new("RGB", (20, 32), "blue").save(image)
    word = Document()
    word.styles['Normal'].font.name = 'Calibri'
    for paragraph in (word.add_paragraph(), word.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]):
        paragraph.paragraph_format.line_spacing = Pt(18)
        paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
        paragraph.add_run("Regular").add_break()
        paragraph.add_run("Mixed ")
        paragraph.add_run("\u1780\u1798\u17d2\u1796\u17bb\u1787\u17b6").font.name = "Siemreap"
        paragraph.add_run().add_picture(str(image), width=Pt(20), height=Pt(32))
        paragraph.add_run().add_break()
        paragraph.add_run("Regular")
    word.save(source)
    docx_to_typst(source, tmp_path / "unmapped")
    assert "word-at-least-edges:" not in (tmp_path / "unmapped/main.typ").read_text(encoding="utf8")
    docx_to_typst(source, tmp_path / "project", render_fonts={"Siemreap": "DaunPenh"})
    entry = tmp_path / "project/main.typ"
    text = entry.read_text(encoding="utf8")
    assert text.count("word-at-least-edges:") == 2
    assert "(32.000000pt, 7.260000pt)" in text
    exported = tmp_path / "export.docx"
    typst_to_docx(entry, exported, strict=True)
    p = Document(exported).tables[0].cell(0, 0).paragraphs[0]
    assert p.paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST
    assert p.paragraph_format.line_spacing.pt == 18
    assert p.text.count("\n") == 2
    with ZipFile(exported) as archive:
        doc = etree.fromstring(archive.read("word/document.xml"))
        assert doc.xpath("count(//w:tbl//w:drawing)", namespaces={"w": doc.nsmap["w"]}) == 1
    assert any(run.font.name == "Siemreap" for run in p.runs)

def test_word_multiple_edges_preserve_editable_spacing_and_padding(tmp_path: Path, monkeypatch):
    from PIL import Image
    from docx.oxml.ns import qn
    from docx_typst import text_bounds

    monkeypatch.setattr(text_bounds, "word_table_line_metrics",
                        lambda name, *_: (0.95, 0.27) if name == "Calibri" else None)
    word = Document()
    word.styles["Normal"].font.name = "Calibri"
    image = tmp_path / "image.png"
    Image.new("RGB", (20, 32), "blue").save(image)
    table = word.add_table(rows=1, cols=2)
    for i, value in enumerate((1.3, 0.8)):
        cell = table.cell(0, i)
        from docx.oxml import OxmlElement
        mar = OxmlElement("w:tcMar")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:w"), "75")
        bottom.set(qn("w:type"), "dxa")
        mar.append(bottom)
        cell._tc.get_or_add_tcPr().append(mar)
        p = cell.paragraphs[0]
        p.paragraph_format.line_spacing = value
        p.add_run("Top").add_break()
        p.add_run("Middle")
        p.add_run().add_picture(str(image), width=Pt(20), height=Pt(32))
        p.add_run().add_break()
        p.add_run("Bottom")
    source = tmp_path / "source.docx"
    word.save(source)
    docx_to_typst(source, tmp_path / "typst")
    entry = tmp_path / "typst/main.typ"
    text = entry.read_text(encoding="utf8")
    assert text.count("word-multiple-edges:") == 1
    assert "(32.000000pt, 2.970000pt, 13.420000pt)" in text
    result = tmp_path / "export.docx"
    typst_to_docx(entry, result, strict=True)
    exported = Document(result)
    for i, count in enumerate(("312", "192")):
        cell = exported.tables[0].cell(0, i)
        spacing = cell.paragraphs[0]._p.pPr.find(qn("w:spacing"))
        assert spacing.get(qn("w:lineRule")) == "auto"
        assert spacing.get(qn("w:line")) == count
        assert cell.paragraphs[0].text.count("\n") == 2
        bottom = cell._tc.tcPr.find(qn("w:tcMar")).find(qn("w:bottom"))
        assert bottom.get(qn("w:w")) == "75"

def test_exact_baseline_hint_includes_inherited_cell_rule(tmp_path: Path):
    word = Document()
    named = word.styles.add_style("Exact", WD_STYLE_TYPE.PARAGRAPH)
    named.base_style = word.styles["Normal"]
    named.paragraph_format.line_spacing = Pt(18)
    word.add_paragraph("Body uses the fixed baseline", style=named)
    cell = word.add_table(rows=1, cols=1).cell(0, 0)
    cell.paragraphs[0].style = named
    cell.paragraphs[0].add_run("First").add_break()
    cell.paragraphs[0].add_run("Second")
    cell.add_paragraph("Another exact paragraph", style=named)
    other = cell.add_paragraph("Minimum override", style=named)
    other.paragraph_format.line_spacing = Pt(18)
    other.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    source = tmp_path / "source.docx"
    word.save(source)
    docx_to_typst(source, tmp_path / "project")
    entry = tmp_path / "project/main.typ"
    text = entry.read_text(encoding="utf8")
    assert text.count("word-exact-baseline: 0.8") == 3
    assert text.count("word-block-spacing: true") == 2
    result = tmp_path / "result.docx"
    typst_to_docx(entry, result, strict=True)
    paragraphs = Document(result).tables[0].cell(0, 0).paragraphs
    for p in paragraphs[:2]:
        assert p.paragraph_format.line_spacing_rule is None
        assert p.style.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
        assert p.style.paragraph_format.line_spacing.pt == 18
    assert paragraphs[0].text == "First\nSecond"
    assert paragraphs[2].paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST


def test_at_least_single_line_cell_preserves_vertical_merge_and_word_rule(tmp_path, monkeypatch):
    from docx.oxml.ns import qn
    from docx_typst import text_bounds

    monkeypatch.setattr(text_bounds, "word_table_line_metrics", lambda name, *_: {
        "Calibri": (0.95, 0.27), "Mapped Face": (0.70, 0.55),
    }.get(name))
    word = Document()
    word.styles["Normal"].font.name = "Calibri"
    style = word.styles.add_style("Cell Minimum", WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = word.styles["Normal"]
    style.paragraph_format.line_spacing = Pt(16)
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    table = word.add_table(rows=2, cols=2)
    p = table.cell(0, 0).merge(table.cell(1, 0)).paragraphs[0]
    p.style = style
    p.add_run("Tall first").add_break()
    p.add_run("Tall last")
    peer = table.cell(0, 1).paragraphs[0]
    peer.style = style
    peer.add_run("Companion line")
    other = table.cell(1, 1).paragraphs[0]
    other.style = style
    other.add_run("Lower line")
    for label in ("Unknown font", "Mixed sizes", "Mixed scripts", "Tab", "Multiple", "Exact", "Empty"):
        p = table.cell(1, 1).add_paragraph(style=style)
        if label == "Unknown font":
            p.add_run(label).font.name = "Uninstalled Face"
        elif label == "Mixed sizes":
            p.add_run(label)
            p.add_run(" large").font.size = Pt(14)
        elif label == "Mixed scripts":
            p.add_run(label)
            p.add_run("\u1780").font.name = "Source Face"
        elif label == "Tab":
            p.add_run("Tab\tvalue")
        elif label == "Multiple":
            p.paragraph_format.line_spacing = 1.15
            p.add_run(label)
        elif label == "Exact":
            p.paragraph_format.line_spacing = Pt(16)
            p.add_run(label)
    src = tmp_path / "source.docx"
    word.save(src)
    project = tmp_path / "reconstructed"
    docx_to_typst(src, project, render_fonts={"Source Face": "Mapped Face"})
    entry = project / "main.typ"
    code = entry.read_text(encoding="utf8")
    assert code.count("word-at-least-edges:") == 3
    same_face = "word-at-least-edges: ((10.450000pt, 2.970000pt),)"
    assert f"{same_face})[Companion line]" in code
    assert f"{same_face})[Lower line]" in code
    assert "merges: ((0, 0, 2, 1),)" in code
    assert "word-multiple-edges:" not in code
    output = tmp_path / "roundtrip.docx"
    typst_to_docx(entry, output, strict=True)
    actual = Document(output).tables[0]
    rebuilt = actual.cell(0, 1).paragraphs[0]
    assert rebuilt.text == "Companion line"
    assert rebuilt.style.paragraph_format.line_spacing_rule == WD_LINE_SPACING.AT_LEAST
    assert rebuilt.style.paragraph_format.line_spacing.pt == 16
    continuation = actual.rows[1]._tr.tc_lst[0]
    assert continuation.tcPr.find(qn("w:vMerge")) is not None
    assert actual.cell(0, 0).text == "Tall first\nTall last"
