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
    typst_to_docx(source, output, strict=True)
    untouched = tmp_path / "untouched"
    assert docx_to_typst(output, untouched)["source_restoration"] == "exact"
    assert (untouched / "main.typ").read_bytes() == source.read_bytes()
    word = Document(output)
    word.paragraphs[0].paragraph_format.line_spacing_rule = WD_LINE_SPACING.AT_LEAST
    word.save(output)
    changed = tmp_path / "changed"
    assert docx_to_typst(output, changed)["source_restoration"] == "reconstructed"
    assert 'line-spacing-rule: "at-least", line-spacing-pt: 16.35pt' in (changed / "main.typ").read_text(encoding="utf-8")
