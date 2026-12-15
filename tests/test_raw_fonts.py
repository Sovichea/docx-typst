from docx import Document
from docx.oxml.ns import qn

from docx_typst import raw_fonts, typst_to_docx


def test_raw_fonts_export_as_editable_word_text(tmp_path, monkeypatch):
    monkeypatch.setattr(raw_fonts, "installed_font_names",
                        lambda: {"courier new", "cascadia mono"})
    source = tmp_path / "main.typ"
    source.write_text(
        '#set text(font: "Arial")\n'
        'Default `plain_code`.\n\n'
        '#text(font: "Courier New")[#raw("wrapped_code")]\n'
        '#text(font: ("Not Installed", "Cascadia Mono"))[`wrapped_list`]\n'
        '#show raw: set text(font: "Not Installed")\n'
        'Fallback `missing_code`.\n\n'
        '#show raw: set text(font: ("Not Installed", "Courier New"))\n'
        '#highlight(fill: rgb("#CDE5F1"))[`Zone-02_2026-12-15.kml`]\n'
        '#raw("native_block", block: true)\n'
        '```\nfenced_block\n```\n'
        '#docx-code("helper_block")\n',
        encoding="utf-8",
    )
    output = tmp_path / "main.docx"
    assert not typst_to_docx(source, output, strict=True)["diagnostics"]
    runs = {run.text: run for paragraph in Document(output).paragraphs
            for run in paragraph.runs}
    assert runs["plain_code"].font.name == "Consolas"
    assert runs["wrapped_code"].font.name == "Courier New"
    assert runs["wrapped_list"].font.name == "Cascadia Mono"
    assert runs["missing_code"].font.name == "Consolas"
    assert runs["Default "].font.name != "Consolas"
    for value in ("Zone-02_2026-12-15.kml", "native_block", "fenced_block", "helper_block"):
        assert runs[value].font.name == "Courier New"
    shade = runs["Zone-02_2026-12-15.kml"]._r.rPr.find(qn("w:shd"))
    assert shade.get(qn("w:fill")) == "CDE5F1"
