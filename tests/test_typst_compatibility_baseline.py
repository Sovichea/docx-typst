import json
from pathlib import Path

import typst


def test_docx_document_pins_relevant_text_and_paragraph_defaults(tmp_path: Path) -> None:
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        '#import "template.typ": docx-document\n'
        '#set text(size: 15pt, tracking: 1pt, top-edge: "ascender", bottom-edge: "descender")\n'
        '#set par(leading: 2pt, spacing: 0pt, justify: true, hanging-indent: 5pt)\n'
        '#docx-document[\n'
        '  #context metadata((size: text.size / 1pt, tracking: text.tracking / 1pt,\n'
        '    top: text.top-edge, bottom: text.bottom-edge, leading: par.leading / 1pt,\n'
        '    spacing: repr(par.spacing), justify: par.justify, hanging: par.hanging-indent / 1pt))\n'
        ']\n',
        encoding="utf-8",
    )
    values = json.loads(typst.query(str(source), "metadata", field="value", one=True))
    assert values == {
        "size": 11.0, "tracking": 0.0, "top": "cap-height", "bottom": "baseline",
        "leading": 7.0, "spacing": "13.2pt", "justify": False, "hanging": 0.0,
    }


def test_partial_word_style_preserves_independent_spacing_and_indentation(tmp_path: Path) -> None:
    from docx import Document
    from docx.enum.style import WD_STYLE_TYPE
    from docx.shared import Pt
    from docx_typst.docx_to_typst import convert

    word = Document()
    base = word.styles.add_style("Spacing Parent", WD_STYLE_TYPE.PARAGRAPH)
    base.font.name = "Calibri"
    base.font.size = Pt(10.5)
    base.paragraph_format.space_before = Pt(6)
    base.paragraph_format.space_after = Pt(7)
    base.paragraph_format.line_spacing = Pt(17)
    base.paragraph_format.left_indent = Pt(9)
    base.paragraph_format.first_line_indent = Pt(-3)
    child = word.styles.add_style("Spacing Child", WD_STYLE_TYPE.PARAGRAPH)
    child.base_style = base
    child.paragraph_format.space_after = Pt(0)
    child.paragraph_format.right_indent = Pt(4)
    row = word.add_paragraph("One\nTwo", style=child)
    row.paragraph_format.first_line_indent = Pt(0)
    source = tmp_path / "source.docx"
    word.save(source)
    dest = tmp_path / "typst"
    convert(source, dest, restore_source=False)
    typst_source = (dest / "main.typ").read_text(encoding="utf8")
    child_line = next(line for line in typst_source.splitlines() if line.startswith('  "Spacing Child":'))
    for property in ("before: 6pt", "after: 0pt", "line-spacing-pt: 17pt",
                     "left-indent: 9pt", "right-indent: 4pt", "first-line-indent: -3pt"):
        assert property in child_line
    line = next(line for line in typst_source.splitlines() if "[One#linebreak()Two]" in line)
    assert "first-line-indent: 0pt" in line


def test_reconstruction_serializes_defaults_and_reexports_language(tmp_path: Path) -> None:
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from docx_typst import docx_to_typst, typst_to_docx

    d = Document()
    d.styles["Normal"].font.name = "Calibri"
    d.styles["Normal"].font.size = Pt(10.5)
    lang = d.styles.element.find(".//" + qn("w:lang"))
    lang.set(qn("w:val"), "fr-FR")
    hyphenate = OxmlElement("w:autoHyphenation")
    hyphenate.set(qn("w:val"), "0")
    d.settings.element.append(hyphenate)
    d.add_paragraph("Un paragraphe de référence.")
    word = tmp_path / "source.docx"
    d.save(word)

    project = tmp_path / "project"
    docx_to_typst(word, project, restore_source=False)
    main = project / "main.typ"
    s = main.read_text(encoding="utf-8")
    assert 'font: "Calibri", size: 10.5pt, fill: black' in s
    assert 'hyphenate: false, lang: "fr", region: "FR"' in s
    assert 'top-edge: "cap-height", bottom-edge: "baseline"' in s
    assert "paragraph-defaults: (" in s and "hanging-indent: 0pt" in s
    assert "spacing: 12.6pt" in s
    import re
    assert not any(re.search(r"\d+(?:\.\d+)?em\b", path.read_text(encoding="utf8"))
                   for path in (main, project / "template.typ"))
    typst.compile(str(main))
    target = tmp_path / "roundtrip.docx"
    typst_to_docx(main, target, strict=True)
    final = Document(target)
    assert final.styles.element.find(".//" + qn("w:lang")).get(qn("w:val")) == "fr-FR"
    assert final.settings.element.find(qn("w:autoHyphenation")).get(qn("w:val")) == "0"
