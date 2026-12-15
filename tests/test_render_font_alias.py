from pathlib import Path

import typst
from docx import Document

from docx_typst import docx_to_typst, typst_to_docx


def test_render_font_does_not_replace_word_font(tmp_path: Path) -> None:
    word = Document()
    word.styles["Normal"].font.name = "Calibri"
    paragraph = word.add_paragraph("Latin text ")
    paragraph.add_run("ភាសាខ្មែរ").font.name = "Siemreap"
    source = tmp_path / "word.docx"
    word.save(source)

    ordinary = tmp_path / "ordinary"
    docx_to_typst(source, ordinary)
    assert '#text(font: "Siemreap")' in (ordinary / "main.typ").read_text(encoding="utf8")

    mapped = tmp_path / "mapped"
    report = docx_to_typst(source, mapped, strict=True,
                           render_fonts={"Siemreap": "DaunPenh", "Calibri": "Libertinus Serif"})
    main = mapped / "main.typ"
    text = main.read_text(encoding="utf8")
    assert '#docx-font-view(word: "Siemreap", render: "DaunPenh")' in text
    assert 'font: "Calibri", typst-font: "Libertinus Serif"' in text
    assert {item["word"] for item in report["render_font_substitutions"]} == {"Siemreap", "Calibri"}
    assert all(item["occurrences"] > 0 for item in report["render_font_substitutions"])
    typst.compile(str(main))

    target = tmp_path / "roundtrip.docx"
    typst_to_docx(main, target, strict=True, embed_source=True)
    restored = Document(target)
    assert restored.styles["Normal"].font.name == "Calibri"
    khmer = next(run for run in restored.paragraphs[0].runs if "ភាសាខ្មែរ" in run.text)
    assert khmer.font.name == "Siemreap"
    assert restored.paragraphs[0].text == "Latin text ភាសាខ្មែរ"

    again = tmp_path / "again"
    assert docx_to_typst(target, again)["source_restoration"] == "exact"
    assert (again / "main.typ").read_bytes() == main.read_bytes()
