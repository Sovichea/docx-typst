from pathlib import Path

import typst
from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER

from docx_typst import typst_to_docx


def test_generated_lists_and_captions_export_as_updateable_word_fields(tmp_path):
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        '#import "template.typ": *\n'
        '#docx-generated-list(kind: "contents", depth: 2)\n'
        '#docx-generated-list(kind: "figures")\n'
        '#docx-generated-list(kind: "tables")\n'
        '#docx-heading(level: 1)[Overview]\n'
        '#docx-caption(kind: "figure")[Site overview]\n'
        '#docx-caption(kind: "table", separator: ": ")[Site records]\n'
        '#docx-caption(kind: "figure")[Site detail]\n',
        encoding="utf-8",
    )
    assert typst.compile(str(source)).startswith(b"%PDF")
    destination = tmp_path / "lists.docx"
    typst_to_docx(source, destination, strict=True)
    word = Document(destination)
    assert word.element.body.xpath(".//w:instrText/text()") == [
        ' TOC \\o "1-2" \\h \\z ', ' TOC \\h \\z \\c "Figure" ', ' TOC \\h \\z \\c "Table" ',
        ' SEQ Figure \\* ARABIC ', ' SEQ Table \\* ARABIC ', ' SEQ Figure \\* ARABIC ',
    ]
    for name in ("TOC 1", "TOC 2", "Table of Figures"):
        assert any(tab.alignment == WD_TAB_ALIGNMENT.RIGHT and tab.leader == WD_TAB_LEADER.DOTS
                   for tab in word.styles[name.lower()].paragraph_format.tab_stops)
    assert len([s for s in word.styles if s.name.casefold() == "table of figures"]) == 1
    assert all(p.style.name == "Docx Typst List End" for p in word.paragraphs[1:6:2])
    assert [p.text for p in word.paragraphs if p.style.name == "Caption"] == [
        "Figure 1. Site overview", "Table 1: Site records", "Figure 2. Site detail",
    ]
