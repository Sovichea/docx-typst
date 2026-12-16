from docx import Document

from docx_typst import typst_to_docx


def test_words_tabs_stay_editable_with_all_native_alignments(tmp_path):
    source = tmp_path / "main.typ"
    source.write_text(
        '#docx-para(tab-stops: ((164.1pt, "left"), (220.25pt, "right"), (280pt, "center")))[A#docx-tab()B#docx-tab()C#docx-tab()D]',
        encoding="utf-8",
    )
    output = tmp_path / "native.docx"
    typst_to_docx(source, output, strict=True)
    paragraph = Document(output).paragraphs[0]
    assert paragraph.text == "A\tB\tC\tD"
    assert len(paragraph._p.xpath("./w:r/w:tab")) == 3
    assert [stop.position.pt for stop in paragraph.paragraph_format.tab_stops] == [164.1, 220.25, 280.0]
    assert [stop.alignment.name for stop in paragraph.paragraph_format.tab_stops] == ["LEFT", "RIGHT", "CENTER"]
