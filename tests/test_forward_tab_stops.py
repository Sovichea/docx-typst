from pathlib import Path

import typst
from docx import Document
from docx.enum.text import WD_TAB_LEADER

from docx_typst import docx_to_typst, typst_to_docx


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


def test_mixed_dotted_and_plain_tabs_compile_and_roundtrip(tmp_path):
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        '#import "template.typ": *\n'
        '#docx-para(tab-stops: ((230pt, "right", "dot"), (70pt, "left", "dot"), '
        '(145pt, "center", "dot"), (305pt, "left")))[Label#docx-tab()Left'
        '#docx-tab()Center#docx-tab()Right#docx-tab()Plain'
        '#linebreak()#docx-tab()Reset]',
        encoding="utf-8",
    )
    assert typst.compile(str(source)).startswith(b"%PDF")
    output = tmp_path / "native.docx"
    typst_to_docx(source, output, strict=True)
    project = tmp_path / "roundtrip"
    docx_to_typst(output, project, restore_source=False, strict=True)
    recovered = project / "main.typ"
    assert typst.compile(str(recovered)).startswith(b"%PDF")
    recreated = tmp_path / "recreated.docx"
    typst_to_docx(recovered, recreated, strict=True)
    for path in (output, recreated):
        paragraph = Document(path).paragraphs[0]
        assert paragraph.text == "Label\tLeft\tCenter\tRight\tPlain\n\tReset"
        assert [stop.position.pt for stop in paragraph.paragraph_format.tab_stops] == [70, 145, 230, 305]
        assert [stop.alignment.name for stop in paragraph.paragraph_format.tab_stops] == [
            "LEFT", "CENTER", "RIGHT", "LEFT",
        ]
        assert [stop.leader for stop in paragraph.paragraph_format.tab_stops] == [
            WD_TAB_LEADER.DOTS, WD_TAB_LEADER.DOTS, WD_TAB_LEADER.DOTS, WD_TAB_LEADER.SPACES,
        ]
