from pathlib import Path
from docx import Document
from docx.enum.section import WD_SECTION
from docx.shared import Pt
import typst

from docx_typst import docx_to_typst, typst_to_docx


def test_docx_page_edge_geometry_survives_sections(tmp_path: Path):
    original = Document()
    first, second = (72.15, 82.25, 18.35, 20.45), (85.25, 91.35, 34.45, 36.55)
    for index, (top, bottom, header, footer) in enumerate((first, second)):
        section = original.sections[0] if not index else original.add_section(WD_SECTION.NEW_PAGE)
        section.page_width = Pt(500.15)
        section.page_height = Pt(700.25)
        section.top_margin, section.bottom_margin = Pt(top), Pt(bottom)
        section.header_distance, section.footer_distance = Pt(header), Pt(footer)
        section.header.is_linked_to_previous = False
        section.footer.is_linked_to_previous = False
        section.header.paragraphs[0].text = f"Header {index}"
        section.footer.paragraphs[0].text = f"Footer {index}"
        original.add_paragraph(f"Body {index}")
    source = tmp_path / "source.docx"
    original.save(source)
    project = tmp_path / "project"
    docx_to_typst(source, project)
    main = project / "main.typ"
    text = main.read_text(encoding="utf-8")
    assert "width: 500.15pt, height: 700.25pt" in text
    assert "columns: 1, header-ascent: 0pt, footer-descent: 0pt" in text
    assert "header-distance: 18.35pt" in text
    assert "footer-distance: 20.45pt" in text
    assert "#docx-header(34.45pt)" in text
    assert "#docx-footer(36.55pt)" in text
    typst.compile(str(main))
    output = tmp_path / "roundtrip.docx"
    typst_to_docx(main, output, strict=True)
    final = Document(output)
    assert len(final.sections) == 2
    for index, section in enumerate(final.sections):
        assert tuple(getattr(section, kind).pt for kind in
                     ("top_margin", "bottom_margin", "header_distance", "footer_distance")) == (first, second)[index]
        assert section.header.paragraphs[0].text == f"Header {index}"
        assert section.footer.paragraphs[0].text == f"Footer {index}"
