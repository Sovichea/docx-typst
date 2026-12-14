from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree
from PIL import Image
import typst

from docx_typst.docx_to_typst import convert


def _picture(document: Document, image: Path, *, mixed: bool = False):
    paragraph = document.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    paragraph.paragraph_format.left_indent = Pt(12)
    paragraph.paragraph_format.right_indent = Pt(18)
    paragraph.paragraph_format.space_before = Pt(8)
    paragraph.paragraph_format.space_after = Pt(0)
    if mixed:
        paragraph.add_run("before ")
    shape = paragraph.add_run().add_picture(str(image), width=Pt(144), height=Pt(54))
    if mixed:
        paragraph.add_run(" after")
    return shape


def test_reverse_pins_inline_picture_geometry(tmp_path):
    path = tmp_path / "picture.png"
    Image.new("RGB", (120, 60), "red").save(path)
    document = Document()
    _picture(document, path)
    _picture(document, path, mixed=True)
    source = tmp_path / "fixture.docx"
    output = tmp_path / "typst"
    document.save(source)
    report = convert(source, output, restore_source=False)
    assert report["counts"]["images"] == 2
    main = (output / "main.typ").read_text(encoding="utf-8")
    for token in ('width: 144pt', 'height: 54pt', 'fit: "stretch"', 'align: "right"'):
        assert main.count(token) == 2
    assert 'before: 8pt, after: 0pt, left-indent: 12pt, right-indent: 18pt' in main
    assert '#docx-inline-image(' in main
    assert typst.compile(str(output / "main.typ"), root=str(output)).startswith(b"%PDF")


def test_reverse_diagnoses_anchor_instead_of_guessing_layout(tmp_path):
    path = tmp_path / "picture.png"
    Image.new("RGB", (20, 10), "red").save(path)
    document = Document()
    shape = _picture(document, path)
    inline = shape._inline
    inline.tag = qn("wp:anchor")
    etree.SubElement(inline, qn("wp:positionH"), relativeFrom="page")
    etree.SubElement(inline, qn("wp:positionV"), relativeFrom="paragraph")
    etree.SubElement(inline, qn("wp:wrapSquare"))
    source = tmp_path / "fixture.docx"
    document.save(source)
    report = convert(source, tmp_path / "typst", restore_source=False)
    warning = next(d for d in report["diagnostics"] if d["issue"] == "floating_image")
    assert "horizontal=page" in warning["reason"]
    assert "vertical=paragraph" in warning["reason"]
    assert "wrapSquare" in warning["reason"]
    main = (tmp_path / "typst" / "main.typ").read_text(encoding="utf-8")
    assert 'align: "left"' in main
    assert 'left-indent:' not in main
