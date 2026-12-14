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

def test_word_roundtrip_preserves_multiple_spaces_and_format_at_inline_images(tmp_path):
    from docx_typst import typst_to_docx

    image = tmp_path / "image.png"
    Image.new("RGB", (20, 32), "blue").save(image)
    word = Document()
    cell = word.add_table(rows=1, cols=1).cell(0, 0)
    p = cell.paragraphs[0]
    before = p.add_run("\u1797\u17b6\u179f\u17b6  ")
    before.font.name = "Siemreap"
    before.font.size = Pt(12)
    p.add_run().add_picture(str(image), width=Pt(20), height=Pt(32))
    p.add_run("  ").italic = True
    p.add_run(" end")
    p.add_run().add_break()
    p.add_run(" ")
    p.add_run().add_picture(str(image), width=Pt(20), height=Pt(32))
    p.add_run("!")
    q = cell.add_paragraph("no-space")
    q.add_run().add_picture(str(image), width=Pt(20), height=Pt(32))
    q.add_run("after")
    src = tmp_path / "source.docx"
    word.save(src)
    out = tmp_path / "typst"
    convert(src, out, strict=True, render_fonts={"Siemreap": "DaunPenh"})
    main = out / "main.typ"
    source = main.read_text(encoding="utf8")
    assert source.count("#docx-inline-spaces(2)") == 2
    assert source.count("#docx-inline-spaces(1)") == 2
    assert 'word: "Siemreap", render: "DaunPenh"' in source
    assert typst.compile(main).startswith(b"%PDF")
    target = tmp_path / "roundtrip.docx"
    typst_to_docx(main, target, strict=True)
    d = Document(target)
    p, q = d.tables[0].cell(0, 0).paragraphs
    assert p.text == "\u1797\u17b6\u179f\u17b6     end\n !"
    assert q.text == "no-spaceafter"
    pictures = [i for i, run in enumerate(p.runs) if run._r.xpath("./w:drawing")]
    i, j = pictures
    assert p.runs[i-1].text == "\u1797\u17b6\u179f\u17b6  "
    assert p.runs[i-1].font.name == "Siemreap"
    assert p.runs[i-1].font.size.pt == 12
    assert p.runs[i+1].text == "  " and p.runs[i+1].italic
    assert p.runs[j-1].text == " "
    for idx in (i-1, i+1, j-1):
        assert p.runs[idx]._r.xpath("./w:t")[0].get(qn("xml:space")) == "preserve"
    assert [(x.width.pt,x.height.pt) for x in d.inline_shapes] == [(20,32)] * 3
