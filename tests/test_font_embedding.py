from pathlib import Path
from zipfile import ZipFile

from docx import Document
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
from lxml import etree

from docx_typst import font_embedding
from docx_typst.typst_to_docx import convert


def make_font(path: Path, name: str, fs_type: int, *, bold: bool = False) -> None:
    font = FontBuilder(1000, isTTF=True)
    font.setupGlyphOrder([".notdef", "A"])
    font.setupCharacterMap({65: "A"})
    font.setupGlyf({key: TTGlyphPen(None).glyph() for key in (".notdef", "A")})
    font.setupHorizontalMetrics({key: (600, 0) for key in (".notdef", "A")})
    font.setupHorizontalHeader(ascent=800, descent=-200)
    font.setupNameTable({"familyName": name, "styleName": "Bold" if bold else "Regular"})
    font.setupOS2(sTypoAscender=800, sTypoDescender=-200, usWinAscent=800,
                  usWinDescent=200, fsType=fs_type)
    font.setupPost()
    font.font["head"].macStyle = int(bold)
    font.save(path)


def test_embed_full_faces_and_skip_restricted_fonts(tmp_path, monkeypatch):
    available = [tmp_path / name for name in ("b.ttf", "a.ttf", "private.ttf")]
    make_font(available[0], "Test Editable", 8, bold=True)
    make_font(available[1], "Test Editable", 0)
    make_font(available[2], "Test Restricted", 2)
    monkeypatch.setattr(font_embedding, "_system_font_paths", lambda: iter(available))
    doc = Document()
    report = font_embedding.embed_document_fonts(doc, {"Test Editable", "Test Restricted"})
    assert report["embedded"] == {"Test Editable": ["embedBold", "embedRegular"]}
    assert report["not_embedded"][0]["font"] == "Test Restricted"
    output = tmp_path / "font.docx"
    doc.save(output)
    with ZipFile(output) as archive:
        assert len([n for n in archive.namelist() if n.startswith("word/fonts/")]) == 2
        root = etree.fromstring(archive.read("word/fontTable.xml"))
        namespace = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        node = root.xpath('w:font[@w:name="Test Editable"]', namespaces=namespace)[0]
        assert [etree.QName(x).localname for x in node] == ["embedRegular", "embedBold"]


def test_font_embedding_is_opt_in(tmp_path, monkeypatch):
    path = tmp_path / "a.ttf"
    make_font(path, "Test Editable", 0)
    monkeypatch.setattr(font_embedding, "_system_font_paths", lambda: iter([path]))
    source = tmp_path / "main.typ"
    source.write_text('#text(font: "Test Editable")[A]', encoding="utf-8")
    assert "font_embedding" not in convert(source, tmp_path / "default.docx")
    report = convert(source, tmp_path / "opt-in.docx", embed_fonts=True)
    assert report["font_embedding"]["embedded"] == {"Test Editable": ["embedRegular"]}
