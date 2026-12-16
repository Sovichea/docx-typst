from pathlib import Path
from zipfile import ZipFile

import typst
from lxml import etree

from docx_typst import docx_to_typst, typst_to_docx

NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def test_footnotes_are_native_numbered_and_editable_after_roundtrip(tmp_path):
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        '#import "template.typ": *\n'
        '#docx-para()[A#footnote[First *bold* note.\n\nContinued.]'
        ' and B#footnote[Second note. #link("https://example.com")[details]].]\n',
        encoding="utf-8",
    )
    first = tmp_path / "first.docx"
    assert not typst_to_docx(source, first, strict=True)["diagnostics"]
    project = tmp_path / "reconstructed"
    assert not docx_to_typst(first, project, restore_source=False, strict=True)["diagnostics"]
    recovered = project / "main.typ"
    text = recovered.read_text(encoding="utf-8")
    assert text.count("#footnote[") == 2
    assert text.count("footnote-first: true") == 2
    assert 'style: "Footnote Text"' in text
    assert "*bold*" in text
    assert typst.compile(str(recovered)).startswith(b"%PDF")
    second = tmp_path / "second.docx"
    assert not typst_to_docx(recovered, second, strict=True)["diagnostics"]
    for target in (first, second):
        with ZipFile(target) as archive:
            body = etree.fromstring(archive.read("word/document.xml"))
            notes = etree.fromstring(archive.read("word/footnotes.xml"))
        assert body.xpath("//w:footnoteReference/@w:id", namespaces=NS) == ["1", "2"]
        assert notes.xpath("w:footnote[not(@w:type)]/@w:id", namespaces=NS) == ["1", "2"]
        assert notes.xpath("count(w:footnote[@w:id='1']/w:p)", namespaces=NS) == 2
        assert notes.xpath("w:footnote[@w:id='1']//w:r[w:rPr/w:b]/w:t/text()", namespaces=NS) == ["bold"]
        assert any("Second note." in t for t in notes.xpath("w:footnote[@w:id='2']//w:t/text()", namespaces=NS))
        assert notes.xpath("w:footnote[@w:id='2']//w:hyperlink//w:t/text()", namespaces=NS) == ["details"]
