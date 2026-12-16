"""Independent Word Latin and complex-script slots survive both directions."""
from pathlib import Path
from zipfile import ZipFile

import typst
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

from docx_typst import docx_to_typst, typst_to_docx
from docx_typst.complex_script import write_script_properties

LATIN = "DM Sans"
KHMER = "Noto Serif Khmer"
KM = "\u1781\u17d2\u1798\u17c2\u179a"
NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}


def _style(path, name):
    with ZipFile(path) as archive:
        styles = etree.fromstring(archive.read("word/styles.xml"))
    return styles.xpath("w:style[w:name/@w:val=$name]/w:rPr", namespaces=NS, name=name)[0]


def _slots(rpr):
    return (
        rpr.xpath("string(w:rFonts/@w:ascii)", namespaces=NS),
        rpr.xpath("string(w:rFonts/@w:cs)", namespaces=NS),
        rpr.xpath("string(w:sz/@w:val)", namespaces=NS),
        rpr.xpath("string(w:szCs/@w:val)", namespaces=NS),
    )


def _xml(path):
    with ZipFile(path) as archive:
        return etree.fromstring(archive.read("word/document.xml"))


def test_word_authoring_sets_separate_script_styles_for_new_text(tmp_path):
    source = tmp_path / "main.typ"
    template = Path(__file__).parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source.write_text(f'''
#import "template.typ": *
#let docx-styles = (
  "Normal": (font: "{LATIN}", size: 11pt, complex-script-font: "{KHMER}", complex-script-size: 13pt, complex-script-language: "km-KH"),
  "Heading 1": (font: "{LATIN}", size: 17pt, bold: true, complex-script-font: "{KHMER}", complex-script-size: 20pt, complex-script-bold: true),
)
#docx-heading(styles: docx-styles, level: 1, style: "Heading 1")[Agreement {KM}]
#docx-para(styles: docx-styles, style: "Normal")[Policy {KM} 2026]
''', encoding="utf-8")
    output = tmp_path / "out.docx"
    typst_to_docx(source, output, strict=True)
    assert _slots(_style(output, "Normal")) == (LATIN, KHMER, "22", "26")
    assert _slots(_style(output, "heading 1")) == (LATIN, KHMER, "34", "40")
    assert _style(output, "Normal").xpath("string(w:lang/@w:bidi)", namespaces=NS) == "km-KH"
    assert _style(output, "heading 1").xpath("string(w:bCs/@w:val)", namespaces=NS) == "1"
    actual = _xml(output)
    assert not actual.xpath("//w:rPr/w:rtl", namespaces=NS)
    forced = actual.xpath("//w:r[w:rPr/w:cs]/w:t/text()", namespaces=NS)
    assert forced == [KM, KM]
    assert Document(output).paragraphs[1].text == f"Policy {KM} 2026"
    assert typst.compile(str(source))[:4] == b"%PDF"


def test_roundtrip_mixed_run_and_character_override_in_table(tmp_path):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = LATIN
    normal.font.size = Pt(11)
    write_script_properties(normal.element, face=KHMER, size=13, locale="km-KH")
    h1 = doc.styles["Heading 1"]
    h1.font.name = LATIN
    h1.font.size = Pt(17)
    write_script_properties(h1.element, size=20, bold=True)
    # Desktop Word collapses duplicate Latin and CS families to Normal,
    # while leaving the heading's unrelated East Asian font attribute.
    hf = h1.element.get_or_add_rPr().get_or_add_rFonts()
    for slot in ("ascii", "hAnsi", "asciiTheme", "hAnsiTheme", "cs", "cstheme"):
        hf.attrib.pop(qn("w:" + slot), None)
    hf.set(qn("w:eastAsia"), "MS Gothic")
    doc.add_heading(f"Agreement {KM}", 1)
    p = doc.add_paragraph()
    run = p.add_run(f"Policy {KM} 2026")
    run.font.name = "Arial"
    run.font.size = Pt(12)
    appended = p.add_run(f" {KM}")
    write_script_properties(appended._r, force=True)
    # Latin-only rFonts on the run must not hide the Khmer style slot.
    char = doc.styles.add_style("Khmer annotation", WD_STYLE_TYPE.CHARACTER)
    write_script_properties(char.element, size=14, italic=False)
    cell = doc.add_table(rows=1, cols=1).cell(0, 0)
    c = cell.paragraphs[0].add_run(f"Entry {KM}")
    c.style = char
    file = tmp_path / "word.docx"
    doc.save(file)
    proj = tmp_path / "project"
    docx_to_typst(file, proj, strict=True)
    main = proj / "main.typ"
    literal = main.read_text(encoding="utf-8")
    assert 'complex-script-font: "Noto Serif Khmer"' in literal
    assert "complex-script-size: 13pt" in literal
    assert "complex-script-size: 14pt" in literal
    assert typst.compile(str(main))[:4] == b"%PDF"
    out = tmp_path / "roundtrip.docx"
    typst_to_docx(main, out, strict=True)
    assert _slots(_style(out, "Normal")) == (LATIN, KHMER, "22", "26")
    assert _slots(_style(out, "heading 1")) == (LATIN, KHMER, "34", "40")
    actual = _xml(out)
    rp = actual.xpath("//w:tbl//w:r[w:t]/w:rPr", namespaces=NS)[0]
    assert rp.xpath("string(w:szCs/@w:val)", namespaces=NS) == "28"
    assert rp.xpath("string(w:iCs/@w:val)", namespaces=NS) == "0"
    assert not rp.xpath("w:cs | w:rtl", namespaces=NS)
    table_cs = actual.xpath("//w:tbl//w:r[w:rPr/w:cs]/w:t/text()", namespaces=NS)
    assert table_cs == [KM]
    mixed = next(p for p in Document(out).paragraphs if p.text.startswith("Policy"))
    assert mixed.text == f"Policy {KM} 2026 {KM}" and mixed.runs[0].font.name == "Arial"
    assert Document(out).tables[0].cell(0, 0).text == f"Entry {KM}"


def test_unconfigured_mixed_run_is_not_forced_into_complex_script(tmp_path):
    src = tmp_path / "main.typ"
    src.write_text(f'#text(font: "{LATIN}", size: 11pt)[Policy {KM} 2026]', encoding="utf-8")
    target = tmp_path / "out.docx"
    typst_to_docx(src, target, strict=True)
    assert not _xml(target).xpath("//w:rPr/w:cs | //w:rPr/w:rtl", namespaces=NS)
