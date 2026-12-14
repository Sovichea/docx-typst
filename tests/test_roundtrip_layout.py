from pathlib import Path
import shutil

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PIL import Image
import typst

from docx_typst import docx_to_typst, typst_to_docx

ROOT = Path(__file__).resolve().parents[1]


def test_asymmetric_borders_and_cell_insets_survive_reconstruction(tmp_path: Path) -> None:
    shutil.copyfile(ROOT / "src/docx_typst/template.typ", tmp_path / "template.typ")
    source = tmp_path / "source.typ"
    source.write_text('''#import "template.typ": *
#show: docx-document.with(page: (paper: "a4", margin: 65pt))
#docx-table(columns: 1, rows: 1, stroke: none, inset: 0pt,
  borders: (top: none, bottom: none, left: 3pt + rgb("F7EE16"), right: none, insideH: none, insideV: none),
  cell-insets: ((0, 0, (top: 6pt, bottom: 6pt, left: 18pt, right: 18pt)),),
  cells: ([Text],))
''', encoding="utf-8")
    typst_to_docx(source, tmp_path / "first.docx")
    docx_to_typst(tmp_path / "first.docx", tmp_path / "restored", restore_source=False)
    restored = tmp_path / "restored/main.typ"
    assert "borders:" in restored.read_text(encoding="utf-8")
    typst.compile(str(restored))
    typst_to_docx(restored, tmp_path / "second.docx")
    first = Document(tmp_path / "first.docx").tables[0]
    second = Document(tmp_path / "second.docx").tables[0]
    for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
        a = first._tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:" + edge))
        b = second._tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:" + edge))
        assert dict(a.attrib) == dict(b.attrib)
    margins = lambda table: {n.tag: dict(n.attrib) for n in table.cell(0, 0)._tc.tcPr.find(qn("w:tcMar"))}
    assert margins(first) == margins(second)


def test_inline_image_retains_inherited_right_alignment(tmp_path: Path) -> None:
    Image.new("RGB", (40, 20), "red").save(tmp_path / "image.png")
    document = Document()
    document.styles["Normal"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    document.add_paragraph().add_run().add_picture(str(tmp_path / "image.png"))
    document.save(tmp_path / "source.docx")
    docx_to_typst(tmp_path / "source.docx", tmp_path / "restored")
    source = (tmp_path / "restored/main.typ").read_text(encoding="utf-8")
    assert 'align: "right"' in source
    typst_to_docx(tmp_path / "restored/main.typ", tmp_path / "second.docx")
    assert next(p for p in Document(tmp_path / "second.docx").paragraphs if p._p.xpath(".//w:drawing")).alignment == WD_ALIGN_PARAGRAPH.RIGHT


def test_vertical_gap_and_multiline_caption_do_not_leak_code(tmp_path: Path) -> None:
    shutil.copyfile(ROOT / "src/docx_typst/template.typ", tmp_path / "template.typ")
    source = tmp_path / "source.typ"
    source.write_text('''#import "template.typ": *
#show: docx-document.with(page: (paper: "a4", margin: 65pt))
The hospital's records remain authoritative.
#v(0.2cm) #text(
  size: 9pt, style: "italic",
)[Exceptions are escalated; the platform cannot clear billing.]
''', encoding="utf-8")
    typst_to_docx(source, tmp_path / "source.docx")
    text = " ".join(Document(tmp_path / "source.docx").element.body.xpath(".//w:t/text()"))
    assert "Exceptions are escalated" in text
    assert "#text" not in text and "v(0.2cm)" not in text


def test_word_table_grid_automatic_border_color_reconstructs_as_black(tmp_path: Path) -> None:
    word = Document()
    table = word.add_table(rows=2, cols=2)
    table.style = "Table Grid"
    table.cell(0, 0).text = "Grid"
    assert table._tbl.tblPr.find(qn("w:tblBorders")) is None
    assert all(edge.get(qn("w:color")) == "auto" for edge in
               table.style.element.find(qn("w:tblPr")).find(qn("w:tblBorders")))
    src = tmp_path / "word.docx"
    word.save(src)

    out = tmp_path / "reconstructed"
    docx_to_typst(src, out, restore_source=False, strict=True)
    entry = out / "main.typ"
    assert 'stroke: 0.5pt + rgb("#000000")' in entry.read_text(encoding="utf8")
    result = tmp_path / "roundtrip.docx"
    typst_to_docx(entry, result, strict=True)
    borders = Document(result).tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
    assert len(borders) == 6
    assert {el.get(qn("w:color")) for el in borders} == {"000000"}
    assert {el.get(qn("w:sz")) for el in borders} == {"4"}


def test_word_inherited_auto_borders_keep_direct_gray_and_nil_overrides(tmp_path: Path) -> None:
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml import OxmlElement

    word = Document()
    style = word.styles.add_style("Derived Grid", WD_STYLE_TYPE.TABLE)
    style.base_style = word.styles["Table Grid"]
    table = word.add_table(rows=2, cols=2)
    table.style = style
    table.cell(0, 0).text = "Overrides"
    props = OxmlElement("w:tblBorders")
    for edge, value, color in (("top", "single", "808080"), ("bottom", "nil", None),
                               ("left", "single", None)):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), value)
        node.set(qn("w:sz"), "4")
        if color:
            node.set(qn("w:color"), color)
        props.append(node)
    table._tbl.tblPr.append(props)
    src = tmp_path / "word.docx"
    word.save(src)

    out = tmp_path / "reconstructed"
    docx_to_typst(src, out, restore_source=False, strict=True)
    result = tmp_path / "roundtrip.docx"
    typst_to_docx(out / "main.typ", result, strict=True)
    borders = Document(result).tables[0]._tbl.tblPr.find(qn("w:tblBorders"))
    assert borders.find(qn("w:top")).get(qn("w:color")) == "808080"
    assert borders.find(qn("w:bottom")).get(qn("w:val")) == "nil"
    for edge in ("left", "right", "insideH", "insideV"):
        assert borders.find(qn(f"w:{edge}")).get(qn("w:color")) == "000000"


def test_inherited_theme_borders_reconstruct_to_measured_word_colors(tmp_path: Path) -> None:
    from docx.enum.style import WD_STYLE_TYPE
    from docx.oxml import OxmlElement

    word = Document()
    expected = ("4F81BD", "95B3D7", "365F91")
    for index, (transform, value) in enumerate((("themeTint", "FF"), ("themeTint", "99"), ("themeShade", "BF"))):
        parent = word.styles.add_style(f"Border Parent {index}", WD_STYLE_TYPE.TABLE)
        parent.base_style = word.styles["Table Grid"]
        props = OxmlElement("w:tblPr")
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "bottom", "left", "right", "insideH", "insideV"):
            border = OxmlElement(f"w:{edge}")
            for key, item in (("val", "single"), ("sz", "16"), ("color", "102030"), ("themeColor", "accent1")):
                border.set(qn(f"w:{key}"), item)
            if transform:
                border.set(qn(f"w:{transform}"), value)
            borders.append(border)
        props.append(borders)
        parent.element.append(props)
        child = word.styles.add_style(f"Border Child {index}", WD_STYLE_TYPE.TABLE)
        child.base_style = parent
        table = word.add_table(rows=2, cols=2)
        table.style = child
        table.cell(0, 0).text = f"Case {index}"
        if index == 1:
            overrides = OxmlElement("w:tblBorders")
            top = OxmlElement("w:top")
            for key, item in (("val", "single"), ("sz", "24"), ("color", "990066")):
                top.set(qn(f"w:{key}"), item)
            overrides.append(top)
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "nil")
            overrides.append(bottom)
            table._tbl.tblPr.append(overrides)

    src = tmp_path / "theme.docx"
    word.save(src)
    project_dir = tmp_path / "project"
    docx_to_typst(src, project_dir, restore_source=False, strict=True)
    entry = project_dir / "main.typ"
    content = entry.read_text(encoding="utf8")
    assert all(f'rgb("#{color}")' in content for color in (*expected, "990066"))
    output = tmp_path / "roundtrip.docx"
    typst_to_docx(entry, output, strict=True)
    for index, (table, rgb) in enumerate(zip(Document(output).tables, expected, strict=True)):
        borders = table._tbl.tblPr.find(qn("w:tblBorders"))
        assert len(borders) == 6
        for edge in borders:
            if index == 1 and edge.tag == qn("w:top"):
                assert edge.get(qn("w:color")) == "990066"
                assert edge.get(qn("w:sz")) == "24"
            elif index == 1 and edge.tag == qn("w:bottom"):
                assert edge.get(qn("w:val")) == "nil"
            else:
                assert edge.get(qn("w:color")) == rgb
                assert edge.get(qn("w:sz")) == "16"
