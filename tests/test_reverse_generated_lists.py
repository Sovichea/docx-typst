from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_typst import docx_to_typst


def _append(paragraph, tag, value=None, text=None):
    run = paragraph.add_run()._r
    node = OxmlElement("w:" + tag)
    if value is not None:
        node.set(qn("w:fldCharType"), value)
    node.text = text
    run.append(node)


def test_word_generated_lists_import_without_duplicate_cached_entries(tmp_path):
    word = Document()
    for name in ("toc 1", "toc 2", "toc 9", "table of figures"):
        style = word.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = "Calibri"
        style.font.size = Pt(13)
        style.paragraph_format.left_indent = Pt(18)
    p = word.add_paragraph()
    _append(p, "fldChar", "begin")
    _append(p, "instrText", text=" TO")
    _append(p, "instrText", text='C \\o "1-2" \\h \\z \\u ')
    _append(p, "fldChar", "separate")
    middle = word.add_paragraph("Cached chapter")
    _append(middle, "fldChar", "begin")
    _append(middle, "instrText", text=" PAGEREF chapter ")
    _append(middle, "fldChar", "separate")
    middle.add_run("2")
    _append(middle, "fldChar", "end")
    closing = word.add_paragraph()
    _append(closing, "fldChar", "end")
    closing.add_run("Body attached to field end")

    for kind in ("Figure", "Table"):
        field = OxmlElement("w:fldSimple")
        field.set(qn("w:instr"), f' TOC \\c "{kind}" \\h \\z ')
        word.add_paragraph()._p.append(field)
    word.add_paragraph("Final body")
    source = tmp_path / "lists.docx"
    word.save(source)
    project = tmp_path / "typst"
    docx_to_typst(source, project, restore_source=False, strict=True)
    result = (project / "main.typ").read_text(encoding="utf-8")
    assert '#docx-generated-list(kind: "contents", depth: 2, styles: docx-styles)' in result
    assert '#docx-generated-list(kind: "figures", depth: 3, styles: docx-styles)' in result
    assert '#docx-generated-list(kind: "tables", depth: 3, styles: docx-styles)' in result
    for name in ("TOC 1", "TOC 2", "TOC 9", "Table of Figures"):
        line = next(line for line in result.splitlines() if f'"{name}": (' in line)
        assert 'font: "Calibri", size: 13pt' in line
        assert "left-indent: 18pt" in line
    assert "Cached chapter" not in result
    assert "Final body" in result
    assert "Body attached to field end" in result


def test_conventional_caption_keeps_suffix_and_word_bookmark(tmp_path):
    word = Document()
    p = word.add_paragraph(style="Caption")
    bookmark = OxmlElement("w:bookmarkStart")
    bookmark.set(qn("w:id"), "44")
    bookmark.set(qn("w:name"), "fixture_figure")
    p._p.append(bookmark)
    p.add_run("Figure ")
    _append(p, "fldChar", "begin")
    _append(p, "instrText", text=r" SEQ Figure \* ARABIC ")
    _append(p, "fldChar", "separate")
    p.add_run("1")
    _append(p, "fldChar", "end")
    p.add_run(": ")
    p.add_run("Workflow").bold = True
    source = tmp_path / "caption.docx"
    word.save(source)
    project = tmp_path / "conversion"
    report = docx_to_typst(source, project, strict=True)
    assert not any(d["issue"] == "field_seq" for d in report["diagnostics"])
    assert '#docx-caption(styles: docx-styles, kind: "figure", style: "Caption", separator: ": ", bookmarks: ("fixture_figure",))[Workflow]' in (
        project / "main.typ").read_text(encoding="utf-8")
