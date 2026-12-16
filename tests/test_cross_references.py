from pathlib import Path
import typst
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from docx_typst import docx_to_typst, typst_to_docx
from docx_typst.cross_references import parse_reference


def test_cross_references_reconstruct_both_ways(tmp_path):
    source = tmp_path / "main.typ"
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source.write_text(r'''#import "template.typ": *
#docx-heading(level: 1, bookmarks: ("Methods",))[Methods]
#docx-para(bookmarks: ("_Ref42",))[Figure 1: Site plan]
#docx-para(bookmarks: ("Table1",))[Table 1: Work plan]
#docx-para()[See #docx-cross-ref("Methods", kind: "text", hyperlink: true, cached: "Methods"),
#docx-cross-ref("_Ref42", kind: "text", cached: "Figure 1: Site plan") and
#docx-cross-ref("Table1", kind: "page", cached: "1").]
''', encoding="utf-8")
    assert typst.compile(str(source)).startswith(b"%PDF")
    out = tmp_path / "out.docx"
    typst_to_docx(source, out, strict=True)
    project = tmp_path / "reconstructed"
    docx_to_typst(out, project, restore_source=False, strict=True)
    reconstructed = project / "main.typ"
    recovered = reconstructed.read_text(encoding="utf-8")
    assert '#docx-cross-ref("_Ref42", kind: "text", hyperlink: false, cached: "Figure 1: Site plan")' in recovered
    assert 'bookmarks: ("_Ref42",)' in recovered
    assert typst.compile(str(reconstructed)).startswith(b"%PDF")
    out2 = tmp_path / "out2.docx"
    typst_to_docx(reconstructed, out2, strict=True)
    for path in (out, out2):
        doc = Document(path)
        fields = doc.element.body.xpath(".//w:fldSimple")
        assert [field.get(qn("w:instr")).strip() for field in fields] == [r"REF Methods \h", "REF _Ref42", "PAGEREF Table1"]
        assert ["".join((node.text or "" for node in field.iter(qn("w:t")))) for field in fields] == ["Methods", "Figure 1: Site plan", "1"]
        assert [name for name in doc.element.body.xpath(".//w:bookmarkStart/@w:name")
                if name != "_dxt_document_end"] == ["Methods", "_Ref42", "Table1"]


def test_native_complex_field_reconstructs_and_unsupported_switch_is_rejected(tmp_path):
    assert parse_reference(r'REF Meth \n \h') is None
    assert parse_reference(r'PAGEREF "Meth" \h \* MERGEFORMAT') == ("page", "Meth", True)
    doc = Document()
    paragraph = doc.add_paragraph()
    for name, value in [("begin", None), ("instruction", r' REF _Ref42 \h \* CHARFORMAT '),
                        ("separate", None), ("cache", "Cached title"), ("end", None)]:
        rr = paragraph.add_run(value if name == "cache" else "")
        if name == "instruction":
            node = OxmlElement("w:instrText")
            node.text = value
        elif name == "cache":
            continue
        else:
            node = OxmlElement("w:fldChar")
            node.set(qn("w:fldCharType"), name)
        rr._r.append(node)
    src = tmp_path / "complex.docx"
    doc.save(src)
    output = tmp_path / "typst"
    docx_to_typst(src, output, restore_source=False, strict=True)
    text = (output / "main.typ").read_text(encoding="utf-8")
    assert '#docx-cross-ref("_Ref42", kind: "text", hyperlink: true, cached: "Cached title")' in text




def test_partial_caption_reference_is_not_silently_widened(tmp_path):
    doc = Document()
    caption = doc.add_paragraph()
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), "42")
    start.set(qn("w:name"), "_Ref42")
    caption._p.append(start)
    caption.add_run("Figure 1")
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "42")
    caption._p.append(end)
    caption.add_run(": Site plan")
    reference = doc.add_paragraph("See ")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), r"REF _Ref42 \h")
    cached = reference.add_run("Figure 1")
    field.append(cached._r)
    reference._p.append(field)
    doc.save(tmp_path / "source.docx")
    output = tmp_path / "typst"
    report = docx_to_typst(tmp_path / "source.docx", output, restore_source=False, strict=True)
    text = (output / "main.typ").read_text(encoding="utf-8")
    assert "#docx-cross-ref" not in text
    assert "See Figure 1" in text
    assert any(row["issue"] == "partial_ref_bookmark" for row in report["diagnostics"])
