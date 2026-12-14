import json

import pytest
from docx import Document
from PIL import Image

from docx_typst.typst_to_docx import convert


def test_strict_reports_visible_loss_and_does_not_replace_output(tmp_path):
    (tmp_path / "prices.typ").write_text(
        '#let prices() = table[USD 700]\n', encoding="utf-8"
    )
    source = tmp_path / "main.typ"
    source.write_text(
        '#import "prices.typ": prices\n'
        '#let customer = [Acme]\n'
        '= Quotation\n'
        '#prices()\n'
        '#table(columns: 2, [Terms], customer)\n'
        'Prepared for #customer.\n',
        encoding="utf-8",
    )
    target = tmp_path / "draft.docx"
    with pytest.raises(RuntimeError, match="content loss"):
        convert(source, target, strict=True)
    assert not target.exists()
    target.write_bytes(b"older file remains intact")
    with pytest.raises(RuntimeError, match="content loss"):
        convert(source, target, strict=True)
    assert target.read_bytes() == b"older file remains intact"
    report = json.loads((tmp_path / "conversion_report.json").read_text())
    assert report["status"] == "rejected"
    issues = {item["issue"]: item for item in report["diagnostics"]}
    assert issues["unresolved_visible_expression"]["source_type"] == "prices"
    assert issues["unresolved_visible_expression"]["location"] == "body:line:4"
    assert "unresolved_cells" in issues
    assert "unresolved_inline_expression" in issues
    assert convert(source, target)["status"] == "completed_with_warnings"
    assert target.read_bytes().startswith(b"PK")


def test_strict_preserves_nested_figure_and_scalar_grid(tmp_path):
    Image.new("RGB", (100, 55), "#256354").save(tmp_path / "chart.png")
    source = tmp_path / "main.typ"
    source.write_text(
        '= Schedule\n'
        '#grid(columns: 1fr, [Editable schedule row])\n'
        '#figure(caption: [Native chart caption])[\n'
        '  #align(center)[#image("chart.png", width: 120pt)]\n'
        ']\n',
        encoding="utf-8",
    )
    target = tmp_path / "quote.docx"
    report = convert(source, target, strict=True)
    assert report["status"] == "completed"
    assert not report["diagnostics"]
    word = Document(target)
    assert len(word.inline_shapes) == 1
    assert word.tables[0].cell(0, 0).text == "Editable schedule row"
    assert "Native chart caption" in [p.text for p in word.paragraphs]


def test_strict_does_not_ignore_unmapped_document_template(tmp_path):
    source = tmp_path / "main.typ"
    source.write_text(
        '#let quotation(body) = { set page(header: [My logo]); body }\n'
        '#show: quotation\n'
        'Commercial text\n',
        encoding="utf-8",
    )
    with pytest.raises(RuntimeError, match="content loss"):
        convert(source, tmp_path / "quote.docx", strict=True)
    report = json.loads((tmp_path / "conversion_report.json").read_text())
    assert report["diagnostics"][0]["issue"] == "opaque_document_template"
