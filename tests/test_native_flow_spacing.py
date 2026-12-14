from pathlib import Path

from docx import Document

from docx_typst.typst_to_docx import convert


def test_literal_native_heading_metrics_and_body_leading(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setattr("docx_typst.text_bounds.cap_height", lambda _font, size: size * 0.65)
    source = tmp_path / "source.typ"
    source.write_text(
        '#set text(font: "Calibri", size: 10.5pt)\n'
        '#set par(leading: 5pt, spacing: 8pt)\n'
        '#show heading.where(level: 1): set block(above: 15pt, below: 9pt)\n'
        '#show heading.where(level: 1): set text(size: 15.5pt, fill: rgb("#1c3955"))\n'
        '#show heading.where(level: 2): set block(above: 11pt, below: 5.5pt)\n'
        '#show heading.where(level: 2): set text(size: 11.5pt)\n'
        'Body paragraph.\n\n= Main heading\nBody between.\n\n== Subheading\nClosing paragraph.\n',
        encoding="utf-8",
    )
    output = tmp_path / "text.docx"
    assert convert(source, output, strict=True)["status"] == "completed"
    doc = Document(output)
    assert [doc.styles[s].font.size.pt for s in ("Normal", "Heading 1", "Heading 2")] == [10.5, 15.5, 11.5]
    assert str(doc.styles["Heading 1"].font.color.rgb) == "1C3955"
    body, h1, _, h2, _ = doc.paragraphs
    assert body.paragraph_format.space_after.pt == 3
    assert abs(body.paragraph_format.line_spacing.pt - (10.5 * 0.65 + 5)) <= 0.05
    assert h1.paragraph_format.space_before.pt == 10
    assert h1.paragraph_format.space_after.pt == 4
    assert h2.paragraph_format.space_before.pt == 6
    assert h2.paragraph_format.space_after.pt == 0.5


def test_unbreakable_literal_table_chains_rows_not_following_paragraph(tmp_path: Path) -> None:
    source = tmp_path / "source.typ"
    source.write_text(
        '#block(breakable: false)[#table(columns: 1, [First], [Second], [Last])]\n'
        'Following paragraph.\n\n'
        '#block(breakable: true)[#table(columns: 1, [Split first], [Split last])]\n',
        encoding="utf-8",
    )
    dest = tmp_path / "table.docx"
    convert(source, dest, strict=True)
    first, second = Document(dest).tables
    assert [row.cells[0].paragraphs[0].paragraph_format.keep_with_next for row in first.rows] == [True, True, None]
    assert all(row.cells[0].paragraphs[0].paragraph_format.keep_with_next is None for row in second.rows)
