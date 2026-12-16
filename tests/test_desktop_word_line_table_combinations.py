"""Opt-in Windows desktop Word spacing and table regression.

Set DOCX_TYPST_DESKTOP_WORD_QA=1 and run this module with pytest and PyMuPDF.
"""
import os
import shutil
import subprocess
import sys

import pytest
import typst
from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from docx_typst import docx_to_typst, typst_to_docx


pytestmark = pytest.mark.skipif(
    sys.platform != "win32" or os.environ.get("DOCX_TYPST_DESKTOP_WORD_QA") != "1",
    reason="requires explicitly enabled desktop Microsoft Word",
)


def _line(p, labels, rule, pitch, *, size=None, before=0, after=0):
    fmt = p.paragraph_format
    fmt.line_spacing = Pt(pitch) if rule in (WD_LINE_SPACING.EXACTLY, WD_LINE_SPACING.AT_LEAST) else pitch
    fmt.line_spacing_rule = rule
    fmt.space_before, fmt.space_after = Pt(before), Pt(after)
    for i, label in enumerate(labels):
        if i:
            p.add_run().add_break()
        r = p.add_run(label)
        if size is not None:
            r.font.size = Pt(size)
            r.bold = True


def _margin(cell, **values):
    margins = OxmlElement("w:tcMar")
    for side, value in values.items():
        edge = OxmlElement(f"w:{side}")
        edge.set(qn("w:w"), str(value * 20))
        edge.set(qn("w:type"), "dxa")
        margins.append(edge)
    cell._tc.get_or_add_tcPr().append(margins)


def _inspection_report(path):
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = "Arial", Pt(11)
    normal.paragraph_format.space_before = normal.paragraph_format.space_after = Pt(0)
    _line(doc.add_paragraph(), ["Facility renewal assessment"], WD_LINE_SPACING.AT_LEAST, 38, size=29, after=9)
    _line(doc.add_paragraph(), ["Inspection scope", "Baseline survey"], WD_LINE_SPACING.SINGLE, 1, before=5)
    _line(doc.add_paragraph(), ["Pump condition", "Valve condition"], WD_LINE_SPACING.MULTIPLE, 1.35)
    _line(doc.add_paragraph(), ["Service checklist", "Measured flow"], WD_LINE_SPACING.EXACTLY, 19)
    tall = doc.add_paragraph()
    _line(tall, ["Motor assessment", "Bearing clearance", "Followup notes"], WD_LINE_SPACING.AT_LEAST, 24)
    tall.runs[2].font.size = Pt(31)
    tall.runs[2].bold = True
    table = doc.add_table(rows=3, cols=2)
    table.style, table.autofit = "Table Grid", False
    for col in table.columns:
        col.width = Pt(160)
    for row in table.rows:
        for cell in row.cells:
            cell.width = Pt(160)
    _line(table.cell(0, 0).paragraphs[0], ["Measured load", "Capacity reserve"], WD_LINE_SPACING.EXACTLY, 18)
    right = table.cell(0, 1)
    _margin(right, top=8, bottom=7, left=12, right=4)
    _line(right.paragraphs[0], ["Alarm threshold", "Inspection interval"], WD_LINE_SPACING.AT_LEAST, 24, size=14)
    merged = table.cell(1, 0).merge(table.cell(2, 0))
    _margin(merged, top=6, bottom=9, left=10, right=5)
    _line(merged.paragraphs[0], ["Renewal priority"], WD_LINE_SPACING.SINGLE, 1, size=15)
    _line(table.cell(1, 1).paragraphs[0], ["Short term"], WD_LINE_SPACING.SINGLE, 1)
    _line(table.cell(2, 1).paragraphs[0], ["Long term"], WD_LINE_SPACING.SINGLE, 1)
    doc.save(path)


def _anchors(pdf, path):
    with pdf.open(path) as doc:
        page = doc[0]
        return {
            span["text"].strip(): (*span["origin"], span["size"])
            for block in page.get_text("dict")["blocks"]
            for line in block.get("lines", [])
            for span in line["spans"]
            if span["text"].strip()
        }


@pytest.fixture(scope="module")
def benchmark(tmp_path_factory):
    tmp_path = tmp_path_factory.mktemp("word-line-and-table")
    pdf = pytest.importorskip("pymupdf")
    original = tmp_path / "original.docx"
    _inspection_report(original)
    project = tmp_path / "reconstructed"
    assert not docx_to_typst(original, project, restore_source=False, strict=True)["diagnostics"]
    source = project / "main.typ"
    rendered = tmp_path / "typst.pdf"
    rendered.write_bytes(typst.compile(source))
    replay = tmp_path / "replayed.docx"
    assert not typst_to_docx(source, replay, strict=True)["diagnostics"]
    assert Document(replay).tables[0].cell(2, 0).text == "Renewal priority"

    script = tmp_path / "render.ps1"
    script.write_text(
        "$ErrorActionPreference='Stop'\n"
        "$w=New-Object -ComObject Word.Application\n"
        "$w.DisplayAlerts=0\n"
        "try {\n"
        "  foreach($name in @('original','replayed')) {\n"
        "    $d=$w.Documents.Open((Join-Path $PWD (\"$name.docx\")),$false,$true)\n"
        "    try {$d.Repaginate();$d.ExportAsFixedFormat((Join-Path $PWD (\"$name.pdf\")),17)}\n"
        "    finally {$d.Close(0)}\n"
        "  }\n"
        "} finally {$w.Quit()}\n",
        encoding="utf-8",
    )
    subprocess.run(
        [shutil.which("pwsh") or "powershell.exe", "-NoProfile", "-NonInteractive",
         "-ExecutionPolicy", "Bypass", "-File", str(script)],
        cwd=tmp_path, check=True, timeout=90,
    )
    word = _anchors(pdf, tmp_path / "original.pdf")
    back = _anchors(pdf, tmp_path / "replayed.pdf")
    typ = _anchors(pdf, rendered)
    return word, back, typ


def test_native_roundtrip_preserves_spacing_and_table_anchors(benchmark):
    word, back, _ = benchmark
    assert word.keys() == back.keys()
    for label, coordinates in word.items():
        assert back[label] == pytest.approx(coordinates, abs=0.12), label


def _preview_gap(a, b, axis=1):
    return pytest.param(a, b, axis, id=f"{a} -> {b}")


@pytest.mark.parametrize(("a", "b", "axis"), [
    _preview_gap("Service checklist", "Measured flow"),
    _preview_gap("Bearing clearance", "Followup notes"),
    _preview_gap("Measured load", "Capacity reserve"),
    _preview_gap("Measured load", "Renewal priority", 0),
    _preview_gap("Alarm threshold", "Short term", 0),
    _preview_gap("Facility renewal assessment", "Inspection scope"),
    _preview_gap("Inspection scope", "Baseline survey"),
    _preview_gap("Pump condition", "Valve condition"),
    _preview_gap("Motor assessment", "Bearing clearance"),
    _preview_gap("Alarm threshold", "Inspection interval"),
    _preview_gap("Measured load", "Alarm threshold"),
    _preview_gap("Short term", "Long term"),
])
def test_typst_preview_baselines_and_insets(benchmark, a, b, axis):
    word, _, typ = benchmark
    assert typ[b][axis] - typ[a][axis] == pytest.approx(word[b][axis] - word[a][axis], abs=0.5)
