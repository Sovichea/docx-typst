"""Opt-in desktop Microsoft Word regression (see module command below).

Run on Windows with Word and PyMuPDF installed:
    $env:DOCX_TYPST_DESKTOP_WORD_QA = "1"
    python -m pytest -q tests/test_desktop_word_generated_list_fidelity.py
"""

import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest
import typst

from docx_typst import docx_to_typst, typst_to_docx


pytestmark = pytest.mark.skipif(
    sys.platform != "win32" or os.environ.get("DOCX_TYPST_DESKTOP_WORD_QA") != "1",
    reason="requires explicitly enabled desktop Microsoft Word",
)


@pytest.mark.parametrize(("face", "size", "pitch"), [("Georgia", 12, 21), ("Arial", 10, 18)])
def test_native_list_layout_matches_typst_without_document_offsets(tmp_path, face, size, pitch):
    pdf = pytest.importorskip("pymupdf")
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    style = f'font: "{face}", size: {size}pt, line-spacing-rule: "exact", line-spacing-pt: {pitch}pt'
    source.write_text(
        '#import "template.typ": *\n'
        '#let docx-styles = (\n'
        ' "Normal": (font: "Arial", size: 11pt, line-spacing-rule: "exact", line-spacing-pt: 16pt, before: 0pt, after: 0pt),\n'
        ' "Heading 1": (font: "Arial", size: 20pt, bold: true, fill: rgb("#08736B")),\n'
        ' "Heading 2": (font: "Arial", size: 16pt, bold: true),\n'
        f' "TOC 1": ({style}, bold: false),\n'
        f' "TOC 2": ({style}, left-indent: 14pt),\n'
        f' "Table of Figures": ({style}),\n'
        ')\n'
        '#show: docx-document.with(page: (paper: "a4", margin: (top: 55pt, left: 55pt, right: 55pt, bottom: 55pt)))\n'
        '#docx-para(styles: docx-styles)[Contents title]\n'
        '#docx-generated-list(styles: docx-styles, kind: "contents", depth: 2)\n'
        '#docx-para(styles: docx-styles)[Figures title]\n'
        '#docx-generated-list(styles: docx-styles, kind: "figures")\n'
        '#docx-para(styles: docx-styles)[Tables title]\n'
        '#docx-generated-list(styles: docx-styles, kind: "tables")\n'
        '#docx-para(styles: docx-styles)[Body marker]\n'
        '#docx-heading(styles: docx-styles, style: "Heading 1", level: 1)[System review]\n'
        '#docx-heading(styles: docx-styles, style: "Heading 2", level: 2)[Transfer checks]\n'
        '#docx-heading(styles: docx-styles, style: "Heading 1", level: 1)[Analysis]\n'
        '#docx-caption(styles: docx-styles, kind: "figure")[Circuit overview]\n'
        '#docx-caption(styles: docx-styles, kind: "table", separator: ": ")[Measured values]\n',
        encoding="utf-8",
    )
    typst_pdf = tmp_path / "typst.pdf"
    typst_pdf.write_bytes(typst.compile(str(source)))
    native = tmp_path / "native.docx"
    assert not typst_to_docx(source, native, strict=True)["diagnostics"]
    command = tmp_path / "word.ps1"
    command.write_text(
        "$ErrorActionPreference='Stop'\n"
        "$w=New-Object -ComObject Word.Application\n"
        "$w.DisplayAlerts=0\n"
        "try {\n"
        "  $d=$w.Documents.Open((Join-Path $PWD 'native.docx'),$false,$false)\n"
        "  try {\n"
        "    1..2|ForEach-Object {$d.Repaginate();$d.Fields.Update()|Out-Null}\n"
        "    $d.SaveAs2((Join-Path $PWD 'updated.docx'))\n"
        "    $d.ExportAsFixedFormat((Join-Path $PWD 'word.pdf'),17)\n"
        "  } finally {$d.Close(0)}\n"
        "} finally {$w.Quit()}\n",
        encoding="utf-8",
    )
    subprocess.run([shutil.which("pwsh") or "powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                    "-File", str(command)], cwd=tmp_path, timeout=90, check=True)
    # Reconstruct from Word's real expanded fields, not from our authored XML,
    # and verify that the shared styles still produce the same native anchors.
    reconstructed = tmp_path / "reconstructed"
    assert not docx_to_typst(tmp_path / "updated.docx", reconstructed, restore_source=False, strict=True)[
        "diagnostics"]
    reconstructed_pdf = typst.compile(str(reconstructed / "main.typ"))

    labels = ("System review", "Transfer checks", "Analysis", "Figure 1.", "Table 1:")

    def anchor(page, label):
        for block in page.get_text("dict")["blocks"]:
            for line in block.get("lines", []):
                for span in line["spans"]:
                    if " ".join(span["text"].split()).replace(chr(65533), " ").startswith(label):
                        return (*span["origin"], span["size"], span["font"])
        raise AssertionError(f"Missing list entry {label}")

    with pdf.open(typst_pdf) as t, pdf.open(tmp_path / "word.pdf") as w:
        for label in labels:
            a, b = anchor(t[0], label), anchor(w[0], label)
            assert face.lower() in a[3].lower() and face.lower() in b[3].lower()
            assert abs(a[0] - b[0]) < 0.15
            assert abs(a[1] - b[1]) < 0.5
            assert abs(a[2] - b[2]) < 0.05
    assert reconstructed_pdf.startswith(b"%PDF")
