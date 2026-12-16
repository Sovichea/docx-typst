"""Opt-in desktop Word test: DOCX_TYPST_DESKTOP_WORD_QA=1 on Windows."""
import os
from pathlib import Path
import shutil
import subprocess
import sys
from zipfile import ZipFile

from lxml import etree
import pytest
import typst

from docx_typst import docx_to_typst, typst_to_docx


@pytest.mark.skipif(
    sys.platform != "win32" or os.environ.get("DOCX_TYPST_DESKTOP_WORD_QA") != "1",
    reason="requires explicitly enabled desktop Microsoft Word",
)
def test_footnotes_keep_live_cross_references_and_formatting(tmp_path):
    fitz = pytest.importorskip("pymupdf")
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    shutil.copyfile(template, tmp_path / "template.typ")
    source = tmp_path / "main.typ"
    source.write_text(r'''#import "template.typ": *
#let docx-styles = (
  "Normal": (font: "Arial", size: 11pt),
  "Footnote Text": (font: "Arial", size: 10pt),
)
#show: docx-document.with(page: (paper: "a4", margin: 54pt))
#docx-heading(styles: docx-styles, level: 1, bookmarks: ("Methods",))[TargetMethods]
#docx-caption(styles: docx-styles, kind: "figure", bookmarks: ("Chart",))[TargetChart]
#docx-para(styles: docx-styles)[
  FirstCall#footnote[
    #docx-para(styles: docx-styles, style: "Footnote Text", footnote-first: true)[
      *NoteOpening*: #docx-cross-ref("Methods", kind: "text", hyperlink: true, cached: "TargetMethods")
    ]
    #docx-para(styles: docx-styles, style: "Footnote Text")[
      NoteContinuation #link("https://example.com")[EvidenceLink],
      #docx-cross-ref("Chart", kind: "text", cached: "Figure 1. TargetChart").
    ]
  ] and SecondCall#footnote[
    #docx-para(styles: docx-styles, style: "Footnote Text", footnote-first: true)[
      NotePage #docx-cross-ref("Chart", kind: "page", hyperlink: true, cached: "1").
    ]
  ].
]
''', encoding="utf-8")
    preview = typst.compile(str(source))
    native = tmp_path / "native.docx"
    assert typst_to_docx(source, native, strict=True)["diagnostics"] == []
    script = tmp_path / "word.ps1"
    script.write_text(r'''
$ErrorActionPreference='Stop'
$w=New-Object -ComObject Word.Application
$w.DisplayAlerts=0
try {
  $doc=$w.Documents.Open((Join-Path $PWD 'native.docx'),$false,$false)
  try {
    1..2 | ForEach-Object {
      $doc.Repaginate()
      foreach ($story in $doc.StoryRanges) { $story.Fields.Update() | Out-Null }
    }
    $doc.SaveAs2((Join-Path $PWD 'updated.docx'),16)
    $doc.ExportAsFixedFormat((Join-Path $PWD 'word.pdf'),17)
  } finally {$doc.Close(0)}
} finally {$w.Quit(0)}
''', encoding="utf-8")
    subprocess.run([shutil.which("pwsh") or "powershell.exe", "-NoProfile", "-NonInteractive",
                    "-ExecutionPolicy", "Bypass", "-File", str(script)], cwd=tmp_path,
                   check=True, timeout=90)
    reconstructed = tmp_path / "reconstructed"
    assert docx_to_typst(tmp_path / "updated.docx", reconstructed, restore_source=False,
                         strict=True)["diagnostics"] == []
    restored = reconstructed / "main.typ"
    restored_pdf = typst.compile(str(restored))
    reexport = tmp_path / "reexport.docx"
    assert typst_to_docx(restored, reexport, strict=True)["diagnostics"] == []
    n = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with ZipFile(reexport) as archive:
        notes = etree.fromstring(archive.read("word/footnotes.xml"))
        first, second = notes.xpath("w:footnote[not(@w:type)]", namespaces=n)
        assert len(first.xpath("w:p", namespaces=n)) == 2
        assert first.xpath(".//w:r[w:rPr/w:b]/w:t/text()", namespaces=n) == ["NoteOpening"]
        assert first.xpath(".//w:hyperlink//w:t/text()", namespaces=n) == ["EvidenceLink"]
        assert [i.strip() for i in first.xpath(".//w:fldSimple/@w:instr", namespaces=n)] == [
            r"REF Methods \h", "REF Chart"]
        assert [i.strip() for i in second.xpath(".//w:fldSimple/@w:instr", namespaces=n)] == [
            r"PAGEREF Chart \h"]
    for contents in (preview, (tmp_path / "word.pdf").read_bytes(), restored_pdf):
        doc = fitz.open(stream=contents, filetype="pdf")
        page = doc[0]
        pos = {entry[4]: (entry[0], entry[1]) for entry in page.get_text("words")
               if entry[4] in {"NoteOpening:", "NoteContinuation", "NotePage"}}
        # Compare editable note ordering and placement below body, not pagination.
        assert set(pos) == {"NoteOpening:", "NoteContinuation", "NotePage"}
        assert pos["NoteOpening:"][1] < pos["NoteContinuation"][1] < pos["NotePage"][1]
        assert all(abs(x - 54) < 12 for x, _ in pos.values())
