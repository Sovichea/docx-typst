"""Opt-in Word acceptance matrix: full presence/absence product of new feature families."""
from itertools import product
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
from zipfile import ZipFile
from xml.etree import ElementTree

from docx import Document
from docx.oxml.ns import qn
import pytest
import typst

from docx_typst import docx_to_typst, typst_to_docx

pytestmark = pytest.mark.skipif(
    sys.platform != "win32" or os.environ.get("DOCX_TYPST_DESKTOP_WORD_QA") != "1",
    reason="requires opt-in desktop Word",
)
CASES = tuple(product((False, True), repeat=4))  # tabs, outlines, references, notes
TEMPLATE = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"

STYLE = """#let docx-styles = (
  "Normal": (font: "Arial", size: 11pt, line-spacing-rule: "exact", line-spacing-pt: 16pt, before: 0pt, after: 4pt),
  "Heading 1": (font: "Arial", size: 17pt, bold: true, line-spacing-rule: "exact", line-spacing-pt: 22pt),
  "Heading 2": (font: "Arial", size: 14pt, bold: true, line-spacing-rule: "exact", line-spacing-pt: 19pt),
  "TOC 1": (font: "Arial", size: 10pt, line-spacing-rule: "exact", line-spacing-pt: 15pt),
  "TOC 2": (font: "Arial", size: 10pt, left-indent: 12pt, line-spacing-rule: "exact", line-spacing-pt: 15pt),
  "Table of Figures": (font: "Arial", size: 10pt, line-spacing-rule: "exact", line-spacing-pt: 15pt),
  "Caption": (font: "Arial", size: 10pt, line-spacing-rule: "exact", line-spacing-pt: 14pt),
  "Footnote Text": (font: "Arial", size: 9pt),
)
"""


def _para(content, args=""):
    return f"#docx-para(styles: docx-styles{args})[{content}]"


def _tabrow(prefix, dotted=False, short=False):
    stops = (34, 110, 190) if short else (96, 225, 425)
    leader = ', "dot"' if dotted else ""
    values = ", ".join(f'({pos}pt, "{align}"{leader})'
                       for pos, align in zip(stops, ("left", "center", "right")))
    return _para(
        f"{prefix}#docx-tab(){prefix}Left#docx-tab(){prefix}Center#docx-tab(){prefix}Right",
        f", tab-stops: ({values})",
    )


def _source(case):
    tabs, outlines, refs, notes = case
    rows = ['#import "template.typ": *', STYLE]
    header = f", header: [{_tabrow('HDR', True)}], header-distance: 21pt" if tabs else ""
    rows.append(
        '#show: docx-document.with(page: (paper: "a4", margin: '
        '(top: 63pt, left: 55pt, right: 55pt, bottom: 55pt))' + header + ')'
    )
    rows.append(_para("Acceptance record"))
    if outlines:
        for kind in ("contents", "figures", "tables"):
            rows.append(f'#docx-generated-list(styles: docx-styles, kind: "{kind}", depth: 2)')
    if refs:
        rows.append(_para(
            'Review #docx-cross-ref("SectionOne", hyperlink: true, cached: "System overview"). '
            'Evidence: #docx-cross-ref("FigureOne", cached: "Figure 1. Sensing path") and '
            '#docx-cross-ref("TableOne", cached: "Table 1: Status register"). '
            'Reference page #docx-cross-ref("SectionTwo", kind: "page", cached: "0").'
        ))
    if tabs:
        rows.extend((_tabrow("PLN"), _tabrow("DOT", True)))
    rows.append('#docx-heading(styles: docx-styles, style: "Heading 1", level: 1, bookmarks: ("SectionOne",))[System overview]')
    rows.append(_para('Controller accepted.#footnote[Native first note.]' if notes else "Controller accepted."))
    rows.append('#docx-caption(styles: docx-styles, kind: "figure", bookmarks: ("FigureOne",))[Sensing path]')
    # A deliberate break in a regression fixture is a predictable page-ref
    # stress case; this does not ask the two renderers to paginate prose alike.
    if refs:
        rows.append("#pagebreak()")
    rows.append('#docx-heading(styles: docx-styles, style: "Heading 2", level: 2, bookmarks: ("SectionTwo",))[Recorded results]')
    rows.append('#docx-caption(styles: docx-styles, kind: "table", separator: ": ", bookmarks: ("TableOne",))[Status register]')
    cell = _tabrow("CEL", True, short=True) if tabs else "Ready for handover"
    rows.append(f'#docx-table(columns: 1, widths: (206pt,), inset: 5pt, cells: ([{cell}],))')
    if notes:
        rows.append(_para('Second observation.#footnote[Native second note.]'))
    return "\n\n".join(rows)


WORD_BATCH = r"""
param([string]$inputName,[string]$savedName,[string]$pdfName)
$ErrorActionPreference='Stop'
$w=New-Object -ComObject Word.Application
$w.DisplayAlerts=0
try {
  foreach($case in Get-ChildItem -Directory -Filter 'case-*') {
    $d=$w.Documents.Open((Join-Path $case.FullName $inputName),$false,$false)
    try {
      1..2 | ForEach-Object {$d.Repaginate();$d.Fields.Update()|Out-Null}
      $d.SaveAs2((Join-Path $case.FullName $savedName))
      $d.ExportAsFixedFormat((Join-Path $case.FullName $pdfName),17)
      "$($case.Name) pages=$($d.ComputeStatistics(2)) contents=$($d.TablesOfContents.Count) caption-lists=$($d.TablesOfFigures.Count) notes=$($d.Footnotes.Count)"
    } finally {$d.Close(0)}
  }
} finally {$w.Quit()}
"""


def _word(root, *args):
    subprocess.run(
        [shutil.which("pwsh") or "powershell.exe", "-NoProfile", "-NonInteractive",
         "-ExecutionPolicy", "Bypass", "-File", str(root / "word.ps1"), *args],
        cwd=root, check=True, timeout=240,
    )


def _rect(doc, text):
    for page in doc:
        if found := page.search_for(text):
            return found[0]
    raise AssertionError(f"Missing rendered text: {text}")


def _norm_pdf(doc):
    return " ".join(" ".join(page.get_text().replace("\u2060", "") for page in doc).split())


def _assert_native(path, case):
    tabs, outlines, refs, notes = case
    word = Document(path)
    codes = " ".join(word.element.body.xpath(".//w:instrText/text()"))
    assert bool(re.search(r'\bTOC\s+\\o', codes)) is outlines
    assert ('\\c "Figure"' in codes) is outlines
    assert ('\\c "Table"' in codes) is outlines
    assert ("REF SectionOne" in codes) is refs
    assert ("PAGEREF SectionTwo" in codes) is refs
    assert "SEQ Figure" in codes and "SEQ Table" in codes
    ids = word.element.body.xpath(".//w:footnoteReference/@w:id")
    assert len(ids) == (2 if notes else 0)
    with ZipFile(path) as z:
        note_file = "word/footnotes.xml"
        real = [] if note_file not in z.namelist() else [
            n for n in ElementTree.fromstring(z.read(note_file)).findall(qn("w:footnote"))
            if n.get(qn("w:type")) in {None, "normal"}
        ]
        assert len(real) == (2 if notes else 0)
    actual = [p for p in word.paragraphs if p.text.startswith(("PLN\t", "DOT\t"))]
    assert len(actual) == (2 if tabs else 0)
    for para in actual:
        assert [s.alignment.name for s in para.paragraph_format.tab_stops] == ["LEFT", "CENTER", "RIGHT"]
        assert [s.position.pt for s in para.paragraph_format.tab_stops] == [96, 225, 425]
        assert all(s.leader.name == ("DOTS" if para.text.startswith("DOT") else "SPACES")
                   for s in para.paragraph_format.tab_stops)
    if tabs:
        header = word.sections[0].header.paragraphs[-1]._p
        cell = word.tables[0].cell(0, 0).paragraphs[-1]._p
        for paragraph in (header, cell):
            assert len(paragraph.xpath(".//w:r/w:tab")) == 3
            assert sorted(s.get(qn("w:val")) for s in paragraph.xpath("w:pPr/w:tabs/w:tab")) == [
                "center", "left", "right",
            ]


def _assert_layout(pdf, case, folder):
    tabs, outlines, refs, notes = case
    files = ["typst.pdf", "first-word.pdf", "round-word.pdf"]
    with pdf.open(folder / files[0]) as source, pdf.open(folder / files[1]) as first, pdf.open(folder / files[2]) as roundtrip:
        if tabs:
            for prefix in ("PLN", "DOT", "HDR", "CEL"):
                for suffix in ("Left", "Center", "Right"):
                    token = prefix + suffix
                    a, b, c = (_rect(doc, token) for doc in (source, first, roundtrip))
                    key = (lambda r: r.x0) if suffix == "Left" else (
                        (lambda r: (r.x0 + r.x1) / 2) if suffix == "Center" else (lambda r: r.x1)
                    )
                    assert abs(key(a) - key(b)) <= 0.65, (token, a, b)
                    assert abs(key(b) - key(c)) <= 0.2, (token, b, c)
        if outlines:
            for doc in (source, first, roundtrip):
                rendered = _norm_pdf(doc)
                assert rendered.count("System overview") >= 2
                assert rendered.count("Sensing path") >= 2
                assert rendered.count("Status register") >= 2
        if refs:
            for doc in (source, first, roundtrip):
                rendered = _norm_pdf(doc)
                assert "Reference page 2." in rendered, rendered
                assert "Error! Reference source not found" not in rendered
                assert "Sensing path" in rendered and "Status register" in rendered
        if notes:
            for doc in (source, first, roundtrip):
                rendered = _norm_pdf(doc)
                assert "Native first note." in rendered and "Native second note." in rendered
        assert "Acceptance record" in _norm_pdf(roundtrip)


def test_all_feature_family_combinations_in_real_word(tmp_path):
    pdf = pytest.importorskip("pymupdf")
    (tmp_path / "word.ps1").write_text(WORD_BATCH, encoding="utf-8")
    for index, case in enumerate(CASES):
        folder = tmp_path / f"case-{index:02d}"
        folder.mkdir()
        (folder / "template.typ").write_bytes(TEMPLATE.read_bytes())
        source = folder / "main.typ"
        source.write_text(_source(case), encoding="utf-8")
        (folder / "typst.pdf").write_bytes(typst.compile(str(source)))
        typst_to_docx(source, folder / "first.docx", strict=True)
    _word(tmp_path, "first.docx", "first-refreshed.docx", "first-word.pdf")
    for index, case in enumerate(CASES):
        folder = tmp_path / f"case-{index:02d}"
        first = folder / "first-refreshed.docx"
        _assert_native(first, case)
        project = folder / "reconstructed"
        assert not docx_to_typst(first, project, restore_source=False, strict=True)["diagnostics"], case
        typst.compile(str(project / "main.typ"))
        assert not typst_to_docx(project / "main.typ", folder / "round.docx", strict=True)["diagnostics"], case
    _word(tmp_path, "round.docx", "round-refreshed.docx", "round-word.pdf")
    for index, case in enumerate(CASES):
        folder = tmp_path / f"case-{index:02d}"
        try:
            _assert_native(folder / "round-refreshed.docx", case)
            _assert_layout(pdf, case, folder)
        except AssertionError as exc:
            raise AssertionError(f"{folder.name} tabs/outlines/references/notes={case}: {exc}") from exc
