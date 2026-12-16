"""Native Word checks for mixed flow, caption attachment, and authored line boxes."""
import os
import pytest
from docx import Document
from docx.oxml.ns import qn

from docx_typst import docx_to_typst, typst_to_docx
from test_desktop_word_feature_matrix import TEMPLATE, WORD_BATCH, _word

pytestmark = pytest.mark.skipif(
    os.name != "nt" or os.environ.get("DOCX_TYPST_DESKTOP_WORD_QA") != "1",
    reason="requires opt-in desktop Microsoft Word",
)

SETUP = '''
#import "template.typ": *
#let docx-styles = (
  "Normal": (font: "Arial", size: 11pt, line-spacing-pt: 16pt, before: 0pt, after: 0pt),
  "Heading 1": (font: "Arial", size: 15pt, bold: true, line-spacing-pt: 21pt, before: 0pt, after: 0pt),
  "Caption": (font: "Arial", size: 9pt, before: 7pt, after: 5pt),
  "Footnote Text": (font: "Georgia", size: 8pt, fill: rgb("#365A65")),
  "Review Detail": (font: "Arial", size: 11pt, before: 6pt, after: 0pt),
)
#show: docx-document.with(styles: docx-styles, page: (width: 340pt, height: 260pt, margin: 24pt))
#docx-generated-list(styles: docx-styles, kind: "contents")
#docx-generated-list(styles: docx-styles, kind: "figures")
#docx-generated-list(styles: docx-styles, kind: "tables")
#docx-heading(styles: docx-styles, level: 1, style: "Heading 1", bookmarks: ("Trial",))[Trial protocol]
#docx-para(styles: docx-styles, tab-stops: ((138pt, "right", "dot"),))[Identification #docx-tab()AB-39]
#docx-para(styles: docx-styles, after: 3pt)[First measured line#linebreak()Second measured line]
#docx-para(styles: docx-styles, style: "Review Detail")[First inherited line#linebreak()Second inherited line]
#docx-para(styles: docx-styles)[See #docx-cross-ref("Trial", cached: "Trial protocol").#footnote[Check loads before entering the enclosure.]]
#docx-image("figure.png", width: 180pt, height: 94pt, fit: "stretch", before: 5pt, after: 4pt, keep-with-next: true)
#docx-caption(styles: docx-styles, kind: "figure")[Cabinet diagram]
#docx-caption(styles: docx-styles, kind: "table", keep-with-next: true)[Status register]
#docx-table(columns: 2, widths: (130pt, 110pt), inset: (top: 6pt, bottom: 2pt, left: 8pt, right: 5pt),
  cells: ([Measured load], [Accepted], [Backup relay], [Verified]))
'''


def _verify(doc, case):
    image_pages = [page.number for page in doc if page.get_image_info()]
    # The list of figures also names the caption. The last occurrence is live.
    captions = [page.number for page in doc if page.search_for("Cabinet diagram")]
    assert image_pages == [captions[-1]], case
    def anchor(phrase):
        return next((page.number, hits[0].y0) for page in doc
                    if (hits := page.search_for(phrase)))

    anchors = [anchor(phrase) for phrase in ("First measured line", "Second measured line",
                                            "First inherited line", "Second inherited line")]
    assert len({number for number, _ in anchors}) == 1, (case, anchors)
    positions = [y for _, y in anchors]
    assert [b - a for a, b in zip(positions, positions[1:])] == pytest.approx(
        [16, 22, 16], abs=0.15), case
    notes = [(page.number, span) for page in doc for block in page.get_text("dict")["blocks"]
             for line in block.get("lines", []) for span in line["spans"]
             if "Check loads" in span["text"]]
    assert len(notes) == 1, (case, notes)
    note_page, note = notes[0]
    assert "Georgia" in note["font"], (case, note)
    assert note["size"] == pytest.approx(8, abs=0.1), case
    assert note_page == anchor("See Trial protocol")[0], case


def test_generated_lists_image_caption_and_asymmetric_table_in_word(tmp_path):
    typst = pytest.importorskip("typst")
    fitz = pytest.importorskip("pymupdf")
    Image = pytest.importorskip("PIL.Image")
    folder = tmp_path / "case-complete-flow"
    folder.mkdir()
    (folder / "template.typ").write_bytes(TEMPLATE.read_bytes())
    (tmp_path / "word.ps1").write_text(WORD_BATCH, encoding="utf8")
    Image.new("RGB", (180, 94), color=(40, 80, 120)).save(folder / "figure.png")
    source = folder / "main.typ"
    source.write_text(SETUP, encoding="utf8")
    assert not typst_to_docx(source, folder / "first.docx", strict=True)["diagnostics"]
    first = Document(folder / "first.docx")
    image_para = next(p for p in first.paragraphs if p._p.xpath(".//wp:inline"))
    assert image_para.paragraph_format.space_before.pt == 5
    assert image_para.paragraph_format.keep_with_next is True
    figure_caption = next(p for p in first.paragraphs if p.text.endswith("Cabinet diagram"))
    assert figure_caption.paragraph_format.space_before.pt == 7
    assert first.tables[0]._tbl.xpath("./w:tblPr/w:tblCellMar/w:top")[0].get(qn("w:w")) == "120"
    assert first.tables[0]._tbl.xpath("./w:tblPr/w:tblCellMar/w:bottom")[0].get(qn("w:w")) == "40"
    typst.compile(str(source), output=str(folder / "native.pdf"))
    _word(tmp_path, "first.docx", "word.docx", "word.pdf")
    recovered = folder / "recovered"
    docx_to_typst(folder / "word.docx", recovered, strict=True)
    structured = (recovered / "main.typ").read_text(encoding="utf8")
    assert "keep-with-next: true" in next(line for line in structured.splitlines() if "docx-image(" in line)
    assert not typst_to_docx(recovered / "main.typ", folder / "round.docx", strict=True)["diagnostics"]
    _word(tmp_path, "round.docx", "round-word.docx", "round-word.pdf")
    for name in ("native.pdf", "word.pdf", "round-word.pdf"):
        with fitz.open(folder / name) as doc:
            _verify(doc, name)

    def last_anchor(doc, phrase):
        return [(page.number, rect.x0, rect.y0) for page in doc
                for rect in page.search_for(phrase)][-1]

    # Catch a Word save that strips an explicit zero, then lets the new
    # document revive the template's built-in 24pt Heading 1 gap.
    phrases = ("Trial protocol", "First measured line", "Cabinet diagram",
               "Status register", "Measured load", "Backup relay")
    with fitz.open(folder / "word.pdf") as word, fitz.open(folder / "round-word.pdf") as round_word:
        for phrase in phrases:
            assert last_anchor(round_word, phrase) == pytest.approx(last_anchor(word, phrase), abs=0.25), phrase

def test_image_caption_table_gap_combination_matches_between_renderers(tmp_path):
    typst = pytest.importorskip("typst")
    fitz = pytest.importorskip("pymupdf")
    Image = pytest.importorskip("PIL.Image")
    (tmp_path / "word.ps1").write_text(WORD_BATCH, encoding="utf8")
    # A reference and four one-factor changes. Compare the actual gap
    # response independently of font painting and PDF extraction boxes.
    settings = {"base": (2, 2, 2, 2), "before-image": (12, 2, 2, 2),
                "after-image": (2, 12, 2, 2), "before-table": (2, 2, 12, 2),
                "after-table": (2, 2, 2, 12)}
    intro = '''
#import "template.typ": *
#let docx-styles = (
  "Normal": (font: "Arial", size: 11pt, line-spacing-pt: 16pt, before: 0pt, after: 0pt),
  "Caption": (font: "Arial", size: 9pt, line-spacing-pt: 13pt, before: 0pt, after: 0pt),
)
#show: docx-document.with(page: (width: 340pt, height: 480pt, margin: 24pt))
#docx-para(styles: docx-styles, word-block-spacing: true)[Image introduction]
'''
    for name, (bi, ai, bt, at) in settings.items():
        folder = tmp_path / ("case-" + name)
        folder.mkdir()
        (folder / "template.typ").write_bytes(TEMPLATE.read_bytes())
        Image.new("RGB", (150, 28), color=(40, 80, 120)).save(folder / "figure.png")
        source = folder / "main.typ"
        source.write_text(intro + f'''
#docx-image("figure.png", width: 150pt, before: {bi}pt, after: {ai}pt, keep-with-next: true)
#docx-caption(styles: docx-styles, kind: "figure", keep-with-next: true)[Gap probe figure]
#docx-table(columns: 1, widths: (145pt,), before: {bt}pt, after: {at}pt,
  inset: (left: 8pt, right: 5pt, top: 8pt, bottom: 3pt),
  cells: ([#docx-para(styles: docx-styles, word-cell-start: true)[Gap probe cell]],))
#docx-para(styles: docx-styles, word-block-spacing: true)[After the table]
''', encoding="utf8")
        assert not typst_to_docx(source, folder / "first.docx", strict=True)["diagnostics"]
        typst.compile(str(source), output=str(folder / "native.pdf"))
    _word(tmp_path, "first.docx", "word.docx", "word.pdf")

    def gaps(folder, renderer):
        with fitz.open(folder / renderer) as doc:
            page = doc[0]
            y = lambda phrase: page.search_for(phrase)[0].y0
            top, bottom = [page.get_image_info()[0]["bbox"][i] for i in (1, 3)]
            return (top - y("Image introduction"), y("Gap probe figure") - bottom,
                    y("Gap probe cell") - y("Gap probe figure"), y("After the table") - y("Gap probe cell"))

    for renderer in ("native.pdf", "word.pdf"):
        baseline = gaps(tmp_path / "case-base", renderer)
        for index, name in enumerate(list(settings)[1:]):
            result = gaps(tmp_path / ("case-" + name), renderer)
            expected = [10 if i == index else 0 for i in range(4)]
            actual = [new - old for new, old in zip(result, baseline)]
            assert actual == pytest.approx(expected, abs=0.35), (renderer, name, actual)

def test_single_spaced_caption_to_exact_body_baseline_gap(tmp_path):
    typst = pytest.importorskip("typst")
    fitz = pytest.importorskip("pymupdf")
    (tmp_path / "word.ps1").write_text(WORD_BATCH, encoding="utf8")
    cases = [
        ("Arial", 9.5, 11, 16, 6, 0),
        ("Arial", 11, 12, 18, 2, 8),
        ("Arial", 10, 14, 24, 9, 4),
        ("Georgia", 9, 11, 16, 5, 0),
        ("Georgia", 11, 12, 18, 0, 7),
        ("Georgia", 10, 14, 24, 8, 2),
    ]
    for i, (face, caption_size, body_size, pitch, after, before) in enumerate(cases):
        case = tmp_path / f"case-{i}"
        case.mkdir()
        (case / "template.typ").write_bytes(TEMPLATE.read_bytes())
        source = case / "main.typ"
        source.write_text(f'''
#import "template.typ": *
#let docx-styles = (
  "Normal": (font: "{face}", size: {body_size}pt, line-spacing-pt: {pitch}pt, before: {before}pt, after: 0pt),
  "Caption": (font: "{face}", size: {caption_size}pt, bold: true, before: 0pt, after: {after}pt, keep-with-next: true),
)
#show: docx-document.with(page: (width: 400pt, height: 450pt, margin: 24pt))
#docx-caption(styles: docx-styles, kind: "figure")[Caption anchor]
#docx-para(styles: docx-styles)[Body anchor#linebreak()Next body line]
''', encoding="utf8")
        assert not typst_to_docx(source, case / "first.docx", strict=True)["diagnostics"]
        typst.compile(str(source), output=str(case / "native.pdf"))
    _word(tmp_path, "first.docx", "word.docx", "word.pdf")

    def baselines(path):
        with fitz.open(path) as doc:
            matches = {}
            for page in doc:
                for block in page.get_text("dict")["blocks"]:
                    for line in block.get("lines", []):
                        for span in line["spans"]:
                            for anchor in ("Caption anchor", "Body anchor", "Next body line"):
                                if anchor in span["text"]:
                                    matches[anchor] = (page.number, span["origin"][1])
            assert len(matches) == 3 and len({p for p, _ in matches.values()}) == 1, matches
            a, b, c = (matches[key][1] for key in ("Caption anchor", "Body anchor", "Next body line"))
            return (b - a, c - b)

    gaps = [(baselines(case / "native.pdf"), baselines(case / "word.pdf"))
            for case in sorted(tmp_path.glob("case-*"))]
    assert all(native == pytest.approx(word, abs=0.5) for native, word in gaps), gaps
