"""Contract tests for the opt-in, report-only font audit."""
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn


spec = spec_from_file_location(
    "audit_word_fonts", Path(__file__).parents[1] / "tools" / "audit_word_fonts.py")
audit = module_from_spec(spec)
spec.loader.exec_module(audit)


def sample(font):
    return [audit.pack([(f"{marker} ", None), ("\u1797\u17b6\u179f\u17b6", font)])
            for marker in ("Marker A", "Marker B")]


def test_reports_only_corroborated_fallback():
    row, = audit.compare(sample("Siemreap"), sample("DaunPenh"))
    assert row["matched_lines"] == 2
    assert row["render_font_candidate"] == "Siemreap=DaunPenh"


def test_does_not_suggest_on_matching_font_conflict_or_ambiguous_evidence():
    original = sample("Khmer OS Siemreap")
    actual = sample("KhmerOSSiemreap")
    for renders, expected in [
        (actual, "matches declaration"),
        ([actual[0], sample("DaunPenh")[1]], "mixed rendered fonts"),
        (actual + [actual[0]], "insufficient corroboration"),
        ([], "unmatched or ambiguous"),
    ]:
        row, = audit.compare(original, renders)
        assert row["status"] == expected
        assert row["render_font_candidate"] is None


def test_literal_declarations_from_body_and_table_exclude_theme(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("Anchor A ")
    run = p.add_run("\u1797\u17b6\u179f\u17b6")
    run.font.name = "Cambria"
    fonts = run._element.rPr.rFonts
    fonts.set(qn("w:cs"), "DaunPenh")
    table = doc.add_table(rows=1, cols=1)
    run = table.cell(0, 0).paragraphs[0].add_run("Anchor B")
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(qn("w:asciiTheme"), "minorHAnsi")
    path = tmp_path / "letters.docx"
    doc.save(path)
    first, second = list(audit.source_lines(path))
    assert set(first[1]) == {None, "DaunPenh"}
    assert set(second[1]) == {None}
