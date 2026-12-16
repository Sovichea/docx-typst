from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt

from docx_typst import docx_to_typst, typst_to_docx


def test_native_header_tabs_reverse_and_reexport(tmp_path):
    src = tmp_path / "source.docx"
    word = Document()
    tabs = word.styles.add_style("Letterhead tabs", WD_STYLE_TYPE.PARAGRAPH)
    tabs.paragraph_format.tab_stops.add_tab_stop(Pt(100), WD_TAB_ALIGNMENT.LEFT)
    tabs.paragraph_format.tab_stops.add_tab_stop(Pt(164.1), WD_TAB_ALIGNMENT.LEFT)
    table = word.sections[0].header.add_table(1, 1, Pt(430))
    table.style = "Table Grid"
    cell = table.cell(0, 0)
    p = cell.paragraphs[0]
    p.style = tabs
    p.paragraph_format.tab_stops.add_tab_stop(Pt(164.1), WD_TAB_ALIGNMENT.RIGHT)
    p.paragraph_format.tab_stops.add_tab_stop(Pt(255), WD_TAB_ALIGNMENT.CENTER)
    p.add_run("Label\tLeft\tRight\tCenter")
    word.add_paragraph("Body with a default tab\tuntouched")
    word.save(src)

    output = tmp_path / "typst"
    report = docx_to_typst(src, output, restore_source=False, strict=True)
    main = output / "main.typ"
    text = main.read_text(encoding="utf-8")
    assert 'tab-stops: ((100pt, "left"), (164.1pt, "right"), (255pt, "center"),)' in text
    assert text.count("#docx-tab()") == 3
    assert "completed" == report["status"]
    back = tmp_path / "result.docx"
    typst_to_docx(main, back, strict=True)
    reopened = Document(back)
    p2 = reopened.sections[0].header.tables[0].cell(0, 0).paragraphs[0]
    assert p2.text == "Label\tLeft\tRight\tCenter"
    assert [stop.position.pt for stop in p2.paragraph_format.tab_stops] == [100, 164.1, 255]
    assert [stop.alignment for stop in p2.paragraph_format.tab_stops] == [
        WD_TAB_ALIGNMENT.LEFT, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_ALIGNMENT.CENTER]


def test_dot_leader_import_and_other_leader_diagnostic(tmp_path):
    word = Document()
    p = word.add_paragraph("Label\tPage\tOther")
    stops = p.paragraph_format.tab_stops
    stops.add_tab_stop(Pt(140.25), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    stops.add_tab_stop(Pt(220), WD_TAB_ALIGNMENT.CENTER, WD_TAB_LEADER.DASHES)
    src = tmp_path / "leaders.docx"
    word.save(src)
    project = tmp_path / "typst"
    report = docx_to_typst(src, project, restore_source=False, strict=True)
    actual = (project / "main.typ").read_text(encoding="utf-8")
    assert 'tab-stops: ((140.25pt, "right", "dot"), (220pt, "center"),)' in actual
    assert actual.count("#docx-tab()") == 2
    assert sum(d["issue"] == "custom_tab_stop" for d in report["diagnostics"]) == 1
