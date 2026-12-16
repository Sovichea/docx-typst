"""Editable Word contents and caption lists, plus their caption targets."""

from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def _field(paragraph, instruction, result):
    for kind in ("begin", "instruction", "separate", "result", "end"):
        run = paragraph.add_run(result if kind == "result" else "")
        if kind == "result":
            continue
        if kind == "instruction":
            element = OxmlElement("w:instrText")
            element.set(qn("xml:space"), "preserve")
            element.text = f" {instruction} "
        else:
            element = OxmlElement("w:fldChar")
            element.set(qn("w:fldCharType"), kind)
            if kind == "begin":
                element.set(qn("w:dirty"), "true")
        run._r.append(element)


def write_generated_list(writer, container, model):
    writer._flush_page_break(container)
    width = writer._available_table_width(container)
    if model.kind == "contents":
        styles = [f"TOC {n}" for n in range(1, model.depth + 1)]
        instruction = rf'TOC \o "1-{model.depth}" \h \z'
    else:
        styles = ["Table of Figures"]
        label = "Figure" if model.kind == "figures" else "Table"
        instruction = rf'TOC \h \z \c "{label}"'
    for name in styles:
        tabs = writer._ensure_style(name).paragraph_format.tab_stops
        rights = [stop for stop in tabs if stop.alignment == WD_TAB_ALIGNMENT.RIGHT]
        if rights:
            for stop in rights:
                stop.leader = WD_TAB_LEADER.DOTS
        else:
            tabs.add_tab_stop(Pt(width), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    title = {"contents": "table of contents", "figures": "list of figures", "tables": "list of tables"}
    paragraph = container.add_paragraph(style=writer._ensure_style(styles[0]))
    _field(paragraph, instruction, f"Update field to generate the {title[model.kind]}.")


def write_caption_prefix(writer, paragraph, model):
    label = "Figure" if model.caption_kind == "figure" else "Table"
    key = f"seq_{label.lower()}"
    number = writer.counts.get(key, 0) + 1
    writer.counts[key] = number
    paragraph.add_run(label + " ")
    _field(paragraph, rf"SEQ {label} \* ARABIC", str(number))
    paragraph.add_run(model.caption_separator)
