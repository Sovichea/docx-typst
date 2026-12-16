"""Editable Word contents and caption lists, plus their caption targets."""

from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from .model import StyleDef


def _field(paragraph, instruction, result, *, end_paragraph=None):
    for kind in ("begin", "instruction", "separate", "result", "end"):
        container = end_paragraph if kind == "end" and end_paragraph is not None else paragraph
        run = container.add_run(result if kind == "result" else "")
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


def _entry_style(writer, name, level, width):
    # Word looks for the lowercase built-in names after Update Field.
    # A user style called “TOC 1” is not a substitute and Word silently
    # creates a different built-in style with its own layout.
    style = next((s for s in writer.doc.styles if s.name.casefold() == name.casefold()), None)
    if style is None:
        style = writer._ensure_style(name)
    style.element.get_or_add_name().val = name.lower()
    style.element.attrib.pop(qn("w:customStyle"), None)
    body = writer.model.styles.get("Normal")
    spec = next((s for k, s in writer.model.styles.items() if k.casefold() == name.casefold()), None)
    size = (spec.size if spec else None) or (body.size if body else None) or writer.model.default_size
    entry = StyleDef(name=name, based_on="Normal",
                     font=(body.font if body else None) or writer.model.default_font,
                     size=size, color=(body.color if body else None) or "#000000",
                     bold=False, italic=False, space_before=0, space_after=0,
                     line_spacing_rule="exact", line_spacing_pt=max(16, size * 1.4),
                     left_indent=11 * (level - 1))
    writer._apply_style(style, entry)
    if spec:
        writer._apply_style(style, spec)
    tabs = style.paragraph_format.tab_stops
    rights = [stop for stop in tabs if stop.alignment == WD_TAB_ALIGNMENT.RIGHT]
    if rights:
        for stop in rights:
            stop.leader = WD_TAB_LEADER.DOTS
    else:
        indent = spec.right_indent if spec and spec.right_indent else 0
        tabs.add_tab_stop(Pt(max(1, width - indent)), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    return style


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
    entry_styles = [_entry_style(writer, name, level, width)
                    for level, name in enumerate(styles, 1)]
    title = {"contents": "table of contents", "figures": "list of figures", "tables": "list of tables"}
    end = writer._ensure_style("Docx Typst List End")
    writer._apply_style(end, StyleDef(name=end.name, based_on="Normal", size=1,
                                     line_spacing_rule="exact", line_spacing_pt=1,
                                     space_before=0, space_after=0, keep_with_next=False))
    paragraph = container.add_paragraph(style=entry_styles[0])
    close = container.add_paragraph(style=end)
    _field(paragraph, instruction, f"Update field to generate the {title[model.kind]}.",
           end_paragraph=close)


def write_caption_prefix(writer, paragraph, model):
    label = "Figure" if model.caption_kind == "figure" else "Table"
    key = f"seq_{label.lower()}"
    number = writer.counts.get(key, 0) + 1
    writer.counts[key] = number
    paragraph.add_run(label + " ")
    _field(paragraph, rf"SEQ {label} \* ARABIC", str(number))
    paragraph.add_run(model.caption_separator)
