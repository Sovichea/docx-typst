"""Write the native OOXML note story and automatic reference markers."""

from types import SimpleNamespace

from docx.enum.style import WD_STYLE_TYPE
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.parts.story import StoryPart
from docx.shared import Pt
from docx.text.paragraph import Paragraph as WordParagraph

from .model import Paragraph, Run


def _node(parent, name, **attrs):
    element = OxmlElement("w:" + name)
    for key, value in attrs.items():
        element.set(qn("w:" + key), str(value))
    parent.append(element)
    return element


def _note_part(writer):
    if hasattr(writer, "_native_footnotes"):
        return writer._native_footnotes
    document = writer.doc.part
    package = document.package
    # A supplied template can contain orphaned notes from its old body.
    # Replace their story instead of carrying unused or confidential text.
    for key, rel in list(document.rels.items()):
        if rel.reltype == RT.FOOTNOTES:
            del document.rels[key]
    root = OxmlElement("w:footnotes")
    for identifier, kind in ((-1, "separator"), (0, "continuationSeparator")):
        special = _node(root, "footnote", id=identifier, type=kind)
        _node(_node(_node(special, "p"), "r"), kind)
    part = StoryPart(PackURI("/word/footnotes.xml"), CT.WML_FOOTNOTES, root, package)
    document.relate_to(part, RT.FOOTNOTES)
    settings = writer.doc.settings.element
    note_settings = settings.find(qn("w:footnotePr"))
    if note_settings is None:
        note_settings = OxmlElement("w:footnotePr")
        settings.insert_element_before(note_settings, "w:endnotePr", "w:compat", "w:docVars", "w:rsids")
    for old in list(note_settings):
        if old.tag == qn("w:footnote"):
            note_settings.remove(old)
    for identifier in (-1, 0):
        _node(note_settings, "footnote", id=identifier)
    writer._native_footnotes = part
    return part


def _reference_style(writer):
    styles = writer.doc.styles
    if "Footnote Reference" not in styles:
        styles.add_style("Footnote Reference", WD_STYLE_TYPE.CHARACTER).font.superscript = True
    return styles["Footnote Reference"]


def write_footnote(writer, paragraph, model):
    part = _note_part(writer)
    number = writer.counts.get("footnotes", 0) + 1
    writer.counts["footnotes"] = number
    marker = paragraph.add_run()
    marker.style = _reference_style(writer)
    _node(marker._r, "footnoteReference", id=number)
    note = _node(part.element, "footnote", id=number)
    if "Footnote Text" not in writer.doc.styles:
        note_style = writer._ensure_style("Footnote Text")
        note_style.font.size = Pt(10)
        note_style.paragraph_format.space_after = Pt(0)
    blocks = model.footnote.blocks if model.footnote else []
    blocks = blocks or [Paragraph(runs=[Run(text=model.text)])]
    for index, block in enumerate(blocks):
        if not isinstance(block, Paragraph):
            writer.model.warn("footnote_block", "unsupported", "output",
                              reason="ordinary footnotes support editable paragraphs")
            continue
        output = WordParagraph(_node(note, "p"), SimpleNamespace(part=part))
        output.style = writer._ensure_style(block.style or "Footnote Text")
        writer._paragraph_format(output, block)
        if index == 0:
            note_mark = output.add_run()
            note_mark.style = _reference_style(writer)
            _node(note_mark._r, "footnoteRef")
            output.add_run(" ")
        for item in block.runs:
            if item.kind == "footnote":
                writer.model.warn("nested_footnote", "unsupported", "output",
                                  reason="footnotes cannot contain another footnote")
            else:
                writer._run(output, item)
