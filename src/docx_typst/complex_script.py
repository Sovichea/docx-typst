"""Explicit Word complex-script typography in structured Typst and OOXML."""
from __future__ import annotations

from math import isfinite
import re
from typing import Any

from docx.oxml import OxmlElement
from docx.oxml.ns import qn


SCRIPT_OPTIONS = (
    ("complex-script-font", "complex_script_font"),
    ("complex-script-size", "complex_script_size"),
    ("complex-script-bold", "complex_script_bold"),
    ("complex-script-italic", "complex_script_italic"),
    ("complex-script-language", "complex_script_language"),
    ("force-complex-script", "force_complex_script"),
)



# Keep combining letters and internal join control characters with their
# Khmer run. Latin punctuation and spaces outside these clusters stay Latin.
_KHMER = re.compile(r"[\u1780-\u17ff\u19e0-\u19ff]+(?:[\u200b-\u200d][\u1780-\u17ff\u19e0-\u19ff]+)*")


def khmer_runs(text: str) -> list[tuple[str, bool]]:
    spans = []
    at = 0
    for match in _KHMER.finditer(text):
        if match.start() > at:
            spans.append((text[at:match.start()], False))
        spans.append((match[0], True))
        at = match.end()
    if at < len(text):
        spans.append((text[at:], False))
    return spans


def read_script_options(read, points) -> dict[str, Any]:
    result = {}
    for name, field in SCRIPT_OPTIONS:
        value = read(name)
        if value is None:
            continue
        if name == "complex-script-size":
            from .typst_syntax import UnitValue
            if not isinstance(value, UnitValue) or value.unit != "pt":
                raise ValueError("complex-script-size must be expressed in pt")
            value = points(value)
            if not isfinite(value) or value < 0.5 or not (value * 2).is_integer():
                raise ValueError("complex-script-size must use positive 0.5 pt increments")
        elif name in ("complex-script-font", "complex-script-language"):
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f"{name} must be a nonempty string")
        elif not isinstance(value, bool):
            raise ValueError(f"{name} must be true or false")
        result[field] = value
    return result


def write_script_properties(element, *, face=None, size=None, bold=None,
                            italic=None, locale=None, force=None) -> None:
    """Set only specified complex-script properties, preserving Latin/RTL."""
    if all(value is None for value in (face, size, bold, italic, locale, force)):
        return
    rpr = element.get_or_add_rPr()

    def set_property(tag, attr_name, value, *after):
        node = rpr.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            rpr.insert_element_before(node, *after)
        node.set(qn(attr_name), value)

    if face is not None:
        fonts = rpr.get_or_add_rFonts()
        for name in ("w:cstheme", "w:csTheme"):
            fonts.attrib.pop(qn(name), None)
        fonts.set(qn("w:cs"), face)
    if bold is not None:
        set_property("w:bCs", "w:val", "1" if bold else "0", "w:i", "w:iCs", "w:caps", "w:color", "w:sz", "w:szCs", "w:lang")
    if italic is not None:
        set_property("w:iCs", "w:val", "1" if italic else "0", "w:caps", "w:color", "w:sz", "w:szCs", "w:lang")
    if size is not None:
        set_property("w:szCs", "w:val", str(round(size * 2)), "w:highlight", "w:u", "w:rtl", "w:cs", "w:lang")
    if force is not None:
        set_property("w:cs", "w:val", "1" if force else "0", "w:em", "w:lang", "w:eastAsianLayout")
    if locale is not None:
        set_property("w:lang", "w:bidi", locale, "w:eastAsianLayout", "w:specVanish", "w:oMath")


def explicit_script_style(model) -> bool:
    return any(getattr(model, field) is not None for _, field in SCRIPT_OPTIONS)
