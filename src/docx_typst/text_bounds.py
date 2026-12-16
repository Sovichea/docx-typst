"""Translate Typst's tight first/last text edges to Word paragraph line boxes."""
from functools import lru_cache
from struct import unpack_from
import json
from typing import Any

from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import typst


@lru_cache(maxsize=128)
def cap_height(font: str, size: float) -> float | None:
    source = (f"#set text(font: {json.dumps(font)}, size: {size}pt)\n"
              "#context metadata(measure([H]).height / 1pt)")
    try:
        return float(json.loads(typst.query(source.encode(), "metadata", field="value", one=True)))
    except Exception:
        return None


@lru_cache(maxsize=128)
def full_line_height(font: str, size: float) -> float | None:
    source = (f"#set text(font: {json.dumps(font)}, size: {size}pt)\n"
              '#context metadata(measure(text(top-edge: "ascender", bottom-edge: "descender")[H]).height / 1pt)')
    try:
        return float(json.loads(typst.query(source.encode(), "metadata", field="value", one=True)))
    except Exception:
        return None


def _line_excess(paragraph: Any) -> float:
    size = font = line = rule = None
    fmt = paragraph.paragraph_format
    line, rule = fmt.line_spacing, fmt.line_spacing_rule
    style = paragraph.style
    while style is not None:
        size = size or style.font.size
        font = font or style.font.name
        if line is None:
            line = style.paragraph_format.line_spacing
            rule = style.paragraph_format.line_spacing_rule
        style = style.base_style
    for run in paragraph.runs:
        if run.text.strip():
            candidate_size = run.font.size or size
            if candidate_size and (size is None or candidate_size >= size):
                size = candidate_size
                font = run.font.name or font
    if not size or not font or line is None:
        return 0.0
    from .docx_reader import split_font_face
    font, _ = split_font_face(font)
    height = cap_height(font, size.pt)
    if rule == WD_LINE_SPACING.EXACTLY:
        line_height = line.pt
    elif rule == WD_LINE_SPACING.MULTIPLE:
        natural = full_line_height(font, size.pt)
        line_height = natural * line if natural is not None else 0.0
    else:
        return 0.0
    return max(0.0, line_height - height) if height is not None else 0.0


def native_cell_padding(cell: Any, inset: float | dict[str, float], *, compensate: bool = True) -> None:
    paragraphs = cell.paragraphs
    if not paragraphs:
        return
    values = {edge: inset.get(edge, 0) if isinstance(inset, dict) else inset
              for edge in ("top", "bottom", "left", "right")}
    top_excess = _line_excess(paragraphs[0]) / 2 if compensate else 0
    bottom_excess = _line_excess(paragraphs[-1]) / 2 if compensate else 0
    top = max(0.0, values["top"] - top_excess)
    bottom = max(0.0, values["bottom"] - bottom_excess)
    if isinstance(inset, dict):
        # When an authored edge is zero, compensate the remaining line-box
        # padding at the other edge rather than enlarging the whole row.
        bottom = max(0.0, bottom - max(0.0, top_excess - values["top"]))
        top = max(0.0, top - max(0.0, bottom_excess - values["bottom"]))
    if not isinstance(inset, dict) and top == inset and bottom == inset:
        return
    values.update(top=top, bottom=bottom)
    # Preserve the logical table inset in tblCellMar for source round trips.
    # Word's line box already supplies part of the visible vertical inset;
    # only the remainder belongs in the per-cell top/bottom margins.
    properties = cell._tc.get_or_add_tcPr()
    margins = properties.find(qn("w:tcMar"))
    if margins is None:
        margins = OxmlElement("w:tcMar")
        properties.insert_element_before(margins, "w:textDirection", "w:tcFitText", "w:vAlign", "w:hideMark")
    for edge, value in (values.items() if isinstance(inset, dict) else (("top", top), ("bottom", bottom))):
        for previous in margins.findall(qn("w:" + edge)):
            margins.remove(previous)
        element = OxmlElement("w:" + edge)
        element.set(qn("w:w"), str(round(value * 20)))
        element.set(qn("w:type"), "dxa")
        margins.append(element)


@lru_cache(maxsize=256)
def text_width(font: str, size: float, weight: str, text: str) -> float | None:
    source = (f"#set text(font: {json.dumps(font)}, size: {size}pt, weight: {json.dumps(weight)})\n"
              f"#context metadata(measure({json.dumps(text)}).width / 1pt)")
    try:
        return float(json.loads(typst.query(source.encode(), "metadata", field="value", one=True)))
    except Exception:
        return None


@lru_cache(maxsize=1)
def _installed_line_metrics():
    from fontTools.ttLib import TTCollection, TTFont, TTLibError

    from .font_embedding import _system_font_paths

    files = list(_system_font_paths())
    for parent in {file.parent for file in files}:
        files.extend(parent.glob("*.ttc"))
        files.extend(parent.glob("*.otc"))
    catalog, aliases = {}, {}
    for path in sorted(set(files)):
        try:
            collection = path.suffix.lower() in {".ttc", ".otc"}
            if collection:
                with TTCollection(path, lazy=True) as faces:
                    for face in faces.fonts:
                        _collect_line_metrics(face, catalog, aliases)
            else:
                with TTFont(path, lazy=True) as face:
                    _collect_line_metrics(face, catalog, aliases)
        except (OSError, ValueError, KeyError, TTLibError):
            continue
    # Word's declared family resolves the legacy family first. A shared
    # typographic family is only a fallback: Arial Narrow, for example,
    # belongs to the typographic family Arial but is not the Arial face.
    return aliases | catalog


def _collect_line_metrics(face, catalog, aliases):
    if "fvar" in face:
        return
    # The SFNT head table stores unitsPerEm at offset 18 and macStyle at 44.
    # Read only those fields; old timestamps are irrelevant for these metrics.
    head = face.getTableData("head")
    if len(head) < 54:
        return
    em = unpack_from(">H", head, 18)[0]
    style = unpack_from(">H", head, 44)[0]
    if not em:
        return
    os2 = face["OS/2"]
    asc, desc = os2.usWinAscent, os2.usWinDescent
    hhea = face["hhea"]
    # hhea sometimes adds line spacing not already covered by Win metrics.
    # Do not double-count it for fonts whose Win box already includes it.
    gap = max(0, hhea.ascent - hhea.descent + hhea.lineGap - asc - desc)
    values = asc / em, desc / em, gap / em
    if not 0 < values[0] or not 0 < sum(values) < 4:
        return
    for ident, index in ((1, catalog), (16, aliases)):
        family = face["name"].getDebugName(ident)
        if family:
            index.setdefault((family.casefold(), bool(style & 1), bool(style & 2)), set()).add(values)


def word_table_line_metrics(family, bold=False, italic=False):
    """OpenType ratios for simple same-face lines; do not guess a substitute."""
    faces = _installed_line_metrics().get((family.casefold(), bold, italic), ())
    return next(iter(faces))[:2] if len(faces) == 1 else None


def word_table_line_gap(family, bold=False, italic=False):
    faces = _installed_line_metrics().get((family.casefold(), bold, italic), ())
    return next(iter(faces))[2] if len(faces) == 1 else 0.0


def _word_explicit_edges(paragraph, style, *, in_cell=True, allow_single_line=False,
                         minimum=None):
    """Resolve physical edges for lines with known font faces."""
    from unicodedata import name as unicode_name

    base = style.font or "Calibri"
    size = style.size or 11
    base_face = style.typst_font or base
    # Do not estimate unsupported tabs, reverse alignment/indentation tricks,
    # or the paragraph-mark metrics of empty/other-script-only lines.
    if (paragraph.right_tab or paragraph.list_kind or paragraph.heading_level
            or paragraph.quoted or style.east_asia_font):
        return ()
    single_cell_line = in_cell and not any(r.kind == "break" for r in paragraph.runs)
    if single_cell_line and (not allow_single_line or any(r.kind != "text" for r in paragraph.runs)):
        return ()
    base_ratios = word_table_line_metrics(base_face, bool(style.bold), bool(style.italic))
    if base_ratios is None:
        return ()
    # Keep the existing conservative cell path. In the body a verified
    # Latin run anchors the line, including directly specified smaller/larger
    # sizes; use the actual text runs, not the paragraph mark, for its box.
    edge = tuple(size * ratio for ratio in base_ratios) if in_cell else (0.0, 0.0)
    lines = []
    ascent, descent = edge
    text_ascent = ascent
    base_gap = size * word_table_line_gap(base_face, bool(style.bold), bool(style.italic)) if in_cell else 0.0
    single = sum(edge) + base_gap
    gap = base_gap
    has_base = False
    # An ordinary all-text cell can be physically measured even when every
    # run has a direct size or weight. Keep the more conservative base-font
    # anchor requirement when inline artwork participates in the line box.
    styled_text_cell = in_cell and not single_cell_line and all(
        run.kind in {"text", "break"} for run in paragraph.runs
    )
    def append_line():
        if minimum is None:
            lines.append((ascent, descent + gap, single))
        else:
            # Font line gap may grow the text, but must not be added on
            # top of taller inline artwork that already determines ascent.
            padded_ascent = max(ascent, text_ascent + gap)
            lines.append((padded_ascent if padded_ascent + descent > minimum else ascent, descent, single))

    for run in paragraph.runs:
        if run.kind == "break":
            if not has_base:
                return ()
            append_line()
            ascent, descent = edge
            text_ascent = ascent
            single = sum(edge) + base_gap
            gap = base_gap
            has_base = False
        elif run.kind == "image" and run.image and run.image.path and run.image.height_pt and run.image.width_pt:
            ascent = max(ascent, run.image.height_pt)
        elif run.kind == "text":
            if run.superscript or run.subscript or run.style_name or run.east_asia_font or run.code or run.link or run.weight:
                return ()
            value = run.text.strip()
            if not value:
                continue
            # No guessed fallback. Non-Latin runs are supported only if the caller
            # explicitly mapped the declared face to the actual preview face.
            latin = all(ord(c) < 128 or "LATIN" in unicode_name(c, "") for c in value)
            if not latin and not run.typst_font:
                return ()
            family = run.typst_font or run.font or base_face
            point_size = run.size or size
            bold = bool(style.bold if run.bold is None else run.bold)
            italic = bool(style.italic if run.italic is None else run.italic)
            if single_cell_line and (not latin or family != base_face or point_size != size
                                     or bold != bool(style.bold) or italic != bool(style.italic)):
                return ()
            ratios = word_table_line_metrics(family, bold, italic)
            if ratios is None:
                return ()
            has_base |= (latin and (not in_cell or styled_text_cell or
                                   (family == base_face and point_size == size
                                    and bold == bool(style.bold) and italic == bool(style.italic))))
            text_ascent = max(text_ascent, point_size * ratios[0])
            ascent = max(ascent, text_ascent)
            descent = max(descent, point_size * ratios[1])
            run_gap = point_size * word_table_line_gap(family, bold, italic)
            gap = max(gap, run_gap)
            single = max(single, point_size * sum(ratios) + run_gap)
        else:
            return ()
    if not has_base:
        return ()
    append_line()
    return tuple(lines)


def set_word_preview_geometry(document) -> None:
    """Attach preview-only geometry; the original Word rules drive export."""
    from .model import Paragraph, SectionBreak, TableBlock

    def walk(blocks, in_cell=False, body=False):
        for i, block in enumerate(blocks):
            if isinstance(block, TableBlock):
                if body:
                    block.word_block_spacing = (
                        i > 0 and isinstance(blocks[i - 1], Paragraph) and blocks[i - 1].word_block_spacing)
                for row in block.rows:
                    for cell in row:
                        walk(cell.blocks, in_cell=True)
            elif isinstance(block, SectionBreak):
                walk(block.header)
                walk(block.footer)
            elif isinstance(block, Paragraph) and (in_cell or body):
                style = document.styles.get(block.style or "Normal")
                if style is None:
                    continue
                if body and (block.list_kind or block.heading_level or block.quoted or not block.runs
                             or block.right_tab or block.bookmarks):
                    continue
                rule = block.line_spacing_rule or style.line_spacing_rule
                if rule == "exact":
                    block.word_exact_baseline = True
                    block.word_block_spacing = body
                elif rule == "at-least":
                    # Inter-line leading alone cannot enlarge a single-line box.
                    # Carry the face edges so an eligible cell contributes its
                    # Word minimum to the row, including beside a vertical merge.
                    block.word_at_least_edges = tuple((a, d) for a, d, _ in
                        _word_explicit_edges(block, style, in_cell=in_cell, allow_single_line=True,
                                             minimum=block.line_spacing_pt or style.line_spacing_pt))
                    block.word_block_spacing = body and bool(block.word_at_least_edges)
                elif rule == "multiple" and block.word_line_metrics is None:
                    factor = block.line_spacing if block.line_spacing is not None else style.line_spacing
                    if factor is not None and factor >= 1:
                        block.word_multiple_edges = _word_explicit_edges(block, style, in_cell=in_cell)
                        block.word_block_spacing = body and bool(block.word_multiple_edges)

    walk(document.blocks, body=True)
    for blocks in (document.header, document.footer):
        walk(blocks)
