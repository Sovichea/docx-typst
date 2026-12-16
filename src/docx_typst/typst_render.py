"""Render the shared document model as readable Typst source."""

from __future__ import annotations

import re
from typing import Any, Iterable

from . import __version__
from .model import (
    Block,
    CodeBlock,
    Document,
    DecorativeRule,
    HorizontalRule,
    ImageBlock,
    GeneratedList,
    NativeBlock,
    PageBreak,
    PageSetup,
    Paragraph,
    Run,
    SectionBreak,
    Spacer,
    StyleDef,
    TableBlock,
    TableCell,
    UnsupportedBlock,
)
from .typst_syntax import format_length, format_number, typst_escape, typst_string


# ---------------------------------------------------------------------------
# Style and page rendering
# ---------------------------------------------------------------------------


def style_entry(name: str, spec: StyleDef) -> str:
    fields: list[str] = []
    if spec.based_on:
        fields.append(f"based-on: {typst_string(spec.based_on)}")
    if spec.next_style:
        fields.append(f"next-style: {typst_string(spec.next_style)}")
    if spec.font:
        fields.append(f"font: {typst_string(spec.font)}")
    if spec.east_asia_font:
        fields.append(f"east-asia-font: {typst_string(spec.east_asia_font)}")
    if spec.word_font:
        fields.append(f"word-font: {typst_string(spec.word_font)}")
    if spec.typst_font:
        fields.append(f"typst-font: {typst_string(spec.typst_font)}")
    if spec.size is not None:
        fields.append(f"size: {format_length(spec.size)}")
    if spec.weight:
        fields.append(f"weight: {typst_string(spec.weight)}")
    if spec.tracking is not None:
        fields.append(f"tracking: {format_length(spec.tracking)}")
    if spec.leading is not None:
        fields.append(f"leading: {format_length(spec.leading)}")
    if spec.bold is not None:
        fields.append(f"bold: {_bool(spec.bold)}")
    if spec.italic is not None:
        fields.append(f"italic: {_bool(spec.italic)}")
    if spec.underline is not None:
        fields.append(f"underline: {_bool(spec.underline)}")
    if spec.strike is not None:
        fields.append(f"strike: {_bool(spec.strike)}")
    if spec.small_caps is not None:
        fields.append(f"small-caps: {_bool(spec.small_caps)}")
    if spec.all_caps is not None:
        fields.append(f"all-caps: {_bool(spec.all_caps)}")
    if spec.color:
        fields.append(f"fill: rgb({typst_string(spec.color)})")
    if spec.highlight:
        fields.append(f"highlight: rgb({typst_string(spec.highlight)})")
    if spec.align:
        fields.append(f"align: {typst_string(spec.align)}")
    if spec.justify is not None:
        fields.append(f"justify: {_bool(spec.justify)}")
    if spec.space_before is not None:
        fields.append(f"before: {format_length(spec.space_before)}")
    if spec.space_after is not None:
        fields.append(f"after: {format_length(spec.space_after)}")
    if spec.word_before is not None:
        fields.append(f"word-before: {format_length(spec.word_before)}")
    for key in ("word_page_before", "word_page_line_spacing_pt"):
        if getattr(spec, key) is not None:
            fields.append(f"{key.replace(chr(95), chr(45))}: {format_length(getattr(spec, key))}")
    if spec.word_after is not None:
        fields.append(f"word-after: {format_length(spec.word_after)}")
    if spec.line_spacing_rule is not None:
        fields.append(f"line-spacing-rule: {typst_string(spec.line_spacing_rule)}")
    if spec.line_spacing is not None:
        fields.append(f"line-spacing: {format_number(spec.line_spacing)}")
    if spec.line_spacing_pt is not None:
        fields.append(f"line-spacing-pt: {format_number(spec.line_spacing_pt)}pt")
    if spec.left_indent is not None:
        fields.append(f"left-indent: {format_length(spec.left_indent)}")
    if spec.right_indent is not None:
        fields.append(f"right-indent: {format_length(spec.right_indent)}")
    if spec.first_line_indent is not None:
        fields.append(f"first-line-indent: {format_length(spec.first_line_indent)}")
    if spec.keep_with_next is not None:
        fields.append(f"keep-with-next: {_bool(spec.keep_with_next)}")
    if spec.keep_lines is not None:
        fields.append(f"keep-lines: {_bool(spec.keep_lines)}")
    if spec.page_break_before is not None:
        fields.append(f"page-break-before: {_bool(spec.page_break_before)}")
    if spec.outline_level is not None:
        fields.append(f"outline-level: {spec.outline_level}")
    fields.extend(_script_arguments(spec))
    content = ", ".join(fields)
    return f"  {typst_string(name)}: ({content}),"


def render_styles(document: Document) -> str:
    lines = ["#let docx-styles = ("]
    names = list(document.styles)
    names.sort(key=lambda name: (name != "Normal", _style_sort_key(name), name.lower()))
    for name in names:
        lines.append(style_entry(name, document.styles[name]))
    lines.append(")")
    return "\n".join(lines)


def _style_sort_key(name: str) -> tuple[int, int, str]:
    match = re.match(r"^Heading\s+(\d+)$", name)
    if match:
        return (1, int(match.group(1)), "")
    return (2 if name != "Normal" else 0, 0, name.lower())


def _page_length(value: float) -> str:
    # Page geometry is read from Word's twips, not half-point text sizes.
    return f"{format_number(value)}pt"


def page_dict(page: PageSetup) -> str:
    fields = [f"width: {_page_length(page.width_pt)}", f"height: {_page_length(page.height_pt)}"]
    margins = (page.margin_top, page.margin_right, page.margin_bottom, page.margin_left)
    if max(margins) - min(margins) < 0.01:
        fields.append(f"margin: {_page_length(page.margin_top)}")
    else:
        fields.append(
            "margin: ("
            f"top: {_page_length(page.margin_top)}, "
            f"right: {_page_length(page.margin_right)}, "
            f"bottom: {_page_length(page.margin_bottom)}, "
            f"left: {_page_length(page.margin_left)})"
        )
    fields.append(f"columns: {max(1, page.columns)}")
    fields.append("header-ascent: 0pt")
    fields.append("footer-descent: 0pt")
    return "(" + ", ".join(fields) + ")"


# ---------------------------------------------------------------------------
# Inline rendering
# ---------------------------------------------------------------------------


def render_runs(runs: Iterable[Run], *, custom_tabs: bool = False) -> str:
    items = list(runs)
    leading, trailing = set(), set()
    for index, run in enumerate(items):
        if run.kind not in {"image", "field"}:
            continue
        for step, marked in ((-1, trailing), (1, leading)):
            neighbor = index + step
            while 0 <= neighbor < len(items) and items[neighbor].kind == "text":
                text = items[neighbor].text
                at_boundary = text.endswith(" ") if step < 0 else text.startswith(" ")
                if at_boundary:
                    marked.add(neighbor)
                if text.strip(" "):
                    break
                neighbor += step
    return "".join(
        "#docx-tab()" if custom_tabs and run.kind == "tab"
        else render_run(run, keep_leading=i in leading, keep_trailing=i in trailing)
        for i, run in enumerate(items)
    )


def _script_arguments(model) -> list[str]:
    from .complex_script import SCRIPT_OPTIONS
    args = []
    for name, field in SCRIPT_OPTIONS:
        value = getattr(model, field)
        if value is None:
            continue
        if isinstance(value, bool):
            value = _bool(value)
        elif isinstance(value, str):
            value = typst_string(value)
        else:
            value = format_length(value)
        args.append(f"{name}: {value}")
    return args


def render_run(run: Run, *, keep_leading: bool = False, keep_trailing: bool = False) -> str:
    script_args = _script_arguments(run)
    if script_args:
        # Nested structured bodies trim ordinary boundary whitespace.
        # Preserve authored spaces along a script-run boundary explicitly.
        keep_leading = keep_trailing = True
    if run.link:
        from dataclasses import replace
        run = replace(run, color=run.color or "#0563C1",
                      underline=True if run.underline is None else run.underline)
    if run.kind == "break":
        return "#linebreak()"
    if run.kind == "page-break":
        return "#pagebreak()"
    if run.kind == "column-break":
        return "#colbreak()"
    if run.kind == "tab":
        return "#h(24pt)"
    if run.kind == "image":
        return _render_inline_image(run)
    if run.kind == "footnote":
        text = ""
        if run.footnote is not None:
            text = "\n\n".join(
                render_paragraph(block, footnote_first=True)
                if i == 0 and isinstance(block, Paragraph) and not (
                    block.heading_level is not None or block.list_kind or block.caption_kind)
                else render_block(block)
                for i, block in enumerate(run.footnote.blocks)
            ).strip()
        return f"#footnote[{text}]"
    if run.kind == "math":
        return f"#docx-math({typst_string(run.text)})"
    if run.kind == "field":
        from .cross_references import parse_reference
        reference = parse_reference(run.field or "")
        helper = {"PAGE": "docx-page-number", "NUMPAGES": "docx-page-count",
                  "SECTIONPAGES": "docx-page-count", "PAGE_PADDED": "docx-page-number-padded",
                  "NUMPAGES_PADDED": "docx-page-count-padded"}.get(run.field)
        if reference:
            kind, target, hyperlink = reference
            content = (f"#docx-cross-ref({typst_string(target)}, kind: {typst_string(kind)}, "
                       f"hyperlink: {_bool(hyperlink)}, cached: {typst_string(run.text)})")
        else:
            content = f"#{helper}()" if helper else f"#docx-field({typst_string(run.field or '')})"
    else:
        if not run.text:
            return ""
        content = _render_text(run.text, keep_leading=keep_leading, keep_trailing=keep_trailing,
                               space_font=run.typst_space_font)
    if run.code:
        content = f"#raw({typst_string(run.text)})"
    if run.style_name and run.style_name.lower() in {"strong", "emphasis"}:
        content = f"*{content}*" if run.style_name.lower() == "strong" else f"_{content}_"
    if run.superscript:
        content = f"#super[{content}]"
    if run.subscript:
        content = f"#sub[{content}]"
    if run.underline:
        content = f"#underline[{content}]"
    if run.strike:
        content = f"#strike[{content}]"
    if run.small_caps:
        content = f"#smallcaps[{content}]"
    if run.all_caps:
        content = f"#docx-allcaps[{content}]"
    text_args: list[str] = []
    if run.weight:
        text_args.append(f"weight: {typst_string(run.weight)}")
    if run.font and not run.typst_font:
        text_args.append(f"font: {typst_string(run.font)}")
    if run.size is not None:
        text_args.append(f"size: {format_length(run.size)}")
    if run.color:
        text_args.append(f"fill: rgb({typst_string(run.color)})")
    if text_args:
        content = f"#text({', '.join(text_args)})[{content}]"
    if run.typst_font and run.font:
        content = f"#docx-font-view(word: {typst_string(run.font)}, render: {typst_string(run.typst_font)})[{content}]"
    if script_args:
        content = f"#docx-script-text({', '.join(script_args)})[{content}]"
    if run.highlight:
        content = f"#highlight(fill: rgb({typst_string(run.highlight)}))[{content}]"
    if run.bold and run.italic:
        content = f"*_{content}_*"
    elif run.bold:
        content = f"*{content}*"
    elif run.italic:
        content = f"_{content}_"
    if run.link:
        content = f"#link({typst_string(run.link)})[{content}]"
    if run.anchor:
        content = f"#docx-anchor-link({typst_string(run.anchor)})[{content}]"
    return content


def _render_text(text: str, *, keep_leading: bool = False, keep_trailing: bool = False,
                 space_font: str | None = None) -> str:
    lines = text.split("\n")
    rendered: list[str] = []
    for index, line in enumerate(lines):
        if index:
            rendered.append("#linebreak()")
        rendered.append(_render_spaces(
            line, keep_leading=keep_leading and index == 0,
            keep_trailing=keep_trailing and index == len(lines) - 1,
            space_font=space_font))
    return "".join(rendered)


def _render_spaces(line: str, *, keep_leading: bool = False, keep_trailing: bool = False,
                   space_font: str | None = None) -> str:
    if not line:
        return ""
    parts: list[str] = []
    position = 0
    for match in re.finditer(r" +", line):
        before = line[position : match.start()]
        if before:
            parts.append(typst_escape(before))
        spaces = match.group()
        boundary = (keep_leading and match.start() == 0) or (keep_trailing and match.end() == len(line))
        interior = len(spaces) == 1 and match.start() > 0 and match.end() < len(line)
        if space_font is not None and (space_font or boundary or not interior):
            face = f", font: {typst_string(space_font)}" if space_font else ""
            mode = ", fixed: false" if interior and not boundary else ""
            parts.append(f"#docx-preview-spaces({len(spaces)}{face}{mode})")
        elif boundary:
            parts.append(f"#docx-inline-spaces({len(spaces)})")
        elif interior:
            parts.append(" ")
        else:
            amount = len(spaces) * 3
            parts.append(f"#h({format_number(amount)}pt)")
        position = match.end()
    tail = line[position:]
    if tail:
        parts.append(typst_escape(tail))
    return "".join(parts)


def _render_inline_image(run: Run) -> str:
    image = run.image
    if image is not None and image.typst_source and not image.path:
        return image.typst_source
    if image is None or not image.path:
        label = (image.alt if image is not None else None) or "image"
        return f"#docx-unsupported-image({typst_string(label)})"
    args = [typst_string(image.path)]
    if image.width_pt:
        args.append(f"width: {format_length(image.width_pt)}")
    if image.height_pt:
        args.append(f"height: {format_length(image.height_pt)}")
    if image.alt:
        args.append(f"alt: {typst_string(image.alt)}")
    if image.width_pt and image.height_pt:
        args.append('fit: "stretch"')
    return f"#docx-inline-image({', '.join(args)})"


# ---------------------------------------------------------------------------
# Block rendering
# ---------------------------------------------------------------------------


def render_block(block: Block, indent: int = 0) -> str:
    if isinstance(block, GeneratedList):
        return _indent(f"#docx-generated-list(kind: {typst_string(block.kind)}, depth: {block.depth}, styles: docx-styles)", indent)
    if isinstance(block, DecorativeRule):
        return (f'#docx-rule(width: {format_length(block.width)}, height: {format_length(block.height)}, '
                f'fill: rgb("{block.fill}"), before: {format_length(block.before)}, '
                + (f'word-before: {format_length(block.word_before)}, ' if block.word_before is not None else '')
                + (f'word-after: {format_length(block.word_after)}, ' if block.word_after is not None else '')
                + f'after: {format_length(block.after)})')
    if isinstance(block, NativeBlock):
        return _indent(block.source, indent)
    if isinstance(block, Paragraph):
        return _indent(render_paragraph(block), indent)
    if isinstance(block, TableBlock):
        return _indent(render_table(block), indent)
    if isinstance(block, ImageBlock):
        return _indent(render_image(block), indent)
    if isinstance(block, CodeBlock):
        args = [typst_string(block.text)]
        if block.language:
            args.append(f"language: {typst_string(block.language)}")
        if block.style:
            args.append(f"style: {typst_string(block.style)}")
        return _indent(f"#docx-code({', '.join(args)})", indent)
    if isinstance(block, PageBreak):
        return _indent("#pagebreak()", indent)
    if isinstance(block, Spacer):
        return _indent(f"#v({format_length(block.height_pt)})", indent)
    if isinstance(block, HorizontalRule):
        return _indent("#line(length: 100%)", indent)
    if isinstance(block, UnsupportedBlock):
        return _indent(
            f"#docx-unsupported({typst_string(block.kind)}, detail: {typst_string(block.text or block.detail)})",
            indent,
        )
    if isinstance(block, SectionBreak):
        return _indent(render_section(block), indent)
    return ""


def render_paragraph(paragraph: Paragraph, *, cell_start: bool = False, footnote_first: bool = False) -> str:
    body = render_runs(paragraph.runs, custom_tabs=bool(paragraph.tab_stops))
    if paragraph.caption_kind:
        args = ["styles: docx-styles", f"kind: {typst_string(paragraph.caption_kind)}",
                f"style: {typst_string(paragraph.style or 'Caption')}"]
        for name, length in (("before", paragraph.space_before), ("after", paragraph.space_after)):
            if length is not None:
                args.append(f"{name}: {format_length(length)}")
        if paragraph.align:
            args.append(f"align: {typst_string(paragraph.align)}")
        if paragraph.keep_with_next is not None:
            args.append(f"keep-with-next: {_bool(paragraph.keep_with_next)}")
        if paragraph.line_spacing_rule:
            args.append(f"line-spacing-rule: {typst_string(paragraph.line_spacing_rule)}")
        if paragraph.line_spacing_pt is not None:
            args.append(f"line-spacing-pt: {format_length(paragraph.line_spacing_pt)}")
        if paragraph.line_spacing is not None:
            args.append(f"line-spacing: {format_number(paragraph.line_spacing)}")
        if paragraph.caption_separator != ". ":
            args.append(f"separator: {typst_string(paragraph.caption_separator)}")
        if paragraph.bookmarks:
            labels = ", ".join(typst_string(name) for name in paragraph.bookmarks)
            args.append(f"bookmarks: ({labels},)")
        return f"#docx-caption({', '.join(args)})[{body}]"
    edge = ["word-cell-start: true"] if cell_start else []
    if paragraph.heading_level is not None:
        args = [
            "styles: docx-styles",
            f"level: {paragraph.heading_level}",
            f"style: {typst_string(paragraph.style or f'Heading {paragraph.heading_level}')}",
        ]
        args.extend(_paragraph_args(paragraph) + edge)
        return f"#docx-heading({', '.join(args)})[{body}]"
    if paragraph.list_kind:
        args = [
            "styles: docx-styles",
            f"kind: {typst_string(paragraph.list_kind)}",
            f"level: {paragraph.list_level}",
            f"style: {typst_string(paragraph.list_style or ('List Bullet' if paragraph.list_kind == 'bullet' else 'List Number'))}",
        ]
        if paragraph.marker is not None:
            args.append(f"marker: {typst_string(paragraph.marker)}")
        if paragraph.number_id is not None:
            args.append(f"num-id: {paragraph.number_id}")
        args.extend(_paragraph_args(paragraph, for_list=True) + edge)
        return f"#docx-item({', '.join(args)})[{body}]"
    args = ["styles: docx-styles", f"style: {typst_string(paragraph.style or 'Normal')}"]
    args.extend(_paragraph_args(paragraph) + edge)
    if paragraph.word_block_spacing:
        args.append("word-block-spacing: true")
    if paragraph.word_exact_baseline:
        args.append("word-exact-baseline: 0.8")
    for key, lines in (("word-at-least-edges", paragraph.word_at_least_edges),
                       ("word-multiple-edges", paragraph.word_multiple_edges)):
        if lines:
            line_edges = ", ".join("(" + ", ".join(f"{edge:.6f}pt" for edge in line) + ")" for line in lines)
            args.append(f"{key}: ({line_edges},)")
    if footnote_first:
        args.append("footnote-first: true")
    return f"#docx-para({', '.join(args)})[{body}]"


def _paragraph_args(paragraph: Paragraph, *, for_list: bool = False) -> list[str]:
    args: list[str] = []
    if paragraph.tab_stops:
        stops = ", ".join(
            "(" + ", ".join([f"{format_number(at)}pt", typst_string(kind), *(typst_string(value) for value in leader)]) + ")"
            for at, kind, *leader in paragraph.tab_stops
        )
        args.append(f"tab-stops: ({stops},)")
    if paragraph.word_line_metrics is not None:
        ascent, descent = paragraph.word_line_metrics
        args.append(f"word-line-metrics: ({ascent:.6f}, {descent:.6f})")
    if paragraph.native_cap_height is not None:
        args.append(f"native-cap-height: {format_number(paragraph.native_cap_height)}pt")
    if paragraph.align and not for_list:
        args.append(f"align: {typst_string(paragraph.align)}")
    if paragraph.space_before is not None:
        args.append(f"before: {format_length(paragraph.space_before)}")
    if paragraph.space_after is not None:
        args.append(f"after: {format_length(paragraph.space_after)}")
    if paragraph.line_spacing_rule is not None:
        args.append(f"line-spacing-rule: {typst_string(paragraph.line_spacing_rule)}")
    if paragraph.line_spacing is not None:
        args.append(f"line-spacing: {format_number(paragraph.line_spacing)}")
    if paragraph.line_spacing_pt is not None:
        args.append(f"line-spacing-pt: {format_number(paragraph.line_spacing_pt)}pt")
    if for_list:
        if paragraph.indent_left is not None:
            args.append(f"left-indent: {format_length(paragraph.indent_left)}")
        if paragraph.first_line_indent is not None:
            args.append(f"first-line-indent: {format_length(paragraph.first_line_indent)}")
        return args
    if paragraph.indent_left is not None:
        args.append(f"left-indent: {format_length(paragraph.indent_left)}")
    if paragraph.indent_right is not None:
        args.append(f"right-indent: {format_length(paragraph.indent_right)}")
    if paragraph.first_line_indent is not None:
        args.append(f"first-line-indent: {format_length(paragraph.first_line_indent)}")
    if paragraph.keep_with_next is not None:
        args.append(f"keep-with-next: {_bool(paragraph.keep_with_next)}")
    if paragraph.keep_lines is not None:
        args.append(f"keep-lines: {_bool(paragraph.keep_lines)}")
    if paragraph.page_break_before:
        args.append("page-break-before: true")
    if paragraph.bookmarks:
        names = ", ".join(typst_string(name) for name in paragraph.bookmarks)
        args.append(f"bookmarks: ({names},)")
    return args


def render_image(block: ImageBlock) -> str:
    image = block.image
    # With reconstruction the visible Word image wins over native code.
    # An authored body may refer to local definitions not rebuilt from DOCX.
    if image.typst_source and not image.path:
        return image.typst_source
    if not image.path:
        return f"#docx-unsupported-image({typst_string(image.alt or 'image')})"
    args = [typst_string(image.path)]
    if image.width_pt:
        args.append(f"width: {format_length(image.width_pt)}")
    if image.height_pt:
        args.append(f"height: {format_length(image.height_pt)}")
    if image.alt:
        args.append(f"alt: {typst_string(image.alt)}")
    if image.width_pt and image.height_pt:
        args.append('fit: "stretch"')
    if block.align:
        args.append(f"align: {typst_string(block.align)}")
    for name, value in (
        ("before", block.space_before), ("after", block.space_after),
        ("left-indent", block.left_indent), ("right-indent", block.right_indent),
        ("first-line-indent", block.first_line_indent),
    ):
        if value is not None:
            args.append(f"{name}: {format_length(value)}")
    if block.keep_with_next is not None:
        args.append(f"keep-with-next: {_bool(block.keep_with_next)}")
    if block.caption:
        caption = "\n\n".join(render_block(item).strip() for item in block.caption).strip()
        args.append(f"caption: [{caption}]")
    return f"#docx-image({', '.join(args)})"


def render_table(table: TableBlock) -> str:
    if not table.rows:
        return ""
    column_count = len(table.columns) or max(
        (cell.col + cell.colspan for row in table.rows for cell in row), default=1
    )
    column_count = max(1, column_count)
    lines = ["#docx-table("]
    lines.append(f"  columns: {column_count},")
    lines.append(f"  rows: {len(table.rows)},")
    if table.columns and any(width is not None for width in table.columns):
        widths = [format_length(width) if width is not None else "1fr" for width in table.columns]
        if len(widths) < column_count:
            widths.extend(["1fr"] * (column_count - len(widths)))
        lines.append(f"  widths: ({', '.join(widths)}),")
    if table.header_rows:
        lines.append(f"  header-rows: {table.header_rows},")
    merges = [
        f"({cell.row}, {cell.col}, {cell.rowspan}, {cell.colspan})"
        for row in table.rows
        for cell in row
        if cell.rowspan > 1 or cell.colspan > 1
    ]
    if merges:
        lines.append(f"  merges: ({', '.join(merges)},),")
    fills = [
        f"({cell.row}, {cell.col}, {typst_string(cell.fill)})"
        for row in table.rows
        for cell in row
        if cell.fill
    ]
    if fills:
        lines.append(f"  fills: ({', '.join(fills)},),")
    valigns = [
        f"({cell.row}, {cell.col}, {typst_string(cell.valign)})"
        for row in table.rows
        for cell in row
        if cell.valign
    ]
    if valigns:
        lines.append(f"  valigns: ({', '.join(valigns)},),")
    if table.style:
        lines.append(f"  style: {typst_string(table.style)},")
    if table.align:
        lines.append(f"  align: {typst_string(table.align)},")
    if table.word_table_placement:
        indent = table.word_table_indent
        lines.append(f"  word-indent: {'none' if indent is None else format_length(indent)},")
        if table.word_table_style_indent is not None:
            lines.append(f"  word-style-indent: {format_length(table.word_table_style_indent)},")
        if table.word_table_anchor:
            lines.append(f"  word-anchor: {typst_string(table.word_table_anchor)},")
    if table.stroke:
        lines.append(f"  stroke: {table.stroke},")
    if table.borders:
        lines.append("  borders: (" + ", ".join(f"{edge}: {value}" for edge, value in table.borders.items()) + "),")
    lines.append(f"  native-text-bounds: {_bool(table.native_text_bounds)},")
    if table.word_block_spacing:
        lines.append("  word-block-spacing: true,")
    for name, length in (("before", table.space_before), ("after", table.space_after)):
        if length is not None:
            lines.append(f"  {name}: {format_length(length)},")
    if table.word_row_insets:
        lines.append("  word-row-insets: true,")
    if table.cell_default_insets:
        values = tuple(table.cell_default_insets.values())
        if all(value == values[0] for value in values):
            lines.append(f"  inset: {format_number(values[0])}pt,")
        else:
            edges = ", ".join(f"{edge}: {format_number(value)}pt" for edge, value in table.cell_default_insets.items())
            lines.append(f"  inset: ({edges}),")
    elif table.cell_margins_pt is not None:
        lines.append(f"  inset: {format_number(table.cell_margins_pt)}pt,")
    insets = [f"({cell.row}, {cell.col}, (" + ", ".join(
        f"{edge}: {format_number(value)}pt" for edge, value in cell.insets.items()) + "))"
        for row in table.rows for cell in row if cell.insets]
    if insets:
        lines.append(f"  cell-insets: ({', '.join(insets)},),")
    continuations = [
        f"({physical_row}, {cell.col}, (" + ", ".join(
            f"{edge}: {format_number(value)}pt" for edge, value in margins.items()
        ) + ("))" if margins else ":))")
        for row in table.rows for cell in row
        for physical_row, margins in sorted(cell.continuation_insets.items())
    ]
    if continuations:
        lines.append(f"  continuation-insets: ({', '.join(continuations)},),")
    borders = [f"({cell.row}, {cell.col}, (" + ", ".join(
        f"{edge}: {value}" for edge, value in cell.borders.items()) + "))"
        for row in table.rows for cell in row if cell.borders]
    if borders:
        lines.append(f"  cell-borders: ({', '.join(borders)},),")
    nowrap = [f"({cell.row}, {cell.col})" for row in table.rows for cell in row if cell.no_wrap]
    if nowrap:
        lines.append(f"  cell-no-wrap: ({', '.join(nowrap)},),")
    lines.append(f"  keep-together: {_bool(table.keep_together)},")
    lines.append("  cells: (")
    for row in table.rows:
        for cell in row:
            content = _render_cell(cell, word_preview=table.word_row_insets)
            lines.append(f"    [{content}],")
    lines.append("  ),")
    lines.append(")")
    return "\n".join(lines)


def _render_cell(cell: TableCell, *, word_preview: bool = False) -> str:
    rendered = [render_paragraph(block, cell_start=True) if word_preview and i == 0
                and isinstance(block, Paragraph) else render_block(block).strip()
                for i, block in enumerate(cell.blocks)]
    return "\n\n".join(item for item in rendered if item)


def render_section(
    section: SectionBreak,
    header_blocks: list[Block] | None = None,
    footer_blocks: list[Block] | None = None,
) -> str:
    page = page_dict(section.page)
    inner = page[1:-1].strip() if page.startswith("(") and page.endswith(")") else page
    header_content = section.header if header_blocks is None else header_blocks
    footer_content = section.footer if footer_blocks is None else footer_blocks
    header = "\n\n".join(render_block(block).strip() for block in header_content).strip()
    footer = "\n\n".join(render_block(block).strip() for block in footer_content).strip()
    fields = [inner] if inner else []
    if header:
        fields.append(f"header: [#docx-header({_page_length(section.page.header_distance)})[\n{_indent(header, 2)}\n]]")
    else:
        fields.append("header: none")
    if footer:
        fields.append(f"footer: [#docx-footer({_page_length(section.page.footer_distance)})[\n{_indent(footer, 2)}\n]]")
    else:
        fields.append("footer: none")
    return "#pagebreak()\n#set page(" + ", ".join(fields) + ")"


def render_header_footer(blocks: list[Block]) -> str:
    return "\n\n".join(render_block(block).strip() for block in blocks if render_block(block).strip()).strip()


# ---------------------------------------------------------------------------
# Document rendering
# ---------------------------------------------------------------------------


def render_document(document: Document, *, explicit_defaults: bool = True) -> str:
    from .source_origin import LEGACY_EDIT_LINE, WORD_ORIGIN
    metadata = document.metadata
    lines: list[str] = [
        f"// Generated by docx-typst {__version__} from {document.source or 'a Word document'}.",
        LEGACY_EDIT_LINE,
        WORD_ORIGIN,
        "// Header/footer distances are from the page edges. Typst does not expand",
        "// the body margins for an oversized Word header or footer; review those pages.",
        "",
        '#import "template.typ": *',
        "",
        render_styles(document),
        "",
        "#show: docx-document.with(",
    ]
    meta = []
    if metadata.title:
        meta.append(f"  title: {typst_string(metadata.title)},")
    if metadata.author:
        meta.append(f"  author: {typst_string(metadata.author)},")
    if metadata.subject:
        meta.append(f"  subject: {typst_string(metadata.subject)},")
    if metadata.keywords:
        meta.append(f"  keywords: {typst_string(metadata.keywords)},")
    lines.extend(meta)
    lines.append(f"  page: {page_dict(document.page)},")
    if explicit_defaults:
        if "Footnote Text" in document.styles:
            lines.append("  styles: docx-styles,")
        if document.word_compatibility_mode is not None:
            lines.append(f"  word-compatibility-mode: {document.word_compatibility_mode},")
        normal = document.styles.get("Normal")
        family = normal.font if normal and normal.font else document.default_font
        size = normal.size if normal and normal.size is not None else document.default_size
        language = document.default_language or "en"
        region = typst_string(document.default_region) if document.default_region else "none"
        hyphenate = "auto" if document.hyphenate is None else _bool(document.hyphenate)
        lines.extend([
            "  // Explicit base settings; recovered paragraph and run styles override them.",
            "  text-defaults: (",
            f"    font: {typst_string(family)}, size: {format_length(size)}, fill: black,",
            '    weight: "regular", style: "normal", fallback: true, tracking: 0pt, kerning: true,',
            f'    hyphenate: {hyphenate}, lang: {typst_string(language)}, region: {region},',
            '    top-edge: "cap-height", bottom-edge: "baseline",',
            "  ),",
            "  paragraph-defaults: (",
            f"    leading: 7pt, spacing: {format_number(1.2 * size)}pt, justify: false, linebreaks: auto,",
            "    first-line-indent: 0pt, hanging-indent: 0pt,",
            "  ),",
        ])
    lines.append(f"  header-distance: {_page_length(document.page.header_distance)},")
    lines.append(f"  footer-distance: {_page_length(document.page.footer_distance)},")

    header = render_header_footer(document.header)
    footer = render_header_footer(document.footer)
    if header:
        lines.append("  header: [")
        lines.append(_indent(header, 4))
        lines.append("  ],")
    elif explicit_defaults:
        lines.append("  header: none,")
    if footer:
        lines.append("  footer: [")
        lines.append(_indent(footer, 4))
        lines.append("  ],")
    elif explicit_defaults:
        lines.append("  footer: none,")
    lines.append(")")
    lines.append("")
    current_header = document.header
    current_footer = document.footer
    rendered_blocks: list[str] = []
    for block in document.blocks:
        if isinstance(block, SectionBreak):
            if block.header:
                current_header = block.header
            elif not block.header_linked:
                current_header = []
            if block.footer:
                current_footer = block.footer
            elif not block.footer_linked:
                current_footer = []
            rendered_blocks.append(
                render_section(block, current_header, current_footer)
            )
        else:
            rendered_blocks.append(render_block(block))
    body = "\n\n".join(item for item in rendered_blocks if item.strip())
    lines.append(body.strip())
    lines.append("")
    if any("#docx-inline-spaces(" in line for line in lines):
        # Define this in the entrypoint so custom templates do not need updating.
        anchor = lines.index('#import "template.typ": *')
        lines.insert(anchor + 1, "#let docx-inline-spaces(count) = h(count * 3pt)")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def _indent(text: str, spaces: int) -> str:
    if not text:
        return text
    prefix = " " * spaces
    return "\n".join(prefix + line if line else line for line in text.split("\n"))


def _bool(value: bool) -> str:
    return "true" if value else "false"
