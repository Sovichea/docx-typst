"""Paragraph, run, and field reading for the forward converter."""

from __future__ import annotations

from dataclasses import replace
import re
from unicodedata import name as _unicode_name
from typing import Any, Iterable

from .cross_references import make_reference, parse_reference, whole_paragraph_bookmark
from .docx_reader import _diff, _heading_level
from .model import Block, ImageBlock, PageBreak, Paragraph, Run
from .ooxml import attr, first, local_name, relationship_target


class ParagraphMixin:
    def _read_paragraph(self, paragraph: Any, part: Any, *,
                        table_ppr: tuple[Any, ...] | None = None) -> list[Block]:
        from .decorations import read_rule
        rule = read_rule(paragraph)
        if rule is not None:
            return [rule]
        from .source_preservation import read_canvas
        native = read_canvas(self, paragraph)
        if native is not None:
            self.counts["canvases"] += 1
            return [native]
        style_id = self.styles.paragraph_style_id(paragraph)
        style_name = self.styles.style_name(style_id) or "Normal"
        self.used_style_ids.add(style_id)
        num_ilvl, num_id = self.styles.numbering_properties(paragraph)
        numbering_level = self.numbering.level(num_id, num_ilvl or 0) if num_id else None
        ppr = self.styles.paragraph_properties(
            paragraph, numbering_level.ppr if numbering_level else None
        )
        spacing = None
        if table_ppr is not None:
            spacing = self.styles.table_paragraph_spacing(
                paragraph, table_ppr, numbering_level.ppr if numbering_level else None)
            if spacing:
                # Table rules may switch between scalar and physical line units.
                for key in ("line_spacing", "line_spacing_pt", "line_spacing_rule"):
                    ppr.pop(key, None)
                ppr.update(spacing)
        style_ppr = self.styles.style_paragraph_properties(style_id)
        direct_ppr = _diff(ppr, style_ppr)
        # A line rule and its value are one override (their units depend on
        # the rule). Preserve an explicit override even when its numeric
        # value is equal to the inherited value.
        line_keys = ("line_spacing_rule", "line_spacing_pt", "line_spacing")
        direct_spacing = first(paragraph, "./w:pPr/w:spacing")
        if table_ppr is not None:
            for key, edge in (("space_before", "before"), ("space_after", "after")):
                if attr(direct_spacing, "w:" + edge) is not None and key in ppr:
                    direct_ppr[key] = ppr[key]
        if (any(key in direct_ppr for key in line_keys)
                or any(attr(direct_spacing, name) is not None for name in ("w:line", "w:lineRule"))):
            direct_ppr.update({key: ppr[key] for key in line_keys if key in ppr})

        heading_level = _heading_level(
            style_name, style_id, style_ppr.get("outline_level")
        )
        marker = None
        list_kind = None
        number_id = None
        if num_id and numbering_level is not None and numbering_level.fmt not in {"none"}:
            marker_text, marker_level = self.numbering.next(num_id, num_ilvl or 0)
            if marker_level is not None:
                marker = marker_text
                list_kind = "bullet" if marker_level.fmt == "bullet" else "number"
                number_id = num_id
        elif num_id:
            self.warn(
                "numbering_none",
                "skipped",
                f"paragraph:{self.counts['paragraphs']}",
                source_type="numbering",
                fallback="ordinary paragraph",
                reason="numbering format is 'none'",
            )

        before_inline = len(self.model.diagnostics)
        runs, bookmarks = self._read_inline(paragraph, part, style_id)
        if style_name.casefold() == "caption" and all(run.kind == "text" for run in runs):
            instruction = "".join(paragraph.xpath(".//w:instrText/text()"))
            simple = paragraph.xpath("./w:fldSimple/@w:instr")
            if len(simple) == 1 and not instruction:
                instruction = simple[0]
            sequence = re.fullmatch(r'\s*SEQ\s+"?(Figure|Table)"?(?:\s+\\\*\s+ARABIC)?\s*', instruction, re.I)
            if sequence:
                label = sequence[1].capitalize()
                body = "".join(run.text for run in runs)
                caption = re.match(r"^" + label + r" [0-9]+([.:–—-]?[ \t]+)(?=\S)", body)
                if caption:
                    cut = caption.end()
                    trimmed = []
                    for run in runs:
                        size = len(run.text)
                        if cut < size:
                            from dataclasses import replace
                            trimmed.append(replace(run, text=run.text[cut:]))
                        cut = max(0, cut - size)
                    runs = trimmed
                    direct_ppr["caption_kind"] = label.lower()
                    direct_ppr["caption_separator"] = caption[1]
                    self.model.diagnostics[before_inline:] = [
                        diagnostic for diagnostic in self.model.diagnostics[before_inline:]
                        if diagnostic.issue != "field_seq"
                    ]
        if any(run.kind == "tab" for run in runs):
            tab_stops = self._paragraph_tab_stops(
                paragraph, numbering_level.ppr if numbering_level else None, table_ppr or ())
            if tab_stops:
                direct_ppr["tab_stops"] = tab_stops
        blocks: list[Block] = []
        current: list[Run] = []
        for run in runs:
            if run.kind in {"page-break", "column-break"}:
                if current or not self.keep_empty:
                    blocks.append(
                        self._paragraph_block(
                            current,
                            style_name=style_name,
                            ppr=direct_ppr,
                            heading_level=heading_level,
                            list_kind=list_kind,
                            marker=marker,
                            number_id=number_id,
                            list_level=num_ilvl or 0,
                            style_id=style_id,
                            bookmarks=bookmarks,
                        )
                    )
                blocks.append(PageBreak())
                current = []
                if run.kind == "column-break":
                    self.warn(
                        "column_break",
                        "approximated",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="column break",
                        fallback="page break",
                        reason="Typst columns do not expose Word's column-break control",
                    )
            else:
                current.append(run)
        if current or not self.keep_empty:
            blocks.append(
                self._paragraph_block(
                    current,
                    style_name=style_name,
                    ppr=direct_ppr,
                    heading_level=heading_level,
                    list_kind=list_kind,
                    marker=marker,
                    number_id=number_id,
                    list_level=num_ilvl or 0,
                    style_id=style_id,
                    bookmarks=bookmarks,
                )
            )
        if spacing is not None and getattr(self, "word_table_preview", True):
            from .text_bounds import word_table_line_gap, word_table_line_metrics
            typography = self.styles.style_run_properties(style_id)
            family = typography.get("font") or self._default_font
            for block in blocks:
                if (isinstance(block, Paragraph) and spacing.get("line_spacing_rule", "multiple") == "multiple"
                        and block.runs and all(
                            run.kind == "break" or (run.kind == "text" and all(
                                ord(c) < 128 or "LATIN" in _unicode_name(c) for c in run.text)
                                and not any((run.font, run.size, run.bold is not None, run.italic is not None,
                                             run.superscript, run.subscript, run.style_name)))
                            for run in block.runs)):
                    bold, italic = bool(typography.get("bold")), bool(typography.get("italic"))
                    metrics = word_table_line_metrics(family, bold, italic)
                    if metrics:
                        block.word_line_metrics = (metrics[0], metrics[1] + word_table_line_gap(family, bold, italic))
        self.counts["paragraphs"] += 1
        if heading_level is not None:
            self.counts["headings"] += 1
        if list_kind:
            self.counts["list_items"] += 1
        return blocks

    def _paragraph_tab_stops(
        self, paragraph: Any, numbering_ppr: Any | None, table_ppr: tuple[Any, ...],
    ) -> tuple[tuple[float, str] | tuple[float, str, str], ...]:
        """Flatten Word's inherited stop list while respecting position overrides."""
        positions: dict[int, tuple[str, str | None]] = {}
        for source in reversed(self.styles._ppr_sources(paragraph, numbering_ppr, table_ppr)):
            tabs = first(source, "./w:tabs")
            if tabs is None:
                continue
            for stop in tabs:
                if local_name(stop) != "tab":
                    continue
                try:
                    position = int(attr(stop, "w:pos") or "")
                except ValueError:
                    continue
                kind = attr(stop, "w:val") or "left"
                if kind == "num" and numbering_ppr is source:
                    # The list writer already locates the generated numbering marker.
                    continue
                if kind == "clear":
                    positions.pop(position, None)
                else:
                    positions[position] = (kind, attr(stop, "w:leader"))
        stops = []
        for position, (kind, leader) in sorted(positions.items()):
            if kind in {"left", "right", "center"} and position >= 0:
                stops.append((position / 20, kind, "dot") if leader == "dot" else (position / 20, kind))
            if (kind not in {"left", "right", "center"} or position < 0
                    or leader not in {None, "none", "dot"}):
                self.warn(
                    "custom_tab_stop", "approximated", f"paragraph:{self.counts['paragraphs']}",
                    source_type="tab stop", fallback="supported stop without a leader, or default tab",
                    reason="Only nonnegative left, right and center stops with no leader or a dotted leader are preserved.",
                )
        return tuple(stops)

    def _paragraph_block(
        self,
        runs: list[Run],
        *,
        style_name: str,
        ppr: dict[str, Any],
        heading_level: int | None,
        list_kind: str | None,
        marker: str | None,
        number_id: int | None,
        list_level: int,
        style_id: str | None,
        bookmarks: list[str],
    ) -> Block:
        image_runs = [run for run in runs if run.kind == "image"]
        has_text = any(run.text for run in runs if run.kind in {"text", "field", "footnote"})
        if len(image_runs) == 1 and len(runs) == 1 and not has_text:
            image = image_runs[0].image
            if image is not None and self.extract_media and image.path:
                inherited = self.styles.style_paragraph_properties(style_id)
                effective = {**inherited, **ppr}
                # Position of an anchor cannot be inferred from the paragraph's
                # horizontal alignment or indents.
                if image.floating:
                    return ImageBlock(image=image, align="left")
                alignment = effective.get("align", "left")
                return ImageBlock(
                    image=image,
                    align=alignment if alignment in {"left", "center", "right"} else "left",
                    space_before=effective.get("space_before", 0.0),
                    space_after=effective.get("space_after", 0.0),
                    left_indent=effective.get("left_indent", 0.0),
                    right_indent=effective.get("right_indent", 0.0),
                    first_line_indent=effective.get("first_line_indent", 0.0),
                    keep_with_next=effective.get("keep_with_next"),
                )
        return Paragraph(
            runs=runs,
            style=style_name,
            tab_stops=ppr.get("tab_stops"),
            caption_kind=ppr.get("caption_kind"),
            caption_separator=ppr.get("caption_separator", ". "),
            align=ppr.get("align"),
            list_kind=list_kind,
            list_level=list_level,
            list_style=style_name
            if style_name.lower().startswith("list")
            else (
                "List Bullet"
                if list_kind == "bullet"
                else "List Number"
                if list_kind == "number"
                else None
            ),
            marker=marker,
            number_id=number_id,
            indent_left=ppr.get("left_indent"),
            indent_right=ppr.get("right_indent"),
            first_line_indent=ppr.get("first_line_indent"),
            space_before=ppr.get("space_before"),
            space_after=ppr.get("space_after"),
            line_spacing=ppr.get("line_spacing"),
            line_spacing_pt=ppr.get("line_spacing_pt"),
            line_spacing_rule=ppr.get("line_spacing_rule"),
            keep_with_next=ppr.get("keep_with_next"),
            keep_lines=ppr.get("keep_lines"),
            page_break_before=ppr.get("page_break_before"),
            heading_level=heading_level,
            outline_level=ppr.get("outline_level"),
            bookmarks=bookmarks,
            native_cap_height=next((self.native_sources.get("records", {}).get("text:" + name, {}).get("cap")
                                    for name in bookmarks if name.startswith("dxt_text_")), None),
        )

    # -- inline content --------------------------------------------------

    def _read_inline(
        self, paragraph: Any, part: Any, style_id: str
    ) -> tuple[list[Run], list[str]]:
        bookmarks: list[str] = []
        runs: list[Run] = []
        field: dict[str, Any] | None = None

        def finish_field(state: dict[str, Any]) -> list[Run]:
            instruction = state.get("instruction", "")
            result: list[Run] = state.get("result", [])
            command = (
                instruction.strip().split(" ", 1)[0] if instruction.strip() else ""
            ).upper()
            def page_field(name: str) -> list[Run]:
                styled = next((run for run in result if run.kind == "text" and run.text.strip()), None)
                return [replace(styled, kind="field", field=name, text="") if styled is not None
                        else Run(kind="field", field=name)]

            if command == "PAGEREF" and "_dxt_document_end" in instruction:
                return page_field("NUMPAGES_PADDED" if '"00"' in instruction else "NUMPAGES")
            reference = parse_reference(instruction)
            if reference and reference[0] == "text":
                # Reconstructing a partial/overlapping range as a paragraph
                # bookmark would silently change the field at its next update.
                _, target, _ = reference
                scope = whole_paragraph_bookmark(getattr(part, "element", self.docx.element), target)
                if scope is None and part is not self.docx.part:
                    scope = whole_paragraph_bookmark(self.docx.element, target)
                if scope is False:
                    self.warn(
                        "partial_ref_bookmark", "approximated",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="Word REF field",
                        fallback="cached field result emitted as text",
                        reason="the bookmark does not cover a single whole paragraph",
                        expected_loss="The field becomes static text",
                    )
                    return result or [Run(text=instruction)]
            if reference:
                text = "".join(run.text for run in result)
                first_run = next((run for run in result if run.kind == "text" and run.text), Run())
                self.counts["fields"] += 1
                return [replace(first_run, kind="field", field=make_reference(*reference), text=text)]
            if command in {"PAGE", "NUMPAGES", "SECTIONPAGES"}:
                self.counts["fields"] += 1
                return page_field(command)
            if command == "HYPERLINK":
                match = re.search(r'"([^"]+)"', instruction)
                target = match.group(1) if match else ""
                for run in result:
                    if target:
                        run.link = target
                if not result and target:
                    result = [Run(text=target, link=target)]
                self.counts["links"] += 1
                return result
            if command in {"TOC", "REF", "PAGEREF", "SEQ", "DOCPROPERTY", "STYLEREF"}:
                self.warn(
                    "field_" + command.lower(),
                    "approximated",
                    f"paragraph:{self.counts['paragraphs']}",
                    source_type=f"{command} field",
                    fallback="cached field result emitted as text",
                    reason="the reverse converter does not recompute Word fields",
                    expected_loss="The field becomes static text",
                )
                return result or [Run(text=instruction)]
            if command:
                self.warn(
                    "field",
                    "approximated",
                    f"paragraph:{self.counts['paragraphs']}",
                    source_type=f"{command} field",
                    fallback="cached result emitted as text",
                    reason="Typst has no Word field equivalent",
                )
            return result or ([Run(text=instruction)] if instruction else [])

        def walk(nodes: Iterable[Any], link: str | None = None, anchor: str | None = None) -> None:
            nonlocal field
            for node in nodes:
                name = local_name(node)
                if name == "r":
                    fld = first(node, "./w:fldChar")
                    if fld is not None:
                        kind = attr(fld, "w:fldCharType")
                        if kind == "begin":
                            field = {"instruction": "", "result": [], "phase": "instruction"}
                        elif kind == "separate" and field is not None:
                            field["phase"] = "result"
                        elif kind == "end" and field is not None:
                            finished = finish_field(field)
                            field = None
                            runs.extend(finished)
                        continue
                    instr = first(node, "./w:instrText")
                    if (
                        instr is not None
                        and field is not None
                        and field.get("phase") == "instruction"
                    ):
                        field["instruction"] = field.get("instruction", "") + (
                            instr.text or ""
                        )
                        continue
                    run_list = self._read_run(
                        node, part, style_id, link=link, anchor=anchor
                    )
                    if field is not None and field.get("phase") == "result":
                        field.setdefault("result", []).extend(run_list)
                    else:
                        runs.extend(run_list)
                elif name == "hyperlink":
                    rel_id = node.get(
                        "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
                    )
                    target, _external = relationship_target(part, rel_id)
                    node_anchor = attr(node, "w:anchor")
                    walk(node, link=target or link, anchor=node_anchor or anchor)
                    self.counts["links"] += 1
                elif name in {"ins", "moveTo"}:
                    self.warn(
                        "tracked_change",
                        "approximated",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="tracked insertion",
                        fallback="inserted content included; change metadata dropped",
                        reason="Typst source records accepted content, not revision history",
                        expected_loss="Tracked-change metadata is lost",
                    )
                    walk(node, link, anchor)
                elif name in {"del", "moveFrom"}:
                    self.warn(
                        "tracked_deletion",
                        "skipped",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="tracked deletion",
                        fallback="deleted content omitted",
                        reason="the Typst project represents the accepted document",
                        expected_loss="Deleted content and revision history are lost",
                    )
                elif name in {"smartTag", "customXml", "sdt"}:
                    content = first(node, "./w:sdtContent")
                    walk(content if content is not None else node, link, anchor)
                elif name == "fldSimple":
                    instruction = attr(node, "w:instr", "") or ""
                    before = len(runs)
                    walk(node, link, anchor)
                    temp = runs[before:]
                    if temp:
                        del runs[before:]
                    state = {
                        "instruction": instruction,
                        "result": temp,
                        "phase": "result",
                    }
                    runs.extend(finish_field(state))
                elif name == "bookmarkStart":
                    bookmark = attr(node, "w:name")
                    if bookmark and (not bookmark.startswith("_") or re.fullmatch(r"_Ref[0-9]{1,36}", bookmark)):
                        bookmarks.append(bookmark)
                elif name in {"commentRangeStart", "commentRangeEnd", "commentReference"}:
                    self.warn(
                        "comment",
                        "skipped",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="comment",
                        fallback="comment omitted",
                        reason="the supported Typst subset has no comment model",
                        expected_loss="Review comments and replies are lost",
                    )
                elif name in {
                    "proofErr",
                    "bookmarkEnd",
                    "permStart",
                    "permEnd",
                    "moveFromRangeStart",
                    "moveFromRangeEnd",
                    "moveToRangeStart",
                    "moveToRangeEnd",
                }:
                    continue
                elif name in {"oMath", "oMathPara"}:
                    text = "".join(node.itertext())
                    self.warn(
                        "math",
                        "approximated",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="Office Math",
                        fallback="linear text emitted",
                        reason="Office Math is not translated to Typst math",
                        expected_loss="Equation layout and symbols may be lost",
                    )
                    if text:
                        runs.append(Run(text=text))
                elif name == "altChunk":
                    continue
                else:
                    walk(node, link, anchor)

        walk(paragraph)
        if field is not None:
            runs.extend(finish_field(field))
        from .docx_reader import split_font_face
        for run in runs:
            if run.font:
                family, weight = split_font_face(run.font)
                if weight:
                    run.font, run.weight = family, weight
        return _merge_runs(runs), bookmarks

    def _read_run(
        self,
        run: Any,
        part: Any,
        paragraph_style_id: str,
        *,
        link: str | None = None,
        anchor: str | None = None,
    ) -> list[Run]:
        props = self.styles.run_properties(run, paragraph_style_id)
        base = self.styles.style_run_properties(paragraph_style_id)
        direct = _diff(props, base)
        results: list[Run] = []

        def add(text: str = "", **kwargs: Any) -> None:
            data = dict(direct)
            data.update(kwargs)
            data["text"] = text
            if link:
                data["link"] = link
            if anchor:
                data["anchor"] = anchor
            results.append(Run(**data))

        for node in run:
            name = local_name(node)
            if name == "t":
                add(node.text or "")
            elif name == "tab":
                add("", kind="tab")
            elif name == "br":
                kind = attr(node, "w:type")
                if kind == "page":
                    add("", kind="page-break")
                elif kind == "column":
                    add("", kind="column-break")
                else:
                    add("", kind="break")
            elif name == "cr":
                add("", kind="break")
            elif name == "noBreakHyphen":
                add("\u2011")
            elif name == "softHyphen":
                add("\u00ad")
            elif name == "sym":
                char = attr(node, "w:char")
                font = attr(node, "w:font")
                if char:
                    try:
                        value = int(char, 16)
                        if value >= 0xF000:
                            value -= 0xF000
                        add(chr(value))
                    except ValueError:
                        add("")
                if font:
                    self.warn(
                        "symbol_font",
                        "approximated",
                        f"paragraph:{self.counts['paragraphs']}",
                        source_type="symbol",
                        fallback="Unicode codepoint emitted",
                        reason=f"symbol font {font!r} is not available in Typst",
                    )
            elif name == "drawing":
                results.extend(self._read_drawing(node, part))
            elif name == "pict":
                results.extend(self._read_vml(node, part))
            elif name == "object":
                self.warn(
                    "ole_object",
                    "unsupported",
                    f"paragraph:{self.counts['paragraphs']}",
                    source_type="OLE object",
                    fallback="omitted",
                    reason="embedded OLE objects are not converted",
                    expected_loss="The embedded object and its preview are missing",
                )
            elif name == "footnoteReference":
                note_id = attr(node, "w:id")
                note = self._footnotes.get(note_id or "")
                number = self.counts["footnotes"] + 1
                self.counts["footnotes"] += 1
                if note is None:
                    self.warn("missing_footnote", "unsupported", f"paragraph:{self.counts['paragraphs']}",
                              source_type="footnote", reason="the Word note body is missing")
                else:
                    from .model import Footnote
                    if attr(node, "w:customMarkFollows") in {"1", "true", "on"}:
                        self.warn("custom_footnote_mark", "approximated", f"paragraph:{self.counts['paragraphs']}",
                                  source_type="footnote", fallback="automatic numbering")
                    add("", kind="footnote", footnote=Footnote(number=number, blocks=note))
            elif name == "endnoteReference":
                self.warn(
                    "endnote",
                    "unsupported",
                    f"paragraph:{self.counts['paragraphs']}",
                    source_type="endnote",
                    fallback="marker omitted",
                    reason="endnotes are outside the supported subset",
                    expected_loss="Endnote content is missing",
                )
            elif name == "commentReference":
                self.warn(
                    "comment",
                    "skipped",
                    f"paragraph:{self.counts['paragraphs']}",
                    source_type="comment",
                    fallback="comment omitted",
                    reason="the supported Typst subset has no comment model",
                    expected_loss="Review comments are lost",
                )
            elif name in {"lastRenderedPageBreak", "rPr", "fldChar", "instrText"}:
                continue
            elif name == "tbl":
                continue
            else:
                text = node.text
                if text:
                    add(text)
        return results


def _merge_runs(runs: list[Run]) -> list[Run]:
    merged: list[Run] = []
    for run in runs:
        if run.kind != "text" or not run.text:
            merged.append(run)
            continue
        if merged and merged[-1].kind == "text" and _same_format(merged[-1], run):
            merged[-1].text += run.text
        else:
            merged.append(run)
    return merged


def _same_format(left: Run, right: Run) -> bool:
    fields = (
        "bold",
        "weight",
        "italic",
        "underline",
        "strike",
        "small_caps",
        "all_caps",
        "superscript",
        "subscript",
        "color",
        "highlight",
        "font",
        "east_asia_font",
        "complex_script_font",
        "complex_script_size",
        "complex_script_bold",
        "complex_script_italic",
        "complex_script_language",
        "force_complex_script",
        "size",
        "code",
        "link",
        "anchor",
        "style_name",
    )
    return all(getattr(left, field) == getattr(right, field) for field in fields)
