"""Parse the documented static Typst subset into the shared document model."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Any

from .model import (
    Block,
    CodeBlock,
    Document,
    DecorativeRule,
    PageBreak,
    PageSetup,
    Paragraph,
    Run,
    SectionBreak,
    StyleDef,
)
from .typst_blocks import BlockBuilderMixin
from .typst_inline import InlineParser
from .typst_syntax import (
    Content,
    balanced,
    length_to_pt,
    parse_call_arguments,
    parse_value,
    strip_comments,
    UnitValue,
)
from .typst_values import (
    page_setup_from_dict,
    string_value as _string,
    style_from_spec,
)


class TypstParser(BlockBuilderMixin):
    def __init__(self, source: Path, text: str):
        self.source = source
        self.raw_text = text
        self.text = strip_comments(text)
        self.document = Document(source=source.name)
        self.inline = InlineParser(self.document, "body")
        self.inline.parse_blocks = self._parse_blocks
        self._current_page = self.document.page
        self._pending_page_number_start: int | None = None
        self._table_settings: dict[str, Any] = {}
        self._table_par_settings: dict[str, Any] = {}
        self._paragraph_spacing = 13.2
        self._explicit_paragraph_spacing = False
        self._heading_block_styles: dict[int | None, dict[str, Any]] = {}
        self._heading_text_styles: dict[int | None, dict[str, Any]] = {}
        self._layout_width: float | None = None
        self._paragraph_leading: Any = UnitValue(7, "pt")
        self._parse_depth = 0
        self._table_helpers: dict[str, dict[str, Any]] = {}
        self._panel_helpers: dict[str, dict[str, Any]] = {}
        self._text_helpers: dict[str, dict[str, Any]] = {}
        # Resolve simple content-only wrappers from local imports, such as the
        # template's compact-table. Do not evaluate arbitrary helper code.
        modules = [self.raw_text]
        for imported in re.findall(r'#import\s+"([^"\n]+)"', self.raw_text):
            path = self.source.parent / imported
            if not imported.startswith("@") and path.is_file():
                modules.append(path.read_text(encoding="utf-8-sig"))
        for module in modules:
            constants = {}
            for binding in re.finditer(r"#let\s+([\w-]+)\s*=\s*\(", module):
                arguments, _ = balanced(module, binding.end() - 1, "(", ")")
                value = parse_value("(" + arguments + ")")
                if isinstance(value, dict):
                    constants[binding.group(1)] = value
            for match in re.finditer(r"#let\s+([\w-]+)\(body\)\s*=\s*block\s*\(", module):
                arguments, _ = balanced(module, match.end() - 1, "(", ")")
                positional, named = parse_call_arguments(arguments)
                if len(positional) != 1 or str(positional[0]) != "body":
                    continue
                for key, value in list(named.items()):
                    parts = str(value).split(".")
                    if len(parts) == 2 and parts[0] in constants:
                        named[key] = constants[parts[0]].get(parts[1], value)
                self._panel_helpers[match.group(1)] = named
            for match in re.finditer(r"#let\s+([\w-]+)\(body\)\s*=\s*text\s*\(", module):
                arguments, _ = balanced(module, match.end() - 1, "(", ")")
                positional, named = parse_call_arguments(arguments)
                if len(positional) == 1 and str(positional[0]) == "body":
                    self._text_helpers[match.group(1)] = named
            for match in re.finditer(r"#let\s+([\w-]+)\(body\)\s*=\s*\{\s*set\s+table\s*\(", module):
                arguments, end = balanced(module, match.end() - 1, "(", ")")
                if re.match(r"\s*body\s*\}", module[end:]):
                    self._table_helpers[match.group(1)] = parse_call_arguments(arguments)[1]

    def parse(self) -> Document:
        style_value, style_span = self._style_table()
        if style_value is not None:
            self._apply_styles(style_value)
        show_args, content_start = self._document_show()
        if show_args is not None:
            self._apply_show_args(show_args)
            content = self.text[content_start:]
        else:
            direct = self._direct_document_body()
            if direct is not None:
                args, body, content_start = direct
                self._apply_show_args(args)
                content = body
            else:
                content = self.text
                if style_span is not None:
                    content = content[: style_span[0]] + "\n" * (
                        content[: style_span[1]].count("\n")
                    ) + content[style_span[1] :]
        if re.search(r"(?m)^\s*#show\s*:\s*(?!docx-document\b)[\w-]+", self.text) and not re.search(
            r"(?m)^\s*#docx-settings\s*\(", self.text
        ):
            self.document.warn(
                "opaque_document_template", "unsupported", "document preamble",
                reason="document-wide Typst show rule needs explicit docx-settings for Word page furniture",
                expected_loss="headers, footers or page layout may not carry over",
            )
        self._current_page = self.document.page
        self.document.blocks = self._parse_blocks(content, "body")
        if "Normal" not in self.document.styles:
            self.document.styles["Normal"] = StyleDef(
                name="Normal",
                font=self.document.default_font,
                size=self.document.default_size,
            )
        return self.document

    # -- document preamble ----------------------------------------------

    def _style_table(self) -> tuple[Any, tuple[int, int] | None]:
        match = re.search(r"#let\s+docx-styles\s*=\s*\(", self.text)
        if not match:
            return None, None
        try:
            inner, end = balanced(self.text, match.end() - 1, "(", ")")
        except ValueError:
            return None, None
        from .typst_syntax import parse_value

        return parse_value("(" + inner + ")"), (match.start(), end)

    def _document_show(self) -> tuple[dict[str, Any] | None, int]:
        match = re.search(r"#show\s*:\s*docx-document\.with\s*\(", self.text)
        if not match:
            return None, 0
        try:
            inner, end = balanced(self.text, match.end() - 1, "(", ")")
        except ValueError:
            return None, 0
        _positional, named = parse_call_arguments(inner)
        return named, end

    def _direct_document_body(self) -> tuple[dict[str, Any], str, int] | None:
        match = re.search(r"#docx-document\s*\(", self.text)
        if not match:
            return None
        from .typst_syntax import parse_call_at

        call = parse_call_at(self.text, match.start() + 1)
        if call is None or call.body is None:
            return None
        return call.named, call.body.text, match.start()

    def _apply_show_args(self, args: dict[str, Any]) -> None:
        metadata = self.document.metadata
        metadata.title = _string(args.get("title"))
        metadata.author = _string(args.get("author"))
        metadata.subject = _string(args.get("subject"))
        metadata.keywords = _string(args.get("keywords"))
        compatibility = args.get("word-compatibility-mode")
        if compatibility in (14, 15) and type(compatibility) is int:
            self.document.word_compatibility_mode = compatibility
        page = args.get("page")
        if isinstance(page, dict):
            self.document.page = page_setup_from_dict(page)
            self._current_page = self.document.page
        for key, attr_name in (
            ("header-distance", "header_distance"),
            ("footer-distance", "footer_distance"),
        ):
            value = args.get(key)
            if value is not None:
                setattr(
                    self.document.page,
                    attr_name,
                    length_to_pt(value, getattr(self.document.page, attr_name)),
                )
        text_defaults = args.get("text-defaults")
        if isinstance(text_defaults, dict):
            if not self.document.styles.get("Normal"):
                if isinstance(text_defaults.get("font"), str):
                    self.document.default_font = text_defaults["font"]
                if "size" in text_defaults:
                    self.document.default_size = length_to_pt(text_defaults["size"], self.document.default_size)
            if isinstance(text_defaults.get("hyphenate"), bool):
                self.document.hyphenate = text_defaults["hyphenate"]
            if isinstance(text_defaults.get("lang"), str):
                self.document.default_language = text_defaults["lang"]
            if isinstance(text_defaults.get("region"), str):
                self.document.default_region = text_defaults["region"]
        header = args.get("header")
        footer = args.get("footer")
        if isinstance(header, Content):
            self.document.header = self._parse_blocks(header.text, "header")
        if isinstance(footer, Content):
            self.document.footer = self._parse_blocks(footer.text, "footer")

    def _apply_styles(self, value: Any) -> None:
        if not isinstance(value, dict):
            return
        for name, spec in value.items():
            if not isinstance(name, str) or not isinstance(spec, dict):
                continue
            self.document.styles[name] = style_from_spec(name, spec)
        normal = self.document.styles.get("Normal")
        if normal is not None:
            if normal.font:
                self.document.default_font = normal.font
            if normal.size:
                self.document.default_size = normal.size

    # -- block parsing ---------------------------------------------------

    def _parse_blocks(self, text: str, location: str) -> list[Block]:
        nested = self._parse_depth > 0
        self._parse_depth += 1
        outer_text = self.document.default_font, self.document.default_size, self.inline.strong_weight
        outer_raw_fonts = self.inline.raw_fonts
        outer_leading = self._paragraph_leading
        outer_table_settings = self._table_settings.copy()
        outer_table_par_settings = self._table_par_settings.copy()
        outer_paragraph_spacing = self._paragraph_spacing
        outer_explicit_paragraph_spacing = self._explicit_paragraph_spacing
        outer_heading_block_styles = self._heading_block_styles.copy()
        outer_heading_text_styles = self._heading_text_styles.copy()
        blocks: list[Block] = []
        i = 0
        length = len(text)
        while i < length:
            while i < length and text[i] in " \t\r\n":
                i += 1
            if i >= length:
                break
            line_end = text.find("\n", i)
            if line_end < 0:
                line_end = length
            line = text[i:line_end]
            stripped = line.lstrip()
            indent = len(line) - len(stripped)
            if stripped.startswith("```"):
                fence = stripped[: len(stripped) - len(stripped.lstrip("`"))]
                language = stripped[len(fence) :].strip() or None
                body_start = line_end + 1
                close = text.find(fence, body_start)
                if close < 0:
                    close = length
                blocks.append(
                    CodeBlock(
                        text=text[body_start:close].rstrip("\n"), language=language,
                        fonts=self.inline.raw_fonts,
                    )
                )
                i = close + len(fence)
                continue
            heading = re.match(r"^(=+)\s+(.*)$", stripped)
            if heading:
                level = min(6, len(heading.group(1)))
                paragraph = Paragraph(
                    style=f"Heading {level}",
                    heading_level=level,
                    native_flow=True,
                    runs=self.inline.parse(heading.group(2)),
                    outline_level=level - 1,
                )
                self._apply_native_text_flow(paragraph)
                blocks.append(paragraph)
                i = line_end + 1
                continue
            item = re.match(r"^([-+])\s+(.*)$", stripped)
            if item:
                kind = "bullet" if item.group(1) == "-" else "number"
                level = min(8, indent // 2)
                blocks.append(
                    Paragraph(
                        style="List Bullet" if kind == "bullet" else "List Number",
                        list_kind=kind,
                        native_flow=True,
                        list_level=level,
                        list_style=(
                            "List Bullet" if kind == "bullet" else "List Number"
                        ),
                        list_restart=not blocks or not isinstance(blocks[-1], Paragraph)
                        or blocks[-1].list_kind != kind,
                        runs=self.inline.parse(item.group(2)),
                    )
                )
                i = line_end + 1
                continue
            # Typst state updates affect layout but produce no document text.
            state_update = re.match(r"#[\w-]+\.update\s*\(", stripped)
            if state_update:
                _, end = balanced(text, i + indent + state_update.end() - 1, "(", ")")
                i = end
                continue
            if stripped.startswith("#set "):
                end = self._set_rule(text, i + indent, blocks, location)
                if end is not None:
                    i = end
                    continue
            if stripped.startswith("#show"):
                rule_end = self._native_heading_rule(text, i + indent)
                if rule_end is not None:
                    i = rule_end
                    continue
                strong = re.match(r"#show\s+strong\s*:\s*set\s+text\s*\(", text[i + indent:])
                if strong:
                    inner, _ = balanced(text, i + indent + strong.end() - 1, "(", ")")
                    self.inline.strong_weight = parse_call_arguments(inner)[1].get("weight", "bold")
                raw = re.match(r"#show\s+raw\s*:\s*set\s+text\s*\(", text[i + indent:])
                if raw:
                    inner, _ = balanced(text, i + indent + raw.end() - 1, "(", ")")
                    fonts = parse_call_arguments(inner)[1].get("font")
                    if isinstance(fonts, str):
                        self.inline.raw_fonts = (fonts,)
                    elif isinstance(fonts, list) and all(isinstance(font, str) for font in fonts):
                        self.inline.raw_fonts = tuple(fonts)
                rule = re.match(r"#show\s+table\s*:\s*set\s+par\s*\(", text[i + indent:])
                if rule:
                    inner, _ = balanced(text, i + indent + rule.end() - 1, "(", ")")
                    self._table_par_settings.update(parse_call_arguments(inner)[1])
                i = self._skip_show_rule(text, i + indent)
                continue
            if stripped.startswith("#import") or stripped.startswith("#let "):
                cursor = i + indent
                while cursor < length and text[cursor] != "\n":
                    char = text[cursor]
                    if char in "([{":
                        _, cursor = balanced(text, cursor, char, {"(": ")", "[": "]", "{": "}"}[char])
                    elif char == '"':
                        cursor += 1
                        while cursor < length:
                            if text[cursor] == "\\":
                                cursor += 2
                            elif text[cursor] == '"':
                                cursor += 1
                                break
                            else:
                                cursor += 1
                    else:
                        cursor += 1
                i = cursor + 1
                continue
            if stripped.startswith("#"):
                from .typst_syntax import parse_call_at

                call = parse_call_at(text, i + indent + 1)
                if call is not None:
                    # Keep the local line number in loss diagnostics without
                    # changing the semantic location used by the writer.
                    previous = getattr(self, "_call_location", None)
                    self._call_location = f"{location}:line:{text.count(chr(10), 0, i) + 1}"
                    try:
                        block = self._call_block(call, location)
                    finally:
                        self._call_location = previous
                    if block is not None:
                        if isinstance(block, list):
                            blocks.extend(block)
                        else:
                            blocks.append(block)
                    i = i + indent + 1 + len(call.raw)
                    continue
            start = i
            end = line_end
            cursor = line_end + 1
            while cursor < length:
                next_end = text.find("\n", cursor)
                if next_end < 0:
                    next_end = length
                next_line = text[cursor:next_end]
                next_stripped = next_line.strip()
                if not next_stripped:
                    break
                if (
                    next_stripped.startswith("#")
                    or next_stripped.startswith("```")
                    or re.match(r"^=+\s+", next_stripped)
                    or re.match(r"^[-+]\s+", next_stripped)
                ):
                    break
                end = next_end
                cursor = next_end + 1
            body = text[start:end].strip()
            if body:
                paragraph = Paragraph(style="Normal", runs=self.inline.parse(body), native_flow=True)
                self._apply_native_text_flow(paragraph)
                blocks.append(paragraph)
            i = end + 1
        self._table_settings = outer_table_settings
        self._table_par_settings = outer_table_par_settings
        self._paragraph_spacing = outer_paragraph_spacing
        self._paragraph_leading = outer_leading
        self._parse_depth -= 1
        if nested:
            self.document.default_font, self.document.default_size, self.inline.strong_weight = outer_text
            self.inline.raw_fonts = outer_raw_fonts
        return blocks

    def _native_heading_rule(self, text: str, start: int) -> int | None:
        """Recognize the literal heading show-set rules, not arbitrary show transforms."""
        match = re.match(
            r"#show\s+heading(?:\.where\s*\(\s*level\s*:\s*(\d+)\s*\))?"
            r"\s*:\s*set\s+(block|text)\s*\(",
            text[start:],
        )
        if not match:
            return None
        inner, end = balanced(text, start + match.end() - 1, "(", ")")
        _, args = parse_call_arguments(inner)
        level = int(match[1]) if match[1] is not None else None
        rules = self._heading_block_styles if match[2] == "block" else self._heading_text_styles
        rules[level] = {**rules.get(level, {}), **args}
        return end

    @staticmethod
    def _flow_length(value: UnitValue, font_size: float) -> float:
        return value.value * font_size if value.unit == "em" else value.to_pt()

    def _apply_native_text_flow(self, block: Paragraph) -> None:
        """Use a tight first/last line box for explicitly sized native paragraphs."""
        if self._parse_depth != 1:
            return
        level = block.heading_level
        name = block.style or "Normal"
        spec = self.document.styles.get(name)
        text = {**self._heading_text_styles.get(None, {}), **self._heading_text_styles.get(level, {})}
        spacing = {**self._heading_block_styles.get(None, {}), **self._heading_block_styles.get(level, {})}
        if level is not None:
            # Running style rules apply only to literal native headings. Explicit
            # docx-styles remain authoritative where the author supplied them.
            if spec is None and text:
                size = text.get("size")
                if isinstance(size, UnitValue):
                    text["size"] = UnitValue(self._flow_length(size, self.document.default_size), "pt")
                spec = style_from_spec(name, {"font": self.document.default_font,
                                              "weight": "bold", **text})
                self.document.styles[name] = spec
            if not spacing:
                return
        elif not self._explicit_paragraph_spacing or spec is not None:
            return

        if level is not None and (spec is None or spec.size is None):
            return  # Unspecified native heading typography needs separate resolution.
        if not isinstance(self._paragraph_leading, UnitValue):
            return
        size = spec.size if spec and spec.size else self.document.default_size
        font = spec.font if spec and spec.font else self.document.default_font
        leading = self._flow_length(self._paragraph_leading, size)
        from .text_bounds import cap_height
        cap = cap_height(font, size)
        if cap is None:
            return
        block.line_spacing_pt = cap + leading
        if level is None:
            block.space_before = 0.0
            block.space_after = max(0, self._paragraph_spacing - leading)
        else:
            for key, name, override in (
                ("above", "space_before", spec.word_before),
                ("below", "space_after", spec.word_after),
            ):
                value = spacing.get(key, spacing.get("spacing"))
                if override is None and isinstance(value, UnitValue):
                    setattr(block, name, max(0, self._flow_length(value, size) - leading))

    def _skip_show_rule(self, text: str, start: int) -> int:
        line_end = text.find("\n", start)
        if line_end < 0:
            line_end = len(text)
        openings = [(text.find(char, start, line_end + 1), char, close)
                    for char, close in (("{", "}"), ("[", "]"))]
        openings = [item for item in openings if item[0] >= 0]
        if not openings:
            return line_end + 1
        brace, opening, closing = min(openings)
        try:
            _inner, end = balanced(text, brace, opening, closing)
            return end
        except ValueError:
            return line_end + 1

    def _page_story(self, value: Any, story: str, page: PageSetup) -> list[Block]:
        if not isinstance(value, Content):
            return []
        from .typst_syntax import parse_call_at
        text = value.text.strip()
        marker = f"#docx-{story}("
        if text.startswith(marker):
            parsed = parse_call_at(text, 1)
            if parsed and parsed.body is not None and parsed.positional:
                attr = f"{story}_distance"
                setattr(page, attr, length_to_pt(parsed.positional[0], getattr(page, attr)))
                return self._parse_blocks(parsed.body.text, story)
        return self._parse_blocks(value.text, story)

    def _set_rule(
        self, text: str, start: int, blocks: list[Block], location: str
    ) -> int | None:
        match = re.match(r"#set\s+([A-Za-z-]+)\s*\(", text[start:])
        if not match:
            return None
        name = match.group(1)
        paren = start + match.end() - 1
        try:
            inner, end = balanced(text, paren, "(", ")")
        except ValueError:
            return None
        _positional, named = parse_call_arguments(inner)
        if name == "page":
            page = page_setup_from_dict(named, self._current_page)
            if self._pending_page_number_start is not None:
                page.page_number_start = self._pending_page_number_start
                self._pending_page_number_start = None
            self._current_page = page
            header = named.get("header")
            footer = named.get("footer")
            header_blocks = self._page_story(header, "header", page)
            footer_blocks = self._page_story(footer, "footer", page)
            if not blocks:
                self.document.page = page
                if "header" in named:
                    self.document.header = header_blocks
                if "footer" in named:
                    self.document.footer = footer_blocks
            else:
                if blocks and isinstance(blocks[-1], PageBreak):
                    blocks.pop()
                blocks.append(
                    SectionBreak(
                        page=page,
                        header=header_blocks,
                        footer=footer_blocks,
                        header_linked="header" not in named,
                        footer_linked="footer" not in named,
                    )
                )
        elif name == "par":
            if isinstance(named.get("spacing"), UnitValue):
                self._paragraph_spacing = self._flow_length(named["spacing"], self.document.default_size)
                self._explicit_paragraph_spacing = True
            if "leading" in named:
                self._paragraph_leading = named["leading"]
        elif name == "table":
            self._table_settings.update(named)
        elif name == "text":
            if isinstance(named.get("hyphenate"), bool):
                self.document.hyphenate = named["hyphenate"]
            font = named.get("font")
            if isinstance(font, str):
                self.document.default_font = font
            size = named.get("size")
            if size is not None:
                self.document.default_size = length_to_pt(
                    size, self.document.default_size
                )
        elif name == "document":
            metadata = self.document.metadata
            metadata.title = _string(named.get("title")) or metadata.title
            metadata.author = _string(named.get("author")) or metadata.author
            metadata.keywords = _string(named.get("keywords")) or metadata.keywords
        return end


def parse_typst(source: str | Path) -> Document:
    path = Path(source)
    text = path.read_text(encoding="utf-8")
    return parse_typst_text(path, text)


def parse_typst_text(source: str | Path, text: str) -> Document:
    path = Path(source)
    return TypstParser(path, text).parse()
