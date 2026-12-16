"""Recognize self-contained Word TOC and caption-list fields across paragraphs."""

from __future__ import annotations

from copy import deepcopy
import re
from typing import Any, Iterator

from docx.oxml.ns import qn

from .ooxml import attr, local_name


_TOKEN = re.compile(r'"([^"]*)"|(\S+)')


def _field_kind(instruction: str):
    tokens = [m[1] if m[1] is not None else m[2] for m in _TOKEN.finditer(instruction)]
    if not tokens or tokens.pop(0).upper() != "TOC":
        return None
    kind, depth = "contents", 3
    while tokens:
        token = tokens.pop(0).lower()
        if token in {"\\o", "\\c"}:
            value = tokens.pop(0) if tokens and not tokens[0].startswith("\\") else ""
            if token == "\\o" and re.fullmatch(r"1-[1-9]", value):
                depth = int(value[-1])
            elif token == "\\c" and value.lower() in {"figure", "table"}:
                kind = {"figure": "figures", "table": "tables"}[value.lower()]
            else:
                return None
        elif token not in {"\\h", "\\z", "\\u"}:
            # These can change which entries are shown; preserve the cache.
            return None
    return kind, depth


def _event_at(node: Any):
    for child in node.iter():
        if any(parent.tag == qn('w:pPr') for parent in child.iterancestors() if parent is not node):
            continue
        if child.tag == qn("w:fldChar"):
            yield attr(child, "w:fldCharType"), ""
        elif child.tag == qn("w:instrText"):
            yield "instruction", child.text or ""
        elif child.tag == qn("w:t") and child.text and child.text.strip():
            yield "text", child.text
        elif child.tag in {qn("w:drawing"), qn("w:tab"), qn("w:br")}:
            yield "visible", ""


def generated_list_nodes(reader, container: Any) -> Iterator[Any]:
    """Yield paragraphs/tables or tuples identifying recognized full fields."""
    nodes = list(container)
    i = 0
    while i < len(nodes):
        node = nodes[i]
        if local_name(node) != "p":
            yield node
            i += 1
            continue
        simple = [child for child in node if local_name(child) != "pPr"]
        if len(simple) == 1 and simple[0].tag == qn("w:fldSimple"):
            command = attr(simple[0], "w:instr") or ""
            match = _field_kind(command)
            if match:
                _register_entry_styles(reader, match, [node])
                yield match
                i += 1
                continue

        events = list(_event_at(node))
        if not events or events[0][0] != "begin":
            yield node
            i += 1
            continue
        level = 0
        command = []
        collecting = True
        end = None
        suffix = None
        looks_like_toc = False
        for j in range(i, len(nodes)):
            if local_name(nodes[j]) != "p":
                break
            for index, (event, value) in enumerate(_event_at(nodes[j])):
                if event == "begin":
                    level += 1
                if level == 1 and collecting and event == "instruction":
                    command.append(value)
                    looks_like_toc = bool(re.match(r"\s*TOC\b", "".join(command), re.I))
                elif level == 1 and event == "separate":
                    collecting = False
                if event == "end":
                    level -= 1
                    if level == 0:
                        tail = list(_event_at(nodes[j]))[index + 1:]
                        if not tail and first_section(nodes[j]) is None:
                            end = j
                        elif tail:
                            suffix = _suffix_after_field(nodes[j], index)
                            if suffix is not None:
                                end = j
                        break
            if level == 0 or (command and not looks_like_toc and not "".join(command).strip() in ("T", "TO")):
                break
        match = _field_kind("".join(command)) if end is not None else None
        if match:
            _register_entry_styles(reader, match, nodes[i:end + 1])
            yield match
            if suffix is not None:
                yield suffix
            i = end + 1
        else:
            if looks_like_toc:
                reader.warn("generated_list_field", "approximated", "body", source_type="TOC",
                            fallback="cached entries", reason="unsupported switches or field boundaries")
            yield node
            i += 1


def first_section(paragraph: Any):
    return paragraph.find("./" + qn("w:pPr") + "/" + qn("w:sectPr"))


def _suffix_after_field(paragraph: Any, index: int):
    # Word may close a block field at the start of the following body
    # paragraph. Keep the remaining runs and paragraph formatting intact.
    for n, run in enumerate(paragraph):
        if run.tag != qn("w:r"):
            continue
        present = list(_event_at(run))
        if index < len(present):
            if index != len(present) - 1 or present[index][0] != "end":
                return None
            result = deepcopy(paragraph)
            for child in list(result)[:n + 1]:
                if child.tag != qn("w:pPr"):
                    result.remove(child)
            return result
        index -= len(present)
    return None


def _register_entry_styles(reader: Any, match, paragraphs):
    kind, _ = match
    wanted = ({f"TOC {level}" for level in range(1, 10)} if kind == "contents"
              else {"Table of Figures"})
    # Empty and stale caches are normal. The style definitions, not cached
    # entries, are authoritative for regenerating a list.
    for style_id in reader.styles.by_id:
        if reader.styles.style_name(style_id) in wanted:
            reader.used_style_ids.add(style_id)
    for paragraph in paragraphs:
        style_id = reader.styles.paragraph_style_id(paragraph)
        if reader.styles.style_name(style_id) not in wanted:
            continue
        actual = reader.styles.paragraph_properties(paragraph)
        inherited = reader.styles.style_paragraph_properties(style_id)
        if actual != inherited:
            reader.warn("generated_list_entry_format", "approximated", kind,
                        source_type="generated list entry",
                        fallback="named Word entry style",
                        reason="direct paragraph overrides on cached entries are not retained")
