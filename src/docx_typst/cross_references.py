"""A bounded mapping for Word's native bookmark cross-reference fields."""
import re

BOOKMARK = r"(?:[A-Za-z][A-Za-z0-9_]{0,39}|_Ref[0-9]{1,36})"
_WORD_REF = re.compile(
    rf'\s*(REF|PAGEREF)\s+(?:"({BOOKMARK})"|({BOOKMARK}))'
    r'((?:\s+\\h|\s+\\\*\s+(?:MERGEFORMAT|CHARFORMAT))*)\s*',
    re.IGNORECASE,
)

def parse_reference(instruction: str) -> tuple[str, str, bool] | None:
    match = _WORD_REF.fullmatch(instruction)
    if not match:
        return None
    command, quoted, bare, switches = match.groups()
    return ("page" if command.upper() == "PAGEREF" else "text",
            quoted or bare, bool(re.search(r'\\h\b', switches, re.IGNORECASE)))

def make_reference(kind: str, target: str, hyperlink: bool) -> str | None:
    if kind not in {"text", "page"} or not re.fullmatch(BOOKMARK, target):
        return None
    return f'{"PAGEREF" if kind == "page" else "REF"} {target}' + (r" \h" if hyperlink else "")


def whole_paragraph_bookmark(root, name: str) -> bool | None:
    """Whether a known Word bookmark covers one whole visible paragraph."""
    from docx.oxml.ns import qn

    start = next((node for node in root.iter(qn("w:bookmarkStart"))
                  if node.get(qn("w:name")) == name), None)
    if start is None:
        return None
    para = next(start.iterancestors(qn("w:p")), None)
    if para is None:
        return False
    nodes = list(para.iter())
    bookmark_id = start.get(qn("w:id"))
    end = next((node for node in nodes if node.tag == qn("w:bookmarkEnd")
                and node.get(qn("w:id")) == bookmark_id), None)
    if end is None:
        return False
    visible = {qn("w:" + token) for token in ("t", "tab", "br", "drawing", "pict", "sym")}
    first, last = nodes.index(start), nodes.index(end)
    return first < last and not any(
        node.tag in visible for node in nodes[:first] + nodes[last + 1:]
    )
