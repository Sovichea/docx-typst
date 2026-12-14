"""Read-only check of explicitly declared DOCX fonts against a Word-exported PDF."""
import argparse
from collections import Counter, defaultdict
import json
from pathlib import Path
import re
import unicodedata
from zipfile import ZipFile

from lxml import etree


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def characters(value):
    # Retain whitespace boundaries in the alignment key (see pack). NFC is
    # safe within a run. Do not reorder Khmer glyphs to force a match.
    return unicodedata.normalize("NFC", value)


def pack(parts):
    tokens, fonts = [], []
    for value, family in parts:
        for char in characters(value):
            if char.isspace():
                if tokens and tokens[-1] != " ":
                    tokens.append(" ")
                    fonts.append(None)
            else:
                tokens.append(char)
                fonts.append(family)
    if tokens and tokens[-1] == " ":
        tokens.pop()
        fonts.pop()
    return "".join(tokens), fonts


def source_lines(path):
    with ZipFile(path) as docx:
        parser = etree.XMLParser(resolve_entities=False, no_network=True)
        root = etree.fromstring(docx.read("word/document.xml"), parser)
    for paragraph in root.findall(f"{W}body//{W}p"):
        parts = []
        known = {W + tag for tag in ("pPr", "r", "bookmarkStart", "bookmarkEnd")}
        if any(child.tag not in known for child in paragraph):
            continue
        for run in paragraph.findall(W + "r"):
            attr = run.find(f"{W}rPr/{W}rFonts")
            for item in run:
                if item.tag == W + "br" or item.tag == W + "cr":
                    if parts:
                        yield pack(parts)
                    parts = []
                if item.tag in (W + "t", W + "tab"):
                    for char in item.text or " ":
                        code = ord(char)
                        slot = ("cs" if 0x1780 <= code <= 0x17FF else
                                "ascii" if code < 128 else
                                "hAnsi" if "LATIN" in unicodedata.name(char, "") else None)
                        family = None
                        if attr is not None and slot is not None:
                            theme = "cstheme" if slot == "cs" else slot + "Theme"
                            if attr.get(W + theme) is None:
                                family = attr.get(W + slot)
                        parts.append((char, family))
        if parts:
            yield pack(parts)


def pdf_lines(path):
    try:
        import pymupdf
    except ImportError as exc:
        raise SystemExit("The optional audit requires PyMuPDF (pip install pymupdf).") from exc
    with pymupdf.open(path) as pdf:
        for page in pdf:
            for block in page.get_text("dict", flags=pymupdf.TEXTFLAGS_DICT & ~pymupdf.TEXT_PRESERVE_IMAGES)["blocks"]:
                for line in block.get("lines", []):
                    yield pack(
                        (span["text"], re.sub(r"^[A-Z]{6}\+", "", span["font"]))
                        for span in line["spans"]
                    )


def normalized_family(name):
    return re.sub(r"[\s_-]+", "", name.casefold())


def compare(source, rendered):
    # Ambiguous duplicated lines, missing text, changed line breaks and font
    # conflicts all withhold a suggestion rather than relying on page order.
    counts = Counter(key for key, _ in source)
    pdf = defaultdict(list)
    for key, fonts in rendered:
        pdf[key].append(fonts)
    totals, matched = Counter(), Counter()
    observed = defaultdict(Counter)
    for key, names in source:
        families = {name for char, name in zip(key, names) if name and char.isalpha()}
        for family in families:
            totals[family] += 1
            if counts[key] != 1 or len(pdf[key]) != 1:
                continue
            actual = {pdf[key][0][i] for i, name in enumerate(names)
                      if name == family and key[i].isalpha()}
            if None in actual or "" in actual or not actual:
                continue
            matched[family] += 1
            for font in actual:
                observed[family][font] += 1
    results = []
    for family in sorted(totals):
        candidates = observed[family]
        suggestion = None
        if not matched[family]:
            status = "unmatched or ambiguous"
        elif len(candidates) > 1:
            status = "mixed rendered fonts"
        elif matched[family] != totals[family] or matched[family] < 2:
            status = "insufficient corroboration"
        else:
            font = next(iter(candidates))
            if normalized_family(font) == normalized_family(family):
                status = "matches declaration"
            else:
                status = "review suggested"
                suggestion = f"{family}={font}"
        results.append(dict(declared=family, eligible_lines=totals[family],
                            matched_lines=matched[family], observed=dict(sorted(candidates.items())),
                            status=status, render_font_candidate=suggestion))
    return results


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("docx", type=Path)
    parser.add_argument("word_pdf", type=Path, help="PDF exported from that same DOCX by Word")
    args = parser.parse_args()
    rows = compare(list(source_lines(args.docx)), list(pdf_lines(args.word_pdf)))
    print(json.dumps({"scope": "explicit Latin/Khmer declarations; unique intact body/table lines",
                      "fonts": rows}, indent=2, ensure_ascii=True))


if __name__ == "__main__":
    main()
