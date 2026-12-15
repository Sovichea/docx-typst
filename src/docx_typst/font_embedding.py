"""Embed editable script fonts so Office does not silently substitute them."""
from pathlib import Path
import os
from uuid import uuid4

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from fontTools.ttLib import TTFont
from lxml import etree


def embed_script_fonts(document, families: set[str]) -> None:
    if not families:
        return
    directories = [Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts",
                   Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts"]
    table = document.part.part_related_by(RT.FONT_TABLE)
    root = parse_xml(table.blob)
    for family in sorted(families):
        compact = family.replace(" ", "").lower()
        candidates = [p for folder in directories if folder.is_dir()
                      for p in folder.glob("*.ttf") if compact in p.stem.replace(" ", "").lower()]
        for path in candidates:
            try:
                with TTFont(path, lazy=True) as font:
                    if font["name"].getDebugName(1) != family:
                        continue
                    if font["name"].getDebugName(2) not in {"Regular", "Normal"}:
                        continue
                    if font["OS/2"].fsType & (0x0002 | 0x0200):
                        continue
                key = uuid4()
                blob = bytearray(path.read_bytes())
                mask = key.bytes[::-1]
                for i in range(32):
                    blob[i] ^= mask[i % 16]
                part = Part(PackURI(f"/word/fonts/{key.hex}.odttf"),
                            "application/vnd.openxmlformats-officedocument.obfuscatedFont",
                            bytes(blob), table.package)
                relationship = table.relate_to(part, RT.FONT)
                node = next((n for n in root if n.get(qn("w:name")) == family), None)
                if node is None:
                    node = OxmlElement("w:font")
                    node.set(qn("w:name"), family)
                    root.append(node)
                for existing in list(node.findall(qn("w:embedRegular"))):
                    node.remove(existing)
                embedded = OxmlElement("w:embedRegular")
                embedded.set(qn("r:id"), relationship)
                embedded.set(qn("w:fontKey"), "{" + str(key).upper() + "}")
                node.append(embedded)
                break
            except (OSError, KeyError, ValueError):
                continue
    table._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _system_font_paths(*, include_collections: bool = False):
    """Yield installed SFNT files; collections are opt-in for callers that read them."""
    home = Path.home()
    roots = [
        Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts",
        Path(os.environ.get("LOCALAPPDATA", str(home / "AppData/Local"))) / "Microsoft/Windows/Fonts",
        home / ".local/share/fonts", home / ".fonts",
        Path("/usr/local/share/fonts"), Path("/usr/share/fonts"),
        home / "Library/Fonts", Path("/Library/Fonts"), Path("/System/Library/Fonts"),
    ]
    extensions = {".ttf", ".otf"}
    if include_collections:
        extensions.update({".ttc", ".otc"})
    for folder in roots:
        if folder.is_dir():
            yield from sorted(p for p in folder.rglob("*") if p.suffix.lower() in extensions)


def embed_document_fonts(document, families: set[str]) -> dict:
    """Package full static TrueType faces that permit editable embedding."""
    from fontTools.ttLib import TTLibError

    wanted = {name.casefold(): name for name in families}
    found = {name: set() for name in wanted}
    blocked = set()
    if not wanted:
        return {"embedded": {}, "not_embedded": []}
    table = document.part.part_related_by(RT.FONT_TABLE)
    root = parse_xml(table.blob)
    for path in _system_font_paths():
        try:
            with TTFont(path, lazy=True) as font:
                names = font["name"]
                aliases = [name.casefold() for n in (1, 16, 4)
                           if (name := names.getDebugName(n))]
                matches = dict.fromkeys(name for name in aliases if name in wanted)
                if not matches:
                    continue
                fs_type = font["OS/2"].fsType
                # Preview/print, restricted and bitmap-only embedding are not
                # appropriate for a DOCX explicitly intended for editing.
                if fs_type & (0x0002 | 0x0004 | 0x0200) or "glyf" not in font or "fvar" in font:
                    blocked.update(matches)
                    continue
                style = font["head"].macStyle & 3
                tag = ("embedRegular", "embedBold", "embedItalic", "embedBoldItalic")[style]
            pending = [name for name in matches if tag not in found[name]]
            if not pending:
                continue
            key = uuid4()
            blob = bytearray(path.read_bytes())
            mask = key.bytes[::-1]
            for i in range(32):
                blob[i] ^= mask[i % 16]
            part = Part(PackURI(f"/word/fonts/{key.hex}.odttf"),
                        "application/vnd.openxmlformats-officedocument.obfuscatedFont",
                        bytes(blob), table.package)
            relationship = table.relate_to(part, RT.FONT)
            for name in pending:
                node = next((n for n in root if (n.get(qn("w:name")) or "").casefold() == name), None)
                if node is None:
                    node = OxmlElement("w:font")
                    node.set(qn("w:name"), wanted[name])
                    root.append(node)
                for existing in list(node.findall(qn("w:" + tag))):
                    node.remove(existing)
                embedded = OxmlElement("w:" + tag)
                embedded.set(qn("r:id"), relationship)
                embedded.set(qn("w:fontKey"), "{" + str(key).upper() + "}")
                # Keep the font-table schema order even if files were discovered
                # in a different order (e.g. bold before italic before regular).
                ordered_tags = ("embedRegular", "embedBold", "embedItalic", "embedBoldItalic")
                later = {qn("w:" + other) for other in ordered_tags[ordered_tags.index(tag) + 1:]}
                following = next((child for child in node if child.tag in later), None)
                if following is None:
                    node.append(embedded)
                else:
                    following.addprevious(embedded)
                found[name].add(tag)
        except (OSError, KeyError, ValueError, TTLibError):
            continue
    table._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    if any(found.values()):
        settings = document.settings.element
        for existing in list(settings.findall(qn("w:embedTrueTypeFonts"))):
            settings.remove(existing)
        settings.insert_element_before(OxmlElement("w:embedTrueTypeFonts"),
                                       "w:embedSystemFonts", "w:saveSubsetFonts", "w:saveFormsData",
                                       "w:defaultTabStop")
    return {
        "embedded": {wanted[name]: sorted(tags) for name, tags in sorted(found.items()) if tags},
        "not_embedded": [{"font": wanted[name], "reason": "restricted or unsupported font" if name in blocked
                          else "not found"} for name, tags in sorted(found.items()) if not tags],
    }
