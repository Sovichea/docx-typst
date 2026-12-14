"""Recover permitted embedded OpenType faces as opt-in, project-local assets."""

from __future__ import annotations

import hashlib
from io import BytesIO
from pathlib import Path
import re
from typing import Any
from uuid import UUID

from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from fontTools.ttLib import TTFont
from lxml import etree


_EMBEDS = {
    qn("w:embedRegular"): "regular",
    qn("w:embedBold"): "bold",
    qn("w:embedItalic"): "italic",
    qn("w:embedBoldItalic"): "bold-italic",
}
_OBFUSCATED = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
_FONT_TYPES = {
    _OBFUSCATED, "application/x-fontdata", "application/x-font-ttf",
    "application/x-font-opentype", "application/vnd.ms-opentype", "font/ttf", "font/otf",
}
_MAX_FONT_BYTES = 32 * 1024 * 1024
_MAX_PROJECT_FONT_BYTES = 128 * 1024 * 1024


def _read_font(blob: bytes) -> tuple[str, str, int, str]:
    signature = blob[:4]
    if signature not in {b"\x00\x01\x00\x00", b"OTTO", b"true"}:
        raise ValueError("not a standalone OpenType or TrueType face")
    with TTFont(BytesIO(blob), lazy=True) as font:
        names = font["name"]
        family = names.getDebugName(16) or names.getDebugName(1)
        postscript = names.getDebugName(6) or ""
        if not family:
            raise ValueError("font family name missing")
        if re.match(r"^[A-Z]{6}\+", postscript) or re.match(r"^[A-Z]{6}\+", family):
            raise ValueError("font name marks a subset")
        if not ({"glyf", "CFF ", "CFF2"} & set(font.keys())):
            raise ValueError("no scalable font outlines")
        flags = int(font["OS/2"].fsType)
        # Permit installable/editable faces only. A no-subsetting bit is
        # compatible with writing the entire original (not marked subset) file.
        if flags & ~0x0108:
            return family, postscript, flags, ""
        return family, postscript, flags, "otf" if signature == b"OTTO" else "ttf"


def _write_font(output: Path, digest: str, extension: str, blob: bytes) -> str:
    directory = output / "assets" / "fonts"
    if not directory.resolve().is_relative_to(output.resolve()):
        raise OSError("font asset directory resolves outside the project")
    directory.mkdir(parents=True, exist_ok=True)
    path = directory / f"{digest}.{extension}"
    try:
        with path.open("xb") as file:
            file.write(blob)
    except FileExistsError:
        if path.is_symlink() or not path.is_file() or path.stat().st_size != len(blob):
            raise OSError("font asset name collision")
        if path.read_bytes() != blob:
            raise OSError("font asset name collision")
    return path.relative_to(output).as_posix()


def extract_embedded_fonts(document: Any, output: Path) -> list[dict[str, Any]]:
    """Read internal font-table relationships only; never install system fonts."""
    try:
        table = document.part.part_related_by(RT.FONT_TABLE)
    except KeyError:
        return []
    except ValueError:
        return [{"outcome": "skipped", "reason": "ambiguous font tables"}]
    try:
        tree = etree.fromstring(
            table.blob, parser=etree.XMLParser(resolve_entities=False, no_network=True)
        )
    except etree.XMLSyntaxError:
        return [{"outcome": "skipped", "reason": "invalid font table XML"}]

    records: list[dict[str, Any]] = []
    unique_assets: set[str] = set()
    total_bytes = 0
    for node in tree.findall(qn("w:font")):
        for embed in node:
            if embed.tag not in _EMBEDS:
                continue
            record: dict[str, Any] = {
                "family": node.get(qn("w:name"), ""),
                "style": _EMBEDS[embed.tag],
                "outcome": "skipped",
            }
            records.append(record)
            subset = embed.get(qn("w:subsetted"), "false").strip().lower()
            if subset not in {"false", "0", "off"}:
                record["reason"] = "subsetted font or unknown subset status"
                continue
            rel = table.rels.get(embed.get(qn("r:id")))
            if rel is None or rel.is_external or rel.reltype != RT.FONT:
                record["reason"] = "missing or non-internal font relationship"
                continue
            part = rel.target_part
            record["source_part"] = str(part.partname)
            if part.content_type not in _FONT_TYPES:
                record["reason"] = "unexpected font content type"
                continue
            blob = part.blob
            if not 32 <= len(blob) <= _MAX_FONT_BYTES:
                record["reason"] = "font payload outside the accepted size range"
                continue
            try:
                if part.content_type == _OBFUSCATED or embed.get(qn("w:fontKey")):
                    key = UUID(embed.get(qn("w:fontKey"), "")).bytes[::-1]
                    blob = bytes(byte ^ key[index % 16] for index, byte in enumerate(blob[:32])) + blob[32:]
                family, postscript, flags, extension = _read_font(blob)
                record.update(font_family=family, postscript_name=postscript, fs_type=flags)
            except Exception:
                # fontTools can raise multiple parser/decompression exceptions
                # from malformed optional ZIP parts; no file is written on error.
                record["reason"] = "malformed, unsupported, or subset-named font payload"
                continue
            if not extension:
                record["reason"] = "font embedding flags do not permit editable reuse"
                continue
            digest = hashlib.sha256(blob).hexdigest()
            if digest not in unique_assets and total_bytes + len(blob) > _MAX_PROJECT_FONT_BYTES:
                record["reason"] = "project font extraction size limit reached"
                continue
            try:
                record["output_path"] = _write_font(output, digest, extension, blob)
            except OSError:
                record["reason"] = "unable to write project-local font asset safely"
                continue
            if digest not in unique_assets:
                total_bytes += len(blob)
                unique_assets.add(digest)
            record.update(outcome="extracted", sha256=digest, bytes=len(blob))
    return records
