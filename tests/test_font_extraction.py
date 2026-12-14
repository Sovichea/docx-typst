"""Embedded DOCX font recovery exercises actual OPC and fontTools parsing."""

from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
from uuid import UUID

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import qn
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
from lxml import etree

from docx_typst.docx_to_typst import convert


def make_font(family, fs_type, *, subfamily="Regular", ps_prefix=""):
    builder = FontBuilder(1000, isTTF=True)
    builder.setupGlyphOrder([".notdef", "A"])
    builder.setupCharacterMap({65: "A"})
    glyph = TTGlyphPen(None)
    glyph.moveTo((20, 0))
    glyph.lineTo((250, 650))
    glyph.lineTo((550, 0))
    glyph.closePath()
    builder.setupGlyf({".notdef": TTGlyphPen(None).glyph(), "A": glyph.glyph()})
    builder.setupHorizontalMetrics({".notdef": (500, 0), "A": (600, 20)})
    builder.setupHorizontalHeader(ascent=800, descent=-200)
    builder.setupNameTable({
        "familyName": family,
        "styleName": subfamily,
        "psName": ps_prefix + family.replace(" ", "") + "-" + subfamily,
    })
    builder.setupOS2(sTypoAscender=800, sTypoDescender=-200,
                     usWinAscent=800, usWinDescent=200, fsType=fs_type)
    builder.setupPost()
    buf = BytesIO()
    builder.save(buf)
    return buf.getvalue()


def fixture_file(target):
    doc = Document()
    doc.add_paragraph("Sample quote")
    t = doc.part.part_related_by(RT.FONT_TABLE)
    root = parse_xml(t.blob)
    key = UUID("12345678-90ab-cdef-0123-456789abcdef")

    def add(family, blob, *, slot="Regular", subset=None, raw=False, external=False):
        n = next((x for x in root if x.get(qn("w:name")) == family), None)
        if n is None:
            n = OxmlElement("w:font")
            n.set(qn("w:name"), family)
            root.append(n)
        e = OxmlElement("w:embed" + slot)
        if subset is not None:
            e.set(qn("w:subsetted"), subset)
        if external:
            rel = t.relate_to("https://example.invalid/font.ttf", RT.FONT, is_external=True)
        else:
            suffix = ".ttf" if raw else ".odttf"
            content_type = "font/ttf" if raw else "application/vnd.openxmlformats-officedocument.obfuscatedFont"
            if not raw:
                mask = key.bytes[::-1]
                blob = bytes(b ^ mask[i % 16] for i, b in enumerate(blob[:32])) + blob[32:]
                e.set(qn("w:fontKey"), "{" + str(key).upper() + "}")
            part = Part(PackURI(f"/word/fonts/{len(t.rels)+1}{suffix}"), content_type, blob, t.package)
            rel = t.relate_to(part, RT.FONT)
        e.set(qn("r:id"), rel)
        n.append(e)

    regular = make_font("Fixture Text", 0)
    bold = make_font("Fixture Text", 0x0108, subfamily="Bold")
    add("Fixture Text", regular)
    add("Fixture Text", bold, slot="Bold", raw=True)
    add("Fixture Restricted", make_font("Fixture Restricted", 0x0002))
    add("Fixture Preview", make_font("Fixture Preview", 0x0004))
    add("Fixture Bitmap", make_font("Fixture Bitmap", 0x0200))
    add("Fixture Subset", make_font("Fixture Subset", 0x0008), subset="1")
    add("Fixture Subset Name", make_font("Fixture Subset Name", 0x0008, ps_prefix="ABCDEF+"))
    add("Fixture Invalid", b"not a font".ljust(40, b" "))
    add("Fixture External", b"", external=True)
    t._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    doc.save(target)
    return regular, bold


def test_extract_is_opt_in_and_protects_license_and_scope(tmp_path):
    origin = tmp_path / "source.docx"
    regular, bold = fixture_file(origin)
    default = tmp_path / "default"
    assert "embedded_fonts" not in convert(origin, default)
    assert not (default / "assets" / "fonts").exists()
    out = tmp_path / "converted"
    result = convert(origin, out, extract_fonts=True)
    assert result["counts"]["fonts_extracted"] == 2
    assert result["counts"]["fonts_skipped"] == 7
    assert result["status"] == "completed_with_warnings"
    assets = {item["style"]: item for item in result["embedded_fonts"] if item["outcome"] == "extracted"}
    assert (out / assets["regular"]["output_path"]).read_bytes() == regular
    assert (out / assets["bold"]["output_path"]).read_bytes() == bold
    assert all((out / item["output_path"]).parent == out / "assets" / "fonts" for item in assets.values())
    assert len(list((out / "assets" / "fonts").iterdir())) == 2
    assert json.loads((out / "asset_manifest.json").read_text(encoding="utf-8"))["embedded_fonts"] == result["embedded_fonts"]
    by_family = {item["family"]: item["reason"] for item in result["embedded_fonts"] if item["outcome"] == "skipped"}
    for name in ("Restricted", "Preview", "Bitmap"):
        assert "embedding flags" in by_family[f"Fixture {name}"]
    assert "subsetted font" in by_family["Fixture Subset"]
    assert "subset-named" in by_family["Fixture Subset Name"]
    assert "non-internal" in by_family["Fixture External"]
    assert b"Sample quote" in (out / "main.typ").read_bytes()
    assert convert(origin, out, extract_fonts=True)["embedded_fonts"] == result["embedded_fonts"]


def test_extract_fonts_through_both_cli_entrypoints(tmp_path):
    source = tmp_path / "test.docx"
    fixture_file(source)
    for module, command in [
        ("docx_typst.cli", ["to-typst"]), ("docx_typst", []),
    ]:
        dest = tmp_path / module
        subprocess.run([sys.executable, "-m", module, *command, str(source),
                        "--extract-fonts", "--output", str(dest)],
                       check=True, capture_output=True)
        assert len(list((dest / "assets" / "fonts").glob("*.ttf"))) == 2
