from pathlib import Path
import shutil

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from PIL import Image
import pytest
import typst

from docx_typst import docx_to_typst, typst_to_docx

ROOT = Path(__file__).resolve().parents[1]


@pytest.fixture
def exported(tmp_path: Path):
    shutil.copyfile(ROOT / "src/docx_typst/template.typ", tmp_path / "template.typ")
    Image.new("RGB", (40, 20), "red").save(tmp_path / "picture.png")
    source = tmp_path / "original.typ"
    source.write_bytes(b'''#import "template.typ": *

// Preserve native comments, definitions, and structured call sites.

#let caption(body) = text(size: 9pt, style: "italic", body)

#let docx-styles = ("Normal": (font: "Arial", size: 11pt))

#show: docx-document.with(page: (paper: "a4", margin: 65pt))

= Native heading

Original body text.

#v(0.2cm)

#caption[Native caption.]

#docx-image("picture.png", width: 40pt, align: "right")

#docx-table(columns: 1, rows: 1, stroke: 0.5pt + rgb("DCE3DF"), cells: ([Cell],))

''')
    output = tmp_path / "out.docx"
    typst_to_docx(source, output, embed_source=True)
    return source, output


def test_unchanged_export_restores_exact_source_and_dependencies(exported, tmp_path: Path) -> None:
    source, output = exported
    original = source.read_bytes()
    # The source file on disk is not used to reconstruct the exported document.
    source.write_text("A different file now lives here.", encoding="utf-8")
    report = docx_to_typst(output, tmp_path / "restored")
    assert report["source_restoration"] == "exact"
    assert (tmp_path / "restored/main.typ").read_bytes() == original
    assert (tmp_path / "restored/picture.png").read_bytes() == (tmp_path / "picture.png").read_bytes()
    typst.compile(str(tmp_path / "restored/main.typ"))


@pytest.mark.parametrize("edit", ["text", "border", "image", "image-content", "format"])
def test_word_edits_are_not_replaced_by_stale_source(exported, tmp_path: Path, edit: str) -> None:
    source, output = exported
    document = Document(output)
    if edit == "text":
        next(p for p in document.paragraphs if p.text == "Original body text.").text = "Edited in Word."
    elif edit == "border":
        document.tables[0]._tbl.tblPr.find(qn("w:tblBorders")).find(qn("w:top")).set(qn("w:color"), "FF0000")
    elif edit == "image-content":
        from io import BytesIO
        blob = BytesIO()
        Image.new("RGB", (40, 20), "blue").save(blob, format="PNG")
        rel_id = document.inline_shapes[0]._inline.xpath(".//a:blip")[0].get(qn("r:embed"))
        document.part.rels[rel_id].target_part._blob = blob.getvalue()
    elif edit == "image":
        next(p for p in document.paragraphs if p._p.xpath(".//w:drawing")).alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        document.styles["Normal"].font.bold = True
    document.save(output)
    report = docx_to_typst(output, tmp_path / "restored")
    assert report["source_restoration"] == "reconstructed"
    assert any(d["issue"] in {"native_source_changed", "native_source_asset_changed"} for d in report["diagnostics"])
    restored = (tmp_path / "restored/main.typ").read_text(encoding="utf-8")
    assert restored != source.read_text(encoding="utf-8")
    if edit == "text":
        assert "Edited in Word." in restored
        assert "Original body text." not in restored
    typst.compile(str(tmp_path / "restored/main.typ"))


def test_reconstruction_can_be_requested_explicitly(exported, tmp_path: Path) -> None:
    _, output = exported
    report = docx_to_typst(output, tmp_path / "restored", restore_source=False)
    assert report["source_restoration"] == "reconstructed"
    assert "#docx-heading" in (tmp_path / "restored/main.typ").read_text(encoding="utf-8")


@pytest.mark.parametrize("entrypoint", ["docx_typst.cli", "docx_typst.docx_to_typst"])
def test_cli_reconstruct_bypasses_source_snapshot(exported, tmp_path: Path, monkeypatch, entrypoint: str) -> None:
    import importlib
    import json
    _, output = exported
    target = tmp_path / "cli-restored"
    argv = ["converter"] + (["to-typst"] if entrypoint.endswith(".cli") else [])
    argv += [str(output), "--output", str(target), "--reconstruct"]
    monkeypatch.setattr("sys.argv", argv)
    importlib.import_module(entrypoint).main()
    report = json.loads((target / "conversion_report.json").read_text(encoding="utf-8"))
    assert report["source_restoration"] == "reconstructed"


def test_snapshot_collects_assets_relative_to_helper_definitions(tmp_path: Path) -> None:
    from docx_typst.source_preservation import _dependencies
    import base64
    helper = tmp_path / "helpers"
    (helper / "assets").mkdir(parents=True)
    (helper / "template.typ").write_text('#let picture(path) = image(path)', encoding="utf-8")
    (helper / "assets/logo.svg").write_text('<svg xmlns="http://www.w3.org/2000/svg"/>', encoding="utf-8")
    source = '#import "helpers/template.typ": picture\n#picture("assets/logo.svg")'
    files = _dependencies(tmp_path, source)
    assert base64.b64decode(files["helpers/assets/logo.svg"]) == (helper / "assets/logo.svg").read_bytes()

def test_reconstruction_uses_active_helpers_after_packaged_imports(tmp_path: Path):
    old = tmp_path / "docx-template.typ"
    old.write_text(
        """#let docx-para(styles: (:), style: "Normal", line-spacing-rule: auto,
    line-spacing-pt: auto, body) = body
#let legacy-artwork() = [Custom retained helper]
""",
        encoding="utf8",
    )
    source = tmp_path / "legacy.typ"
    source.write_text(
        """#import "docx-template.typ": *
#docx-para(line-spacing-rule: "exact", line-spacing-pt: 18pt)[Test old template]
""",
        encoding="utf8",
    )
    exported = tmp_path / "out.docx"
    typst_to_docx(source, exported, strict=True, embed_source=True)
    exact = tmp_path / "exact"
    assert docx_to_typst(exported, exact, strict=True)["source_restoration"] == "exact"
    assert (exact / "main.typ").read_bytes() == source.read_bytes()
    assert (exact / old.name).read_bytes() == old.read_bytes()

    rebuilt = tmp_path / "rebuilt"
    assert docx_to_typst(exported, rebuilt, strict=True, restore_source=False)["status"] == "completed"
    main = rebuilt / "main.typ"
    text = main.read_text(encoding="utf8")
    assert "word-block-spacing: true" in text
    assert text.index('#import "docx-template.typ": *') < text.index('#import "template.typ": *')
    # Retained helpers are still available to recovered artwork at the call site.
    main.write_text(text + "\n#legacy-artwork()\n", encoding="utf8")
    assert typst.compile(main).startswith(b"%PDF")

def test_reconstruction_keeps_static_word_image_without_old_local_binding(tmp_path: Path) -> None:
    shutil.copyfile(ROOT / "src/docx_typst/template.typ", tmp_path / "template.typ")
    source = tmp_path / "legacy-art.typ"
    source.write_text(
        """#import "template.typ": *
#let local-art = rect(width: 60pt, height: 30pt, fill: red)
#docx-static(width: 60pt, format: "svg")[#local-art]
""",
        encoding="utf8",
    )
    exported = tmp_path / "art.docx"
    typst_to_docx(source, exported, strict=True, embed_source=True)
    exact = tmp_path / "exact-art"
    assert docx_to_typst(exported, exact, strict=True)["source_restoration"] == "exact"
    assert (exact / "main.typ").read_bytes() == source.read_bytes()

    rebuilt = tmp_path / "rebuilt-art"
    docx_to_typst(exported, rebuilt, strict=True, restore_source=False)
    main = rebuilt / "main.typ"
    text = main.read_text(encoding="utf8")
    assert '#docx-image("assets/media/' in text
    assert "#local-art" not in text
    assert typst.compile(main).startswith(b"%PDF")
    result = tmp_path / "art-roundtrip.docx"
    typst_to_docx(main, result, strict=True)
    assert len(Document(result).inline_shapes) == 1


def test_reconstruction_resolves_root_relative_imports_and_warns_on_missing(tmp_path: Path):
    from types import SimpleNamespace
    from docx_typst.source_preservation import _dependencies, reconstruction_imports

    (tmp_path / "modules").mkdir()
    module = tmp_path / "modules" / "art.typ"
    module.write_text("#let available = 1", encoding="utf8")
    imports = '#import "/missing.typ": (\n  lost,\n)\n#import "/modules/art.typ": available'
    assert "modules/art.typ" in _dependencies(tmp_path, imports)
    notices = []
    reader = SimpleNamespace(output=tmp_path, native_sources={"imports": imports},
                             warn=lambda *args, **kw: notices.append((args, kw)))
    assert reconstruction_imports(reader) == '#import "/modules/art.typ": available'
    assert len(notices) == 1 and notices[0][0][0] == "missing_native_import"


def test_literal_parentheses_after_emitted_space_are_not_call_arguments(tmp_path: Path):
    word = Document()
    p = word.add_paragraph()
    p.add_run("Text ")
    p.add_run("(Company, Ltd.)").bold = True
    p.add_run(" (Reference, Inc.)")
    original = tmp_path / "word.docx"
    word.save(original)
    project = tmp_path / "typst"
    docx_to_typst(original, project, strict=True)
    main = project / "main.typ"
    assert typst.compile(main).startswith(b"%PDF")
    roundtrip = tmp_path / "roundtrip.docx"
    typst_to_docx(main, roundtrip, strict=True)
    assert Document(roundtrip).paragraphs[0].text == p.text

def test_reconstructed_page_fields_keep_spaces_and_bookmark_is_locatable(tmp_path: Path):
    import json
    from docx.oxml import OxmlElement

    original = Document()
    footer = original.sections[0].footer.paragraphs[0]
    from docx.shared import Pt, RGBColor

    footer.add_run("Page ")
    for command, following in [("PAGE", " of "), ("NUMPAGES", "")]:
        element = OxmlElement("w:fldSimple")
        element.set(qn("w:instr"), command)
        cached = footer.add_run("1")
        cached.font.size = Pt(9)
        cached.font.color.rgb = RGBColor.from_string("3B62A6")
        element.append(cached._r)
        footer._p.append(element)
        if following:
            footer.add_run(following)
    body = original.add_paragraph("Destination")
    tag = OxmlElement("w:bookmarkStart")
    tag.set(qn("w:id"), "7")
    tag.set(qn("w:name"), "destination")
    body._p.insert(0, tag)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), "7")
    body._p.append(end)
    word = tmp_path / "original.docx"
    original.save(word)
    project = tmp_path / "typst"
    docx_to_typst(word, project, strict=True)
    main = project / "main.typ"
    assert typst.compile(main).startswith(b"%PDF")
    query = project / "anchor-control.typ"
    query.write_text('#import "template.typ": *\n#docx-anchor("destination")\nDestination\n'
                     '#context metadata(locate(<destination>).position().page)', encoding="utf8")
    locations = json.loads(typst.query(query, "metadata", field="value"))
    assert locations[-1] == 1
    out = tmp_path / "roundtrip.docx"
    typst_to_docx(main, out, strict=True)
    p = Document(out).sections[0].footer.paragraphs[0]
    assert "Page " in "".join(p._p.xpath("./w:r/w:t/text()"))
    assert " of " in "".join(p._p.xpath("./w:r/w:t/text()"))
    assert len(p._p.xpath("./w:r[w:instrText]/w:rPr/w:sz[@w:val='18']")) == 2
    assert len(p._p.xpath("./w:r[w:instrText]/w:rPr/w:color[@w:val='3B62A6']")) == 2
