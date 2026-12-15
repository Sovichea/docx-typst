"""Delivery DOCX files do not carry an invisible Typst recovery project."""

from pathlib import Path
from zipfile import ZipFile

import pytest
from PIL import Image

from docx_typst import docx_to_typst, typst_to_docx


def test_default_export_omits_snapshot_and_retains_visible_media(tmp_path: Path) -> None:
    source = tmp_path / "main.typ"
    source.write_text(
        '// Internal comment\n// #image("draft.png")\n'
        '= Delivery heading\n\nVisible words.\n\n#image("visible.png", width: 40pt)',
        encoding="utf-8",
    )
    Image.new("RGB", (30, 20), "red").save(tmp_path / "visible.png")
    Image.new("RGB", (30, 20), "blue").save(tmp_path / "draft.png")
    deliver = tmp_path / "deliver.docx"
    archive = tmp_path / "archive.docx"
    assert not typst_to_docx(source, deliver, strict=True)["source_embedded"]
    assert typst_to_docx(source, archive, strict=True, embed_source=True)["source_embedded"]
    with ZipFile(deliver) as clean, ZipFile(archive) as private:
        assert not any(n.startswith("docxTypst/") for n in clean.namelist())
        assert "docxTypst/source.json" in private.namelist()
        assert b"docxTypst/" not in clean.read("word/_rels/document.xml.rels")
        assert clean.read("word/document.xml") == private.read("word/document.xml")
        media = [n for n in clean.namelist() if n.startswith("word/media/")]
        assert len(media) == 1
        assert clean.read(media[0]) == (tmp_path / "visible.png").read_bytes()
    restored = tmp_path / "restored"
    assert docx_to_typst(deliver, restored)["source_restoration"] == "reconstructed"
    assert "Visible words." in (restored / "main.typ").read_text(encoding="utf-8")


def test_reference_cannot_carry_its_private_snapshot_into_delivery(tmp_path: Path) -> None:
    source = tmp_path / "main.typ"
    source.write_text("Reference text.", encoding="utf-8")
    ref = tmp_path / "reference.docx"
    typst_to_docx(source, ref, embed_source=True)
    source.write_text("New content.", encoding="utf-8")
    target = tmp_path / "result.docx"
    typst_to_docx(source, target, reference=ref, strict=True)
    with ZipFile(target) as package:
        assert not any(n.startswith("docxTypst/") for n in package.namelist())
        assert b"docxTypst/" not in package.read("[Content_Types].xml")
        assert b"New content." in package.read("word/document.xml")


@pytest.mark.parametrize("combined", [False, True])
@pytest.mark.parametrize("embed_source", [False, True])
def test_both_cli_entrypoints_require_opt_in(tmp_path: Path, monkeypatch, combined, embed_source) -> None:
    from docx_typst import cli

    source = tmp_path / "main.typ"
    source.write_text("Visible text.", encoding="utf-8")
    target = tmp_path / "result.docx"
    args = ["docx-typst"] + (["to-docx"] if combined else [])
    args += [str(source), "--output", str(target), "--strict"]
    if embed_source:
        args.append("--embed-source")
    monkeypatch.setattr("sys.argv", args)
    (cli.main if combined else cli.typst_to_docx)()
    with ZipFile(target) as package:
        assert ("docxTypst/source.json" in package.namelist()) is embed_source
