#!/usr/bin/env python3
"""Convert a supported Word document to an editable Typst project."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from collections import Counter
import shutil
from typing import Any

from . import __version__
from .docx_media import MediaMixin
from .docx_paragraphs import ParagraphMixin
from .docx_reader import BaseDocxReader
from .docx_tables import TableMixin
from .font_extraction import extract_embedded_fonts
from .model import ImageBlock, Paragraph, SectionBreak, TableBlock
from .typst_render import render_document


class DocxReader(ParagraphMixin, MediaMixin, TableMixin, BaseDocxReader):
    """Forward reader composed of paragraph, media, and table mixins."""


def render_font_pair(value: str) -> tuple[str, str]:
    word, equals, visual = value.partition("=")
    if not equals or not word.strip() or not visual.strip():
        raise argparse.ArgumentTypeError("use a font mapping of the form WORD_FAMILY=TYPST_FAMILY")
    return word.strip(), visual.strip()


def _apply_render_fonts(document, mapping: dict[str, str], space_mapping: dict[str, str]):
    by_name = {name.casefold(): (name, face) for name, face in mapping.items()}
    space_by_name = {name.casefold(): (name, face) for name, face in space_mapping.items()}
    counts: Counter[str] = Counter()
    spaces: Counter[str] = Counter()

    def replacement(name: str | None) -> str | None:
        if name is not None and name.casefold() in by_name:
            original, face = by_name[name.casefold()]
            counts[original] += 1
            return face
        return None

    def walk(blocks) -> None:
        for block in blocks:
            if isinstance(block, Paragraph):
                spec = document.styles.get(block.style or "Normal")
                if spec is not None and spec.typst_font is not None:
                    block.word_line_metrics = None
                default_font = (spec.font if spec is not None else None) or document.default_font
                mapped = [
                    space_by_name.get((run.font or default_font or "").casefold())
                    if run.kind == "text" and " " in run.text else None
                    for run in block.runs
                ] if space_by_name else [None] * len(block.runs)
                measure_spaces = any(mapped)
                for run, entry in zip(block.runs, mapped):
                    run.typst_font = replacement(run.font)
                    if measure_spaces and run.kind == "text":
                        run.typst_space_font = entry[1] if entry else ""
                        if entry:
                            spaces[entry[0]] += run.text.count(" ")
                    if run.footnote:
                        walk(run.footnote.blocks)
            elif isinstance(block, TableBlock):
                for row in block.rows:
                    for cell in row:
                        walk(cell.blocks)
            elif isinstance(block, ImageBlock):
                walk(block.caption)
            elif isinstance(block, SectionBreak):
                walk(block.header)
                walk(block.footer)

    for spec in document.styles.values():
        spec.typst_font = replacement(spec.font)
    for blocks in (document.blocks, document.header, document.footer):
        walk(blocks)
    return counts, spaces


def convert(
    source: str | Path,
    output: str | Path,
    *,
    template: str | Path | None = None,
    extract_media: bool = True,
    keep_empty: bool = True,
    strict: bool = False,
    restore_source: bool = True,
    extract_fonts: bool = False,
    render_fonts: dict[str, str] | None = None,
    render_space_fonts: dict[str, str] | None = None,
) -> dict[str, Any]:
    if (render_fonts or render_space_fonts) and template is not None:
        raise ValueError("render font substitutions require the bundled Typst template")
    source_path = Path(source)
    output_path = Path(output)
    output_path.mkdir(parents=True, exist_ok=True)
    (output_path / "assets" / "media").mkdir(parents=True, exist_ok=True)
    reader = DocxReader(
        source_path,
        output_path,
        extract_media=extract_media,
        keep_empty=keep_empty,
    )
    reader.word_table_preview = template is None
    document = reader.read()
    from .roundtrip_source import restored_entry
    original = (restored_entry(reader, document)
                if restore_source and extract_media and keep_empty and template is None
                and not (render_fonts or render_space_fonts) else None)
    render_counts, space_counts = (_apply_render_fonts(document, render_fonts or {}, render_space_fonts or {})
                                   if render_fonts or render_space_fonts else ({}, {}))
    font_views = [{"word": name, "typst": face, "occurrences": render_counts.get(name, 0)}
                  for name, face in (render_fonts or {}).items()]
    space_views = [{"word": name, "typst": face, "spaces": space_counts.get(name, 0)}
                   for name, face in (render_space_fonts or {}).items()]
    if template is None and original is None:
        from .text_bounds import set_word_preview_geometry

        set_word_preview_geometry(document)
    if original is not None:
        (output_path / "main.typ").write_bytes(original)
    else:
        main_text = render_document(document, explicit_defaults=template is None)
        from .source_preservation import reconstruction_imports

        imports = reconstruction_imports(reader)
        if imports:
            # Captured imports supply custom artwork and helpers, but older
            # wildcard imports must not override the reconstructed entrypoint's
            # current docx-* call signatures.
            active = '#import "template.typ": *'
            main_text = main_text.replace(active, imports.rstrip() + "\n" + active, 1)
        (output_path / "main.typ").write_text(main_text, encoding="utf-8")

    template_source = (
        Path(template) if template else Path(__file__).with_name("template.typ")
    )
    template_target = output_path / "template.typ"
    if original is None:
        shutil.copyfile(template_source, template_target)

    fonts = extract_embedded_fonts(reader.docx, output_path) if extract_fonts else []
    if extract_fonts:
        reader.counts["fonts_extracted"] = sum(font["outcome"] == "extracted" for font in fonts)
        reader.counts["fonts_skipped"] = sum(font["outcome"] == "skipped" for font in fonts)

    manifest = {
        "source_restoration": "exact" if original is not None else "reconstructed",
        "source_file": source_path.name,
        "generator": f"docx-typst {__version__}",
        "default_font": document.default_font,
        "default_size_pt": document.default_size,
        "default_language": document.default_language,
        "default_region": document.default_region,
        "automatic_hyphenation": document.hyphenate,
        "page": document.page.as_dict(),
        "sections": document.section_count,
        "assets": [
            {
                "original_name": asset.original_name,
                "output_path": asset.output_path,
                "derived_path": asset.derived_path,
                "sha256": asset.sha256,
                "bytes": asset.byte_count,
                "content_type": asset.content_type,
                "source_part": asset.source_part,
                "emitted": asset.emitted,
                "warning": asset.warning,
            }
            for asset in document.assets
        ],
        "styles": {
            name: spec.spec() for name, spec in sorted(document.styles.items())
        },
    }
    if extract_fonts:
        manifest["embedded_fonts"] = fonts
    if font_views:
        manifest["render_font_substitutions"] = font_views
    if space_views:
        manifest["render_space_font_substitutions"] = space_views
    (output_path / "asset_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    status = "completed"
    if any(
        item.outcome in {"approximated", "unsupported", "skipped"}
        for item in document.diagnostics
    ):
        status = "completed_with_warnings"
    report = {
        "source_restoration": "exact" if original is not None else "reconstructed",
        "source_file": source_path.name,
        "generator": f"docx-typst {__version__}",
        "status": status,
        "counts": dict(reader.counts),
        "page": document.page.as_dict(),
        "diagnostics": [item.as_dict() for item in document.diagnostics],
        "styles": sorted(document.styles),
    }
    if font_views:
        report["render_font_substitutions"] = font_views
    if space_views:
        report["render_space_font_substitutions"] = space_views
    if extract_fonts:
        report["embedded_fonts"] = fonts
        if reader.counts["fonts_skipped"]:
            report["status"] = "completed_with_warnings"
    (output_path / "conversion_report.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    if strict and any(item.outcome == "unsupported" for item in document.diagnostics):
        raise RuntimeError(
            "strict conversion found unsupported DOCX content; see conversion_report.json"
        )
    return report


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convert a DOCX document to an editable Typst project."
    )
    parser.add_argument("input_docx", type=Path, help="source Word document")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("./typst-output"),
        help="Typst project output directory",
    )
    parser.add_argument(
        "--template",
        type=Path,
        help="optional Typst template to copy instead of the bundled one",
    )
    parser.add_argument("--extract-fonts", action="store_true",
                        help="extract eligible embedded fonts to project-local assets/fonts")
    parser.add_argument("--render-font", type=render_font_pair, action="append", metavar="WORD=TYPST",
                        help="use a replacement in the Typst render but retain the declared Word font")
    parser.add_argument("--render-space-font", type=render_font_pair, action="append", metavar="WORD=TYPST",
                          help="set the preview font for ordinary spaces in runs of a Word font")
    parser.add_argument("--no-media", action="store_true", help="do not extract images")
    parser.add_argument(
        "--drop-empty",
        action="store_true",
        help="omit empty paragraphs instead of preserving vertical space",
    )
    parser.add_argument(
        "--strict", action="store_true", help="fail when unsupported content is found"
    )
    parser.add_argument("--reconstruct", action="store_true", help="rebuild from Word instead of restoring unchanged packaged Typst source")
    args = parser.parse_args()
    report = convert(
        args.input_docx,
        args.output,
        template=args.template,
        extract_media=not args.no_media,
        keep_empty=not args.drop_empty,
        strict=args.strict,
        restore_source=not args.reconstruct,
        extract_fonts=args.extract_fonts,
        render_fonts=dict(args.render_font or []),
        render_space_fonts=dict(args.render_space_font or []),
    )
    counts = report["counts"]
    print(
        "Saved",
        Path(args.output).resolve(),
        f"paragraphs={counts.get('paragraphs', 0)}",
        f"tables={counts.get('tables', 0)}",
        f"images={counts.get('images', 0)}",
        f"warnings={len(report['diagnostics']) + counts.get('fonts_skipped', 0)}",
        *([f"fonts={counts['fonts_extracted']}"] if args.extract_fonts else []),
    )


if __name__ == "__main__":
    main()
