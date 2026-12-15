#!/usr/bin/env python3
"""Convert the documented static Typst subset into editable DOCX."""

from __future__ import annotations

import argparse
from contextlib import nullcontext
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

from . import __version__
from .docx_render import DocxWriter
from .computed import materialize_computed
from .static_render import materialize_static_blocks
from .source_origin import is_word_origin
from .typst_parser import parse_typst_text


def convert(
    main_typ: str | Path,
    output: str | Path,
    *,
    reference: str | Path | None = None,
    strict: bool = False,
    embed_fonts: bool = False,
    embed_source: bool = False,
) -> dict[str, Any]:
    source = Path(main_typ)
    if not source.is_file():
        raise FileNotFoundError(source)
    output_path = Path(output)
    original_text = source.read_text(encoding="utf-8")
    word_origin = is_word_origin(original_text)
    text = original_text
    text, computed_values = materialize_computed(source, text)
    text, static_warnings = materialize_static_blocks(source, text, source.parent)
    document = parse_typst_text(source, text)
    for warning in static_warnings:
        document.warn(
            str(warning.get("issue", "docx_static")),
            "unsupported",
            str(warning.get("location", source.name)),
            reason=str(warning.get("reason", "")),
        )
    output_path.parent.mkdir(parents=True, exist_ok=True)
    stage = (
        TemporaryDirectory(prefix=".docx-candidate-", dir=output_path.parent)
        if strict else nullcontext(output_path.parent)
    )
    with stage as folder:
        candidate = Path(folder) / output_path.name
        writer = DocxWriter(
            document,
            candidate,
            base=source.parent,
            reference=Path(reference) if reference else None,
            embed_fonts=embed_fonts,
            word_origin=word_origin,
            embed_source=embed_source,
        )
        if embed_source:
            writer.source_text = original_text
        writer.write()

        status = "completed"
        if any(
            item.outcome in {"approximated", "unsupported", "skipped"}
            for item in document.diagnostics
        ):
            status = "completed_with_warnings"
        counts = dict(writer.counts)
        counts["styles"] = len(document.styles)
        counts["sections"] = counts.get("sections", 0) or 1
        counts["unsupported"] = sum(
            1 for item in document.diagnostics if item.outcome == "unsupported"
        )
        blocked = strict and counts["unsupported"] > 0
        report = {
            "source_typ": source.name,
            "output_file": output_path.name,
            "generator": f"docx-typst {__version__}",
            "status": "rejected" if blocked else status,
            "font_embedding_policy": writer.font_embedding_policy,
            "source_embedded": embed_source,
            "counts": counts,
            "page": document.page.as_dict(),
            "diagnostics": [item.as_dict() for item in document.diagnostics],
            "styles": sorted(document.styles),
            "computed_values": sorted(computed_values),
        }
        if writer.font_report is not None:
            report["font_embedding"] = writer.font_report
        report_path = output_path.parent / "conversion_report.json"
        report_path.write_text(
            json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8"
        )
        if blocked:
            raise RuntimeError(
                "strict conversion found content loss; DOCX not published. See conversion_report.json"
            )
        if strict:
            candidate.replace(output_path)
        return report


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convert a supported Typst document to editable DOCX."
    )
    parser.add_argument("main_typ", type=Path, help="source Typst document")
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("converted.docx"),
        help="output DOCX path",
    )
    parser.add_argument(
        "--reference",
        type=Path,
        help="optional reference DOCX whose styles and theme are reused",
    )
    parser.add_argument(
        "--strict", action="store_true", help="fail when unsupported content is found"
    )
    parser.add_argument("--embed-fonts", action="store_true", help="embed available fonts licensed for editable reuse")
    parser.add_argument("--embed-source", action="store_true",
                        help="include original Typst source and dependencies for internal archival recovery")
    args = parser.parse_args()
    report = convert(
        args.main_typ,
        args.output,
        reference=args.reference,
        strict=args.strict,
        embed_fonts=args.embed_fonts,
        embed_source=args.embed_source,
    )
    counts = report["counts"]
    print(
        "Saved",
        Path(args.output).resolve(),
        f"paragraphs={counts.get('paragraphs', 0)}",
        f"tables={counts.get('tables', 0)}",
        f"images={counts.get('images', 0)}",
        f"warnings={len(report['diagnostics'])}",
    )


if __name__ == "__main__":
    main()
