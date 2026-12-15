# docx-typst

`docx-typst` is a bidirectional document conversion tool. It converts Word (`.docx`) documents into editable Typst projects and exports a documented Typst subset, including explicit calculated results, back to editable Word documents.

It is designed for **file-based document workflows**, including AI-agent and version-control workflows. A document can be read and revised as readable Typst source, compiled to PDF for review, and exported to DOCX without a live Word session. Supported text, styles, lists, tables, images, headers, footers, and page setup remain editable. Conversion reports identify content that is approximated, flattened, or unsupported.

`docx-typst` is alpha software for the documented subset. Editable conversion does not guarantee the same line breaks, pagination, or visual layout in Word and Typst. Check `conversion_report.json` and compare the rendered output with the source before delivery.

- [Supported subset](https://github.com/Sovichea/docx-typst/blob/main/docs/supported-subset.md)
- [Agentic document workflow](https://github.com/Sovichea/docx-typst/blob/main/docs/agentic-document-workflow.md)

## Agent skills

- [`typst-docx-adapt`](https://github.com/Sovichea/docx-typst/blob/main/skills/typst-docx-adapt/SKILL.md): adapt an existing Typst project for editable Word export while preserving its design.
- [`typst-docx-author`](https://github.com/Sovichea/docx-typst/blob/main/skills/typst-docx-author/SKILL.md): author a new Typst document with DOCX-compatible constructs from the start.

Copy either skill directory into your agent's skills directory, including its references and UI metadata. In Codex, invoke `$typst-docx-adapt` or `$typst-docx-author`.

## Install

Python 3.10 through 3.13 is supported.

```console
python -m pip install docx-typst
```

For unreleased changes on `main`, clone this repository and run `python -m pip install -e .` from the checkout. The PyPI release may lag behind `main`.

The Python package performs conversion and installs `typst` (typst-py), which rasterizes `docx-static` content during export. Install the [Typst CLI](https://typst.app/) separately only to compile generated projects to PDF from the command line. SVG-to-DOCX export needs Cairo native libraries through `cairosvg`; install the optional extra when needed:

```console
python -m pip install "docx-typst[svg]"
```

EMF/WMF rendering uses Inkscape when available, or the packaged Windows PowerShell/GDI+ path on Windows. Without a renderer the original asset is preserved and the conversion report records a warning.

## Word to Typst

```console
docx-to-typst report.docx --output report-typst
typst compile report-typst/main.typ report.pdf
```

The generated project contains:

```text
report-typst/
  main.typ
  template.typ
  asset_manifest.json
  conversion_report.json
  assets/media/
```

`main.typ` uses semantic constructs such as `docx-heading`, `docx-para`, `docx-item`, `docx-image`, and `docx-table`. Paragraph style names and effective formatting are stored in a generated `docx-styles` table, so the source stays readable while the reverse converter can recreate Word styles.

Useful options:

```console
docx-to-typst report.docx --output report-typst --no-media
docx-to-typst report.docx --output report-typst --drop-empty
docx-to-typst report.docx --output report-typst --strict
docx-to-typst report.docx --output rebuilt --reconstruct
```

Use `--reconstruct` to test the actual DOCX import instead of restoring an embedded Typst source package. To preview a known font substitution, pass `--render-font "Word Family=Typst Family"`. This changes the Typst preview without rewriting the Word font declaration on re-export. See the supported subset for complex-script and font-spacing limits.

## Typst to Word

```console
typst-to-docx report-typst/main.typ --output report-roundtrip.docx --strict
```

The reverse converter reads the documented static subset. Unannotated arbitrary Typst programs, dynamic expressions, loops, and user-defined macros are not evaluated. Wrap supported calculated results in `docx-eval` to evaluate them with Typst during export. It writes `conversion_report.json` next to the output. Pass `--reference template.docx` to reuse an existing document's theme and styles, and `--strict` to reject detected unsupported or lossy exports instead of publishing the candidate. The diagnostic report is still written.

The default DOCX is a delivery file: it contains the visible Word document, not the original Typst project, source comments, or source-only dependencies. Keep those files separately in the project repository. Use --embed-source only when deliberately making an internal archival copy, not a document you intend to share. Consult the source_embedded field in the conversion report.

A typical edit-and-export loop:

```console
docx-to-typst source.docx --output working
# Edit working/main.typ or replace assets.
typst compile working/main.typ working/preview.pdf
typst-to-docx working/main.typ --output revised.docx
```

### Calculations and source roundtrip

Keep input data, formulas, and calculation helpers in the Typst source:

```typst
#let subtotal = 3 * 100
#let total = subtotal * 1.1
#docx-eval("total", [Total: #calc.round(total, digits: 2)])
```

`docx-eval` exports supported text, grids, and tables as editable static Word
content. Source recovery is optional: export with --embed-source for an internal archive. Re-importing an unchanged archive restores original bytes, including formulas and native drawing code. The default delivery export does not support exact Typst recovery. Check `source_restoration: "exact"` in the import report.
Word edits can require reconstruction of the edited static representation instead
of formula restoration. Word does not execute Typst calculations. Use
`docx-to-typst document.docx --output project --reconstruct` to bypass restoration.

### Static diagrams and panels

Use `docx-static` for content that the static subset cannot rebuild natively, such as CeTZ diagrams, timeliney charts, Fletcher decorations, or a designed cover:

```typst
#docx-static(width: 550pt)[
  #cetz.canvas(...)
]
```

On export, the converter copies the file's top-level imports, renders the body at 200 ppi with `typst-py`, trims the surrounding whitespace, writes a PNG under `assets/static/`, and embeds it at the requested width. Pass `height:` when the image must fit a fixed page area. A pre-rendered asset can be supplied with `path:` and is not compiled again.

For vector artwork, use `format: "svg"`. Explicit `width` and `height` preserve a fixed frame and transparency instead of trimming it. Without a height, the converter preserves the complete intrinsic drawing frame at its native Typst size. The width argument is an export measurement hint and does not shrink a body that renders wider in Typst. Give absolutely positioned artwork an explicit `width` and `height`:

```typst
#docx-static(width: 210mm, height: 297mm, format: "svg")[
  // Keep the original Typst drawing code here.
  #place(top + left, dx: 44pt, dy: 151pt)[
    #rect(width: 82pt, height: 5pt, fill: yellow, stroke: none)
  ]
]
```

SVG exports include native vector media and a PNG fallback for older Word versions. Nested SVG image assets are expanded into vector groups for Word compatibility. The authored `.typ` file is never replaced with generated image paths.

### Positioned covers with editable text

Use `docx-canvas` for a bounded page layout and `docx-position` for editable text or images. Coordinates are relative to the page in Word; in Typst, positions behave like `place(top + left, ...)`. Keep the original text and drawing styling in each body. `style` names an existing `docx-styles` paragraph style for Word export; `align` sets Word text alignment. Frame dimensions describe the Word text box without restyling the native Typst body.

```typst
#docx-canvas(id: "cover", width: 210mm, height: 297mm)[
  #docx-static(width: 210mm, height: 297mm, format: "svg")[
    // Original background and illustration calls remain native here.
  ]
  #docx-position(dx: 44pt, dy: 191pt, width: 510pt, height: 185pt,
    style: "Cover Title")[
    #text(font: "League Spartan", size: 40pt, weight: "bold")[Project proposal]
  ]
]
```

Use a zero-margin page without a header or footer for a full-page cover. Source order controls layer order. Put artwork in `docx-static` and text in `docx-position` to keep the text editable in Word.

Internal archives made with --embed-source retain native static/canvas source and local file dependencies in a related package part. Reimport restores the drawing code, including after Word opens and saves the document. Default delivery documents retain only the rendered artwork and editable Word content, not the original drawing code. Exact full-source restoration applies to unchanged exports; edits to supported Word content or layout trigger reconstruction instead of silently restoring stale source. Arbitrary shape edits remain outside the supported subset.

Use `docx-panel` for a shaded callout that should stay editable:

```typst
#docx-panel(fill: rgb("#FFF9E7"), inset: 12pt, radius: 6pt)[
  *Billing dependency:* matching a ward stock total does not prove that the
  correct patient was charged.
]
```

In Typst it is a native block. In Word it becomes a single-cell shaded table, so the text, emphasis, and line breaks remain editable. The rendered body uses imports and assets resolved from the source file's directory. If rendering fails, the diagnostic is recorded in `conversion_report.json` and the body is exported as editable fallback content instead.

## Start a Typst document

```console
docx-typst init my-document
typst compile my-document/main.typ my-document/preview.pdf
typst-to-docx my-document/main.typ --output my-document.docx
```

The starter includes a helper module, an authoring example, and an SVG asset. To write only the helper module:

```console
docx-typst module --output docx-typst.typ
```

Shortcut commands are also available:

```console
docx-typst to-typst document.docx --output document-typst
docx-typst to-docx document-typst/main.typ --output document.docx
```

## Supported subset

| Word feature | Word to Typst | Typst to Word |
|---|---|---|
| Headings and paragraph styles | Semantic headings plus a generated style table | Built-in and custom paragraph styles |
| Character formatting | Bold, italic, underline, strike, caps, super/subscript, color, highlight, font, size | The same supported properties |
| Lists | Bullet and numbered levels with resolved markers | List Bullet and List Number styles |
| Tables | Grid widths, header rows, horizontal/vertical merges, cell padding and fills, common borders including resolved theme colors | Native tables, merges, header rows, cell padding and fills, explicit border colors and widths |
| Images | PNG/JPEG/SVG retained; legacy formats converted or reported | PNG/JPEG embedded; SVG with Office fallback when a renderer is available |
| Links and bookmarks | External hyperlinks and named bookmarks | External hyperlinks and internal anchors |
| Headers and footers | Default section header/footer and page fields | Section headers, footers, page-number fields |
| Page setup | Paper size, margins, columns, orientation, sections | Paper size, margins, columns, orientation, sections |
| Footnotes | Rendered as Typst footnotes with a warning | Exported as superscript note text |
| Comments, charts, SmartArt, OLE, equations | Reported as unsupported or approximated | Not reconstructed |

The reverse converter also accepts a small native Typst subset, including headings, paragraphs, bullet and numbered lists, `*strong*`, `_emphasis_`, inline code, `#link`, `#image`, `#figure`, `#table`, and `#grid`. Authoring helpers extend it: `docx-static` exports native artwork as PNG or SVG, `docx-panel` becomes an editable shaded table cell, and `docx-eval` evaluates explicitly annotated calculations at export time.

## Reports and validation

Both directions write `conversion_report.json` with counts, status, and diagnostics. Treat content checks, source restoration, and visual fidelity as separate results:

1. Run strict conversion and review the diagnostic report.
2. Compile the Typst project and render the DOCX in Microsoft Word. Compare paragraph and heading spacing, header/footer positions, table padding and borders, and object alignment. Page count alone is not a fidelity check.
3. To verify a true round trip, use `--reconstruct` and repeat the checks. Exact restoration confirms the embedded source was recovered; it does not prove the DOCX reconstructs to the same layout.

Compare a source DOCX with a generated Typst project:

```console
docx-typst-validate source.docx project --out project/validation.json
```

The validation report compares plain text, paragraph and table counts, images, styles, page size, and margins. Differences are informational; inspect the flagged content before delivery.

## Python API

```python
from docx_typst import docx_to_typst, typst_to_docx

forward = docx_to_typst("report.docx", "report-typst")
backward = typst_to_docx("report-typst/main.typ", "report-roundtrip.docx")
```

## Fidelity notes

- Typst normalizes whitespace, smart punctuation, and some spacing. Word's layout engine and Typst's layout engine will not produce identical line breaks.
- Fonts are referenced by name; available supported script fonts can be embedded when their embedding rights permit. Fonts are not installed automatically. Missing or substituted fonts change wrapping and alignment.
- Native tables honor supported literal `set table` inset and stroke rules. A table-scoped rule such as `show table: set par(justify: false)` can override inherited body justification. Word and Typst may still distribute spaces or break long words differently.
- Reconstructed tables carry explicit padding, supported merge geometry, and border widths and colors. Inherited Word theme border colors, including supported tints and shades, are resolved to explicit colors. They do not remain live links to the Word theme.
- Word's Exactly, At least, and Multiple line-spacing rules retain their settings on re-export. Typst uses measured line boxes where supported; mixed-script fonts and complex cells can still render differently. Verify letterheads and tight tables against the actual Word render.
- General floating shapes and text boxes are outside the supported subset; converter-authored `docx-canvas` layouts preserve their source and editable text. Comments, tracked-change metadata, native chart data, SmartArt, OLE objects, and complex equations are outside the supported subset.
- The reverse converter does not evaluate arbitrary Typst code. Unsupported constructs are reported and, when possible, flattened into readable content.
- Content inside `docx-static` is embedded as an image and is not editable in Word. Keep the Typst source for later revisions.
- Review `conversion_report.json` and inspect important pages before using the output for delivery.

## Fonts

### Optional font embedding (Typst to Word)

Use `typst-to-docx main.typ --output quotation.docx --embed-fonts`
(or `docx-typst to-docx` with the same options) to embed full installed static
TrueType faces that permit editable embedding. The conversion report lists the
families and faces embedded, and any requested family it could not embed.
Font collections, variable fonts and preview-only/restricted fonts are not
embedded by this option. Without the flag, native Typst projects keep their
legacy script-font behavior. Word-origin projects reconstructed by
`docx-to-typst` do not add embedded fonts by default, because substituting a
locally installed font for Word's existing fallback can change wrapping.
An explicit `--reference` may already contain embedded faces; this policy does
not remove them. Keep the generated origin comment when renaming or copying
the project. The conversion report records the policy used.

### Optional font extraction (Word to Typst)

Run `docx-to-typst quotation.docx --output restored --extract-fonts`
(or `docx-typst to-typst` with the same options). Whole editable faces are
saved under `restored/assets/fonts`; review the report for restricted,
subsetted, malformed, or otherwise skipped entries. No fonts are installed
system-wide. Compile from inside the restored project with
`typst compile --font-path assets/fonts main.typ`. Keep font assets private
unless their license separately permits distribution.

## Development

```console
python -m pip install -e ".[test]"
python -m pytest -q
python -m pip install -e ".[release]"
python -m build
python -m twine check --strict dist/*
```

For release validation and trusted publishing setup, see [Releasing to PyPI](https://github.com/Sovichea/docx-typst/blob/main/docs/releasing.md).

Open an [issue](https://github.com/Sovichea/docx-typst/issues) for questions or bug reports.

## License

MIT. See [LICENSE](https://github.com/Sovichea/docx-typst/blob/main/LICENSE).
