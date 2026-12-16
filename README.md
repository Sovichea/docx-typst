# docx-typst

Convert Word (`.docx`) to an editable Typst project, or export a supported
Typst document to editable Word. Supported text, headings, lists, and tables
become native Word content. Static artwork is inserted as an image.

This is alpha software. Both directions cover a [documented subset](https://github.com/Sovichea/docx-typst/blob/main/docs/supported-subset.md),
not every Word feature or arbitrary Typst program. Review the conversion report
and the output in the application you will use to deliver it.

## Install

Use Python 3.10–3.13. Microsoft Word and the Typst CLI are not required for
conversion. Install the [Typst CLI](https://typst.app/) separately if you want
a Typst-generated PDF preview.

```console
python -m pip install docx-typst
```

For SVG export to Word, install the `svg` extra and the native Cairo libraries
required by CairoSVG:

```console
python -m pip install "docx-typst[svg]"
```

For changes not yet released on PyPI, clone this repository and run
`python -m pip install -e .` from the checkout.

## Quick start

### Convert a Word document to Typst

```console
docx-to-typst "report.docx" --output "report-typst" --strict
```

Open `report-typst/main.typ`. Keep the generated helper module and extracted
assets alongside it; the project uses relative paths. Read
`report-typst/conversion_report.json` for skipped or approximated content.
To preview the project with the optional Typst CLI:

```console
typst compile "report-typst/main.typ" "report-typst/preview.pdf"
```

### Export a Typst document to Word

```console
typst-to-docx "report-typst/main.typ" --output "revised-report.docx" --strict
```

Open the result in Word, check the layout, and make any final Word-only edits.
If you need a PDF that matches the delivered DOCX, export it from that same
document in Word. A Typst preview shows Typst's layout, not Word's; line
wrapping and pagination can differ.

### Start without an existing Word document

```console
docx-typst init "my-document"
typst-to-docx "my-document/main.typ" --output "my-document.docx" --strict
```

Edit `main.typ` and keep the generated module and any assets. Export again
after changes; a new export does not incorporate edits made only in Word.
`init` writes `AGENTS.md` and starts a local Git repository by default, without
making a commit or adding a remote. Install Git, or pass `--no-git` to skip
repository setup when you already track the project elsewhere.
Use `docx-typst module --output docx-typst.typ` if you only need the helper module.

### Ask an AI agent to adapt an existing Typst project

Give the agent your `.typ` entry point and its project folder, then ask:

> Use `typst-docx-adapt` and follow the agentic document workflow. Adapt this
> project into structured Typst for editable Word export. Preserve the original
> source. Run strict export and verify the result in Word.

The [agent instructions](https://github.com/Sovichea/docx-typst/blob/main/docs/agentic-document-workflow.md#adapt-existing-typst-for-editable-word)
cover restructuring, what to keep editable, and verification. The exporter
does not automatically restructure arbitrary Typst source.

### Try the example inspection report

From a clone of this repository, export the fictional
[inspection report](https://github.com/Sovichea/docx-typst/blob/main/examples/inspection-report/main.typ) to an editable DOCX:

```console
typst-to-docx examples/inspection-report/main.typ --strict --output inspection-report.docx
```

![Captured CLI output from both strict conversions](https://raw.githubusercontent.com/Sovichea/docx-typst/main/docs/images/example-conversion.png)

Open the DOCX in Word to edit the report. The preview below is cropped from
a PDF exported by Word, not a Typst render. To check the reverse path, run
`docx-to-typst inspection-report.docx --output reconstructed --strict`.

![Word-exported PDF preview of the fictional inspection report](https://raw.githubusercontent.com/Sovichea/docx-typst/main/docs/images/example-report.png)

For a fuller example with an estimate, linked appendix, drawings and a
landscape register, see the [Northbank pump station assessment](https://github.com/Sovichea/docx-typst/blob/main/examples/northbank-pump-station/README.md).

## Reports, delivery, and source recovery

- Use `--strict` to fail on detected unsupported content rather than accept
  a partial result. Read `conversion_report.json` in the import output directory
  or next to the DOCX export. Strict export does not replace an existing DOCX
  with a rejected candidate. A successful strict run does not prove visual fidelity.
- **For delivery:** use the default DOCX export. It omits the embedded Typst
  project, including source comments and source-only assets. Word content and
  images used by the document remain. Keep your source project in its own folder or repository.
- **For internal archiving:** add `--embed-source` only when you deliberately want
  to include the source project and its local dependencies inside the DOCX.
  An unchanged archival document can restore the original Typst source on import.
  Use `--reconstruct` to read the editable Word document instead, even when an
  embedded source package exists.

```console
typst-to-docx "report-typst/main.typ" --output "archive.docx" --strict --embed-source
docx-to-typst "archive.docx" --output "restored"
docx-to-typst "archive.docx" --output "reconstructed" --reconstruct
```

Run `docx-to-typst --help` or `typst-to-docx --help` for all options.
For example, `--reference template.docx` reuses a Word theme and styles on
export, and `--render-font "Word Family=Typst Family"` maps the preview font on
import without changing the font declared for Word. The same commands are
available as `docx-typst to-typst` and `docx-typst to-docx`.

## Authoring options

The exporter supports literal text, styles, and tables as well as the helpers
below. It does not evaluate arbitrary functions or layouts. See the
[authoring workflow](https://github.com/Sovichea/docx-typst/blob/main/docs/agentic-document-workflow.md) for structured editing,
layout checks, and conversion examples.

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

Internal archives made with `--embed-source` retain native static/canvas source and local file dependencies in a related package part. Reimport restores the drawing code, including after Word opens and saves the document. Default delivery documents retain only the rendered artwork and editable Word content, not the original drawing code. Exact full-source restoration applies to unchanged exports; edits to supported Word content or layout trigger reconstruction instead of silently restoring stale source. Arbitrary shape edits remain outside the supported subset.

Use `docx-panel` for a shaded callout that should stay editable:

```typst
#docx-panel(fill: rgb("#FFF9E7"), inset: 12pt, radius: 6pt)[
  *Billing dependency:* matching a ward stock total does not prove that the
  correct patient was charged.
]
```

In Typst it is a native block. In Word it becomes a single-cell shaded table, so the text, emphasis, and line breaks remain editable. The rendered body uses imports and assets resolved from the source file's directory. If rendering fails, the diagnostic is recorded in `conversion_report.json` and the body is exported as editable fallback content instead.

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
| Paragraph tabs | Left, center, and right stops with optional dotted leader | Editable Word tab stops |
| Contents, figure and table lists | Standard Word fields reconstructed as generated lists | Updateable lists with dotted leaders |
| Cross-references | Whole-paragraph text and page references | Native bookmark REF/PAGEREF fields |
| Footnotes | Automatically numbered Typst notes | Editable, automatically numbered Word notes |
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

### Inline code and raw text

Use `#show raw: set text(font: "Cascadia Mono")` to select a Word font for
inline code, filenames, and raw blocks. For a structured document, put the
rule after the document wrapper and before the affected content. A list of
families selects the first one installed on the conversion machine; when none
is available, the exporter writes Consolas. Raw text stays editable, including
when wrapped in a supported `#highlight`. The recipient still needs the
selected font installed unless an eligible face was embedded.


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

For mixed Latin and Khmer documents, use explicit `complex-script-font`
and `complex-script-size` settings alongside each affected Word style's Latin
font and size. See [the bilingual authoring example](docs/supported-subset.md#separate-latin-and-khmer-typography).
Install the chosen Khmer family on computers where staff will type new text.

Run `docx-to-typst quotation.docx --output restored --extract-fonts`
(or `docx-typst to-typst` with the same options). Whole editable faces are
saved under `restored/assets/fonts`; review the report for restricted,
subsetted, malformed, or otherwise skipped entries. No fonts are installed
system-wide. Compile from inside the restored project with
`typst compile --font-path assets/fonts main.typ`. Keep font assets private
unless their license separately permits distribution.

## Agent skills

- [`typst-docx-adapt`](https://github.com/Sovichea/docx-typst/blob/main/skills/typst-docx-adapt/SKILL.md): adapt an existing Typst project for editable Word export.
- [`typst-docx-author`](https://github.com/Sovichea/docx-typst/blob/main/skills/typst-docx-author/SKILL.md): author a new document using DOCX-compatible constructs.

Copy the entire skill directory, including its references and UI metadata,
into your agent's skills directory. In Codex, invoke `$typst-docx-adapt` or
`$typst-docx-author`.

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
