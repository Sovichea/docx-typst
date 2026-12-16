# Supported subset

`docx-typst` is a semantic converter, not a complete clone of Word or Typst. This page describes the content that roundtrips predictably and the content that is reported as approximated or unsupported.

## Document structure

| Word content | Typst representation | Reverse behaviour |
|---|---|---|
| Body paragraphs | `#docx-para(style: "...")[...]` | Paragraph with the named style and direct formatting |
| Headings | `#docx-heading(level: ..., style: "...")[...]` | Heading level and matching Word style |
| Bullet and numbered lists | `#docx-item(kind: ..., level: ..., marker: ...)[...]` | `List Bullet` or `List Number` paragraph |
| Page breaks | `#pagebreak()` | Page break |
| Sections | `#pagebreak()` followed by `#set page(...)` | New Word section with page setup and headers/footers |
| Empty paragraphs | Empty `#docx-para(...)[]` | Empty paragraph |

The generated `docx-styles` table records effective paragraph style properties. It controls Typst rendering and is read back to recreate Word styles. Edit the table to change document-wide defaults.

## Character formatting

The following direct run properties are supported in both directions:

- bold and italic
- underline and strikethrough
- superscript and subscript
- small caps and all caps
- font name and size
- font color and highlight color
- external hyperlinks
- inline code
- line breaks and tabs

Character styles are resolved into their effective formatting. The style name itself is not guaranteed to survive a roundtrip unless it is also a paragraph style.

## Tables

Supported table properties:

- rectangular grids, `#table`, and `#grid`
- explicit column widths and fixed/fractional tracks
- column gutters used when calculating fractional widths
- header rows that repeat across pages
- horizontal and vertical cell merges
- cell background fills
- common single-line borders
- nested block content inside cells, scaled to the cell's content width

Complex border combinations, diagonal borders, table indentation, and conditional table-style formatting are approximated with a default table grid.

Word-origin tables recover whole-table paragraph spacing above document defaults
and below direct paragraph or paragraph-style spacing. Effective cell paragraph
overrides are written explicitly when they differ from paragraph defaults. Do not
replace a final paragraph's after-spacing with zero globally: a Word table style
can supply zero, but an explicit nonzero value still renders in Word.

The bundled Typst preview applies shared top and bottom row insets separately
from the authored per-cell insets. For simple single-face Latin paragraphs with
available static font metrics, the source also records their baseline and
line-box ratios. These preview settings are not written into Word margins.
For a vertical merge, the preview computes row insets from the physical
pieces and aligns the spanning body between the first and last row bands.
`continuation-insets` records those pieces' individual overrides separately
from the anchor; an empty entry means inherited margins. Regenerate older
imports from Word if those overrides were not recorded. Fixed-height and
page-split rows, conditional table-style spacing, mixed-script/font line
boxes, and interactions among adjacent paragraphs can still differ.


## Images

Ordinary Word spaces directly beside inline pictures are preserved as editable
spaces in DOCX, including deliberate repeated spaces and their run styling.
Reconstructed Typst uses an explicit `docx-inline-spaces(count)` marker for
these spaces; the preview retains its fixed spacing approximation. Older
imports represent spaces as ordinary Typst spacers. Reimport from Word to
recover their text semantics; existing authored `h(...)` spacers are not
reinterpreted.

Supported image handling:

- PNG and JPEG are preserved directly.
- SVG is preserved for Typst and rasterized for DOCX when Cairo support is available.
- GIF, BMP, TIFF, and WebP are converted to PNG for Typst.
- EMF and WMF are converted through Inkscape or the Windows GDI+ path when available.
- Duplicate images are stored once and referenced by content hash.
- Original bytes are retained when a derived rendering asset is created.

Alt text is carried into Typst. Crop rectangles and rotation are recorded but not reproduced; the conversion report flags them. Floating images are emitted as centered block images. Text boxes are flattened into their text content.

## Headers, footers, and page setup

The first section carries the document header and footer. Later sections can override or inherit them. Page numbers and page counts use Word fields in DOCX and `counter(page)` in Typst.

Page setup maps paper size, margins, column count, orientation, and section breaks. Continuous and even/odd section starts are approximated with a page break. First-page and even-page headers are reported when they differ from the default header.

## Word features reported as unsupported or approximated

The converter emits diagnostics rather than silently dropping difficult content:

- remaining comments and replies
- tracked-change metadata (accepted insertions are kept, deletions are omitted)
- native chart data
- SmartArt
- OLE objects and embedded files
- complex equations
- content controls (their content is flattened)
- custom footnote marks and non-default numbering or placement
- endnotes
- floating shape geometry and text wrapping
- complex image masks and crops

## Static diagrams and panels

`#docx-static` embeds arbitrary Typst content as an image during DOCX export:

```typst
#docx-static(width: 550pt)[
  #cetz.canvas(...)
]
```

The body is compiled at 200 ppi with `typst-py`, cropped to its visible bounds, written under `assets/static/`, and embedded at the requested size. Top-level imports in the source file are copied into the render wrapper so the body can use CeTZ, timeliney, Fletcher, or project helper modules. Pass `height:` to reserve a fixed area, or `path:` to reuse a pre-rendered image.

`#docx-panel` keeps callout text editable while reproducing a shaded block:

```typst
#docx-panel(fill: rgb("#FFF9E7"), inset: 12pt, radius: 6pt)[
  Panel text stays editable.
]
```

Typst renders it as a native block. DOCX receives a single-cell table with the same fill and inset, so text, emphasis, and line breaks survive. Rounded corners are approximated by the table cell shape.

If a static body cannot be rendered, the command records a diagnostic and exports the body as editable fallback content.

## Static Typst accepted by the reverse converter

`typst-to-docx` does not evaluate arbitrary Typst. It understands:

- `#docx-para`, `#docx-heading`, `#docx-item`, `#docx-image`, `#docx-table`
- `#docx-code`, `#docx-page-number`, `#docx-page-count`, `#docx-field`
- `#docx-static` and `#docx-panel`
- native headings (`= Heading`), bullet lists (`- item`), and numbered lists (`+ item`)
- `#table(...)` and `#grid(...)`
- `*strong*`, `_emphasis_`, inline code, and escaped markup
- `#link("url")[...]`, `#underline[...]`, `#strike[...]`, `#super[...]`, `#sub[...]`, `#smallcaps[...]`
- `#text(font: ..., size: ..., fill: ..., weight: ..., style: ...)[...]`
- `#highlight(fill: ...)[...]`, `#raw("...")`

For editable code, use inline raw markup or `#raw("...")`. Set a code font with
`#show raw: set text(font: "Courier New")` or provide a list of family names in
preference order. The exporter selects the first installed family, falling back
to Consolas when no selected family is available. An explicit `#text(font: ...)[...]`
wrapper is also supported without a raw show rule. This does not embed fonts;
recipients need the selected font installed unless it has been embedded separately.
- `#image(...)` and `#figure(image(...), caption: [...])`
- `#set page(...)`, `#set document(...)`, and `#set text(...)`
- `#show: docx-document.with(...)`

Unknown function bodies are flattened into their content when possible. Unknown calls without content are preserved as text and reported.

## Conversion reports

Every conversion writes `conversion_report.json`. Each diagnostic includes an issue name, outcome (`approximated`, `unsupported`, or `skipped`), location, fallback behaviour, reason, and expected loss.

Run `docx-typst-validate source.docx project` to compare the source and generated project before editing or delivery.


Single-line native headings at an explicit page or section start can use style
properties `word-page-before` and `word-page-line-spacing-pt` to map Typst's tight
first-line edges to Word's paragraph box. These properties affect DOCX export
only; headings that wrap retain their original multiline baseline spacing.


`docx-table` accepts `cell-insets: ((row, column, (top: ..., bottom: ...,
left: ..., right: ...)), ...)` for shared Typst/Word cell geometry. The Word
writer compensates for its text line boxes without shrinking the text. Merged
rows retain the sum of the declared column widths. Native Word table shading
has square corners; clipping a Typst table does not round Word table corners.


Simple imported text helpers use an existing paragraph style when their name
matches it (for example, `contact-heading` uses `Contact Heading`). Word-only
style spacing is retained. `docx-space(amount, word: ...)` keeps `amount` in
Typst while exporting the specified Word gap; it defaults to the same amount.


## Explicit calculated results

`docx-eval("unique-id", value)` lets Typst evaluate an explicitly annotated
visible result during DOCX export. The supported evaluated representation includes
text, strong/emphasis, links, line breaks, grids, and tables with resolved cell
fills, borders, alignment, spans, and insets. Identifiers must be unique literal
strings. Unsupported opaque formatting fails explicitly rather than exporting
Typst syntax as content. Unannotated arbitrary programs are not evaluated.

Keep inputs, formulas, and imported calculation helpers in the authored source.
Word receives editable static values; only internal --embed-source archives retain the original
formulas and local dependencies for guarded source restoration. Editing values
in Word does not recalculate the Typst program or update its inputs.

`docx-settings` supplies export-only page/header/footer metadata while leaving an
existing native template active. `docx-money` represents an editable currency
symbol and right-tabbed amount; the tab accounts for per-cell horizontal insets.
`docx-table` supports `cell-borders`, `cell-aligns`, `cell-no-wrap`, and optional
`text-style` metadata for the corresponding Word table properties.

For template-dependent native SVG artwork, `docx-static` accepts `style-context`
(an imported template helper name) and `container-width` (the available native
width). These export hints preserve the drawing body in the native source.
Formatted page fields use styled field instructions with `CHARFORMAT` so Word
updates retain their surrounding font, size, and color.

## Guarded native source restoration

Only exports made with --embed-source include the original entrypoint and local dependencies. Default delivery exports omit the recovery package.
An unchanged DOCX, including supported Word-save normalization, re-imports to the
original source bytes. The report records `source_restoration: "exact"`.
Edits to Word content or supported layout trigger semantic reconstruction with
`source_restoration: "reconstructed"` and a diagnostic instead of restoring stale
source. Delivery exports and older files without snapshots use reconstruction. Use `--reconstruct`
to force the Word reader, or `restore_source=False` in the Python API.
Reconstruction preserves common asymmetric table borders, per-cell margins, and
inherited inline-image alignment. It remains subject to the supported subset.


Source package version 2 references byte-identical Word media by SHA-256 instead
of embedding duplicate base64 image data. Shared media references do not add
source-to-image relationships, which would make Word clone those parts during
Save. Dependencies absent from visible Word media are stored once as private
binary parts, shared across source paths. Typst text stays inline. Import accepts
both version-1 inline dependencies and version-2 references, resolving assets
by hash across Word part renames. Missing or changed original asset bytes disable
exact source restoration and produce a diagnostic instead of stale recovery.

## Strict export and visible-content loss

Use `typst-to-docx main.typ --strict` (or `docx-typst to-docx main.typ --strict`)
to reject detected content omissions. The conversion report includes a location,
the unresolved expression or asset type, and a reason. A rejected strict run sets
`status: "rejected"` and does not publish a new DOCX or overwrite a previous one.
Ordinary export can still write a draft with these diagnostics.

Resolve dynamic values and editable tables with `docx-eval`; use explicit
`docx-settings` for Word headers and footers, and bounded `docx-static` for artwork
outside the editable subset. Literal scalar column tracks (e.g. `columns: 1fr`)
and simple figures containing one image inside alignment wrappers are supported.
Caption text is editable; native automatic figure labels and placement are not guaranteed.

Strict mode checks known parser and writer loss paths, not full semantic or visual
equivalence. Compare Word-rendered pages with the original before sending a quotation.

### Explicit native heading and paragraph spacing

Top-level literal `#set par(spacing: ...pt, leading: ...pt)` and heading show-set rules
for literal `text` size/weight/fill and `block` above/below are supported for flowing
native text when the heading size is explicit. Word uses an exact line box and a
reduced inter-paragraph gap to account for the line box's own leading. Explicit Word
style overrides are not replaced. This is not a general Typst show-rule interpreter.

A literal `block(breakable: false)[#table(...)]` containing just one table, or
`docx-table(keep-together: true)`, requests that Word chain the rows. Breakable
tables are permitted to split between rows; the exact split may differ between
engines. A table taller than a page cannot be guaranteed to fit as one unit.

### DOCX import: explicit layout baseline

Reconstructed sources carry explicit page size, margins, column count, and separate
header and footer distances. The Word distances are measured from the page edges:
they are not Typst's `header-ascent` and `footer-descent`. Word-origin stories are
anchored from the page edges with Typst ascent/descent set to 0pt. If a story exceeds
its margin budget, Word may displace body content while Typst retains the body margin.

The bundled helper pins the compatibility baseline for font family, size, weight,
color, tracking, line edges, paragraph leading/spacing, alignment behavior and
indentation. Resolved Word paragraph styles can override the baseline. Before,
after, and the individual indentation fields inherit independently; a direct zero
does not erase a different inherited field. This does not fully reproduce
Word's contextual/auto spacing, minimum-versus-exact mixed-script line boxes,
or all numbering and object-anchor modes. Validate those in a rendered comparison.

### Reconstructed Word layout settings

The generated entrypoint spells out page geometry, header/footer presence and edge
distances, a text/paragraph compatibility baseline and resolved Word styles. The
profile includes half-point font sizes, document language and automatic hyphenation,
explicit line edges, alignment behavior and paragraph spacing. First-line and hanging
paragraph indents are rendered separately. Unchanged packaged Typst sources are
restored as authored, not rewritten. Custom templates remain responsible for their base styles.

Table inset dictionaries preserve four separate sides, including explicit zero,
through whole-table and row/cell overrides. Conditional style margins that cannot
be resolved are reported. Inline images keep dimensions and their place in a line;
standalone images use the source paragraph alignment, indents and gaps. Unsupported
floating anchors are reported and rendered in flow, not guessed. Vertical line-box
and row-height differences still require Word/Typst render review.

### Word line-spacing rules

Reconstructed Typst keeps `line-spacing-rule` explicit at the style or paragraph
level: `"exact"` and `"at-least"` take `line-spacing-pt`, while `"multiple"`
takes a multiplier in `line-spacing`. Re-export retains Word's distinct `exact`,
`atLeast` and `auto` rule and values. These settings do not alter cell padding.

Exact lays out a fixed text frame and lets a tall inline image keep its full
painted dimensions without increasing line pitch. Ordinary imported Word
table paragraphs also use an explicit preview baseline at 80% of the fixed
line height. This follows the observed Word placement; it does not emulate
Word clipping or change the exported height. At least and Multiple allow
naturally taller text or inline objects to increase the line box. The base-font
leading is translated to Typst's line-edge model. For supported table
paragraphs with explicit line breaks, the preview uses each line's font
ascent, descent, and inline image height. At least puts any minimum-height
slack above the baseline. Multiple at or above single spacing adds text-based
slack below the baseline, including after the last line; inline pictures do not
multiply that slack. For non-Latin runs this requires an explicit
`--render-font` mapping to the face that Word actually rendered. The original
rule and value remain editable and are restored on DOCX export, with no
change to the authored cell margins. Below-single spacing, wrapped lines,
or edits that change the break count continue to use the flowing preview.
Font, size, or image edits may require removing the generated
`word-at-least-edges` or `word-multiple-edges` hint or regenerating it
from Word. These hints do not model Word clipping or soft-wrapped baselines.
Review tight cells and mixed-script paragraphs in the rendered document.

New source snapshots include the rule so a Word-only rule change is not ignored
on reimport. For snapshots from older converter versions that did not record it,
exact restoration can be unavailable; keep the original Typst project.

### Explicit render font for a Word substitution

When a desktop Word reference uses a known substitute for a missing declared font,
pass a document-specific mapping, for example:

    docx-to-typst source.docx --output project --render-font "Siemreap=DaunPenh"

The left family is the Word document's declared font; the right family is the
installed font to use only in the Typst render. The converter records the mapping
and number of matched style/run occurrences. The generated Typst keeps both
names explicit and DOCX re-export retains the original Word declaration. The
option reconstructs the project rather than rewriting a packaged source snapshot.
It is opt-in, requires the bundled template, and neither installs fonts nor
automatically detects which family Word rendered. Normal line breaking still applies.

Word may use a different face for ordinary spaces and for visible glyphs within
the same nominal font run. When that difference has been verified in a Word PDF,
optionally supply both preview mappings:

    docx-to-typst source.docx --output project --render-font "Siemreap=DaunPenh" --render-space-font "Siemreap=Cambria"

The space mapping affects the preview only. In affected paragraphs, preserved
space runs and spaces at run boundaries use the active font's measured space
width instead of a fixed 3 pt. A single interior space can still wrap normally.
The original Word space count and fonts are retained on export. Do not assume
these particular fallback faces apply to every machine or document.

### Word table frame alignment

For ordinary in-flow, left-to-right tables with explicit grid widths, the
structured source records the original `word-indent` and distinguishes a
missing indent from zero. Mode 14 aligns a left table by the first cell's
text edge; mode 15 positions its frame. Centered and right-aligned tables
ignore the authored indent in the preview but retain it in DOCX. Translation
does not change the grid or cell margins. The original Word compatibility mode
is restored on export. The calibrated preview does not cover floating, nested,
cell-spaced, or RTL tables, or other compatibility modes.

### Explicit paragraph and block spacing

Reconstructed source expresses fixed spacing in points, not em units. For
supported ordinary body paragraphs, the preview puts Word's before and after
values directly on the corresponding block edges, rather than stacking extra
vertical spaces on top of Typst's paragraph defaults. At the tested boundaries,
the larger adjacent value wins. Imported tables immediately after these
paragraphs suppress their own implicit outer gap without changing cell padding.
Exactly line heights stay fixed, and eligible At least and Multiple paragraphs
use measured font metrics for explicitly broken lines that fit. A soft-wrapped
line still uses the normal flowing preview; this does not claim exact matching
for all wrapping, contextual paragraph spacing, lists, or headings.

### Packaged imports and Word-visible artwork

An unchanged packaged source is restored exactly. When rebuilding instead, the
active converter template is imported last so older wildcard imports do not
override its generated helper signatures. Missing local imports are reported
and are not inserted into the new entrypoint. Reconstructed static artwork
uses the image embedded in Word when available, rather than reevaluating
a recovered expression that may depend on an absent local variable. The
original editable artwork remains available through exact source restoration.

### Separate Latin and Khmer typography

In a structured project, set independent Word font and size slots in
`docx-styles` for each paragraph style that needs them. For example:

```typst
#let docx-styles = (
  "Normal": (
    font: "DM Sans", size: 11pt,
    complex-script-font: "Noto Serif Khmer", complex-script-size: 13pt,
    complex-script-language: "km-KH",
  ),
)
```

Use explicit 0.5 pt increments. `complex-script-bold` and
`complex-script-italic` optionally set the separate Word style flags. To
override them in inline content, use
`#docx-script-text(complex-script-font: "Noto Serif Khmer", complex-script-size: 14pt)[...]`
from the project template. Complex-script language selects a language, not
right-to-left direction. The optional `force-complex-script` flag is for an
entire explicitly scoped run or style, not an ordinary mixed paragraph.

DOCX reconstruction preserves explicit font and size slots independently,
including direct overrides (effective formatting from character styles is
materialized as run properties). On export, existing Khmer clusters under a
configured face are written as dedicated complex-script runs, while Latin
remains in its own font and size. The structured Typst preview targets Khmer
clusters; it is not a universal Word shaping or bidirectional-layout emulator.
For style inheritance in newly authored Typst previews, state the desired
Khmer pair explicitly in every heading or named style that uses it.

For reliable **new Khmer typing** in Word, install the exact selected font
family on editors' computers. An embedded face can display exported text
without being available to newly inserted text in every Word configuration.
Use `--embed-fonts` only when needed and verify the target Word rendering.


### Custom paragraph tab stops

For left, right, and centered Word tab stops, structured Typst retains
stop positions and inline tabs, with optional dotted leaders. Supply
(position, alignment) or (position, alignment, `"dot"`) tuples, with
positions in points, and put an inline marker at each tab. For example:

```typ
#docx-para(tab-stops: ((84pt, "left"), (160pt, "center"), (260pt, "right", "dot")))[Label#docx-tab()Left#docx-tab()Centered#docx-tab()Right]
```

Word export writes real editable paragraph tabs, including for header and
table paragraphs. Import flattens the effective stop list of paragraphs that
contain tabs, so inherited stops retain their layout even if they become
explicit. Typst's preview measures each explicit line segment; soft wrapping
may differ from Word. Decimal and bar stops, negative positions, and non-dotted leaders
are outside this subset; import reports their approximation. Unstyled tabs
and the accounting-format helper keep their prior behavior.

### Updateable lists and numbered captions

Use a separate unnumbered title if needed, then insert the native lists:

```typ
#docx-generated-list(styles: docx-styles, kind: "contents", depth: 2)
#docx-generated-list(styles: docx-styles, kind: "figures")
#docx-generated-list(styles: docx-styles, kind: "tables")

#docx-heading(level: 1)[Project overview]
#docx-caption(kind: "figure")[Plant layout]
#docx-caption(kind: "table", separator: ": ")[Load measurements]
```

Use a numbered caption beside each figure or table you want listed. Standard
Word Heading levels feed the contents list, and separate Figure and Table
sequences feed the other two lists. In Word, update the fields to populate
the lists and refresh page numbers after editing. List entries use real
dotted leaders, not typed periods. Typst calculates its own list pagination.
Existing plain image captions are not silently renumbered.

Define `TOC 1`, `TOC 2` (and higher levels as needed), and `Table of
Figures` in `docx-styles` when you want to override list typography or
spacing. Use the same style dictionary when authoring the list and the
document. Generated entries use their own style, not the source heading's
display font. The supported list styles round-trip as named styles, and
each engine calculates its own page numbers and wraps long entries.
For predictable row rhythm, use an explicit line-spacing rule and point
value. Word-only direct overrides on individual cached rows are reported
and are not re-created by refreshing the list.


### Bookmark cross-references

To reference text or a page, put a Word-compatible bookmark on a heading,
paragraph or numbered caption, and use an inline cross-reference:

```typ
#docx-heading(level: 2, bookmarks: ("Methods",))[Methods]
#docx-caption(kind: "figure", bookmarks: ("SitePlan",))[Site plan]
#docx-para()[See #docx-cross-ref("Methods", cached: "Methods") and the site
plan on page #docx-cross-ref("SitePlan", kind: "page").]
```

Word exports REF or PAGEREF fields and updates them from the actual target.
The Typst preview uses the supplied cached text for text references and
computes page references from the target. Only whole-paragraph text and page
references are preserved natively. Number-only references, arbitrary
partial bookmark ranges, and other field switches are not in this subset.


### Footnotes

Add an inline `#footnote[Note with *editable* formatting.]` in the body.
Standard numbered footnotes round-trip as real Word notes with editable
text. Word and Typst each calculate note numbering and pagination in their
own renderer. This does not add native endnote support. Reconstructed ordinary notes keep the reference
number and the first paragraph on the same line in the Typst preview.
Notes with a nonstandard first-paragraph alignment or indentation retain
their block layout. Pass `styles: docx-styles` to `docx-document.with` so
Typst previews plain inline footnotes with the declared `"Footnote Text"`
font and size, which Word uses natively.

Standalone `docx-image` and `docx-table` accept explicit `before` and
`after` lengths. Set `keep-with-next: true` on a standalone image that is
immediately followed by its numbered caption. This sets Word's editable
paragraph property and the analogous native Typst constraint; it is not a
hard page break. Use the same property on a caption placed before its table.


### Word fidelity verification

For a standalone paragraph with an explicit At Least rule and unwrapped
text lines, the Typst helper measures the authored text in its active font
and uses the declared minimum line box, including the first and last lines.
Wrapped text, justification, explicit indentation, inline artwork, and
special heading layout are outside that measured path. Word still receives
the native At Least rule.

Run the opt-in desktop Word list regression on Windows with Word and
PyMuPDF installed:

```powershell
$env:DOCX_TYPST_DESKTOP_WORD_QA = "1"
python -m pytest -q --runxfail tests/test_desktop_word_generated_list_fidelity.py tests/test_desktop_word_feature_matrix.py tests/test_desktop_word_line_table_combinations.py tests/test_desktop_word_note_reference_combinations.py tests/test_desktop_word_mixed_flow_fidelity.py
```

The test refreshes native fields, reads Word's PDF, checks two font/size
combinations against Typst, and imports the refreshed Word document.


The feature matrix exercises all 16 presence/absence combinations of
editable tab stops, generated lists, references, and footnotes. It tests
tab anchors in body, header, and table cells and refreshes Word fields
after both exports. Additional fixtures check font and style combinations,
minimum/single/multiple/exact line spacing, mixed-size runs, asymmetric
padding and merged cells, and formatted footnotes containing live fields.
The mixed-flow checks cover inherited line spacing, competing paragraph gaps,
image/caption attachment near a page boundary, asymmetric cell insets,
and independent changes to the four figure/table block gaps. The transition
from a single-spaced caption to an exactly spaced body paragraph is checked
against Word baselines within 0.5pt across fonts, sizes, and paragraph gaps.
The comparisons use font sizes, local positions, and semantic results;
they do not require identical soft wraps or page breaks. A skipped or
expected-failure run is not evidence of desktop Word fidelity.
