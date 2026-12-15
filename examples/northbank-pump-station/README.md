# Northbank Pump Station Renewal Assessment

A fictional municipal utility’s brief requesting design and competitive pricing
for a staged pump replacement. It uses original illustrative graphics and
synthetic inputs, not client or supplier material.

## Generate and review

Install the package with the `svg` extra and native Cairo support as described
in the [main README](../../README.md). From this example directory, run:

```console
docx-typst module --output docx-typst.typ
typst-to-docx main.typ --strict --output Northbank.docx
docx-to-typst Northbank.docx --output reconstructed --strict
typst-to-docx reconstructed/main.typ --strict --output reconstructed/roundtrip.docx
```

Open `Northbank.docx` in Word and export it to PDF. The reviewed Word output
was three pages: a decision brief, estimate and options, and landscape
acceptance register. Font or Word differences can change the page flow.

![Word export of the Northbank pump station assessment](../../docs/images/northbank-assessment.png)

## What the report exercises

| Report element | Converter behavior |
| --- | --- |
| Decision brief and findings | Document metadata, named styles, editable shaded callout, bullets with authored levels, raw equipment IDs, highlight, strike-through, superscript, link to the appendix |
| Estimate and options | Editable tables, exact column widths, header rows, fills, cell insets, a merged decision row, right-tabbed currency, and three `docx-eval` values from `cost-model.typ` |
| Engineering illustrations | Described by editable captions and alt text where applicable; original process SVG with PNG fallback, and a PNG chart rendered from Typst via `docx-static` |
| Handover and acceptance register | Numbered actions, portrait and landscape sections, inherited running header, live page and total-page fields, and editable sign-off text |

The evaluated amounts in Word are editable numbers, not live Typst formulas.
A separate internal archive can restore the source and its dependencies:

```console
typst-to-docx main.typ --strict --embed-source --output Northbank-internal.docx
docx-to-typst Northbank-internal.docx --output restored --strict
```

Keep that archival DOCX separate from the source-free delivery DOCX. The demo
does not claim pixel-identical Word reconstruction or cover every file-format
edge case. Font embedding, complex-script layout, legacy image conversion,
positioned canvases and unsupported Word objects are exercised separately as
applicable in [the test suite](../../tests) and explained in the
[supported subset](../../docs/supported-subset.md).

## Observed round-trip limits

The strict DOCX export, reconstruction, and re-export reported no warnings. The
Word PDFs had the same extracted text after whitespace normalization, and the
archive restored the entry point, calculation module, and SVG byte-for-byte.
The delivery DOCX had an SVG plus PNG fallback, but its reconstructed DOCX
retained the PNG only. The exported bullet sublevel also rendered flush with
its parent. Preserve the native project when the original vector asset or
precise list indentation matters; these differences are not strict errors.
