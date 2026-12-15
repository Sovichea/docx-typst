# Changelog

## 0.2.0

### Changes to defaults

- DOCX exports no longer embed the Typst project by default. Keep the source
  separately for delivery. Use `--embed-source` for an internal archive when
  exact recovery of unchanged source and dependencies is required.
- `docx-typst init` writes a project-level `AGENTS.md` and initializes a local
  Git repository without creating a commit or remote. Pass `--no-git` to skip
  repository initialization.

### Conversion and fidelity

- Strict exports reject detected visible-content loss and leave an existing
  DOCX untouched when a candidate is rejected. The conversion report identifies
  the affected construct and location.
- More explicit Word page and text settings, including paragraph spacing,
  line-height rules, table insets, row heights and alignment, inherited border
  colors, and editable spacing around inline images.
- Optional font embedding and extraction for permitted fonts. Typst raw text
  honors available explicitly selected fonts, with Consolas as the fallback.
- Added agent-first adaptation guidance, a fictional inspection walkthrough,
  and a pump-station assessment documenting round-trip behavior and limitations.

## 0.1.0

Initial alpha release for the documented Word/Typst subset.

- Editable text, styles, headings, lists, tables, links, images, page setup,
  sections, headers, footers, and page-number fields.
- Native Typst artwork exported as SVG with an Office bitmap fallback;
  supported positioned covers retain editable text.
- Explicit `docx-eval` evaluation for calculated text and generated tables.
  Formulas remain in the authored source; Word receives static values.
- Embedded source and local dependencies restore exact native source from
  unchanged exports, including supported Microsoft Word save normalization.
  Word edits trigger reconstruction instead of restoring stale source.
- Deduplicated source assets, per-cell borders and insets, currency alignment,
  table justification rules, and field formatting retained across Word updates.
- Starter project, conversion reports, validation CLI, and agent skills for
  adapting existing documents or authoring compatible documents.

Word and Typst use different layout engines. Review reports and rendered pages;
unsupported features and arbitrary unannotated Typst programs are not faithfully
reconstructed. Microsoft Word is needed for Word-specific visual verification,
not for running the converter.
