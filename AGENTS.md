# Working on docx-typst

- Preserve the supported conversion scope in [docs/supported-subset.md](docs/supported-subset.md). Follow [the document workflow](docs/agentic-document-workflow.md) when inspecting fidelity. Report unsupported constructs rather than dropping visible content.
- Keep converter changes narrow. Add a regression test for changed behavior, then run `python -m pytest`. For CLI changes, also exercise the installed entry point in a temporary project.
- For fidelity fixes, check both directions where applicable. Separate editable content, styling, and geometry from Word pagination and soft wraps. Inspect actual Microsoft Word output when reporting Word layout.
- Keep default DOCX exports free of hidden Typst source and source-only assets. Source recovery bundles remain opt-in; do not add third-party examples or client material to this repository.
- Keep the starter resources under `src/docx_typst/templates/` in sync with the supported subset and package metadata. Keep documentation commands runnable and checked-in assets limited to what the examples use.
