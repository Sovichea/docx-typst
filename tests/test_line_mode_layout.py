import json
from pathlib import Path

import typst
from PIL import Image


def test_typst_measures_distinct_word_line_layouts(tmp_path: Path) -> None:
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    Image.new("RGB", (30, 40), "#164a88").save(tmp_path / "tall.png")
    source = tmp_path / "main.typ"
    source.write_text(
        """#import "template.typ": *
#let p(mode, pts, factor, body) = docx-para(
  line-spacing-rule: mode, line-spacing-pt: pts, line-spacing: factor,
  before: 0pt, after: 0pt, body,
)
#let two = [Latin#linebreak()Latin]
#let drawing = [Latin #docx-inline-image("tall.png", width: 20pt, height: 32pt)#linebreak()Latin]
#context {
  let plain = measure(p("exact", 18pt, auto, two), width: 230pt).height
  let with-picture = measure(p("exact", 18pt, auto, drawing), width: 230pt).height
  let at-least = measure(p("at-least", 18pt, auto, drawing), width: 230pt).height
  let minimum-two = measure(p("at-least", 18pt, auto, two), width: 230pt).height
  let minimum-one = measure(p("at-least", 18pt, auto, [Latin]), width: 230pt).height
  let multiple-two = measure(p("multiple", auto, 1.3, two), width: 230pt).height
  let multiple-one = measure(p("multiple", auto, 1.3, [Latin]), width: 230pt).height
  metadata((exact: plain / 1pt, image: with-picture / 1pt, minimum: at-least / 1pt,
    minimum-pitch: (minimum-two - minimum-one) / 1pt,
    multiple-pitch: (multiple-two - multiple-one) / 1pt))
}
""",
        encoding="utf8",
    )
    actual = json.loads(typst.query(str(source), "metadata", field="value", one=True))
    assert abs(actual["exact"] - 36) < 0.05
    assert abs(actual["image"] - actual["exact"]) < 0.05
    assert actual["minimum"] > actual["image"]
    assert abs(actual["minimum-pitch"] - 18) < 0.05
    assert 16.5 < actual["multiple-pitch"] < 18.0

def test_at_least_edges_are_used_only_when_lines_fit(tmp_path: Path):
    template = Path(__file__).resolve().parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    Image.new("RGB", (20, 32), "blue").save(tmp_path / "tall.png")
    source = tmp_path / "main.typ"
    source.write_text(
        """#import "template.typ": *
#let example = [Regular words that can wrap#linebreak()Second
  #docx-inline-image("tall.png", width: 20pt, height: 32pt)
  #linebreak()Third]
#let edges = ((10pt, 3pt), (32pt, 7pt), (10pt, 3pt))
#let p(edges) = docx-para(line-spacing-rule: "at-least", line-spacing-pt: 18pt,
  word-at-least-edges: edges, before: 0pt, after: 0pt, example)
#context metadata((
  fit: measure(p(edges), width: 225pt).height / 1pt,
  narrow: measure(p(edges), width: 80pt).height / 1pt,
  fallback: measure(p(()), width: 80pt).height / 1pt,
  changed: measure(p(edges.slice(0, 2)), width: 225pt).height / 1pt,
  normal: measure(p(()), width: 225pt).height / 1pt,
))
""",
        encoding="utf8",
    )
    actual = json.loads(typst.query(str(source), "metadata", field="value", one=True))
    assert abs(actual["fit"] - 75) < 0.05
    assert actual["narrow"] == actual["fallback"]
    assert actual["changed"] == actual["normal"]

def test_multiple_explicit_lines_apply_only_text_spacing(tmp_path: Path):
    template = Path(__file__).resolve().parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    Image.new("RGB", (20, 32), "blue").save(tmp_path / "tall.png")
    source = tmp_path / "main.typ"
    source.write_text(
        """#import "template.typ": *
#let example = [Regular words that can wrap#linebreak()Second
  #docx-inline-image("tall.png", width: 20pt, height: 32pt)#linebreak()Third]
#let edges = ((10pt, 3pt, 13pt), (32pt, 7pt, 15pt), (10pt, 3pt, 13pt))
#let p(k, edges) = docx-para(line-spacing-rule: "multiple", line-spacing: k,
  word-multiple-edges: edges, before: 0pt, after: 0pt, example)
#context metadata((
  single: measure(p(1, edges), width: 225pt).height / 1pt,
  double: measure(p(2, edges), width: 225pt).height / 1pt,
  narrow: measure(p(2, edges), width: 80pt).height / 1pt,
  fallback: measure(p(2, ()), width: 80pt).height / 1pt,
  reduced: measure(p(0.8, edges), width: 225pt).height / 1pt,
  reduced-fallback: measure(p(0.8, ()), width: 225pt).height / 1pt,
))
""",
        encoding="utf8",
    )
    actual = json.loads(typst.query(str(source), "metadata", field="value", one=True))
    assert abs(actual["single"] - 65) < 0.05
    assert abs(actual["double"] - 106) < 0.05
    assert actual["narrow"] == actual["fallback"]
    assert actual["reduced"] == actual["reduced-fallback"]

def test_word_exact_baseline_preserves_the_fixed_box(tmp_path: Path):
    template = Path(__file__).resolve().parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        """#import "template.typ": *
#for pitch in (8pt, 18pt, 36pt) {
  docx-line-layout((:), "Calibri", 11pt, "regular", "normal", "exact",
    auto, auto, pitch, box => metadata((
      top: box.top / 1pt, bottom: box.bottom / 1pt, gap: box.gap / 1pt,
    )), exact-baseline: 0.8)
}
""",
        encoding="utf8",
    )
    actual = json.loads(typst.query(str(source), "metadata", field="value"))
    for pitch, box in zip((8, 18, 36), actual, strict=True):
        assert abs(box["top"] - 0.8 * pitch) < 1e-6
        assert abs(box["top"] - box["bottom"] - pitch) < 1e-6
        assert box["gap"] == 0

def test_word_block_spacing_does_not_inherit_global_gaps(tmp_path: Path):
    template = Path(__file__).resolve().parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        """#import "template.typ": *
#set page(width: 250pt, height: 150pt, margin: 20pt)
#set par(spacing: 37pt)
#let p(before, after, body) = docx-para(
  line-spacing-rule: "exact", line-spacing-pt: 18pt, word-exact-baseline: 0.8,
  word-block-spacing: true, before: before, after: after, body)
#p(0pt, 4pt)[Alpha#linebreak()#metadata(none)<b>Beta]
#p(7pt, 9pt)[Gamma#linebreak()#metadata(none)<c>Delta]
#docx-table(columns: 1, widths: (160pt,), rows: 1, cells: ([Table],), word-block-spacing: true)
#context metadata((
  boundary: (locate(<c>).position().y - locate(<b>).position().y) / 1pt,
))
""",
        encoding="utf8",
    )
    measures = json.loads(typst.query(str(source), "metadata", field="value"))[-1]
    # Query corresponding line anchors, not an inline anchor against
    # the first attachment position of a block.
    assert abs(measures["boundary"] - 43) < 0.05


def test_one_at_least_cell_line_contributes_minimum_height_to_merged_row(tmp_path: Path):
    template = Path(__file__).resolve().parents[1] / "src" / "docx_typst" / "template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        """#import "template.typ": *
#let peer(edges, content: [Single line]) = docx-para(
  line-spacing-rule: "at-least", line-spacing-pt: 20pt,
  word-at-least-edges: edges, before: 0pt, after: 0pt, content,
)
#let grid(edges) = docx-table(
  columns: (120pt, 120pt), rows: 2, merges: ((0, 0, 2, 1),),
  inset: 4pt, stroke: none, cells: ([Merged], peer(edges), [Second row]),
)
#let edges = ((10.45pt, 2.97pt),)
#let long = [Several words deliberately too wide]
#context metadata((
  single: measure(peer(edges), width: 120pt).height / 1pt,
  row-delta: (measure(grid(edges)).height - measure(grid(())).height) / 1pt,
  narrow: measure(peer(edges, content: long), width: 45pt).height / 1pt,
  fallback: measure(peer((), content: long), width: 45pt).height / 1pt,
))
""",
        encoding="utf8",
    )
    actual = json.loads(typst.query(str(source), "metadata", field="value", one=True))
    assert abs(actual["single"] - 20) < 0.05
    assert abs(actual["row-delta"]) < 0.05  # Both explicit and measured minimums now contribute.
    assert actual["narrow"] == actual["fallback"]


def test_authored_minimum_counts_first_and_last_lines(tmp_path: Path) -> None:
    template = Path(__file__).resolve().parents[1] / "src/docx_typst/template.typ"
    (tmp_path / "template.typ").write_bytes(template.read_bytes())
    source = tmp_path / "main.typ"
    source.write_text(
        '''#import "template.typ": *
#let styles = (Title: (font: "Arial", size: 29pt, bold: true),)
#let p(body, minimum) = docx-para(styles: styles, style: "Title",
  line-spacing-rule: "at-least", line-spacing-pt: minimum,
  before: 0pt, after: 0pt, body)
#context metadata((
  one: measure(p([Harbor Battery Pilot], 38pt), width: 350pt).height / 1pt,
  two: measure(p([Harbor#linebreak()Pilot], 38pt), width: 350pt).height / 1pt,
  small-minimum: measure(p([Harbor], 8pt), width: 350pt).height / 1pt,
  override: measure(p([#text(size: 33pt)[Harbor]], 55pt), width: 350pt).height / 1pt,
))''',
        encoding="utf8",
    )
    actual = json.loads(typst.query(str(source), "metadata", field="value", one=True))
    assert abs(actual["one"] - 38) < 0.05
    assert abs(actual["two"] - 76) < 0.05
    assert actual["small-minimum"] > 8
    assert abs(actual["override"] - 55) < 0.05
