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
