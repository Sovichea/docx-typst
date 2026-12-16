// Minimal, neutral document primitives used by generated docx-typst projects.
// Import with: #import "template.typ": *
//
// The module intentionally implements a static subset. It does not evaluate
// arbitrary Word behaviour; it renders the semantic document model produced by
// docx-typst.

#let docx-spec(styles, style, seen: ()) = {
  if style == none or style not in styles or style in seen { return (:) }
  let own = styles.at(style)
  let line-keys = ("line-spacing-pt", "line-spacing", "line-spacing-rule")
  // Word paragraph styles inherit line boxes independently of their font.
  // Caption in Word's built-in style has its own single-line rule.
  if style == "Normal" or line-keys.any(key => key in own) { return own }
  if style == "Caption" { return (line-spacing: 1, line-spacing-rule: "multiple") + own }
  let parent = docx-spec(styles, own.at("based-on", default: "Normal"), seen: seen + (style,))
  let inherited = (:)
  for key in line-keys {
    if key in parent { inherited.insert(key, parent.at(key)) }
  }
  inherited + own
}

// The Word family remains explicit in the source for lossless re-export.
#let docx-font-view(word: none, render: none, body) = {
  if render != none { text(font: render, body) } else { body }
}

// Word preserves the explicit slots. The Typst preview handles Khmer
// clusters as a single match without forcing the Latin text to use them.
#let docx-script-text(
  complex-script-font: none, complex-script-size: none,
  complex-script-bold: none, complex-script-italic: none,
  complex-script-language: none, force-complex-script: false,
  body,
) = {
  let settings = (:)
  if complex-script-font != none { settings.insert("font", complex-script-font) }
  if complex-script-size != none { settings.insert("size", complex-script-size) }
  if complex-script-bold != none { settings.insert("weight", if complex-script-bold { "bold" } else { "regular" }) }
  if complex-script-italic != none { settings.insert("style", if complex-script-italic { "italic" } else { "normal" }) }
  if settings.len() == 0 { body }
  else if force-complex-script { text(..settings, body) }
  else {
    show regex("[ក-៿᧠-᧿]+"): found => text(..settings, found)
    body
  }
}

#let docx-script-style(spec, body) = docx-script-text(
  complex-script-font: spec.at("complex-script-font", default: none),
  complex-script-size: spec.at("complex-script-size", default: none),
  complex-script-bold: spec.at("complex-script-bold", default: none),
  complex-script-italic: spec.at("complex-script-italic", default: none),
  force-complex-script: spec.at("force-complex-script", default: false),
  body,
)

// Preview-only spacing. Reverse conversion reconstructs ordinary spaces,
// ignoring the visual font and fixed advance.
#let docx-preview-spaces(count, font: none, fixed: true) = {
  if not fixed {
    if font == none { text(" " * count) } else { text(font: font, " " * count) }
  } else {
    context {
      let sample = if font == none { text("\u{a0}") } else { text(font: font, "\u{a0}") }
      h(count * measure(sample).width)
    }
  }
}

#let docx-align(name) = {
  if type(name) != str { name }
  else if name == "center" { center }
  else if name == "right" { right }
  else { left }
}

#let docx-anchor(name) = {
  [#metadata(none)#label(name)]
}

#let docx-cross-ref(name, kind: "text", hyperlink: false, cached: "") = context {
  let destination = label(name)
  let targets = query(destination)
  if targets.len() == 0 { text(cached) } else {
    let value = if kind == "page" { str(counter(page).at(targets.first().location()).first()) }
                else { cached }
    if hyperlink { link(destination, text(value)) } else { text(value) }
  }
}

#let docx-anchor-link(name, body) = {
  link(label(name))[#body]
}

#let docx-page-start(n) = counter(page).update(n)
#let docx-pagebreak() = none

#let docx-leading(spec, size, line-spacing, line-spacing-pt) = {
  let multiple = if line-spacing != auto { line-spacing } else { spec.at("line-spacing", default: none) }
  let exact = if line-spacing-pt != auto { line-spacing-pt } else { spec.at("line-spacing-pt", default: none) }
  if exact != none { calc.max(0pt, exact - size * 0.7) }
  else if multiple != none { calc.max(0pt, (multiple * 1.2 - 0.7) * size) }
  else { 7pt }
}

// Word line rules are physical or font-relative modes, whereas Typst leading
// is a gap between line edges. Measure the base font instead of assuming its
// cap height is a fixed fraction of its point size.
#let docx-line-layout(spec, font, size, weight, font-style, rule, leading, multiple, points,
  render, word-metrics: none, exact-baseline: none,
) = {
  let override = if leading != auto { leading } else { spec.at("leading", default: none) }
  let target = if points != auto { points } else { spec.at("line-spacing-pt", default: none) }
  let factor = if multiple != auto { multiple } else { spec.at("line-spacing", default: none) }
  let mode = if rule != auto { rule }
    else if points != auto { "exact" }
    else if multiple != auto { "multiple" }
    else { spec.at("line-spacing-rule", default: if target != none { "exact" }
      else if factor != none { "multiple" } else { none }) }
  if override == none and word-metrics != none and (mode == "multiple" or mode == none) {
    // Physical Word single-line metrics for the verified same-font subset.
    // Word adds multiple-line slack below the baseline, including the last line.
    let upper = size * word-metrics.at(0)
    let lower = size * word-metrics.at(1)
    let pitch = (upper + lower) * if factor == none { 1 } else { factor }
    render((gap: 0pt, top: upper, bottom: -(pitch - upper)))
  } else if (override != none or mode == none or
      (mode in ("exact", "at-least") and target == none) or
      (mode == "multiple" and factor == none)) {
    let gap = if override != none { override } else { docx-leading(spec, size, multiple, points) }
    render((gap: gap, top: "cap-height", bottom: "baseline"))
  } else {
    context {
      let sample = text(font: font, size: size, weight: weight, style: font-style)[H]
      let upper = measure(text(top-edge: "ascender", bottom-edge: "baseline", sample)).height
      let lower = measure(text(top-edge: "baseline", bottom-edge: "descender", sample)).height
      let natural = upper + lower
      // Typst's ascender/descender excludes the font line gap. Use the
      // established Word single-line estimate as a floor, not a ceiling.
      let single = calc.max(natural, size * 1.2)
      if mode == "exact" {
        // Logical line box is fixed for text even if runs switch font. Typst
        // draws oversize glyphs rather than reproducing Word's clipping.
        // Use the Word fixed-box baseline for authored paragraphs as well
        // as reconstructed cells. Centering native font edges in the box
        // changes the baseline at transitions from a single-spaced caption.
        let baseline = if exact-baseline == none { 0.8 } else { exact-baseline }
        let descent = target * (1 - baseline)
        // In Word, an inline picture paints upward from the baseline but does
        // not enlarge an Exactly line. Keep its advance and painted dimensions.
        show <docx-inline-picture>: it => context {
          let width = if it.width == auto { measure(it.body).width } else { it.width }
          box(width: width, height: 0pt)[#place(bottom + left, it.body)]
        }
        render((gap: 0pt, top: target - descent, bottom: -descent))
      } else {
        // At least / Multiple use natural per-run edges so large fonts and
        // inline art can grow the line. Extra leading is based on the base
        // font; Typst does not distribute it per line the way Word does.
        let pitch = if mode == "at-least" { calc.max(target, single) } else { factor * single }
        render((gap: calc.max(0pt, pitch - natural), top: "ascender", bottom: "descender"))
      }
    }
  }
}

// Word specifies physical distances from the page edges. Typst's ascent
// and descent are relative to body boundaries, so use the full margin region
// and align the flowing story to the appropriate edge.
#let docx-header(distance, body) = align(top)[#v(distance)#body]
#let docx-footer(distance, body) = align(bottom)[#body#v(distance)]

#let docx-document(
  title: none,
  author: none,
  subject: none,
  keywords: none,
  page: (:),
  header: none,
  footer: none,
  header-distance: none,
  footer-distance: none,
  text-defaults: (:),
  paragraph-defaults: (:),
  styles: (:),
  word-compatibility-mode: none,
  body,
) = {
  let metadata = (:)
  if title != none { metadata.insert("title", title) }
  if author != none { metadata.insert("author", author) }
  set document(..metadata)
  let page-settings = page
  if header != none {
    page-settings.insert("header-ascent", if header-distance == none { page.at("header-ascent", default: 30%) } else { 0pt })
    page-settings.insert("header", if header-distance == none { header } else { docx-header(header-distance, header) })
  }
  if footer != none {
    page-settings.insert("footer-descent", if footer-distance == none { page.at("footer-descent", default: 30%) } else { 0pt })
    page-settings.insert("footer", if footer-distance == none { footer } else { docx-footer(footer-distance, footer) })
  }
  set std.page(..page-settings)
  set footnote.entry(indent: 0pt)
  // Stable compatibility baseline. Resolved Word styles still override it
  // inside docx-para/docx-heading; don't inherit caller or compiler defaults.
  let text-baseline = (font: "Calibri", size: 11pt, fill: black, weight: "regular", style: "normal",
    fallback: true, tracking: 0pt, kerning: true, hyphenate: auto,
    top-edge: "cap-height", bottom-edge: "baseline")
  let paragraph-baseline = (leading: 7pt, spacing: 13.2pt, justify: false, linebreaks: auto,
    first-line-indent: 0pt, hanging-indent: 0pt)
  set text(..(text-baseline + text-defaults))
  set par(..(paragraph-baseline + paragraph-defaults))
  show heading: set block(above: 0pt, below: 0pt)
  if "Footnote Text" in styles {
    let note = docx-spec(styles, "Normal") + styles.at("Footnote Text")
    show footnote.entry: set text(
      font: note.at("typst-font", default: note.at("font", default: "Calibri")),
      size: note.at("size", default: 10pt),
      weight: note.at("weight", default: if note.at("bold", default: false) { "bold" } else { "regular" }),
      style: if note.at("italic", default: false) { "italic" } else { "normal" },
      fill: note.at("fill", default: black),
    )
    body
  } else { body }
}

// Use Word face metrics for supported table lines. Retain the ordinary
// flowing paragraph whenever an explicit line no longer fits its width.
#let docx-explicit-lines(body, align-name, edges, target: none, factor: none, script-style: (:)) = layout(region => {
  let lines = ([],)
  let pieces = if body.func() == [].func() { body.children } else { (body,) }
  for piece in pieces {
    if piece.func() == linebreak { lines.push([]) }
    else { lines.last() += piece }
  }
  if lines.len() != edges.len() or lines.any(line => measure(line).width > region.width) {
    std.align(docx-align(align-name), docx-script-style(script-style, body))
  } else {
    stack(dir: ttb, spacing: 0pt, ..lines.zip(edges).map(((line, edge)) => {
      let (asc, desc) = (edge.at(0), edge.at(1))
      // At least pads the top of the line. Multiple adds space below the
      // baseline (including the last line), based on text, not drawing height.
      let upper = if target != none { calc.max(asc, target - desc) } else { asc }
      let lower = if factor != none { desc + (factor - 1) * edge.at(2) } else { desc }
      std.align(docx-align(align-name), text(top-edge: upper, bottom-edge: -lower, docx-script-style(script-style, line)))
    }))
  }
})

// An authored Typst paragraph may not carry measured Word font edges.
// For unwrapped explicit lines, measure actual styled runs so the minimum
// is applied to first/last lines too, without shrinking tall text or art.
#let docx-minimum-lines(body, align-name, target) = layout(region => {
  let lines = ([],)
  let pieces = if body.func() == [].func() { body.children } else { (body,) }
  for piece in pieces {
    if piece.func() == linebreak { lines.push([]) }
    else { lines.last() += piece }
  }
  let plain(piece) = (piece.func() in (text, linebreak) or
    (piece.has("styles") and piece.has("child") and piece.child.func() == text))
  if pieces.any(piece => not plain(piece)) or lines.any(line => measure(line).width > region.width) {
    std.align(docx-align(align-name), body)
  } else {
    stack(dir: ttb, spacing: 0pt, ..lines.map(line => {
      let asc = measure(text(top-edge: "ascender", bottom-edge: "baseline", line)).height
      let desc = measure(text(top-edge: "baseline", bottom-edge: "descender", line)).height
      std.align(docx-align(align-name), text(top-edge: calc.max(asc, target - desc), bottom-edge: -desc, line))
    }))
  }
})

// A semantic inline marker survives Word conversion; layout measures the
// adjacent segment instead of substituting a fixed-width gap for the stop.
#let docx-tab() = metadata("docx-paragraph-tab")

#let docx-layout-tabs(body, stops) = {
  if stops.len() == 0 { body } else {
    let stops = stops.sorted(key: stop => stop.first())
    let pieces = if body.has("children") { body.children } else { (body,) }
    let lines = ()
    let segments = ()
    let segment = []
    for piece in pieces {
      if piece.func() == metadata and piece.value == "docx-paragraph-tab" {
        segments.push(segment)
        segment = []
      } else if piece.func() == linebreak {
        segments.push(segment)
        lines.push(segments)
        segments = ()
        segment = []
      } else {
        segment += piece
      }
    }
    segments.push(segment)
    lines.push(segments)
    if lines.all(line => line.len() == 1) { body } else {
      context {
        let converted = ()
        for line in lines {
          let line-body = line.first()
          let cursor = measure(line-body).width
          for part in line.slice(1) {
            let width = measure(part).width
            let stop = stops.find(s => s.at(0) > cursor)
            let target = if stop == none { (calc.floor(cursor / 36pt) + 1) * 36pt }
              else if stop.at(1) == "right" { stop.at(0) - width }
              else if stop.at(1) == "center" { stop.at(0) - width / 2 }
              else { stop.at(0) }
            let start = calc.max(cursor, target)
            let gap = start - cursor
            let advance = if stop != none and stop.at(2, default: none) == "dot" and gap > 0pt {
              let pitch = measure[.].width
              let count = if pitch > 0pt { int(calc.max(0, calc.floor(gap / pitch) - 1)) } else { 0 }
              let dots = text("." * count)
              box(width: gap, h((gap - measure(dots).width) / 2) + dots)
            } else {
              h(gap)
            }
            line-body += advance + part
            cursor = start + width
          }
          converted.push(line-body)
        }
        converted.join(linebreak())
      }
    }
  }
}

#let docx-para(
  styles: (:),
  style: "Normal",
  align: auto,
  before: auto,
  after: auto,
  leading: auto,
  line-spacing: auto,
  line-spacing-pt: auto,
  line-spacing-rule: auto,
  word-line-metrics: none,
  word-block-spacing: auto,
  word-exact-baseline: none,
  word-at-least-edges: (),
  word-multiple-edges: (),
  word-cell-start: false,
  left-indent: auto,
  right-indent: auto,
  first-line-indent: auto,
  keep-with-next: auto,
  keep-lines: auto,
  page-break-before: auto,
  bookmarks: (),
  native-cap-height: auto,
  tab-stops: (),
  footnote-first: false,
  body,
) = {
  let spec = docx-spec(styles, style)
  let font = spec.at("typst-font", default: spec.at("font", default: "Calibri"))
  let size = spec.at("size", default: 11pt)
  let fill = spec.at("fill", default: black)
  let weight = spec.at("weight", default: if spec.at("bold", default: false) { "bold" } else { "regular" })
  let font-style = if spec.at("italic", default: false) { "italic" } else { "normal" }
  let tracking = spec.at("tracking", default: 0pt)
  let align-name = if align != auto { align } else { spec.at("align", default: "left") }
  let before-value = if before != auto { before } else { spec.at("before", default: 0pt) }
  let after-value = if after != auto { after } else { spec.at("after", default: 8pt) }
  let left-value = if left-indent != auto { left-indent } else { spec.at("left-indent", default: 0pt) }
  let right-value = if right-indent != auto { right-indent } else { spec.at("right-indent", default: 0pt) }
  let first-value = if first-line-indent != auto { first-line-indent } else { spec.at("first-line-indent", default: 0pt) }
  // A declared Word style owns its paragraph edges. Do not stack a
  // separate Typst default paragraph gap on top of its before/after.
  let word-block-spacing = if word-block-spacing != auto { word-block-spacing }
    else { style in styles and not word-cell-start }
  let justify = spec.at("justify", default: false) or align-name == "justify"
  let break-before = if page-break-before != auto { page-break-before } else { spec.at("page-break-before", default: false) }
  let sticky = if keep-with-next != auto { keep-with-next } else { spec.at("keep-with-next", default: false) }
  let unbreakable = if keep-lines != auto { keep-lines } else { spec.at("keep-lines", default: false) }
  if break-before { pagebreak(weak: true) }
  docx-line-layout(spec, font, size, weight, font-style, line-spacing-rule, leading, line-spacing, line-spacing-pt, geometry => {
    set text(font: font, size: size, fill: fill, weight: weight, style: font-style, tracking: tracking, top-edge: geometry.top, bottom-edge: geometry.bottom)
    let hanging = calc.max(0pt, -first-value)
    let content = docx-script-style(spec, docx-layout-tabs(body, tab-stops))
    if content == [] { content = text("\u{200B}") }
    if spec.at("underline", default: false) { content = underline(content) }
    if spec.at("strike", default: false) { content = strike(content) }
    if spec.at("small-caps", default: false) { content = smallcaps(content) }
    if spec.at("all-caps", default: false) { content = upper(content) }
    if bookmarks.len() > 0 {
      for name in bookmarks { docx-anchor(name) }
    }
    // Word places the note number and the first text on the same line.
    // Only use inline flow for standard geometry; preserve explicit
    // nonstandard paragraph alignment/indents through the block path.
    if (footnote-first and left-value == 0pt and right-value == 0pt and first-value == 0pt
      and align-name == "left" and before-value == 0pt and not break-before) {
      text("\u{a0}") + content
    } else {
      set par(justify: justify, leading: geometry.gap,
        first-line-indent: (amount: calc.max(0pt, first-value), all: true), hanging-indent: hanging)
      if not word-block-spacing and before-value > 0pt { v(before-value, weak: not word-cell-start) }
      block(
        sticky: sticky,
        breakable: not unbreakable,
        width: 100%,
        ..(if word-block-spacing { (above: before-value, below: after-value) } else { (:) }),
      )[
        #pad(left: left-value - hanging, right: right-value)[
          #let mode = if line-spacing-rule != auto { line-spacing-rule } else { spec.at("line-spacing-rule", default: none) }
          #let target = if line-spacing-pt != auto { line-spacing-pt } else { spec.at("line-spacing-pt", default: none) }
          #let factor = if line-spacing != auto { line-spacing } else { spec.at("line-spacing", default: none) }
          #let use-edges = not justify and first-value == 0pt and leading == auto and spec.at("leading", default: none) == none
          #let covered-text = not ("underline", "strike", "small-caps", "all-caps").any(key => spec.at(key, default: false))
          #if use-edges and covered-text and word-at-least-edges.len() > 0 and mode == "at-least" and target != none {
            docx-explicit-lines(docx-layout-tabs(body, tab-stops), align-name, word-at-least-edges, target: target, script-style: spec)
          } else if use-edges and mode == "at-least" and target != none {
            docx-minimum-lines(content, align-name, target)
          } else if (use-edges and covered-text and word-multiple-edges.len() > 0 and mode == "multiple" and factor != none and factor >= 1) {
            docx-explicit-lines(docx-layout-tabs(body, tab-stops), align-name, word-multiple-edges, factor: factor, script-style: spec)
          } else { std.align(docx-align(align-name), content) }
        ]
      ]
      if not word-block-spacing and after-value > 0pt { v(after-value) }
    }
  }, word-metrics: word-line-metrics, exact-baseline: word-exact-baseline)
}

#let docx-heading(
  styles: (:),
  level: 1,
  style: none,
  align: auto,
  before: auto,
  after: auto,
  leading: auto,
  line-spacing: auto,
  line-spacing-pt: auto,
  line-spacing-rule: auto,
  word-line-metrics: none,
  word-cell-start: false,
  left-indent: auto,
  right-indent: auto,
  first-line-indent: auto,
  keep-with-next: auto,
  keep-lines: auto,
  page-break-before: auto,
  bookmarks: (),
  tab-stops: (),
  body,
) = {
  let spec = docx-spec(styles, style)
  let font = spec.at("typst-font", default: spec.at("font", default: "Calibri Light"))
  let size = spec.at("size", default: (11pt + level * 2pt))
  let fill = spec.at("fill", default: black)
  let weight = spec.at("weight", default: if spec.at("bold", default: true) { "bold" } else { "regular" })
  let font-style = if spec.at("italic", default: false) { "italic" } else { "normal" }
  let tracking = spec.at("tracking", default: 0pt)
  let align-name = if align != auto { align } else { spec.at("align", default: "left") }
  let before-value = if before != auto { before } else { spec.at("before", default: 12pt) }
  let after-value = if after != auto { after } else { spec.at("after", default: 6pt) }
  let left-value = if left-indent != auto { left-indent } else { spec.at("left-indent", default: 0pt) }
  let right-value = if right-indent != auto { right-indent } else { spec.at("right-indent", default: 0pt) }
  let break-before = if page-break-before != auto { page-break-before } else { spec.at("page-break-before", default: false) }
  if break-before { pagebreak(weak: true) }
  if bookmarks.len() > 0 {
    for name in bookmarks { docx-anchor(name) }
  }
  let first-value = if first-line-indent != auto { first-line-indent } else { spec.at("first-line-indent", default: 0pt) }
  let hanging = calc.max(0pt, -first-value)
  let sticky = if keep-with-next != auto { keep-with-next } else { spec.at("keep-with-next", default: true) }
  let unbreakable = if keep-lines != auto { keep-lines } else { spec.at("keep-lines", default: false) }
  docx-line-layout(spec, font, size, weight, font-style, line-spacing-rule, leading, line-spacing, line-spacing-pt, geometry => {
    set par(leading: geometry.gap, first-line-indent: (amount: calc.max(0pt, first-value), all: true), hanging-indent: hanging)
    let heading-body = heading(level: level, outlined: true, bookmarked: true, {
      set text(font: font, size: size, fill: fill, weight: weight, style: font-style, tracking: tracking, top-edge: geometry.top, bottom-edge: geometry.bottom)
      docx-script-style(spec, docx-layout-tabs(body, tab-stops))
    })
    if before-value > 0pt { v(before-value, weak: not word-cell-start) }
    block(sticky: sticky, breakable: not unbreakable)[
      #pad(left: left-value - hanging, right: right-value)[
        #std.align(docx-align(align-name))[#heading-body]
      ]
    ]
    if after-value > 0pt { v(after-value) }
  }, word-metrics: word-line-metrics)
}

#let docx-item(
  styles: (:),
  kind: "bullet",
  level: 0,
  style: "List Bullet",
  marker: auto,
  num-id: none,
  before: auto,
  after: auto,
  leading: auto,
  line-spacing: auto,
  line-spacing-pt: auto,
  line-spacing-rule: auto,
  word-line-metrics: none,
  word-cell-start: false,
  left-indent: auto,
  first-line-indent: auto,
  gutter: 4pt,
  tab-stops: (),
  body,
) = {
  let spec = docx-spec(styles, style)
  let font = spec.at("typst-font", default: spec.at("font", default: "Calibri"))
  let size = spec.at("size", default: 11pt)
  let fill = spec.at("fill", default: black)
  let weight = spec.at("weight", default: if spec.at("bold", default: false) { "bold" } else { "regular" })
  let font-style = if spec.at("italic", default: false) { "italic" } else { "normal" }
  let tracking = spec.at("tracking", default: 0pt)
  let before-value = if before != auto { before } else { spec.at("before", default: 0pt) }
  let after-value = if after != auto { after } else { spec.at("after", default: 0pt) }
  let mark = if marker == auto {
    if kind == "number" { "1." } else { "\u{2022}" }
  } else { marker }
  let left-value = if left-indent != auto { left-indent } else { level * 18pt }
  let hanging-value = if first-line-indent != auto and first-line-indent < 0pt {
    -first-line-indent
  } else { 18pt }
  let marker-column = calc.max(0pt, left-value - hanging-value)
  docx-line-layout(spec, font, size, weight, font-style, line-spacing-rule, leading, line-spacing, line-spacing-pt, geometry => {
    set text(font: font, size: size, fill: fill, weight: weight, style: font-style, tracking: tracking, top-edge: geometry.top, bottom-edge: geometry.bottom)
    set par(leading: geometry.gap)
    if before-value > 0pt { v(before-value, weak: not word-cell-start) }
    block(width: 100%)[
      #pad(left: marker-column)[
        #grid(
          columns: (hanging-value, 1fr),
          align: (right, left),
          gutter: gutter,
          text[#mark],
          docx-script-style(spec, docx-layout-tabs(body, tab-stops)),
        )
      ]
    ]
    if after-value > 0pt { v(after-value) }
  }, word-metrics: word-line-metrics)
}

// An outline entry owns its formatting. In particular, strip the heading
// container's style, rather than inheriting the title's font and colour.
#let docx-outline-entry-style(styles, name, level) = {
  let normal = docx-spec(styles, "Normal")
  let entry = (:)
  let key = styles.keys().find(k => lower(k) == lower(name))
  if key != none { entry = styles.at(key) }
  let size = entry.at("size", default: normal.at("size", default: text.size))
  (
    font: normal.at("typst-font", default: normal.at("font", default: text.font)),
    size: size,
    fill: normal.at("fill", default: black),
    bold: false, italic: false,
    before: 0pt, after: 0pt, left-indent: (level - 1) * 11pt,
    right-indent: 0pt, first-line-indent: 0pt,
    line-spacing-rule: "exact", line-spacing-pt: calc.max(16pt, size * 1.4),
  ) + entry
}

#let docx-outline-unstyle(body) = {
  let plain = body
  while plain.has("child") and plain.has("styles") { plain = plain.child }
  plain
}

#let docx-generated-list(styles: (:), kind: "contents", depth: 3) = {
  let target = if kind == "contents" { heading } else {
    figure.where(kind: if kind == "figures" { "docx-figure" } else { "docx-table" })
  }
  show outline.entry: it => context {
    let level = if kind == "contents" { it.level } else { 1 }
    let name = if kind == "contents" { "TOC " + str(level) } else { "Table of Figures" }
    let spec = docx-outline-entry-style(styles, name, level)
    let font = spec.at("typst-font", default: spec.font)
    let weight = spec.at("weight", default: if spec.bold { "bold" } else { "regular" })
    let font-style = if spec.italic { "italic" } else { "normal" }
    let body = docx-outline-unstyle(it.body())
    let prefix = it.prefix()
    let sep = if it.element.func() == figure { it.element.caption.separator } else { [ ] }
    let label = if prefix == none { body } else { prefix + sep + body }
    let entry = label + box(width: 1fr, repeat[.]) + it.page()
    docx-line-layout(spec, font, spec.size, weight, font-style, auto, auto, auto, auto, geometry => {
      set text(font: font, size: spec.size, weight: weight, style: font-style, fill: spec.fill,
        tracking: spec.at("tracking", default: 0pt), top-edge: geometry.top, bottom-edge: geometry.bottom)
      set par(leading: geometry.gap, first-line-indent: (amount: calc.max(0pt, spec.first-line-indent), all: true),
        hanging-indent: calc.max(0pt, -spec.first-line-indent))
      block(width: 100%, above: spec.before, below: spec.after,
        pad(left: spec.left-indent, right: spec.right-indent,
          link(it.element.location(), docx-script-style(spec, entry))))
    }, exact-baseline: 0.8)
  }
  outline(title: none, target: target, depth: depth, indent: 0pt)
  // Word leaves an empty paragraph holding the close of the native field.
  // Its style deliberately keeps the line to one point.
  v(1pt)
}

#let docx-caption(styles: (:), style: "Caption", kind: "figure", separator: ". ", bookmarks: (), body, ..args) = {
  for name in bookmarks { docx-anchor(name) }
  let spec = docx-spec(styles, style)
  let label = if kind == "table" { [Table] } else { [Figure] }
  let align-name = args.named().at("align", default: spec.at("align", default: "left"))
  let font = spec.at("typst-font", default: spec.at("font", default: "Calibri"))
  let size = spec.at("size", default: 11pt)
  let weight = spec.at("weight", default: if spec.at("bold", default: false) { "bold" } else { "regular" })
  let font-style = if spec.at("italic", default: false) { "italic" } else { "normal" }
  let named = args.named()
  let before = named.at("before", default: spec.at("before", default: 0pt))
  let after = named.at("after", default: spec.at("after", default: 8pt))
  let sticky = named.at("keep-with-next", default: spec.at("keep-with-next", default: false))
  docx-line-layout(spec, font, size, weight, font-style,
    named.at("line-spacing-rule", default: auto), named.at("leading", default: auto),
    named.at("line-spacing", default: auto), named.at("line-spacing-pt", default: auto), geometry => {
    set text(font: font, size: size, fill: spec.at("fill", default: black),
      weight: weight, style: font-style, tracking: spec.at("tracking", default: 0pt),
      top-edge: geometry.top, bottom-edge: geometry.bottom)
    set par(leading: geometry.gap)
    show figure: set std.align(docx-align(align-name))
    show figure: set block(above: 0pt, below: 0pt)
    block(width: 100%, above: before, below: after, sticky: sticky,
      figure([], kind: "docx-" + kind, supplement: label, gap: 0pt,
        caption: figure.caption(separator: separator, docx-script-style(spec, body))))
  })
}

#let docx-inline-image(path, width: auto, height: auto, alt: none, fit: "cover") = {
  [#box(width: width, image(path, width: width, height: height, alt: alt, fit: fit))<docx-inline-picture>]
}

#let docx-image(
  path,
  width: auto,
  height: auto,
  alt: none,
  align: center,
  caption: none,
  fit: "cover",
  before: auto,
  after: auto,
  left-indent: 0pt,
  right-indent: 0pt,
  first-line-indent: 0pt,
  keep-with-next: auto,
) = {
  let picture = image(path, width: width, height: height, alt: alt, fit: fit)
  let artwork = if caption != none { figure(picture, caption: caption) } else { picture }
  let placement = std.align(docx-align(align), artwork)
  let sticky = if keep-with-next == auto { caption != none } else { keep-with-next }
  if before == auto and after == auto and left-indent == 0pt and right-indent == 0pt and first-line-indent == 0pt and not sticky {
    placement
  } else {
    let gaps = (:)
    if before != auto { gaps.insert("above", before) }
    if after != auto { gaps.insert("below", after) }
    block(width: 100%, sticky: sticky, ..gaps,
      pad(left: left-indent + first-line-indent, right: right-indent, placement))
  }
}

#let docx-unsupported-image(alt, detail: none) = {
  box(
    width: 100%,
    height: 48pt,
    fill: luma(238),
    stroke: 0.5pt + luma(190),
    radius: 2pt,
  )[
    #align(center + horizon)[
      #text(size: 8pt, fill: luma(90))[Unsupported image: #alt]
    ]
  ]
}

#let docx-code(text, language: none, style: none) = {
  let args = (block: true)
  if language != none { args.insert("lang", language) }
  raw(text, ..args)
}

#let docx-math(text) = {
  text(font: "New Computer Modern Math")[#text]
}

#let docx-table(
  columns: 1,
  rows: auto,
  widths: auto,
  header-rows: 0,
  merges: (),
  fills: (),
  cell-insets: (),
  continuation-insets: (),
  cell-borders: (),
  cell-aligns: (),
  cell-no-wrap: (),
  borders: (:),
  native-text-bounds: true,
  word-row-insets: false,
  word-block-spacing: false,
  before: auto,
  after: auto,
  text-style: none,
  valigns: (),
  keep-together: false,
  style: none,
  align: "left",
  word-indent: none,
  word-style-indent: 0pt,
  word-anchor: none,
  stroke: 0.5pt + luma(180),
  inset: 5pt,
  cells: (),
) = {
  let ncols = if type(columns) == int { columns } else { columns.len() }
  let cols = if widths == auto { columns } else { widths }
  let nrows = if rows == auto { calc.ceil(cells.len() / ncols) } else { rows }
  let merge-map = (:)
  let covered = (:)
  let fill-map = (:)
  for item in fills {
    fill-map.insert(str(item.at(0)) + ":" + str(item.at(1)), item.at(2))
  }
  let inset-map = (:)
  for item in cell-insets {
    inset-map.insert(str(item.at(0)) + ":" + str(item.at(1)), item.at(2))
  }
  let continuation-map = (:)
  for item in continuation-insets {
    continuation-map.insert(str(item.at(0)) + ":" + str(item.at(1)), item.at(2))
  }
  let valign-map = (:)
  let border-map = (:)
  let align-map = (:)
  for item in cell-borders { border-map.insert(str(item.at(0)) + ":" + str(item.at(1)), item.at(2)) }
  for item in cell-aligns { align-map.insert(str(item.at(0)) + ":" + str(item.at(1)), item.at(2)) }
  for item in valigns {
    valign-map.insert(str(item.at(0)) + ":" + str(item.at(1)), item.at(2))
  }
  for m in merges {
    let row = m.at(0)
    let col = m.at(1)
    let rowspan = m.at(2)
    let colspan = m.at(3)
    merge-map.insert(str(row) + ":" + str(col), (rowspan, colspan))
    for r in range(row, row + rowspan) {
      for c in range(col, col + colspan) {
        if r != row or c != col {
          covered.insert(str(r) + ":" + str(c), true)
        }
      }
    }
  }
  let resolve-inset = value => if type(value) == dictionary {
    (top: value.at("top", default: value.at("y", default: value.at("rest", default: 0pt))),
     bottom: value.at("bottom", default: value.at("y", default: value.at("rest", default: 0pt))),
     left: value.at("left", default: value.at("x", default: value.at("rest", default: 0pt))),
     right: value.at("right", default: value.at("x", default: value.at("rest", default: 0pt))))
  } else { (top: value, bottom: value, left: value, right: value) }
  let defaults = resolve-inset(inset)
  let cell-insets-at = key => {
    let override = inset-map.at(key, default: (:))
    if type(override) == dictionary { defaults + override } else { resolve-inset(override) }
  }
  // Word sizes each physical row from its own cell pieces. A spanning
  // cell then aligns against the first and last bands of its rectangle.
  // Its top, bottom, and continuation overrides remain separately editable.
  let top-bands = (0pt,) * nrows
  let bottom-bands = (0pt,) * nrows
  if word-row-insets {
    for r in range(0, nrows) {
      for c in range(0, ncols) {
        let key = str(r) + ":" + str(c)
        if key in covered { continue }
        let last = calc.min(nrows, r + merge-map.at(key, default: (1, 1)).at(0))
        for i in range(r, last) {
          let piece = str(i) + ":" + str(c)
          let margins = if i == r { cell-insets-at(key) }
            else { defaults + continuation-map.at(piece, default: (:)) }
          top-bands.at(i) = calc.max(top-bands.at(i), margins.top)
          bottom-bands.at(i) = calc.max(bottom-bands.at(i), margins.bottom)
        }
      }
    }
  }
  let rows = ()
  let index = 0
  for r in range(0, nrows) {
    let row-cells = ()
    for c in range(0, ncols) {
      let key = str(r) + ":" + str(c)
      if key in covered { continue }
      if index >= cells.len() { break }
      let cell = cells.at(index)
      index += 1
      let span = merge-map.at(key, default: (1, 1))
      let fill = fill-map.at(key, default: none)
      let valign = valign-map.at(key, default: "top")
      let cell-body = if valign == "center" { std.align(horizon, cell) }
        else if valign == "bottom" { std.align(bottom, cell) }
        else { cell }
      let cell-stroke = if borders.len() == 0 { stroke } else {
        (top: borders.at(if r == 0 { "top" } else { "insideH" }, default: stroke),
         bottom: borders.at(if r + span.at(0) == nrows { "bottom" } else { "insideH" }, default: stroke),
         left: borders.at(if c == 0 { "left" } else { "insideV" }, default: stroke),
         right: borders.at(if c + span.at(1) == ncols { "right" } else { "insideV" }, default: stroke))
      }
      cell-stroke = border-map.at(key, default: cell-stroke)
      let cell-align = docx-align(align-map.at(key, default: align))
      let cell-inset = if word-row-insets {
        let resolved = cell-insets-at(key)
        // Word sizes from the inside border; Typst's grid uses border centers.
        let half-width = edge => {
          let boundary = if type(cell-stroke) == dictionary { cell-stroke.at(edge, default: none) }
            else { cell-stroke }
          if type(boundary) == type(0.5pt + black) { (if boundary.thickness == auto { 0.5pt } else { boundary.thickness }) / 2 }
          else if type(boundary) == length { boundary / 2 } else { 0pt }
        }
        let last = calc.min(nrows, r + span.at(0)) - 1
        resolved + (top: top-bands.at(r) + half-width("top"),
                    bottom: bottom-bands.at(last) + half-width("bottom"))
      } else { inset-map.at(key, default: inset) }
      let cell-fill = if fill == none { none } else if type(fill) == color { fill } else { rgb(fill) }
      if span.at(0) > 1 or span.at(1) > 1 {
        row-cells.push(table.cell(
          rowspan: span.at(0),
          colspan: span.at(1),
          fill: cell-fill,
          stroke: cell-stroke,
          inset: cell-inset,
          align: cell-align,
        )[#cell-body])
      } else {
        row-cells.push(table.cell(fill: cell-fill, stroke: cell-stroke, inset: cell-inset, align: cell-align)[#cell-body])
      }
    }
    rows.push(row-cells)
  }
  let header = ()
  let body = ()
  for (i, row) in rows.enumerate() {
    if i < header-rows { header = header + row } else { body = body + row }
  }
  let all = if header.len() > 0 {
    (table.header(repeat: true, ..header),) + body
  } else { body }
  let result = table(columns: cols, stroke: stroke, inset: inset, ..all)
  let placed = if word-anchor == none { result } else {
    let inset-left = if word-anchor == "text" { cell-insets-at("0:0").left } else { 0pt }
    let indent = if word-indent == none { word-style-indent } else { word-indent }
    let dx = if align == "center" { 0pt } else if align == "right" { inset-left } else { indent - inset-left }
    // Offset the frame, not the inner table width or its cell margins.
    pad(left: dx, right: -dx, std.align(docx-align(align), result))
  }
  if word-block-spacing or before != auto or after != auto {
    block(above: if before != auto { before } else { 0pt },
      below: if after != auto { after } else { 0pt }, breakable: not keep-together, placed)
  }
  else if keep-together { block(breakable: false, placed) } else { placed }
}

#let docx-page-number() = context counter(page).display()

#let docx-page-count() = context {
  let total = counter(page).final().first()
  [#total]
}

#let docx-page-number-padded() = context {
  let current = counter(page).get().first()
  [#(if current < 10 { "0" + str(current) } else { str(current) })]
}

#let docx-page-count-padded() = context {
  let total = counter(page).final().first()
  [#(if total < 10 { "0" + str(total) } else { str(total) })]
}

#let docx-field(name) = {
  [#name]
}

#let docx-allcaps(body) = upper(body)

#let docx-static(path: none, width: 100%, height: auto, format: "png", style-context: none, container-width: none, body) = {
  if path != none {
    image(path, width: width, height: height)
  } else {
    body
  }
}

// Page artwork stays native in Typst. Position dimensions describe its Word frame;
// the body retains its original Typst layout and typography.
#let docx-canvas(id: "canvas", width: 210mm, height: 297mm, body) = {
  block(width: width, height: height, clip: true, body)
}

#let docx-position(dx: 0pt, dy: 0pt, width: 100pt, height: 100pt,
  style: none, align: "left", body) = {
  place(top + left, dx: dx, dy: dy, body)
}

#let docx-rule(width: 38pt, height: 3pt, fill: black, before: 0pt, word-before: auto, after: 10pt, word-after: auto) = {
  block(above: before, below: after, height: height, breakable: false,
    rect(width: width, height: height, fill: fill, stroke: none))
}

#let docx-panel(fill: rgb("#FFF9E7"), inset: 10pt, radius: 5pt, stroke: none, body) = {
  block(fill: fill, inset: inset, radius: radius, stroke: stroke, width: 100%, body)
}

#let docx-unsupported(kind, detail: "") = {
  block(
    width: 100%,
    fill: luma(248),
    stroke: 0.5pt + luma(200),
    inset: 6pt,
  )[
    #text(size: 8pt, fill: luma(90))[Unsupported content: #kind #detail]
  ]
}



// Native spacing may need a different Word gap because of its line boxes.
#let docx-space(amount, word: auto) = v(amount)


// Evaluate with Typst at export time; the authored formulas remain untouched.
#let docx-settings(..settings) = none
#let docx-money(amount, symbol: "$") = grid(columns: (auto, 1fr), [#symbol], align(right)[#amount])
#let _docx-resolve(value, x, y) = {
  if type(value) == function { value(x, y) }
  else if type(value) == array and value.len() > 0 { value.at(calc.rem(x, value.len())) }
  else { value }
}
#let _docx-data(value) = {
  if type(value) != content { return (kind: "text", text: str(value)) }
  let name = repr(value.func())
  let fields = value.fields()
  if name in ("text", "symbol") { return (kind: "text", text: fields.at("text", default: "")) }
  if name in ("space", "linebreak", "parbreak") { return (kind: name) }
  if name == "v" { return (kind: "v", amount: repr(fields.amount)) }
  if name == "smartquote" { return (kind: "text", text: if fields.at("double", default: true) { "\"" } else { "â€™" }) }
  if name in ("table", "grid") {
    let columns = fields.at("columns", default: 1)
    if type(columns) == int { columns = range(columns).map(_ => 1fr) }
    let ncols = columns.len()
    let children = ()
    let header-cells = 0
    for child in fields.children {
      if repr(child.func()) == "header" {
        children += child.children
        header-cells += child.children.len()
      } else { children.push(child) }
    }
    let row = 0
    let col = 0
    let occupied = (:)
    let cells = ()
    let auto-widths = range(ncols).map(_ => 0pt)
    for child in children {
      while str(row) + ":" + str(col) in occupied {
        col += 1
        if col >= ncols { row += 1; col = 0 }
      }
      let cell = child.fields()
      let rowspan = cell.at("rowspan", default: 1)
      let colspan = cell.at("colspan", default: 1)
      let fill = _docx-resolve(cell.at("fill", default: fields.at("fill", default: none)), col, row)
      let stroke = _docx-resolve(cell.at("stroke", default: fields.at("stroke", default: if name == "grid" { none } else { 0.5pt })), col, row)
      let inherited = _docx-resolve(fields.at("inset", default: if name == "grid" { 0pt } else { 5pt }), col, row)
      let inset = _docx-resolve(cell.at("inset", default: inherited), col, row)
      let edge-inset(value, edge, axis, default) = if type(value) == dictionary {
        value.at(edge, default: value.at(axis, default: value.at("rest", default: default)))
      } else { value }
      let resolved(edge, axis) = edge-inset(inset, edge, axis, edge-inset(inherited, edge, axis, 0pt))
      let alignment = _docx-resolve(cell.at("align", default: fields.at("align", default: left)), col, row)
      if columns.at(col) == auto and colspan == 1 {
        let padding = resolved("left", "x") + resolved("right", "x")
        auto-widths.at(col) = calc.max(auto-widths.at(col), measure(cell.body).width + padding)
      }
      let edges = (:)
      if type(stroke) == dictionary {
        for (key, paint) in stroke { edges.insert(key, repr(paint)) }
      } else {
        for key in ("top", "bottom", "left", "right") { edges.insert(key, repr(stroke)) }
      }
      let insets = (
        top: repr(resolved("top", "y")), bottom: repr(resolved("bottom", "y")),
        left: repr(resolved("left", "x")), right: repr(resolved("right", "x")),
      )
      cells.push((row: row, col: col, rowspan: rowspan, colspan: colspan,
        body: _docx-data(cell.body), fill: repr(fill), borders: edges, insets: insets, align: repr(alignment)))
      for r in range(row, row + rowspan) {
        for c in range(col, col + colspan) { occupied.insert(str(r) + ":" + str(c), true) }
      }
    }
    // Allow Word border clearance and its end-of-cell marker at auto edges.
    let widths = columns.enumerate().map(((i, width)) => repr(if width == auto { auto-widths.at(i) + 2pt } else { width }))
    return (kind: name, columns: widths, auto-columns: columns.enumerate().filter(((i, width)) => width == auto).map(((i, width)) => i), cells: cells, header-rows: calc.ceil(header-cells / ncols),
      column-gutter: repr(fields.at("column-gutter", default: 0pt)), row-gutter: repr(fields.at("row-gutter", default: 0pt)))
  }
  let result = (kind: name)
  if "children" in fields { result.insert("children", fields.children.map(_docx-data)) }
  if "body" in fields { result.insert("body", _docx-data(fields.body)) }
  if "child" in fields { result.insert("body", _docx-data(fields.child)) }
  if "alignment" in fields { result.insert("align", repr(fields.alignment)) }
  if "dest" in fields { result.insert("dest", fields.dest) }
  if name == "styled" { result.insert("unsupported", "styled content requires explicit structured text formatting") }
  return result
}
#let docx-eval(id, value) = context {
  [#metadata((id: id, value: _docx-data(value)))<docx-typst-eval>]
  value
}
