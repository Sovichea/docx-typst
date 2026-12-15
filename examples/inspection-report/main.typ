#set page(paper: "a4", margin: (x: 54pt, y: 50pt))
#set text(font: "Arial", size: 10.5pt, fill: rgb("#1E3339"))
#set par(justify: false, leading: 5pt, spacing: 9pt)
#show heading.where(level: 1): set text(size: 25pt, weight: "bold")
#show heading.where(level: 1): set block(above: 0pt, below: 9pt)
#show heading.where(level: 2): set text(size: 13pt, weight: "bold", fill: rgb("#086C61"))
#show heading.where(level: 2): set block(above: 15pt, below: 7pt)
#show raw: set text(font: "Courier New")

= Workshop Equipment Inspection
Training example | 14 May 2026

*Site:* Riverside Training Workshop \
*Record:* #highlight(fill: rgb("#E8F2EF"))[#raw("INS-2026-014")] \
*Scope:* Condition and identification checks on three workshop assets.

== Inspection summary
Two assets passed the listed checks. One asset needs a new identification
label. No equipment ratings or maintenance intervals were changed.

#block(above: 8pt, below: 10pt)[
  #table(
    columns: (88pt, 124pt, 84pt, 191pt),
    inset: (x: 8pt, y: 7pt),
    align: (left, left, left, left),
    stroke: 0.5pt + rgb("#CAD7D5"),
    [*Asset ID*], [*Equipment*], [*Result*], [*Observation*],
    [WS-014], [Bench vise], [Pass], [Mounting bolts secure.],
    [WS-022], [Parts cabinet], [Pass], [Drawers close and latch.],
    [WS-031], [Tool cart], [Follow-up], [Asset identification label is illegible.],
  )
]

== Follow-up action
Replace the WS-031 label by 21 May 2026 and confirm that it matches the
workshop asset register.

This report uses fictional data to demonstrate editable DOCX export.
