#import "docx-typst.typ": *

// All organizations, measurements, and commercial figures are fictional.
#import "cost-model.typ": total, savings_kwh, savings_display

#let docx-styles = (
  "Report Title": (font: "Arial", size: 30pt, bold: true, fill: rgb("#173947"), after: 10pt, line-spacing-pt: 36pt, keep-with-next: true),
  "Normal": (font: "Arial", size: 10.5pt, fill: rgb("#263941"), after: 8pt, line-spacing-pt: 15pt, align: "left"),
  "Lead": (font: "Arial", size: 10.5pt, fill: rgb("#263941"), after: 8pt, line-spacing-pt: 15pt, align: "left", keep-with-next: true),
  "Eyebrow": (font: "Arial", size: 10pt, fill: rgb("#087369"), bold: true, after: 6pt, line-spacing-pt: 14pt, keep-with-next: true),
  "Heading 1": (font: "Arial", size: 18pt, bold: true, fill: rgb("#173947"), before: 14pt, after: 7pt, line-spacing-pt: 23pt, keep-with-next: true),
  "Heading 2": (font: "Arial", size: 12pt, bold: true, fill: rgb("#087369"), before: 11pt, after: 5pt, line-spacing-pt: 16pt, keep-with-next: true),
  "Caption": (font: "Arial", size: 9pt, fill: rgb("#52676D"), before: 9pt, after: 4pt, line-spacing-pt: 12pt, keep-with-next: true),
  "Table Text": (font: "Arial", size: 9.5pt, fill: rgb("#263941"), after: 0pt, line-spacing-pt: 13pt, align: "left"),
  "List Bullet": (font: "Arial", size: 10.5pt, after: 4pt, line-spacing-pt: 14pt),
  "List Number": (font: "Arial", size: 10.5pt, after: 4pt, line-spacing-pt: 14pt),
  "Furniture": (font: "Arial", size: 8pt, fill: rgb("#52676D"), after: 0pt, line-spacing-pt: 11pt),
)
#show: docx-document.with(
  title: "Northbank Pump Station Renewal Assessment",
  author: "Greyford Municipal Utilities",
  subject: "Fictional review of a duty and standby pumping station",
  page: (paper: "a4", margin: (left: 54pt, right: 54pt, top: 57pt, bottom: 53pt)),
  word-compatibility-mode: 15,
  header-distance: 23pt,
  footer-distance: 23pt,
  header: [#docx-para(styles: docx-styles, style: "Furniture")[GREYFORD MUNICIPAL UTILITIES  /  ASSET ENGINEERING]],
  footer: [#docx-para(styles: docx-styles, style: "Furniture", align: "right")[Asset note PS-014  |  Page #docx-page-number() of #docx-page-count()]],
)
#show raw: set text(font: ("Courier New", "Consolas"))

#docx-para(styles: docx-styles, style: "Eyebrow")[ASSET RENEWAL ASSESSMENT  /  DECISION BRIEF]
#docx-para(styles: docx-styles, style: "Report Title")[Northbank Pump Station]
#docx-para(styles: docx-styles)[Prepared for the Greyford Capital Review Panel \
18 June 2026  |  Planning issue  |  Fictional training example]
#docx-panel(fill: rgb("#E6F4EF"), inset: 12pt)[
  #docx-para(styles: docx-styles)[*Recommendation:* Approve design and competitive pricing for a staged renewal of the duty pump. Keep the standby unit available until the new duty pump has passed a witnessed transfer test.]
]

#docx-heading(styles: docx-styles, level: 1)[1. Why intervene now]
#docx-para(styles: docx-styles)[Northbank serves the north distribution zone through a duty and standby pair. The duty pump has recurring seal leakage; the standby pump held the required flow during the last transfer test. Keeping the station operable during renewal matters more than the modest energy saving.]
#docx-para(styles: docx-styles, style: "Caption")[Figure 1. Conceptual process flow. Not a construction drawing.]
#docx-image("assets/station-flow.svg", width: 462pt, alt: "A wet well feeds duty and standby pumps on parallel branches, which connect to a common discharge header.", before: 5pt, after: 11pt)

#docx-heading(styles: docx-styles, level: 2)[Inspection findings]
#docx-item(styles: docx-styles, kind: "bullet", level: 0)[#raw("P-101A") duty pump: seal leak reappeared after adjustment. #highlight(fill: rgb("#FFF0C9"))[Priority: renew].]
#docx-item(styles: docx-styles, kind: "bullet", level: 1)[Keep the existing spare seal onsite until the renewal is complete.]
#docx-item(styles: docx-styles, kind: "bullet", level: 0)[#raw("P-101B") standby pump: capacity demonstrated at 42 m#super[3]/h. Reconfirm availability immediately before isolation.]
#docx-para(styles: docx-styles)[The operating team accepted the revised outage allowance of #strike[8 hours] *4 hours*. The #docx-anchor-link("appendix-a")[acceptance register] records the evidence needed to release the station back to operations.]

#docx-heading(styles: docx-styles, level: 1)[2. Cost and options]
#docx-para(styles: docx-styles, style: "Lead")[The estimate covers replacement, electrical integration and witnessed commissioning. The panel is being asked to approve design and pricing, not award the construction contract.]
#block(above: 8pt, below: 10pt)[
#docx-table(
  columns: 3, rows: 6, widths: (154pt, 222pt, 108pt), header-rows: 1,
  keep-together: true, text-style: "Table Text", align: "left",
  stroke: 0.5pt + rgb("#CBDAD8"), inset: (left: 8pt, right: 8pt, top: 6pt, bottom: 6pt),
  fills: ((0, 0, "#E6F4EF"), (0, 1, "#E6F4EF"), (0, 2, "#E6F4EF"), (5, 0, "#F1F7F6"), (5, 1, "#F1F7F6"), (5, 2, "#F1F7F6")),
  cell-aligns: ((1, 2, "right"), (2, 2, "right"), (3, 2, "right"), (4, 2, "right"), (5, 2, "right")),
  cell-insets: ((5, 2, (top: 8pt, right: 10pt, bottom: 8pt, left: 8pt)),),
  cells: (
    [*Work package*], [*Basis*], [*USD*],
    [Pump package], [Duty pump, base and isolation fittings], [#docx-money("19,500")],
    [Electrical integration], [Starter interface and control verification], [#docx-money("6,800")],
    [Commissioning], [Witnessed duty and standby transfer], [#docx-money("4,200")],
    [Contingency], [15% of the work packages above], [#docx-money("4,575")],
    [*Planning allowance*], [Excludes tax and escalation], [*#docx-money("35,075")*],
  ),
)
]
#docx-para(styles: docx-styles)[Arithmetic check: #docx-eval("capital-allowance", [USD #calc.round(total, digits: 0)]). At a modeled 1.8 kW reduction over 2,200 annual run hours, the energy reduction is #docx-eval("annual-energy", [#calc.round(savings_kwh, digits: 0) kWh/year]) or #docx-eval("annual-value", [USD #savings_display/year]) at USD 0.18/kWh. Verify actual runtime and demand after commissioning. The project is justified by continuity of service rather than energy payback.]
#docx-para(styles: docx-styles, style: "Caption")[Figure 2. Cost split before contingency. Bar lengths show relative work-package cost.]
#align(center)[
  #docx-static(width: 440pt, height: 58pt)[
    #set text(font: "Arial", size: 9pt, fill: rgb("#173947"))
    #grid(columns: (103pt, 282pt, 55pt), row-gutter: 10pt, align: left + horizon,
      [Pump package], [#rect(width: 260pt, height: 12pt, fill: rgb("#087369"), stroke: none)], [19,500],
      [Electrical], [#rect(width: 91pt, height: 12pt, fill: rgb("#519B94"), stroke: none)], [6,800],
      [Commissioning], [#rect(width: 56pt, height: 12pt, fill: rgb("#81B8B1"), stroke: none)], [4,200],
    )
  ]
]

#docx-heading(styles: docx-styles, level: 2)[Options considered]
#docx-table(
  columns: 3, rows: 4, widths: (112pt, 186pt, 186pt), text-style: "Table Text", header-rows: 1, keep-together: true,
  inset: 7pt, stroke: 0.5pt + rgb("#CBDAD8"), merges: ((3, 0, 1, 3),),
  fills: ((0, 0, "#E6F4EF"), (0, 1, "#E6F4EF"), (0, 2, "#E6F4EF"), (3, 0, "#F1F7F6")),
  cells: ([*Option*], [*Operational effect*], [*Disposition*],
    [Defer], [No planned outage now; seal leakage remains.], [Retain only as a short-term fallback.],
    [Renew duty pump], [Standby maintains service during the planned isolation.], [Preferred, subject to documented transfer test.],
    [*Decision:* Confirm standby capacity before issuing the installation package.],
  ),
)

#docx-heading(styles: docx-styles, level: 1)[3. Implementation and handover]
#docx-item(styles: docx-styles, kind: "number", level: 0, style: "List Number", num-id: 41)[Confirm the standby test and review the isolation plan with operations.]
#docx-item(styles: docx-styles, kind: "number", level: 0, style: "List Number", num-id: 41)[Replace the duty assembly within the agreed shutdown window.]
#docx-item(styles: docx-styles, kind: "number", level: 0, style: "List Number", num-id: 41)[Witness duty/standby transfer, then record baseline flow and power.]
#docx-para(styles: docx-styles)[The panel should approve design development and competitive pricing against the planning allowance, with award subject to an agreed isolation plan and tested standby capacity.]

#pagebreak()
#set page(paper: "a4", flipped: true, margin: (left: 54pt, right: 54pt, top: 57pt, bottom: 53pt))
#docx-anchor("appendix-a")
#docx-heading(styles: docx-styles, level: 1)[Appendix A. Commissioning acceptance register]
#docx-para(styles: docx-styles)[The operator initials each hold point in the signed record. Keep photos and instrument certificates with the asset record. This matrix is landscape to keep evidence and acceptance responsibilities readable side by side.]
#block(above: 8pt, below: 10pt)[
#docx-table(
  columns: 5, rows: 6, widths: (95pt, 155pt, 159pt, 167pt, 155pt), header-rows: 1,
  keep-together: true, text-style: "Table Text", inset: 8pt, stroke: 0.5pt + rgb("#CBDAD8"),
  fills: ((0, 0, "#E6F4EF"), (0, 1, "#E6F4EF"), (0, 2, "#E6F4EF"), (0, 3, "#E6F4EF"), (0, 4, "#E6F4EF")),
  cells: ([*Hold point*], [*Evidence*], [*Review criterion*], [*Responsible party*], [*If not accepted*],
    [Pre-isolation], [Latest standby transfer record], [Standby remains available throughout the outage.], [Operator], [Reschedule isolation.],
    [Mechanical], [Alignment record and leak check], [Assembly matches the approved installation documents.], [Mechanical contractor], [Correct before energization.],
    [Electrical], [Approved electrical test sheet], [Interlocks and indications match the agreed logic.], [Electrical contractor], [Keep unit out of service.],
    [Transfer], [Witnessed duty/standby test], [System returns to normal operation without loss of supply.], [Operator and commissioning lead], [Retain standby and investigate.],
    [Handover], [Updated asset data and inspection record], [Operations accepts the updated maintenance baseline.], [Asset engineer], [Close documentation gaps.],
  ),
)
]


#docx-para(styles: docx-styles)[#underline[Released by:] #raw("____________________") #h(24pt) #underline[Date:] #raw("____________")]
