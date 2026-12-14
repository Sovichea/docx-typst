"""Table reading for the forward converter."""

from __future__ import annotations

from colorsys import hls_to_rgb, rgb_to_hls
from typing import Any

from docx.enum.style import WD_STYLE_TYPE

from .model import Block, TableBlock, TableCell
from .ooxml import Theme, attr, first, local_name, on_off, twips, xpath


class TableMixin:
    def _read_table(self, table: Any, part: Any) -> Block:
        tbl_pr = first(table, "./w:tblPr")
        style_id = attr(first(tbl_pr, "./w:tblStyle"), "w:val")
        style_name = self.styles.style_name(style_id)
        style = self.docx.styles.get_by_id(style_id, WD_STYLE_TYPE.TABLE)
        ancestry = []
        seen = set()
        while style is not None and style.style_id not in seen:
            ancestry.append(style.element)
            seen.add(style.style_id)
            style = style.base_style
        # Table paragraphs inherit whole-table spacing above docDefaults,
        # but below a paragraph style or direct paragraph formatting.
        table_ppr = []
        conditional_spacing = False
        for element in ancestry:
            for rule in xpath(element, "./w:tblStylePr"):
                ppr = first(rule, "./w:pPr")
                if first(ppr, "./w:spacing") is not None:
                    if attr(rule, "w:type") == "wholeTable":
                        table_ppr.append(ppr)
                    else:
                        conditional_spacing = True
            ppr = first(element, "./w:pPr")
            if first(ppr, "./w:spacing") is not None:
                table_ppr.append(ppr)
        if conditional_spacing:
            self.warn("conditional_table_spacing", "approximated", f"table:{self.counts['tables']}",
                      source_type="table style", fallback="whole-table paragraph spacing",
                      reason="conditional table-style paragraph spacing is not resolved")
        props = [first(element, "./w:tblPr") for element in reversed(ancestry)] + [tbl_pr]
        rtl = False
        for prop in props:
            enabled = on_off(prop, "w:bidiVisual")
            if enabled is not None:
                rtl = enabled
        # ISO/IEC 29500 defaults apply only when no edge exists in the source
        # hierarchy; Word's Normal Table commonly declares 108 twips instead.
        table_insets = {"top": 0.0, "bottom": 0.0, "left": 5.75, "right": 5.75}
        conditional_margin = False
        for element in reversed(ancestry):
            table_insets.update(_table_margin_map(first(element, "./w:tblPr/w:tblCellMar"), rtl=rtl))
            for rule in xpath(element, "./w:tblStylePr"):
                inherited = {**_table_margin_map(first(rule, "./w:tblPr/w:tblCellMar"), rtl=rtl),
                             **_table_margin_map(first(rule, "./w:tcPr/w:tcMar"), rtl=rtl)}
                if attr(rule, "w:type") == "wholeTable":
                    table_insets.update(inherited)
                elif inherited:
                    conditional_margin = True
        table_insets.update(_table_margin_map(first(tbl_pr, "./w:tblCellMar"), rtl=rtl))
        if conditional_margin:
            self.warn("conditional_table_padding", "approximated", f"table:{self.counts['tables']}",
                      source_type="table style", fallback="whole-table and direct row/cell margins",
                      reason="conditional band/header/corner style margins are not resolved")
        tbl_grid = first(table, "./w:tblGrid")
        columns: list[float | None] = []
        if tbl_grid is not None:
            for grid_col in xpath(tbl_grid, "./w:gridCol"):
                columns.append(twips(attr(grid_col, "w:w")))
        rows_raw = xpath(table, "./w:tr")
        grid_cells: dict[tuple[int, int], TableCell] = {}
        occupied: set[tuple[int, int]] = set()
        row_cells: list[list[TableCell]] = []
        header_rows = 0
        keep_rows: list[bool] = []
        for row_index, tr in enumerate(rows_raw):
            tr_pr = first(tr, "./w:trPr")
            if on_off(tr_pr, "w:tblHeader"):
                header_rows += 1
            keep_rows.append(bool(on_off(tr_pr, "w:cantSplit")))
            row_insets = _table_margin_map(first(tr, "./w:tblPrEx/w:tblCellMar"), rtl=rtl)
            cells: list[TableCell] = []
            col_index = 0
            for tc in xpath(tr, "./w:tc"):
                while (row_index, col_index) in occupied:
                    col_index += 1
                tc_pr = first(tc, "./w:tcPr")
                span = int(attr(first(tc_pr, "./w:gridSpan"), "w:val", "1") or 1)
                vmerge_node = first(tc_pr, "./w:vMerge")
                vmerge = attr(vmerge_node, "w:val", "continue") if vmerge_node is not None else None
                if vmerge == "continue":
                    top = None
                    for probe in range(row_index - 1, -1, -1):
                        candidate = grid_cells.get((probe, col_index))
                        if candidate is not None:
                            top = candidate
                            break
                    if top is not None:
                        top.rowspan += 1
                        top.continuation_insets[row_index] = {
                            **row_insets, **_table_margin_map(first(tc_pr, "./w:tcMar"), rtl=rtl),
                        }
                    for offset in range(span):
                        occupied.add((row_index, col_index + offset))
                    col_index += span
                    continue
                width = twips(attr(first(tc_pr, "./w:tcW"), "w:w"))
                fill = _cell_fill(tc_pr, self.theme)
                valign = attr(first(tc_pr, "./w:vAlign"), "w:val")
                cell_blocks = self._read_container(tc, part, section_break=False, table_ppr=tuple(table_ppr))
                cell = TableCell(
                    blocks=cell_blocks,
                    colspan=span,
                    rowspan=1,
                    fill=fill,
                    borders=_table_border_map(tc_pr, "tcBorders", theme=self.theme),
                    no_wrap=first(tc_pr, "./w:noWrap") is not None,
                    insets={**row_insets, **_table_margin_map(first(tc_pr, "./w:tcMar"), rtl=rtl)},
                    valign=valign,
                    width_pt=width,
                    row=row_index,
                    col=col_index,
                )
                cells.append(cell)
                grid_cells[(row_index, col_index)] = cell
                for offset in range(span):
                    occupied.add((row_index, col_index + offset))
                col_index += span
            row_cells.append(cells)
        if not columns:
            max_cols = max(
                (cell.col + cell.colspan for row in row_cells for cell in row), default=1
            )
            columns = [None] * max_cols
        border_map = _table_border_map(tbl_pr, theme=self.theme)
        if style_name:
            try:
                style = self.docx.styles[style_name]
                while style is not None:
                    inherited = _table_border_map(first(style.element, "./w:tblPr"), theme=self.theme)
                    border_map = {**inherited, **border_map}
                    style = style.base_style
            except KeyError:
                pass
        stroke = _uniform_stroke(border_map)
        if stroke is None:
            self.warn(
                "table_borders",
                "approximated",
                f"table:{self.counts['tables']}",
                source_type="table",
                fallback="default Typst table stroke",
                reason="complex or missing border definitions were not resolved",
            )
        align_prop = next((el for prop in reversed(props) if (el := first(prop, "./w:jc")) is not None), None)
        align = attr(align_prop, "w:val")
        indent_prop = next((el for prop in reversed(props) if (el := first(prop, "./w:tblInd")) is not None), None)
        indent = twips(attr(indent_prop, "w:w"))
        direct_indent = first(tbl_pr, "./w:tblInd")
        compat = self.model.word_compatibility_mode
        # Restrict page-relative positioning to the verified in-flow, LTR
        # subset. Nested, floated, spaced and RTL tables need separate rules.
        positioned = (
            compat in {14, 15}
            and getattr(self, "word_table_preview", True)
            and local_name(table.getparent()) in {"body", "hdr", "ftr"}
            and not rtl and align in {None, "left", "center", "right"}
            and all(width is not None and width > 0 for width in columns)
            and (indent_prop is None or (attr(indent_prop, "w:type") == "dxa" and indent is not None))
            and not any(first(prop, "./w:tblpPr") is not None or first(prop, "./w:tblCellSpacing") is not None
                        for prop in props)
        )
        self.counts["tables"] += 1
        self.counts["table_rows"] += len(row_cells)
        return TableBlock(
            rows=row_cells,
            columns=columns,
            header_rows=min(header_rows, len(row_cells)),
            style=style_name,
            align=align,
            word_table_placement=positioned,
            word_table_indent=indent if positioned and direct_indent is not None else None,
            word_table_style_indent=indent if positioned and direct_indent is None and indent else None,
            word_table_anchor=("text" if compat == 14 else "border") if positioned else None,
            stroke=stroke,
            borders=border_map if len(set(border_map.values())) > 1 else {},
            keep_together=bool(keep_rows) and all(keep_rows),
            cell_default_insets=table_insets,
            word_row_insets=getattr(self, "word_table_preview", True),
        )


def _table_margin_map(node: Any, *, rtl: bool) -> dict[str, float]:
    values = {}
    # Read both legacy physical and newer logical horizontal names. Prefer an
    # explicit logical edge on documents that redundantly declare both.
    for key, edge in (("top", "top"), ("bottom", "bottom"), ("left", "left"), ("right", "right"),
                      ("start", "right" if rtl else "left"), ("end", "left" if rtl else "right")):
        item = first(node, f"./w:{key}")
        if item is not None and attr(item, "w:type", "dxa") == "dxa":
            number = twips(attr(item, "w:w"))
            if number is not None:
                values[edge] = number
    return values


def _cell_fill(tc_pr: Any, theme: Any) -> str | None:
    shd = first(tc_pr, "./w:shd")
    if shd is None:
        return None
    value = attr(shd, "w:fill")
    theme_name = attr(shd, "w:themeFill")
    if theme_name:
        return theme.color(
            theme_name,
            attr(shd, "w:themeFillTint"),
            attr(shd, "w:themeFillShade"),
        )
    if value and value.lower() not in {"auto", "none"}:
        return "#" + value.upper()
    return None


def _table_border_map(tbl_pr: Any, tag: str = "tblBorders", *, theme: Theme | None = None) -> dict[str, str]:
    borders = first(tbl_pr, "./w:" + tag)
    values = {}
    if borders is None:
        return values
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = first(borders, f"./w:{edge}")
        if node is None:
            continue
        if attr(node, "w:val", "single") in {"nil", "none"}:
            values[edge] = "none"
            continue
        try:
            width = float(attr(node, "w:sz", "4")) / 8
        except ValueError:
            width = 0.5
        # Word's automatic border paint renders black on the normal page.
        # The Typst template's gray default is not a Word color fallback.
        color = attr(node, "w:color", "auto")
        if theme is not None:
            base = theme.color(attr(node, "w:themeColor"))
            if base:
                color = _theme_border_paint(base, attr(node, "w:themeTint"), attr(node, "w:themeShade"))
        if color.lower() == "auto":
            color = "000000"
        values[edge] = f'{_pt(width)} + rgb("#{color.upper()}")'
    return values


def _theme_border_paint(base: str, tint: str | None, shade: str | None) -> str:
    """Resolve Word border paint without changing document-wide theme handling."""
    digits = base.lstrip("#")
    if not (tint or shade):
        return digits
    try:
        channels = [int(digits[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        tint_factor = int(tint, 16) / 255 if tint else 1
        shade_factor = int(shade, 16) / 255 if shade else 1
    except ValueError:
        return digits
    if tint_factor == shade_factor == 1:
        return digits
    # Word applies border tint/shade to HSL lightness, rather than to
    # individual channels. Match the quantized values in the Word fixture.
    scale = 240
    h, light, saturation = [round(scale * v) for v in rgb_to_hls(*channels)]
    light = round(light * shade_factor)
    light = round(light + (scale - light) * (1 - tint_factor))
    rgb = hls_to_rgb(h / scale, light / scale, saturation / scale)
    return "".join(f"{max(0, min(255, int(v * 255 + 1e-9))):02X}" for v in rgb)


def _uniform_stroke(values: dict[str, str]) -> str | None:
    if not values:
        return None
    return next(iter(values.values())) if len(set(values.values())) == 1 else "none"


def _table_stroke(tbl_pr: Any) -> str | None:
    return _uniform_stroke(_table_border_map(tbl_pr))


def _pt(value: float) -> str:
    if abs(value - round(value)) < 1e-9:
        return f"{int(round(value))}pt"
    return f"{value:.3f}".rstrip("0").rstrip(".") + "pt"
