"""Looks: cell formatting, merging, and sheet layout (widths, heights, freeze
panes, filter, tab colour, visibility, zoom, gridlines)."""

import datetime as dt
import re
from copy import copy

from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils.cell import get_column_letter

from agent.errors import InputError
from excel.common import a1_range, bounds, column_number, get_sheet, set_active
from src import get_config

HEX = re.compile(r"^#?([0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$")
BORDER_STYLES = {"none", "thin", "medium", "thick", "dashed", "dotted", "double", "hair"}
H_ALIGN = {"left", "center", "right", "justify", "fill", "general", "centerContinuous", "distributed"}
V_ALIGN = {"top", "center", "bottom", "justify", "distributed"}
NUMBER_FORMATS = {
    "integer": "0",
    "number": "#,##0.00",
    "thousands": "#,##0",
    "percent": "0%",
    "percent2": "0.00%",
    "date": "yyyy-mm-dd",
    "datetime": "yyyy-mm-dd hh:mm",
    "time": "hh:mm",
    "text": "@",
    "inr": "[$₹-4009] #,##0.00",
    "usd": "$#,##0.00",
    "eur": "[$€-x-euro2] #,##0.00",
}


def color(value: str, what: str) -> str:
    m = HEX.match(value or "")
    if not m:
        raise InputError(f"{what} must be a hex colour like #1F4E78, not {value!r}")
    hex_ = m.group(1).upper()
    return hex_ if len(hex_) == 8 else "FF" + hex_


def format_range(wb, sheet, ref: str, opts: dict) -> dict:
    ws = get_sheet(wb, sheet)
    min_col, min_row, max_col, max_row = bounds(ref, max_row=max(ws.max_row, 1), max_col=max(ws.max_column, 1))
    if (max_row - min_row + 1) * (max_col - min_col + 1) > 1_000_000:
        raise InputError("that is more than a million cells; format a smaller range")
    font = {k: opts[k] for k in ("bold", "italic", "underline", "strike", "font_size", "font_name", "font_color") if opts.get(k) is not None}
    fill = opts.get("fill_color")
    num = opts.get("number_format")
    align = {k: opts[k] for k in ("h_align", "v_align", "wrap", "indent", "rotation") if opts.get(k) is not None}
    border = opts.get("border")
    if not (font or fill or num or align or border):
        raise InputError("nothing to change; give at least one formatting option")
    if num:
        num = NUMBER_FORMATS.get(num, num)
    if align.get("h_align") and align["h_align"] not in H_ALIGN:
        raise InputError(f"h_align must be one of {', '.join(sorted(H_ALIGN))}")
    if align.get("v_align") and align["v_align"] not in V_ALIGN:
        raise InputError(f"v_align must be one of {', '.join(sorted(V_ALIGN))}")
    if border and border not in BORDER_STYLES:
        raise InputError(f"border must be one of {', '.join(sorted(BORDER_STYLES))}")
    where = opts.get("border_where") or "all"
    if where not in ("all", "outline", "top", "bottom", "left", "right", "inner"):
        raise InputError("border_where must be all, outline, inner, top, bottom, left or right")
    font_color = color(font["font_color"], "font_color") if "font_color" in font else None
    fill_color = None if fill in (None, "none") else color(fill, "fill_color")
    border_color = color(opts["border_color"], "border_color") if opts.get("border_color") else "FF000000"

    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if font:
                f = copy(cell.font)
                cell.font = Font(
                    name=font.get("font_name", f.name), size=font.get("font_size", f.size),
                    bold=font.get("bold", f.bold), italic=font.get("italic", f.italic),
                    underline=("single" if font["underline"] else None) if "underline" in font else f.underline,
                    strike=font.get("strike", f.strike), color=font_color or f.color,
                    vertAlign=f.vertAlign, charset=f.charset, outline=f.outline, shadow=f.shadow,
                    condense=f.condense, extend=f.extend, family=f.family, scheme=f.scheme,
                )
            if fill == "none":
                cell.fill = PatternFill(fill_type=None)
            elif fill_color:
                cell.fill = PatternFill("solid", start_color=fill_color, end_color=fill_color)
            if num:
                cell.number_format = num
            if align:
                a = copy(cell.alignment)
                cell.alignment = Alignment(
                    horizontal=align.get("h_align", a.horizontal), vertical=align.get("v_align", a.vertical),
                    wrap_text=align.get("wrap", a.wrap_text), indent=align.get("indent", a.indent),
                    text_rotation=align.get("rotation", a.text_rotation), shrink_to_fit=a.shrink_to_fit,
                )
            if border:
                cell.border = _border(cell, border, border_color, where, min_col, min_row, max_col, max_row)
    return {"sheet": ws.title, "range": a1_range(min_col, min_row, max_col, max_row), "formatted": True}


def _border(cell, style, colour, where, min_col, min_row, max_col, max_row) -> Border:
    side = Side(style=None if style == "none" else style, color=None if style == "none" else colour)
    b = copy(cell.border)
    r, c = cell.row, cell.column
    edges = {
        "top": r == min_row, "bottom": r == max_row, "left": c == min_col, "right": c == max_col,
    }
    sides = {"left": b.left, "right": b.right, "top": b.top, "bottom": b.bottom}
    for name in sides:
        apply = (
            where == "all"
            or (where == "outline" and edges[name])
            or (where == "inner" and not edges[name])
            or (where == name and edges[name])
        )
        if apply:
            sides[name] = side
    return Border(left=sides["left"], right=sides["right"], top=sides["top"], bottom=sides["bottom"], diagonal=b.diagonal, diagonalUp=b.diagonalUp, diagonalDown=b.diagonalDown)


def merge_cells(wb, sheet, ref: str, unmerge: bool) -> dict:
    ws = get_sheet(wb, sheet)
    min_col, min_row, max_col, max_row = bounds(ref)
    rng = a1_range(min_col, min_row, max_col, max_row)
    if unmerge:
        hits = [str(m) for m in ws.merged_cells.ranges if not (m.max_row < min_row or m.min_row > max_row or m.max_col < min_col or m.min_col > max_col)]
        for m in hits:
            ws.unmerge_cells(m)
        return {"sheet": ws.title, "unmerged": hits}
    if ":" not in rng:
        raise InputError("give a range of two or more cells to merge")
    for m in ws.merged_cells.ranges:
        if not (m.max_row < min_row or m.min_row > max_row or m.max_col < min_col or m.min_col > max_col):
            raise InputError(f"{rng} overlaps merged range {m}; unmerge it first")
    dropped = [
        c.coordinate for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col)
        for c in row if c.value is not None and (c.row, c.column) != (min_row, min_col)
    ]
    ws.merge_cells(rng)
    out = {"sheet": ws.title, "merged": rng}
    if dropped:
        out["warnings"] = [f"values in {', '.join(dropped[:10])} were removed (only the top-left value is kept, as in Excel)"]
    return out


def _display_len(cell) -> int:
    v = cell.value
    if v is None or isinstance(cell, MergedCell):
        return 0
    if isinstance(v, str) and v.startswith("="):
        return 10
    if isinstance(v, dt.datetime):
        return 16
    if isinstance(v, dt.date):
        return 10
    if isinstance(v, float):
        return len(f"{v:,.2f}")
    if isinstance(v, int):
        return len(f"{v:,}")
    return max(len(line) for line in str(v).split("\n"))


def _autofit(ws, columns) -> dict:
    cfg = get_config("layout")
    if columns in ("all", ["all"]):
        cols = range(1, ws.max_column + 1)
    else:
        cols = [column_number(c) for c in columns]
    widths = {}
    for idx in cols:
        longest = 0
        for (cell,) in ws.iter_rows(min_col=idx, max_col=idx):
            size = (cell.font.size or 11) if cell.value is not None else 11
            longest = max(longest, _display_len(cell) * size / 11 * (1.1 if cell.font.bold else 1))
        letter = get_column_letter(idx)
        width = round(min(cfg["autofit_max_width"], max(cfg["autofit_min_width"], longest + 2)), 1)
        ws.column_dimensions[letter].width = width
        widths[letter] = width
    return widths


def set_sheet_layout(wb, sheet, opts: dict) -> dict:
    ws = get_sheet(wb, sheet)
    done = {}
    for col, width in (opts.get("column_widths") or {}).items():
        letter = get_column_letter(column_number(col))
        ws.column_dimensions[letter].width = float(width)
        done.setdefault("column_widths", {})[letter] = width
    if opts.get("autofit_columns"):
        done["autofit"] = _autofit(ws, opts["autofit_columns"])
    for row, height in (opts.get("row_heights") or {}).items():
        ws.row_dimensions[int(row)].height = float(height)
        done.setdefault("row_heights", {})[str(row)] = height
    if opts.get("freeze") is not None:
        target = opts["freeze"].strip().upper()
        if target in ("", "NONE", "A1"):
            ws.freeze_panes = None
        else:
            bounds(target)
            ws.freeze_panes = target
        done["frozen_at"] = ws.freeze_panes
    if opts.get("auto_filter") is not None:
        ref = opts["auto_filter"].strip()
        if ref.lower() in ("", "none"):
            ws.auto_filter.ref = None
        else:
            min_col, min_row, max_col, max_row = bounds(ref)
            ws.auto_filter.ref = a1_range(min_col, min_row, max_col, max_row)
        done["auto_filter"] = ws.auto_filter.ref
    if opts.get("tab_color") is not None:
        ws.sheet_properties.tabColor = None if opts["tab_color"] in ("", "none") else color(opts["tab_color"], "tab_color")
        done["tab_color"] = opts["tab_color"]
    if opts.get("hidden") is not None:
        if opts["hidden"]:
            others = [s for s in wb.worksheets if s is not ws and s.sheet_state == "visible"]
            if not others:
                raise InputError("cannot hide the only visible sheet")
            ws.sheet_state = "hidden"
            if wb.active is ws:
                set_active(wb, others[0])
        else:
            ws.sheet_state = "visible"
        done["visible"] = ws.sheet_state
    if opts.get("zoom") is not None:
        zoom = int(opts["zoom"])
        if not 10 <= zoom <= 400:
            raise InputError("zoom must be 10-400")
        ws.sheet_view.zoomScale = zoom
        done["zoom"] = zoom
    if opts.get("gridlines") is not None:
        ws.sheet_view.showGridLines = bool(opts["gridlines"])
        done["gridlines"] = bool(opts["gridlines"])
    if opts.get("activate"):
        set_active(wb, ws)
        done["active"] = True
    if not done:
        raise InputError("nothing to change; give at least one layout option")
    return {"sheet": ws.title, **done}
