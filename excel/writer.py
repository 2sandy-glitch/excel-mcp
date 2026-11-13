"""Changing cell contents: write, append, clear, copy, sort and replace.
Every function takes an openpyxl workbook loaded by src.store.apply."""

import datetime as dt
from copy import copy

from openpyxl.cell.cell import MergedCell
from openpyxl.formula.translate import Translator
from openpyxl.styles.cell_style import StyleArray
from openpyxl.worksheet.cell_range import CellRange

from agent.errors import InputError
from excel.common import a1, a1_range, as_matrix, bounds, column_number, get_sheet, parse_date
from excel.formulas import add_prefixes, check_formula

DATE_FORMAT = "yyyy-mm-dd"
DATETIME_FORMAT = "yyyy-mm-dd hh:mm"
CLEAR_WHAT = ("values", "formats", "all")


def _to_cell_value(value, as_text: bool, allow_external: bool):
    """JSON value -> (cell value, number format to apply or None, is_formula)."""
    if value is None or isinstance(value, (bool, int, float)):
        return value, None, False
    if isinstance(value, (dict, list)):
        raise InputError(f"cell values must be text, numbers, booleans or null, not {type(value).__name__}")
    text = str(value)
    if as_text:
        return text, "@", False
    if text.startswith("'"):
        return text[1:], None, False
    if text.startswith("=") and len(text) > 1:
        check_formula(text, allow_external)
        return add_prefixes(text), None, True
    parsed = parse_date(text)
    if parsed is not None:
        return parsed, DATETIME_FORMAT if isinstance(parsed, dt.datetime) else DATE_FORMAT, False
    return text, None, False


def set_cell(ws, row: int, col: int, value, as_text: bool, allow_external: bool) -> bool:
    cell = ws.cell(row, col)
    if isinstance(cell, MergedCell):
        raise InputError(f"{a1(col, row)} is inside a merged range; write to its top-left cell or unmerge first")
    v, fmt, is_formula = _to_cell_value(value, as_text, allow_external)
    cell.value = v
    if fmt and (cell.number_format == "General" or fmt == "@"):
        cell.number_format = fmt
    return is_formula


def write_range(wb, sheet, start: str, values, as_text: bool, allow_external: bool) -> dict:
    ws = get_sheet(wb, sheet)
    rows = as_matrix(values)
    col0, row0, _, _ = bounds(start)
    width = max(len(r) for r in rows)
    formulas = 0
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            formulas += set_cell(ws, row0 + i, col0 + j, value, as_text, allow_external)
    out = {"sheet": ws.title, "range": a1_range(col0, row0, col0 + width - 1, row0 + len(rows) - 1), "cells": sum(len(r) for r in rows)}
    if formulas:
        out["formulas"] = formulas
    return out


def _last_row(ws, min_col: int, max_col: int) -> int:
    for r in range(ws.max_row, 0, -1):
        for c in range(min_col, max_col + 1):
            if ws.cell(r, c).value is not None:
                return r
    return 0


def append_rows(wb, sheet, rows, start_column, as_text: bool, allow_external: bool) -> dict:
    ws = get_sheet(wb, sheet)
    rows = as_matrix(rows)
    col0 = column_number(start_column or "A")
    width = max(len(r) for r in rows)
    last = _last_row(ws, col0, col0 + width - 1)
    first = last + 1
    formulas = 0
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            formulas += set_cell(ws, first + i, col0 + j, value, as_text, allow_external)
            if last:
                above, here = ws.cell(last, col0 + j), ws.cell(first + i, col0 + j)
                if above.has_style and not here.has_style:
                    here._style = copy(above._style)
    end_row = first + len(rows) - 1
    grown = []
    for table in ws.tables.values():
        cr = CellRange(table.ref)
        if cr.max_row == last and cr.min_col <= col0 and col0 + width - 1 <= cr.max_col:
            table.ref = a1_range(cr.min_col, cr.min_row, cr.max_col, end_row)
            if table.autoFilter is not None:
                table.autoFilter.ref = table.ref
            grown.append(table.name)
    out = {"sheet": ws.title, "range": a1_range(col0, first, col0 + width - 1, end_row), "rows_added": len(rows)}
    if formulas:
        out["formulas"] = formulas
    if grown:
        out["tables_extended"] = grown
    return out


def clear_range(wb, sheet, ref: str, what: str) -> dict:
    if what not in CLEAR_WHAT:
        raise InputError(f"what must be one of {', '.join(CLEAR_WHAT)}")
    ws = get_sheet(wb, sheet)
    min_col, min_row, max_col, max_row = bounds(ref, max_row=ws.max_row, max_col=ws.max_column)
    count = 0
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            if what in ("values", "all") and cell.value is not None:
                cell.value = None
                count += 1
            if what in ("formats", "all"):
                cell._style = StyleArray()
            if what == "all":
                cell.hyperlink = None
                cell.comment = None
    return {"sheet": ws.title, "range": a1_range(min_col, min_row, max_col, max_row), "values_cleared": count, "cleared": what}


def _translate(value, origin: str, dest: str):
    if isinstance(value, str) and value.startswith("=") and origin != dest:
        try:
            return Translator(value, origin=origin).translate_formula(dest)
        except Exception:
            return value
    return value


def copy_range(wb, sheet, source: str, destination: str, dest_sheet, what: str) -> dict:
    if what not in ("all", "values", "formats"):
        raise InputError("what must be all, values or formats")
    ws = get_sheet(wb, sheet)
    target = get_sheet(wb, dest_sheet) if dest_sheet else ws
    min_col, min_row, max_col, max_row = bounds(source, max_row=ws.max_row, max_col=ws.max_column)
    d_col, d_row, _, _ = bounds(destination)
    buffer = []
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        buffer.append([(c.value, copy(c._style), c.coordinate) for c in row])
    for i, row in enumerate(buffer):
        for j, (value, style, origin) in enumerate(row):
            cell = target.cell(d_row + i, d_col + j)
            if isinstance(cell, MergedCell):
                continue
            if what in ("all", "values"):
                cell.value = _translate(value, origin, cell.coordinate)
            if what in ("all", "formats"):
                cell._style = copy(style)
    end = a1_range(d_col, d_row, d_col + max_col - min_col, d_row + max_row - min_row)
    return {"from": f"{ws.title}!{a1_range(min_col, min_row, max_col, max_row)}", "to": f"{target.title}!{end}"}


def _sort_key(value, descending: bool):
    """Excel order: numbers, text, booleans; blanks always last."""
    if value is None or value == "":
        return (1, 0, 0)
    if isinstance(value, bool):
        rank, v = 2, int(value)
    elif isinstance(value, (int, float)):
        rank, v = 0, value
    elif isinstance(value, (dt.datetime, dt.date)):
        rank, v = 0, dt.datetime.combine(value, dt.time()).timestamp() if not isinstance(value, dt.datetime) else value.timestamp()
    else:
        rank, v = 1, str(value).lower()
    if descending:
        rank = {0: 2, 1: 1, 2: 0}[rank]
        v = -v if isinstance(v, (int, float)) else _Reverse(v)
    return (0, rank, v)


class _Reverse:
    def __init__(self, v):
        self.v = v

    def __lt__(self, other):
        return self.v > other.v

    def __eq__(self, other):
        return self.v == other.v


def sort_range(wb, sheet, ref: str, keys: list[dict], has_header: bool) -> dict:
    ws = get_sheet(wb, sheet)
    min_col, min_row, max_col, max_row = bounds(ref, max_row=ws.max_row, max_col=ws.max_column)
    if not keys:
        raise InputError("give at least one key, e.g. [{\"column\": \"B\", \"descending\": true}]")
    first = min_row + 1 if has_header else min_row
    if first > max_row:
        return {"sheet": ws.title, "rows_sorted": 0}
    for row in ws.iter_rows(min_row=first, max_row=max_row, min_col=min_col, max_col=max_col):
        if any(isinstance(c, MergedCell) for c in row):
            raise InputError("the range contains merged cells; unmerge them before sorting")
    header = [ws.cell(min_row, c).value for c in range(min_col, max_col + 1)] if has_header else []
    resolved = []
    for key in keys:
        col = key.get("column")
        if isinstance(col, str) and has_header and col in header:
            idx = header.index(col) + min_col
        else:
            idx = column_number(col)
        if not min_col <= idx <= max_col:
            raise InputError(f"sort column {col} is outside {ref}")
        resolved.append((idx, bool(key.get("descending", False))))
    rows = []
    for r in range(first, max_row + 1):
        cells = [ws.cell(r, c) for c in range(min_col, max_col + 1)]
        rows.append((r, [(c.value, copy(c._style), c.hyperlink, c.comment) for c in cells]))
    for idx, desc in reversed(resolved):
        rows.sort(key=lambda item: _sort_key(item[1][idx - min_col][0], desc))
    for new_r, (old_r, cells) in enumerate(rows, start=first):
        for j, (value, style, link, note) in enumerate(cells):
            cell = ws.cell(new_r, min_col + j)
            cell.value = _translate(value, a1(min_col + j, old_r), cell.coordinate)
            cell._style = style
            cell.hyperlink = copy(link) if link is not None else None
            cell.comment = copy(note) if note is not None else None
    return {"sheet": ws.title, "range": a1_range(min_col, first, max_col, max_row), "rows_sorted": len(rows)}


def replace_text(wb, sheet, find: str, replace: str, ref, match_case: bool, whole_cell: bool) -> dict:
    if not find:
        raise InputError("find is empty")
    sheets = [get_sheet(wb, sheet)] if sheet else list(wb.worksheets)
    changed = []
    for ws in sheets:
        if ref:
            min_col, min_row, max_col, max_row = bounds(ref, max_row=ws.max_row, max_col=ws.max_column)
            rows = ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col)
        else:
            rows = ws.iter_rows()
        for row in rows:
            for cell in row:
                v = cell.value
                if not isinstance(v, str) or v.startswith("=") or isinstance(cell, MergedCell):
                    continue
                new = _replace(v, find, replace, match_case, whole_cell)
                if new != v:
                    cell.value = new
                    changed.append(f"{ws.title}!{cell.coordinate}")
    out = {"cells_changed": len(changed), "cells": changed[:100]}
    if len(changed) > 100:
        out["more"] = len(changed) - 100
    return out


def _replace(text: str, find: str, repl: str, match_case: bool, whole_cell: bool) -> str:
    if whole_cell:
        same = text == find if match_case else text.lower() == find.lower()
        return repl if same else text
    if match_case:
        return text.replace(find, repl)
    out, low, needle, i = [], text.lower(), find.lower(), 0
    while True:
        j = low.find(needle, i)
        if j < 0:
            out.append(text[i:])
            return "".join(out)
        out.append(text[i:j] + repl)
        i = j + len(find)
