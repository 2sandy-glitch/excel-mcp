"""Read-only views of a workbook: an overview, cell values page by page, and
search. Values come from python-calamine (fast, the results Excel stored);
formulas and object details come from openpyxl."""

import os
from functools import lru_cache
from pathlib import Path

from python_calamine import CalamineWorkbook

from agent.errors import CalcError, NotFoundError
from excel import calc
from excel.common import a1, a1_range, bounds, formula_text, get_sheet, plain, used_bounds
from src import get_config
from src.store import inspect, load, open_elsewhere


# ------------------------------------------------------------ value cache

@lru_cache(maxsize=8)
def _sheet_rows(path_str: str, mtime_ns: int, size: int, sheet: str) -> tuple[tuple, ...]:
    book = CalamineWorkbook.from_path(path_str)
    rows = book.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
    return tuple(tuple(None if v == "" else v for v in row) for row in rows)


def sheet_values(path: Path, sheet: str) -> tuple[tuple, ...]:
    """Stored values of a sheet from A1, as rows (empty cells None)."""
    st = path.stat()
    try:
        return _sheet_rows(str(path), st.st_mtime_ns, st.st_size, sheet)
    except Exception as exc:
        raise NotFoundError(f"cannot read sheet '{sheet}' of {path.name}: {exc}") from exc


def _cell(rows, row: int, col: int):
    if row - 1 < len(rows):
        r = rows[row - 1]
        if col - 1 < len(r):
            return r[col - 1]
    return None


def _real_name(path: Path, sheet: str | None) -> tuple[str, list[str]]:
    wb = load(path, read_only=True)
    try:
        ws = get_sheet(wb, sheet)
        return ws.title, wb.sheetnames
    finally:
        wb.close()


# --------------------------------------------------------------- overview

def _anchor_cell(anchor) -> str | None:
    if isinstance(anchor, str):
        return anchor
    marker = getattr(anchor, "_from", None)
    return a1(marker.col + 1, marker.row + 1) if marker is not None else None


def describe_workbook(path: Path) -> dict:
    blocking, notes = inspect(path)
    wb = load(path)
    sheets = []
    for ws in wb.worksheets:
        b = used_bounds(ws)
        info = {
            "name": ws.title,
            "visible": ws.sheet_state,
            "used_range": a1_range(*b) if b else None,
            "rows": (b[3] - b[1] + 1) if b else 0,
            "columns": (b[2] - b[0] + 1) if b else 0,
        }
        if ws.freeze_panes:
            info["frozen_at"] = ws.freeze_panes
        if ws.auto_filter.ref:
            info["auto_filter"] = ws.auto_filter.ref
        if ws.tables:
            info["tables"] = [{"name": t.name, "range": t.ref} for t in ws.tables.values()]
        charts = getattr(ws, "_charts", [])
        if charts:
            info["charts"] = [{"index": i + 1, "type": c.tagname, "at": _anchor_cell(c.anchor)} for i, c in enumerate(charts)]
        if getattr(ws, "_images", None):
            info["pictures"] = len(ws._images)
        if ws.merged_cells.ranges:
            info["merged_ranges"] = len(ws.merged_cells.ranges)
        cf = sum(len(c.rules) for c in ws.conditional_formatting)
        if cf:
            info["conditional_formats"] = cf
        if ws.data_validations.dataValidation:
            info["data_validations"] = len(ws.data_validations.dataValidation)
        if ws.protection.sheet:
            info["protected"] = True
        local = [{"name": n, "refers_to": d.attr_text} for n, d in ws.defined_names.items()]
        if local:
            info["names"] = local
        sheets.append(info)
    for cs in wb.chartsheets:
        sheets.append({"name": cs.title, "kind": "chart sheet"})
    out = {
        "path": str(path),
        "size_bytes": os.path.getsize(path),
        "sheets": sheets,
        "active_sheet": wb.active.title if wb.active is not None else None,
        "defined_names": [{"name": n, "refers_to": d.attr_text} for n, d in wb.defined_names.items()],
    }
    if getattr(wb, "vba_archive", None) is not None:
        out["has_macros"] = True
    props = wb.properties
    meta = {k: plain(getattr(props, k, None)) for k in ("title", "creator", "lastModifiedBy", "modified")}
    meta = {k: v for k, v in meta.items() if v}
    if meta:
        out["properties"] = meta
    if blocking:
        out["edit_would_drop"] = blocking
    if notes:
        out["notes"] = notes
    if open_elsewhere(path):
        out["open_in_another_program"] = True
    return out


# ------------------------------------------------------------------ reads

def read_range(path: Path, sheet: str | None, ref: str | None, formulas: bool, calculate: bool) -> dict:
    wb = load(path, read_only=True)
    try:
        ws = get_sheet(wb, sheet)
        title = ws.title
        stored = sheet_values(path, title)
        extent = _content_extent(ws, stored)
        if extent is None:
            return {"sheet": title, "range": None, "rows": [], "note": "the sheet is empty"}
        if ref:
            min_col, min_row, max_col, max_row = bounds(ref, max_row=extent[3], max_col=extent[2])
        else:
            min_col, min_row, max_col, max_row = extent
        width = max_col - min_col + 1
        per_page = max(1, get_config("read")["page_cells"] // width)
        last = min(max_row, min_row + per_page - 1)

        texts: dict[str, str] = {}
        for row in ws.iter_rows(min_row=min_row, max_row=last, min_col=min_col, max_col=max_col):
            for cell in row:
                text = formula_text(getattr(cell, "value", None))
                if text:
                    texts[a1(cell.column, cell.row)] = text
    finally:
        wb.close()

    rows = [[_cell(stored, r, c) for c in range(min_col, max_col + 1)] for r in range(min_row, last + 1)]
    missing = [coord for coord in texts if _cell(stored, *_rc(coord)) is None]
    out: dict = {"sheet": title, "range": a1_range(min_col, min_row, max_col, last)}
    if missing and calculate:
        try:
            calc_rows = sheet_values(calc.calculated_copy(path), title)
            for coord in missing:
                r, c = _rc(coord)
                rows[r - min_row][c - min_col] = _cell(calc_rows, r, c)
            out["calculated_here"] = {"cells": len(missing), "by": "LibreOffice", "note": "the file has no stored results for these formulas; Excel will show the same after it recalculates"}
            missing = []
        except CalcError as exc:
            out["calc_error"] = str(exc)
    out["rows"] = [[plain(v) for v in row] for row in rows]
    if formulas and texts:
        out["formulas"] = texts
    if missing:
        out["uncalculated"] = missing[:50]
    if last < max_row:
        out["next_range"] = a1_range(min_col, last + 1, max_col, max_row)
    return out


def _content_extent(ws, stored) -> tuple[int, int, int, int] | None:
    """(min_col, min_row, max_col, max_row) of cells holding a value or formula.
    Declared sheet sizes are often padded by formatting, so this looks at content."""
    min_col = min_row = None
    max_col = max_row = 0
    for r, row in enumerate(stored, start=1):
        for c, v in enumerate(row, start=1):
            if v is not None:
                min_row = r if min_row is None else min_row
                min_col = c if min_col is None else min(min_col, c)
                max_row, max_col = r, max(max_col, c)
    for row in ws.iter_rows():
        for cell in row:
            if formula_text(getattr(cell, "value", None)):
                r, c = cell.row, cell.column
                min_row = r if min_row is None else min(min_row, r)
                min_col = c if min_col is None else min(min_col, c)
                max_row, max_col = max(max_row, r), max(max_col, c)
    if min_row is None:
        return None
    return min_col, min_row, max_col, max_row


def _rc(coord: str) -> tuple[int, int]:
    min_col, min_row, _, _ = bounds(coord)
    return min_row, min_col


def find_cells(path: Path, query: str, sheet: str | None, exact: bool, match_case: bool, in_formulas: bool) -> dict:
    limit = get_config("read")["max_find_hits"]
    title, names = _real_name(path, sheet) if sheet else (None, None)
    if names is None:
        wb = load(path, read_only=True)
        names = [ws.title for ws in wb.worksheets]
        wb.close()
    targets = [title] if title else names
    needle = query if match_case else query.lower()
    hits = []
    more = False

    def matches(text: str) -> bool:
        hay = text if match_case else text.lower()
        return hay == needle if exact else needle in hay

    def candidates():
        if in_formulas:
            wb = load(path, read_only=True)
            try:
                for name in targets:
                    for row in wb[name].iter_rows():
                        for cell in row:
                            text = formula_text(getattr(cell, "value", None))
                            if text:
                                yield {"sheet": name, "cell": a1(cell.column, cell.row), "formula": text}, text
            finally:
                wb.close()
            return
        for name in targets:
            for r, row in enumerate(sheet_values(path, name), start=1):
                for c, value in enumerate(row, start=1):
                    if value is not None:
                        shown = plain(value)
                        yield {"sheet": name, "cell": a1(c, r), "value": shown}, str(shown)

    for hit, text in candidates():
        if matches(text):
            if len(hits) >= limit:
                more = True
                break
            hits.append(hit)
    out = {"query": query, "hits": hits}
    if more:
        out["more"] = f"stopped at {limit} hits; narrow the search with sheet or exact"
    return out
