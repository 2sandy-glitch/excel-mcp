"""Changes to a workbook's shape that Excel follows with its references:
inserting/deleting rows and columns, and adding, renaming, copying and
deleting sheets. openpyxl moves cells but not references, so this module
rewrites formulas, defined names, chart series, validation, conditional
formats, merged cells, tables, filters, row heights, column widths, links
and picture/chart anchors itself."""

from copy import copy

from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import TableColumn

from agent.errors import InputError
from excel.common import check_sheet_name, column_number, get_sheet, set_active
from excel.formulas import REF_ERROR, quote_sheet, rewrite_operands, rewrite_ref_text, shift_address, split_sheet

SERIES_PARTS = ("val", "cat", "xVal", "yVal", "zVal", "tx")


# ------------------------------------------------------------ rewriting refs

def _rewrite_workbook(wb, mapper_for) -> int:
    """mapper_for(home_sheet_title or None) -> operand mapper. Rewrites every
    formula-like text in the workbook; returns how many cell formulas changed."""
    changed = 0
    for ws in wb.worksheets:
        mapper = mapper_for(ws.title)
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    new = rewrite_operands(v, mapper)
                    if new != v:
                        cell.value = new
                        changed += 1
                elif isinstance(v, ArrayFormula) and v.text:
                    new = rewrite_operands(v.text, mapper)
                    if new != v.text:
                        v.text = new
                        changed += 1
        for dv in ws.data_validations.dataValidation:
            for attr in ("formula1", "formula2"):
                text = getattr(dv, attr)
                if text:
                    setattr(dv, attr, rewrite_ref_text(text, mapper))
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                if rule.formula:
                    rule.formula = [rewrite_ref_text(f, mapper) for f in rule.formula]
        for name in list(ws.defined_names.values()):
            name.attr_text = rewrite_ref_text(name.attr_text, mapper)
        for chart in getattr(ws, "_charts", []):
            for series in chart.series:
                for part in SERIES_PARTS:
                    holder = getattr(series, part, None)
                    for sub in ("numRef", "strRef"):
                        ref = getattr(holder, sub, None) if holder is not None else None
                        if ref is not None and ref.f:
                            ref.f = rewrite_ref_text(ref.f, mapper_for(None))
    global_mapper = mapper_for(None)
    for name in list(wb.defined_names.values()):
        name.attr_text = rewrite_ref_text(name.attr_text, global_mapper)
    return changed


def _shift_mapper(target: str, axis: str, start: int, count: int, delete: bool):
    def mapper_for(home):
        def mapper(operand):
            sheet, address, prefix = split_sheet(operand)
            if sheet is not None and (sheet.startswith("[") or ":" in sheet):
                return None
            owner = sheet if sheet is not None else home
            if owner is None or owner.lower() != target.lower():
                return None
            new = shift_address(address, axis, start, count, delete)
            if new is None:
                return None
            return REF_ERROR if new == REF_ERROR else prefix + new
        return mapper
    return mapper_for


def _shift_sqref(sqref: str, axis, start, count, delete) -> str:
    kept = []
    for part in str(sqref).split():
        new = shift_address(part, axis, start, count, delete)
        if new is None:
            kept.append(part)
        elif new != REF_ERROR:
            kept.append(new)
    return " ".join(kept)


# ------------------------------------------------------- insert / delete

def _shift_tables(ws, axis, start, count, delete) -> list:
    """Moves/resizes tables; returns header cells to fill once cells have moved."""
    headers = []
    for name in list(ws.tables.keys()):
        table = ws.tables[name]
        cr = CellRange(table.ref)
        lo, hi = (cr.min_row, cr.max_row) if axis == "row" else (cr.min_col, cr.max_col)
        end = start + count - 1
        if delete and start <= lo and end >= hi:
            del ws.tables[name]
            continue
        if delete and axis == "row" and start <= cr.min_row <= end:
            raise InputError(f"the deleted rows include the header row of table {name} but not the whole table; delete the whole table range or fewer rows")
        new_ref = shift_address(table.ref, axis, start, count, delete)
        if axis == "col":
            headers += _resize_table_columns(table, cr, start, count, delete)
        table.ref = new_ref
        if table.autoFilter is not None:
            table.autoFilter.ref = new_ref
    return headers


def _resize_table_columns(table, cr, start, count, delete) -> list:
    """Keeps tableColumns in step with the table's width (Excel rejects a mismatch)."""
    cols = list(table.tableColumns)
    headers = []
    if delete:
        lo = max(start, cr.min_col)
        hi = min(start + count - 1, cr.max_col)
        if lo > hi:
            return headers
        cols = cols[: lo - cr.min_col] + cols[hi - cr.min_col + 1:]
    else:
        if not cr.min_col < start <= cr.max_col:
            return headers
        at = start - cr.min_col
        taken = {c.name for c in cols}
        new = []
        n = 1
        for _ in range(count):
            while f"Column{n}" in taken:
                n += 1
            taken.add(f"Column{n}")
            new.append(TableColumn(id=1, name=f"Column{n}"))
        cols = cols[:at] + new + cols[at:]
        if table.headerRowCount != 0:
            headers = [(cr.min_row, start + i, col.name) for i, col in enumerate(new)]
    for i, col in enumerate(cols, start=1):
        col.id = i
    table.tableColumns = cols
    return headers


def _shift_span(lo: int, hi: int, start: int, count: int, delete: bool, limit: int) -> tuple[int, int] | None:
    """New (lo, hi) of a run of rows/columns, or None when it was deleted."""
    if not delete:
        if lo >= start:
            lo += count
        if hi >= start:
            hi += count
        lo, hi = min(lo, limit), min(hi, limit)
        return (lo, hi) if lo <= hi and lo <= limit else None
    end = start + count - 1
    new_lo = lo if lo < start else (start if lo <= end else lo - count)
    new_hi = hi if hi < start else (start - 1 if hi <= end else hi - count)
    return (new_lo, new_hi) if new_lo <= new_hi else None


def _shift_dimensions(ws, axis, start, count, delete):
    """Row heights / column widths (with their styles, hidden and outline state) follow
    their rows and columns. Column settings are runs (min..max) and stay runs."""
    if axis == "row":
        saved = list(ws.row_dimensions.items())
        ws.row_dimensions.clear()
        for idx, dim in saved:
            span = _shift_span(idx, idx, start, count, delete, 1_048_576)
            if span:
                moved = copy(dim)
                moved.index = span[0]
                ws.row_dimensions[span[0]] = moved
        return
    saved = list(ws.column_dimensions.values())
    ws.column_dimensions.clear()
    for dim in saved:
        lo = dim.min or column_number(dim.index)
        hi = dim.max or lo
        span = _shift_span(lo, hi, start, count, delete, 16384)
        if span:
            moved = copy(dim)
            moved.min, moved.max = span
            moved.index = get_column_letter(span[0])
            ws.column_dimensions[moved.index] = moved


def _shift_anchors(ws, axis, start, count, delete):
    """Moves pictures and charts that sit at or after the change, like Excel."""
    for obj in list(getattr(ws, "_charts", [])) + list(getattr(ws, "_images", [])):
        anchor = obj.anchor
        if isinstance(anchor, str):
            new = shift_address(anchor, axis, start, count, delete)
            if new and new != REF_ERROR:
                obj.anchor = new
            continue
        for marker in (getattr(anchor, "_from", None), getattr(anchor, "to", None)):
            if marker is None:
                continue
            attr = "row" if axis == "row" else "col"
            pos = getattr(marker, attr) + 1
            if not delete and pos >= start:
                setattr(marker, attr, pos - 1 + count)
            elif delete and pos > start + count - 1:
                setattr(marker, attr, pos - 1 - count)
            elif delete and pos >= start:
                setattr(marker, attr, start - 1)


def insert_or_delete(wb, sheet: str | None, kind: str, start, count: int, delete: bool) -> dict:
    ws = get_sheet(wb, sheet)
    if kind not in ("rows", "columns"):
        raise InputError("kind must be 'rows' or 'columns'")
    if not isinstance(count, int) or count < 1:
        raise InputError("count must be 1 or more")
    axis = "row" if kind == "rows" else "col"
    if axis == "row":
        if not str(start).isdigit() or int(start) < 1:
            raise InputError("for rows, start is a row number such as 5")
        start = int(start)
    else:
        start = column_number(start)

    merged = [str(r) for r in ws.merged_cells.ranges]
    for ref in merged:
        ws.unmerge_cells(ref)

    headers = _shift_tables(ws, axis, start, count, delete)
    changed = _rewrite_workbook(wb, _shift_mapper(ws.title, axis, start, count, delete))

    if axis == "row":
        (ws.delete_rows if delete else ws.insert_rows)(start, count)
    else:
        (ws.delete_cols if delete else ws.insert_cols)(start, count)

    for row, col, text in headers:
        ws.cell(row, col).value = text
    for ref in merged:
        new = shift_address(ref, axis, start, count, delete)
        if new and new != REF_ERROR and ":" in new:
            ws.merge_cells(new)
    new_dvs = []
    for dv in ws.data_validations.dataValidation:
        sq = _shift_sqref(dv.sqref, axis, start, count, delete)
        if sq:
            dv.sqref = sq
            new_dvs.append(dv)
    ws.data_validations.dataValidation = new_dvs
    old_cf = ws.conditional_formatting
    ws.conditional_formatting = ConditionalFormattingList()
    for cf in old_cf:
        sq = _shift_sqref(cf.sqref, axis, start, count, delete)
        if sq:
            for rule in cf.rules:
                ws.conditional_formatting.add(sq, rule)
    if ws.auto_filter.ref:
        new = shift_address(ws.auto_filter.ref, axis, start, count, delete)
        ws.auto_filter.ref = None if new in (None, REF_ERROR) else new
    _shift_dimensions(ws, axis, start, count, delete)
    _shift_anchors(ws, axis, start, count, delete)
    for row in ws.iter_rows():
        for cell in row:
            if cell.hyperlink is not None:
                cell.hyperlink.ref = cell.coordinate

    label = str(start) if axis == "row" else get_column_letter(start)
    return {
        "sheet": ws.title,
        ("deleted" if delete else "inserted"): f"{count} {kind} at {label}",
        "formulas_updated": changed,
    }


# ----------------------------------------------------------------- sheets

def create_sheet(wb, name: str, index: int | None) -> dict:
    name = check_sheet_name(wb, name)
    ws = wb.create_sheet(name, index if index is None else max(0, index - 1))
    return {"sheet": ws.title, "position": wb.sheetnames.index(ws.title) + 1, "sheets": wb.sheetnames}


def _rename_mapper(old: str, replacement: str | None):
    def mapper_for(home):
        def mapper(operand):
            sheet, address, _ = split_sheet(operand)
            if sheet is None or sheet.lower() != old.lower():
                return None
            return REF_ERROR if replacement is None else f"{quote_sheet(replacement)}!{address}"
        return mapper
    return mapper_for


def rename_sheet(wb, old: str, new: str) -> dict:
    ws = get_sheet(wb, old)
    old_title = ws.title
    new = check_sheet_name(wb, new, ignore=old_title)
    changed = _rewrite_workbook(wb, _rename_mapper(old_title, new))
    ws.title = new
    return {"renamed": old_title, "to": new, "formulas_updated": changed}


def copy_sheet(wb, source: str, new: str) -> dict:
    ws = get_sheet(wb, source)
    new = check_sheet_name(wb, new)
    copied = wb.copy_worksheet(ws)
    copied.title = new
    wb.move_sheet(copied, wb.sheetnames.index(ws.title) + 1 - wb.sheetnames.index(copied.title))
    copied.freeze_panes = ws.freeze_panes
    for dv in ws.data_validations.dataValidation:
        copied.add_data_validation(copy(dv))
    for cf in ws.conditional_formatting:
        for rule in cf.rules:
            copied.conditional_formatting.add(str(cf.sqref), copy(rule))
    if ws.auto_filter.ref:
        copied.auto_filter.ref = ws.auto_filter.ref
    warnings = []
    left = []
    if ws.tables:
        left.append(f"{len(ws.tables)} table(s)")
    if getattr(ws, "_charts", None):
        left.append(f"{len(ws._charts)} chart(s)")
    if getattr(ws, "_images", None):
        left.append(f"{len(ws._images)} picture(s)")
    if left:
        warnings.append(f"not copied: {', '.join(left)} (cells, styles, merges, validation and conditional formats were)")
    return {"copied": ws.title, "to": new, "sheets": wb.sheetnames, "warnings": warnings}


def delete_sheet(wb, name: str) -> dict:
    ws = get_sheet(wb, name)
    visible = [s for s in wb.worksheets if s.sheet_state == "visible" and s is not ws]
    if not visible:
        raise InputError("cannot delete the last visible sheet")
    title = ws.title
    wb.remove(ws)
    changed = _rewrite_workbook(wb, _rename_mapper(title, None))
    if wb.active is None or wb.active.sheet_state != "visible":
        set_active(wb, visible[0])
    out = {"deleted": title, "sheets": wb.sheetnames}
    if changed:
        out["warnings"] = [f"{changed} formula(s) pointed at '{title}' and now show #REF!"]
    return out

