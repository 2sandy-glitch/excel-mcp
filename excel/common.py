"""Small helpers every excel/ module uses: find a sheet, parse A1 ranges,
turn cell values into JSON and JSON into cell values."""

import datetime as dt
import re
from decimal import Decimal

from openpyxl.cell.rich_text import CellRichText
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula

from agent.errors import InputError, NotFoundError

MAX_ROW = 1_048_576
MAX_COL = 16_384
ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
ISO_DATETIME = re.compile(r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(:\d{2}(\.\d+)?)?$")
SHEET_BAD_CHARS = re.compile(r"[\[\]:*?/\\]")


def get_sheet(wb, name: str | None):
    """The named worksheet, or the active one when name is empty."""
    if not name:
        return wb.active
    if name in wb.sheetnames:
        ws = wb[name]
    else:
        match = [n for n in wb.sheetnames if n.lower() == name.lower()]
        if not match:
            raise NotFoundError(f"no sheet '{name}'; sheets: {', '.join(wb.sheetnames)}")
        ws = wb[match[0]]
    if not hasattr(ws, "iter_rows"):
        raise InputError(f"'{name}' is a chart sheet, not a worksheet")
    return ws


def check_sheet_name(wb, name: str, ignore: str | None = None) -> str:
    name = (name or "").strip()
    if not name or len(name) > 31 or SHEET_BAD_CHARS.search(name) or name.startswith("'") or name.endswith("'"):
        raise InputError(f"'{name}' is not a valid sheet name (1-31 characters, none of [ ] : * ? / \\, no leading/trailing ')")
    taken = {n.lower() for n in wb.sheetnames if n != ignore}
    if name.lower() in taken:
        raise InputError(f"a sheet named '{name}' already exists")
    return name


def bounds(ref: str, max_row: int = MAX_ROW, max_col: int = MAX_COL) -> tuple[int, int, int, int]:
    """(min_col, min_row, max_col, max_row) for 'B2', 'A1:C9', 'A:C' or '2:10'.
    Whole columns/rows are clipped to max_row/max_col."""
    text = (ref or "").replace("$", "").strip().upper()
    if "!" in text:
        raise InputError(f"'{ref}': give the sheet in the sheet argument, not in the range")
    try:
        min_col, min_row, max_c, max_r = range_boundaries(text)
    except (ValueError, TypeError) as exc:
        raise InputError(f"'{ref}' is not a cell or range like B2, A1:C9, A:C or 2:10") from exc
    min_col = min_col or 1
    min_row = min_row or 1
    max_c = max_c or max_col
    max_r = max_r or max_row
    if min_col > max_c or min_row > max_r:
        raise InputError(f"'{ref}' is reversed; write it top-left to bottom-right")
    if max_c > MAX_COL or max_r > MAX_ROW:
        raise InputError(f"'{ref}' is beyond the last Excel cell XFD1048576")
    return min_col, min_row, max_c, max_r


def a1(col: int, row: int) -> str:
    return f"{get_column_letter(col)}{row}"


def a1_range(min_col: int, min_row: int, max_col: int, max_row: int) -> str:
    start, end = a1(min_col, min_row), a1(max_col, max_row)
    return start if start == end else f"{start}:{end}"


def column_number(col: str | int) -> int:
    if isinstance(col, int):
        if not 1 <= col <= MAX_COL:
            raise InputError(f"column {col} is out of range")
        return col
    text = str(col).strip().upper()
    if text.isdigit():
        return column_number(int(text))
    try:
        return column_index_from_string(text)
    except ValueError as exc:
        raise InputError(f"'{col}' is not a column letter") from exc


def used_bounds(ws) -> tuple[int, int, int, int] | None:
    """Bounds of the cells that hold something, or None for an empty sheet."""
    max_row, max_col = ws.max_row, ws.max_column
    if max_row == 1 and max_col == 1 and ws.cell(1, 1).value is None:
        return None
    return ws.min_column, ws.min_row, max_col, max_row


def strip_xlfn(formula: str) -> str:
    return formula.replace("_xlfn._xlws.", "").replace("_xlfn.", "").replace("_xlpm.", "")


def formula_text(value) -> str | None:
    if isinstance(value, ArrayFormula):
        return strip_xlfn(value.text or "")
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        return strip_xlfn(value)
    return None


def plain(value):
    """A cell value as JSON: dates ISO 8601, whole floats as ints."""
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return None
        return int(value) if value.is_integer() and abs(value) < 2**53 else value
    if isinstance(value, Decimal):
        return plain(float(value))
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        if isinstance(value, dt.datetime) and value.time() == dt.time(0):
            return value.date().isoformat()
        return value.isoformat()
    if isinstance(value, dt.timedelta):
        return str(value)
    if isinstance(value, (CellRichText, ArrayFormula)):
        return str(value) if isinstance(value, CellRichText) else formula_text(value)
    if isinstance(value, (int, str)):
        return value
    return str(value)


def parse_date(text: str):
    if ISO_DATE.match(text):
        return dt.date.fromisoformat(text)
    if ISO_DATETIME.match(text):
        return dt.datetime.fromisoformat(text.replace(" ", "T"))
    return None


def as_matrix(values) -> list[list]:
    """Accepts a scalar, a row (list) or rows (list of lists)."""
    if not isinstance(values, list):
        return [[values]]
    if not values:
        raise InputError("values is empty")
    if all(isinstance(r, list) for r in values):
        return values
    if any(isinstance(r, list) for r in values):
        raise InputError("values mixes rows and single values; give a list of rows")
    return [values]


def set_active(wb, ws) -> None:
    """Makes ws the open sheet and the only selected tab (Excel groups selected tabs)."""
    for sheet in wb.worksheets:
        sheet.sheet_view.tabSelected = sheet is ws
    wb.active = ws
