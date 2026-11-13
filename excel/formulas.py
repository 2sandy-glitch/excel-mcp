"""Formula text: find the cell references in a formula and rewrite them (for
inserted/deleted rows and columns, renamed or deleted sheets), refuse unsafe
functions, and add the _xlfn. prefixes Excel needs for newer functions."""

import re
from functools import lru_cache

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import column_index_from_string, get_column_letter

from agent.errors import InputError
from src import get_config

POINT = re.compile(r"^(\$?)([A-Za-z]{1,3})?(\$?)([0-9]{1,7})?$")
PLAIN_SHEET = re.compile(r"^[A-Za-z_][A-Za-z0-9_.]*$")
LOOKS_LIKE_CELL = re.compile(r"^[A-Za-z]{1,3}[0-9]+$|^[Rr][0-9]*[Cc][0-9]*$")
REF_ERROR = "#REF!"


def quote_sheet(name: str) -> str:
    if PLAIN_SHEET.match(name) and not LOOKS_LIKE_CELL.match(name):
        return name
    return "'" + name.replace("'", "''") + "'"


def split_sheet(operand: str) -> tuple[str | None, str, str]:
    """('Sheet', 'A1:B2', original prefix incl. '!') - sheet None when absent."""
    if "!" not in operand:
        return None, operand, ""
    idx = operand.rfind("!")
    prefix, address = operand[: idx + 1], operand[idx + 1:]
    sheet = prefix[:-1]
    if sheet.startswith("'") and sheet.endswith("'") and len(sheet) >= 2:
        sheet = sheet[1:-1].replace("''", "'")
    return sheet, address, prefix


def _point(text: str):
    m = POINT.match(text)
    if not m or (m.group(2) is None and m.group(4) is None):
        return None
    col = column_index_from_string(m.group(2).upper()) if m.group(2) else None
    if col is not None and col > 16384:
        return None
    row = int(m.group(4)) if m.group(4) else None
    if row is not None and not 1 <= row <= 1_048_576:
        return None
    return [m.group(1), col, m.group(3), row]


def _render(p) -> str:
    col = f"{p[0]}{get_column_letter(p[1])}" if p[1] is not None else ""
    row = f"{p[2]}{p[3]}" if p[3] is not None else ""
    return col + row


def shift_address(address: str, axis: str, start: int, count: int, delete: bool) -> str | None:
    """Moves an A1 address for `count` rows/columns (axis 'row'/'col') inserted
    before, or deleted from, index `start`. Returns None when the text is not
    an address (a name, a table reference) and '#REF!' when it was deleted."""
    parts = address.split(":")
    if len(parts) > 2:
        return None
    pts = [_point(p) for p in parts]
    if any(p is None for p in pts):
        return None
    if len(pts) == 1 and (pts[0][1] is None or pts[0][3] is None):
        return None
    i = 3 if axis == "row" else 1
    end = start + count - 1
    if not delete:
        for p in pts:
            if p[i] is not None and p[i] >= start:
                p[i] += count
        if any(p[i] is not None and p[i] > (1_048_576 if axis == "row" else 16384) for p in pts):
            return REF_ERROR
        return ":".join(_render(p) for p in pts)
    if len(pts) == 1:
        p = pts[0]
        if start <= p[i] <= end:
            return REF_ERROR
        if p[i] > end:
            p[i] -= count
        return _render(p)
    a, b = pts
    if a[i] is None or b[i] is None:
        return address
    lo, hi = sorted((a[i], b[i]))
    if lo >= start and hi <= end:
        return REF_ERROR
    new_lo = lo if lo < start else (start if lo <= end else lo - count)
    new_hi = hi if hi < start else (start - 1 if hi <= end else hi - count)
    a[i], b[i] = new_lo, new_hi
    return f"{_render(a)}:{_render(b)}"


def rewrite_operands(formula: str, mapper) -> str:
    """Applies mapper(operand_text) -> new text | None to every range operand."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    try:
        tok = Tokenizer(formula)
    except Exception:
        return formula
    changed = False
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            new = mapper(t.value)
            if new is not None and new != t.value:
                t.value = new
                changed = True
    return tok.render() if changed else formula


def rewrite_ref_text(text: str, mapper) -> str:
    """Same as rewrite_operands for a reference without '=' (defined names, chart series)."""
    if not text:
        return text
    out = rewrite_operands("=" + text, mapper)
    return out[1:]


def check_formula(formula: str, allow_external: bool) -> None:
    """Refuses functions that call out to the network or other programs."""
    if allow_external:
        return
    blocked = set(get_config("formulas")["blocked_functions"])
    try:
        tok = Tokenizer(formula)
    except Exception as exc:
        raise InputError(f"cannot parse formula {formula!r}: {exc}") from exc
    for t in tok.items:
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            name = t.value[:-1].upper().replace("_XLFN.", "")
            if name in blocked:
                raise InputError(f"{name}() reaches outside the workbook and is blocked; pass allow_external_formulas=true if the user really wants it")
        if t.type == Token.OPERAND and t.subtype == Token.RANGE and "|" in t.value:
            raise InputError("DDE links (program|topic!item) are blocked; pass allow_external_formulas=true if the user really wants it")


def add_prefixes(formula: str) -> str:
    """'=XLOOKUP(...)' -> '=_xlfn.XLOOKUP(...)' as Excel stores it (else #NAME?)."""
    cfg = get_config("formulas")
    xlfn = set(cfg["xlfn_functions"])
    xlws = set(cfg["xlws_functions"])
    try:
        tok = Tokenizer(formula)
    except Exception:
        return formula
    changed = False
    for t in tok.items:
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            name = t.value[:-1]
            upper = name.upper()
            if upper in xlws:
                t.value = f"_xlfn._xlws.{upper}("
                changed = True
            elif upper in xlfn:
                t.value = f"_xlfn.{upper}("
                changed = True
    return tok.render() if changed else formula


@lru_cache(maxsize=1)
def _bare_new_function() -> re.Pattern:
    cfg = get_config("formulas")
    names = sorted(cfg["xlfn_functions"] + cfg["xlws_functions"], key=len, reverse=True)
    return re.compile(r"(?<![A-Za-z0-9_.])(" + "|".join(re.escape(n) for n in names) + r")\s*\(", re.IGNORECASE)


def prefix_workbook(wb) -> int:
    """Adds missing _xlfn. prefixes to every formula in the workbook. Files made by
    other tools often store e.g. MINIFS( bare; Excel then shows #NAME? once it
    recalculates, which it does after any save here. Returns cells fixed."""
    bare = _bare_new_function()
    fixed = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("=") and bare.search(v):
                    new = add_prefixes(v)
                    if new != v:
                        cell.value = new
                        fixed += 1
    return fixed
