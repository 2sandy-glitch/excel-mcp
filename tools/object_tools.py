"""Object tools: tables, charts, conditional formats, data validation, names, notes."""

from agent.registry import run
from excel import objects
from src import paths, store

Value = str | int | float | bool


def create_table(path: str, range: str, name: str, sheet: str | None = None, style: str = "TableStyleMedium2", striped: bool = True, force: bool = False) -> dict:
    """Turn a range (header row + data) into an Excel table with filter buttons and banded rows.
    name must be unique in the workbook (e.g. Sales). Blank or repeated headers are fixed.
    style: any Excel table style name, e.g. TableStyleLight9, TableStyleMedium2, TableStyleDark1."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.create_table(wb, sheet, range, name, style, striped), force))


def delete_table(path: str, name: str, sheet: str | None = None, force: bool = False) -> dict:
    """Turn a table back into a plain range; its cells and formatting stay."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.delete_table(wb, sheet, name), force))


def create_chart(
    path: str,
    data_range: str,
    chart_type: str = "column",
    sheet: str | None = None,
    data_sheet: str | None = None,
    anchor: str | None = None,
    title: str | None = None,
    x_title: str | None = None,
    y_title: str | None = None,
    stacked: bool = False,
    data_labels: bool = False,
    legend: bool = True,
    lines: bool = False,
    width: float = 16,
    height: float = 8,
    force: bool = False,
) -> dict:
    """Add a chart. data_range: header row on top, categories (or x values) in the first column,
    one series per further column, e.g. 'A1:C13'. chart_type: column, bar, line, area, pie,
    doughnut, scatter. The chart is placed on `sheet` at `anchor` (top-left cell, default right of
    the data); data may come from data_sheet. width/height in cm. lines=true joins scatter points."""
    opts = {k: v for k, v in locals().items() if k not in ("path", "sheet", "force")}
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.create_chart(wb, sheet, opts), force))


def delete_chart(path: str, index: int, sheet: str | None = None, force: bool = False) -> dict:
    """Remove a chart by its 1-based index on the sheet (see describe_workbook); data stays."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.delete_chart(wb, sheet, index), force))


def add_conditional_format(
    path: str,
    range: str,
    kind: str,
    sheet: str | None = None,
    operator: str | None = None,
    values: list[Value] | None = None,
    formula: str | None = None,
    text: str | None = None,
    rank: int | None = None,
    percent: bool = False,
    colors: list[str] | None = None,
    bar_color: str | None = None,
    fill_color: str | None = None,
    font_color: str | None = None,
    bold: bool = False,
    stop_if_true: bool = False,
    force: bool = False,
) -> dict:
    """Highlight cells by rule. kind:
    cell_is (operator gt/ge/lt/le/eq/ne/between/not_between, values [x] or [low, high]);
    formula (true/false formula written for the range's top-left cell, e.g. =$D2<TODAY());
    contains_text (text); duplicates; unique; top / bottom (rank, percent);
    color_scale (colors: 2 or 3 hex, low to high); data_bar (bar_color).
    Highlight style: fill_color / font_color / bold (default light red with dark red text)."""
    opts = {k: v for k, v in locals().items() if k not in ("path", "range", "kind", "sheet", "force")}
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.add_conditional_format(wb, sheet, range, kind, opts), force))


def add_data_validation(
    path: str,
    range: str,
    kind: str,
    sheet: str | None = None,
    items: list[str] | None = None,
    source: str | None = None,
    operator: str | None = None,
    values: list[Value] | None = None,
    formula: str | None = None,
    allow_blank: bool = True,
    prompt: str | None = None,
    prompt_title: str | None = None,
    error: str | None = None,
    error_title: str | None = None,
    error_style: str = "stop",
    force: bool = False,
) -> dict:
    """Restrict what can be typed in a range. kind: list (dropdown from items ["Open", "Closed"]
    or from source 'Lists!$A$2:$A$20'); whole, decimal, date, time, text_length (operator
    between/not_between/gt/ge/lt/le/eq/ne with values; dates as YYYY-MM-DD); custom (formula).
    prompt shows a hint on selection; error is the message on bad input
    (error_style stop, warning or information)."""
    opts = {k: v for k, v in locals().items() if k not in ("path", "range", "kind", "sheet", "force")}
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.add_data_validation(wb, sheet, range, kind, opts), force))


def set_defined_name(path: str, name: str, refers_to: str | None = None, sheet_scope: str | None = None, delete: bool = False, force: bool = False) -> dict:
    """Create or change a named range or constant (Formulas > Name Manager), e.g. name 'TaxRate',
    refers_to '0.18' or 'Inputs!$B$2'. sheet_scope limits it to one sheet. delete=true removes it."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.set_defined_name(wb, name, refers_to, sheet_scope, delete), force))


def set_note(path: str, cell: str, text: str | None = None, sheet: str | None = None, author: str | None = None, force: bool = False) -> dict:
    """Add or replace the note (comment) on a cell; empty text removes it."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: objects.set_note(wb, sheet, cell, text, author), force))


TOOLS = [
    (create_table, "write"),
    (delete_table, "write"),
    (create_chart, "write"),
    (delete_chart, "destructive"),
    (add_conditional_format, "write"),
    (add_data_validation, "write"),
    (set_defined_name, "write"),
    (set_note, "write"),
]
