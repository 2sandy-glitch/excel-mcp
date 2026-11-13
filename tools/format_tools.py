"""Formatting tools: cell formats, merging, sheet layout."""

from agent.registry import run
from excel import style
from src import paths, store


def format_range(
    path: str,
    range: str,
    sheet: str | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    underline: bool | None = None,
    strike: bool | None = None,
    font_size: float | None = None,
    font_name: str | None = None,
    font_color: str | None = None,
    fill_color: str | None = None,
    number_format: str | None = None,
    h_align: str | None = None,
    v_align: str | None = None,
    wrap: bool | None = None,
    indent: int | None = None,
    rotation: int | None = None,
    border: str | None = None,
    border_color: str | None = None,
    border_where: str = "all",
    force: bool = False,
) -> dict:
    """Format a range; only the options given change. Colours are hex (#1F4E78); fill_color
    'none' removes the fill. number_format is an Excel code ('#,##0.00', 'dd-mmm-yyyy') or a
    preset: integer, number, thousands, percent, percent2, date, datetime, time, text, inr, usd, eur.
    h_align: left/center/right/justify; v_align: top/center/bottom. border: thin, medium, thick,
    dashed, dotted, double, hair or none, applied to border_where: all, outline, inner, top,
    bottom, left or right."""
    opts = {k: v for k, v in locals().items() if k not in ("path", "range", "sheet", "force")}
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: style.format_range(wb, sheet, range, opts), force))


def merge_cells(path: str, range: str, sheet: str | None = None, unmerge: bool = False, force: bool = False) -> dict:
    """Merge a range into one cell (only the top-left value is kept, as in Excel), or with
    unmerge=true split every merged range that overlaps it."""
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: style.merge_cells(wb, sheet, range, unmerge), force))


def set_sheet_layout(
    path: str,
    sheet: str | None = None,
    column_widths: dict[str, float] | None = None,
    autofit_columns: list[str] | None = None,
    row_heights: dict[str, float] | None = None,
    freeze: str | None = None,
    auto_filter: str | None = None,
    tab_color: str | None = None,
    hidden: bool | None = None,
    zoom: int | None = None,
    gridlines: bool | None = None,
    activate: bool | None = None,
    force: bool = False,
) -> dict:
    """Sheet layout; only the options given change. column_widths {"A": 18}; autofit_columns
    ["A", "C"] or ["all"] sizes columns to their contents; row_heights {"1": 30}; freeze 'B2'
    keeps rows above and columns left of B2 in view ('' unfreezes); auto_filter 'A1:F200'
    adds filter buttons ('' removes); tab_color hex; hidden; zoom 10-400; gridlines;
    activate=true makes it the sheet that opens first."""
    opts = {k: v for k, v in locals().items() if k not in ("path", "sheet", "force")}
    return run(lambda: store.apply(paths.workbook_path(path), lambda wb: style.set_sheet_layout(wb, sheet, opts), force))


TOOLS = [
    (format_range, "write"),
    (merge_cells, "write"),
    (set_sheet_layout, "write"),
]
