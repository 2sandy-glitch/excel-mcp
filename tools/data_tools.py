"""Data tools: profile and query a sheet as a table; CSV in and out."""

import csv

from agent.errors import InputError
from agent.registry import run
from excel import analysis
from excel.common import get_sheet
from src import paths, store



def _title(path, sheet):
    wb = store.load(path, read_only=True)
    try:
        return get_sheet(wb, sheet).title
    finally:
        wb.close()


def profile_sheet(path: str, sheet: str | None = None, header_row: int = 1, range: str | None = None) -> dict:
    """Summarise a sheet that holds a table of records: for each column its type, filled and
    empty counts, distinct values, min/max/mean/sum for numbers, date span, most common text
    values and samples. Headers are on header_row, or the first row of `range`."""
    def go():
        p = paths.workbook_path(path)
        return analysis.profile(p, _title(p, sheet), header_row, range)
    return run(go)


def query_sheet(
    path: str,
    sheet: str | None = None,
    header_row: int = 1,
    range: str | None = None,
    filters: list[dict] | None = None,
    group_by: list[str] | None = None,
    aggregations: dict[str, str] | None = None,
    columns: list[str] | None = None,
    sort_by: list[str] | None = None,
    descending: bool = False,
    limit: int | None = None,
    output_sheet: str | None = None,
    force: bool = False,
) -> dict:
    """Query a sheet of records by its header names, like a filtered pivot:
    filters [{"column": "Region", "op": "eq", "value": "South"}] with op eq, ne, gt, ge, lt, le,
    between ([lo, hi]), in / not_in (list), contains, not_contains, startswith, endswith, empty,
    not_empty (dates as YYYY-MM-DD); group_by ["Region"]; aggregations {"Amount": "sum"} with sum,
    mean, median, min, max, count, nunique, std; columns to keep; sort_by; limit rows returned.
    output_sheet writes the whole result to that sheet (created or overwritten from A1)."""
    def go():
        p = paths.workbook_path(path)
        spec = {"filters": filters, "group_by": group_by, "aggregations": aggregations, "columns": columns, "sort_by": sort_by, "descending": descending}
        frame = analysis.query(p, _title(p, sheet), header_row, range, spec)
        out = analysis.query_result(frame, limit)
        if output_sheet:
            out |= store.apply(p, lambda wb: analysis.write_frame(wb, frame, output_sheet, "A1"), force)
        return out
    return run(go)


def import_csv(path: str, csv_path: str, sheet: str, start: str = "A1", delimiter: str | None = None, encoding: str = "utf-8-sig", text_columns: list[str] | None = None, force: bool = False) -> dict:
    """Load a CSV/TSV file into a sheet (created if missing) from `start`, overwriting cells.
    Numbers and TRUE/FALSE become values; codes with leading zeros (007) stay text, as do
    text_columns (e.g. ["A", "D"]). The delimiter is detected unless given."""
    def go():
        p = paths.workbook_path(path)
        src = paths.other_file(csv_path, [".csv", ".tsv", ".txt"], must_exist=True)
        try:
            rows = analysis.read_csv(src, delimiter, encoding)
        except UnicodeDecodeError as exc:
            raise InputError(f"{src.name} is not {encoding}; pass the right encoding (e.g. cp1252, latin-1)") from exc
        return store.apply(p, lambda wb: analysis.import_rows(wb, rows, sheet, start, text_columns or []), force)
    return run(go)


def export_csv(path: str, csv_path: str, sheet: str | None = None, range: str | None = None, delimiter: str = ",", overwrite: bool = False) -> dict:
    """Save a sheet or range (stored values, not formulas) as a UTF-8 CSV file, like Save As CSV."""
    def go():
        p = paths.workbook_path(path)
        out = paths.other_file(csv_path, [".csv", ".tsv", ".txt"], must_exist=False)
        if out.exists() and not overwrite:
            raise InputError(f"{out} exists; pass overwrite=true to replace it")
        rows = analysis.export_rows(p, _title(p, sheet), range)
        with open(out, "w", newline="", encoding="utf-8") as fh:
            writer = csv.writer(fh, delimiter=delimiter)
            for row in rows:
                writer.writerow(["" if v is None else v for v in row])
        return {"csv_path": str(out), "rows": len(rows), "columns": max((len(r) for r in rows), default=0)}
    return run(go)


TOOLS = [
    (profile_sheet, "read"),
    (query_sheet, "write"),
    (import_csv, "write"),
    (export_csv, "write"),
]
