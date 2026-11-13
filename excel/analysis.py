"""Looking at a sheet as a data table (header row + records) with pandas:
profile its columns, query it (filter, group, aggregate, sort), and move data
between CSV files and sheets. Queries are structured arguments, never code."""

import csv
import datetime as dt
import re
from pathlib import Path

import pandas as pd
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font

from agent.errors import InputError, NotFoundError
from excel.common import a1, bounds, check_sheet_name, column_number, get_sheet, plain
from excel.reader import sheet_values
from excel.writer import set_cell
from src import get_config

FILTER_OPS = ("eq", "ne", "gt", "ge", "lt", "le", "between", "in", "not_in", "contains", "not_contains", "startswith", "endswith", "empty", "not_empty")
AGGREGATES = ("sum", "mean", "median", "min", "max", "count", "nunique", "std")
NUMBER = re.compile(r"^-?(0|[1-9]\d*)(\.\d+)?([eE][-+]?\d+)?$")


def load_frame(path: Path, sheet_title: str, header_row: int, ref: str | None) -> pd.DataFrame:
    """The sheet's stored values as a DataFrame; header_row is 1-based."""
    rows = sheet_values(path, sheet_title)
    if ref:
        min_col, min_row, max_col, max_row = bounds(ref, max_row=max(len(rows), 1), max_col=max((len(r) for r in rows), default=1))
        header_row = min_row
    else:
        min_col, min_row = 1, header_row
        max_row = len(rows)
        max_col = max((len(r) for r in rows), default=0)
    if header_row > len(rows) or max_col == 0:
        raise InputError(f"{sheet_title} has no data at row {header_row}")
    width = max_col - min_col + 1

    def cut(r):
        row = list(rows[r - 1][min_col - 1:max_col]) if r - 1 < len(rows) else []
        return row + [None] * (width - len(row))

    header = cut(header_row)
    names, seen = [], set()
    for i, h in enumerate(header):
        base = str(plain(h)).strip() if h is not None and str(h).strip() else f"Column{min_col + i}"
        name, n = base, 2
        while name in seen:
            name, n = f"{base}_{n}", n + 1
        seen.add(name)
        names.append(name)
    body = [cut(r) for r in range(header_row + 1, max_row + 1)]
    while body and all(v is None for v in body[-1]):
        body.pop()
    frame = pd.DataFrame(body, columns=names)
    keep = [c for c, h in zip(names, header) if h is not None or frame[c].notna().any()]
    return frame[keep]


def _col(frame: pd.DataFrame, name: str) -> str:
    if name in frame.columns:
        return name
    lower = {c.lower(): c for c in frame.columns}
    if str(name).lower() in lower:
        return lower[str(name).lower()]
    raise NotFoundError(f"no column '{name}'; columns: {', '.join(map(str, frame.columns))}")


def _records(frame: pd.DataFrame) -> dict:
    out = []
    for row in frame.itertuples(index=False):
        out.append([_json(v) for v in row])
    return {"columns": [str(c) for c in frame.columns], "rows": out}


def _json(v):
    if v is None:
        return None
    if isinstance(v, pd.Timestamp):
        return plain(v.to_pydatetime())
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):
        try:
            v = v.item()
        except (ValueError, AttributeError):
            pass
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    return plain(v)


def profile(path: Path, sheet_title: str, header_row: int, ref: str | None) -> dict:
    cfg = get_config("read")
    frame = load_frame(path, sheet_title, header_row, ref)
    columns = []
    for name in frame.columns:
        s = frame[name]
        filled = s.dropna()
        info = {"column": str(name), "filled": int(filled.size), "empty": int(s.size - filled.size), "distinct": int(filled.astype(str).nunique())}
        numeric = pd.to_numeric(filled, errors="coerce")
        dates = filled[filled.map(lambda v: isinstance(v, (dt.date, dt.datetime, pd.Timestamp)))]
        if filled.size and numeric.notna().all() and not filled.map(lambda v: isinstance(v, bool)).any():
            info.update(type="number", min=_json(numeric.min()), max=_json(numeric.max()), mean=round(float(numeric.mean()), 4), sum=_json(numeric.sum()))
        elif filled.size and dates.size == filled.size:
            info.update(type="date", min=_json(min(dates)), max=_json(max(dates)))
        elif filled.size:
            mixed = numeric.notna().sum()
            info["type"] = "text" if not mixed else "mixed"
            if mixed:
                info["numbers_in_text_column"] = int(mixed)
            top = filled.astype(str).value_counts().head(cfg["profile_top_values"])
            info["top_values"] = [{"value": k, "count": int(v)} for k, v in top.items()]
        else:
            info["type"] = "empty"
        info["samples"] = [_json(v) for v in filled.head(cfg["profile_samples"])]
        columns.append(info)
    return {"sheet": sheet_title, "header_row": header_row, "records": int(len(frame)), "columns": columns}


def _mask(frame: pd.DataFrame, f: dict) -> pd.Series:
    col = _col(frame, f.get("column", ""))
    op = f.get("op", "eq")
    if op not in FILTER_OPS:
        raise InputError(f"filter op must be one of {', '.join(FILTER_OPS)}")
    s = frame[col]
    value = f.get("value")
    if op == "empty":
        return s.isna() | (s.astype(str).str.strip() == "")
    if op == "not_empty":
        return ~(s.isna() | (s.astype(str).str.strip() == ""))
    if op in ("contains", "not_contains", "startswith", "endswith"):
        text = s.astype(str).str.lower()
        needle = str(value).lower()
        hit = {"contains": text.str.contains(needle, regex=False), "not_contains": ~text.str.contains(needle, regex=False),
               "startswith": text.str.startswith(needle), "endswith": text.str.endswith(needle)}[op]
        return hit & s.notna() if op != "not_contains" else hit
    if op in ("in", "not_in"):
        if not isinstance(value, list):
            raise InputError(f"{op} needs value as a list")
        wanted = {str(v).lower() for v in value}
        hit = s.map(lambda v: str(plain(v)).lower() in wanted)
        return hit if op == "in" else ~hit
    target = _comparable(s, value)
    series = _comparable_series(s, value)
    if op == "between":
        if not isinstance(value, list) or len(value) != 2:
            raise InputError("between needs value as [low, high]")
        lo, hi = _comparable(s, value[0]), _comparable(s, value[1])
        return (series >= lo) & (series <= hi)
    return {"eq": series == target, "ne": series != target, "gt": series > target, "ge": series >= target, "lt": series < target, "le": series <= target}[op].fillna(False)


def _comparable(s, value):
    if isinstance(value, str):
        try:
            return pd.Timestamp(dt.date.fromisoformat(value)) if re.match(r"^\d{4}-\d{2}-\d{2}", value) else value
        except ValueError:
            return value
    return value


def _comparable_series(s: pd.Series, value):
    probe = value[0] if isinstance(value, list) and value else value
    if isinstance(probe, (int, float)) and not isinstance(probe, bool):
        return pd.to_numeric(s, errors="coerce")
    if isinstance(_comparable(s, probe), pd.Timestamp):
        return pd.to_datetime(s, errors="coerce")
    return s


def query(path: Path, sheet_title: str, header_row: int, ref: str | None, spec: dict) -> pd.DataFrame:
    frame = load_frame(path, sheet_title, header_row, ref)
    for f in spec.get("filters") or []:
        frame = frame[_mask(frame, f)]
    group_by = [_col(frame, g) for g in spec.get("group_by") or []]
    aggs = spec.get("aggregations") or {}
    if group_by or aggs:
        if not aggs:
            aggs = {group_by[0]: "count"}
        plan = {}
        for name, func in aggs.items():
            if func not in AGGREGATES:
                raise InputError(f"aggregation must be one of {', '.join(AGGREGATES)}")
            col = _col(frame, name)
            label = f"{col} ({func})"
            plan[label] = pd.NamedAgg(column=col, aggfunc=func)
            if func not in ("count", "nunique"):
                frame = frame.assign(**{col: pd.to_numeric(frame[col], errors="coerce")})
        if group_by:
            frame = frame.groupby(group_by, dropna=False).agg(**plan).reset_index()
        else:
            frame = pd.DataFrame([{label: getattr(frame[a.column], a.aggfunc)() for label, a in plan.items()}])
    columns = spec.get("columns")
    if columns:
        frame = frame[[_col(frame, c) for c in columns]]
    sort_by = spec.get("sort_by")
    if sort_by:
        keys = [_col(frame, k) for k in (sort_by if isinstance(sort_by, list) else [sort_by])]
        frame = frame.sort_values(keys, ascending=not spec.get("descending", False), na_position="last", kind="stable")
    return frame


def query_result(frame: pd.DataFrame, limit: int | None) -> dict:
    cap = min(limit or get_config("read")["max_query_rows"], get_config("read")["max_query_rows"])
    out = {"matched": int(len(frame)), **_records(frame.head(cap))}
    if len(frame) > cap:
        out["more"] = f"showing {cap} of {len(frame)}; add filters, raise limit, or write the result with output_sheet"
    return out


def write_frame(wb, frame: pd.DataFrame, sheet_name: str, start: str) -> dict:
    """Writes a DataFrame (header + rows) into a sheet, creating it if needed."""
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell, MergedCell):
                    cell.value = None
    else:
        ws = wb.create_sheet(check_sheet_name(wb, sheet_name))
    col0, row0, _, _ = bounds(start or "A1")
    for j, name in enumerate(frame.columns):
        set_cell(ws, row0, col0 + j, str(name), False, False)
        ws.cell(row0, col0 + j).font = Font(bold=True)
    for i, row in enumerate(frame.itertuples(index=False), start=1):
        for j, v in enumerate(row):
            value = _json(v)
            if isinstance(value, str) and value.startswith("="):
                value = "'" + value
            set_cell(ws, row0 + i, col0 + j, value, False, False)
    end = a1(col0 + max(len(frame.columns), 1) - 1, row0 + len(frame))
    return {"output_sheet": ws.title, "output_range": f"{a1(col0, row0)}:{end}", "rows_written": int(len(frame))}


# --------------------------------------------------------------------- csv

def _csv_value(text: str, keep_text: bool):
    if keep_text or text == "":
        return text if text != "" else None
    t = text.strip()
    if NUMBER.match(t):
        if re.match(r"^-?0\d", t):
            return text
        return int(t) if re.match(r"^-?\d+$", t) and len(t) < 16 else float(t)
    if t.upper() in ("TRUE", "FALSE"):
        return t.upper() == "TRUE"
    if t.startswith("=") or t.startswith("'"):
        return "'" + text
    return text


def read_csv(csv_path: Path, delimiter: str | None, encoding: str) -> list[list[str]]:
    with open(csv_path, newline="", encoding=encoding) as fh:
        sample = fh.read(65536)
        fh.seek(0)
        if not delimiter:
            try:
                delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
            except csv.Error:
                delimiter = ","
        return list(csv.reader(fh, delimiter=delimiter))


def import_rows(wb, rows: list[list[str]], sheet_name: str, start: str, text_columns: list) -> dict:
    if sheet_name in wb.sheetnames:
        ws = get_sheet(wb, sheet_name)
    else:
        ws = wb.create_sheet(check_sheet_name(wb, sheet_name))
    col0, row0, _, _ = bounds(start or "A1")
    keep = {column_number(c) - 1 for c in (text_columns or [])}
    width = 0
    for i, row in enumerate(rows):
        width = max(width, len(row))
        for j, text in enumerate(row):
            set_cell(ws, row0 + i, col0 + j, _csv_value(text, j in keep or i == 0), j in keep and i > 0, False)
    return {"sheet": ws.title, "range": f"{a1(col0, row0)}:{a1(col0 + max(width, 1) - 1, row0 + max(len(rows), 1) - 1)}", "rows": len(rows), "columns": width}


def export_rows(path: Path, sheet_title: str, ref: str | None) -> list[list]:
    rows = sheet_values(path, sheet_title)
    if ref:
        min_col, min_row, max_col, max_row = bounds(ref, max_row=max(len(rows), 1), max_col=max((len(r) for r in rows), default=1))
    else:
        min_col, min_row, max_row = 1, 1, len(rows)
        max_col = max((len(r) for r in rows), default=0)
    out = []
    for r in range(min_row, max_row + 1):
        src = rows[r - 1] if r - 1 < len(rows) else ()
        out.append([plain(src[c - 1]) if c - 1 < len(src) else None for c in range(min_col, max_col + 1)])
    return out
