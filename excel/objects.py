"""Excel objects on a sheet: tables, charts, conditional formats, data
validation, defined names and notes."""

import re

from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, Rule
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.cell_range import CellRange
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from agent.errors import InputError, NotFoundError
from excel.common import a1_range, bounds, get_sheet
from excel.formulas import check_formula
from excel.style import color

NAME = re.compile(r"^[A-Za-z_\\][A-Za-z0-9_.\\]{0,254}$")
CELL_LIKE = re.compile(r"^[A-Za-z]{1,3}[0-9]+$|^[RrCc]$|^[Rr][0-9]*[Cc][0-9]*$")
CHART_TYPES = ("column", "bar", "line", "area", "pie", "doughnut", "scatter")
CF_KINDS = ("cell_is", "formula", "color_scale", "data_bar", "duplicates", "unique", "top", "bottom", "contains_text")
CF_OPERATORS = {
    "gt": "greaterThan", "ge": "greaterThanOrEqual", "lt": "lessThan", "le": "lessThanOrEqual",
    "eq": "equal", "ne": "notEqual", "between": "between", "not_between": "notBetween",
}
DV_KINDS = ("list", "whole", "decimal", "date", "time", "text_length", "custom")
DV_OPERATORS = {**CF_OPERATORS}


def _check_name(wb, name: str, what: str) -> str:
    name = (name or "").strip()
    if not NAME.match(name) or CELL_LIKE.match(name):
        raise InputError(f"'{name}' is not a valid {what} name (letters, digits, _ and ., starting with a letter or _, and not like a cell address)")
    return name


# ------------------------------------------------------------------ tables

def create_table(wb, sheet, ref: str, name: str, style: str, striped: bool) -> dict:
    ws = get_sheet(wb, sheet)
    name = _check_name(wb, name, "table")
    taken = {t.name.lower() for s in wb.worksheets for t in s.tables.values()} | {n.lower() for n in wb.defined_names}
    if name.lower() in taken:
        raise InputError(f"the name '{name}' is already used in this workbook")
    min_col, min_row, max_col, max_row = bounds(ref)
    if max_row <= min_row:
        raise InputError("a table needs a header row and at least one data row")
    rng = a1_range(min_col, min_row, max_col, max_row)
    for t in ws.tables.values():
        cr = CellRange(t.ref)
        if not (cr.max_row < min_row or cr.min_row > max_row or cr.max_col < min_col or cr.min_col > max_col):
            raise InputError(f"{rng} overlaps table {t.name} ({t.ref})")
    seen = set()
    fixed = []
    for c in range(min_col, max_col + 1):
        cell = ws.cell(min_row, c)
        header = "" if cell.value is None else str(cell.value).strip()
        base = header or f"Column{c - min_col + 1}"
        unique, n = base, 2
        while unique.lower() in seen:
            unique, n = f"{base}{n}", n + 1
        seen.add(unique.lower())
        if cell.value != unique:
            cell.value = unique
            fixed.append(cell.coordinate)
    table = Table(displayName=name, ref=rng)
    table.tableStyleInfo = TableStyleInfo(name=style or "TableStyleMedium2", showRowStripes=striped, showColumnStripes=False, showFirstColumn=False, showLastColumn=False)
    ws.add_table(table)
    if ws.auto_filter.ref and CellRange(ws.auto_filter.ref).issubset(CellRange(rng)):
        ws.auto_filter.ref = None
    out = {"sheet": ws.title, "table": name, "range": rng}
    if fixed:
        out["warnings"] = [f"headers must be unique text, so {', '.join(fixed)} were filled in or renamed"]
    return out


def delete_table(wb, sheet, name: str) -> dict:
    ws = get_sheet(wb, sheet)
    for key, t in list(ws.tables.items()):
        if t.name.lower() == name.lower():
            del ws.tables[key]
            return {"sheet": ws.title, "deleted_table": t.name, "range_kept": t.ref}
    raise NotFoundError(f"no table '{name}' on {ws.title}")


# ------------------------------------------------------------------ charts

def create_chart(wb, sheet, opts: dict) -> dict:
    ws = get_sheet(wb, sheet)
    kind = opts.get("chart_type", "column")
    if kind not in CHART_TYPES:
        raise InputError(f"chart_type must be one of {', '.join(CHART_TYPES)}")
    data_ws = get_sheet(wb, opts.get("data_sheet")) if opts.get("data_sheet") else ws
    min_col, min_row, max_col, max_row = bounds(opts["data_range"])
    if max_row <= min_row or max_col <= min_col:
        raise InputError("data_range needs a header row and a first column of categories plus at least one column of numbers")
    anchor = opts.get("anchor") or f"{get_column_letter(ws.max_column + 2)}2"
    bounds(anchor)

    if kind in ("column", "bar"):
        chart = BarChart()
        chart.type = "col" if kind == "column" else "bar"
        if opts.get("stacked"):
            chart.grouping = "stacked"
            chart.overlap = 100
    elif kind == "line":
        chart = LineChart()
        if opts.get("stacked"):
            chart.grouping = "stacked"
    elif kind == "area":
        chart = AreaChart()
        if opts.get("stacked"):
            chart.grouping = "stacked"
    elif kind in ("pie", "doughnut"):
        chart = PieChart() if kind == "pie" else DoughnutChart()
    else:
        chart = ScatterChart()
        chart.style = 13

    cats = Reference(data_ws, min_col=min_col, min_row=min_row + 1, max_row=max_row)
    if kind == "scatter":
        for c in range(min_col + 1, max_col + 1):
            values = Reference(data_ws, min_col=c, min_row=min_row, max_row=max_row)
            series = Series(values, cats, title_from_data=True)
            series.marker.symbol = "circle"
            series.graphicalProperties.line.noFill = not opts.get("lines", False)
            chart.series.append(series)
    else:
        data = Reference(data_ws, min_col=min_col + 1, max_col=max_col, min_row=min_row, max_row=max_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
    if opts.get("title"):
        chart.title = opts["title"]
    if kind not in ("pie", "doughnut"):
        if opts.get("x_title"):
            chart.x_axis.title = opts["x_title"]
        if opts.get("y_title"):
            chart.y_axis.title = opts["y_title"]
        chart.x_axis.delete = False
        chart.y_axis.delete = False
    if opts.get("data_labels"):
        chart.dataLabels = DataLabelList()
        chart.dataLabels.showVal = True
        if kind in ("pie", "doughnut"):
            chart.dataLabels.showPercent = True
            chart.dataLabels.showVal = False
    if opts.get("legend") is False:
        chart.legend = None
    chart.width = float(opts.get("width") or 16)
    chart.height = float(opts.get("height") or 8)
    ws.add_chart(chart, anchor)
    return {"sheet": ws.title, "chart": len(ws._charts), "type": kind, "at": anchor, "data": f"{data_ws.title}!{a1_range(min_col, min_row, max_col, max_row)}"}


def delete_chart(wb, sheet, index: int) -> dict:
    ws = get_sheet(wb, sheet)
    charts = getattr(ws, "_charts", [])
    if not 1 <= index <= len(charts):
        raise NotFoundError(f"{ws.title} has {len(charts)} chart(s); index is 1-based (see describe_workbook)")
    charts.pop(index - 1)
    return {"sheet": ws.title, "deleted_chart": index, "charts_left": len(charts)}


# ------------------------------------------------------ conditional format

def _style(opts) -> tuple[PatternFill | None, Font | None]:
    fill = PatternFill("solid", start_color=color(opts["fill_color"], "fill_color"), end_color=color(opts["fill_color"], "fill_color"), bgColor=color(opts["fill_color"], "fill_color")) if opts.get("fill_color") else None
    font = None
    if opts.get("font_color") or opts.get("bold"):
        font = Font(color=color(opts["font_color"], "font_color") if opts.get("font_color") else None, bold=bool(opts.get("bold")) or None)
    if fill is None and font is None:
        fill = PatternFill("solid", start_color="FFFFC7CE", end_color="FFFFC7CE", bgColor="FFFFC7CE")
        font = Font(color="FF9C0006")
    return fill, font


def _value_text(v) -> str:
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        return str(v)
    text = str(v)
    if text.startswith("="):
        return text[1:]
    return '"' + text.replace('"', '""') + '"'


def add_conditional_format(wb, sheet, ref: str, kind: str, opts: dict) -> dict:
    ws = get_sheet(wb, sheet)
    if kind not in CF_KINDS:
        raise InputError(f"kind must be one of {', '.join(CF_KINDS)}")
    min_col, min_row, max_col, max_row = bounds(ref)
    rng = a1_range(min_col, min_row, max_col, max_row)
    first = rng.split(":")[0]
    if kind == "cell_is":
        op = CF_OPERATORS.get(opts.get("operator") or "")
        values = opts.get("values") or []
        if not op:
            raise InputError(f"operator must be one of {', '.join(CF_OPERATORS)}")
        need = 2 if op in ("between", "notBetween") else 1
        if len(values) != need:
            raise InputError(f"operator {opts.get('operator')} needs {need} value(s)")
        fill, font = _style(opts)
        rule = CellIsRule(operator=op, formula=[_value_text(v) for v in values], fill=fill, font=font)
    elif kind == "formula":
        formula = opts.get("formula") or ""
        if not formula:
            raise InputError(f"give formula, written for the top-left cell {first}, e.g. =$C2>100")
        check_formula(formula if formula.startswith("=") else "=" + formula, False)
        fill, font = _style(opts)
        rule = FormulaRule(formula=[formula.lstrip("=")], fill=fill, font=font)
    elif kind == "color_scale":
        colors = opts.get("colors") or ["#F8696B", "#FFEB84", "#63BE7B"]
        if len(colors) == 2:
            rule = ColorScaleRule(start_type="min", start_color=color(colors[0], "colors"), end_type="max", end_color=color(colors[1], "colors"))
        elif len(colors) == 3:
            rule = ColorScaleRule(start_type="min", start_color=color(colors[0], "colors"), mid_type="percentile", mid_value=50, mid_color=color(colors[1], "colors"), end_type="max", end_color=color(colors[2], "colors"))
        else:
            raise InputError("colors takes 2 or 3 hex colours (low, [middle,] high)")
    elif kind == "data_bar":
        rule = DataBarRule(start_type="min", end_type="max", color=color(opts.get("bar_color") or "#638EC6", "bar_color"), showValue=True)
    elif kind in ("duplicates", "unique"):
        fill, font = _style(opts)
        rule = Rule(type="duplicateValues" if kind == "duplicates" else "uniqueValues", dxf=DifferentialStyle(fill=fill, font=font))
    elif kind in ("top", "bottom"):
        fill, font = _style(opts)
        rank = int(opts.get("rank") or 10)
        rule = Rule(type="top10", rank=rank, bottom=kind == "bottom" or None, percent=bool(opts.get("percent")) or None, dxf=DifferentialStyle(fill=fill, font=font))
    else:
        text = opts.get("text")
        if not text:
            raise InputError("give text to look for")
        fill, font = _style(opts)
        escaped = str(text).replace('"', '""')
        rule = Rule(type="containsText", operator="containsText", text=str(text), dxf=DifferentialStyle(fill=fill, font=font))
        rule.formula = [f'NOT(ISERROR(SEARCH("{escaped}",{first})))']
    if opts.get("stop_if_true"):
        rule.stopIfTrue = True
    ws.conditional_formatting.add(rng, rule)
    return {"sheet": ws.title, "range": rng, "rule": kind}


# --------------------------------------------------------- data validation

def add_data_validation(wb, sheet, ref: str, kind: str, opts: dict) -> dict:
    ws = get_sheet(wb, sheet)
    if kind not in DV_KINDS:
        raise InputError(f"kind must be one of {', '.join(DV_KINDS)}")
    min_col, min_row, max_col, max_row = bounds(ref)
    rng = a1_range(min_col, min_row, max_col, max_row)
    if kind == "list":
        items, source = opts.get("items"), opts.get("source")
        if bool(items) == bool(source):
            raise InputError("give either items (a list of choices) or source (a range like Lists!$A$2:$A$20)")
        if items:
            text = ",".join(str(i) for i in items)
            if '"' in text or len(text) > 255:
                raise InputError("items must not contain quotes and must total 255 characters or fewer; put long lists in cells and use source")
            f1 = f'"{text}"'
        else:
            f1 = source.lstrip("=")
        dv = DataValidation(type="list", formula1=f1, allow_blank=opts.get("allow_blank", True))
    elif kind == "custom":
        formula = (opts.get("formula") or "").lstrip("=")
        if not formula:
            raise InputError("give formula, e.g. =ISNUMBER(A2)")
        check_formula("=" + formula, False)
        dv = DataValidation(type="custom", formula1=formula, allow_blank=opts.get("allow_blank", True))
    else:
        op = DV_OPERATORS.get(opts.get("operator") or "between")
        if not op:
            raise InputError(f"operator must be one of {', '.join(DV_OPERATORS)}")
        values = opts.get("values") or []
        need = 2 if op in ("between", "notBetween") else 1
        if len(values) != need:
            raise InputError(f"operator {opts.get('operator') or 'between'} needs {need} value(s)")
        texts = [_dv_value(v, kind) for v in values]
        dv = DataValidation(type="textLength" if kind == "text_length" else kind, operator=op, formula1=texts[0], formula2=texts[1] if need == 2 else None, allow_blank=opts.get("allow_blank", True))
    if opts.get("prompt"):
        dv.promptTitle = (opts.get("prompt_title") or "")[:32] or None
        dv.prompt = str(opts["prompt"])[:255]
        dv.showInputMessage = True
    if opts.get("error"):
        dv.errorTitle = (opts.get("error_title") or "")[:32] or None
        dv.error = str(opts["error"])[:255]
    dv.showErrorMessage = True
    dv.errorStyle = opts.get("error_style") or "stop"
    if dv.errorStyle not in ("stop", "warning", "information"):
        raise InputError("error_style must be stop, warning or information")
    dv.add(rng)
    ws.add_data_validation(dv)
    return {"sheet": ws.title, "range": rng, "validation": kind}


def _dv_value(v, kind: str) -> str:
    if kind in ("date", "time") and isinstance(v, str) and not v.startswith("="):
        if kind == "date":
            return f'DATEVALUE("{v}")'
        return f'TIMEVALUE("{v}")'
    return str(v).lstrip("=")


# ------------------------------------------------------------ names, notes

def set_defined_name(wb, name: str, refers_to: str | None, sheet_scope: str | None, delete: bool) -> dict:
    name = _check_name(wb, name, "defined")
    holder = get_sheet(wb, sheet_scope).defined_names if sheet_scope else wb.defined_names
    existing = next((k for k in holder if k.lower() == name.lower()), None)
    if delete:
        if existing is None:
            raise NotFoundError(f"no defined name '{name}'" + (f" on {sheet_scope}" if sheet_scope else ""))
        del holder[existing]
        return {"deleted_name": existing}
    if not refers_to:
        raise InputError("give refers_to, e.g. Sales!$B$2:$B$100 or a constant like 0.18")
    text = refers_to.lstrip("=")
    check_formula("=" + text, False)
    if existing is not None:
        del holder[existing]
    holder[name] = DefinedName(name, attr_text=text)
    return {"name": name, "refers_to": text, "scope": sheet_scope or "workbook"}


def set_note(wb, sheet, cell: str, text: str | None, author: str | None) -> dict:
    ws = get_sheet(wb, sheet)
    min_col, min_row, max_col, max_row = bounds(cell)
    if (min_col, min_row) != (max_col, max_row):
        raise InputError("give a single cell for a note")
    target = ws.cell(min_row, min_col)
    if not text:
        target.comment = None
        return {"sheet": ws.title, "cell": target.coordinate, "note": None}
    note = Comment(text, author or "excel-mcp")
    note.width, note.height = 240, max(60, 20 * (1 + len(text) // 40))
    target.comment = note
    return {"sheet": ws.title, "cell": target.coordinate, "note": text}

