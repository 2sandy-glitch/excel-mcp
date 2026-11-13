"""Core flows: create, write, read, structure changes, safety rails."""

import io
from pathlib import Path
import struct
import zipfile
import zlib

import pytest
from mcp.server.mcpserver.exceptions import ToolError
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.drawing.image import Image

from excel import calc
from scripts.testsuite.conftest import needs_libreoffice
from src import get_config
from tools import data_tools, format_tools, object_tools, range_tools, sheet_tools, workbook_tools


def new_book(home, name="book.xlsx", sheets=None):
    path = str(home / name)
    workbook_tools.create_workbook(path, sheets or ["Data"])
    return path


def sales(home):
    path = new_book(home, sheets=["Data", "Summary"])
    range_tools.write_range(path, "A1", [
        ["Region", "Item", "Qty", "Price", "Date"],
        ["South", "Pen", 10, 2.5, "2026-01-05"],
        ["North", "Book", 3, 12, "2026-02-10"],
        ["South", "Book", 5, 12, "2026-03-15"],
        ["East", "Pen", 7, 2.5, "2026-03-20"],
    ], sheet="Data")
    range_tools.write_range(path, "F1", [["Total"], ["=C2*D2"], ["=C3*D3"], ["=C4*D4"], ["=C5*D5"]], sheet="Data")
    range_tools.write_range(path, "A1", [["Grand total", "=SUM(Data!F2:F5)"]], sheet="Summary")
    return path


def png_bytes():
    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 1, 1, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(b"\x00\xff\x00\x00")) + chunk(b"IEND", b"")


def test_create_write_read(home):
    path = sales(home)
    info = workbook_tools.describe_workbook(path)
    assert [s["name"] for s in info["sheets"]] == ["Data", "Summary"]
    assert info["sheets"][0]["used_range"] == "A1:F5"
    page = range_tools.read_range(path, "Data", "A1:E3", calculate=False)
    assert page["rows"][1] == ["South", "Pen", 10, 2.5, "2026-01-05"]
    wb = load_workbook(path)
    assert wb["Data"]["E2"].number_format == "yyyy-mm-dd"


def test_write_rules(home):
    path = new_book(home)
    range_tools.write_range(path, "A1", [["'=literal", "=XLOOKUP(1,B:B,C:C)", "007"]])
    wb = load_workbook(path)
    assert wb.active["A1"].value == "=literal"
    assert wb.active["B1"].value.startswith("=_xlfn.XLOOKUP(")
    assert wb.active["C1"].value == "007"
    with pytest.raises(ToolError, match="WEBSERVICE"):
        range_tools.write_range(path, "A2", [['=WEBSERVICE("http://x.test")']])
    range_tools.write_range(path, "A2", [['=WEBSERVICE("http://x.test")']], allow_external_formulas=True)


def test_paging(home, monkeypatch):
    path = new_book(home)
    range_tools.write_range(path, "A1", [[i, i * 2] for i in range(1, 101)])
    monkeypatch.setitem(get_config("read"), "page_cells", 50)
    page = range_tools.read_range(path)
    assert page["range"] == "A1:B25" and page["next_range"] == "A26:B100"
    last = range_tools.read_range(path, range="A76:B100")
    assert "next_range" not in last and last["rows"][-1] == [100, 200]


@needs_libreoffice
def test_formula_results_calculated_on_read(home):
    path = sales(home)
    page = range_tools.read_range(path, "Summary", formulas=True)
    assert page["rows"][0] == ["Grand total", 25 + 36 + 60 + 17.5]
    assert page["formulas"] == {"B1": "=SUM(Data!F2:F5)"}
    assert page["calculated_here"]["cells"] == 1


def test_insert_and_delete_rows_update_references(home):
    path = sales(home)
    object_tools.set_defined_name(path, "Totals", "Data!$F$2:$F$5")
    object_tools.add_data_validation(path, "C2:C5", "whole", sheet="Data", operator="ge", values=[0])
    object_tools.add_conditional_format(path, "F2:F5", "cell_is", sheet="Data", operator="gt", values=[30])
    format_tools.merge_cells(path, "A7:B7", sheet="Data")
    object_tools.create_table(path, "A1:F5", "Sales", sheet="Data")

    sheet_tools.insert_rows_or_columns(path, "rows", "3", 2, sheet="Data")
    wb = load_workbook(path)
    data, summary = wb["Data"], wb["Summary"]
    assert data["A5"].value == "North" and data["F5"].value == "=C5*D5"
    assert summary["B1"].value == "=SUM(Data!F2:F7)"
    assert wb.defined_names["Totals"].attr_text == "Data!$F$2:$F$7"
    assert data.tables["Sales"].ref == "A1:F7"
    assert str(data.data_validations.dataValidation[0].sqref) == "C2:C7"
    assert [str(c.sqref) for c in data.conditional_formatting] == ["F2:F7"]
    assert [str(m) for m in data.merged_cells.ranges] == ["A9:B9"]

    sheet_tools.delete_rows_or_columns(path, "rows", "2", 1, sheet="Data")
    wb = load_workbook(path)
    assert wb["Summary"]["B1"].value == "=SUM(Data!F2:F6)"
    range_tools.write_range(path, "H1", [["=Data!F2"]], sheet="Summary")
    sheet_tools.delete_rows_or_columns(path, "rows", "2", 1, sheet="Data")
    assert load_workbook(path)["Summary"]["H1"].value == "=Data!#REF!" or load_workbook(path)["Summary"]["H1"].value == "=#REF!"


def test_columns_inside_table_keep_table_valid(home):
    path = sales(home)
    object_tools.create_table(path, "A1:F5", "Sales", sheet="Data")
    sheet_tools.insert_rows_or_columns(path, "columns", "C", 1, sheet="Data")
    wb = load_workbook(path)
    t = wb["Data"].tables["Sales"]
    assert t.ref == "A1:G5" and len(t.tableColumns) == 7
    assert wb["Data"]["C1"].value == t.tableColumns[2].name
    assert wb["Data"]["G2"].value == "=D2*E2"
    sheet_tools.delete_rows_or_columns(path, "columns", "C", 2, sheet="Data")
    t = load_workbook(path)["Data"].tables["Sales"]
    assert t.ref == "A1:E5" and [c.name for c in t.tableColumns] == ["Region", "Item", "Price", "Date", "Total"]


def test_rename_copy_delete_sheet(home):
    path = sales(home)
    sheet_tools.rename_sheet(path, "Data", "Sales 2026")
    wb = load_workbook(path)
    assert wb["Summary"]["B1"].value == "=SUM('Sales 2026'!F2:F5)"
    sheet_tools.copy_sheet(path, "Sales 2026", "Copy")
    assert load_workbook(path).sheetnames == ["Sales 2026", "Copy", "Summary"]
    out = sheet_tools.delete_sheet(path, "Sales 2026")
    assert "#REF!" in load_workbook(path)["Summary"]["B1"].value and out["warnings"]
    with pytest.raises(ToolError, match="already exists"):
        sheet_tools.create_sheet(path, "summary")


def test_backup_and_restore(home):
    path = new_book(home)
    first = range_tools.write_range(path, "A1", [["one"]])["backup"]
    range_tools.write_range(path, "A1", [["two"]])
    assert len(workbook_tools.list_backups(path)["backups"]) == 2
    workbook_tools.restore_backup(path, first)
    assert load_workbook(path).active["A1"].value is None
    assert len(workbook_tools.list_backups(path)["backups"]) == 3


def test_path_rules(home, tmp_path_factory):
    outside = tmp_path_factory.mktemp("elsewhere") / "x.xlsx"
    with pytest.raises(ToolError, match="outside the allowed"):
        workbook_tools.create_workbook(str(outside))
    with pytest.raises(ToolError, match="relative"):
        workbook_tools.describe_workbook("book.xlsx")
    with pytest.raises(ToolError, match="does not exist"):
        workbook_tools.describe_workbook(str(home / "missing.xlsx"))
    with pytest.raises(ToolError, match="unsupported"):
        workbook_tools.describe_workbook(str(home / "a.xls"))


def test_preservation_guard(home):
    path = sales(home)
    buf = io.BytesIO(open(path, "rb").read())
    with zipfile.ZipFile(buf, "a") as zf:
        zf.writestr("xl/slicers/slicer1.xml", "<slicers/>")
    open(path, "wb").write(buf.getvalue())
    assert workbook_tools.describe_workbook(path)["edit_would_drop"] == ["slicers"]
    with pytest.raises(ToolError, match="slicers"):
        range_tools.write_range(path, "A1", [["x"]], sheet="Data")
    out = range_tools.write_range(path, "A1", [["x"]], sheet="Data", force=True)
    assert any("slicers" in w for w in out["warnings"])


def test_charts_and_pictures_survive_edits(home):
    path = str(home / "pics.xlsx")
    wb = Workbook()
    ws = wb.active
    for row in [["k", "v"], ["a", 1], ["b", 2]]:
        ws.append(row)
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    ws.add_chart(chart, "D2")
    (home / "p.png").write_bytes(png_bytes())
    ws.add_image(Image(str(home / "p.png")), "D20")
    wb.save(path)
    range_tools.write_range(path, "A4", [["c", 3]])
    sheet_tools.insert_rows_or_columns(path, "rows", "1", 1)
    wb = load_workbook(path)
    assert len(wb.active._charts) == 1 and len(wb.active._images) == 1
    assert wb.active._charts[0].series[0].val.numRef.f == "'Sheet'!$B$3:$B$4"


def test_sort_append_replace(home):
    path = sales(home)
    object_tools.create_table(path, "A1:F5", "Sales", sheet="Data")
    range_tools.sort_range(path, "A1:F5", [{"column": "Qty", "descending": True}], sheet="Data")
    wb = load_workbook(path)
    assert [wb["Data"].cell(r, 3).value for r in range(2, 6)] == [10, 7, 5, 3]
    assert wb["Data"]["F2"].value == "=C2*D2"
    out = range_tools.append_rows(path, [["West", "Pen", 1, 2.5, "2026-04-01", "=C6*D6"]], sheet="Data")
    assert out["range"] == "A6:F6" and out["tables_extended"] == ["Sales"]
    out = range_tools.replace_text(path, "pen", "Pencil", sheet="Data", whole_cell=True)
    assert out["cells_changed"] == 3


def test_format_layout_objects(home):
    path = sales(home)
    format_tools.format_range(path, "A1:F1", sheet="Data", bold=True, fill_color="#1F4E78", font_color="#FFFFFF", border="thin", border_where="outline")
    format_tools.format_range(path, "F2:F5", sheet="Data", number_format="inr")
    format_tools.set_sheet_layout(path, "Data", autofit_columns=["all"], freeze="A2", auto_filter="A1:F5", tab_color="#00B050")
    object_tools.add_data_validation(path, "A2:A50", "list", sheet="Data", items=["South", "North", "East", "West"], prompt="Pick a region")
    object_tools.add_conditional_format(path, "C2:C5", "color_scale", sheet="Data")
    object_tools.add_conditional_format(path, "B2:B5", "duplicates", sheet="Data")
    object_tools.add_conditional_format(path, "A2:F5", "formula", sheet="Data", formula="=$C2>6", fill_color="#FFF2CC")
    object_tools.create_chart(path, "B1:C5", "column", sheet="Data", title="Qty by item", anchor="H2")
    object_tools.create_chart(path, "A1:C5", "pie", sheet="Summary", data_sheet="Data", data_labels=True)
    object_tools.set_note(path, "A1", "Region of sale", sheet="Data")
    wb = load_workbook(path)
    ws = wb["Data"]
    assert ws["A1"].font.bold and ws["A1"].fill.start_color.rgb == "FF1F4E78"
    assert ws.freeze_panes == "A2" and ws.auto_filter.ref == "A1:F5"
    assert ws.column_dimensions["A"].width >= 6
    assert len(ws._charts) == 1 and len(wb["Summary"]._charts) == 1
    assert ws["A1"].comment.text == "Region of sale"
    info = workbook_tools.describe_workbook(path)
    assert info["sheets"][0]["conditional_formats"] == 3


@needs_libreoffice
def test_libreoffice_opens_everything(home):
    """A file touched by every kind of tool still opens in a real spreadsheet app."""
    path = sales(home)
    object_tools.create_table(path, "A1:F5", "Sales", sheet="Data")
    sheet_tools.insert_rows_or_columns(path, "columns", "B", 1, sheet="Data")
    object_tools.create_chart(path, "B1:D5", "bar", sheet="Summary", data_sheet="Data", anchor="D2")
    object_tools.add_data_validation(path, "A2:A9", "list", sheet="Data", items=["South", "North"])
    format_tools.set_sheet_layout(path, "Data", freeze="B2")
    page = range_tools.read_range(path, "Summary")
    assert page["rows"][0][1] == 138.5
    reopened = load_workbook(calc.calculated_copy(Path(path)), data_only=True)
    assert reopened["Data"]["G2"].value == 25


def test_profile_query_csv(home):
    path = sales(home)
    prof = data_tools.profile_sheet(path, "Data")
    cols = {c["column"]: c for c in prof["columns"]}
    assert prof["records"] == 4 and cols["Qty"]["type"] == "number" and cols["Qty"]["sum"] == 25
    assert cols["Date"]["type"] == "date"
    q = data_tools.query_sheet(path, "Data", group_by=["Region"], aggregations={"Qty": "sum"}, sort_by=["Qty (sum)"], descending=True)
    assert q["columns"] == ["Region", "Qty (sum)"] and q["rows"][0] == ["South", 15]
    q = data_tools.query_sheet(path, "Data", filters=[{"column": "Date", "op": "ge", "value": "2026-03-01"}, {"column": "Item", "op": "eq", "value": "Book"}])
    assert q["matched"] == 1 and q["rows"][0][0] == "South"
    data_tools.query_sheet(path, "Data", filters=[{"column": "Qty", "op": "gt", "value": 4}], output_sheet="Big orders")
    assert load_workbook(path)["Big orders"]["A4"].value == "East"

    csv_in = home / "in.csv"
    csv_in.write_text("code;name;amount\n007;Ann;10.5\n010;Bob;-3\n")
    data_tools.import_csv(path, str(csv_in), "Imported")
    ws = load_workbook(path)["Imported"]
    assert ws["A2"].value == "007" and ws["C2"].value == 10.5 and ws["C3"].value == -3
    out = data_tools.export_csv(path, str(home / "out.csv"), "Imported")
    assert out["rows"] == 3 and (home / "out.csv").read_text().splitlines()[1] == "007,Ann,10.5"


def test_bare_new_functions_get_prefixed_on_save(home):
    path = str(home / "bare.xlsx")
    wb = Workbook()
    wb.active["A1"] = 5
    wb.active["B1"] = "=IF(A1=\"\",\"\",ISOWEEKNUM(A1))"
    wb.active["C1"] = "=_xlfn.MINIFS(A:A,A:A,\">0\")"
    wb.active["D1"] = "=\"ISOWEEKNUM(\""
    wb.save(path)
    out = range_tools.write_range(path, "E1", [["x"]])
    assert any("_xlfn" in w for w in out["warnings"])
    ws = load_workbook(path).active
    assert ws["B1"].value == "=IF(A1=\"\",\"\",_xlfn.ISOWEEKNUM(A1))"
    assert ws["C1"].value == "=_xlfn.MINIFS(A:A,A:A,\">0\")"
    assert ws["D1"].value == "=\"ISOWEEKNUM(\""
