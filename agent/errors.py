"""Every error the server raises on purpose. Each one reaches the client as a
plain-language tool error; anything else is a bug."""


class ExcelMCPError(Exception):
    pass


class InputError(ExcelMCPError):
    """An argument is malformed: bad range, unknown option, wrong shape of values."""


class NotFoundError(ExcelMCPError):
    """The file, sheet, table, column or backup does not exist."""


class AccessError(ExcelMCPError):
    """The path is outside the folders the server may touch (EXCEL_MCP_ALLOWED_DIRS)."""


class BusyError(ExcelMCPError):
    """Another tool call is still writing the same file."""


class PreservationError(ExcelMCPError):
    """Saving would drop parts of the workbook that openpyxl cannot keep."""


class CalcError(ExcelMCPError):
    """LibreOffice is missing, or it failed while calculating formulas."""
