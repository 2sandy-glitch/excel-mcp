"""Shared fixtures: every test works in its own temporary folder, which is the
only folder the server may touch, with its own backup/lock folder."""

import pytest

from excel import calc


@pytest.fixture
def home(tmp_path, monkeypatch):
    monkeypatch.setenv("EXCEL_MCP_ALLOWED_DIRS", str(tmp_path))
    monkeypatch.setenv("EXCEL_MCP_HOME", str(tmp_path / ".excel-mcp"))
    return tmp_path


needs_libreoffice = pytest.mark.skipif(calc.find_soffice() is None, reason="LibreOffice not installed")
