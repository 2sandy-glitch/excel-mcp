"""The server as Claude Code runs it: a subprocess speaking MCP over stdio."""

import json
import os
from pathlib import Path

import anyio
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

ROOT = Path(__file__).resolve().parents[2]


def test_stdio_round_trip(home):
    book = str(home / "e2e.xlsx")

    async def go():
        params = StdioServerParameters(command="uv", args=["run", "-q", "--directory", str(ROOT), "python", "app.py"], env=dict(os.environ))
        async with stdio_client(params) as (r, w):
            async with ClientSession(r, w) as s:
                await s.initialize()
                tools = {t.name: t for t in (await s.list_tools()).tools}
                assert len(tools) >= 35
                assert tools["read_range"].annotations.read_only_hint is True
                assert tools["delete_sheet"].annotations.destructive_hint is True
                prompts = {p.name for p in (await s.list_prompts()).prompts}
                assert {"analyse_workbook", "clean_data", "build_report"} <= prompts

                await s.call_tool("create_workbook", {"path": book, "sheets": ["Data"]})
                await s.call_tool("write_range", {"path": book, "start": "A1", "values": [["n", "sq"], [3, "=A2*A2"]]})
                out = await s.call_tool("read_range", {"path": book, "calculate": False, "formulas": True})
                data = json.loads(out.content[0].text)
                assert data["formulas"] == {"B2": "=A2*A2"}

                bad = await s.call_tool("describe_workbook", {"path": "/etc/passwd.xlsx"})
                assert bad.is_error and "outside the allowed" in bad.content[0].text

                p = await s.get_prompt("analyse_workbook", {"path": book, "question": "total?"})
                assert "total?" in str(p.messages[0].content)

    anyio.run(go)
