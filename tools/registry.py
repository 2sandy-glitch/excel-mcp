"""Registers every tool module's TOOLS on the MCP server.

New tool area: add <area>_tools.py with a TOOLS list of (function, effect)
and list the module in TOOL_MODULES.
"""

from mcp.types import ToolAnnotations

from tools import data_tools, format_tools, object_tools, range_tools, sheet_tools, workbook_tools

TOOL_MODULES = [workbook_tools, sheet_tools, range_tools, format_tools, object_tools, data_tools]

# effect -> what the client is told about the tool
EFFECTS = {
    "read": ToolAnnotations(read_only_hint=True, destructive_hint=False, idempotent_hint=True, open_world_hint=False),
    "write": ToolAnnotations(read_only_hint=False, destructive_hint=False, open_world_hint=False),
    "destructive": ToolAnnotations(read_only_hint=False, destructive_hint=True, open_world_hint=False),
}


def register_tools(server) -> None:
    for module in TOOL_MODULES:
        for fn, effect in module.TOOLS:
            server.add_tool(fn, annotations=EFFECTS[effect])
