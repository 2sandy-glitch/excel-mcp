"""The `run` helper every tool goes through: our errors become plain tool
errors the client can act on; anything else is a bug and surfaces as such."""

from mcp.server.mcpserver.exceptions import ToolError

from agent.errors import ExcelMCPError


def run(fn):
    try:
        return fn()
    except ExcelMCPError as exc:
        raise ToolError(str(exc)) from exc
