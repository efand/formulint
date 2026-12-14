"""MCP server (stdio) exposing list_formulas, check_workbook and explain_cell.

Works with the official MCP Python SDK: v2 (MCPServer) and v1 (FastMCP).
"""

from __future__ import annotations

import os
from typing import Any

try:  # mcp >= 2
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # mcp 1.x
    from mcp.server.fastmcp import FastMCP as _Server

from . import __version__
from .checker import check
from .checker import list_formulas as _list_formulas
from .explain import explain_cell as _explain_cell

INSTRUCTIONS = (
    "formulint reads Excel .xlsx files from the local disk (read-only) and reports formula problems: "
    "error results traced to their source, #REF! and missing sheets, ranges that stop short or do not line "
    "up, volatile functions, hardcoded numbers and formulas that break the pattern of their neighbours. "
    "Pass absolute paths."
)

try:
    server = _Server("formulint", instructions=INSTRUCTIONS, version=__version__)
except Exception:  # mcp 1.x FastMCP has no version argument
    server = _Server("formulint", instructions=INSTRUCTIONS)


def _path(path: str) -> str:
    p = os.path.abspath(os.path.expanduser(path))
    if not os.path.isfile(p):
        raise ValueError(f"file not found: {p}")
    return p


@server.tool()
def list_formulas(path: str, sheet: str | None = None, limit: int = 500) -> dict[str, Any]:
    """List the formula cells in an .xlsx workbook with their last calculated values.

    Args:
        path: absolute path to the .xlsx file
        sheet: only this sheet (optional)
        limit: maximum number of formulas to return (default 500)
    """
    items = _list_formulas(_path(path), sheet=sheet)
    return {
        "total": len(items),
        "truncated": len(items) > limit,
        "formulas": [f.to_dict() for f in items[: max(limit, 0)]],
    }


@server.tool()
def check_workbook(
    path: str,
    select: list[str] | None = None,
    ignore: list[str] | None = None,
    min_severity: str = "info",
) -> dict[str, Any]:
    """Lint every formula in an .xlsx workbook and explain each problem with a suggested fix.

    Args:
        path: absolute path to the .xlsx file
        select: only these rules (ids like FL101, prefixes like FL2, or names)
        ignore: skip these rules
        min_severity: drop findings below this level: info, warning or error
    """
    report = check(_path(path), select=select, ignore=ignore)
    rank = {"info": 1, "warning": 2, "error": 3}.get(min_severity, 1)
    data = report.to_dict()
    data["findings"] = [f.to_dict() for f in report.findings if f.severity.rank >= rank]
    return data


@server.tool()
def explain_cell(path: str, cell: str) -> dict[str, Any]:
    """Explain one cell's formula in plain English and list any problems formulint finds there.

    Args:
        path: absolute path to the .xlsx file
        cell: the cell, e.g. "Sales!D12" or "D12" (first sheet)
    """
    return _explain_cell(_path(path), cell)


def main() -> None:
    server.run()


__all__ = ["server", "main", "__version__"]
