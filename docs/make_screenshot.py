"""Render docs/screenshot.svg: formulint's text output on examples/sample.xlsx.

python docs/make_screenshot.py
"""

from __future__ import annotations

import io
from pathlib import Path

from rich.console import Console

from formulint import check
from formulint.output import render_text

ROOT = Path(__file__).resolve().parent.parent

report = check(ROOT / "examples" / "sample.xlsx", select=["FL101", "FL202", "FL203", "FL501"])
console = Console(file=io.StringIO(), record=True, width=118, force_terminal=True, color_system="truecolor")
console.print("[bold]$[/bold] formulint examples/sample.xlsx --select FL101,FL202,FL203,FL501 -q")
render_text(report, console, verbose=False)
console.save_svg(str(ROOT / "docs" / "screenshot.svg"), title="formulint")
