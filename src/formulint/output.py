"""Text, JSON and Markdown renderers for a Report."""

from __future__ import annotations

import json
import os

from rich.console import Console
from rich.markup import escape
from rich.text import Text

from .models import Report, Severity

STYLE = {Severity.ERROR: "bold red", Severity.WARNING: "yellow", Severity.INFO: "cyan"}


def render_text(report: Report, console: Console, verbose: bool = True) -> None:
    name = os.path.basename(report.path)
    for f in report.findings:
        line = Text()
        line.append(f"{name}:", style="dim")
        line.append(f"{f.sheet}!{f.cell}", style="bold")
        line.append("  ")
        line.append(f"{f.rule}", style=STYLE[f.severity])
        line.append(f" {f.severity.value:<7} ", style=STYLE[f.severity])
        line.append(f.message)
        console.print(line, highlight=False, soft_wrap=True)
        if verbose:
            console.print(f"    [dim]formula[/dim]  {escape(f.formula)}", highlight=False, soft_wrap=True)
            console.print(f"    [dim]why[/dim]      {escape(f.explanation)}", highlight=False, soft_wrap=True)
            fix = f"    [dim]fix[/dim]      [green]{escape(f.suggestion)}[/green]"
            console.print(fix, highlight=False, soft_wrap=True)
            console.print()
    counts = report.counts()
    summary = Text()
    total = len(report.findings)
    summary.append(f"{report.formula_count} formulas in {len(report.sheets)} sheets, ", style="dim")
    if total == 0:
        summary.append("no problems found", style="bold green")
    else:
        summary.append(f"{total} finding{'s' if total != 1 else ''}: ")
        summary.append(f"{counts['error']} error", style=STYLE[Severity.ERROR])
        summary.append(", ")
        summary.append(f"{counts['warning']} warning", style=STYLE[Severity.WARNING])
        summary.append(", ")
        summary.append(f"{counts['info']} info", style=STYLE[Severity.INFO])
    console.print(summary, highlight=False)
    if not report.has_cached_values and report.formula_count:
        console.print(
            "[dim]note: no cached results in this file (never opened in Excel?), so FL101 cannot see "
            "calculated errors[/dim]",
            highlight=False,
        )


def render_json(report: Report) -> str:
    return json.dumps(report.to_dict(), indent=2, ensure_ascii=False, default=str)


def _md(s: str) -> str:
    return s.replace("|", "\\|").replace("\n", " ")


def render_markdown(report: Report) -> str:
    name = os.path.basename(report.path)
    c = report.counts()
    lines = [
        f"## formulint: {name}",
        "",
        f"{report.formula_count} formulas in {len(report.sheets)} sheets. "
        f"**{c['error']}** errors, **{c['warning']}** warnings, **{c['info']}** info.",
        "",
    ]
    if not report.findings:
        lines.append("No problems found.")
        return "\n".join(lines) + "\n"
    lines += ["| Cell | Rule | Severity | Problem | Fix |", "|---|---|---|---|---|"]
    for f in report.findings:
        lines.append(
            f"| {_md(f.sheet)}!{f.cell} | {f.rule} {f.name} | {f.severity.value} | "
            f"{_md(f.message)}<br>{'' if not f.formula else '<code>' + _md(f.formula) + '</code>'} | "
            f"{_md(f.suggestion)} |"
        )
    return "\n".join(lines) + "\n"
