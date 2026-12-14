"""Command line interface: formulint FILE.xlsx, formulint rules, formulint mcp."""

from __future__ import annotations

import argparse
import json
import sys

from rich.console import Console
from rich.table import Table

from . import __version__
from .checker import check
from .models import Severity
from .output import render_markdown, render_sarif, render_text
from .rules import RULES

EXIT_OK, EXIT_FINDINGS, EXIT_USAGE = 0, 1, 2


def _split(values: list[str] | None) -> list[str]:
    out: list[str] = []
    for v in values or []:
        out.extend(x.strip() for x in v.split(",") if x.strip())
    return out


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="formulint",
        description="Lint Excel formulas: errors, broken ranges, volatile functions, hardcoded numbers and "
        "inconsistent formulas, explained in plain English.",
        epilog="Other commands: 'formulint rules' lists the rules, 'formulint mcp' starts the MCP server (stdio).",
    )
    p.add_argument("files", nargs="+", metavar="FILE", help=".xlsx workbook(s) to check")
    p.add_argument("--format", "-f", choices=["text", "json", "markdown", "sarif"], default="text")
    p.add_argument(
        "--select",
        action="append",
        metavar="RULES",
        help="only run these rules (ids, prefixes like FL2, or names; comma separated)",
    )
    p.add_argument("--ignore", action="append", metavar="RULES", help="skip these rules")
    p.add_argument(
        "--fail-on",
        choices=["info", "warning", "error", "never"],
        default="warning",
        help="exit 1 if any finding is at least this severe (default: warning)",
    )
    p.add_argument(
        "--allow-number",
        action="append",
        metavar="N",
        help="numbers FL401 should accept (replaces the default 0,1,-1,2,100; comma separated)",
    )
    p.add_argument("--list", action="store_true", help="list every formula instead of checking")
    p.add_argument("--explain", metavar="CELL", help="explain one cell, e.g. --explain 'Sales!D12'")
    p.add_argument("--quiet", "-q", action="store_true", help="text format: one line per finding")
    p.add_argument("--no-color", action="store_true", help="disable colour")
    p.add_argument("--version", action="version", version=f"formulint {__version__}")
    return p


def cmd_rules(console: Console) -> int:
    t = Table(box=None, header_style="bold", pad_edge=False)
    t.add_column("Rule")
    t.add_column("Name")
    t.add_column("Default")
    t.add_column("Checks")
    for r in RULES.values():
        t.add_row(r.id, r.name, r.severity.value, r.summary)
    console.print(t)
    return EXIT_OK


def main(argv: list[str] | None = None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] == "mcp":
        from .mcp_server import main as mcp_main

        mcp_main()
        return EXIT_OK
    if argv and argv[0] == "rules":
        return cmd_rules(Console())

    args = build_parser().parse_args(argv)
    console = Console(no_color=args.no_color, highlight=False)
    err = Console(stderr=True, no_color=args.no_color)
    try:
        allow = [float(x) for x in _split(args.allow_number)] if args.allow_number else None
    except ValueError:
        err.print("formulint: --allow-number expects numbers")
        return EXIT_USAGE

    worst = 0
    outputs = []
    sarif_reports = []
    for path in args.files:
        try:
            if args.explain:
                from .explain import explain_cell

                print(json.dumps(explain_cell(path, args.explain), indent=2, default=str))
                continue
            if args.list:
                from .checker import list_formulas

                for f in list_formulas(path):
                    print(f"{f.sheet}!{f.cell}\t{f.formula}")
                continue
            report = check(path, select=_split(args.select), ignore=_split(args.ignore), allow_numbers=allow)
        except FileNotFoundError:
            err.print(f"formulint: {path}: no such file")
            return EXIT_USAGE
        except ValueError as exc:
            err.print(f"formulint: {exc}")
            return EXIT_USAGE
        except Exception as exc:  # openpyxl raises a mix of zipfile/KeyError/InvalidFileException
            err.print(f"formulint: {path}: could not read workbook ({type(exc).__name__}: {exc})")
            return EXIT_USAGE

        if args.format == "json":
            outputs.append(report.to_dict())
        elif args.format == "sarif":
            sarif_reports.append(report)
        elif args.format == "markdown":
            print(render_markdown(report))
        else:
            render_text(report, console, verbose=not args.quiet)
        if report.findings:
            worst = max(worst, max(f.severity.rank for f in report.findings))

    if sarif_reports:
        print(render_sarif(*sarif_reports))
    if args.format == "json" and outputs:
        if len(outputs) == 1:
            print(render_json_dict(outputs[0]))
        else:
            print(json.dumps(outputs, indent=2, ensure_ascii=False, default=str))

    if args.fail_on == "never" or args.list or args.explain:
        return EXIT_OK
    threshold = Severity(args.fail_on).rank
    return EXIT_FINDINGS if worst >= threshold else EXIT_OK


def render_json_dict(d: dict) -> str:
    return json.dumps(d, indent=2, ensure_ascii=False, default=str)


__all__ = ["main"]


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())
