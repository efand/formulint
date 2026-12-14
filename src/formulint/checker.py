"""The public entry points: check() and list_formulas()."""

from __future__ import annotations

import os
from collections.abc import Iterable

from .models import Finding, FormulaInfo, Report
from .rules import DEFAULT_ALLOWED_NUMBERS, RULES
from .workbook import WorkbookContext, load


def select_rules(select: Iterable[str] | None = None, ignore: Iterable[str] | None = None) -> list[str]:
    """Resolve --select/--ignore values (ids, id prefixes like FL2, or names) to rule ids."""

    def matches(rule_id: str, pattern: str) -> bool:
        p = pattern.strip()
        if not p:
            return False
        if p.lower() in ("all", "*"):
            return True
        return rule_id.upper().startswith(p.upper()) or RULES[rule_id].name == p.lower()

    sel = [s for s in (select or []) if s.strip()]
    ign = [s for s in (ignore or []) if s.strip()]
    for p in [*sel, *ign]:
        if p.lower() not in ("all", "*") and not any(matches(r, p) for r in RULES):
            raise ValueError(f"unknown rule: {p!r} (see 'formulint rules')")
    ids = [r for r in RULES if not sel or any(matches(r, p) for p in sel)]
    return [r for r in ids if not any(matches(r, p) for p in ign)]


def _sort_key(sheets: list[str]):
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    def key(f: Finding):
        col, row = coordinate_from_string(f.cell)
        idx = sheets.index(f.sheet) if f.sheet in sheets else len(sheets)
        return (idx, row, column_index_from_string(col), f.rule)

    return key


def check_context(
    ctx: WorkbookContext,
    select: Iterable[str] | None = None,
    ignore: Iterable[str] | None = None,
) -> Report:
    findings: list[Finding] = []
    for rule_id in select_rules(select, ignore):
        findings.extend(RULES[rule_id].run(ctx))
    findings.sort(key=_sort_key(ctx.sheetnames))
    return Report(
        path=ctx.path,
        sheets=ctx.sheetnames,
        formulas=[FormulaInfo(c.sheet, c.coord, c.formula, c.cached) for c in ctx.cells],
        findings=findings,
        has_cached_values=ctx.has_cached_values,
    )


def check(
    path: str | os.PathLike[str],
    *,
    select: Iterable[str] | None = None,
    ignore: Iterable[str] | None = None,
    allow_numbers: Iterable[float] | None = None,
) -> Report:
    """Lint every formula in an .xlsx file.

    Args:
        path: the workbook to read. It is opened read-only; nothing is written.
        select: rule ids, id prefixes ("FL2") or names to run. Default: all rules.
        ignore: rule ids, prefixes or names to skip.
        allow_numbers: numbers that FL401 should not flag. Default: 0, 1, -1, 2, 100.
    """
    allowed = frozenset(float(n) for n in allow_numbers) if allow_numbers is not None else DEFAULT_ALLOWED_NUMBERS
    ctx = load(path, allow_numbers=allowed)
    return check_context(ctx, select=select, ignore=ignore)


def list_formulas(path: str | os.PathLike[str], sheet: str | None = None) -> list[FormulaInfo]:
    """Every formula cell in the workbook, with its cached value when the file has one."""
    ctx = load(path)
    return [
        FormulaInfo(c.sheet, c.coord, c.formula, c.cached)
        for c in ctx.cells
        if sheet is None or c.sheet.lower() == sheet.lower()
    ]
