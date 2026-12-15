"""Loading a workbook twice: once for formulas, once for cached results."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

from .refs import ParsedFormula, Ref, parse_formula

ERROR_VALUES = (
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#GETTING_DATA",
    "#SPILL!",
    "#CALC!",
)


def is_error(value: Any) -> bool:
    return isinstance(value, str) and value in ERROR_VALUES


def is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


@dataclass
class FormulaCell:
    sheet: str
    row: int
    col: int
    formula: str
    parsed: ParsedFormula | None
    cached: Any = None
    parse_error: str | None = None

    @property
    def coord(self) -> str:
        return f"{get_column_letter(self.col)}{self.row}"

    @property
    def location(self) -> str:
        return f"{self.sheet}!{self.coord}"


@dataclass
class WorkbookContext:
    path: str
    sheetnames: list[str]
    cells: list[FormulaCell]
    by_loc: dict[tuple[str, int, int], FormulaCell]
    literals: dict[tuple[str, int, int], Any]
    cached: dict[tuple[str, int, int], Any]
    names: set[str]
    allow_numbers: frozenset[float] = field(default_factory=frozenset)

    @property
    def has_cached_values(self) -> bool:
        return any(c.cached is not None for c in self.cells)

    def real_sheet(self, name: str | None, default: str) -> str | None:
        """Resolve a sheet name case-insensitively; None if it does not exist."""
        if name is None:
            return default
        low = name.lower()
        for s in self.sheetnames:
            if s.lower() == low:
                return s
        return None

    def value(self, sheet: str, row: int, col: int) -> Any:
        """Cached value of a formula cell, or the literal value of a plain cell."""
        key = (sheet, row, col)
        if key in self.by_loc:
            return self.by_loc[key].cached
        return self.literals.get(key)

    def is_numeric_cell(self, sheet: str, row: int, col: int) -> bool:
        return is_number(self.value(sheet, row, col))

    def ref_sheet(self, ref: Ref, here: str) -> str | None:
        if ref.book:
            return None
        return self.real_sheet(ref.sheet, here)


def _formula_text(value: Any) -> str | None:
    if isinstance(value, ArrayFormula):
        text = value.text or ""
        return text if text.startswith("=") else "=" + text
    if isinstance(value, str) and value.startswith("=") and len(value) > 1:
        return value
    return None


def load(path: str | os.PathLike[str], allow_numbers: frozenset[float] = frozenset()) -> WorkbookContext:
    """Read every formula cell, plus literal values and cached results."""
    path = os.fspath(path)
    wb = load_workbook(path, data_only=False, keep_vba=False)
    wbv = load_workbook(path, data_only=True, keep_vba=False)
    cells: list[FormulaCell] = []
    by_loc: dict[tuple[str, int, int], FormulaCell] = {}
    literals: dict[tuple[str, int, int], Any] = {}
    cached: dict[tuple[str, int, int], Any] = {}
    names: set[str] = {n.lower() for n in wb.defined_names}
    for ws in wb.worksheets:
        names.update(n.lower() for n in getattr(ws, "defined_names", {}))
        names.update(t.lower() for t in getattr(ws, "tables", {}))
        wsv = wbv[ws.title]
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None:
                    continue
                f = _formula_text(v)
                key = (ws.title, c.row, c.column)
                if f is None:
                    literals[key] = v
                    continue
                cv = wsv.cell(row=c.row, column=c.column).value
                cached[key] = cv
                try:
                    parsed: ParsedFormula | None = parse_formula(f)
                    err = None
                except Exception as exc:  # the tokenizer raises on malformed formulas
                    parsed, err = None, str(exc)
                fc = FormulaCell(ws.title, c.row, c.column, f, parsed, cv, err)
                cells.append(fc)
                by_loc[key] = fc
    wb.close()
    wbv.close()
    return WorkbookContext(
        path=path,
        sheetnames=list(wb.sheetnames),
        cells=cells,
        by_loc=by_loc,
        literals=literals,
        cached=cached,
        names=names,
        allow_numbers=allow_numbers,
    )
