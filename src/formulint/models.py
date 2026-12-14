"""Data types returned by formulint.check()."""

from __future__ import annotations

from collections import Counter
from dataclasses import asdict, dataclass, field
from enum import Enum
from typing import Any


class Severity(str, Enum):
    INFO = "info"
    WARNING = "warning"
    ERROR = "error"

    @property
    def rank(self) -> int:
        return {"info": 1, "warning": 2, "error": 3}[self.value]


@dataclass
class Finding:
    """One problem found in one formula cell."""

    rule: str
    name: str
    severity: Severity
    sheet: str
    cell: str
    formula: str
    message: str
    explanation: str
    suggestion: str
    related: list[str] = field(default_factory=list)

    @property
    def location(self) -> str:
        return f"{self.sheet}!{self.cell}"

    def to_dict(self) -> dict[str, Any]:
        d = asdict(self)
        d["severity"] = self.severity.value
        return d


@dataclass
class FormulaInfo:
    """A formula cell and, when the file has one, its last calculated value."""

    sheet: str
    cell: str
    formula: str
    cached_value: Any = None

    def to_dict(self) -> dict[str, Any]:
        v = self.cached_value
        if v is not None and not isinstance(v, (str, int, float, bool)):
            v = str(v)
        return {"sheet": self.sheet, "cell": self.cell, "formula": self.formula, "cached_value": v}


@dataclass
class Report:
    """Everything formulint found in one workbook."""

    path: str
    sheets: list[str]
    formulas: list[FormulaInfo]
    findings: list[Finding]
    has_cached_values: bool = True

    @property
    def formula_count(self) -> int:
        return len(self.formulas)

    def counts(self) -> dict[str, int]:
        c = Counter(f.severity.value for f in self.findings)
        return {s.value: c.get(s.value, 0) for s in (Severity.ERROR, Severity.WARNING, Severity.INFO)}

    def max_severity(self) -> Severity | None:
        if not self.findings:
            return None
        return max((f.severity for f in self.findings), key=lambda s: s.rank)

    def for_cell(self, sheet: str, cell: str) -> list[Finding]:
        cell = cell.replace("$", "").upper()
        return [f for f in self.findings if f.sheet == sheet and f.cell == cell]

    def to_dict(self) -> dict[str, Any]:
        return {
            "path": self.path,
            "sheets": self.sheets,
            "formula_count": self.formula_count,
            "has_cached_values": self.has_cached_values,
            "summary": self.counts(),
            "findings": [f.to_dict() for f in self.findings],
        }
