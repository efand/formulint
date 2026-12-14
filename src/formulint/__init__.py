"""formulint: lint Excel formulas and explain the problems in plain English."""

from __future__ import annotations

__version__ = "0.1.0"

from .checker import check, list_formulas  # noqa: E402
from .models import Finding, FormulaInfo, Report, Severity  # noqa: E402
from .rules import RULES  # noqa: E402

__all__ = ["check", "list_formulas", "Finding", "FormulaInfo", "Report", "Severity", "RULES", "__version__"]
